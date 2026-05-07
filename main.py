import os
import re
import json
import glob
import asana
import requests
from bs4 import BeautifulSoup
from dotenv import load_dotenv
import openpyxl

load_dotenv()

ASANA_TOKEN = os.getenv("ASANA_TOKEN")

def get_asana_client():
    configuration = asana.Configuration()
    configuration.access_token = ASANA_TOKEN
    return asana.ApiClient(configuration)

def extract_task_id(asana_url):
    match = re.search(r'/task/(\d+)', asana_url)
    if match:
        return match.group(1)
    return None

def get_task_details(task_gid):
    api_client = get_asana_client()
    tasks_api = asana.TasksApi(api_client)
    opts = {
        'opt_fields': 'name,notes,permalink_url,assignee.name,tags.name,memberships.section.name'
    }
    task = tasks_api.get_task(task_gid, opts)
    return task

def get_task_comments(task_gid):
    api_client = get_asana_client()
    stories_api = asana.StoriesApi(api_client)
    opts = {'opt_fields': 'text,created_by.name,created_at,type'}
    stories = list(stories_api.get_stories_for_task(task_gid, opts))
    comments = [s for s in stories if s.get('type') == 'comment']
    return comments

def extract_loom_transcript(url):
    try:
        headers = {'User-Agent': 'Mozilla/5.0'}
        response = requests.get(url, headers=headers, timeout=10)
        soup = BeautifulSoup(response.text, 'html.parser')
        transcript_data = soup.find('script', {'id': '__NEXT_DATA__'})
        if transcript_data:
            data = json.loads(transcript_data.string)
            transcript_url = data.get('props', {}).get('pageProps', {}).get('video', {}).get('transcriptUrl')
            if transcript_url:
                t_response = requests.get(transcript_url, timeout=10)
                return t_response.text[:3000]
        return None
    except Exception:
        return None

def find_loom_links(text):
    if not text:
        return []
    return re.findall(r'https://www\.loom\.com/share/[a-zA-Z0-9]+', text)

def find_excel_file():
    files = glob.glob("BD-*.xlsx")
    if not files:
        raise FileNotFoundError("No Excel file found. Make sure your file is named like BD-22-January-2026.xlsx")
    files.sort(key=os.path.getmtime, reverse=True)
    print(f"Using file: {files[0]}")
    return files[0]

def read_excel_tickets(filepath):
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    tickets = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        sr_no = row[0]
        feature_name = row[1]
        ticket_link = row[2]
        dev = row[3] if len(row) > 3 else ''
        qa = row[4] if len(row) > 4 else ''
        if ticket_link and 'asana.com' in str(ticket_link):
            tickets.append({
                'sr_no': sr_no,
                'feature_name': feature_name,
                'ticket_link': str(ticket_link),
                'dev': dev,
                'qa': qa
            })
    return tickets

def bundle_task_data(ticket):
    task_id = extract_task_id(ticket['ticket_link'])
    if not task_id:
        print(f"  Could not extract task ID from: {ticket['ticket_link']}")
        return None

    task = get_task_details(task_id)
    description = task.get('notes', '')
    section = ''
    memberships = task.get('memberships', [])
    if memberships:
        section = memberships[0].get('section', {}).get('name', '')

    comments = get_task_comments(task_id)
    comment_texts = [
        f"{c.get('created_by', {}).get('name', 'Unknown')}: {c.get('text', '')}"
        for c in comments
    ]

    all_text = description + ' ' + ' '.join(comment_texts)
    loom_links = find_loom_links(all_text)
    loom_transcripts = []
    for link in loom_links:
        print(f"  Found Loom, extracting transcript: {link}")
        transcript = extract_loom_transcript(link)
        if transcript:
            loom_transcripts.append(f"Loom transcript ({link}):\n{transcript}")

    return {
        'name': ticket['feature_name'],
        'section': section,
        'description': description,
        'comments': comment_texts,
        'loom_transcripts': loom_transcripts,
        'url': ticket['ticket_link'],
        'dev': ticket['dev'],
        'qa': ticket['qa']
    }

def format_for_claude(task_data):
    parts = [f"Ticket: {task_data['name']}"]
    if task_data['section']:
        parts.append(f"Section: {task_data['section']}")
    if task_data['dev']:
        parts.append(f"Dev: {task_data['dev']}")
    if task_data['qa']:
        parts.append(f"QA Cleared by: {task_data['qa']}")
    if task_data['description']:
        parts.append(f"Description:\n{task_data['description']}")
    if task_data['comments']:
        parts.append("Comments:\n" + '\n'.join(task_data['comments']))
    if task_data['loom_transcripts']:
        parts.append('\n'.join(task_data['loom_transcripts']))
    parts.append(f"Asana Link: {task_data['url']}")
    return '\n\n'.join(parts)

def main():
    excel_file = find_excel_file()
    release_date = excel_file.replace('BD-', '').replace('.xlsx', '')

    print(f"Release date: {release_date}")
    print("Reading tickets from Excel...")
    tickets = read_excel_tickets(excel_file)
    print(f"Found {len(tickets)} tickets to process")

    output_lines = [f"BRIJ Release Notes - BD {release_date}\n{'=' * 60}\n"]

    for i, ticket in enumerate(tickets, 1):
        print(f"Processing {i}/{len(tickets)}: {ticket['feature_name']}")
        try:
            data = bundle_task_data(ticket)
            if data:
                formatted = format_for_claude(data)
                output_lines.append(formatted)
                output_lines.append("=" * 60)
        except Exception as e:
            print(f"  Error: {e}")
            output_lines.append(f"Ticket: {ticket['feature_name']}\nError fetching details: {e}\nAsana Link: {ticket['ticket_link']}")
            output_lines.append("=" * 60)

    output = '\n\n'.join(output_lines)
    output_filename = f"release_input_{release_date}.txt"

    with open(output_filename, 'w') as f:
        f.write(output)

    print(f"\nDone! File saved as {output_filename}")
    print("Upload that file to Claude to generate release notes.")

if __name__ == "__main__":
    main()
