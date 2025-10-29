import os
import io
import json
import re
import requests
from urllib.parse import urlparse, parse_qs
from tqdm import tqdm
from zipfile import ZipFile
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

# --- CONFIG ---
INPUT_FILE = "gdrive_links/ro_scrap.txt"
OUTPUT_FOLDER = "downloads"
ZIP_NAME = "all_files.zip"
FAILED_FILE = "failed_downloads.txt"
SCOPES = ['https://www.googleapis.com/auth/drive.readonly']

os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# --- Load cookies for normal files ---
with open("cookies.json", "r") as f:
    raw_cookies = json.load(f)
cookies = {c['name']: c['value'] for c in raw_cookies}

# --- Google API authentication ---
creds = None
if os.path.exists('token.json'):
    creds = Credentials.from_authorized_user_file('token.json', SCOPES)
if not creds or not creds.valid:
    flow = InstalledAppFlow.from_client_secrets_file('credentials.json', SCOPES)
    creds = flow.run_local_server(port=0)
    with open('token.json', 'w') as token:
        token.write(creds.to_json())
service = build('drive', 'v3', credentials=creds)

# --- Read all links ---
with open(INPUT_FILE, "r") as f:
    links = [line.strip() for line in f if line.strip() and not line.startswith("===")]

downloaded_files = []
failed_links = []

def sanitize_filename(name):
    return "".join(c if c.isalnum() or c in "-_." else "_" for c in name)

def get_file_id(url):
    """Extract file ID from any Google Drive/Docs/Sheets URL"""
    match = re.search(r'/d/([a-zA-Z0-9_-]+)', url)
    if match:
        return match.group(1)
    qs = parse_qs(urlparse(url).query)
    if 'id' in qs:
        return qs['id'][0]
    return None

def download_google_file(file_id, filepath):
    """Download a Google file using Drive API if accessible"""
    try:
        meta = service.files().get(fileId=file_id, fields="name, mimeType").execute()
        name = meta["name"]
        mime = meta["mimeType"]

        # Determine export type for Google files
        if mime == "application/vnd.google-apps.document":
            export_mime = "application/pdf"
            ext = ".pdf"
            request = service.files().export_media(fileId=file_id, mimeType=export_mime)
        elif mime == "application/vnd.google-apps.spreadsheet":
            export_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ext = ".xlsx"
            request = service.files().export_media(fileId=file_id, mimeType=export_mime)
        elif mime == "application/vnd.google-apps.presentation":
            export_mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            ext = ".pptx"
            request = service.files().export_media(fileId=file_id, mimeType=export_mime)
        else:
            ext = ""
            request = service.files().get_media(fileId=file_id)

        filename = sanitize_filename(name + ext)
        fullpath = os.path.join(OUTPUT_FOLDER, filename)
        fh = io.FileIO(fullpath, "wb")
        downloader = MediaIoBaseDownload(fh, request)
        done = False
        while not done:
            status, done = downloader.next_chunk()
        return fullpath
    except Exception:
        return None

# --- Download loop ---
for url in tqdm(links, desc="Downloading files"):
    file_id = get_file_id(url)
    success = False

    try:
        # Try Google Drive API first if file_id exists
        if file_id:
            result = download_google_file(file_id, OUTPUT_FOLDER)
            if result:
                downloaded_files.append(result)
                success = True
        if not success:
            # Try direct cookie-based download (for export links or shared files)
            filename = os.path.basename(urlparse(url).path) or "file"
            filename = sanitize_filename(filename)
            filepath = os.path.join(OUTPUT_FOLDER, filename)
            resp = requests.get(url, cookies=cookies, stream=True, timeout=20)
            if resp.status_code == 200 and "text/html" not in resp.headers.get("content-type", ""):
                with open(filepath, "wb") as f:
                    for chunk in resp.iter_content(8192):
                        f.write(chunk)
                downloaded_files.append(filepath)
                success = True

    except Exception as e:
        print(f"❌ Failed: {url} ({e})")
    if not success:
        failed_links.append(url)

# --- Save failed links ---
if failed_links:
    with open(FAILED_FILE, "w") as f:
        for link in failed_links:
            f.write(link + "\n")
    print(f"\n⚠️ {len(failed_links)} files failed. Saved in {FAILED_FILE}")

# --- ZIP all downloaded files ---
with ZipFile(ZIP_NAME, "w") as zipf:
    for file in downloaded_files:
        zipf.write(file, os.path.basename(file))

print(f"\n✅ Downloaded {len(downloaded_files)} files and zipped into {ZIP_NAME}")
