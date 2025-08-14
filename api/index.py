import os
import json
import io
from datetime import datetime
from http.server import BaseHTTPRequestHandler
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from docx import Document

# --- CONFIGURATION ---
TEMPLATE_ID = '17s5P-jY38A4hoVqDtX319VRQ7ZueJ5hrcl0n8wgvf-M' # ⚠️ PASTE YOUR TEMPLATE ID
SHEET_ID = '1dfb1zlV6ddT9RIgzxQvCa3CLSeLS9nma5bFTq4YHe8k'       # ⚠️ PASTE YOUR SHEET ID

# --- Helper Functions ---
def s(text): return str(text) if text is not None else ""
def get_google_creds():
    creds_json_str = os.environ.get('GOOGLE_CREDENTIALS_JSON', '{}')
    creds_info = json.loads(creds_json_str)
    scopes = ['https://www.googleapis.com/auth/drive', 'https://www.googleapis.com/auth/documents', 'https://www.googleapis.com/auth/spreadsheets']
    return Credentials.from_service_account_info(creds_info, scopes=scopes)

# This is the Vercel Serverless Function Handler
class handler(BaseHTTPRequestHandler):
    def do_POST(self):
        try:
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data)
            creds = get_google_creds()
            sheets_service = build('sheets', 'v4', credentials=creds)
            
            # --- Log to Google Sheets ---
            try:
                work_json = json.dumps(data.get('workExperiences', []))
                edu_json = json.dumps(data.get('educations', []))
                row_data = [datetime.now().strftime("%Y-%m-%d %H:%M:%S"), s(data.get('name')), s(data.get('email')), work_json, edu_json, s(data.get('skills')), s(data.get('format')), s(data.get('accentColor'))]
                sheets_service.spreadsheets().values().append(spreadsheetId=SHEET_ID, range='A1', valueInputOption='USER_ENTERED', body={'values': [row_data]}).execute()
            except Exception as e:
                print(f"SHEET LOGGING FAILED: {e}")

            # --- Generate DOCX in Memory ---
            doc = Document()
            doc.add_heading(s(data.get('name')), 0)
            doc.add_paragraph(f"{s(data.get('email'))} | {s(data.get('phone'))} | {s(data.get('linkedin'))}")
            if data.get('summary'):
                doc.add_heading('Professional Summary', level=1)
                doc.add_paragraph(s(data.get('summary')))
            if data.get('workExperiences'):
                doc.add_heading('Work Experience', level=1)
                for job in data.get('workExperiences', []):
                    if job.get('jobTitle'):
                        doc.add_paragraph(f"{s(job.get('jobTitle'))} at {s(job.get('company'))}", style='Intense Quote')
                        date_to = 'Present' if job.get('isPresent') else s(job.get('dateTo'))
                        doc.add_paragraph(f"{s(job.get('dateFrom'))} - {date_to}")
                        doc.add_paragraph(s(job.get('jobDescription')))
            if data.get('educations'):
                doc.add_heading('Education', level=1)
                for edu in data.get('educations', []):
                     if edu.get('degree'):
                        doc.add_paragraph(f"{s(edu.get('degree'))} at {s(edu.get('school'))}", style='Intense Quote')
                        date_to = 'Present' if edu.get('isPresent') else s(edu.get('dateTo'))
                        doc.add_paragraph(f"{s(edu.get('dateFrom'))} - {date_to}")
            if data.get('skills'):
                doc.add_heading('Skills', level=1)
                skills_list = [skill.strip() for skill in s(data.get('skills')).split(',') if skill.strip()]
                for skill in skills_list:
                    doc.add_paragraph(skill, style='List Bullet')

            file_stream = io.BytesIO()
            doc.save(file_stream)
            file_stream.seek(0)
            doc_bytes = file_stream.read()

            # --- Send the file back ---
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
            self.send_header('Content-Disposition', f'attachment; filename="Resume - {s(data.get("name"))}.docx"')
            self.end_headers()
            self.wfile.write(doc_bytes)
        except Exception as e:
            print(f"MAIN ERROR: {e}")
            self.send_response(500)
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(json.dumps({'error': 'An internal server error occurred.'}).encode('utf-8'))
        return