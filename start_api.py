import io
import os
import json
import threading
import tempfile
from datetime import datetime
import base64
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
import requests

import pandas as pd
import numpy as np
from flask import Flask, request, jsonify, send_file, abort
from werkzeug.utils import safe_join
from flask_cors import CORS
from dotenv import load_dotenv
import uuid


load_dotenv()


app = Flask(__name__)
CORS(app)


# ---- Config ----
UPLOAD_FOLDER = tempfile.gettempdir()
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 20 * 1024 * 1024  # 20MB

API_PAYLOAD_DIR = os.path.join(os.getcwd(), 'api_payloads')
STREAMLIT_PAYLOAD_DIR = os.path.join(os.getcwd(), 'streamlit_payloads')
os.makedirs(API_PAYLOAD_DIR, exist_ok=True)
os.makedirs(STREAMLIT_PAYLOAD_DIR, exist_ok=True)

# Directory to save uploaded files
UPLOADS_BASE = os.path.join(os.getcwd(), 'uploaded_files')
os.makedirs(UPLOADS_BASE, exist_ok=True)

DEFAULT_MODEL = os.getenv('MODEL', 'gpt-4o')
DEFAULT_ACCEPT_THRESHOLD = int(os.getenv('ACCEPT_THRESHOLD', '55'))

# Laravel API Configuration
LARAVEL_API_URL = os.getenv('LARAVEL_API_URL', '')  # e.g., 'https://your-laravel-app.com'
LARAVEL_API_ENDPOINT = os.getenv('LARAVEL_API_ENDPOINT', '/api/upload-files')  # Laravel endpoint: /api/upload-files or /api/intake
LARAVEL_API_TOKEN = os.getenv('LARAVEL_API_TOKEN', '')  # API token if Laravel requires authentication
LARAVEL_USE_INTAKE = os.getenv('LARAVEL_USE_INTAKE', 'false').lower() in ('1', 'true', 'yes')  # Use /api/intake format
LARAVEL_SIGNATURE_KEY = os.getenv('LARAVEL_SIGNATURE_KEY', '')  # For /api/intake signature verification


# ---- Global processing state ----
_status_lock = threading.Lock()
_processing_status = {
    'is_processing': False,
    'progress': 0,
    'current_step': '',
    'last_updated': None,
    'results': None,
    'error': None,
    'results_consumed': False,
    'results_timestamp': None,
}


def _now_iso() -> str:
    return datetime.utcnow().isoformat()


def _update_status(**kwargs):
    with _status_lock:
        for k, v in kwargs.items():
            _processing_status[k] = v
        if 'results' in kwargs:
            # When new results set, mark unconsumed and timestamp
            if kwargs['results'] is not None:
                _processing_status['results_consumed'] = False
                _processing_status['results_timestamp'] = _now_iso()
        _processing_status['last_updated'] = _now_iso()


def _get_status():
    with _status_lock:
        return json.loads(json.dumps(_processing_status))


# ---- Utilities ----
def _clean_for_json(obj):
    if isinstance(obj, dict):
        return {k: _clean_for_json(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_clean_for_json(x) for x in obj]
    try:
        if pd.isna(obj):
            return None
    except Exception:
        pass
    if isinstance(obj, (np.integer, np.floating)):
        return obj.item()
    return obj


def _timestamped_filename(prefix: str) -> str:
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    return f"{prefix}_{ts}.json"


def _save_json(directory: str, prefix: str, payload: dict) -> str:
    try:
        os.makedirs(directory, exist_ok=True)
        path = os.path.join(directory, _timestamped_filename(prefix))
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        print(f"[payload] saved: {path}")
        return path
    except Exception:
        print(f"[payload] failed to save in {directory} with prefix {prefix}")
        return ''


def _send_results_to_laravel(results_data: dict, comparison_id: str = None):
    """
    Send comparison results to Laravel API endpoint.
    
    The results should include comparison_id in metadata to link with uploaded files.
    Returns: (success: bool, message: str)
    """
    if not LARAVEL_API_URL:
        print("[laravel] LARAVEL_API_URL not configured, skipping results upload")
        return False, "LARAVEL_API_URL not configured"
    
    # Extract comparison_id from metadata if not provided
    if not comparison_id and isinstance(results_data, dict):
        data = results_data.get('data', results_data)
        if isinstance(data, dict):
            metadata = data.get('metadata', {})
            comparison_id = metadata.get('comparison_id')
    
    if not comparison_id:
        print("[laravel] ⚠️ No comparison_id found in results, cannot link to files")
        return False, "No comparison_id in results"
    
    try:
        # Laravel endpoint for results (typically /api/update)
        laravel_results_endpoint = os.getenv('LARAVEL_RESULTS_ENDPOINT', '/api/update')
        laravel_endpoint = f"{LARAVEL_API_URL.rstrip('/')}{laravel_results_endpoint}"
        print(f"[laravel] Sending results to: {laravel_endpoint}")
        print(f"[laravel] Comparison ID: {comparison_id}")
        
        headers = {
            'Accept': 'application/json',
            'Content-Type': 'application/json',
        }
        
        if LARAVEL_API_TOKEN:
            headers['Authorization'] = f'Bearer {LARAVEL_API_TOKEN}'
        
        # Send results as JSON
        response = requests.post(
            laravel_endpoint,
            json=results_data,
            headers=headers,
            timeout=30
        )
        
        if response.ok:
            success_msg = f"Results sent to Laravel successfully. Response: {response.status_code}"
            print(f"[laravel] ✅ {success_msg}")
            try:
                response_data = response.json()
                print(f"[laravel] Response data: {json.dumps(response_data, indent=2)}")
            except:
                print(f"[laravel] Response text: {response.text[:200]}")
            return True, success_msg
        else:
            error_msg = f"Laravel API returned {response.status_code}: {response.text[:200]}"
            print(f"[laravel] ❌ {error_msg}")
            return False, error_msg
            
    except requests.exceptions.RequestException as e:
        error_msg = f"Failed to send results to Laravel: {str(e)}"
        print(f"[laravel] ❌ {error_msg}")
        return False, error_msg
    except Exception as e:
        error_msg = f"Unexpected error sending results to Laravel: {str(e)}"
        print(f"[laravel] ❌ {error_msg}")
        return False, error_msg


def _send_files_to_laravel(order_pdf_path: str, ab_pdf_path: str, order_filename: str, ab_filename: str, comparison_id: str, metadata: dict = None):
    """
    Send uploaded PDF files to Laravel API endpoint.
    
    Supports two Laravel endpoints:
    1. /api/upload-files - Simple file upload (default)
    2. /api/intake - Full intake system with signature verification
    
    Returns:
        (success: bool, message: str)
    """
    if not LARAVEL_API_URL:
        print("[laravel] LARAVEL_API_URL not configured, skipping file upload")
        return False, "LARAVEL_API_URL not configured"
    
    try:
        laravel_endpoint = f"{LARAVEL_API_URL.rstrip('/')}{LARAVEL_API_ENDPOINT}"
        print(f"[laravel] Sending files to: {laravel_endpoint}")
        
        # Open file handles
        order_file = open(order_pdf_path, 'rb')
        ab_file = open(ab_pdf_path, 'rb')
        
        try:
            if LARAVEL_USE_INTAKE:
                # Format for /api/intake endpoint
                # Files should be in files[] array format
                files = [
                    ('files[]', (order_filename, order_file, 'application/pdf')),
                    ('files[]', (ab_filename, ab_file, 'application/pdf')),
                ]
                
                # Prepare data for intake format
                data = {
                    'idempotency_key': comparison_id,  # Use comparison_id as idempotency key
                    'source': 'nobilia-python-api',
                    'payload[comparison_id]': comparison_id,
                    'payload[order_filename]': order_filename,
                    'payload[ab_filename]': ab_filename,
                    'payload[uploaded_at]': _now_iso(),
                    'payload[file_names][0]': order_filename,
                    'payload[file_names][1]': ab_filename,
                }
                
                # Only add type if configured (Laravel may have strict validation)
                intake_type = os.getenv('LARAVEL_INTAKE_TYPE', '')
                if intake_type:
                    data['type'] = intake_type
                
                # Add metadata to payload
                if metadata:
                    for k, v in metadata.items():
                        if k != 'files' and k not in ['comparison_id', 'order_pdf_name', 'ab_pdf_name']:
                            data[f'payload[{k}]'] = str(v)
                
                # Prepare headers for intake (with signature if provided)
                headers = {
                    'Accept': 'application/json',
                }
                
                if LARAVEL_SIGNATURE_KEY:
                    # Generate signature for intake endpoint
                    import hmac
                    import hashlib
                    payload_str = json.dumps(data, sort_keys=True)
                    signature = hmac.new(
                        LARAVEL_SIGNATURE_KEY.encode(),
                        payload_str.encode(),
                        hashlib.sha256
                    ).hexdigest()
                    headers['X-Signature'] = f'sha256={signature}'
                
                if LARAVEL_API_TOKEN:
                    headers['Authorization'] = f'Bearer {LARAVEL_API_TOKEN}'
            else:
                # Format for /api/upload-files endpoint (default)
                # Files should be in files[] array format
                files = [
                    ('files[]', (order_filename, order_file, 'application/pdf')),
                    ('files[]', (ab_filename, ab_file, 'application/pdf')),
                ]
                
                # Prepare data for upload-files format
                data = {
                    'metadata[comparison_id]': comparison_id,
                    'metadata[order_filename]': order_filename,
                    'metadata[ab_filename]': ab_filename,
                    'metadata[uploaded_at]': _now_iso(),
                }
                
                # Only add type if configured (Laravel may have strict validation)
                metadata_type = os.getenv('LARAVEL_METADATA_TYPE', '')
                if metadata_type:
                    data['metadata[type]'] = metadata_type
                
                # Add additional metadata
                if metadata:
                    for k, v in metadata.items():
                        if k != 'files' and k not in ['comparison_id', 'order_pdf_name', 'ab_pdf_name']:
                            data[f'metadata[{k}]'] = str(v)
                
                # Prepare headers
                headers = {
                    'Accept': 'application/json',
                }
                if LARAVEL_API_TOKEN:
                    headers['Authorization'] = f'Bearer {LARAVEL_API_TOKEN}'
            
            # Send POST request
            response = requests.post(
                laravel_endpoint,
                files=files,
                data=data,
                headers=headers,
                timeout=60  # 60 second timeout for file uploads
            )
            
            if response.ok:
                success_msg = f"Files sent to Laravel successfully. Response: {response.status_code}"
                print(f"[laravel] ✅ {success_msg}")
                try:
                    response_data = response.json()
                    print(f"[laravel] Response data: {json.dumps(response_data, indent=2)}")
                except:
                    print(f"[laravel] Response text: {response.text[:200]}")
                return True, success_msg
            else:
                error_msg = f"Laravel API returned {response.status_code}: {response.text[:200]}"
                print(f"[laravel] ❌ {error_msg}")
                return False, error_msg
                
        finally:
            # Always close file handles
            order_file.close()
            ab_file.close()
            
    except requests.exceptions.RequestException as e:
        error_msg = f"Failed to send files to Laravel: {str(e)}"
        print(f"[laravel] ❌ {error_msg}")
        return False, error_msg
    except Exception as e:
        error_msg = f"Unexpected error sending files to Laravel: {str(e)}"
        print(f"[laravel] ❌ {error_msg}")
        return False, error_msg


def _send_email_with_excel(summary: dict, excel_bytes: bytes):
    host = os.getenv('SMTP_HOST')
    port = int(os.getenv('SMTP_PORT', '0') or 0)
    user = os.getenv('SMTP_USER')
    password = os.getenv('SMTP_PASS')
    use_tls = os.getenv('SMTP_USE_TLS', 'true').lower() in ('1', 'true', 'yes')
    mail_to = [x.strip() for x in (os.getenv('MAIL_TO') or '').split(',') if x.strip()]
    mail_cc = [x.strip() for x in (os.getenv('MAIL_CC') or '').split(',') if x.strip()]

    if not host or not port or not mail_to:
        print("[email] configuration missing: SMTP_HOST/SMTP_PORT/MAIL_TO")
        return 'Email not configured (missing SMTP_HOST/SMTP_PORT/MAIL_TO).'

    subject = os.getenv('MAIL_SUBJECT', 'Vergleich Bestellung ↔ AB – Ergebnisse')
    body = os.getenv('MAIL_BODY_TEMPLATE')
    if not body:
        body = (
            f"Ergebnisse des Vergleichs:\n"
            f"- Matches: {summary.get('matches', 0)}\n"
            f"- Mismatches: {summary.get('mismatches', 0)}\n"
            f"- Prüfung erforderlich: {summary.get('review_required', 0)}\n"
        )

    msg = MIMEMultipart()
    msg['From'] = user or 'noreply@example.com'
    msg['To'] = ', '.join(mail_to)
    if mail_cc:
        msg['Cc'] = ', '.join(mail_cc)
    msg['Subject'] = subject
    msg.attach(MIMEText(body, 'plain'))

    part = MIMEBase('application', 'octet-stream')
    part.set_payload(excel_bytes)
    encoders.encode_base64(part)
    part.add_header('Content-Disposition', 'attachment; filename="vergleich_bestellung_ab.xlsx"')
    msg.attach(part)

    try:
        if use_tls:
            server = smtplib.SMTP(host, port)
            server.starttls()
        else:
            server = smtplib.SMTP(host, port)
        if user and password:
            server.login(user, password)
        recipients = mail_to + mail_cc
        server.sendmail(msg['From'], recipients, msg.as_string())
        server.quit()
        print(f"[email] sent to: {', '.join(recipients)}")
        return ''
    except Exception as e:
        print(f"[email] send error: {e}")
        return str(e)


# ---- Core comparison (headless minimal viable) ----
def run_comparison(order_pdf_bytes: bytes,
                   order_pdf_name: str,
                   ab_pdf_bytes: bytes,
                   model: str,
                   accept_threshold: int,
                   comparison_id: str = None,
                   files_info: list = None):
    """Return (results_json_dict, excel_bytes), add files info to the result.

    This minimal implementation uses demo-compatible data and ensures the
    exact envelope and required Excel sheets exist. Replace internals with
    real pipeline as needed.
    """

    # Demo items that align with the UI app's fallback
    items = [
        {
            'typ_nr_f1': '115', 'typ_nr_f2': '115',
            'kurzbezeichnung_f1': 'UPK10', 'kurzbezeichnung_f2': 'UPK10',
            'pos_f1': '1.1', 'pos_f2': '2',
            'verdict': 'Übereinstimmung',
            'reason': 'Identische Produkte',
            'artikeltext_f1': 'Passleiste 25 x 561 x 720',
            'artikeltext_f2': 'US-Passleiste Demo',
            'stueck_f1': 1, 'stueck_f2': 1,
            'a_f1': 'L', 'a_f2': 'L',
            'breite_f1': 25, 'breite_f2': 10,
            'tiefe_f1': 561, 'tiefe_f2': None,
            'hoehe_f1': 720, 'hoehe_f2': None,
            'wg_f1': 'M', 'price_f1': '46', 'price_netto_f1': '',
            'page_no_f1': 2, 'page_no_f2': 1
        }
    ]

    order_header = {}
    ab_header = {}

    header_rows = [
        {
            'field': 'Liefertermin',
            'order_value': None,
            'confirmation_value': None,
            'verdict': 'Prüfung erforderlich',
            'reason': 'Kein Vergleich möglich (Demo)'
        }
    ]
    header_overall = {
        'verdict': 'Prüfung erforderlich',
        'reason': 'Demo-Daten'
    }

    summary = {
        'total_items': len(items),
        'matches': len([r for r in items if r.get('verdict') == 'Übereinstimmung']),
        'mismatches': len([r for r in items if r.get('verdict') == 'Keine Übereinstimmung']),
        'review_required': len([r for r in items if r.get('verdict') == 'Prüfung erforderlich']),
        'missing_in_order': len([r for r in items if r.get('verdict') == 'Fehlt in Bestellung']),
        'missing_in_confirmation': len([r for r in items if r.get('verdict') == 'Fehlt in Auftragsbestätigung']),
        'demo_data_used': True,
    }

    # --- Prepare files output for response ---
    files_block = []
    if files_info:
        for file_entry in files_info:
            # Only expose allowed metadata
            files_block.append({
                'field': file_entry.get('field'),
                'filename': file_entry.get('filename'),
                'url': file_entry.get('path'),
                'type': file_entry.get('type'),
                'size': file_entry.get('size'),
                'status': file_entry.get('status')
            })
    envelope = {
        'success': True,
        'data': {
            'order_header': order_header,
            'ab_header': ab_header,
            'header_comparison': {
                'rows': header_rows,
                'overall': header_overall,
            },
            'items_comparison': items,
            'summary': summary,
            'files': files_block,
            'metadata': {
                'comparison_id': comparison_id,
                'generated_at': _now_iso(),
            }
        }
    }

    # Build Excel workbook with required sheets
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        # Positionen_Vergleich and split views
        df_items = pd.DataFrame(items)
        df_items.to_excel(writer, sheet_name='Positionen_Vergleich', index=False)
        df_items[df_items['verdict'] == 'Übereinstimmung'].to_excel(writer, sheet_name='Übereinstimmung_Vergleich', index=False)
        df_items[df_items['verdict'] == 'Keine Übereinstimmung'].to_excel(writer, sheet_name='Keine Übereinstimmung_Vergleich', index=False)
        df_items[df_items['verdict'] == 'Prüfung erforderlich'].to_excel(writer, sheet_name='Prüfung_erforderlich_Vergleich', index=False)
        df_items[df_items['verdict'] == 'Fehlt in Auftragsbestätigung'].to_excel(writer, sheet_name='Fehlt_in_AB_Vergleich', index=False)
        df_items[df_items['verdict'] == 'Fehlt in Bestellung'].to_excel(writer, sheet_name='Fehlt_in_Bestellung_Vergleich', index=False)

        # Header sheets
        pd.DataFrame(header_rows).to_excel(writer, sheet_name='Kopf_Vergleich', index=False)
        pd.DataFrame([header_overall]).to_excel(writer, sheet_name='Kopf_Zusammenfassung', index=False)

        # Nach_WG and Unterkategorien (placeholder)
        pd.DataFrame([], columns=['WG', 'Hinweis']).to_excel(writer, sheet_name='Nach_WG', index=False)
        pd.DataFrame([], columns=['Kategorie', 'Hinweis']).to_excel(writer, sheet_name='Unterkategorien', index=False)
    out.seek(0)

    return _clean_for_json(envelope), out.read()


def _process_compare_async(order_pdf_bytes: bytes, order_pdf_name: str, ab_pdf_bytes: bytes, model: str, accept_threshold: int, comparison_id: str, uploaded_files_info: list):
    try:
        _update_status(is_processing=True, progress=5, current_step='Starting')
        results, excel_bytes = run_comparison(order_pdf_bytes, order_pdf_name, ab_pdf_bytes, model, accept_threshold, comparison_id=comparison_id, files_info=uploaded_files_info)
        _update_status(progress=95, current_step='Saving results')

        # Save final results JSON
        results_path = _save_json(API_PAYLOAD_DIR, 'compare_results', results)
        if results_path:
            print(f"[results] ready: {results_path}")

        # Optionally save Excel to disk if configured
        excel_dir = os.getenv('EXCEL_OUTPUT_DIR')
        if excel_dir:
            try:
                os.makedirs(excel_dir, exist_ok=True)
                excel_path = os.path.join(excel_dir, 'vergleich_bestellung_ab.xlsx')
                with open(excel_path, 'wb') as f:
                    f.write(excel_bytes)
            except Exception:
                pass

        # Send email (non-fatal on error)
        email_err = _send_email_with_excel(results['data']['summary'], excel_bytes)
        if email_err:
            _update_status(error=f"Email send error: {email_err}")

        # Send results to Laravel with comparison_id for linking
        laravel_success, laravel_msg = _send_results_to_laravel(results, comparison_id=comparison_id)
        if laravel_success:
            print(f"[laravel] ✅ Results sent to Laravel: {laravel_msg}")
        else:
            print(f"[laravel] ⚠️ Results upload: {laravel_msg}")

        _update_status(is_processing=False, progress=100, current_step='Complete', results=results)
        print("[status] processing complete")
    except Exception as e:
        _update_status(is_processing=False, error=str(e))
        print(f"[error] processing failed: {e}")


# ---- Routes ----
@app.route('/api/health', methods=['GET'])
def health():
    return jsonify({ 'status': 'healthy', 'message': 'API is running' })


@app.route('/api/status', methods=['GET'])
def status():
    return jsonify(_get_status())


@app.route('/api/results', methods=['GET'])
def results():
    st = _get_status()
    if st['is_processing']:
        return jsonify({ 'success': False, 'error': 'Processing', 'status': st }), 202
    # consume-once behavior
    with _status_lock:
        if _processing_status.get('results') is not None and not _processing_status.get('results_consumed'):
            results_payload = _processing_status['results']
            metadata = {
                'generated_at': _processing_status.get('results_timestamp'),
                'consumed_at': _now_iso(),
            }
            # mark consumed and clear results to prevent duplicates
            _processing_status['results_consumed'] = True
            _processing_status['results'] = None
            _processing_status['last_updated'] = _now_iso()
            out = results_payload.copy()
            out['metadata'] = metadata
            return jsonify(out)
        elif _processing_status.get('results_consumed'):
            return jsonify({
                'success': False,
                'error': 'Results have already been consumed. Start new processing to get fresh results.',
                'last_results_timestamp': _processing_status.get('results_timestamp')
            }), 410
        else:
            return jsonify({ 'success': False, 'error': 'No results available. Start processing first.' }), 404


@app.route('/api/update', methods=['POST'])
def update_from_streamlit():
    try:
        data = request.get_json(silent=True)
        if not data:
            return jsonify({ 'success': False, 'error': 'No JSON body' }), 400

        # Accept either full envelope or the inner data
        inner = data.get('data') if isinstance(data, dict) and 'data' in data else data
        if not isinstance(inner, dict):
            return jsonify({ 'success': False, 'error': 'Invalid payload shape' }), 400

        path1 = _save_json(STREAMLIT_PAYLOAD_DIR, 'streamlit_to_api_update', inner)
        path2 = _save_json(API_PAYLOAD_DIR, 'streamlit_update', inner)
        print(f"[update] received streamlit results → {path1 or ''} ; mirrored → {path2 or ''}")
        _update_status(is_processing=False, progress=100, current_step='Complete (updated by Streamlit)', results={ 'success': True, 'data': inner })
        return jsonify({ 'success': True })
    except Exception as e:
        print(f"[update] error: {e}")
        return jsonify({ 'success': False, 'error': str(e) }), 500


@app.route('/api/compare', methods=['POST'])
def compare():
    try:
        if 'order_pdf' not in request.files or 'ab_pdf' not in request.files:
            return jsonify({ 'success': False, 'error': 'order_pdf and ab_pdf required' }), 400

        order_file = request.files['order_pdf']
        ab_file = request.files['ab_pdf']
        if order_file.filename == '' or ab_file.filename == '':
            return jsonify({ 'success': False, 'error': 'No files selected' }), 400

        model = request.form.get('model', DEFAULT_MODEL)
        accept_threshold = int(request.form.get('accept_threshold', DEFAULT_ACCEPT_THRESHOLD))

        # ---- ADD: Create UUID for comparison ----
        comparison_id = str(uuid.uuid4())
        comparison_dir = os.path.join(UPLOADS_BASE, comparison_id)
        os.makedirs(comparison_dir, exist_ok=True)

        # Save uploaded files (store original names)
        uploaded_files_info = []
        for upload, label in [(order_file, "order_pdf"), (ab_file, "ab_pdf")]:
            fname = upload.filename
            fpath = os.path.join(comparison_dir, fname)
            upload.seek(0)
            content = upload.read()
            with open(fpath, 'wb') as f:
                f.write(content)
            uploaded_files_info.append({
                "field": label,
                "filename": fname,
                "path": f"/api/files/{comparison_id}/{fname}",
                "abs_path": fpath,
                "size": len(content),
                "type": upload.mimetype,
                "status": "uploaded"
            })
        # For legacy code: fetch as bytes for the actual pipeline logic
        order_pdf_bytes = open(os.path.join(comparison_dir, order_file.filename), 'rb').read()
        ab_pdf_bytes    = open(os.path.join(comparison_dir, ab_file.filename), 'rb').read()

        # Save request metadata (no binaries)
        meta = {
            'comparison_id': comparison_id,
            'order_pdf_name': order_file.filename,
            'ab_pdf_name': ab_file.filename,
            'model': model,
            'accept_threshold': accept_threshold,
            'received_at': _now_iso(),
            'files': uploaded_files_info
        }
        meta_path = _save_json(API_PAYLOAD_DIR, 'compare_request', meta)
        print(f"[compare] request accepted; meta saved: {meta_path}")

        # Send files to Laravel API (non-blocking, async)
        order_pdf_path = os.path.join(comparison_dir, order_file.filename)
        ab_pdf_path = os.path.join(comparison_dir, ab_file.filename)
        laravel_success, laravel_msg = _send_files_to_laravel(
            order_pdf_path=order_pdf_path,
            ab_pdf_path=ab_pdf_path,
            order_filename=order_file.filename,
            ab_filename=ab_file.filename,
            comparison_id=comparison_id,
            metadata=meta
        )
        if laravel_success:
            print(f"[compare] ✅ {laravel_msg}")
        else:
            print(f"[compare] ⚠️ {laravel_msg}")

        # Start background processing (pass in comparison ID for downstream result linking)
        _update_status(is_processing=True, progress=1, current_step='Queued', results=None, error=None)
        t = threading.Thread(target=_process_compare_async, args=(order_pdf_bytes, order_file.filename, ab_pdf_bytes, model, accept_threshold, comparison_id, uploaded_files_info))
        t.daemon = True
        t.start()

        return jsonify({
            'success': True,
            'comparison_id': comparison_id,
            'message': 'Processing started. Poll /api/status and /api/results',
        }), 202
    except Exception as e:
        print(f"[compare] error: {e}")
        return jsonify({ 'success': False, 'error': str(e) }), 500


@app.route('/api/files/<comparison_id>/<filename>', methods=['GET'])
def get_uploaded_file(comparison_id, filename):
    # Restrict access to actual uploaded files only, don't use unsafe user input!
    uploads_folder = os.path.join(UPLOADS_BASE, comparison_id)
    safe_path = safe_join(uploads_folder, filename)
    if not safe_path or not os.path.isfile(safe_path):
        return abort(404, description="File not found")
    # Flask will figure out correct mimetype for download
    return send_file(safe_path, as_attachment=True, download_name=filename)


@app.route('/', methods=['GET'])
def root():
    """Simple root endpoint so Render's health checks and manual visits don't 404."""
    return jsonify({
        'service': 'Nobilia Order Comparison API',
        'status_endpoint': '/api/status',
        'compare_endpoint': '/api/compare',
        'results_endpoint': '/api/results'
    })


if __name__ == '__main__':
    host = os.getenv('HOST', '0.0.0.0')
    port = int(os.getenv('PORT', '5000'))
    debug = os.getenv('FLASK_DEBUG', '0') in ('1', 'true', 'True')
    app.run(host=host, port=port, debug=debug)

