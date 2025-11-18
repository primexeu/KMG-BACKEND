#!/usr/bin/env python3
"""
Standalone File Upload Script for Laravel
Quick script to upload PDF files to Laravel API without running full comparison.

Usage:
    python3 upload_files_to_laravel.py order.pdf ab_confirmation.pdf
    python3 upload_files_to_laravel.py  # Interactive mode - prompts for files
"""

import os
import sys
import json
import uuid
import requests
from datetime import datetime
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# Laravel API Configuration
LARAVEL_API_URL = os.getenv('LARAVEL_API_URL', '')
LARAVEL_API_ENDPOINT = os.getenv('LARAVEL_API_ENDPOINT', '/api/upload-files')
LARAVEL_API_TOKEN = os.getenv('LARAVEL_API_TOKEN', '')
LARAVEL_USE_INTAKE = os.getenv('LARAVEL_USE_INTAKE', 'false').lower() in ('1', 'true', 'yes')
LARAVEL_SIGNATURE_KEY = os.getenv('LARAVEL_SIGNATURE_KEY', '')


def send_files_to_laravel(order_pdf_path: str, ab_pdf_path: str, order_filename: str = None, ab_filename: str = None, comparison_id: str = None, metadata: dict = None):
    """
    Send uploaded PDF files to Laravel API endpoint.
    
    Supports both /api/upload-files and /api/intake endpoints.
    Returns: (success: bool, message: str)
    """
    if not LARAVEL_API_URL:
        print("[❌] LARAVEL_API_URL not configured, skipping file upload")
        print("     Add LARAVEL_API_URL to your .env file")
        return False, "LARAVEL_API_URL not configured"
    
    # Generate comparison_id if not provided
    if not comparison_id:
        comparison_id = str(uuid.uuid4())
    
    # Use provided filenames or extract from paths
    if not order_filename:
        order_filename = os.path.basename(order_pdf_path)
    if not ab_filename:
        ab_filename = os.path.basename(ab_pdf_path)
    
    try:
        laravel_endpoint = f"{LARAVEL_API_URL.rstrip('/')}{LARAVEL_API_ENDPOINT}"
        print(f"[📤] Sending files to: {laravel_endpoint}")
        print(f"[📋] Comparison ID: {comparison_id}")
        
        # Open file handles
        order_file = open(order_pdf_path, 'rb')
        ab_file = open(ab_pdf_path, 'rb')
        
        try:
            if LARAVEL_USE_INTAKE:
                # Format for /api/intake endpoint
                files = [
                    ('files[]', (order_filename, order_file, 'application/pdf')),
                    ('files[]', (ab_filename, ab_file, 'application/pdf')),
                ]
                
                # Prepare data for intake format
                data = {
                    'idempotency_key': comparison_id,
                    'source': 'nobilia-file-uploader',
                    'payload[comparison_id]': comparison_id,
                    'payload[order_filename]': order_filename,
                    'payload[ab_filename]': ab_filename,
                    'payload[uploaded_at]': datetime.now().isoformat(),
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
                        if k != 'files':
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
                    print(f"[🔐] Using signature authentication")
                
                if LARAVEL_API_TOKEN:
                    headers['Authorization'] = f'Bearer {LARAVEL_API_TOKEN}'
            else:
                # Format for /api/upload-files endpoint (default)
                files = [
                    ('files[]', (order_filename, order_file, 'application/pdf')),
                    ('files[]', (ab_filename, ab_file, 'application/pdf')),
                ]
                
                # Prepare data for upload-files format
                data = {
                    'metadata[comparison_id]': comparison_id,
                    'metadata[order_filename]': order_filename,
                    'metadata[ab_filename]': ab_filename,
                    'metadata[uploaded_at]': datetime.now().isoformat(),
                }
                
                # Only add type if configured (Laravel may have strict validation)
                metadata_type = os.getenv('LARAVEL_METADATA_TYPE', '')
                if metadata_type:
                    data['metadata[type]'] = metadata_type
                
                # Add additional metadata
                if metadata:
                    for k, v in metadata.items():
                        if k != 'files':
                            data[f'metadata[{k}]'] = str(v)
                
                # Prepare headers
                headers = {
                    'Accept': 'application/json',
                }
                if LARAVEL_API_TOKEN:
                    headers['Authorization'] = f'Bearer {LARAVEL_API_TOKEN}'
                    print(f"[🔐] Using Bearer token authentication")
            
            # Send POST request
            print(f"[⏳] Uploading files...")
            response = requests.post(
                laravel_endpoint,
                files=files,
                data=data,
                headers=headers,
                timeout=60  # 60 second timeout for file uploads
            )
            
            if response.ok:
                success_msg = f"Files sent to Laravel successfully! Response: {response.status_code}"
                print(f"[✅] {success_msg}")
                try:
                    response_data = response.json()
                    print(f"[📄] Response data:")
                    print(json.dumps(response_data, indent=2))
                    
                    # Show document IDs if available
                    if 'documents' in response_data:
                        print(f"\n[📎] Documents created:")
                        for i, doc in enumerate(response_data['documents'], 1):
                            print(f"   {i}. Document ID: {doc.get('document_id', 'N/A')}")
                            print(f"      URL: {doc.get('url', 'N/A')}")
                except:
                    print(f"[📄] Response text: {response.text[:200]}")
                return True, success_msg
            else:
                error_msg = f"Laravel API returned {response.status_code}: {response.text[:200]}"
                print(f"[❌] {error_msg}")
                return False, error_msg
                
        finally:
            # Always close file handles
            order_file.close()
            ab_file.close()
            
    except FileNotFoundError as e:
        error_msg = f"File not found: {str(e)}"
        print(f"[❌] {error_msg}")
        return False, error_msg
    except requests.exceptions.RequestException as e:
        error_msg = f"Failed to send files to Laravel: {str(e)}"
        print(f"[❌] {error_msg}")
        return False, error_msg
    except Exception as e:
        error_msg = f"Unexpected error: {str(e)}"
        print(f"[❌] {error_msg}")
        return False, error_msg


def main():
    """Main function - handles command line arguments or interactive mode"""
    
    print("=" * 60)
    print("📤 Laravel File Uploader")
    print("=" * 60)
    print()
    
    # Check configuration
    if not LARAVEL_API_URL:
        print("[❌] ERROR: LARAVEL_API_URL not configured")
        print()
        print("Please add to your .env file:")
        print("  LARAVEL_API_URL=http://localhost:8000")
        print("  LARAVEL_API_ENDPOINT=/api/upload-files")
        print("  LARAVEL_API_TOKEN=your_token_here  # Optional")
        print()
        sys.exit(1)
    
    print(f"[✓] Configuration:")
    print(f"   Laravel URL: {LARAVEL_API_URL}")
    print(f"   Endpoint: {LARAVEL_API_ENDPOINT}")
    print(f"   Use Intake: {LARAVEL_USE_INTAKE}")
    print()
    
    # Get file paths from command line or prompt
    if len(sys.argv) >= 3:
        order_pdf_path = sys.argv[1]
        ab_pdf_path = sys.argv[2]
        print(f"[📁] Order PDF: {order_pdf_path}")
        print(f"[📁] AB PDF: {ab_pdf_path}")
        print()
    else:
        # Interactive mode
        print("[📁] Please provide file paths:")
        order_pdf_path = input("Order PDF path: ").strip()
        ab_pdf_path = input("AB PDF path: ").strip()
        print()
    
    # Validate files exist
    if not os.path.exists(order_pdf_path):
        print(f"[❌] ERROR: Order PDF not found: {order_pdf_path}")
        sys.exit(1)
    
    if not os.path.exists(ab_pdf_path):
        print(f"[❌] ERROR: AB PDF not found: {ab_pdf_path}")
        sys.exit(1)
    
    # Optional: Extract order/AB numbers from filenames or prompt
    order_number = None
    ab_number = None
    
    # Try to extract from filenames
    order_filename = os.path.basename(order_pdf_path)
    ab_filename = os.path.basename(ab_pdf_path)
    
    # Ask for metadata (optional)
    print("[📋] Optional metadata (press Enter to skip):")
    order_number_input = input("Order Number: ").strip()
    if order_number_input:
        order_number = order_number_input
    
    ab_number_input = input("AB Number: ").strip()
    if ab_number_input:
        ab_number = ab_number_input
    print()
    
    # Prepare metadata
    metadata = {}
    if order_number:
        metadata['order_number'] = order_number
    if ab_number:
        metadata['ab_number'] = ab_number
    
    # Send files
    success, message = send_files_to_laravel(
        order_pdf_path=order_pdf_path,
        ab_pdf_path=ab_pdf_path,
        order_filename=order_filename,
        ab_filename=ab_filename,
        metadata=metadata if metadata else None
    )
    
    print()
    if success:
        print("[✅] Upload completed successfully!")
        print()
        print("Next steps:")
        print("1. Check Laravel dashboard to verify files were received")
        print("2. Use the comparison_id shown above to link with results later")
        sys.exit(0)
    else:
        print("[❌] Upload failed!")
        print(f"   Error: {message}")
        sys.exit(1)


if __name__ == "__main__":
    main()

