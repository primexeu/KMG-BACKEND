#!/usr/bin/env python3
"""
Quick Streamlit UI for Laravel File Upload
Simple interface to upload PDF files to Laravel without processing.
"""

import os
import json
import uuid
import requests
from datetime import datetime
import streamlit as st
from dotenv import load_dotenv

load_dotenv()

# Page config
st.set_page_config(page_title="📤 Laravel File Upload", page_icon="📤", layout="centered")

# Laravel API Configuration
LARAVEL_API_URL = os.getenv('LARAVEL_API_URL', '')
LARAVEL_API_ENDPOINT = os.getenv('LARAVEL_API_ENDPOINT', '/api/upload-files')
LARAVEL_API_TOKEN = os.getenv('LARAVEL_API_TOKEN', '')
# Default to false - /api/intake requires middleware that may not be configured
LARAVEL_USE_INTAKE = os.getenv('LARAVEL_USE_INTAKE', 'false').lower() in ('1', 'true', 'yes')
LARAVEL_SIGNATURE_KEY = os.getenv('LARAVEL_SIGNATURE_KEY', '')

# Auto-detect if using /api/intake endpoint
if '/api/intake' in LARAVEL_API_ENDPOINT:
    LARAVEL_USE_INTAKE = True

# Title
st.title("📤 Laravel File Upload")
st.markdown("Quick upload tool - No processing, just upload files to Laravel")

# Configuration display
with st.expander("⚙️ Configuration", expanded=False):
    st.code(f"""
LARAVEL_API_URL: {LARAVEL_API_URL or '❌ NOT CONFIGURED'}
LARAVEL_API_ENDPOINT: {LARAVEL_API_ENDPOINT}
LARAVEL_USE_INTAKE: {LARAVEL_USE_INTAKE}
Token: {'✅ Set' if LARAVEL_API_TOKEN else '❌ Not set'}
    """)
    
    if LARAVEL_USE_INTAKE and not LARAVEL_SIGNATURE_KEY:
        st.warning("⚠️ Using /api/intake but LARAVEL_SIGNATURE_KEY not set. This may cause errors.")
    
    if '/api/intake' in LARAVEL_API_ENDPOINT:
        st.info("💡 **Tip:** If you get middleware errors, try using `/api/upload-files` instead (no middleware required)")

# Check configuration
if not LARAVEL_API_URL:
    st.error("❌ LARAVEL_API_URL not configured!")
    st.info("Add `LARAVEL_API_URL=http://localhost:8000` to your `.env` file")
    st.stop()

# File uploaders
col1, col2 = st.columns(2)
with col1:
    order_pdf = st.file_uploader("📄 Order PDF", type=["pdf"], key="order_pdf")
with col2:
    ab_pdf = st.file_uploader("📄 AB Confirmation PDF", type=["pdf"], key="ab_pdf")

# Optional metadata
with st.expander("📋 Optional Metadata", expanded=False):
    order_number = st.text_input("Order Number", placeholder="ORD-12345")
    ab_number = st.text_input("AB Number", placeholder="AB-12345")
    comparison_id = st.text_input("Comparison ID (leave empty to auto-generate)", placeholder="Auto-generated UUID")

# Upload button
if st.button("🚀 Upload Files to Laravel", type="primary", use_container_width=True):
    if not order_pdf or not ab_pdf:
        st.warning("⚠️ Please upload both PDF files")
    else:
        with st.spinner("Uploading files to Laravel..."):
            # Generate comparison_id if not provided
            if not comparison_id:
                comparison_id = str(uuid.uuid4())
            
            # Prepare metadata
            metadata = {}
            if order_number:
                metadata['order_number'] = order_number
            if ab_number:
                metadata['ab_number'] = ab_number
            
            # Send files
            try:
                laravel_endpoint = f"{LARAVEL_API_URL.rstrip('/')}{LARAVEL_API_ENDPOINT}"
                
                # Prepare files
                order_file_io = order_pdf.getvalue()
                ab_file_io = ab_pdf.getvalue()
                
                if LARAVEL_USE_INTAKE:
                    files = [
                        ('files[]', (order_pdf.name, order_file_io, 'application/pdf')),
                        ('files[]', (ab_pdf.name, ab_file_io, 'application/pdf')),
                    ]
                    
                    data = {
                        'idempotency_key': comparison_id,
                        'source': 'nobilia-streamlit-upload-ui',
                        'payload[comparison_id]': comparison_id,
                        'payload[order_filename]': order_pdf.name,
                        'payload[ab_filename]': ab_pdf.name,
                        'payload[uploaded_at]': datetime.now().isoformat(),
                        'payload[file_names][0]': order_pdf.name,
                        'payload[file_names][1]': ab_pdf.name,
                    }
                    
                    # Only add type if configured (Laravel may have strict validation)
                    intake_type = os.getenv('LARAVEL_INTAKE_TYPE', '')
                    if intake_type:
                        data['type'] = intake_type
                    
                    if metadata:
                        for k, v in metadata.items():
                            data[f'payload[{k}]'] = str(v)
                    
                    headers = {'Accept': 'application/json'}
                    
                    if LARAVEL_SIGNATURE_KEY:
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
                    files = [
                        ('files[]', (order_pdf.name, order_file_io, 'application/pdf')),
                        ('files[]', (ab_pdf.name, ab_file_io, 'application/pdf')),
                    ]
                    
                    data = {
                        'metadata[comparison_id]': comparison_id,
                        'metadata[order_filename]': order_pdf.name,
                        'metadata[ab_filename]': ab_pdf.name,
                        'metadata[uploaded_at]': datetime.now().isoformat(),
                    }
                    
                    # Only add type if configured (Laravel may have strict validation)
                    metadata_type = os.getenv('LARAVEL_METADATA_TYPE', '')
                    if metadata_type:
                        data['metadata[type]'] = metadata_type
                    
                    if metadata:
                        for k, v in metadata.items():
                            data[f'metadata[{k}]'] = str(v)
                    
                    headers = {'Accept': 'application/json'}
                    if LARAVEL_API_TOKEN:
                        headers['Authorization'] = f'Bearer {LARAVEL_API_TOKEN}'
                
                # Send request
                response = requests.post(
                    laravel_endpoint,
                    files=files,
                    data=data,
                    headers=headers,
                    timeout=60
                )
                
                if response.ok:
                    st.success("✅ Files uploaded successfully!")
                    
                    # Show response
                    try:
                        response_data = response.json()
                        
                        st.json(response_data)
                        
                        # Show document IDs if available
                        if 'documents' in response_data:
                            st.markdown("### 📎 Documents Created:")
                            for i, doc in enumerate(response_data['documents'], 1):
                                st.markdown(f"""
                                **Document {i}:**
                                - ID: `{doc.get('document_id', 'N/A')}`
                                - URL: {doc.get('url', 'N/A')}
                                - Size: {doc.get('size', 'N/A')} bytes
                                """)
                    except:
                        st.code(response.text[:500])
                    
                    # Show comparison_id
                    st.info(f"📋 **Comparison ID:** `{comparison_id}`")
                    st.markdown("💡 *Save this ID to link results later*")
                    
                else:
                    st.error(f"❌ Upload failed: {response.status_code}")
                    st.code(response.text[:500])
                    
            except requests.exceptions.RequestException as e:
                st.error(f"❌ Connection error: {str(e)}")
            except Exception as e:
                st.error(f"❌ Error: {str(e)}")

# Footer
st.markdown("---")
st.markdown("**Quick Upload Tool** - Just uploads files, no processing. Fast! ⚡")

