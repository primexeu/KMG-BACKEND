# Running the NOBILIA Order Comparison System

## Quick Answer

**It depends on what you need:**

### ✅ **Option 1: Streamlit UI Only** (Simplest)
```bash
# Terminal 1:
streamlit run app.py
```
- ✅ Full UI for uploading PDFs and viewing results
- ✅ Processes files locally
- ❌ **Files will NOT be sent to Laravel**
- ❌ Results not stored in API database

**Use this if:** You just want to use the web interface locally without Laravel integration.

---

### ✅ **Option 2: Flask API Only** (For API Access)
```bash
# Terminal 1:
python3 start_api.py
```
- ✅ Accepts file uploads via `/api/compare` endpoint
- ✅ **Files WILL be sent to Laravel** (if configured)
- ✅ Results stored in API database
- ❌ No web UI (use Postman/curl/other clients)

**Use this if:** 
- You're calling the API from other applications
- You want Laravel integration
- You don't need the Streamlit UI

---

### ✅ **Option 3: Both Running** (Full Features) ⭐ Recommended
```bash
# Terminal 1:
streamlit run app.py

# Terminal 2:
python3 start_api.py
```

- ✅ Full Streamlit UI for users
- ✅ Results also sent to API (`/api/update`)
- ✅ API can be called separately if needed
- ❌ **Note:** Files uploaded via Streamlit UI still won't go to Laravel automatically
  - Laravel integration only works when files come through `/api/compare` endpoint
  - Streamlit processes files internally and doesn't use `/api/compare`

**Use this if:**
- You want both UI and API functionality
- You want results stored in API
- Multiple ways to access the system

---

## Important: Laravel Integration

### 🚨 **Laravel file uploads only happen when:**

Files are uploaded **directly to the Flask API** via:
```
POST /api/compare
```

### ❌ **Laravel uploads do NOT happen when:**

- Files are uploaded through Streamlit UI (`app.py`)
  - Streamlit processes files internally
  - It calls `/api/update` (results only, no files)
  - Files stay local to Streamlit

### ✅ **To get Laravel integration with Streamlit UI:**

You have two options:

**Option A:** Modify `app.py` to also send files to Laravel
- Add the `_send_files_to_laravel()` function call in `app.py`
- Called after files are uploaded via Streamlit UI

**Option B:** Use the API endpoint instead of Streamlit UI
- Send files directly to `POST /api/compare`
- Files will be sent to Laravel automatically
- Use Postman, curl, or build a simple upload form

---

## Recommendation

### For Development:
```bash
# Terminal 1: Streamlit UI
streamlit run app.py
# Access at http://localhost:8501
```

### For Production with Laravel:
```bash
# Terminal 1: Flask API (with Laravel integration)
python3 start_api.py
# API at http://localhost:5000
# Configure Laravel API URL in .env

# Optional: Terminal 2 for UI
streamlit run app.py
```

---

## Summary Table

| Feature | Streamlit Only | API Only | Both Running |
|---------|---------------|----------|--------------|
| Web UI | ✅ Yes | ❌ No | ✅ Yes |
| API Endpoints | ❌ No | ✅ Yes | ✅ Yes |
| Laravel Upload | ❌ No | ✅ Yes | ⚠️ Only via API |
| Local Processing | ✅ Yes | ✅ Yes | ✅ Yes |
| Results Storage | ❌ Local only | ✅ API DB | ✅ API DB |

---

## Environment Variables Needed

### For Streamlit Only:
```env
OPENAI_API_KEY=your_key
```

### For API with Laravel:
```env
OPENAI_API_KEY=your_key
LARAVEL_API_URL=https://your-laravel-app.com
LARAVEL_API_ENDPOINT=/api/upload-files
LARAVEL_API_TOKEN=optional_token
```

---

## Want Laravel Integration with Streamlit UI?

If you want files uploaded via Streamlit UI to also go to Laravel, let me know and I can add that integration to `app.py`!

