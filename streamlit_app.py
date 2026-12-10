import base64
from datetime import datetime, date
import io
import re
import fitz  # PyMuPDF
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
from PIL import Image, ImageOps
import pytesseract
import requests
import streamlit as st

# ======================================================
# Page & Layout Configurations
# ======================================================
st.set_page_config(page_title="Purchased Invoice Entry", page_icon="🧾", layout="wide")

st.title("🧾 Purchased Invoice Entry System")

# Google Apps Script Web App Endpoint, Sheet ID & Root Shared Drive Folder ID
WEB_APP_URL = "https://script.google.com/macros/s/AKfycbyOhnkbEa7JHQk49LAH1xg4PXMzeMVwPDfesMbOxeOvsDjcOjL7dEXYBGRymn-Sx6MKkQ/exec"
SPREADSHEET_ID = "1PCJ3BWAj6Wz1N-55XpuWltvfvYd7KD1q194D3N7MzIg"
WORKSHEET_NAME = "Purchase_Invoice_Log"

# Root Folder ID from your father's Google Drive (shared with your Service Account email)
SHARED_DRIVE_FOLDER_ID = "15JHQ9jS0EmlmqKnY943eVdUDwD26b1X5"

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.readonly",
]

COMPANY_LIST = [
    "Select Company",
    "KALIKA PRESS PVT. LTD.",
    "P.S.INDUSTRIES",
    "New Subir Paper Mart",
    "Reflection Papers Pvt. Ltd.",
    "RIPCO TRADERS PVT. LTD.",
    "Super  Adhesives",
    "Calcutta Carton Company",
    "KRISHNA TRADERS",
    "Sanjay Sales Corporation",
    "Others"
]

PRODUCT_CATEGORY_OPTIONS = [
    "Select Category",
    "Goods",
    "Service",
    "Others"
]

UNIT_OPTIONS = ["per kg", "per pcs", "per gross", "per ream", "per box", "per pkt", "per roll", "Others"]
GST_PERCENTAGE_OPTIONS = [0.0, 5.0, 12.0, 18.0, 28.0]

# ======================================================
# Google Sheets & Shared Google Drive Connectors
# ======================================================
@st.cache_resource(ttl=3600)
def get_google_clients():
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"], scopes=SCOPES
    )
    gs_client = gspread.authorize(creds)
    sheet = gs_client.open_by_key(SPREADSHEET_ID).worksheet(WORKSHEET_NAME)
    drive_service = build("drive", "v3", credentials=creds)
    return sheet, drive_service

purchase_sheet, drive_service = get_google_clients()

@st.cache_data(ttl=15)
def load_history_df():
    raw_data = purchase_sheet.get_all_values()
    if len(raw_data) > 1:
        return pd.DataFrame(raw_data[1:], columns=raw_data[0])
    return pd.DataFrame()

@st.cache_data(ttl=30)
def list_drive_folder_contents(folder_id):
    """Lists both subfolders and PDF/Image files inside a given Google Drive folder."""
    if not folder_id or folder_id == "PASTE_YOUR_SHARED_FOLDER_ID_HERE":
        return [], []
    try:
        folder_query = (
            f"'{folder_id}' in parents and trashed = false and "
            "mimeType = 'application/vnd.google-apps.folder'"
        )
        folder_res = drive_service.files().list(
            q=folder_query,
            fields="files(id, name)",
            orderBy="name asc",
            pageSize=100,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        subfolders = folder_res.get("files", [])

        file_query = (
            f"'{folder_id}' in parents and trashed = false and "
            "(mimeType='application/pdf' or mimeType contains 'image/')"
        )
        file_res = drive_service.files().list(
            q=file_query,
            fields="files(id, name, mimeType, webViewLink, createdTime)",
            orderBy="createdTime desc",
            pageSize=100,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        files = file_res.get("files", [])

        return subfolders, files
    except Exception as e:
        st.error(f"Could not read Google Drive folder: {e}")
        return [], []

def download_drive_file_bytes(file_id):
    request = drive_service.files().get_media(fileId=file_id, supportsAllDrives=True)
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return buffer.getvalue()

# ======================================================
# Free Local OCR Extractor (Tesseract + PyMuPDF)
# ======================================================
def preprocess_and_ocr_image(pil_img):
    gray = ImageOps.grayscale(pil_img)
    gray = ImageOps.autocontrast(gray)
    return pytesseract.image_to_string(gray, config="--oem 3 --psm 6")

def extract_text_from_scan(file_bytes, mime_type):
    if "pdf" in mime_type.lower():
        doc = fitz.open(stream=file_bytes, filetype="pdf")
        full_text = ""
        for page in doc:
            page_text = page.get_text("text").strip()
            if len(page_text) > 30:
                full_text += page_text + "\n"
            else:
                pix = page.get_pixmap(dpi=250)
                img = Image.open(io.BytesIO(pix.tobytes("png")))
                full_text += preprocess_and_ocr_image(img
