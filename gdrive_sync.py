# -*- coding: utf-8 -*-
import io
from typing import List, Tuple
from google.oauth2.credentials import Credentials
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

SCOPES = ["https://www.googleapis.com/auth/drive"]


def upload_bundle_to_drive(
    client_id: str,
    client_secret: str,
    refresh_token: str,
    parent_folder_id: str,
    bundle_folder_name: str,
    files_to_upload: List[Tuple[str, bytes, str]],
) -> dict:
    """
    Tạo 1 folder con bên trong `parent_folder_id` trên Google Drive cá nhân
    và upload toàn bộ file (Dự toán, ảnh scan, Excel kết quả) vào đó.
    Trả về dict gồm folder_id, folder_url, uploaded_files.
    """
    creds = Credentials(
        token=None,
        refresh_token=refresh_token,
        token_uri="https://oauth2.googleapis.com/token",
        client_id=client_id,
        client_secret=client_secret,
        scopes=SCOPES,
    )
    creds.refresh(Request())

    service = build("drive", "v3", credentials=creds, cache_discovery=False)

    folder_meta = {
        "name": bundle_folder_name,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent_folder_id],
    }
    created_folder = (
        service.files()
        .create(body=folder_meta, fields="id, webViewLink")
        .execute()
    )
    folder_id = created_folder["id"]
    folder_url = created_folder.get(
        "webViewLink", f"https://drive.google.com/drive/folders/{folder_id}"
    )

    uploaded = []
    for fname, fbytes, mime in files_to_upload:
        media = MediaIoBaseUpload(
            io.BytesIO(fbytes),
            mimetype=mime or "application/octet-stream",
            resumable=False,
        )
        file_meta = {"name": fname, "parents": [folder_id]}
        f_res = (
            service.files()
            .create(body=file_meta, media_body=media, fields="id, name")
            .execute()
        )
        uploaded.append(f_res["name"])

    return {
        "folder_id": folder_id,
        "folder_url": folder_url,
        "uploaded_files": uploaded,
    }
