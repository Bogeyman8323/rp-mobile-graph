# onedrive_io.py
import requests
import streamlit as st

GRAPH_ROOT = "https://graph.microsoft.com/v1.0"

class GraphClient:
    def __init__(self, access_token: str):
        self.access_token = access_token
        self.session = requests.Session()
        self.session.headers.update({
            "Authorization": f"Bearer {access_token}",
        })

    # --------- OneDrive (My Drive) ---------
    def me_drive(self):
        r = self.session.get(f"{GRAPH_ROOT}/me/drive")
        r.raise_for_status()
        return r.json()

    def download_by_path(self, drive_id: str, path: str) -> bytes:
        # GET /drives/{drive-id}/root:/{item-path}:/content
        url = f"{GRAPH_ROOT}/drives/{drive_id}/root:/{path}:/content"
        r = self.session.get(url)
        r.raise_for_status()
        return r.content

    def upload_small_by_path(self, drive_id: str, path: str, content: bytes):
        # PUT content (<= 250 MB)
        url = f"{GRAPH_ROOT}/drives/{drive_id}/root:/{path}:/content"
        r = self.session.put(url, data=content)
        r.raise_for_status()
        return r.json()

    # --------- SharePoint (Site + Drive/Library) ---------
    def get_site_by_path(self, hostname: str, site_path: str):
        # GET /sites/{hostname}:/sites/{site_path}
        url = f"{GRAPH_ROOT}/sites/{hostname}:/sites/{site_path}"
        r = self.session.get(url)
        r.raise_for_status()
        return r.json()

    def list_site_drives(self, site_id: str):
        # GET /sites/{site-id}/drives
        url = f"{GRAPH_ROOT}/sites/{site_id}/drives"
        r = self.session.get(url)
        r.raise_for_status()
        return r.json().get('value', [])
