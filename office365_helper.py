"""
Office 365 Helper - Microsoft Graph API client for OneDrive, SharePoint,
Word, Excel, and PowerPoint operations.

Requirements:
    pip install msal requests openpyxl python-docx python-pptx

Environment variables:
    MS_CLIENT_ID     - Azure AD App Registration client ID
    MS_CLIENT_SECRET - Azure AD App Registration client secret
    MS_TENANT_ID     - Azure AD tenant ID
"""

import os
import json
import msal
import requests

GRAPH_BASE = "https://graph.microsoft.com/v1.0"


class GraphClient:
    """Microsoft Graph API client with automatic token management."""

    def __init__(self, client_id=None, client_secret=None, tenant_id=None):
        self.client_id = client_id or os.environ["MS_CLIENT_ID"]
        self.client_secret = client_secret or os.environ["MS_CLIENT_SECRET"]
        self.tenant_id = tenant_id or os.environ["MS_TENANT_ID"]
        self.authority = f"https://login.microsoftonline.com/{self.tenant_id}"
        self.scopes = ["https://graph.microsoft.com/.default"]
        self._app = msal.ConfidentialClientApplication(
            self.client_id,
            authority=self.authority,
            client_credential=self.client_secret,
        )
        self._token = None

    def _get_token(self):
        result = self._app.acquire_token_silent(self.scopes, account=None)
        if not result:
            result = self._app.acquire_token_for_client(scopes=self.scopes)
        if "access_token" not in result:
            raise RuntimeError(f"Authentication failed: {result.get('error_description', 'Unknown error')}")
        self._token = result["access_token"]
        return self._token

    def _headers(self):
        return {"Authorization": f"Bearer {self._get_token()}", "Content-Type": "application/json"}

    def _get(self, path, params=None):
        resp = requests.get(f"{GRAPH_BASE}{path}", headers=self._headers(), params=params)
        resp.raise_for_status()
        return resp.json()

    def _post(self, path, data=None, files=None, headers_override=None):
        headers = headers_override or self._headers()
        if not headers_override:
            headers["Authorization"] = f"Bearer {self._get_token()}"
        resp = requests.post(f"{GRAPH_BASE}{path}", headers=headers, json=data, files=files)
        resp.raise_for_status()
        return resp.json() if resp.content else None

    def _put(self, path, data=None, content=None, content_type=None):
        headers = self._headers()
        if content_type:
            headers["Content-Type"] = content_type
        resp = requests.put(
            f"{GRAPH_BASE}{path}",
            headers=headers,
            json=data if not content else None,
            data=content,
        )
        resp.raise_for_status()
        return resp.json() if resp.content else None

    def _delete(self, path):
        resp = requests.delete(f"{GRAPH_BASE}{path}", headers=self._headers())
        resp.raise_for_status()

    def _patch(self, path, data):
        resp = requests.patch(f"{GRAPH_BASE}{path}", headers=self._headers(), json=data)
        resp.raise_for_status()
        return resp.json() if resp.content else None

    # ── OneDrive Operations ──────────────────────────────────────────

    def list_files(self, user_id, folder_path="/"):
        """List files in a user's OneDrive folder."""
        if folder_path == "/":
            return self._get(f"/users/{user_id}/drive/root/children")
        return self._get(f"/users/{user_id}/drive/root:/{folder_path}:/children")

    def upload_file(self, user_id, local_path, remote_path):
        """Upload a file to OneDrive (files < 4MB)."""
        with open(local_path, "rb") as f:
            content = f.read()
        headers = self._headers()
        headers["Content-Type"] = "application/octet-stream"
        resp = requests.put(
            f"{GRAPH_BASE}/users/{user_id}/drive/root:/{remote_path}:/content",
            headers=headers,
            data=content,
        )
        resp.raise_for_status()
        return resp.json()

    def download_file(self, user_id, remote_path, local_path):
        """Download a file from OneDrive to local."""
        meta = self._get(f"/users/{user_id}/drive/root:/{remote_path}")
        download_url = meta.get("@microsoft.graph.downloadUrl")
        if not download_url:
            raise RuntimeError("No download URL available")
        resp = requests.get(download_url)
        resp.raise_for_status()
        with open(local_path, "wb") as f:
            f.write(resp.content)
        return local_path

    def search_files(self, user_id, query):
        """Search files in OneDrive."""
        return self._get(f"/users/{user_id}/drive/root/search(q='{query}')")

    def create_sharing_link(self, user_id, item_id, link_type="view", scope="anonymous"):
        """Create a sharing link for a file."""
        return self._post(
            f"/users/{user_id}/drive/items/{item_id}/createLink",
            {"type": link_type, "scope": scope},
        )

    def delete_file(self, user_id, item_id):
        """Delete a file or folder from OneDrive."""
        self._delete(f"/users/{user_id}/drive/items/{item_id}")

    def copy_file(self, user_id, item_id, dest_folder_id, new_name=None):
        """Copy a file to another folder."""
        body = {"parentReference": {"id": dest_folder_id}}
        if new_name:
            body["name"] = new_name
        return self._post(f"/users/{user_id}/drive/items/{item_id}/copy", body)

    def move_file(self, user_id, item_id, dest_folder_id, new_name=None):
        """Move a file to another folder."""
        body = {"parentReference": {"id": dest_folder_id}}
        if new_name:
            body["name"] = new_name
        return self._patch(f"/users/{user_id}/drive/items/{item_id}", body)

    # ── SharePoint Operations ────────────────────────────────────────

    def list_sharepoint_sites(self, search_query=""):
        """Search SharePoint sites."""
        return self._get(f"/sites?search={search_query}")

    def list_sharepoint_files(self, site_id, drive_id=None, folder_path="/"):
        """List files in a SharePoint document library."""
        if not drive_id:
            drives = self._get(f"/sites/{site_id}/drives")
            drive_id = drives["value"][0]["id"]
        if folder_path == "/":
            return self._get(f"/drives/{drive_id}/root/children")
        return self._get(f"/drives/{drive_id}/root:/{folder_path}:/children")

    # ── Excel Operations (Cloud) ─────────────────────────────────────

    def excel_read_range(self, user_id, item_id, sheet_name, cell_range):
        """Read a range of cells from an Excel workbook in OneDrive."""
        return self._get(
            f"/users/{user_id}/drive/items/{item_id}/workbook/worksheets/{sheet_name}/range(address='{cell_range}')"
        )

    def excel_update_range(self, user_id, item_id, sheet_name, cell_range, values):
        """Update a range of cells in an Excel workbook. values is a 2D list."""
        return self._patch(
            f"/users/{user_id}/drive/items/{item_id}/workbook/worksheets/{sheet_name}/range(address='{cell_range}')",
            {"values": values},
        )

    def excel_list_sheets(self, user_id, item_id):
        """List worksheets in an Excel workbook."""
        return self._get(f"/users/{user_id}/drive/items/{item_id}/workbook/worksheets")

    def excel_add_sheet(self, user_id, item_id, sheet_name):
        """Add a new worksheet."""
        return self._post(
            f"/users/{user_id}/drive/items/{item_id}/workbook/worksheets",
            {"name": sheet_name},
        )

    # ── Word / PDF Export ────────────────────────────────────────────

    def export_to_pdf(self, user_id, item_id, local_path):
        """Export a Word document to PDF via Graph API."""
        headers = self._headers()
        resp = requests.get(
            f"{GRAPH_BASE}/users/{user_id}/drive/items/{item_id}/content?format=pdf",
            headers=headers,
        )
        resp.raise_for_status()
        with open(local_path, "wb") as f:
            f.write(resp.content)
        return local_path


def get_graph_client(**kwargs):
    """Create and return a configured GraphClient instance."""
    return GraphClient(**kwargs)


# ── Local Document Helpers ───────────────────────────────────────────


def create_word_document(path, paragraphs=None, title=None):
    """Create a Word document locally using python-docx."""
    from docx import Document

    doc = Document()
    if title:
        doc.add_heading(title, level=0)
    for p in paragraphs or []:
        if isinstance(p, dict):
            doc.add_heading(p.get("heading", ""), level=p.get("level", 1))
        else:
            doc.add_paragraph(str(p))
    doc.save(path)
    return path


def read_word_document(path):
    """Read text content from a Word document."""
    from docx import Document

    doc = Document(path)
    return [p.text for p in doc.paragraphs]


def create_excel_workbook(path, sheets=None):
    """Create an Excel workbook locally using openpyxl.

    sheets: dict of {sheet_name: [[row1], [row2], ...]}
    """
    from openpyxl import Workbook

    wb = Workbook()
    first = True
    for name, rows in (sheets or {"Sheet1": []}).items():
        ws = wb.active if first else wb.create_sheet(name)
        if first:
            ws.title = name
            first = False
        for row in rows:
            ws.append(row)
    wb.save(path)
    return path


def read_excel_workbook(path, sheet_name=None):
    """Read data from an Excel workbook."""
    from openpyxl import load_workbook

    wb = load_workbook(path, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.active
    return [[cell.value for cell in row] for row in ws.iter_rows()]


def create_powerpoint(path, slides=None, title=None):
    """Create a PowerPoint presentation locally using python-pptx.

    slides: list of dicts with keys 'title' and 'content'
    """
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()
    if title:
        layout = prs.slide_layouts[0]  # Title slide
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = title
    for s in slides or []:
        layout = prs.slide_layouts[1]  # Title and Content
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = s.get("title", "")
        body = slide.placeholders[1]
        body.text = s.get("content", "")
    prs.save(path)
    return path


def read_powerpoint(path):
    """Read text content from a PowerPoint presentation."""
    from pptx import Presentation

    prs = Presentation(path)
    result = []
    for i, slide in enumerate(prs.slides):
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                texts.append(shape.text_frame.text)
        result.append({"slide": i + 1, "texts": texts})
    return result
