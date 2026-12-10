import os
import types
from pathlib import Path
from tkinter import TclError, messagebox

import customtkinter as ctk
from dotenv import load_dotenv
from PIL import Image

BASE_DIR = Path(__file__).resolve().parent
ASSET_DIR = BASE_DIR / "Asset"
UNIVERSITY_LOGO_PATH = ASSET_DIR / "IMU_University_Malaysia_Logo.png"
WINDOW_ICON_PATH = ASSET_DIR / "IMU_Logo_Icon.ico"
# This standalone app accepts AWS credentials only from its local .env file.
os.environ.pop("AWS_ACCESS_KEY_ID", None)
os.environ.pop("AWS_SECRET_ACCESS_KEY", None)
load_dotenv(dotenv_path=BASE_DIR / ".env", override=True)

BG_COLOR = "#F3F7FB"
SIDEBAR_COLOR = "#EDF3F9"
SURFACE_COLOR = "#FFFFFF"
TEXT_PRIMARY = "#1D2939"
TEXT_SECONDARY = "#526173"
PRIMARY = "#0B5CAD"
PRIMARY_HOVER = "#084B8A"
SOFT_BLUE = "#EAF3FC"
SOFT_BLUE_HOVER = "#DCEBFA"
SOFT_BLUE_TEXT = "#0B3A67"
BORDER_COLOR = "#D8E2ED"
SUCCESS = "#1F7A4D"
WARNING = "#8A4B00"


_PROCESSOR_SOURCE = r'''
import customtkinter as ctk
from tkinter import TclError, messagebox, filedialog
import pandas as pd
from pathlib import Path
import numpy as np
import json
from datetime import datetime
import boto3


def aws_credentials_available():
    return all(os.getenv(name, "").strip() for name in ("AWS_ACCESS_KEY_ID", "AWS_SECRET_ACCESS_KEY"))


def require_aws_credentials():
    missing = [name for name in ("AWS_ACCESS_KEY_ID", "AWS_SECRET_ACCESS_KEY") if not os.getenv(name, "").strip()]
    if missing:
        raise RuntimeError(
            "AWS credentials are missing. Add AWS_ACCESS_KEY_ID and AWS_SECRET_ACCESS_KEY "
            "to the .env file beside this standalone script."
        )
import threading
import queue
import os
import re
from urllib import error, parse, request
from io import BytesIO

S3_BUCKET = "prod-bronze-erms"
S3_KEY = "latest/MM_Combined.parquet"
LOCAL_S3_DIR = Path("S3_Downloaded")
LOCAL_S3_FILE = LOCAL_S3_DIR / "MM_Combined.parquet"
OUTPUT_BASE_DIR = os.path.join(os.path.expanduser("~"), "Desktop", "Output Mentor Mentee Files")
SETTINGS_DIR = Path(os.getenv("LOCALAPPDATA", str(Path.home()))) / "MentorMenteeStandalone"
SETTINGS_FILE = SETTINGS_DIR / "settings.json"
WINDOW_ICON_PATH = Path(__file__).resolve().parent / "IMU_Logo_Icon.ico"

BROADSHET_RANK = {
    'Broadsheet not calculated': -1,
    'Initial Broadsheet': 0,
    'Post BOE Initial Broadsheet': 1,
    'Final Broadsheet': 2,
    'Post BOE Final Broadsheet': 3
}

FAIL_GRADES = ['C-', 'D+', 'D', 'D-', 'F']
PASS_GRADES = ['A', 'A-', 'B+', 'B', 'B-', 'C+', 'C']

AWS_REGION = "ap-southeast-1"
GRAPH_API_BASE_URL = "https://graph.microsoft.com/v1.0"
MANUAL_SHAREPOINT_LIBRARY_URL = "https://studentimuedu.sharepoint.com/teams/MMInterimFix/Shared%20Documents/Forms/AllItems.aspx?sortField=Modified&isAscending=false&viewid=db16efb4%2D7086%2D4b9b%2D920b%2D4c6b58563b09&newTargetListUrl=%2Fteams%2FMMInterimFix%2FShared%20Documents&viewpath=%2Fteams%2FMMInterimFix%2FShared%20Documents%2FForms%2FAllItems%2Easpx"
BG_COLOR = "#F3F7FB"
SOFT_BLUE = "#EAF3FC"
SOFT_BLUE_HOVER = "#DCEBFA"
SOFT_BLUE_TEXT = "#0B3A67"
CARD_BG = "#FFFFFF"
CARD_BORDER = "#D8E2ED"
INPUT_BG = "#F6F8FB"
INPUT_BORDER = "#7F8C99"
TEXT_PRIMARY = "#1D2939"
TEXT_SECONDARY = "#526173"
PRIMARY = "#0B5CAD"
PRIMARY_HOVER = "#084B8A"
SUCCESS = "#1F7A4D"
SUCCESS_HOVER = "#17633E"
WARNING = "#8A4B00"

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


class SharePointGraphClient:
    def __init__(self, tenant_id, client_id, client_secret, drive_id, folder_path, site_id=""):
        self.tenant_id = str(tenant_id or "").strip()
        self.client_id = str(client_id or "").strip()
        self.client_secret = str(client_secret or "").strip()
        self.drive_id = str(drive_id or "").strip()
        self.folder_path = self._normalize_folder_path(folder_path)
        self.site_id = str(site_id or "").strip()

    @staticmethod
    def _normalize_folder_path(folder_path):
        value = str(folder_path or "").strip().replace("\\", "/")
        return value.strip("/")

    def _token_url(self):
        return f"https://login.microsoftonline.com/{self.tenant_id}/oauth2/v2.0/token"

    def _request_json(self, method, url, headers=None, data=None, allow_statuses=None):
        req = request.Request(url, method=method)
        for key, value in (headers or {}).items():
            req.add_header(key, value)
        payload = data
        if isinstance(data, str):
            payload = data.encode("utf-8")
        try:
            with request.urlopen(req, data=payload, timeout=60) as response:
                body = response.read()
        except error.HTTPError as exc:
            if allow_statuses and exc.code in allow_statuses:
                return None
            body = exc.read().decode("utf-8", errors="replace")
            try:
                details = json.loads(body)
                message = details.get("error", {}).get("message") or details.get("error_description") or body
            except Exception:
                message = body or str(exc)
            raise RuntimeError(f"{method} {url} failed: {message}") from exc
        except error.URLError as exc:
            raise RuntimeError(f"Network error while calling Microsoft Graph: {exc.reason}") from exc

        if not body:
            return {}
        try:
            return json.loads(body.decode("utf-8"))
        except Exception:
            return {}

    def _request_bytes(self, method, url, headers=None, data=None):
        req = request.Request(url, method=method)
        for key, value in (headers or {}).items():
            req.add_header(key, value)
        try:
            with request.urlopen(req, data=data, timeout=120) as response:
                return response.read()
        except error.HTTPError as exc:
            body = exc.read().decode("utf-8", errors="replace")
            try:
                details = json.loads(body)
                message = details.get("error", {}).get("message") or body
            except Exception:
                message = body or str(exc)
            raise RuntimeError(f"{method} {url} failed: {message}") from exc
        except error.URLError as exc:
            raise RuntimeError(f"Network error while uploading to Microsoft Graph: {exc.reason}") from exc

    def get_access_token(self):
        payload = parse.urlencode(
            {
                "client_id": self.client_id,
                "client_secret": self.client_secret,
                "scope": "https://graph.microsoft.com/.default",
                "grant_type": "client_credentials",
            }
        )
        response = self._request_json(
            "POST",
            self._token_url(),
            headers={"Content-Type": "application/x-www-form-urlencoded"},
            data=payload,
        )
        token = response.get("access_token", "").strip()
        if not token:
            raise RuntimeError("Microsoft Graph did not return an access token.")
        return token

    def _auth_headers(self, access_token, extra_headers=None):
        headers = {"Authorization": f"Bearer {access_token}"}
        if extra_headers:
            headers.update(extra_headers)
        return headers

    def get_folder_metadata(self, access_token):
        encoded_path = parse.quote(self.folder_path)
        if encoded_path:
            url = f"{GRAPH_API_BASE_URL}/drives/{parse.quote(self.drive_id)}/root:/{encoded_path}"
        else:
            url = f"{GRAPH_API_BASE_URL}/drives/{parse.quote(self.drive_id)}/root"
        return self._request_json("GET", url, headers=self._auth_headers(access_token))

    def get_item_metadata(self, access_token, item_path):
        item_path = self._normalize_folder_path(item_path)
        encoded_path = parse.quote(item_path)
        if encoded_path:
            url = f"{GRAPH_API_BASE_URL}/drives/{parse.quote(self.drive_id)}/root:/{encoded_path}"
        else:
            url = f"{GRAPH_API_BASE_URL}/drives/{parse.quote(self.drive_id)}/root"
        return self._request_json("GET", url, headers=self._auth_headers(access_token), allow_statuses={404})

    def create_folder(self, access_token, folder_name, parent_path=""):
        folder_name = str(folder_name or "").strip()
        parent_path = self._normalize_folder_path(parent_path)
        if not folder_name:
            raise RuntimeError("SharePoint folder name cannot be empty.")

        if parent_path:
            url = f"{GRAPH_API_BASE_URL}/drives/{parse.quote(self.drive_id)}/root:/{parse.quote(parent_path)}:/children"
        else:
            url = f"{GRAPH_API_BASE_URL}/drives/{parse.quote(self.drive_id)}/root/children"

        payload = json.dumps(
            {
                "name": folder_name,
                "folder": {},
                "@microsoft.graph.conflictBehavior": "fail",
            }
        )
        return self._request_json(
            "POST",
            url,
            headers=self._auth_headers(access_token, {"Content-Type": "application/json"}),
            data=payload,
            allow_statuses={409},
        )

    def ensure_run_folder(self, access_token, folder_name):
        base_path = self.folder_path
        target_path = "/".join(part for part in (base_path, self._normalize_folder_path(folder_name)) if part)
        existing = self.get_item_metadata(access_token, target_path)
        if existing:
            return {
                "item_id": existing.get("id", ""),
                "web_url": existing.get("webUrl", ""),
                "path": target_path,
                "name": existing.get("name", folder_name),
            }

        created = self.create_folder(access_token, folder_name, parent_path=base_path)
        if not created:
            existing = self.get_item_metadata(access_token, target_path)
            if not existing:
                raise RuntimeError(f"Could not create or resolve SharePoint folder: {target_path}")
            created = existing

        return {
            "item_id": created.get("id", ""),
            "web_url": created.get("webUrl", ""),
            "path": target_path,
            "name": created.get("name", folder_name),
        }

    def upload_file(self, access_token, file_path, parent_folder_path=""):
        file_path = Path(file_path)
        if not file_path.exists():
            raise RuntimeError(f"Local file not found: {file_path}")

        parent_folder_path = self._normalize_folder_path(parent_folder_path)
        if parent_folder_path:
            target_path = f"{parent_folder_path}/{file_path.name}"
        else:
            target_path = file_path.name
        encoded_target_path = parse.quote(target_path)
        url = (
            f"{GRAPH_API_BASE_URL}/drives/{parse.quote(self.drive_id)}/root:/{encoded_target_path}:/content"
            "?@microsoft.graph.conflictBehavior=replace"
        )
        file_bytes = file_path.read_bytes()
        self._request_bytes(
            "PUT",
            url,
            headers=self._auth_headers(
                access_token,
                {
                    "Content-Type": "application/octet-stream",
                    "Content-Length": str(len(file_bytes)),
                },
            ),
            data=file_bytes,
        )
        metadata = self.get_item_metadata(access_token, target_path) or {}
        return {
            "filename": file_path.name,
            "sharepoint_path": target_path,
            "web_url": metadata.get("webUrl", ""),
            "item_id": metadata.get("id", ""),
        }

    def invite_users_to_item(self, access_token, item_id, emails, require_sign_in=True, send_invitation=False, roles=None):
        normalized_emails = [str(email).strip() for email in emails if str(email).strip()]
        if not normalized_emails:
            return {"granted_count": 0, "failed_count": 0, "errors": []}
        if not item_id:
            raise RuntimeError("SharePoint item ID is required for sharing.")

        payload = json.dumps(
            {
                "requireSignIn": bool(require_sign_in),
                "sendInvitation": bool(send_invitation),
                "roles": roles or ["write"],
                "recipients": [{"email": email} for email in normalized_emails],
            }
        )
        url = f"{GRAPH_API_BASE_URL}/drives/{parse.quote(self.drive_id)}/items/{parse.quote(item_id)}/invite"
        try:
            response = self._request_json(
                "POST",
                url,
                headers=self._auth_headers(access_token, {"Content-Type": "application/json"}),
                data=payload,
            )
            permissions = response.get("value", []) if isinstance(response, dict) else []
            granted_count = len(permissions) if permissions else len(normalized_emails)
            return {"granted_count": granted_count, "failed_count": 0, "errors": []}
        except Exception as exc:
            return {
                "granted_count": 0,
                "failed_count": len(normalized_emails),
                "errors": [str(exc)],
            }


class SettingsManager:
    def __init__(self, settings_path=SETTINGS_FILE):
        self.settings_path = Path(settings_path)
        self.data = self._load()

    def _default_download_dir(self):
        return str((Path.cwd() / LOCAL_S3_DIR).resolve())

    def _default_output_base_dir(self):
        return os.path.join(os.path.expanduser("~"), "Desktop", "Output Mentor Mentee Files")

    def _default_runtime_settings(self):
        return {
            "download_dir": self._default_download_dir(),
            "s3_bucket": S3_BUCKET,
            "s3_key": S3_KEY,
            "output_base_dir": self._default_output_base_dir(),
            "aws_region": AWS_REGION,
            "last_downloaded_file": "",
            "sharepoint_enabled": False,
            "hide_sharepoint_features": False,
            "tenant_id": "",
            "client_id": "",
            "client_secret": "",
            "site_id": "",
            "document_library_drive_id": "",
            "sharepoint_folder_path": "",
        }

    def _load(self):
        try:
            if not self.settings_path.exists():
                return {}
            with self.settings_path.open("r", encoding="utf-8") as fh:
                data = json.load(fh)
            return data if isinstance(data, dict) else {}
        except Exception:
            return {}

    def _save(self):
        try:
            self.settings_path.parent.mkdir(parents=True, exist_ok=True)
            with self.settings_path.open("w", encoding="utf-8") as fh:
                json.dump(self.data, fh, indent=2)
        except Exception:
            pass

    def get_section(self, section_name):
        value = self.data.get(section_name, {})
        return value if isinstance(value, dict) else {}

    def update_section(self, section_name, values):
        self.data[section_name] = values if isinstance(values, dict) else {}
        self._save()

    def get_selected_tab(self, default="ICA"):
        value = self.data.get("_app", {}).get("selected_tab", default)
        return value if isinstance(value, str) else default

    def set_selected_tab(self, tab_name):
        app_section = self.data.setdefault("_app", {})
        if app_section.get("selected_tab") == tab_name:
            return
        app_section["selected_tab"] = tab_name
        self._save()

    def get_runtime_settings(self):
        runtime = self.data.get("_runtime", {})
        if not isinstance(runtime, dict):
            runtime = {}
        defaults = self._default_runtime_settings()
        saved_download_dir = str(runtime.get("download_dir", defaults["download_dir"])).strip() or defaults["download_dir"]
        if not Path(saved_download_dir).exists():
            saved_download_dir = defaults["download_dir"]
        saved_output_base = str(runtime.get("output_base_dir", defaults["output_base_dir"])).strip() or defaults["output_base_dir"]
        if not Path(saved_output_base).exists():
            saved_output_base = defaults["output_base_dir"]
        last_downloaded_file = str(runtime.get("last_downloaded_file", "")).strip()
        if last_downloaded_file and not Path(last_downloaded_file).exists():
            last_downloaded_file = ""
        return {
            "download_dir": saved_download_dir,
            "s3_bucket": str(runtime.get("s3_bucket", defaults["s3_bucket"])).strip() or defaults["s3_bucket"],
            "s3_key": str(runtime.get("s3_key", defaults["s3_key"])).strip() or defaults["s3_key"],
            "output_base_dir": saved_output_base,
            "aws_region": str(runtime.get("aws_region", defaults["aws_region"])).strip() or defaults["aws_region"],
            "last_downloaded_file": last_downloaded_file,
            "sharepoint_enabled": bool(runtime.get("sharepoint_enabled", defaults["sharepoint_enabled"])),
            "hide_sharepoint_features": bool(runtime.get("hide_sharepoint_features", defaults["hide_sharepoint_features"])),
            "tenant_id": str(runtime.get("tenant_id", defaults["tenant_id"])).strip(),
            "client_id": str(runtime.get("client_id", defaults["client_id"])).strip(),
            "client_secret": str(runtime.get("client_secret", defaults["client_secret"])).strip(),
            "site_id": str(runtime.get("site_id", defaults["site_id"])).strip(),
            "document_library_drive_id": str(runtime.get("document_library_drive_id", defaults["document_library_drive_id"])).strip(),
            "sharepoint_folder_path": str(runtime.get("sharepoint_folder_path", defaults["sharepoint_folder_path"])).strip(),
        }

    def update_runtime_settings(self, values):
        current = self.get_runtime_settings()
        current.update(values if isinstance(values, dict) else {})
        self.data["_runtime"] = current
        self._save()

    def reset_runtime_settings(self):
        self.data["_runtime"] = self._default_runtime_settings()
        self._save()

    def set_last_downloaded_file(self, file_path):
        current = self.get_runtime_settings()
        current["last_downloaded_file"] = str(file_path).strip() if file_path else ""
        self.data["_runtime"] = current
        self._save()

    def clear_saved_filters(self):
        for section_name in ("ICA", "EOS", "MasterData"):
            self.data.pop(section_name, None)
        self._save()


class BaseFilterFrame(ctk.CTkScrollableFrame):
    def __init__(self, master):
        super().__init__(master, fg_color="transparent")
        self.grid_columnconfigure(0, weight=1)
        self.log_queue = queue.Queue()
        self.running = False
        self.last_run_params = None
        self.last_output_dir = None
        self._output_base = self._get_default_output_base()
        self.after(100, self._process_log_queue)

    @property
    def settings_manager(self):
        return self.winfo_toplevel().settings_manager

    @property
    def runtime_settings(self):
        return self.winfo_toplevel().get_runtime_settings()

    def _notify_generation_complete(self, output_dir, mode, metadata=None):
        """Notify an embedding application that a run produced output files."""
        callback = getattr(self.winfo_toplevel(), "on_generation_complete", None)
        if not callable(callback):
            return
        self.after(
            0,
            callback,
            str(output_dir),
            mode,
            metadata if isinstance(metadata, dict) else {},
        )

    def _load_saved_values(self):
        if not hasattr(self, "settings_key"):
            return {}
        saved = self.settings_manager.get_section(self.settings_key)
        return saved if isinstance(saved, dict) else {}

    def _save_current_values(self):
        if not hasattr(self, "settings_key"):
            return
        self.settings_manager.update_section(self.settings_key, self._get_persisted_values())

    def _get_persisted_values(self):
        return {}

    def _restore_saved_state(self):
        return

    def _restore_common_run_state(self, values, required_keys):
        if all(str(values.get(key, "")).strip() for key in required_keys):
            self.last_run_params = tuple(str(values[key]).strip() for key in required_keys)
            self.rerun_btn.grid()


    def _make_header(self, title, subtitle):
        header = ctk.CTkLabel(
            self, text=title,
            font=ctk.CTkFont(family="Segoe UI", size=25, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w",
        )
        header.grid(row=0, column=0, padx=40, pady=(20, 3), sticky="ew")

        subtitle_label = ctk.CTkLabel(
            self, text=subtitle,
            font=ctk.CTkFont(family="Segoe UI", size=13),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
        )
        subtitle_label.grid(row=1, column=0, padx=40, pady=(0, 14), sticky="ew")

    def _make_section_title(self, parent, row, title, subtitle=None, pady=(16, 8)):
        label = ctk.CTkLabel(
            parent, text=title,
            font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"),
            text_color=TEXT_PRIMARY, anchor="w"
        )
        label.grid(row=row, column=0, columnspan=3, padx=20, pady=pady, sticky="w")
        return row + 1

    def _add_helper_text(self, parent, row, text):
        helper = ctk.CTkLabel(
            parent, text=text,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY, anchor="w", justify="left",
            wraplength=500
        )
        helper.grid(row=row, column=1, padx=(0, 20), pady=(1, 5), sticky="w")

    def _add_full_width_helper_text(self, parent, row, text):
        helper = ctk.CTkLabel(
            parent, text=text,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY, anchor="w", justify="left",
            wraplength=620
        )
        helper.grid(row=row, column=0, columnspan=2, padx=20, pady=(1, 5), sticky="w")

    def _set_entry_value(self, entry, value):
        state = entry.cget("state")
        if state != "normal":
            entry.configure(state="normal")
        entry.delete(0, "end")
        entry.insert(0, value)
        if state != "normal":
            entry.configure(state=state)

    def _browse_output_folder(self):
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self._set_entry_value(self.output_entry, path)

    def _get_default_output_base(self):
        return self.runtime_settings["output_base_dir"]

    def _resolve_saved_output_folder(self, saved_output_folder):
        saved_output_folder = str(saved_output_folder or "").strip()
        if saved_output_folder and os.path.exists(saved_output_folder):
            return saved_output_folder
        return None

    def _open_output_folder(self):
        output_path = self.last_output_dir or self.output_entry.get().strip()
        if not output_path:
            messagebox.showinfo("Output Folder", "No output folder is available yet.")
            return
        if not os.path.exists(output_path):
            messagebox.showerror("Output Folder", f"Folder not found:\n{output_path}")
            return
        os.startfile(output_path)

    def _get_local_s3_dir(self):
        return Path(self.runtime_settings["download_dir"])

    def _get_local_s3_file(self):
        return self._get_local_s3_dir() / LOCAL_S3_FILE.name

    def _mark_last_downloaded_file(self, file_path):
        try:
            self.settings_manager.set_last_downloaded_file(str(file_path))
        except Exception:
            pass

    def _create_s3_client(self):
        runtime = self.runtime_settings
        require_aws_credentials()
        return boto3.client("s3", region_name=runtime["aws_region"])

    def _get_sharepoint_client(self):
        runtime = self.runtime_settings
        return SharePointGraphClient(
            tenant_id=runtime.get("tenant_id", ""),
            client_id=runtime.get("client_id", ""),
            client_secret=runtime.get("client_secret", ""),
            drive_id=runtime.get("document_library_drive_id", ""),
            folder_path=runtime.get("sharepoint_folder_path", ""),
            site_id=runtime.get("site_id", ""),
        )

    def _are_sharepoint_features_hidden(self):
        app = self.winfo_toplevel()
        settings_frame = getattr(app, "settings_frame", None)
        if settings_frame and hasattr(settings_frame, "hide_sharepoint_features_var"):
            try:
                return bool(settings_frame.hide_sharepoint_features_var.get())
            except Exception:
                pass
        return bool(self.runtime_settings.get("hide_sharepoint_features"))

    def _is_sharepoint_enabled(self):
        return bool(self.runtime_settings.get("sharepoint_enabled")) and not self._are_sharepoint_features_hidden()

    def _validate_sharepoint_runtime(self):
        runtime = self.runtime_settings
        required_values = {
            "Tenant ID": runtime.get("tenant_id", ""),
            "Client ID": runtime.get("client_id", ""),
            "Client Secret": runtime.get("client_secret", ""),
            "Document Library Drive ID": runtime.get("document_library_drive_id", ""),
        }
        missing = [label for label, value in required_values.items() if not str(value).strip()]
        if missing:
            raise RuntimeError(f"Missing SharePoint settings: {', '.join(missing)}")

    def _upload_created_files_to_sharepoint(self, created_files):
        created_paths = [Path(file_path) for file_path in created_files if Path(file_path).exists()]
        if not self._is_sharepoint_enabled():
            return {
                "attempted": False,
                "uploaded_count": 0,
                "failed_count": 0,
                "errors": [],
            }
        if not created_paths:
            return {
                "attempted": False,
                "uploaded_count": 0,
                "failed_count": 0,
                "errors": [],
            }

        self._validate_sharepoint_runtime()
        client = self._get_sharepoint_client()
        access_token = client.get_access_token()
        uploaded = []
        errors = []

        for file_path in created_paths:
            try:
                result = client.upload_file(access_token, file_path)
                uploaded.append(result)
                self.log(f"Uploaded {result['filename']} to SharePoint ({result['sharepoint_path']})")
            except Exception as exc:
                errors.append(f"{file_path.name}: {exc}")
                self.log(f"SharePoint upload failed for {file_path.name}: {exc}")

        return {
            "attempted": True,
            "uploaded_count": len(uploaded),
            "failed_count": len(errors),
            "errors": errors,
        }

    def _get_share_recipient_text(self):
        if not hasattr(self, "share_recipients_text"):
            return ""
        return self.share_recipients_text.get("1.0", "end").strip()

    def _is_sharing_enabled_for_run(self):
        if not hasattr(self, "share_enabled_var"):
            return False
        return bool(self.share_enabled_var.get())

    def _parse_share_recipient_emails(self):
        raw = self._get_share_recipient_text()
        if not raw:
            return []
        emails = []
        seen = set()
        for part in re.split(r"[\s,;]+", raw):
            email = part.strip()
            if not email:
                continue
            normalized = email.lower()
            if normalized in seen:
                continue
            seen.add(normalized)
            emails.append(email)
        return emails

    def _validate_share_recipients_for_run(self):
        if not self._is_sharepoint_enabled() or not self._is_sharing_enabled_for_run():
            return
        recipients = self._parse_share_recipient_emails()
        if not recipients:
            raise ValueError("Enter at least one SharePoint recipient email before running when SharePoint upload is enabled.")

    def _toggle_share_inputs(self):
        if not hasattr(self, "share_recipients_text"):
            return
        enabled = self._is_sharing_enabled_for_run() and not self._are_sharepoint_features_hidden()
        self.share_recipients_text.configure(state="normal" if enabled else "disabled")

    def _refresh_sharepoint_run_ui(self):
        if not hasattr(self, "sharepoint_run_container"):
            return
        if self._are_sharepoint_features_hidden():
            self.sharepoint_run_container.grid_remove()
            return
        self.sharepoint_run_container.grid()
        self._toggle_share_inputs()

    def _build_sharepoint_run_folder_name(self, output_dir):
        return Path(output_dir).name.strip()

    def _add_share_recipients_field(self, parent, row):
        self.sharepoint_run_container = ctk.CTkFrame(parent, fg_color="transparent")
        self.sharepoint_run_container.grid(row=row, column=0, columnspan=2, padx=0, pady=0, sticky="ew")
        self.sharepoint_run_container.grid_columnconfigure(1, weight=1)
        self.share_enabled_var = ctk.BooleanVar(value=False)

        toggle = ctk.CTkCheckBox(
            self.sharepoint_run_container,
            text="Share uploaded SharePoint folder with specific users",
            variable=self.share_enabled_var,
            onvalue=True,
            offvalue=False,
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F",
            command=self._toggle_share_inputs
        )
        toggle.grid(row=0, column=0, columnspan=2, padx=20, pady=(10, 0), sticky="w")
        self._add_helper_text(
            self.sharepoint_run_container,
            1,
            "Leave this unchecked to upload only. Turn it on when you want the app to grant folder access after upload."
        )

        label = ctk.CTkLabel(
            self.sharepoint_run_container, text="Share With",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F", anchor="w"
        )
        label.grid(row=2, column=0, padx=(20, 12), pady=(10, 0), sticky="nw")

        self.share_recipients_text = ctk.CTkTextbox(
            self.sharepoint_run_container,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            text_color=TEXT_PRIMARY,
            border_width=1,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=72,
            wrap="word"
        )
        self.share_recipients_text.grid(row=2, column=1, padx=(0, 20), pady=(10, 0), sticky="ew")
        self._add_helper_text(
            self.sharepoint_run_container,
            3,
            "Enter email addresses to grant SharePoint folder access for this run. Separate emails with commas, spaces, or new lines."
        )
        row += 1
        self._toggle_share_inputs()
        self._refresh_sharepoint_run_ui()
        return row + 1

    def _upload_and_share_run_folder(self, output_dir, created_files):
        created_paths = [Path(file_path) for file_path in created_files if Path(file_path).exists()]
        if not self._is_sharepoint_enabled():
            return {
                "attempted": False,
                "uploaded_count": 0,
                "failed_count": 0,
                "share_granted_count": 0,
                "share_failed_count": 0,
                "errors": [],
                "share_errors": [],
                "folder_web_url": "",
                "folder_path": "",
            }
        if not created_paths:
            return {
                "attempted": False,
                "uploaded_count": 0,
                "failed_count": 0,
                "share_granted_count": 0,
                "share_failed_count": 0,
                "errors": [],
                "share_errors": [],
                "folder_web_url": "",
                "folder_path": "",
            }

        self._validate_sharepoint_runtime()
        recipients = self._parse_share_recipient_emails()
        should_share = self._is_sharing_enabled_for_run()
        if should_share and not recipients:
            raise RuntimeError("No SharePoint recipients were provided for sharing.")

        client = self._get_sharepoint_client()
        access_token = client.get_access_token()
        run_folder_name = self._build_sharepoint_run_folder_name(output_dir)
        if not run_folder_name:
            raise RuntimeError("Could not determine the SharePoint run folder name from the output folder.")

        folder_info = client.ensure_run_folder(access_token, run_folder_name)
        uploaded = []
        upload_errors = []

        for file_path in created_paths:
            try:
                result = client.upload_file(access_token, file_path, parent_folder_path=folder_info["path"])
                uploaded.append(result)
                self.log(f"Uploaded {result['filename']} to SharePoint ({result['sharepoint_path']})")
            except Exception as exc:
                upload_errors.append(f"{file_path.name}: {exc}")
                self.log(f"SharePoint upload failed for {file_path.name}: {exc}")

        share_result = {"granted_count": 0, "failed_count": 0, "errors": []}
        if folder_info.get("web_url"):
            self.log(f"SharePoint folder URL: {folder_info['web_url']}")
        if should_share and folder_info.get("item_id"):
            share_result = client.invite_users_to_item(
                access_token,
                folder_info["item_id"],
                recipients,
                require_sign_in=True,
                send_invitation=False,
                roles=["write"],
            )
            if share_result.get("granted_count"):
                self.log(
                    f"Granted SharePoint folder access to {share_result['granted_count']} recipient(s): "
                    f"{', '.join(recipients)}"
                )
            for err in share_result.get("errors", []):
                self.log(f"SharePoint sharing failed: {err}")

        return {
            "attempted": True,
            "uploaded_count": len(uploaded),
            "failed_count": len(upload_errors),
            "share_granted_count": share_result.get("granted_count", 0),
            "share_failed_count": share_result.get("failed_count", 0),
            "errors": upload_errors,
            "share_errors": share_result.get("errors", []),
            "folder_web_url": folder_info.get("web_url", ""),
            "folder_path": folder_info.get("path", ""),
        }

    def _format_completion_summary(self, base_summary, upload_result):
        if not upload_result.get("attempted"):
            return base_summary
        parts = [f"{base_summary} | SharePoint uploaded: {upload_result.get('uploaded_count', 0)}"]
        if upload_result.get("failed_count"):
            parts.append(f"SharePoint upload failed: {upload_result.get('failed_count', 0)}")
        if upload_result.get("share_granted_count"):
            parts.append(f"Shared with: {upload_result.get('share_granted_count', 0)}")
        if upload_result.get("share_failed_count"):
            parts.append(f"Share failed: {upload_result.get('share_failed_count', 0)}")
        if upload_result.get("folder_web_url"):
            parts.append(f"Folder URL: {upload_result.get('folder_web_url')}")
        return " | ".join(parts)

    def _apply_completion_status(self, base_summary, upload_result):
        summary = self._format_completion_summary(base_summary, upload_result)
        share_errors = upload_result.get("share_errors", [])
        if upload_result.get("attempted") and (upload_result.get("failed_count") or upload_result.get("share_failed_count") or share_errors):
            self._set_status("Completed with upload issues", "#C67C00")
            error_list = upload_result.get("errors", []) or share_errors or ["SharePoint upload failed."]
            first_error = error_list[0]
            self._set_result_summary(f"{summary} | First upload error: {first_error}")
            return

        self._set_status("Done", "#1F7A4D")
        self._set_result_summary(summary)

    def _set_status(self, text, color=TEXT_SECONDARY):
        self.feedback_label.configure(text=text, text_color=color)

    def _set_result_summary(self, text):
        self.feedback_label.configure(text=text)

    def _set_last_output_dir(self, output_dir):
        self.last_output_dir = str(output_dir)
        self.open_output_btn.grid()
        self.open_sharepoint_btn.grid()

    def _reset_run_state(self):
        self.last_output_dir = None
        self.open_output_btn.grid_remove()
        self.open_sharepoint_btn.grid_remove()
        self.rerun_btn.grid_remove()
        self._set_result_summary("Ready to generate files.")

    def _open_sharepoint_library(self):
        os.startfile(MANUAL_SHAREPOINT_LIBRARY_URL)

    def _toggle_log(self):
        self.log_visible = not self.log_visible
        if self.log_visible:
            self.log_container.grid()
            self.log_card.grid_rowconfigure(1, weight=1)
            self.log_header.grid_configure(pady=(10, 0))
            self.log_toggle_btn.configure(text="Hide Log")
        else:
            self.log_container.grid_remove()
            self.log_card.grid_rowconfigure(1, weight=0)
            self.log_header.grid_configure(pady=10)
            self.log_toggle_btn.configure(text="Show Log")

    def _make_action_bar(self):
        action_card = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=14,
                                   border_width=1, border_color=CARD_BORDER)
        action_card.grid(row=4, column=0, padx=32, pady=(14, 6), sticky="ew")
        action_card.grid_columnconfigure(0, weight=1)
        action_card.grid_columnconfigure(1, weight=0)

        self.run_btn = ctk.CTkButton(
            action_card, text="Generate",
            font=ctk.CTkFont(family="Helvetica", size=15, weight="bold"),
            fg_color=PRIMARY, hover_color=PRIMARY_HOVER,
            text_color="white", corner_radius=10,
            height=44, command=self._on_run
        )
        self.run_btn.grid(row=0, column=0, padx=(14, 6), pady=10, sticky="ew")

        self.rerun_btn = ctk.CTkButton(
            action_card, text="Re-run",
            font=ctk.CTkFont(family="Helvetica", size=15, weight="bold"),
            fg_color="#556579", hover_color="#3F4E60",
            text_color="white", corner_radius=10,
            height=44, command=self._on_rerun
        )
        self.rerun_btn.grid(row=0, column=1, padx=(6, 14), pady=10, sticky="ew")
        self.rerun_btn.grid_remove()

    def _make_log_and_last_run(self):
        feedback_card = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=14,
                                     border_width=1, border_color=CARD_BORDER)
        feedback_card.grid(row=5, column=0, padx=32, pady=(8, 4), sticky="ew")
        feedback_card.grid_columnconfigure(0, weight=1)
        feedback_card.grid_columnconfigure(1, weight=0)
        feedback_card.grid_columnconfigure(2, weight=0)

        self.feedback_label = ctk.CTkLabel(
            feedback_card, text="Ready to generate files.",
            font=ctk.CTkFont(family="Helvetica", size=12),
            text_color=TEXT_SECONDARY, anchor="w", justify="left",
            wraplength=520
        )
        self.feedback_label.grid(row=0, column=0, padx=14, pady=9, sticky="nw")

        self.open_output_btn = ctk.CTkButton(
            feedback_card, text="Open Folder",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            fg_color=SUCCESS, hover_color=SUCCESS_HOVER,
            text_color="white", corner_radius=8,
            height=34, command=self._open_output_folder
        )
        self.open_output_btn.grid(row=0, column=1, padx=(6, 8), pady=6, sticky="ne")
        self.open_output_btn.grid_remove()

        self.open_sharepoint_btn = ctk.CTkButton(
            feedback_card, text="Open SharePoint",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            fg_color=PRIMARY, hover_color=PRIMARY_HOVER,
            text_color="white", corner_radius=8,
            height=34, command=self._open_sharepoint_library
        )
        self.open_sharepoint_btn.grid(row=0, column=2, padx=(0, 14), pady=6, sticky="ne")
        self.open_sharepoint_btn.grid_remove()

        self.log_card = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=14,
                                     border_width=1, border_color=CARD_BORDER)
        self.log_card.grid(row=6, column=0, padx=32, pady=(8, 4), sticky="nsew")
        self.log_card.grid_columnconfigure(0, weight=1)
        self.log_card.grid_rowconfigure(1, weight=1)

        self.log_header = ctk.CTkFrame(self.log_card, fg_color="transparent")
        self.log_header.grid(row=0, column=0, padx=10, pady=(8, 0), sticky="ew")
        self.log_header.grid_columnconfigure(0, weight=1)

        log_title = ctk.CTkLabel(
            self.log_header, text="Run Log",
            font=ctk.CTkFont(family="Helvetica", size=14, weight="bold"),
            text_color="#1D1D1F", anchor="w"
        )
        log_title.grid(row=0, column=0, sticky="w")

        self.log_toggle_btn = ctk.CTkButton(
            self.log_header, text="Hide Log",
            font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
            fg_color="#F1F3F5", hover_color="#E3E7EB",
            text_color="#1D1D1F", corner_radius=8,
            height=30, width=90, command=self._toggle_log
        )
        self.log_toggle_btn.grid(row=0, column=1, sticky="e")

        self.log_container = ctk.CTkFrame(self.log_card, fg_color="transparent")
        self.log_container.grid(row=1, column=0, padx=10, pady=8, sticky="nsew")
        self.log_container.grid_columnconfigure(0, weight=1)
        self.log_container.grid_rowconfigure(0, weight=1)

        self.log_text = ctk.CTkTextbox(
            self.log_container, font=ctk.CTkFont(family="Consolas", size=12),
            fg_color=INPUT_BG, text_color=TEXT_PRIMARY,
            corner_radius=8, wrap="word", state="disabled", height=180
        )
        self.log_text.grid(row=0, column=0, sticky="nsew")

        last_run_card = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=14,
                                     border_width=1, border_color=CARD_BORDER)
        last_run_card.grid(row=7, column=0, padx=32, pady=(0, 16), sticky="ew")
        last_run_card.grid_columnconfigure(0, weight=1)

        self.last_run_label = ctk.CTkLabel(
            last_run_card, text="No previous run",
            font=ctk.CTkFont(family="Helvetica", size=12),
            text_color="#86868B", anchor="w"
        )
        self.last_run_label.grid(row=0, column=0, padx=14, pady=6, sticky="w")

        self.log_visible = True
        self.grid_rowconfigure(6, weight=1)
        self._toggle_log()

    def _clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def log(self, msg):
        self.log_queue.put(msg)

    def _process_log_queue(self):
        while not self.log_queue.empty():
            msg = self.log_queue.get_nowait()
            self.log_text.configure(state="normal")
            self.log_text.insert("end", msg + "\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.after(100, self._process_log_queue)


class EOSFrame(BaseFilterFrame):
    def __init__(self, master):
        super().__init__(master)
        self.settings_key = "EOS"
        self._build_ui()
        self._restore_saved_state()

    def _build_ui(self):
        self._make_header("MM EOS Filter", "Filter EOS/REOS mentor-mentee data from s3")

        card = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=14,
                            border_width=1, border_color=CARD_BORDER)
        card.grid(row=2, column=0, padx=32, sticky="nsew")
        card.grid_columnconfigure(1, weight=1)

        row = 0

        fields = [
            ("Cohort", "cohort", "e.g. FS225"),
            ("Semester", "semester", "e.g. S1"),
        ]
        field_help = {
            "cohort": "Enter the intake or cohort code to filter, for example `FS225`.",
            "semester": "Enter the semester exactly as stored in the data, for example `S1`."
        }

        self.entries = {}
        for label, key, placeholder in fields:
            lbl = ctk.CTkLabel(
                card, text=label,
                font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                text_color="#1D1D1F", anchor="w"
            )
            lbl.grid(row=row, column=0, padx=(20, 12), pady=(10, 0), sticky="w")

            entry = ctk.CTkEntry(
                card, placeholder_text=placeholder,
                font=ctk.CTkFont(family="Helvetica", size=13),
                fg_color=INPUT_BG, border_width=1, border_color=INPUT_BORDER,
                corner_radius=8, height=40
            )
            entry.grid(row=row, column=1, padx=(0, 20), pady=(10, 0), sticky="ew")
            self.entries[key] = entry
            row += 1
            self._add_helper_text(card, row, field_help[key])
            row += 1

        lbl = ctk.CTkLabel(
            card, text="Assessment",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F", anchor="w"
        )
        lbl.grid(row=row, column=0, padx=(20, 12), pady=(10, 0), sticky="w")

        self.assessment_var = ctk.StringVar(value="EOS")
        assess_dropdown = ctk.CTkOptionMenu(
            card, values=["EOS", "REOS", "BOTH"],
            variable=self.assessment_var,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG, text_color=TEXT_PRIMARY,
            button_color=PRIMARY, button_hover_color=PRIMARY_HOVER,
            dropdown_fg_color=CARD_BG, dropdown_text_color=TEXT_PRIMARY,
            dropdown_font=ctk.CTkFont(family="Helvetica", size=13),
            corner_radius=8, height=38
        )
        assess_dropdown.grid(row=row, column=1, padx=(0, 20), pady=(10, 0), sticky="ew")
        row += 1
        self._add_helper_text(card, row, "Select `EOS`, `REOS`, or `BOTH` depending on which results you want to export.")
        row += 1

        lbl = ctk.CTkLabel(
            card, text="Output Folder",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F", anchor="w"
        )
        lbl.grid(row=row, column=0, padx=(20, 12), pady=(10, 0), sticky="w")

        output_frame = ctk.CTkFrame(card, fg_color="transparent")
        output_frame.grid(row=row, column=1, padx=(0, 20), pady=(10, 0), sticky="ew")
        output_frame.grid_columnconfigure(0, weight=1)

        self.output_entry = ctk.CTkEntry(
            output_frame, placeholder_text="Output Mentor Mentee Files",
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG, border_width=1, border_color=INPUT_BORDER,
            corner_radius=8, height=40, state="readonly"
        )
        self.output_entry.grid(row=0, column=0, sticky="ew")

        browse_btn = ctk.CTkButton(
            output_frame, text="Browse",
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=SOFT_BLUE, hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT, corner_radius=8,
            height=38, width=80, command=self._browse_output_folder
        )
        browse_btn.grid(row=0, column=1, padx=(6, 0))
        row += 1
        self._add_helper_text(card, row, "Review the suggested folder or click `Browse` to choose a different save location.")
        row += 1

        row = self._add_share_recipients_field(card, row)

        advanced_toggle = ctk.CTkFrame(card, fg_color="transparent")
        advanced_toggle.grid(row=row, column=0, columnspan=2, padx=20, pady=(2, 8), sticky="ew")
        advanced_toggle.grid_columnconfigure(0, weight=1)

        advanced_label = ctk.CTkLabel(
            advanced_toggle, text="Special module codes",
            font=ctk.CTkFont(family="Helvetica", size=14, weight="bold"),
            text_color="#1D1D1F", anchor="w"
        )
        advanced_label.grid(row=0, column=0, sticky="w")

        self.advanced_toggle_btn = ctk.CTkButton(
            advanced_toggle, text="Show",
            font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
            fg_color="#F1F3F5", hover_color="#E3E7EB",
            text_color="#1D1D1F", corner_radius=8,
            height=30, width=70, command=self._toggle_advanced
        )
        self.advanced_toggle_btn.grid(row=0, column=1, sticky="e")

        row += 1
        self._add_full_width_helper_text(
            card,
            row,
            "List of fully ICA modules, thus full grade is taken from exam_grade column instead. This field is editable. Click `Show` to view and edit the list. Separate codes with commas or spaces."
        )
        row += 1
        self.advanced_container = ctk.CTkFrame(card, fg_color="transparent")
        self.advanced_container.grid(row=row, column=0, columnspan=2, padx=20, pady=(0, 16), sticky="ew")
        self.advanced_container.grid_columnconfigure(0, weight=1)

        self.special_codes_text = ctk.CTkTextbox(
            self.advanced_container, font=ctk.CTkFont(family="Consolas", size=12),
            fg_color=INPUT_BG, border_width=1, border_color=INPUT_BORDER,
            corner_radius=8, height=80, wrap="word"
        )
        self.special_codes_text.grid(row=0, column=0, sticky="ew")

        default_codes = "BA2132, BDH2361, BDH2362, BDH2363, BDH2364, BDH2365, FS1052, BPC2362, BPC2363, BPC2364, BPC2361, BBT2119, BBT21111, BPH2114, CH220302, CH220304-1, CH220403, NDT2111, NDT2113, NDT2123, BCP2486, BCP2487, BV2112, BBS2354-2, BNU2477, BBS2356"
        self.special_codes_text.insert("1.0", default_codes)
        self.advanced_visible = False
        self.advanced_container.grid_remove()

        self._update_output_preview()
        for key in ("cohort", "semester"):
            self.entries[key].bind("<KeyRelease>", lambda e: self._update_output_preview())
        assess_dropdown.configure(command=lambda _: self._update_output_preview())
        self._make_action_bar()
        self._make_log_and_last_run()

    def _get_persisted_values(self):
        return {
            "cohort": self.entries["cohort"].get().strip(),
            "semester": self.entries["semester"].get().strip(),
            "assessment": self.assessment_var.get().strip(),
            "output_folder": self.output_entry.get().strip(),
            "special_module_codes": self.special_codes_text.get("1.0", "end").strip(),
            "share_enabled": bool(self.share_enabled_var.get()),
            "share_recipients": self._get_share_recipient_text(),
        }

    def _restore_saved_state(self):
        values = self._load_saved_values()
        if not values:
            return
        if values.get("cohort"):
            self.entries["cohort"].insert(0, values["cohort"])
        if values.get("semester"):
            self.entries["semester"].insert(0, values["semester"])
        if values.get("assessment") in {"EOS", "REOS", "BOTH"}:
            self.assessment_var.set(values["assessment"])
        saved_codes = values.get("special_module_codes", "").strip()
        if saved_codes:
            self.special_codes_text.delete("1.0", "end")
            self.special_codes_text.insert("1.0", saved_codes)
        saved_recipients = values.get("share_recipients", "").strip()
        if saved_recipients:
            self.share_recipients_text.delete("1.0", "end")
            self.share_recipients_text.insert("1.0", saved_recipients)
        self.share_enabled_var.set(bool(values.get("share_enabled", False)))
        self._toggle_share_inputs()
        self._update_output_preview()
        resolved_output = self._resolve_saved_output_folder(values.get("output_folder"))
        if resolved_output:
            self._set_entry_value(self.output_entry, resolved_output)
        self._restore_common_run_state(values, ["cohort", "semester", "assessment"])

    def _toggle_advanced(self):
        self.advanced_visible = not self.advanced_visible
        if self.advanced_visible:
            self.advanced_container.grid()
            self.advanced_toggle_btn.configure(text="Hide")
        else:
            self.advanced_container.grid_remove()
            self.advanced_toggle_btn.configure(text="Show")

    def _update_output_preview(self):
        cohort = self.entries["cohort"].get().strip()
        semester = self.entries["semester"].get().strip()
        assessment = self.assessment_var.get().strip()
        parts = [datetime.now().strftime("%Y%m%d")]
        if assessment:
            parts.append(f" - {assessment}")
        if cohort:
            parts.append(f" - {cohort}")
        if semester:
            parts.append(f" - {semester}")
        folder_name = "".join(parts)
        full_path = str(Path(self._output_base) / folder_name)
        self._set_entry_value(self.output_entry, full_path)

    def _on_run(self):
        if self.running:
            return
        self._save_current_values()
        cohort = self.entries["cohort"].get().strip()
        semester = self.entries["semester"].get().strip()
        assessment = self.assessment_var.get().strip()
        if not cohort or not semester:
            messagebox.showwarning("Incomplete", "Please fill in Cohort and Semester.")
            return
        try:
            self._validate_share_recipients_for_run()
        except ValueError as exc:
            messagebox.showwarning("SharePoint Recipients", str(exc))
            return
        self._clear_log()
        self._reset_run_state()
        self._set_status("Preparing run", "#9A6700")
        self.last_run_params = (cohort, semester, assessment)
        self.running = True
        self.run_btn.configure(state="disabled", text="Generating...")
        t = threading.Thread(target=self._run_filter, args=(cohort, semester, assessment), daemon=True)
        t.start()

    def _on_rerun(self):
        if self.running or not self.last_run_params:
            return
        cohort, semester, assessment = self.last_run_params
        self.entries["cohort"].delete(0, "end")
        self.entries["cohort"].insert(0, cohort)
        self.entries["semester"].delete(0, "end")
        self.entries["semester"].insert(0, semester)
        self.assessment_var.set(assessment)
        self._on_run()

    def _choose_assessment_source_column(self, df):
        for col in ['exam_type_description', 'module_type_description']:
            if col in df.columns:
                return col
        raise KeyError("Missing assessment source column")

    def _normalize_assessment_value(self, value):
        v = str(value).upper().strip()
        if v in ['ICA', 'ICA/EOS', 'EOS']:
            return 'EOS'
        if v == 'REOS':
            return 'REOS'
        return v

    def _run_filter(self, cohort_input, semester_input, assessment_filter):
        try:
            self._set_status("Downloading data", "#9A6700")
            self.log("Downloading parquet from S3...")
            local_s3_dir = self._get_local_s3_dir()
            local_s3_file = self._get_local_s3_file()
            local_s3_dir.mkdir(parents=True, exist_ok=True)
            s3 = self._create_s3_client()
            obj = s3.get_object(
                Bucket=self.runtime_settings["s3_bucket"],
                Key=self.runtime_settings["s3_key"]
            )
            file_bytes = obj['Body'].read()
            with open(str(local_s3_file), 'wb') as f:
                f.write(file_bytes)
            self._mark_last_downloaded_file(local_s3_file)
            self._set_status("Filtering records", "#9A6700")
            df = pd.read_parquet(BytesIO(file_bytes))
            self.log(f"Loaded {len(df)} rows")

            for col in ['broadsheet_type_description', 'exam_intake_name', 'module_intake_name',
                        'enrollment_semester', 'module_semester', 'exam_semester',
                        'module_subject', 'module_catalog_number', 'module_title',
                        'component_assessment_name', 'exam_grade', 'module_grade',
                        'student_emplid', 'student_name', 'broadsheet_gpa', 'broadsheet_cgpa', 'advisor_email']:
                if col not in df.columns:
                    raise KeyError(f"Missing required column: {col}")

            df['broadsheet_type_description'] = df['broadsheet_type_description'].astype(str).str.strip()

            for col in ['exam_intake_name', 'module_intake_name', 'enrollment_semester',
                        'module_semester', 'exam_semester']:
                df[col] = df[col].fillna('').astype(str).str.strip()

            df['Module Code'] = (
                df['module_subject'].astype(str).str.strip().str.upper() +
                df['module_catalog_number'].astype(str).str.strip().str.upper()
            )

            raw_codes = self.special_codes_text.get("1.0", "end").strip()
            special_list = [
                c.strip().upper()
                for c in raw_codes.replace(",", " ").split()
                if c.strip()
            ]
            special_module_mask = df['Module Code'].isin(special_list)

            before = len(df)
            cohort_text = str(cohort_input).strip()
            semester_text = str(semester_input).strip()
            cohort_mask = (
                (special_module_mask & df['exam_intake_name'].eq(cohort_text)) |
                (~special_module_mask & df['module_intake_name'].eq(cohort_text))
            )
            df = df[cohort_mask]
            self.log(f"Cohort filter: {before} -> {len(df)} rows")
            if df.empty:
                raise ValueError(f"No data found for Cohort: {cohort_input}")

            before = len(df)
            special_module_mask = df['Module Code'].isin(special_list)
            semester_mask = (
                (
                    special_module_mask &
                    df['enrollment_semester'].eq(semester_text) &
                    df['exam_semester'].eq(semester_text)
                ) |
                (
                    ~special_module_mask &
                    df['enrollment_semester'].eq(semester_text) &
                    df['module_semester'].eq(semester_text)
                )
            )
            df = df[semester_mask]
            self.log(f"Semester filter: {before} -> {len(df)} rows")
            if df.empty:
                raise ValueError(f"No data found for Semester: {semester_input}")

            assessment_source_col = self._choose_assessment_source_column(df)
            df['Assessment Key'] = df[assessment_source_col].apply(self._normalize_assessment_value)

            df['broadsheet_rank'] = df['broadsheet_type_description'].map(BROADSHET_RANK).fillna(0)
            df = df.sort_values(
                ['student_emplid', 'Module Code', 'Assessment Key', 'broadsheet_rank'],
                ascending=[True, True, True, False]
            )
            before = len(df)
            df = df.drop_duplicates(
                subset=['student_emplid', 'Module Code', 'Assessment Key'],
                keep='first'
            )
            self.log(f"Deduplication: {before} -> {len(df)} rows")
            df.drop(columns=['broadsheet_rank', 'Assessment Key'], inplace=True)

            mask_special = df['Module Code'].isin(special_list)
            df.loc[mask_special, 'module_grade'] = df.loc[mask_special, 'exam_grade']
            df['module_grade'] = df['module_grade'].fillna('Grade Missing')
            df['output_cohort'] = np.where(
                mask_special,
                df['exam_intake_name'],
                df['module_intake_name']
            )

            rename_map = {
                'student_emplid': 'Student ID',
                'student_name': 'Name',
                'output_cohort': 'Cohort',
                'enrollment_semester': 'Semester',
                'module_title': 'Module Name',
                assessment_source_col: 'Module Assessment',
                'component_assessment_name': 'Component Assessment',
                'module_grade': 'Module Grade',
                'component_grade': 'Component Grade',
                'broadsheet_gpa': 'GPA',
                'broadsheet_cgpa': 'CGPA',
                'advisor_email': 'Mentor'
            }
            df.rename(columns=rename_map, inplace=True)

            df['Module Assessment'] = df['Module Assessment'].apply(self._normalize_assessment_value)

            before = len(df)
            if assessment_filter == 'EOS':
                df = df[df['Module Assessment'] == 'EOS']
            elif assessment_filter == 'REOS':
                df = df[df['Module Assessment'] == 'REOS']
            else:
                df = df[df['Module Assessment'].isin(['EOS', 'REOS'])]
            self.log(f"Assessment filter ({assessment_filter}): {before} -> {len(df)} rows")

            def show_missing_grade_status(module_display, missing_display):
                missing_message = (
                    "No grade found.\n"
                    "No output files were created.\n\n"
                    f"Cohort: {cohort_input}\n"
                    f"Semester: {semester_input}\n"
                    f"Module code(s): {module_display}\n"
                    f"Assessment type(s): {assessment_filter}\n\n"
                    f"{missing_display}\n\n"
                    "Please check the input data and try again."
                )
                self._set_status("No grade found", "#C62828")
                self._set_result_summary(missing_message)
                self.log(missing_message)

            if df.empty:
                show_missing_grade_status(
                    module_display="None found",
                    missing_display="No matching records were found for this assessment."
                )
                return

            grade_text = df['Module Grade'].astype(str).str.strip()
            missing_grade_mask = (
                df['Module Grade'].isna() |
                grade_text.eq("") |
                grade_text.str.lower().eq("grade missing")
            )
            if missing_grade_mask.any():
                missing_rows = df.loc[missing_grade_mask, ['Module Code', 'Module Assessment']].drop_duplicates()
                missing_module_codes = sorted(missing_rows['Module Code'].astype(str).str.strip().unique())
                missing_display = "\n".join(
                    f"Missing grade for: {module_code} / {assessment}"
                    for module_code, assessment in missing_rows.itertuples(index=False, name=None)
                )
                show_missing_grade_status(
                    module_display=", ".join(missing_module_codes),
                    missing_display=missing_display
                )
                return

            def transform_grade(row):
                grade = str(row['Module Grade']).strip()
                assess = row['Module Assessment']
                if grade in FAIL_GRADES:
                    return 'FAIL'
                if assess == 'REOS' and grade in PASS_GRADES:
                    return 'C'
                return grade

            df['Module Grade'] = df.apply(transform_grade, axis=1)
            df[['Component Assessment', 'Component Grade']] = ''
            df[['GPA', 'CGPA']] = ''

            final_cols = [
                'Student ID', 'Name', 'Cohort', 'Semester',
                'Module Code', 'Module Name', 'Module Assessment',
                'Module Grade', 'GPA', 'CGPA', 'Mentor'
            ]
            df = df[final_cols]

            output_dir = Path(self.output_entry.get().strip() or self._output_base)
            output_dir.mkdir(parents=True, exist_ok=True)
            mentor_files = []
            created_files = []
            self._set_status("Saving files", "#9A6700")

            for mentor, mdf in df.groupby(df['Mentor'].fillna('No Mentor')):
                mdf = mdf.sort_values(['Student ID', 'Module Name'])
                if mentor == 'No Mentor':
                    fname = 'No_Mentor.xlsx'
                else:
                    fname = mentor.replace('.', '_') + '.xlsx'
                file_path = output_dir / fname
                mdf.to_excel(file_path, index=False)
                mentor_files.append((fname, mentor))
                created_files.append(file_path)
                self.log(f"Saved {fname} ({len(mdf)} rows)")

            map_df = pd.DataFrame(mentor_files, columns=['Filename', 'Mentor_Email'])
            map_df.sort_values('Filename', inplace=True)
            mapping_file = output_dir / '1.Mentor Mapping.xlsx'
            map_df.to_excel(mapping_file, index=False)
            created_files.append(mapping_file)

            self.log(f"\nDone. Files saved to: {output_dir}")

        except Exception as e:
            self._set_status("Error", "#C62828")
            self._set_result_summary(f"Run failed: {str(e)}")
            self.log(f"Error: {str(e)}")
        else:
            summary = f"Last run: Cohort={cohort_input}, Semester={semester_input}, Assessment={assessment_filter}"
            self.last_run_label.configure(text=summary)
            self.rerun_btn.grid()
            self._set_last_output_dir(output_dir)
            base_summary = (
                f"Rows exported: {len(df)} | Mentor files created: {len(mentor_files)} | Output: {output_dir}"
            )
            upload_result = {"attempted": False, "uploaded_count": 0, "failed_count": 0, "share_granted_count": 0, "share_failed_count": 0, "errors": [], "share_errors": [], "folder_web_url": ""}
            if self._is_sharepoint_enabled() and created_files:
                self._set_status("Uploading and sharing in SharePoint", "#9A6700")
                try:
                    upload_result = self._upload_and_share_run_folder(output_dir, created_files)
                except Exception as exc:
                    upload_result = {"attempted": True, "uploaded_count": 0, "failed_count": len(created_files), "share_granted_count": 0, "share_failed_count": 0, "errors": [str(exc)], "share_errors": [], "folder_web_url": ""}
                    self.log(f"SharePoint upload/share setup failed: {exc}")
            self._apply_completion_status(base_summary, upload_result)
            self._notify_generation_complete(
                output_dir,
                "EOS",
                {
                    "cohort": cohort_input,
                    "semester": semester_input,
                    "assessment": assessment_filter,
                    "sharepoint_result": upload_result,
                },
            )
        finally:
            self.running = False
            self.run_btn.configure(state="normal", text="Generate")


class ICAFrame(BaseFilterFrame):
    def __init__(self, master):
        super().__init__(master)
        self.settings_key = "ICA"
        self._build_ui()
        self._restore_saved_state()

    def _build_ui(self):
        self._make_header("MM ICA Filter", "Filter and export mentor-mentee interim data from s3")

        card = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=14,
                            border_width=1, border_color=CARD_BORDER)
        card.grid(row=2, column=0, padx=32, sticky="nsew")
        card.grid_columnconfigure(1, weight=1)

        row = 0

        fields = [
            ("Cohort", "cohort", "e.g. FS225"),
            ("Semester", "semester", "e.g. S1"),
            ("Module Code(s)", "module", "Comma-separated, paired by order, e.g. AB1234, CD5678"),
            ("Assessment(s)", "assessment", "Comma-separated, paired by order, e.g. Class Test 1, Class Test 2"),
        ]
        field_help = {
            "cohort": "Enter the intake or cohort code to filter, for example `FS225`.",
            "semester": "Enter the semester exactly as stored in the data, for example `S1`.",
            "module": "Enter one or more module codes separated by commas, such as `FS3014, FS3024`.",
            "assessment": "Enter one assessment per module in the same order as above `Class Test 1, Class Test 2`."
        }

        self.entries = {}
        for label, key, placeholder in fields:
            lbl = ctk.CTkLabel(
                card, text=label,
                font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                text_color="#1D1D1F",
                anchor="w"
            )
            lbl.grid(row=row, column=0, padx=(20, 12), pady=(10, 0), sticky="w")

            entry = ctk.CTkEntry(
                card, placeholder_text=placeholder,
                font=ctk.CTkFont(family="Helvetica", size=13),
                fg_color=INPUT_BG, border_width=1, border_color=INPUT_BORDER,
                corner_radius=8, height=40
            )
            entry.grid(row=row, column=1, padx=(0, 20), pady=(10, 0), sticky="ew")
            self.entries[key] = entry
            row += 1
            self._add_helper_text(card, row, field_help[key])
            row += 1

        lbl = ctk.CTkLabel(
            card, text="Output Folder",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F",
            anchor="w"
        )
        lbl.grid(row=row, column=0, padx=(20, 12), pady=(10, 0), sticky="w")

        output_frame = ctk.CTkFrame(card, fg_color="transparent")
        output_frame.grid(row=row, column=1, padx=(0, 20), pady=(10, 0), sticky="ew")
        output_frame.grid_columnconfigure(0, weight=1)

        self.output_entry = ctk.CTkEntry(
            output_frame, placeholder_text="Output Mentor Mentee Files",
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG, border_width=1, border_color=INPUT_BORDER,
            corner_radius=8, height=40, state="readonly"
        )
        self.output_entry.grid(row=0, column=0, sticky="ew")

        browse_btn = ctk.CTkButton(
            output_frame, text="Browse",
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=SOFT_BLUE, hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT, corner_radius=8,
            height=38, width=80, command=self._browse_output_folder
        )
        browse_btn.grid(row=0, column=1, padx=(6, 0))
        row += 1
        self._add_helper_text(card, row, "Review the suggested folder or click `Browse` to choose where the files should be saved.")
        row += 1
        row = self._add_share_recipients_field(card, row)

        self._update_output_preview()
        for key in ("cohort", "semester", "module"):
            self.entries[key].bind("<KeyRelease>", lambda e: self._update_output_preview())
        self.entries["assessment"].bind("<KeyRelease>", lambda e: self._update_output_preview())
        self._make_action_bar()
        self._make_log_and_last_run()

    def _get_persisted_values(self):
        return {
            "cohort": self.entries["cohort"].get().strip(),
            "semester": self.entries["semester"].get().strip(),
            "module": self.entries["module"].get().strip(),
            "assessment": self.entries["assessment"].get().strip(),
            "output_folder": self.output_entry.get().strip(),
            "share_enabled": bool(self.share_enabled_var.get()),
            "share_recipients": self._get_share_recipient_text(),
        }

    def _restore_saved_state(self):
        values = self._load_saved_values()
        if not values:
            return
        for key in ("cohort", "semester", "module", "assessment"):
            if values.get(key):
                self.entries[key].insert(0, values[key])
        saved_recipients = values.get("share_recipients", "").strip()
        if saved_recipients:
            self.share_recipients_text.delete("1.0", "end")
            self.share_recipients_text.insert("1.0", saved_recipients)
        self.share_enabled_var.set(bool(values.get("share_enabled", False)))
        self._toggle_share_inputs()
        self._update_output_preview()
        resolved_output = self._resolve_saved_output_folder(values.get("output_folder"))
        if resolved_output:
            self._set_entry_value(self.output_entry, resolved_output)
        self._restore_common_run_state(values, ["cohort", "semester", "module", "assessment"])

    def _update_output_preview(self):
        cohort = self.entries["cohort"].get().strip()
        semester = self.entries["semester"].get().strip()
        module = self.entries["module"].get().strip()
        assessment = self.entries["assessment"].get().strip()
        safe_assessment = "".join(c for c in assessment if c.isalnum() or c in ('-', '_', ' ', ',')).strip()
        folder_name = (
            datetime.now().strftime("%Y%m%d")
            + (f" - ICA - {cohort}" if cohort else "")
            + (f" - {semester}" if semester else "")
            + (f" - {module}" if module else "")
            + (f" - {safe_assessment}" if safe_assessment else "")
        )
        full_path = str(Path(self._output_base) / folder_name)
        self._set_entry_value(self.output_entry, full_path)

    def _on_run(self):
        if self.running:
            return
        self._save_current_values()

        cohort = self.entries["cohort"].get().strip()
        semester = self.entries["semester"].get().strip()
        module_input = self.entries["module"].get().strip()
        assessment_input = self.entries["assessment"].get().strip()

        if not cohort or not semester or not module_input or not assessment_input:
            messagebox.showwarning("Incomplete", "Please fill in all fields.")
            return
        try:
            self._validate_share_recipients_for_run()
        except ValueError as exc:
            messagebox.showwarning("SharePoint Recipients", str(exc))
            return

        self._clear_log()
        self._reset_run_state()
        self._set_status("Preparing run", "#9A6700")
        self.last_run_params = (cohort, semester, module_input, assessment_input)
        self.running = True
        self.run_btn.configure(state="disabled", text="Generating...")

        t = threading.Thread(target=self._run_filter, args=(
            cohort, semester, module_input, assessment_input
        ), daemon=True)
        t.start()

    def _on_rerun(self):
        if self.running or not self.last_run_params:
            return
        cohort, semester, module_input, assessment_input = self.last_run_params
        self.entries["cohort"].delete(0, "end")
        self.entries["cohort"].insert(0, cohort)
        self.entries["semester"].delete(0, "end")
        self.entries["semester"].insert(0, semester)
        self.entries["module"].delete(0, "end")
        self.entries["module"].insert(0, module_input)
        self.entries["assessment"].delete(0, "end")
        self.entries["assessment"].insert(0, assessment_input)
        self._on_run()

    def _run_filter(self, cohort_input, semester_input, module_input, assessment_input):
        try:
            self._set_status("Reading request", "#9A6700")
            module_codes = []
            for raw in module_input.split(","):
                raw = raw.strip()
                if not raw:
                    continue
                subject_part, catalog_part = self._split_user_module_code(raw)
                if subject_part and catalog_part:
                    module_codes.append((raw, subject_part, catalog_part))

            if not module_codes:
                raise ValueError(f"No module codes could be parsed from input: '{module_input}'. Use format like AB1234, CD5678")

            self.log(f"Parsed module codes: {', '.join(mc[0] for mc in module_codes)}")

            assessment_requests = []
            for raw_assessment in assessment_input.split(","):
                display_value = raw_assessment.strip()
                normalized_value = display_value.lower()
                if not display_value:
                    continue
                assessment_requests.append((display_value, normalized_value))

            if not assessment_requests:
                raise ValueError(f"No assessments could be parsed from input: '{assessment_input}'. Use format like EOS, REOS")

            request_pairs = self._build_request_pairs(module_codes, assessment_requests)
            self.log(
                "Filtering requested pairs: "
                + ", ".join(f"{module_code} / {assessment}" for module_code, _, _, assessment, _ in request_pairs)
            )

            self._set_status("Downloading data", "#9A6700")
            self.log("Downloading parquet from S3...")
            parquet_path = self._download_latest_parquet_from_s3()
            self._set_status("Filtering records", "#9A6700")
            df = pd.read_parquet(parquet_path)
            self.log(f"Loaded {len(df)} rows")

            df['Module Subject Norm'] = df['module_subject'].map(self._normalize_subject_code)
            df['Module Catalog Norm'] = df['module_catalog_number'].map(self._normalize_catalog_code)
            df['Module Code Norm'] = [
                self._normalize_module_code(subject, catalog)
                for subject, catalog in zip(df['module_subject'], df['module_catalog_number'])
            ]
            df['Module Code'] = (
                df['module_subject'].astype(str).str.strip() +
                df['module_catalog_number'].astype(str).str.strip()
            )

            rename_map = {
                'student_emplid': 'Student ID',
                'student_name': 'Name',
                'exam_semester': 'Semester',
                'exam_intake_name': 'Cohort',
                'module_subject': 'Module Subject',
                'module_catalog_number': 'Module Catalog',
                'module_title': 'Module Name',
                'component_assessment_name': 'Assessment',
                'component_grade': 'Grade',
                'component_status': 'Component_Status',
                'exam_assessment_name': 'Exam_Assessment',
                'exam_grade': 'Exam_Grade',
                'broadsheet_gpa': 'GPA',
                'cgpa': 'CGPA',
                'advisor_email': 'Mentor'
            }
            df = df.rename(columns={k: v for k, v in rename_map.items() if k in df.columns})

            if 'Grade' in df.columns and 'Component_Status' in df.columns:
                grade_series = df['Grade']
                component_status_series = df['Component_Status']
                empty_grade_mask = grade_series.isna() | (grade_series.astype(str).str.strip() == "")
                valid_status_mask = component_status_series.notna() & (component_status_series.astype(str).str.strip() != "")
                fallback_mask = empty_grade_mask & valid_status_mask
                df.loc[fallback_mask, 'Grade'] = component_status_series[fallback_mask]

            before = len(df)
            df = df[
                (df['Cohort'].astype(str).str.strip().str.lower() == cohort_input.lower()) &
                (df['Semester'].astype(str).str.strip().str.lower() == semester_input.lower())
            ].copy()
            self.log(f"Cohort/Semester filter: {before} -> {len(df)} rows")
            if df.empty:
                raise ValueError("No data found after Cohort/Semester filtering")

            if module_codes and 'Module Subject Norm' in df.columns and 'Module Catalog Norm' in df.columns:
                before = len(df)
                unique_in_data = set(zip(df['Module Subject Norm'], df['Module Catalog Norm']))
                self.log(f"Unique module codes in data before filter: {len(unique_in_data)}")
                mask = pd.Series(False, index=df.index)
                for _, subject_part, catalog_part in module_codes:
                    sub_mask = (df['Module Subject Norm'] == subject_part) & (df['Module Catalog Norm'] == catalog_part)
                    count = int(sub_mask.sum())
                    self.log(f"  {subject_part}{catalog_part}: {count} rows matched")
                    mask = mask | sub_mask
                df = df[mask].copy()
                self.log(f"Module filter: {before} -> {len(df)} rows")

            matched_df = df.iloc[0:0].copy()
            missing_grade_pairs = []
            missing_grade_keys = set()
            unavailable_assessments = []
            unavailable_assessment_keys = set()

            def record_missing_grade(module_code, assessment_label):
                pair_key = (module_code, assessment_label.lower())
                if pair_key not in missing_grade_keys:
                    missing_grade_keys.add(pair_key)
                    missing_grade_pairs.append((module_code, assessment_label))

            def record_unavailable_assessment(module_code, assessment_label, available_values):
                pair_key = (module_code, assessment_label.lower())
                if pair_key not in unavailable_assessment_keys:
                    unavailable_assessment_keys.add(pair_key)
                    unavailable_assessments.append(
                        (module_code, assessment_label, available_values)
                    )

            for original_code, subject_part, catalog_part, display_assessment, normalized_assessment in request_pairs:
                module_mask = (
                    (df['Module Subject Norm'] == subject_part) &
                    (df['Module Catalog Norm'] == catalog_part)
                )
                module_df = df[module_mask].copy()
                assessment_mask = (
                    module_df['Assessment'].astype(str).str.strip().str.lower() == normalized_assessment
                )
                combo_df = module_df[assessment_mask].copy()

                if combo_df.empty:
                    available_assessments = sorted(
                        {
                            value
                            for value in module_df['Assessment'].dropna().astype(str).str.strip()
                            if value and value.lower() not in {"nan", "none"}
                        },
                        key=str.casefold,
                    )
                    if available_assessments:
                        record_unavailable_assessment(
                            original_code,
                            display_assessment,
                            available_assessments,
                        )
                    else:
                        record_missing_grade(original_code, display_assessment)
                    continue

                empty_grade_mask = combo_df['Grade'].isna() | (combo_df['Grade'].astype(str).str.strip() == "")
                if empty_grade_mask.any():
                    record_missing_grade(original_code, display_assessment)

                matched_df = pd.concat([matched_df, combo_df], ignore_index=True)

            if unavailable_assessments:
                module_display = ", ".join(original_code for original_code, _, _ in module_codes)
                assessment_display = ", ".join(display_value for display_value, _ in assessment_requests)
                unavailable_display = "\n".join(
                    (
                        f"{module_code} / {assessment_label}\n"
                        f"Available assessments: {', '.join(available_values)}"
                    )
                    for module_code, assessment_label, available_values in unavailable_assessments
                )
                unavailable_message = (
                    "Assessment not available.\n"
                    "No output files were created.\n\n"
                    f"Cohort: {cohort_input}\n"
                    f"Semester: {semester_input}\n"
                    f"Module code(s): {module_display}\n"
                    f"Assessment type(s): {assessment_display}\n\n"
                    f"{unavailable_display}\n\n"
                    "Please adjust the assessment name and try again."
                )
                self._set_status("Assessment unavailable", "#C62828")
                self._set_result_summary(unavailable_message)
                self.log(unavailable_message)
                return

            if missing_grade_pairs:
                module_display = ", ".join(original_code for original_code, _, _ in module_codes)
                assessment_display = ", ".join(display_value for display_value, _ in assessment_requests)
                missing_display = "\n".join(
                    f"Missing grade for: {module_code} / {assessment_label}"
                    for module_code, assessment_label in missing_grade_pairs
                )
                missing_message = (
                    "No grade found.\n"
                    "No output files were created.\n\n"
                    f"Cohort: {cohort_input}\n"
                    f"Semester: {semester_input}\n"
                    f"Module code(s): {module_display}\n"
                    f"Assessment type(s): {assessment_display}\n\n"
                    f"{missing_display}\n\n"
                    "Please check the input data and try again."
                )
                if matched_df.empty:
                    self._set_status("No grade found", "#C62828")
                    self._set_result_summary(missing_message)
                    self.log(missing_message)
                    return

                matched_grade_text = matched_df['Grade'].astype(str).str.strip().str.lower()
                missing_grade_mask = (
                    matched_df['Grade'].isna() |
                    matched_grade_text.isin(["", "nan", "none", "grade missing"])
                )
                if missing_grade_mask.all():
                    self._set_status("No grade found", "#C62828")
                    self._set_result_summary(missing_message)
                    self.log(missing_message)
                    return

                missing_count = int(missing_grade_mask.sum())
                matched_df = matched_df.loc[~missing_grade_mask].copy()
                self.log(
                    f"Warning: {missing_count} matched rows have missing grades and will be excluded from export."
                )

            before = len(df)
            df = matched_df.copy()
            self.log(f"Assessment filter: {before} -> {len(df)} rows")

            sort_cols = [c for c in ['Student ID', 'Module Code', 'Assessment'] if c in df.columns]
            if sort_cols:
                df = df.sort_values(sort_cols)
            dedup_keys = [c for c in ['Student ID', 'Module Code', 'Assessment', 'Grade'] if c in df.columns]
            before = len(df)
            df = df.drop_duplicates(subset=dedup_keys, keep='first')
            self.log(f"Deduplication: {before} -> {len(df)} rows")

            for col in ['Min', 'Max', 'Average', 'Standard Deviation']:
                df[col] = np.nan

            if 'Assessment' in df.columns:
                non_eos = ~df['Assessment'].isin(['EOS', 'REOS'])
                for col in ['GPA', 'CGPA']:
                    if col in df.columns:
                        df.loc[non_eos, col] = np.nan

            desired_order = [
                'Student ID', 'Name', 'Cohort', 'Semester',
                'Module Code', 'Module Name', 'Assessment',
                'Grade', 'Min', 'Max', 'Average',
                'Standard Deviation', 'GPA', 'CGPA', 'Mentor'
            ]
            df_final = df[[c for c in desired_order if c in df.columns]]

            output_dir = Path(self.output_entry.get().strip() or self._output_base)
            output_dir.mkdir(parents=True, exist_ok=True)
            self._set_status("Saving files", "#9A6700")
            created_files = []

            mentor_series = df_final['Mentor'] if 'Mentor' in df_final.columns else pd.Series(index=df_final.index, dtype=object)
            mentor_norm = mentor_series.astype(str).str.strip().str.lower()
            no_mentor_mask = mentor_series.isna() | (mentor_norm == "") | (mentor_norm == "nan")
            mentor_key = mentor_norm.copy()
            mentor_key[no_mentor_mask] = "__NO_MENTOR__"

            df_for_export = df_final.copy()
            df_for_export['_mentor_key'] = mentor_key

            mentor_mapping = []
            for mentor_key_value, data in df_for_export.groupby('_mentor_key'):
                if mentor_key_value == "__NO_MENTOR__":
                    filename = "No_Mentor.xlsx"
                    mentor_email = "No Mentor"
                else:
                    filename = self._mentor_to_filename(mentor_key_value)
                    mentor_email = mentor_key_value

                mentor_mapping.append({
                    "Filename": filename,
                    "Mentor_Email": mentor_email
                })

                data = data.sort_values(
                    ['Student ID', 'Module Code', 'Assessment', 'Grade'],
                    ascending=True
                )
                file_path = output_dir / filename
                data.drop(columns=['_mentor_key'], errors='ignore').to_excel(file_path, index=False)
                created_files.append(file_path)
                self.log(f"Saved {filename} ({len(data)} rows)")

            mapping_file = output_dir / "1.Mentor Mapping.xlsx"
            pd.DataFrame(mentor_mapping).sort_values("Filename").to_excel(mapping_file, index=False)
            created_files.append(mapping_file)

            self.log(f"\nDone. Files saved to: {output_dir}")

        except Exception as e:
            self._set_status("Error", "#C62828")
            self._set_result_summary(f"Run failed: {str(e)}")
            self.log(f"Error: {str(e)}")
        else:
            summary = f"Last run: Cohort={cohort_input}, Semester={semester_input}, Module(s)={module_input}, Assessment(s)={assessment_input}"
            self.last_run_label.configure(text=summary)
            self.rerun_btn.grid()
            self._set_last_output_dir(output_dir)
            base_summary = (
                f"Rows exported: {len(df_final)} | Mentor files created: {len(mentor_mapping)} | Output: {output_dir}"
            )
            upload_result = {"attempted": False, "uploaded_count": 0, "failed_count": 0, "share_granted_count": 0, "share_failed_count": 0, "errors": [], "share_errors": [], "folder_web_url": ""}
            if self._is_sharepoint_enabled() and created_files:
                self._set_status("Uploading and sharing in SharePoint", "#9A6700")
                try:
                    upload_result = self._upload_and_share_run_folder(output_dir, created_files)
                except Exception as exc:
                    upload_result = {"attempted": True, "uploaded_count": 0, "failed_count": len(created_files), "share_granted_count": 0, "share_failed_count": 0, "errors": [str(exc)], "share_errors": [], "folder_web_url": ""}
                    self.log(f"SharePoint upload/share setup failed: {exc}")
            self._apply_completion_status(base_summary, upload_result)
            self._notify_generation_complete(
                output_dir,
                "ICA",
                {
                    "cohort": cohort_input,
                    "semester": semester_input,
                    "module": module_input,
                    "assessment": assessment_input,
                    "sharepoint_result": upload_result,
                },
            )
        finally:
            self.running = False
            self.run_btn.configure(state="normal", text="Generate")

    def _download_latest_parquet_from_s3(self):
        local_s3_dir = self._get_local_s3_dir()
        local_s3_file = self._get_local_s3_file()
        local_s3_dir.mkdir(parents=True, exist_ok=True)
        s3 = self._create_s3_client()
        s3.download_file(
            Bucket=self.runtime_settings["s3_bucket"],
            Key=self.runtime_settings["s3_key"],
            Filename=str(local_s3_file)
        )
        self._mark_last_downloaded_file(local_s3_file)
        return local_s3_file

    def _mentor_to_filename(self, mentor_key):
        if mentor_key == "__NO_MENTOR__":
            return "No_Mentor.xlsx"
        safe = "".join(c if (c.isalnum() or c in ("@", "_", "-")) else "_" for c in str(mentor_key))
        return f"{safe}.xlsx"

    def _normalize_subject_code(self, value):
        return "".join(ch for ch in str(value).upper() if ch.isalpha())

    def _normalize_catalog_code(self, value):
        text = str(value).strip().upper()
        match = re.match(r"^(\d+)(?:-(\d+))?(?:\.0+)?([A-Z]?)$", text)
        if match:
            suffix = f"-{match.group(2)}" if match.group(2) else ""
            letter = match.group(3) or ""
            return f"{match.group(1)}{suffix}{letter}"
        if text.endswith(".0"):
            text = text[:-2]
        return re.sub(r"[^0-9-A-Z]", "", text)

    def _normalize_module_code(self, subject_value, catalog_value):
        return self._normalize_subject_code(subject_value) + self._normalize_catalog_code(catalog_value)

    def _split_user_module_code(self, value):
        text = str(value).strip().upper().replace(" ", "").replace("_", "")
        match = re.match(r"^([A-Z]+)(\d+(?:-\d+)?[A-Z]?)$", text)
        if not match:
            return None, None
        return match.group(1), match.group(2)

    def _build_request_pairs(self, module_codes, assessment_requests):
        if len(module_codes) > 1 and len(assessment_requests) > 1 and len(module_codes) != len(assessment_requests):
            raise ValueError(
                "When entering multiple module codes and multiple assessments, the counts must match exactly. "
                "Use one assessment for all modules or provide one assessment per module."
            )

        if len(assessment_requests) == 1:
            shared_assessment = assessment_requests[0]
            return [
                (original_code, subject_part, catalog_part, shared_assessment[0], shared_assessment[1])
                for original_code, subject_part, catalog_part in module_codes
            ]

        if len(module_codes) == 1:
            original_code, subject_part, catalog_part = module_codes[0]
            return [
                (original_code, subject_part, catalog_part, display_assessment, normalized_assessment)
                for display_assessment, normalized_assessment in assessment_requests
            ]

        return [
            (original_code, subject_part, catalog_part, display_assessment, normalized_assessment)
            for (original_code, subject_part, catalog_part), (display_assessment, normalized_assessment)
            in zip(module_codes, assessment_requests)
        ]

class MasterDataFrame(BaseFilterFrame):
    def __init__(self, master):
        super().__init__(master)
        self.settings_key = "MasterData"
        self._build_ui()
        self._restore_saved_state()

    def _build_ui(self):
        self._make_header("MM MasterData (ME/DT) Filter", "Filter and export master mentor-mentee data from Excel")

        card = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=14,
                            border_width=1, border_color=CARD_BORDER)
        card.grid(row=2, column=0, padx=32, sticky="nsew")
        card.grid_columnconfigure(1, weight=1)

        row = 0
        lbl = ctk.CTkLabel(
            card, text="Excel File",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F", anchor="w"
        )
        lbl.grid(row=row, column=0, padx=(20, 12), pady=(10, 8), sticky="w")

        file_frame = ctk.CTkFrame(card, fg_color="transparent")
        file_frame.grid(row=row, column=1, padx=(0, 20), pady=(10, 8), sticky="ew")
        file_frame.grid_columnconfigure(0, weight=1)

        self.file_entry = ctk.CTkEntry(
            file_frame, placeholder_text="Select Excel file...",
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG, border_width=1, border_color=INPUT_BORDER,
            corner_radius=8, height=40
        )
        self.file_entry.grid(row=0, column=0, sticky="ew")

        self.browse_btn = ctk.CTkButton(
            file_frame, text="Browse",
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=SOFT_BLUE, hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT, corner_radius=8,
            height=38, width=80, command=self._browse_file
        )
        self.browse_btn.grid(row=0, column=1, padx=(6, 0))

        row += 1
        self._add_helper_text(card, row, "Click `Browse` and choose the master Excel file you want to split by mentor.")
        row += 1
        lbl = ctk.CTkLabel(
            card, text="Sheet Name",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F", anchor="w"
        )
        lbl.grid(row=row, column=0, padx=(20, 12), pady=8, sticky="w")

        self.sheet_var = ctk.StringVar(value="")
        self.sheet_menu = ctk.CTkOptionMenu(
            card,
            values=["Select Excel file first"],
            variable=self.sheet_var,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            button_color=INPUT_BORDER, button_hover_color=PRIMARY,
            dropdown_font=ctk.CTkFont(family="Helvetica", size=13),
            corner_radius=8, height=38
        )
        self.sheet_menu.grid(row=row, column=1, padx=(0, 20), pady=8, sticky="ew")

        row += 1
        self._add_helper_text(card, row, "After selecting a file, choose the worksheet to use from this list.")
        row += 1
        fields = [
            ("Cohort", "cohort", "e.g. FS225"),
            ("Semester", "semester", "e.g. S1"),
            ("Module Code(s)", "module", "Comma-separated, e.g. BNU2474, BNU2475"),
        ]
        field_help = {
            "cohort": "Enter the cohort code you want to match against the `Cohort_Tag` values.",
            "semester": "Enter the semester you want to match, for example `S1`.",
            "module": "Enter one or more module codes separated by commas, such as `BNU2474, BNU2475`."
        }

        self.entries = {}
        for label, key, placeholder in fields:
            lbl = ctk.CTkLabel(
                card, text=label,
                font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                text_color="#1D1D1F", anchor="w"
            )
            lbl.grid(row=row, column=0, padx=(20, 12), pady=(10, 0), sticky="w")

            entry = ctk.CTkEntry(
                card, placeholder_text=placeholder,
                font=ctk.CTkFont(family="Helvetica", size=13),
                fg_color=INPUT_BG, border_width=1, border_color=INPUT_BORDER,
                corner_radius=8, height=40
            )
            entry.grid(row=row, column=1, padx=(0, 20), pady=(10, 0), sticky="ew")
            self.entries[key] = entry
            row += 1
            self._add_helper_text(card, row, field_help[key])
            row += 1

        lbl = ctk.CTkLabel(
            card, text="Output Folder",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F", anchor="w"
        )
        lbl.grid(row=row, column=0, padx=(20, 12), pady=(10, 0), sticky="w")

        output_frame = ctk.CTkFrame(card, fg_color="transparent")
        output_frame.grid(row=row, column=1, padx=(0, 20), pady=(10, 0), sticky="ew")
        output_frame.grid_columnconfigure(0, weight=1)

        self.output_entry = ctk.CTkEntry(
            output_frame, placeholder_text="Output folder path",
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG, border_width=1, border_color=INPUT_BORDER,
            corner_radius=8, height=40, state="readonly"
        )
        self.output_entry.grid(row=0, column=0, sticky="ew")

        browse_output_btn = ctk.CTkButton(
            output_frame, text="Browse",
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=SOFT_BLUE, hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT, corner_radius=8,
            height=38, width=80, command=self._browse_output_folder
        )
        browse_output_btn.grid(row=0, column=1, padx=(6, 0))
        row += 1
        self._add_helper_text(card, row, "Review the suggested folder or click `Browse` to choose another save location.")
        row += 1
        row = self._add_share_recipients_field(card, row)

        self._update_output_preview()
        for key in ("cohort", "semester", "module"):
            self.entries[key].bind("<KeyRelease>", lambda e: self._update_output_preview())
        self._make_action_bar()
        self._make_log_and_last_run()

    def _get_persisted_values(self):
        return {
            "excel_file": self.file_entry.get().strip(),
            "sheet_name": self.sheet_var.get().strip(),
            "cohort": self.entries["cohort"].get().strip(),
            "semester": self.entries["semester"].get().strip(),
            "module": self.entries["module"].get().strip(),
            "output_folder": self.output_entry.get().strip(),
            "share_enabled": bool(self.share_enabled_var.get()),
            "share_recipients": self._get_share_recipient_text(),
        }

    def _restore_saved_state(self):
        values = self._load_saved_values()
        if not values:
            return
        file_path = values.get("excel_file", "").strip()
        if file_path:
            self.file_entry.insert(0, file_path)
            if os.path.exists(file_path):
                self._load_sheet_names(file_path)
                saved_sheet = values.get("sheet_name", "").strip()
                if saved_sheet and saved_sheet in self.sheet_menu.cget("values"):
                    self.sheet_var.set(saved_sheet)
        for key in ("cohort", "semester", "module"):
            if values.get(key):
                self.entries[key].insert(0, values[key])
        saved_recipients = values.get("share_recipients", "").strip()
        if saved_recipients:
            self.share_recipients_text.delete("1.0", "end")
            self.share_recipients_text.insert("1.0", saved_recipients)
        self.share_enabled_var.set(bool(values.get("share_enabled", False)))
        self._toggle_share_inputs()
        self._update_output_preview()
        resolved_output = self._resolve_saved_output_folder(values.get("output_folder"))
        if resolved_output:
            self._set_entry_value(self.output_entry, resolved_output)
        required = ["excel_file", "sheet_name", "cohort", "semester", "module"]
        if all(values.get(key, "").strip() for key in required):
            self.last_run_params = (
                values["excel_file"].strip(),
                values["sheet_name"].strip(),
                values["cohort"].strip(),
                values["semester"].strip(),
                values["module"].strip()
            )
            self.rerun_btn.grid()

    def _browse_file(self):
        path = filedialog.askopenfilename(
            title="Select Excel file",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            self.file_entry.delete(0, "end")
            self.file_entry.insert(0, path)
            self._load_sheet_names(path)

    def _load_sheet_names(self, file_path):
        try:
            excel_file = pd.ExcelFile(file_path)
            sheet_names = excel_file.sheet_names or ["Sheet1"]
        except Exception as e:
            self.sheet_menu.configure(values=["Unable to load sheets"])
            self.sheet_var.set("Unable to load sheets")
            self.log(f"Error loading sheet names: {str(e)}")
            return

        self.sheet_menu.configure(values=sheet_names)
        self.sheet_var.set(sheet_names[0])

    def _sanitize_folder_part(self, value):
        safe = "".join(c for c in value if c.isalnum() or c in ('-', '_', ' ')).strip()
        return safe if safe else "NA"

    def _update_output_preview(self):
        cohort = self.entries["cohort"].get().strip()
        semester = self.entries["semester"].get().strip()
        module = self.entries["module"].get().strip()
        module_part = self._sanitize_folder_part("_".join(m.strip() for m in module.split(",") if m.strip())) if module else ""
        cohort_part = self._sanitize_folder_part(cohort) if cohort else ""
        semester_part = self._sanitize_folder_part(semester) if semester else ""
        date_str = datetime.now().strftime("%Y%m%d")
        parts = [date_str]
        if cohort_part:
            parts.append(f" - {cohort_part}")
        if semester_part:
            parts.append(f" - {semester_part}")
        if module_part:
            parts.append(f" - {module_part}")
        folder_name = "".join(parts)
        full_path = str(Path(self._output_base) / folder_name)
        self._set_entry_value(self.output_entry, full_path)

    def _on_run(self):
        if self.running:
            return
        self._save_current_values()
        file_path = self.file_entry.get().strip()
        sheet = self.sheet_var.get().strip()
        cohort = self.entries["cohort"].get().strip()
        semester = self.entries["semester"].get().strip()
        module_input = self.entries["module"].get().strip()
        if not file_path or not sheet or not cohort or not semester or not module_input:
            messagebox.showwarning("Incomplete", "Please fill in all fields.")
            return
        if sheet in {"Select Excel file first", "Unable to load sheets"}:
            messagebox.showwarning("Incomplete", "Please select a valid sheet name.")
            return
        if not os.path.exists(file_path):
            messagebox.showerror("Error", "File not found.")
            return
        try:
            self._validate_share_recipients_for_run()
        except ValueError as exc:
            messagebox.showwarning("SharePoint Recipients", str(exc))
            return
        self._clear_log()
        self._reset_run_state()
        self._set_status("Preparing run", "#9A6700")
        self.last_run_params = (file_path, sheet, cohort, semester, module_input)
        self.running = True
        self.run_btn.configure(state="disabled", text="Generating...")
        t = threading.Thread(target=self._run_filter, args=(file_path, sheet, cohort, semester, module_input), daemon=True)
        t.start()

    def _on_rerun(self):
        if self.running or not self.last_run_params:
            return
        file_path, sheet, cohort, semester, module_input = self.last_run_params
        self.file_entry.delete(0, "end")
        self.file_entry.insert(0, file_path)
        self._load_sheet_names(file_path)
        self.sheet_var.set(sheet)
        self.entries["cohort"].delete(0, "end")
        self.entries["cohort"].insert(0, cohort)
        self.entries["semester"].delete(0, "end")
        self.entries["semester"].insert(0, semester)
        self.entries["module"].delete(0, "end")
        self.entries["module"].insert(0, module_input)
        self._on_run()

    def _run_filter(self, file_path, sheet_name, cohort_input, semester_input, module_input):
        try:
            self._set_status("Loading workbook", "#9A6700")
            self.log(f"Loading Excel: {file_path}")
            df = pd.read_excel(file_path, sheet_name=sheet_name, dtype=str)
            self._set_status("Filtering records", "#9A6700")
            self.log(f"Loaded {len(df)} rows from sheet '{sheet_name}'")

            df.columns = df.columns.str.strip()

            if 'Semester' in df.columns:
                before = len(df)
                df['Semester_clean'] = df['Semester'].astype(str).str.strip().str.lower()
                filtered = df[df['Semester_clean'] == semester_input.strip().lower()]
                if len(filtered) > 0:
                    df = filtered
                self.log(f"Semester filter: {before} -> {len(df)} rows")
            else:
                self.log("'Semester' column not found, skipping semester filter")

            if 'Cohort_Tag' in df.columns:
                before = len(df)
                cohort_suffix = cohort_input.strip()[-3:]
                df['Cohort_clean'] = df['Cohort_Tag'].astype(str).str.strip()
                filtered = df[df['Cohort_clean'].str.endswith(cohort_suffix)]
                if len(filtered) > 0:
                    df = filtered
                self.log(f"Cohort filter (suffix {cohort_suffix}): {before} -> {len(df)} rows")
            else:
                self.log("'Cohort_Tag' column not found, skipping cohort filter")

            if module_input:
                before = len(df)
                module_codes = [c.strip() for c in module_input.split(",") if c.strip()]
                source_col = 'Module_Code' if 'Module_Code' in df.columns else ('Module Code' if 'Module Code' in df.columns else None)
                if source_col:
                    df['Module_Code_clean'] = df[source_col].astype(str).str.strip().str.lower()
                    module_set = {c.lower() for c in module_codes}
                    filtered = df[df['Module_Code_clean'].isin(module_set)]
                    if len(filtered) > 0:
                        df = filtered
                    self.log(f"Module filter: {before} -> {len(df)} rows")
                else:
                    self.log("Module code column not found, skipping module filter")

            if 'Mentor' not in df.columns:
                raise ValueError("Required column 'Mentor' not found")

            column_mapping = {
                'Student_ID': 'Student ID',
                'Module_Code': 'Module Code',
                'Module_Name': 'Module Name'
            }
            df = df.rename(columns={k: v for k, v in column_mapping.items() if k in df.columns})

            final_cols = [
                'Student ID', 'Name', 'Semester', 'Module Code', 'Module Name',
                'Assessment', 'Grade', 'Outcome', 'GPA', 'CGPA',
                'Min', 'Max', 'Average', 'Stdev', 'Mentor'
            ]
            df = df[[c for c in final_cols if c in df.columns]]

            output_dir = Path(self.output_entry.get().strip() or self._output_base)
            output_dir.mkdir(parents=True, exist_ok=True)
            self._set_status("Saving files", "#9A6700")
            created_files = []

            mentor_mapping = {}
            mentor_normalized = df['Mentor'].astype(str).str.strip().str.lower()
            missing_mask = df['Mentor'].isna() | (mentor_normalized == '')
            valid_df = df.loc[~missing_mask].copy()
            valid_df['_Mentor_Norm'] = mentor_normalized.loc[~missing_mask]

            for mentor_email, mdf in valid_df.groupby('_Mentor_Norm'):
                if pd.isna(mentor_email) or not str(mentor_email).strip():
                    continue
                safe = "".join(c for c in str(mentor_email).strip() if c.isalnum() or c in ('.', '@', '_', '-'))
                if 'Student ID' in mdf.columns:
                    mdf = mdf.sort_values('Student ID')
                file_path = output_dir / f"{safe}.xlsx"
                mdf.drop(columns=['_Mentor_Norm'], errors='ignore').to_excel(file_path, index=False)
                created_files.append(file_path)
                mentor_mapping[f"{safe}.xlsx"] = str(mentor_email).strip()
                self.log(f"Saved {safe}.xlsx ({len(mdf)} rows)")

            if mentor_mapping:
                map_df = pd.DataFrame(
                    [(k, v) for k, v in mentor_mapping.items()],
                    columns=['Output_File', 'Mentor_Email']
                ).sort_values('Output_File')
                mapping_file = output_dir / "1.Mentor Mapping.xlsx"
                map_df.to_excel(mapping_file, index=False)
                created_files.append(mapping_file)

            self.log(f"\nDone. Files saved to: {output_dir}")

        except Exception as e:
            self._set_status("Error", "#C62828")
            self._set_result_summary(f"Run failed: {str(e)}")
            self.log(f"Error: {str(e)}")
        else:
            summary = f"Last run: Cohort={cohort_input}, Semester={semester_input}, Module(s)={module_input}"
            self.last_run_label.configure(text=summary)
            self.rerun_btn.grid()
            self._set_last_output_dir(output_dir)
            base_summary = (
                f"Rows exported: {len(df)} | Mentor files created: {len(mentor_mapping)} | Output: {output_dir}"
            )
            upload_result = {"attempted": False, "uploaded_count": 0, "failed_count": 0, "share_granted_count": 0, "share_failed_count": 0, "errors": [], "share_errors": [], "folder_web_url": ""}
            if self._is_sharepoint_enabled() and created_files:
                self._set_status("Uploading and sharing in SharePoint", "#9A6700")
                try:
                    upload_result = self._upload_and_share_run_folder(output_dir, created_files)
                except Exception as exc:
                    upload_result = {"attempted": True, "uploaded_count": 0, "failed_count": len(created_files), "share_granted_count": 0, "share_failed_count": 0, "errors": [str(exc)], "share_errors": [], "folder_web_url": ""}
                    self.log(f"SharePoint upload/share setup failed: {exc}")
            self._apply_completion_status(base_summary, upload_result)
            self._notify_generation_complete(
                output_dir,
                "MasterData",
                {
                    "cohort": cohort_input,
                    "semester": semester_input,
                    "module": module_input,
                    "sharepoint_result": upload_result,
                },
            )
        finally:
            self.running = False
            self.run_btn.configure(state="normal", text="Generate")


class SettingsFrame(ctk.CTkScrollableFrame):
    def __init__(self, master):
        super().__init__(master, fg_color="transparent")
        self.grid_columnconfigure(0, weight=1)
        self._build_ui()
        self._load_runtime_settings()

    @property
    def settings_manager(self):
        return self.winfo_toplevel().settings_manager

    def _build_ui(self):
        header = ctk.CTkLabel(
            self, text="Settings",
            font=ctk.CTkFont(family="Segoe UI", size=25, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w",
        )
        header.grid(row=0, column=0, padx=40, pady=(20, 3), sticky="ew")

        subtitle = ctk.CTkLabel(
            self, text="Manage S3 source, download location, output base folder, and saved app behavior.",
            font=ctk.CTkFont(family="Segoe UI", size=13),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
        )
        subtitle.grid(row=1, column=0, padx=40, pady=(0, 14), sticky="ew")

        card = ctk.CTkFrame(
            self,
            fg_color=CARD_BG,
            corner_radius=14,
            border_width=1,
            border_color=CARD_BORDER
        )
        card.grid(row=2, column=0, padx=32, pady=(0, 16), sticky="nsew")
        card.grid_columnconfigure(1, weight=1)

        self.download_dir_var = ctk.StringVar()
        self.s3_bucket_var = ctk.StringVar()
        self.s3_key_var = ctk.StringVar()
        self.output_base_var = ctk.StringVar()
        self.aws_credentials_status_var = ctk.StringVar()
        self.aws_region_var = ctk.StringVar()
        self.sharepoint_enabled_var = ctk.BooleanVar(value=False)
        self.hide_sharepoint_features_var = ctk.BooleanVar(value=False)
        self.tenant_id_var = ctk.StringVar()
        self.client_id_var = ctk.StringVar()
        self.client_secret_var = ctk.StringVar()
        self.site_id_var = ctk.StringVar()
        self.document_library_drive_id_var = ctk.StringVar()
        self.sharepoint_folder_path_var = ctk.StringVar()
        self.settings_path_var = ctk.StringVar(value=str(self.settings_manager.settings_path))
        self.last_downloaded_var = ctk.StringVar()
        self.settings_feedback_var = ctk.StringVar(value="Update the values above and click `Save Settings` to update the settings file.")
        self.sharepoint_secret_visible = False

        row = 0
        fields = [
            (
                "S3 Download Folder",
                self.download_dir_var,
                "This folder stores the downloaded `MM_Combined.parquet` file used by the S3-based tabs.",
                "folder"
            ),
            (
                "S3 Bucket",
                self.s3_bucket_var,
                "Enter the bucket name that stores the parquet source file for EOS and ICA.",
                "entry"
            ),
            (
                "S3 Key",
                self.s3_key_var,
                "Enter the exact object key, for example `latest/MM_Combined.parquet`.",
                "entry"
            ),
            (
                "Default Output Base Folder",
                self.output_base_var,
                "This base folder is used to prefill output paths on this machine when saved paths are no longer valid.",
                "folder"
            ),
            (
                "AWS Credentials",
                self.aws_credentials_status_var,
                "Credentials are read from the local .env file and are not saved in Settings.",
                "status"
            ),
            (
                "AWS Region",
                self.aws_region_var,
                "Enter the AWS region used for the S3 connection, for example `ap-southeast-1`.",
                "entry"
            ),
            (
                "Settings File",
                self.settings_path_var,
                "This JSON file stores saved filters and settings so they still work after closing the app or using the compiled `.exe`.",
                "readonly"
            ),
            (
                "Last Downloaded File",
                self.last_downloaded_var,
                "Shows the most recent parquet file downloaded by EOS or ICA using the current settings.",
                "readonly"
            ),
        ]

        for label_text, variable, help_text, field_type in fields:
            label = ctk.CTkLabel(
                card,
                text=label_text,
                font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                text_color="#1D1D1F",
                anchor="w"
            )
            label.grid(row=row, column=0, padx=(20, 12), pady=(8, 0), sticky="w")

            if field_type == "folder":
                folder_frame = ctk.CTkFrame(card, fg_color="transparent")
                folder_frame.grid(row=row, column=1, padx=(0, 20), pady=(8, 0), sticky="ew")
                folder_frame.grid_columnconfigure(0, weight=1)

                entry = ctk.CTkEntry(
                    folder_frame,
                    textvariable=variable,
                    font=ctk.CTkFont(family="Helvetica", size=13),
                    fg_color=INPUT_BG,
                    border_width=1,
                    border_color=INPUT_BORDER,
                    corner_radius=8,
                    height=38
                )
                entry.grid(row=0, column=0, sticky="ew")
                if label_text == "S3 Download Folder":
                    self.download_dir_entry = entry
                    browse_command = self._browse_download_dir
                    extra_button_text = "Open Folder"
                    extra_button_command = self._open_download_dir
                else:
                    self.output_base_entry = entry
                    browse_command = self._browse_output_base_dir
                    extra_button_text = None
                    extra_button_command = None

                browse_btn = ctk.CTkButton(
                    folder_frame,
                    text="Browse",
                    font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                    fg_color=SOFT_BLUE,
                    hover_color=SOFT_BLUE_HOVER,
                    text_color=SOFT_BLUE_TEXT,
                    corner_radius=8,
                    height=38,
                    width=84,
                    command=browse_command
                )
                browse_btn.grid(row=0, column=1, padx=(6, 0))
                if extra_button_text:
                    extra_btn = ctk.CTkButton(
                        folder_frame,
                        text=extra_button_text,
                        font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                        fg_color=SOFT_BLUE,
                        hover_color=SOFT_BLUE_HOVER,
                        text_color=SOFT_BLUE_TEXT,
                        corner_radius=8,
                        height=38,
                        width=104,
                        command=extra_button_command
                    )
                    extra_btn.grid(row=0, column=2, padx=(6, 0))
            elif field_type == "status":
                status_label = ctk.CTkLabel(
                    card,
                    textvariable=variable,
                    font=ctk.CTkFont(family="Segoe UI", size=12),
                    text_color=TEXT_SECONDARY,
                    anchor="w",
                    justify="left",
                    wraplength=520,
                )
                status_label.grid(row=row, column=1, padx=(0, 20), pady=(8, 0), sticky="w")
            elif field_type == "readonly":
                readonly_frame = ctk.CTkFrame(card, fg_color="transparent")
                readonly_frame.grid(row=row, column=1, padx=(0, 20), pady=(8, 0), sticky="ew")
                readonly_frame.grid_columnconfigure(0, weight=1)

                entry = ctk.CTkEntry(
                    readonly_frame,
                    textvariable=variable,
                    font=ctk.CTkFont(family="Helvetica", size=13),
                    fg_color=INPUT_BG,
                    border_width=1,
                    border_color=INPUT_BORDER,
                    corner_radius=8,
                    height=38,
                    state="readonly"
                )
                entry.grid(row=0, column=0, sticky="ew")
                if label_text == "Settings File":
                    self.settings_path_entry = entry
                    button_text = "Open Folder"
                    button_command = self._open_settings_dir
                else:
                    self.last_downloaded_entry = entry
                    button_text = "Open Folder"
                    button_command = self._open_last_downloaded_dir

                open_btn = ctk.CTkButton(
                    readonly_frame,
                    text=button_text,
                    font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                    fg_color=SOFT_BLUE,
                    hover_color=SOFT_BLUE_HOVER,
                    text_color=SOFT_BLUE_TEXT,
                    corner_radius=8,
                    height=38,
                    width=96,
                    command=button_command
                )
                open_btn.grid(row=0, column=1, padx=(6, 0))
            else:
                if field_type == "secret":
                    secret_frame = ctk.CTkFrame(card, fg_color="transparent")
                    secret_frame.grid(row=row, column=1, padx=(0, 20), pady=(8, 0), sticky="ew")
                    secret_frame.grid_columnconfigure(0, weight=1)

                    entry = ctk.CTkEntry(
                        secret_frame,
                        textvariable=variable,
                        font=ctk.CTkFont(family="Helvetica", size=13),
                        fg_color=INPUT_BG,
                        border_width=1,
                        border_color=INPUT_BORDER,
                        corner_radius=8,
                        height=38,
                        show="*"
                    )
                    entry.grid(row=0, column=0, sticky="ew")

                    toggle_secret_btn = ctk.CTkButton(
                        secret_frame,
                        text="Show Secret",
                        font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                        fg_color=SOFT_BLUE,
                        hover_color=SOFT_BLUE_HOVER,
                        text_color=SOFT_BLUE_TEXT,
                        corner_radius=8,
                        height=38,
                        width=110,
                        command=self._toggle_secret_visibility
                    )
                    toggle_secret_btn.grid(row=0, column=1, padx=(6, 0))
                    self.toggle_secret_btn = toggle_secret_btn
                    self.secret_key_entry = entry
                else:
                    entry = ctk.CTkEntry(
                        card,
                        textvariable=variable,
                        font=ctk.CTkFont(family="Helvetica", size=13),
                        fg_color=INPUT_BG,
                        border_width=1,
                        border_color=INPUT_BORDER,
                        corner_radius=8,
                        height=38,
                        show=None
                    )
                    entry.grid(row=row, column=1, padx=(0, 20), pady=(8, 0), sticky="ew")

            row += 1
            help_label = ctk.CTkLabel(
                card,
                text=help_text,
                font=ctk.CTkFont(family="Segoe UI", size=12),
                text_color=TEXT_SECONDARY,
                anchor="w",
                justify="left",
                wraplength=520
            )
            help_label.grid(row=row, column=0, columnspan=2, padx=20, pady=(1, 5), sticky="w")
            row += 1

        hide_sharepoint_toggle = ctk.CTkCheckBox(
            card,
            text="Hide all SharePoint-related features",
            variable=self.hide_sharepoint_features_var,
            onvalue=True,
            offvalue=False,
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F",
            command=self._on_toggle_hide_sharepoint_features
        )
        hide_sharepoint_toggle.grid(row=row, column=0, columnspan=2, padx=20, pady=(12, 0), sticky="w")
        row += 1

        hide_sharepoint_help = ctk.CTkLabel(
            card,
            text="Turn this on to hide SharePoint settings and sharing controls while manual upload is being used instead.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=520
        )
        hide_sharepoint_help.grid(row=row, column=0, columnspan=2, padx=20, pady=(1, 5), sticky="w")
        row += 1

        self.sharepoint_section = ctk.CTkFrame(card, fg_color="transparent")
        self.sharepoint_section.grid(row=row, column=0, columnspan=2, padx=0, pady=0, sticky="ew")
        self.sharepoint_section.grid_columnconfigure(1, weight=1)
        sharepoint_parent = self.sharepoint_section
        sharepoint_row = 0

        sharepoint_title = ctk.CTkLabel(
            sharepoint_parent,
            text="SharePoint Upload",
            font=ctk.CTkFont(family="Helvetica", size=16, weight="bold"),
            text_color="#1D1D1F",
            anchor="w"
        )
        sharepoint_title.grid(row=sharepoint_row, column=0, columnspan=2, padx=20, pady=(12, 4), sticky="w")
        sharepoint_row += 1

        sharepoint_toggle = ctk.CTkCheckBox(
            sharepoint_parent,
            text="Enable automatic SharePoint upload after successful export",
            variable=self.sharepoint_enabled_var,
            onvalue=True,
            offvalue=False,
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color="#1D1D1F"
        )
        sharepoint_toggle.grid(row=sharepoint_row, column=0, columnspan=2, padx=20, pady=(2, 0), sticky="w")
        sharepoint_row += 1

        sharepoint_toggle_help = ctk.CTkLabel(
            sharepoint_parent,
            text="When enabled, the app uploads only the files created in the current run and overwrites matching files in SharePoint.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=520
        )
        sharepoint_toggle_help.grid(row=sharepoint_row, column=0, columnspan=2, padx=20, pady=(1, 5), sticky="w")
        sharepoint_row += 1

        sharepoint_fields = [
            (
                "Tenant ID",
                self.tenant_id_var,
                "Microsoft Entra tenant ID used for app-only authentication.",
                "entry",
            ),
            (
                "Client ID",
                self.client_id_var,
                "Application (client) ID for the Entra app registration that has Graph access.",
                "entry",
            ),
            (
                "Client Secret",
                self.client_secret_var,
                "Client secret for the Entra app registration. This is stored locally on this machine.",
                "secret_sharepoint",
            ),
            (
                "Site ID",
                self.site_id_var,
                "Optional reference field for the SharePoint site. This version uses the document library drive ID for uploads.",
                "entry",
            ),
            (
                "Document Library Drive ID",
                self.document_library_drive_id_var,
                "Graph drive ID for the target SharePoint document library.",
                "entry",
            ),
            (
                "SharePoint Folder Path",
                self.sharepoint_folder_path_var,
                "Folder path inside the document library, for example `Shared Documents/Reports/MM Output` or a library-relative subfolder as required by your drive.",
                "entry",
            ),
        ]

        for label_text, variable, help_text, field_type in sharepoint_fields:
            label = ctk.CTkLabel(
                sharepoint_parent,
                text=label_text,
                font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                text_color="#1D1D1F",
                anchor="w"
            )
            label.grid(row=sharepoint_row, column=0, padx=(20, 12), pady=(8, 0), sticky="w")

            if field_type == "secret_sharepoint":
                secret_frame = ctk.CTkFrame(sharepoint_parent, fg_color="transparent")
                secret_frame.grid(row=sharepoint_row, column=1, padx=(0, 20), pady=(8, 0), sticky="ew")
                secret_frame.grid_columnconfigure(0, weight=1)

                entry = ctk.CTkEntry(
                    secret_frame,
                    textvariable=variable,
                    font=ctk.CTkFont(family="Helvetica", size=13),
                    fg_color=INPUT_BG,
                    border_width=1,
                    border_color=INPUT_BORDER,
                    corner_radius=8,
                    height=38,
                    show="*"
                )
                entry.grid(row=0, column=0, sticky="ew")

                toggle_secret_btn = ctk.CTkButton(
                    secret_frame,
                    text="Show Secret",
                    font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                    fg_color=SOFT_BLUE,
                    hover_color=SOFT_BLUE_HOVER,
                    text_color=SOFT_BLUE_TEXT,
                    corner_radius=8,
                    height=38,
                    width=110,
                    command=lambda: self._toggle_secret_visibility("sharepoint")
                )
                toggle_secret_btn.grid(row=0, column=1, padx=(6, 0))
                self.sharepoint_secret_entry = entry
                self.sharepoint_toggle_secret_btn = toggle_secret_btn
            else:
                entry = ctk.CTkEntry(
                    sharepoint_parent,
                    textvariable=variable,
                    font=ctk.CTkFont(family="Helvetica", size=13),
                    fg_color=INPUT_BG,
                    border_width=1,
                    border_color=INPUT_BORDER,
                    corner_radius=8,
                    height=38,
                    show=None
                )
                entry.grid(row=sharepoint_row, column=1, padx=(0, 20), pady=(8, 0), sticky="ew")

            sharepoint_row += 1
            help_label = ctk.CTkLabel(
                sharepoint_parent,
                text=help_text,
                font=ctk.CTkFont(family="Segoe UI", size=12),
                text_color=TEXT_SECONDARY,
                anchor="w",
                justify="left",
                wraplength=520
            )
            help_label.grid(row=sharepoint_row, column=0, columnspan=2, padx=20, pady=(1, 5), sticky="w")
            sharepoint_row += 1

        row += 1

        action_frame = ctk.CTkFrame(card, fg_color="transparent")
        action_frame.grid(row=row, column=0, columnspan=2, padx=20, pady=(10, 8), sticky="w")
        for column in range(5):
            action_frame.grid_columnconfigure(column, weight=0)

        save_btn = ctk.CTkButton(
            action_frame,
            text="Save Settings",
            font=ctk.CTkFont(family="Helvetica", size=14, weight="bold"),
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOVER,
            text_color="white",
            corner_radius=10,
            height=42,
            command=self._save_runtime_settings
        )
        save_btn.grid(row=0, column=0, padx=(0, 8))

        test_btn = ctk.CTkButton(
            action_frame,
            text="Test S3 Connection",
            font=ctk.CTkFont(family="Helvetica", size=14, weight="bold"),
            fg_color=SUCCESS,
            hover_color=SUCCESS_HOVER,
            text_color="white",
            corner_radius=10,
            height=42,
            command=self._test_s3_connection
        )
        test_btn.grid(row=0, column=1, padx=(0, 8))

        sharepoint_test_btn = ctk.CTkButton(
            action_frame,
            text="Test SharePoint Connection",
            font=ctk.CTkFont(family="Helvetica", size=14, weight="bold"),
            fg_color=SUCCESS,
            hover_color=SUCCESS_HOVER,
            text_color="white",
            corner_radius=10,
            height=42,
            command=self._test_sharepoint_connection
        )
        sharepoint_test_btn.grid(row=0, column=2, padx=(0, 8))

        row += 1
        feedback_label = ctk.CTkLabel(
            card,
            textvariable=self.settings_feedback_var,
            font=ctk.CTkFont(family="Helvetica", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=520
        )
        feedback_label.grid(row=row, column=0, columnspan=2, padx=20, pady=(0, 16), sticky="w")

    def _load_runtime_settings(self):
        runtime = self.settings_manager.get_runtime_settings()
        self.download_dir_var.set(runtime["download_dir"])
        self.s3_bucket_var.set(runtime["s3_bucket"])
        self.s3_key_var.set(runtime["s3_key"])
        self.output_base_var.set(runtime["output_base_dir"])
        self.aws_credentials_status_var.set(
            "Credentials loaded from .env (values hidden)."
            if aws_credentials_available()
            else "Credentials missing from .env; S3 features need both AWS keys."
        )
        self.aws_region_var.set(runtime["aws_region"])
        self.sharepoint_enabled_var.set(runtime["sharepoint_enabled"])
        self.hide_sharepoint_features_var.set(runtime["hide_sharepoint_features"])
        self.tenant_id_var.set(runtime["tenant_id"])
        self.client_id_var.set(runtime["client_id"])
        self.client_secret_var.set(runtime["client_secret"])
        self.site_id_var.set(runtime["site_id"])
        self.document_library_drive_id_var.set(runtime["document_library_drive_id"])
        self.sharepoint_folder_path_var.set(runtime["sharepoint_folder_path"])
        self.last_downloaded_var.set(runtime["last_downloaded_file"])
        self._refresh_sharepoint_settings_ui()

    def _refresh_sharepoint_settings_ui(self):
        if not hasattr(self, "sharepoint_section"):
            return
        if self.hide_sharepoint_features_var.get():
            self.sharepoint_section.grid_remove()
        else:
            self.sharepoint_section.grid()

    def _on_toggle_hide_sharepoint_features(self):
        self._refresh_sharepoint_settings_ui()
        refresh = getattr(self.winfo_toplevel(), "refresh_sharepoint_visibility", None)
        if callable(refresh):
            refresh()

    def _browse_download_dir(self):
        folder = filedialog.askdirectory(title="Select S3 download folder")
        if folder:
            self.download_dir_var.set(folder)

    def _browse_output_base_dir(self):
        folder = filedialog.askdirectory(title="Select default output base folder")
        if folder:
            self.output_base_var.set(folder)

    def _open_download_dir(self):
        folder = self.download_dir_var.get().strip()
        if not folder:
            messagebox.showinfo("Download Folder", "No download folder is configured.")
            return
        if not os.path.exists(folder):
            messagebox.showerror("Download Folder", f"Folder not found:\n{folder}")
            return
        os.startfile(folder)

    def _open_settings_dir(self):
        folder = str(self.settings_manager.settings_path.parent)
        if not os.path.exists(folder):
            messagebox.showerror("Settings Folder", f"Folder not found:\n{folder}")
            return
        os.startfile(folder)

    def _open_last_downloaded_dir(self):
        file_path = self.last_downloaded_var.get().strip()
        if not file_path:
            messagebox.showinfo("Last Downloaded File", "No file has been downloaded yet.")
            return
        folder = str(Path(file_path).parent)
        if not os.path.exists(folder):
            messagebox.showerror("Last Downloaded File", f"Folder not found:\n{folder}")
            return
        os.startfile(folder)

    def _toggle_secret_visibility(self, secret_name="sharepoint"):
        self.sharepoint_secret_visible = not self.sharepoint_secret_visible
        self.sharepoint_secret_entry.configure(show="" if self.sharepoint_secret_visible else "*")
        self.sharepoint_toggle_secret_btn.configure(
            text="Hide Secret" if self.sharepoint_secret_visible else "Show Secret"
        )

    def _reset_runtime_settings(self):
        self.settings_manager.reset_runtime_settings()
        self._load_runtime_settings()
        self.sharepoint_secret_visible = False
        self.sharepoint_secret_entry.configure(show="*")
        self.sharepoint_toggle_secret_btn.configure(text="Show Secret")
        self.settings_feedback_var.set("Settings reset to this machine's default values.")

    def _clear_saved_filters(self):
        self.settings_manager.clear_saved_filters()
        self.settings_feedback_var.set("Saved ICA, EOS, and MasterData filters have been cleared.")

    def _build_runtime_values(self):
        return {
            "download_dir": self.download_dir_var.get().strip(),
            "s3_bucket": self.s3_bucket_var.get().strip(),
            "s3_key": self.s3_key_var.get().strip(),
            "output_base_dir": self.output_base_var.get().strip(),
            "aws_region": self.aws_region_var.get().strip(),
            "last_downloaded_file": self.last_downloaded_var.get().strip(),
            "sharepoint_enabled": bool(self.sharepoint_enabled_var.get()),
            "hide_sharepoint_features": bool(self.hide_sharepoint_features_var.get()),
            "tenant_id": self.tenant_id_var.get().strip(),
            "client_id": self.client_id_var.get().strip(),
            "client_secret": self.client_secret_var.get().strip(),
            "site_id": self.site_id_var.get().strip(),
            "document_library_drive_id": self.document_library_drive_id_var.get().strip(),
            "sharepoint_folder_path": self.sharepoint_folder_path_var.get().strip(),
        }

    def _validate_runtime_values(self, values):
        required_values = {
            "S3 download folder": values["download_dir"],
            "S3 bucket": values["s3_bucket"],
            "S3 key": values["s3_key"],
            "Default output base folder": values["output_base_dir"],
            "AWS region": values["aws_region"],
        }
        missing = [label for label, value in required_values.items() if not value]
        if missing:
            self.settings_feedback_var.set(f"Please fill in: {', '.join(missing)}.")
            return False

        for folder_key, label in (("download_dir", "download folder"), ("output_base_dir", "output base folder")):
            try:
                Path(values[folder_key]).mkdir(parents=True, exist_ok=True)
            except Exception as exc:
                self.settings_feedback_var.set(f"Could not create {label}: {exc}")
                return False

        if values.get("sharepoint_enabled") and not values.get("hide_sharepoint_features"):
            sharepoint_required = {
                "Tenant ID": values["tenant_id"],
                "Client ID": values["client_id"],
                "Client Secret": values["client_secret"],
                "Document library drive ID": values["document_library_drive_id"],
            }
            missing_sharepoint = [label for label, value in sharepoint_required.items() if not value]
            if missing_sharepoint:
                self.settings_feedback_var.set(f"Please fill in: {', '.join(missing_sharepoint)}.")
                return False
        return True

    def _validate_sharepoint_values_only(self, values):
        sharepoint_required = {
            "Tenant ID": values["tenant_id"],
            "Client ID": values["client_id"],
            "Client Secret": values["client_secret"],
            "Document library drive ID": values["document_library_drive_id"],
        }
        missing = [label for label, value in sharepoint_required.items() if not value]
        if missing:
            self.settings_feedback_var.set(f"Please fill in: {', '.join(missing)}.")
            return False
        return True

    def _test_sharepoint_connection(self):
        values = self._build_runtime_values()
        if values.get("hide_sharepoint_features"):
            self.settings_feedback_var.set("SharePoint features are currently hidden. Turn off `Hide all SharePoint-related features for now` to test the connection.")
            return
        if not values.get("sharepoint_enabled"):
            self.settings_feedback_var.set("Enable SharePoint upload first, then save or test the configuration.")
            return
        if not self._validate_sharepoint_values_only(values):
            return

        try:
            client = SharePointGraphClient(
                tenant_id=values["tenant_id"],
                client_id=values["client_id"],
                client_secret=values["client_secret"],
                drive_id=values["document_library_drive_id"],
                folder_path=values["sharepoint_folder_path"],
                site_id=values["site_id"],
            )
            try:
                access_token = client.get_access_token()
            except Exception as exc:
                self.settings_feedback_var.set(f"SharePoint connection failed at token request: {exc}")
                return

            root_client = SharePointGraphClient(
                tenant_id=values["tenant_id"],
                client_id=values["client_id"],
                client_secret=values["client_secret"],
                drive_id=values["document_library_drive_id"],
                folder_path="",
                site_id=values["site_id"],
            )
            try:
                root_metadata = root_client.get_folder_metadata(access_token)
            except Exception as exc:
                self.settings_feedback_var.set(f"SharePoint connection failed at drive root lookup: {exc}")
                return

            try:
                metadata = client.get_folder_metadata(access_token)
            except Exception as exc:
                if values["sharepoint_folder_path"].strip():
                    self.settings_feedback_var.set(
                        f"SharePoint connection failed at folder lookup `{values['sharepoint_folder_path']}`: {exc}"
                    )
                else:
                    self.settings_feedback_var.set(f"SharePoint connection failed at library root lookup: {exc}")
                return

            folder_name = metadata.get("name") or values["sharepoint_folder_path"] or root_metadata.get("name") or "library root"
            self.settings_feedback_var.set(
                f"SharePoint connection successful. Drive root is reachable and target folder is: {folder_name}"
            )
        except Exception as exc:
            self.settings_feedback_var.set(f"SharePoint connection failed: {exc}")

    def _test_s3_connection(self):
        values = self._build_runtime_values()
        if not self._validate_runtime_values(values):
            return
        try:
            require_aws_credentials()
            s3 = boto3.client("s3", region_name=values["aws_region"])
            s3.head_object(Bucket=values["s3_bucket"], Key=values["s3_key"])
            self.settings_feedback_var.set("S3 connection successful. Bucket, key, and credentials are working.")
        except Exception as exc:
            self.settings_feedback_var.set(f"S3 connection failed: {exc}")

    def _save_runtime_settings(self):
        values = self._build_runtime_values()
        if not self._validate_runtime_values(values):
            return

        self.settings_manager.update_runtime_settings(values)
        self.last_downloaded_var.set(self.settings_manager.get_runtime_settings()["last_downloaded_file"])
        self.winfo_toplevel().refresh_sharepoint_visibility()
        self.settings_feedback_var.set("Settings saved. Future runs will use these values on this machine.")


class CombinedMentorMenteeApp(ctk.CTk):
    MODE_LABELS = {
        "ICA": "ICA",
        "EOS": "EOS",
        "MasterData": "MasterData",
        "Settings": "Settings",
    }
    TAB_ORDER = ("ICA", "EOS", "MasterData", "Settings")

    def __init__(self):
        super().__init__()
        self.settings_manager = SettingsManager()
        self.title("Mentor-Mentee Combined Filter")
        if WINDOW_ICON_PATH.is_file():
            try:
                self.iconbitmap(str(WINDOW_ICON_PATH))
            except TclError:
                pass
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        self.geometry(f"{min(1100, max(800, screen_width - 72))}x{min(820, max(640, screen_height - 96))}")
        self.minsize(min(760, max(680, screen_width - 48)), min(600, max(560, screen_height - 80)))
        self.configure(fg_color=BG_COLOR)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=0)
        self.grid_rowconfigure(1, weight=1)
        saved_tab = self.settings_manager.get_selected_tab(default="ICA")
        if saved_tab not in set(self.TAB_ORDER):
            saved_tab = "ICA"
        self.current_tab = ctk.StringVar(value=saved_tab)
        self.mode_tabs = {}
        self.frames = {}
        self._build_ui()
        self._center_window()

    def _build_ui(self):
        self._build_mode_tabs()

        self.content = ctk.CTkFrame(self, fg_color="transparent")
        self.content.grid(row=1, column=0, padx=20, pady=(0, 20), sticky="nsew")
        self.content.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(0, weight=1)

        self.ica_frame = ICAFrame(self.content)
        self.ica_frame.grid(row=0, column=0, sticky="nsew")

        self.eos_frame = EOSFrame(self.content)
        self.eos_frame.grid(row=0, column=0, sticky="nsew")

        self.masterdata_frame = MasterDataFrame(self.content)
        self.masterdata_frame.grid(row=0, column=0, sticky="nsew")

        self.settings_frame = SettingsFrame(self.content)
        self.settings_frame.grid(row=0, column=0, sticky="nsew")

        self.frames = {
            "ICA": self.ica_frame,
            "EOS": self.eos_frame,
            "MasterData": self.masterdata_frame,
            "Settings": self.settings_frame,
        }
        self.refresh_sharepoint_visibility()
        self._show_tab(self.current_tab.get())

    def _build_mode_tabs(self):
        tab_frame = ctk.CTkFrame(
            self,
            fg_color="transparent"
        )
        tab_frame.grid(row=0, column=0, padx=20, pady=(18, 10), sticky="n")

        for idx, mode in enumerate(self.TAB_ORDER):
            btn = ctk.CTkButton(
                tab_frame,
                text=self.MODE_LABELS[mode],
                command=lambda selected_mode=mode: self._on_mode_change(selected_mode),
                font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                corner_radius=12,
                height=38,
                width=124
            )
            btn.grid(row=0, column=idx, padx=(0, 8), sticky="w")
            self.mode_tabs[mode] = btn

        self._refresh_mode_tabs()

    def _refresh_mode_tabs(self):
        if not hasattr(self, "mode_tabs"):
            return

        active_mode = self.current_tab.get()
        for mode, button in self.mode_tabs.items():
            is_active = mode == active_mode
            button.configure(
                fg_color=CARD_BG if is_active else SOFT_BLUE,
                hover_color=CARD_BG if is_active else SOFT_BLUE_HOVER,
                text_color=PRIMARY if is_active else SOFT_BLUE_TEXT,
                border_width=1 if is_active else 0,
                border_color=PRIMARY if is_active else SOFT_BLUE
            )

    def _on_mode_change(self, selected_mode):
        if selected_mode not in set(self.TAB_ORDER):
            return
        if selected_mode == self.current_tab.get():
            self._refresh_mode_tabs()
            return
        self.current_tab.set(selected_mode)
        self._show_tab(selected_mode)

    def _show_tab(self, tab_name):
        if tab_name not in set(self.TAB_ORDER):
            tab_name = "ICA"
            self.current_tab.set(tab_name)
        for name, frm in self.frames.items():
            if name == tab_name:
                frm.grid(row=0, column=0, sticky="nsew")
            else:
                frm.grid_remove()
        frame = self.frames.get(tab_name)
        if frame is not None:
            frame.tkraise()
        try:
            self.settings_manager.set_selected_tab(tab_name)
        except Exception:
            pass
        self._refresh_mode_tabs()

    def get_runtime_settings(self):
        return self.settings_manager.get_runtime_settings()

    def refresh_sharepoint_visibility(self):
        for frame in (getattr(self, "ica_frame", None), getattr(self, "eos_frame", None), getattr(self, "masterdata_frame", None)):
            if frame and hasattr(frame, "_refresh_sharepoint_run_ui"):
                frame._refresh_sharepoint_run_ui()
        settings_frame = getattr(self, "settings_frame", None)
        if settings_frame and hasattr(settings_frame, "_refresh_sharepoint_settings_ui"):
            settings_frame._refresh_sharepoint_settings_ui()

    def _center_window(self):
        self.update_idletasks()
        w = self.winfo_width()
        h = self.winfo_height()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        h = min(h, sh - 80)
        x = (sw - w) // 2
        y = max((sh - h) // 2, 20)
        self.geometry(f"{w}x{h}+{x}+{y}")


if __name__ == "__main__":
    app = CombinedMentorMenteeApp()
    app.mainloop()
'''
_BLAST_EMAIL_SOURCE = r'''
import customtkinter as ctk
from tkinter import TclError, filedialog, ttk, messagebox
from pathlib import Path
import pandas as pd
import glob
import os
import json
import tempfile
import webbrowser
import threading
import queue
import re
from datetime import datetime
from email.utils import parseaddr
from dotenv import load_dotenv

load_dotenv(dotenv_path=Path(__file__).resolve().parent / ".env", override=True)

BG_COLOR = "#F3F7FB"
CARD_BG = "#FFFFFF"
CARD_BORDER = "#D8E2ED"
INPUT_BG = "#F6F8FB"
INPUT_BORDER = "#7F8C99"
TEXT_PRIMARY = "#1D2939"
TEXT_SECONDARY = "#526173"
PRIMARY = "#0B5CAD"
PRIMARY_HOVER = "#084B8A"
SECONDARY = "#556579"
SECONDARY_HOVER = "#3F4E60"
SUCCESS = "#1F7A4D"
SUCCESS_HOVER = "#17633E"
WARNING = "#8A4B00"
SOFT_BLUE = "#EAF3FC"
SOFT_BLUE_HOVER = "#DCEBFA"
SOFT_BLUE_TEXT = "#0B3A67"
NAV_BG = "#EDF3F9"
TABLE_BG = "#FFFFFF"
TABLE_ALT_BG = "#F5F8FC"
TABLE_HEADER_BG = "#EAF0F6"
TABLE_BORDER = "#D8E2ED"
WINDOW_ICON_PATH = Path(__file__).resolve().parent / "IMU_Logo_Icon.ico"

DEFAULT_HTML_BODY = """<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <style>
    body {
      font-family: sans-serif;
      color: #333;
      line-height: 1.6;
      margin: 0;
      padding: 0;
    }
    .email-body {
      padding: 20px;
      text-align: left;
    }
    .info-section {
      margin-bottom: 20px;
    }
    .info-section p {
      margin: 4px 0;
    }
    .note {
      color: #999;
      font-size: 0.75em;
      margin-top: 10px;
    }
  </style>
</head>
<body>
  <div class="email-body">
Dear <a href="mailto:%MentorName%">%MentorName%</a>,

    <p>Please find attached your mentees' results for <strong>[%Cohort%]</strong> - <strong>[%Module%]</strong> for your kind perusal.&nbsp;</p>

    <p>If there are any issues regarding the examination results, please contact the Examination Unit at
    <a href="mailto:examunitdept@imu.edu.my">examunitdept@imu.edu.my</a>.
    </p>

    <div class="note">
      <p><em>This is an automatically generated email. Please do not reply. This email inbox is not being monitored.</em></p>
    </div>
  </div>
</body>
</html>"""

DEFAULT_SUBJECT = "Mentor Mentee Interim ResultsFiles - %Cohort% - %Module% - %AssessmentType%"
EOS_DEFAULT_SUBJECT = "Mentor Mentee EOS Interim Files - %Cohort%"
MASTERDATA_DEFAULT_SUBJECT = "Mentor Mentee MasterData Files - %Cohort% - %Module%"
DEFAULT_COHORT = "CH126"
DEFAULT_MODULE = "CH210101-1, CH210104-1"
DEFAULT_ASSESSMENT = ""
DEFAULT_FROM = "no-reply@imu.edu.my"
DEFAULT_SEND_FROM = "dataops_user1@imu.edu.my"
REQUIRED_RECIPIENT_DOMAIN = "@imu.edu.my"
EMAIL_TEMPLATE_SETTINGS_FILE = "mm_blast_email_template.json"
EOS_DEFAULT_HTML_BODY = """<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <style>
    body {
      font-family: sans-serif;
      color: #333;
      line-height: 1.6;
      margin: 0;
      padding: 0;
    }
    .email-body {
      padding: 20px;
      text-align: left;
    }
    .info-section {
      margin-bottom: 20px;
    }
    .info-section p {
      margin: 4px 0;
    }
    .note {
      color: #999;
      font-size: 0.75em;
      margin-top: 10px;
    }
  </style>
</head>
<body>
  <div class="email-body">
Dear <a href="mailto:%MentorName%">%MentorName%</a>,

    <p>Please find attached your mentees' results for <strong>[%Cohort%]</strong> for your kind perusal.&nbsp;</p>

    <p>Should there be any issues concerning the examination results, please contact the Examination Unit via email
      <a href="mailto:examunitdept@imu.edu.my">examunitdept@imu.edu.my</a>
    </p>

    <div class="note">
      <p><em>This is an automatically generated email. Please do not reply. This email inbox is not being monitored.</em></p>
    </div>
  </div>
</body>
</html>"""
MASTERDATA_DEFAULT_HTML_BODY = """<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <style>
    body {
      font-family: sans-serif;
      color: #333;
      line-height: 1.6;
      margin: 0;
      padding: 0;
    }
    .email-body {
      padding: 20px;
      text-align: left;
    }
    .info-section {
      margin-bottom: 20px;
    }
    .info-section p {
      margin: 4px 0;
    }
    .note {
      color: #999;
      font-size: 0.75em;
      margin-top: 10px;
    }
  </style>
</head>
<body>
  <div class="email-body">
Dear <a href="mailto:%MentorName%">%MentorName%</a>,

    <p>Please find attached your mentees' master data files for <strong>[%Cohort%]</strong> - <strong>[%Module%]</strong> for your kind perusal.&nbsp;</p>

    <p>Should there be any issues concerning the attached files, please contact the Examination Unit via email
      <a href="mailto:examunitdept@imu.edu.my">examunitdept@imu.edu.my</a>
    </p>

    <div class="note">
      <p><em>This is an automatically generated email. Please do not reply. This email inbox is not being monitored.</em></p>
    </div>
  </div>
</body>
</html>"""

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


class BlastEmailFrame(ctk.CTkFrame):
    MODE_LABELS = {
        "ICA": "ICA",
        "EOS": "EOS",
        "MasterData": "MasterData",
    }

    def __init__(self, master, show_mode_tabs=True, show_header=True):
        super().__init__(master, fg_color=BG_COLOR)

        self.show_mode_tabs = show_mode_tabs
        self.show_header = show_header
        self.data_rows = []
        self.mapping_df = None
        self.section_cards = {}
        self.blast_mode = ctk.StringVar(value="ICA")
        self.folder_path = ctk.StringVar()
        self.cohort = ctk.StringVar(value=DEFAULT_COHORT)
        self.module_code = ctk.StringVar(value=DEFAULT_MODULE)
        self.assessment_type = ctk.StringVar(value=DEFAULT_ASSESSMENT)
        self.from_address = ctk.StringVar(value=DEFAULT_FROM)
        self.send_from = ctk.StringVar(value=DEFAULT_SEND_FROM)
        self._outlook_accounts_loading = False
        self.email_template_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), EMAIL_TEMPLATE_SETTINGS_FILE)
        self.email_templates = self._load_saved_email_template()
        self.subject_text = ctk.StringVar(value=self.email_templates["ICA"]["subject"])
        self.active_template_mode = "ICA"
        self.mapping_file_label_text = ctk.StringVar(value="Select a folder first")
        self.mapping_status_text = ctk.StringVar(value="Mapping not loaded")
        self.mapping_loaded_path = None
        self.mapping_loaded_mtime_ns = None
        self.mapping_loaded_at = None
        self.status_text = ctk.StringVar(value="Ready to load a mentor mapping folder.")
        self.send_summary_text = ctk.StringVar(value="No mapping loaded.")
        self.email_save_status = ctk.StringVar(value="")
        self.email_content_visible = False
        self.sending = False
        self.send_total = 0
        self.log_queue = queue.Queue()
        self.log_visible = False
        self.mode_tabs = {}

        self._build_styles()
        self._build_ui()
        self.after(100, self._process_log_queue)
        self.after(1000, self._refresh_mapping_file_status)

    def _build_styles(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "Mentor.Treeview",
            font=("Segoe UI", 10),
            rowheight=34,
            background=TABLE_BG,
            fieldbackground=TABLE_BG,
            foreground=TEXT_PRIMARY,
            borderwidth=0,
            relief="flat"
        )
        style.configure(
            "Mentor.Treeview.Heading",
            font=("Segoe UI Semibold", 10),
            background=TABLE_HEADER_BG,
            foreground=TEXT_SECONDARY,
            borderwidth=0,
            relief="flat",
            padding=(10, 10)
        )
        style.map(
            "Mentor.Treeview",
            background=[("selected", "#E6F1FF")],
            foreground=[("selected", TEXT_PRIMARY)]
        )
        style.map("Mentor.Treeview.Heading", background=[("active", SOFT_BLUE_HOVER)])

    def _load_saved_email_template(self):
        fallback = self._default_email_templates()
        try:
            if not os.path.exists(self.email_template_path):
                return fallback
            with open(self.email_template_path, "r", encoding="utf-8") as f:
                data = json.load(f)

            if isinstance(data.get("ICA"), dict) or isinstance(data.get("EOS"), dict) or isinstance(data.get("MasterData"), dict):
                templates = {}
                for mode in ("ICA", "EOS", "MasterData"):
                    mode_data = data.get(mode, {})
                    defaults = fallback[mode]
                    subject = mode_data.get("subject", defaults["subject"])
                    body = mode_data.get("body", defaults["body"])
                    if not isinstance(subject, str) or not isinstance(body, str):
                        return fallback
                    templates[mode] = {"subject": subject, "body": body}
            else:
                templates = {
                    "ICA": {
                        "subject": data.get("subject", DEFAULT_SUBJECT),
                        "body": data.get("body", DEFAULT_HTML_BODY),
                    },
                    "EOS": fallback["EOS"],
                    "MasterData": fallback["MasterData"],
                }

            if not all(
                isinstance(templates[mode]["subject"], str) and isinstance(templates[mode]["body"], str)
                for mode in ("ICA", "EOS", "MasterData")
            ):
                return fallback

            if templates["EOS"] == templates["ICA"]:
                templates["EOS"] = fallback["EOS"].copy()
            if templates["MasterData"] == templates["ICA"] or templates["MasterData"] == templates["EOS"]:
                templates["MasterData"] = fallback["MasterData"].copy()

            return templates
        except Exception:
            return fallback

    def _default_email_templates(self):
        return {
            "ICA": {"subject": DEFAULT_SUBJECT, "body": DEFAULT_HTML_BODY},
            "EOS": {"subject": EOS_DEFAULT_SUBJECT, "body": EOS_DEFAULT_HTML_BODY},
            "MasterData": {"subject": MASTERDATA_DEFAULT_SUBJECT, "body": MASTERDATA_DEFAULT_HTML_BODY},
        }

    def _get_current_mode(self):
        return self.blast_mode.get()

    def _store_current_mode_template(self):
        mode = self.active_template_mode
        if not hasattr(self, "body_text"):
            return
        self.email_templates[mode] = {
            "subject": self.subject_text.get(),
            "body": self.body_text.get("1.0", "end-1c")
        }

    def _load_mode_template_into_fields(self):
        mode = self._get_current_mode()
        template = self.email_templates.get(mode, {})
        defaults = self._default_email_templates()[mode]
        self.subject_text.set(template.get("subject", defaults["subject"]))
        if hasattr(self, "body_text"):
            self.body_text.delete("1.0", "end")
            self.body_text.insert("1.0", template.get("body", defaults["body"]))

    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=0)
        row = 0
        if self.show_mode_tabs:
            self._build_mode_tabs()
            row = 1

        if self.show_header:
            header = ctk.CTkLabel(
                self,
                text="Review and send mentor files",
                font=ctk.CTkFont(family="Segoe UI", size=25, weight="bold"),
                text_color=TEXT_PRIMARY,
                anchor="w",
            )
            header.grid(row=row, column=0, columnspan=2, padx=20, pady=(8, 2), sticky="w")
            row += 1

            subtitle = ctk.CTkLabel(
                self,
                text="Load the generated folder, check each mentor mapping, and review the selected recipients.",
                font=ctk.CTkFont(family="Segoe UI", size=13),
                text_color=TEXT_SECONDARY,
                anchor="w",
                justify="left",
            )
            subtitle.grid(row=row, column=0, columnspan=2, padx=20, pady=(0, 8), sticky="w")
            row += 1

        approval_notice = ctk.CTkFrame(
            self,
            fg_color="#FFF4E5",
            corner_radius=10,
            border_width=1,
            border_color="#E9C58B",
        )
        approval_notice.grid(row=row, column=0, columnspan=2, padx=20, pady=(4, 10), sticky="ew")
        approval_notice.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            approval_notice,
            text="Before sending: confirm Exam Unit has approved the uploaded folder for release to mentors.",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=WARNING,
            anchor="w",
            justify="left",
            wraplength=600,
        ).grid(row=0, column=0, padx=14, pady=10, sticky="ew")
        row += 1
        self.content_row = row
        self.grid_rowconfigure(self.content_row, weight=1)

        self.content = ctk.CTkScrollableFrame(
            self,
            fg_color="transparent",
            scrollbar_button_color="#C3D9F3",
            scrollbar_button_hover_color="#AFCDEB"
        )
        self.content.grid(row=self.content_row, column=0, padx=(20, 10), pady=(0, 12), sticky="nsew")
        self.content.grid_columnconfigure(0, weight=1)

        self._build_config_card()
        self._build_email_card()
        self._build_preview_card()
        self._build_action_card()
        self._build_quick_nav()

    def _build_mode_tabs(self):
        tab_frame = ctk.CTkFrame(
            self,
            fg_color="transparent"
        )
        tab_frame.grid(row=0, column=0, columnspan=2, padx=20, pady=(18, 0), sticky="n")

        self.mode_tabs = {}
        for idx, mode in enumerate(("ICA", "EOS", "MasterData")):
            btn = ctk.CTkButton(
                tab_frame,
                text=self.MODE_LABELS[mode],
                command=lambda selected_mode=mode: self._on_mode_change(selected_mode),
                font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                corner_radius=12,
                height=38,
                width=124
            )
            btn.grid(row=0, column=idx, padx=(0, 8), sticky="w")
            self.mode_tabs[mode] = btn

        self._refresh_mode_tabs()

    def _build_card(self, row, column, title, subtitle=None, columnspan=1, section_key=None):
        card = ctk.CTkFrame(
            self.content,
            fg_color=CARD_BG,
            corner_radius=18,
            border_width=1,
            border_color=CARD_BORDER
        )
        card.grid(row=row, column=column, columnspan=columnspan, padx=10, pady=8, sticky="nsew")
        card.grid_columnconfigure(0, weight=1)
        if section_key:
            self.section_cards[section_key] = card

        title_label = ctk.CTkLabel(
            card,
            text=title,
            font=ctk.CTkFont(family="Helvetica", size=18, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        title_label.grid(row=0, column=0, padx=16, pady=(14, 2), sticky="w")

        if subtitle:
            subtitle_label = ctk.CTkLabel(
                card,
                text=subtitle,
                font=ctk.CTkFont(family="Helvetica", size=12),
                text_color=TEXT_SECONDARY,
                anchor="w"
            )
            subtitle_label.grid(row=1, column=0, padx=16, pady=(0, 10), sticky="w")
            start_row = 2
        else:
            start_row = 1
        return card, start_row

    def _add_field(self, parent, row, label_text, help_text, widget_builder):
        label = ctk.CTkLabel(
            parent,
            text=label_text,
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        label.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="w")
        widget_builder(row)
        row += 1
        help_label = ctk.CTkLabel(
            parent,
            text=help_text,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=360
        )
        help_label.grid(row=row, column=0, padx=16, pady=(1, 4), sticky="w")
        return row + 1

    def _build_config_card(self):
        card, row = self._build_card(
            0,
            0,
            "Source File",
            "Choose the mentor-file folder, confirm the mapping file, and fill in the email placeholders.",
            section_key="source"
        )
        card.grid_columnconfigure(0, weight=1)

        def folder_widget(r):
            frame = ctk.CTkFrame(card, fg_color="transparent")
            frame.grid(row=r, column=0, padx=16, pady=(6, 0), sticky="ew")
            frame.grid_columnconfigure(0, weight=1)

            self.folder_entry = ctk.CTkEntry(
                frame,
                textvariable=self.folder_path,
                font=ctk.CTkFont(family="Helvetica", size=13),
                fg_color=INPUT_BG,
                border_color=INPUT_BORDER,
                corner_radius=8,
                height=38
            )
            self.folder_entry.grid(row=0, column=0, sticky="ew")
            self.folder_entry.bind("<Return>", lambda _event: self._load_source_folder_from_entry())

            self.browse_btn = ctk.CTkButton(
                frame,
                text="Browse",
                command=self._browse_folder,
                font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                fg_color=SOFT_BLUE,
                hover_color=SOFT_BLUE_HOVER,
                text_color=SOFT_BLUE_TEXT,
                corner_radius=8,
                height=38,
                width=96
            )
            self.browse_btn.grid(row=0, column=1, padx=(6, 0))

        row = self._add_field(
            card,
            row,
            "Folder Path",
            "Select the output folder that contains the mentor Excel files and `1.Mentor Mapping.xlsx`.",
            folder_widget
        )

        def mapping_widget(r):
            frame = ctk.CTkFrame(card, fg_color="transparent")
            frame.grid(row=r, column=0, padx=16, pady=(6, 0), sticky="ew")
            frame.grid_columnconfigure(0, weight=1)

            self.mapping_file_label = ctk.CTkLabel(
                frame,
                textvariable=self.mapping_file_label_text,
                font=ctk.CTkFont(family="Helvetica", size=12),
                text_color=TEXT_SECONDARY,
                anchor="w",
                justify="left",
                wraplength=360
            )
            self.mapping_file_label.grid(row=0, column=0, sticky="w")

            self.mapping_status_label = ctk.CTkLabel(
                frame,
                textvariable=self.mapping_status_text,
                font=ctk.CTkFont(family="Helvetica", size=11, weight="bold"),
                text_color=TEXT_SECONDARY,
                anchor="w"
            )
            self.mapping_status_label.grid(row=1, column=0, pady=(3, 0), sticky="w")

            self.load_btn = ctk.CTkButton(
                frame,
                text="Load Mapping",
                command=self._load_mapping,
                font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
                fg_color=SOFT_BLUE,
                hover_color=SOFT_BLUE_HOVER,
                text_color=SOFT_BLUE_TEXT,
                corner_radius=8,
                height=36,
                width=128
            )
            self.load_btn.grid(row=0, column=1, rowspan=2, padx=(10, 0), sticky="e")

        row = self._add_field(
            card,
            row,
            "Mapping File",
            "This file is detected from the selected folder. Click `Load Mapping` after choosing the folder.",
            mapping_widget
        )

        placeholder_header = ctk.CTkLabel(
            card,
            text="Email Placeholder Details",
            font=ctk.CTkFont(family="Helvetica", size=14, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        placeholder_header.grid(row=row, column=0, padx=16, pady=(10, 2), sticky="w")
        row += 1

        self.cohort_label = ctk.CTkLabel(
            card,
            text="Cohort",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        self.cohort_label.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="w")

        row += 1
        self.cohort_entry = ctk.CTkEntry(
            card,
            textvariable=self.cohort,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=38
        )
        self.cohort_entry.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="ew")

        row += 1
        self.cohort_help_label = ctk.CTkLabel(
            card,
            text="Enter the cohort text that should replace `%Cohort%` in the subject and email body.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=360
        )
        self.cohort_help_label.grid(row=row, column=0, padx=16, pady=(1, 4), sticky="w")
        row += 1

        self.module_label = ctk.CTkLabel(
            card,
            text="Module",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        self.module_label.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="w")

        row += 1
        self.module_entry = ctk.CTkEntry(
            card,
            textvariable=self.module_code,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=38
        )
        self.module_entry.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="ew")

        row += 1
        self.module_help_label = ctk.CTkLabel(
            card,
            text="Enter the module text that should replace `%Module%`, for example one code or a comma-separated list.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=360
        )
        self.module_help_label.grid(row=row, column=0, padx=16, pady=(1, 4), sticky="w")
        row += 1

        self.assessment_label = ctk.CTkLabel(
            card,
            text="Assessment Type",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        self.assessment_label.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="w")

        row += 1
        self.assessment_entry = ctk.CTkEntry(
            card,
            textvariable=self.assessment_type,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=38
        )
        self.assessment_entry.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="ew")

        row += 1
        self.assessment_help_label = ctk.CTkLabel(
            card,
            text="Enter the assessment text that should replace `%AssessmentType%`, for example Class Test 1.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=360
        )
        self.assessment_help_label.grid(row=row, column=0, padx=16, pady=(1, 4), sticky="w")
        row += 1

        sender_header = ctk.CTkLabel(
            card,
            text="Sender Details",
            font=ctk.CTkFont(family="Helvetica", size=14, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        sender_header.grid(row=row, column=0, padx=16, pady=(10, 2), sticky="w")
        row += 1

        sender_frame = ctk.CTkFrame(card, fg_color="transparent")
        sender_frame.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="ew")
        sender_frame.grid_columnconfigure((0, 1), weight=1)

        from_label = ctk.CTkLabel(
            sender_frame,
            text="From Address",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        from_label.grid(row=0, column=0, padx=(0, 8), pady=(0, 4), sticky="w")

        send_from_label = ctk.CTkLabel(
            sender_frame,
            text="Send Using Outlook Account",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        send_from_label.grid(row=0, column=1, padx=(8, 0), pady=(0, 4), sticky="w")

        self.from_address_entry = ctk.CTkEntry(
            sender_frame,
            textvariable=self.from_address,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=38
        )
        self.from_address_entry.grid(row=1, column=0, padx=(0, 8), sticky="ew")

        account_controls = ctk.CTkFrame(sender_frame, fg_color="transparent")
        account_controls.grid(row=1, column=1, padx=(8, 0), sticky="ew")
        account_controls.grid_columnconfigure(0, weight=1)

        self.send_from_combo = ctk.CTkComboBox(
            account_controls,
            variable=self.send_from,
            values=[DEFAULT_SEND_FROM],
            state="readonly",
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=38
        )
        self.send_from_combo.grid(row=0, column=0, padx=(0, 6), sticky="ew")

        self.refresh_accounts_btn = ctk.CTkButton(
            account_controls,
            text="Refresh",
            command=self._refresh_outlook_accounts,
            width=76,
            height=38,
            corner_radius=8,
            fg_color=SOFT_BLUE,
            hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT,
            border_width=1,
            border_color=CARD_BORDER
        )
        self.refresh_accounts_btn.grid(row=0, column=1, sticky="e")

        sender_help = ctk.CTkLabel(
            card,
            text="The From Address is shown to recipients. Send Using Outlook Account must match an account in your Outlook profile. Click Refresh to load accounts in your Outlook profile. To show only the From Address, the selected account needs Send As permission; Send on Behalf displays both names.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=360
        )
        sender_help.grid(row=row + 1, column=0, padx=16, pady=(1, 4), sticky="w")

    def _build_email_card(self):
        card, row = self._build_card(
            1,
            0,
            "Email Content",
            "Edit the subject and HTML body. Placeholders like `%Cohort%`, `%Module%`, `%AssessmentType%`, and `%MentorName%` are filled automatically.",
            section_key="email"
        )
        self.email_card = card
        card.grid_columnconfigure(0, weight=1)
        card.grid_columnconfigure(1, weight=0)

        self.email_toggle_btn = ctk.CTkButton(
            card,
            text="View Email Content",
            command=self._toggle_email_content,
            font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
            fg_color=SOFT_BLUE,
            hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT,
            corner_radius=8,
            height=34,
            width=170
        )
        self.email_toggle_btn.grid(row=0, column=1, padx=(8, 16), pady=(12, 2), sticky="e")

        self.email_content_frame = ctk.CTkFrame(card, fg_color="transparent")
        self.email_content_frame.grid(row=row, column=0, columnspan=2, padx=0, pady=0, sticky="nsew")
        self.email_content_frame.grid_columnconfigure(0, weight=1)
        content = self.email_content_frame

        def subject_widget(r):
            self.subject_entry = ctk.CTkEntry(
                content,
                textvariable=self.subject_text,
                font=ctk.CTkFont(family="Helvetica", size=13),
                fg_color=INPUT_BG,
                border_color=INPUT_BORDER,
                corner_radius=8,
                height=38
            )
            self.subject_entry.grid(row=r, column=0, padx=16, pady=(6, 0), sticky="ew")

        row = self._add_field(
            content,
            row,
            "Subject",
            "Write the subject line. `%Cohort%`, `%Module%`, and `%AssessmentType%` will be replaced before sending.",
            subject_widget
        )

        body_label = ctk.CTkLabel(
            content,
            text="Email Body",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        body_label.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="w")

        self.body_text = ctk.CTkTextbox(
            content,
            font=ctk.CTkFont(family="Consolas", size=12),
            fg_color=INPUT_BG,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=360,
            wrap="word"
        )
        self.body_text.grid(row=row, column=0, padx=16, pady=(6, 0), sticky="nsew")
        self._load_mode_template_into_fields()
        content.grid_rowconfigure(row, weight=1)

        row += 1
        body_help = ctk.CTkLabel(
            content,
            text="Edit the HTML message here. `%MentorName%` becomes the effective recipient email for each message.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=360
        )
        body_help.grid(row=row, column=0, padx=16, pady=(1, 6), sticky="w")

        row += 1
        button_row = ctk.CTkFrame(content, fg_color="transparent")
        button_row.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="w")

        self.preview_btn = ctk.CTkButton(
            button_row,
            text="Preview in Browser",
            command=self._preview_html,
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            fg_color=SECONDARY,
            hover_color=SECONDARY_HOVER,
            corner_radius=8,
            height=36
        )
        self.preview_btn.grid(row=0, column=0)

        self.save_template_btn = ctk.CTkButton(
            button_row,
            text="Save Email Content",
            command=self._save_email_template,
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            fg_color=SUCCESS,
            hover_color=SUCCESS_HOVER,
            corner_radius=8,
            height=36
        )
        self.save_template_btn.grid(row=0, column=1, padx=(8, 0))

        row += 1
        self.email_save_status_label = ctk.CTkLabel(
            content,
            textvariable=self.email_save_status,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=SUCCESS,
            anchor="w"
        )
        self.email_save_status_label.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="w")
        self._set_email_content_visibility(False)
        self._apply_mode_ui()

    def _set_email_content_visibility(self, visible):
        self.email_content_visible = bool(visible)
        if self.email_content_visible:
            self.email_content_frame.grid()
            self.email_toggle_btn.configure(text="Hide Email Content")
        else:
            self.email_content_frame.grid_remove()
            self.email_toggle_btn.configure(text="View Email Content")

    def _toggle_email_content(self):
        self._set_email_content_visibility(not self.email_content_visible)

    def _build_preview_card(self):
        card, row = self._build_card(
            2,
            0,
            "Mapping Preview",
            "Review the mapped mentor, correct invalid @imu.edu.my recipients for this send, and select which rows to send.",
            columnspan=1,
            section_key="preview"
        )
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(row, weight=1)

        tree_container = ctk.CTkFrame(
            card,
            fg_color=TABLE_BG,
            corner_radius=14,
            border_width=1,
            border_color=TABLE_BORDER
        )
        tree_container.grid(row=row, column=0, padx=16, pady=(0, 8), sticky="nsew")
        tree_container.grid_columnconfigure(0, weight=1)
        tree_container.grid_rowconfigure(0, weight=1)

        columns = ("#", "File Pattern", "Mentor Email", "Recipient Email", "Attachment(s)", "Status")
        self.tree = ttk.Treeview(
            tree_container,
            columns=columns,
            show="headings",
            selectmode="extended",
            height=8,
            style="Mentor.Treeview"
        )
        for col in columns:
            self.tree.heading(col, text=col)
        self.tree.column("#", width=44, minwidth=44, anchor="center")
        self.tree.column("File Pattern", width=220, minwidth=150)
        self.tree.column("Mentor Email", width=250, minwidth=180)
        self.tree.column("Recipient Email", width=250, minwidth=180)
        self.tree.column("Attachment(s)", width=390, minwidth=220)
        self.tree.column("Status", width=130, minwidth=100, anchor="center")

        vsb = ttk.Scrollbar(tree_container, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, padx=(12, 6), pady=12, sticky="nsew")
        vsb.grid(row=0, column=1, padx=(0, 12), pady=12, sticky="ns")
        hsb.grid(row=1, column=0, padx=(12, 6), pady=(0, 12), sticky="ew")
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_selection_change)

        row += 1
        selection_frame = ctk.CTkFrame(card, fg_color="transparent")
        selection_frame.grid(row=row, column=0, padx=16, pady=(0, 8), sticky="w")

        self.select_all_btn = ctk.CTkButton(
            selection_frame,
            text="Select All Ready",
            command=self._select_all_ready,
            font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
            fg_color=SOFT_BLUE,
            hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT,
            corner_radius=8,
            height=34,
            width=140
        )
        self.select_all_btn.grid(row=0, column=0, padx=(0, 8))

        self.clear_selection_btn = ctk.CTkButton(
            selection_frame,
            text="Clear Selection",
            command=self._clear_selection,
            font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
            fg_color=SOFT_BLUE,
            hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT,
            corner_radius=8,
            height=34,
            width=130
        )
        self.clear_selection_btn.grid(row=0, column=1, padx=(0, 8))

        self.edit_recipient_btn = ctk.CTkButton(
            selection_frame,
            text="Edit Recipient",
            command=self._edit_selected_recipient,
            font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
            fg_color=SOFT_BLUE,
            hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT,
            corner_radius=8,
            height=34,
            width=125
        )
        self.edit_recipient_btn.grid(row=0, column=2)

        row += 1
        self.count_label = ctk.CTkLabel(
            card,
            text="No mapping loaded.",
            font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
            text_color=TEXT_SECONDARY,
            anchor="w"
        )
        self.count_label.grid(row=row, column=0, padx=16, pady=(0, 12), sticky="w")

    def _build_action_card(self):
        card, row = self._build_card(
            3,
            0,
            "Send",
            "Use `Send Selected Emails` after the preview looks correct. Select all ready rows to send the complete mapping.",
            columnspan=1,
            section_key="send"
        )
        card.grid_columnconfigure(0, weight=1)

        self.status_label = ctk.CTkLabel(
            card,
            textvariable=self.status_text,
            font=ctk.CTkFont(family="Helvetica", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w"
        )
        self.send_summary_label = ctk.CTkLabel(
            card,
            textvariable=self.send_summary_text,
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        self.send_summary_label.grid(row=row, column=0, padx=16, pady=(0, 4), sticky="w")

        row += 1
        self.status_label.grid(row=row, column=0, padx=16, pady=(0, 10), sticky="w")

        row += 1
        button_frame = ctk.CTkFrame(card, fg_color="transparent")
        button_frame.grid(row=row, column=0, padx=16, pady=(0, 8), sticky="w")

        self.send_btn = ctk.CTkButton(
            button_frame,
            text="Send Selected Emails",
            command=self._send_selected,
            font=ctk.CTkFont(family="Helvetica", size=14, weight="bold"),
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOVER,
            corner_radius=10,
            height=42
        )
        self.send_btn.grid(row=0, column=0, padx=(0, 8))

        self.log_toggle_btn = ctk.CTkButton(
            button_frame,
            text="Show Log",
            command=self._toggle_log,
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            fg_color=SECONDARY,
            hover_color=SECONDARY_HOVER,
            corner_radius=10,
            height=42
        )
        self.log_toggle_btn.grid(row=0, column=1)

        row += 1
        self.log_card = ctk.CTkFrame(card, fg_color=INPUT_BG, corner_radius=10, border_width=1, border_color=INPUT_BORDER)
        self.log_card.grid(row=row, column=0, padx=16, pady=(0, 14), sticky="ew")
        self.log_card.grid_columnconfigure(0, weight=1)

        self.log_text = ctk.CTkTextbox(
            self.log_card,
            height=140,
            wrap="word",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            fg_color=INPUT_BG,
            text_color=TEXT_SECONDARY,
            border_width=0
        )
        self.log_text.grid(row=0, column=0, padx=8, pady=8, sticky="ew")
        self.log_text.configure(state="disabled")
        self.log_card.grid_remove()

    def _build_quick_nav(self):
        nav_frame = ctk.CTkFrame(
            self,
            fg_color=NAV_BG,
            corner_radius=18,
            border_width=1,
            border_color=CARD_BORDER,
            width=180
        )
        nav_frame.grid(row=self.content_row, column=1, padx=(0, 20), pady=(0, 12), sticky="nsew")
        nav_frame.grid_propagate(False)
        nav_frame.grid_columnconfigure(0, weight=1)
        nav_frame.grid_rowconfigure(6, weight=1)

        nav_title = ctk.CTkLabel(
            nav_frame,
            text="Quick Jump",
            font=ctk.CTkFont(family="Helvetica", size=15, weight="bold"),
            text_color=TEXT_PRIMARY
        )
        nav_title.grid(row=0, column=0, padx=14, pady=(16, 4), sticky="w")

        nav_subtitle = ctk.CTkLabel(
            nav_frame,
            text="Move to the section you need.",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w",
            justify="left",
            wraplength=140
        )
        nav_subtitle.grid(row=1, column=0, padx=14, pady=(0, 10), sticky="w")

        nav_items = [
            ("Source File", "source"),
            ("Email Content", "email"),
            ("Mapping Preview", "preview"),
            ("Send", "send"),
        ]

        for idx, (label, section_key) in enumerate(nav_items, start=2):
            btn = ctk.CTkButton(
                nav_frame,
                text=label,
                command=lambda key=section_key: self._scroll_to_section(key),
                font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
                fg_color=SOFT_BLUE,
                hover_color=SOFT_BLUE_HOVER,
                text_color=SOFT_BLUE_TEXT,
                corner_radius=12,
                height=40,
                anchor="w"
            )
            btn.grid(row=idx, column=0, padx=12, pady=5, sticky="ew")

    def _scroll_to_section(self, section_key):
        target_card = self.section_cards.get(section_key)
        if not target_card:
            return

        if section_key == "email":
            self._set_email_content_visibility(True)

        self.update_idletasks()
        canvas = self.content._parent_canvas
        total_height = max(1, self.content.winfo_height())
        target_y = max(0, target_card.winfo_y() - 8)
        canvas.yview_moveto(min(1, target_y / total_height))

    def _on_mode_change(self, _selected_mode=None):
        selected_mode = _selected_mode or self._get_current_mode()
        previous_mode = self.active_template_mode

        if selected_mode == previous_mode:
            self._apply_mode_ui()
            self._refresh_mode_tabs()
            return

        self._store_current_mode_template()
        self.blast_mode.set(selected_mode)
        self.active_template_mode = selected_mode
        self._load_mode_template_into_fields()
        self._apply_mode_ui()
        self._refresh_mode_tabs()
        folder = self.folder_path.get().strip()
        if folder:
            self._auto_populate_folder_fields(folder)

    def set_mode(self, selected_mode):
        """Set the active mode from the unified workflow navigation."""
        if selected_mode not in self.MODE_LABELS:
            return
        self._on_mode_change(selected_mode)

    def _refresh_mode_tabs(self):
        if not hasattr(self, "mode_tabs"):
            return

        active_mode = self._get_current_mode()
        for mode, button in self.mode_tabs.items():
            is_active = mode == active_mode
            button.configure(
                fg_color=CARD_BG if is_active else SOFT_BLUE,
                hover_color=CARD_BG if is_active else SOFT_BLUE_HOVER,
                text_color=PRIMARY if is_active else SOFT_BLUE_TEXT,
                border_width=1 if is_active else 0,
                border_color=PRIMARY if is_active else SOFT_BLUE
            )

    def _apply_mode_ui(self):
        if self.blast_mode.get() == "EOS":
            self.module_code.set("")
            self.module_label.grid_remove()
            self.module_entry.grid_remove()
            self.module_help_label.grid_remove()
            self.assessment_type.set("")
            self.assessment_label.grid_remove()
            self.assessment_entry.grid_remove()
            self.assessment_help_label.grid_remove()
        elif self.blast_mode.get() == "ICA":
            self.module_label.grid()
            self.module_entry.grid()
            self.module_help_label.grid()
            self.assessment_label.grid()
            self.assessment_entry.grid()
            self.assessment_help_label.grid()
        else:
            self.module_label.grid()
            self.module_entry.grid()
            self.module_help_label.grid()
            self.assessment_type.set("")
            self.assessment_label.grid_remove()
            self.assessment_entry.grid_remove()
            self.assessment_help_label.grid_remove()

    def _toggle_log(self):
        self.log_visible = not self.log_visible
        if self.log_visible:
            self.log_card.grid()
            self.log_toggle_btn.configure(text="Hide Log")
        else:
            self.log_card.grid_remove()
            self.log_toggle_btn.configure(text="Show Log")

    def _center_window(self):
        self.update_idletasks()
        w = self.winfo_width()
        h = self.winfo_height()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(w, sw - 48)
        h = min(h, sh - 80)
        x = (sw - w) // 2
        y = max((sh - h) // 2, 20)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _process_log_queue(self):
        while not self.log_queue.empty():
            msg = self.log_queue.get_nowait()
            self.log_text.configure(state="normal")
            self.log_text.insert("end", msg + "\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.after(100, self._process_log_queue)

    def _set_mapping_status(self, text, color=TEXT_SECONDARY):
        self.mapping_status_text.set(text)
        if hasattr(self, "mapping_status_label"):
            self.mapping_status_label.configure(text_color=color)

    def _get_mapping_path(self):
        folder = self.folder_path.get().strip()
        if not folder:
            return None
        return os.path.abspath(os.path.join(folder, "1.Mentor Mapping.xlsx"))

    def _latest_mapping_status(self):
        if self.mapping_loaded_at:
            return f"Latest mapping loaded — {self.mapping_loaded_at.strftime('%Y-%m-%d %H:%M:%S')}"
        return "Latest mapping loaded"

    def _clear_mapping_state(self):
        if hasattr(self, "tree"):
            for row_id in self.tree.get_children():
                self.tree.delete(row_id)

        self.data_rows = []
        self.mapping_df = None
        self.mapping_loaded_path = None
        self.mapping_loaded_mtime_ns = None
        self.mapping_loaded_at = None

        if hasattr(self, "count_label"):
            self.count_label.configure(text="No mapping loaded.")
        self._update_send_summary()
        self._set_mapping_status("Mapping not loaded", TEXT_SECONDARY)

    def _load_source_folder(self, folder):
        if self.sending:
            self._log("Cannot change the source folder while emails are being sent.")
            return

        folder = (folder or "").strip()
        self.folder_path.set(folder)
        if folder:
            self._auto_populate_folder_fields(folder)
        self._update_mapping_path()
        self._clear_mapping_state()
        self._load_mapping()

    def load_generated_folder(self, folder, mode=None, metadata=None):
        """Load a generator output folder into the email workflow.

        This is intentionally limited to loading and preview preparation. It
        never starts the send operation.
        """
        if mode in self.MODE_LABELS and mode != self._get_current_mode():
            self._on_mode_change(mode)

        self._load_source_folder(folder)

        metadata = metadata if isinstance(metadata, dict) else {}
        if metadata.get("cohort") is not None:
            self.cohort.set(str(metadata["cohort"]))
        if metadata.get("module") is not None:
            self.module_code.set(str(metadata["module"]))
        if metadata.get("assessment") is not None:
            self.assessment_type.set(str(metadata["assessment"]))

        self._apply_mode_ui()
        self._load_mode_template_into_fields()
        self._update_send_summary()

    def _load_source_folder_from_entry(self):
        self._load_source_folder(self.folder_path.get())
        return "break"

    def _refresh_mapping_file_status(self):
        try:
            if self.mapping_loaded_path and self.mapping_loaded_mtime_ns is not None:
                current_path = self._get_mapping_path()
                if current_path != self.mapping_loaded_path:
                    self._set_mapping_status("Mapping changed — reload required", "#B26A00")
                elif not os.path.exists(self.mapping_loaded_path):
                    self._set_mapping_status("Mapping file missing — reload required", "#B42318")
                else:
                    current_mtime_ns = os.stat(self.mapping_loaded_path).st_mtime_ns
                    if current_mtime_ns != self.mapping_loaded_mtime_ns:
                        self._set_mapping_status("Mapping changed — reload required", "#B26A00")
                    else:
                        self._set_mapping_status(self._latest_mapping_status(), SUCCESS)
        finally:
            self.after(2000, self._refresh_mapping_file_status)

    def _mapping_is_current(self):
        if not self.mapping_loaded_path or self.mapping_loaded_mtime_ns is None:
            self._set_mapping_status("Mapping not loaded", TEXT_SECONDARY)
            return False

        current_path = self._get_mapping_path()
        if current_path != self.mapping_loaded_path:
            self._set_mapping_status("Mapping changed — reload required", "#B26A00")
            return False

        try:
            current_mtime_ns = os.stat(self.mapping_loaded_path).st_mtime_ns
        except OSError:
            self._set_mapping_status("Mapping file missing — reload required", "#B42318")
            return False

        if current_mtime_ns != self.mapping_loaded_mtime_ns:
            self._set_mapping_status("Mapping changed — reload required", "#B26A00")
            return False

        self._set_mapping_status(self._latest_mapping_status(), SUCCESS)
        return True

    def _browse_folder(self):
        folder = filedialog.askdirectory(title="Select Output Mentor Mentee Files Folder")
        if not folder:
            return
        self._load_source_folder(folder)

    def _auto_populate_folder_fields(self, folder):
        folder_name = os.path.basename(os.path.normpath(folder))
        parts = [part.strip() for part in folder_name.split(" - ")]

        if self.blast_mode.get() == "EOS":
            if len(parts) >= 3 and parts[2]:
                self.cohort.set(parts[2])
            else:
                self.cohort.set("")
            self.module_code.set("")
            self.assessment_type.set("")
            return

        if self.blast_mode.get() == "ICA":
            if len(parts) >= 5 and parts[2] and parts[4]:
                self.cohort.set(parts[2])
                self.module_code.set(parts[4])
                if len(parts) >= 6 and parts[5]:
                    self.assessment_type.set(" - ".join(parts[5:]).strip())
                else:
                    self.assessment_type.set("")
            else:
                self.cohort.set("")
                self.module_code.set("")
                self.assessment_type.set("")
            return

        if len(parts) >= 5 and parts[2] and parts[4]:
            self.cohort.set(parts[2])
            self.module_code.set(parts[4])
        else:
            self.cohort.set("")
            self.module_code.set("")
        self.assessment_type.set("")

    def _render_email_content(self, recipient_email="mentor@imu.edu.my"):
        self._store_current_mode_template()
        mode = self._get_current_mode()
        template = self.email_templates.get(mode, {})
        defaults = self._default_email_templates()[mode]
        subject_template = template.get("subject", defaults["subject"])
        body_template = template.get("body", defaults["body"])
        cohort = self.cohort.get()
        module_code = self.module_code.get()
        assessment_type = self.assessment_type.get()

        subject = subject_template.replace("%Cohort%", cohort).replace("%Module%", module_code).replace("%AssessmentType%", assessment_type)
        body = body_template.replace("%MentorName%", recipient_email)
        body = body.replace("%Cohort%", cohort).replace("%Module%", module_code).replace("%AssessmentType%", assessment_type)
        return subject, body

    @staticmethod
    def _clean_mapping_value(value):
        if pd.isna(value):
            return ""
        return str(value).strip()

    @staticmethod
    def _is_valid_recipient(value):
        value = str(value or "").strip()
        if not value or "," in value or ";" in value or any(character.isspace() for character in value):
            return False

        _, address = parseaddr(value)
        return (
            address == value
            and re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", address) is not None
            and address.lower().endswith(REQUIRED_RECIPIENT_DOMAIN)
        )

    def _row_is_sendable(self, row):
        return bool(row["attachments"]) and self._is_valid_recipient(row["recipient_email"])

    def _row_status(self, row):
        if not row["recipient_email"]:
            return "Missing recipient"
        if not self._is_valid_recipient(row["recipient_email"]):
            return "Invalid IMU email"
        if not row["attachments"]:
            return "No attachments"
        return "Ready"

    def _row_display_values(self, row):
        return (
            str(row["idx"]),
            row["file_pattern"],
            row["mentor_email"] or "(blank)",
            row["recipient_email"] or "(not set)",
            row["attachment_display"],
            row["status"]
        )

    def _get_row_by_tree_id(self, tree_id):
        return next((row for row in self.data_rows if row.get("tree_id") == tree_id), None)

    def _get_selected_rows(self):
        selected_ids = set(self.tree.selection())
        return [row for row in self.data_rows if row.get("tree_id") in selected_ids]

    def _update_send_summary(self):
        if not hasattr(self, "send_summary_label"):
            return

        if not self.data_rows:
            self.send_summary_text.set("No mapping loaded.")
            return

        selected_rows = self._get_selected_rows()
        sendable_count = sum(1 for row in selected_rows if self._row_is_sendable(row))
        skipped_count = len(selected_rows) - sendable_count

        summary = (
            f"Selected: {len(selected_rows)} row(s) | "
            f"Will send: {sendable_count} email(s)"
        )
        if skipped_count:
            summary += f" | Skipped: {skipped_count} row(s)"
        self.send_summary_text.set(summary)

    def _on_tree_selection_change(self, _event=None):
        self._update_send_summary()

    def _select_all_ready(self):
        if self.sending:
            return
        ready_ids = [row["tree_id"] for row in self.data_rows if self._row_is_sendable(row)]
        self.tree.selection_set(ready_ids)
        self._update_send_summary()
        self.status_text.set(f"Selected {len(ready_ids)} ready mentor row(s).")

    def _clear_selection(self):
        if self.sending:
            return
        self.tree.selection_remove(self.tree.selection())
        self._update_send_summary()
        self.status_text.set("Mentor selection cleared.")

    def _on_tree_double_click(self, event):
        tree_id = self.tree.identify_row(event.y)
        if not tree_id:
            return
        self.tree.selection_set(tree_id)
        self._edit_selected_recipient()

    def _edit_selected_recipient(self):
        if self.sending:
            return

        selected_ids = self.tree.selection()
        if len(selected_ids) != 1:
            messagebox.showinfo(
                "Select One Mentor",
                "Select exactly one mapping row before editing its recipient email."
            )
            return

        row = self._get_row_by_tree_id(selected_ids[0])
        if not row:
            return

        dialog = ctk.CTkToplevel(self)
        dialog.title("Edit Recipient Email")
        dialog.geometry("560x245")
        dialog.minsize(560, 245)
        dialog.transient(self)
        dialog.grab_set()
        dialog.grid_columnconfigure(0, weight=1)

        heading = ctk.CTkLabel(
            dialog,
            text="Edit Recipient Email",
            font=ctk.CTkFont(family="Helvetica", size=18, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        heading.grid(row=0, column=0, padx=20, pady=(18, 4), sticky="ew")

        source_label = ctk.CTkLabel(
            dialog,
            text=f"Mapped mentor: {row['mentor_email'] or '(blank)'}",
            font=ctk.CTkFont(family="Helvetica", size=12),
            text_color=TEXT_SECONDARY,
            anchor="w"
        )
        source_label.grid(row=1, column=0, padx=20, pady=(0, 8), sticky="ew")

        recipient_var = ctk.StringVar(value=row["recipient_email"])
        recipient_entry = ctk.CTkEntry(
            dialog,
            textvariable=recipient_var,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=38
        )
        recipient_entry.grid(row=2, column=0, padx=20, pady=(0, 4), sticky="ew")

        error_text = ctk.StringVar(value="Leave blank to exclude this row from sending.")
        error_label = ctk.CTkLabel(
            dialog,
            textvariable=error_text,
            font=ctk.CTkFont(family="Helvetica", size=11),
            text_color=TEXT_SECONDARY,
            anchor="w"
        )
        error_label.grid(row=3, column=0, padx=20, pady=(0, 10), sticky="ew")

        button_frame = ctk.CTkFrame(dialog, fg_color="transparent")
        button_frame.grid(row=4, column=0, padx=20, pady=(0, 16), sticky="e")

        def save_recipient():
            recipient = recipient_var.get().strip()
            if recipient and not self._is_valid_recipient(recipient):
                error_text.set("Enter one valid @imu.edu.my address only; commas and semicolons are not allowed.")
                error_label.configure(text_color="#B42318")
                recipient_entry.focus_set()
                return

            previous = row["recipient_email"]
            row["recipient_email"] = recipient
            row["status"] = self._row_status(row)
            self.tree.item(row["tree_id"], values=self._row_display_values(row))
            self._update_send_summary()
            if previous != recipient:
                self._log(
                    f"Recipient updated for {row['file_pattern']}: "
                    f"{previous or '(not set)'} -> {recipient or '(not set)'}"
                )
            dialog.destroy()

        cancel_btn = ctk.CTkButton(
            button_frame,
            text="Cancel",
            command=dialog.destroy,
            font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
            fg_color=SECONDARY,
            hover_color=SECONDARY_HOVER,
            corner_radius=8,
            height=34,
            width=90
        )
        cancel_btn.grid(row=0, column=0, padx=(0, 8))

        save_btn = ctk.CTkButton(
            button_frame,
            text="Save Recipient",
            command=save_recipient,
            font=ctk.CTkFont(family="Helvetica", size=12, weight="bold"),
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOVER,
            corner_radius=8,
            height=34,
            width=130
        )
        save_btn.grid(row=0, column=1)

        recipient_entry.focus_set()
        recipient_entry.select_range(0, "end")
        dialog.bind("<Return>", lambda _event: save_recipient())
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)

    def _update_mapping_path(self):
        folder = self.folder_path.get()
        if folder:
            mapping = os.path.join(folder, "1.Mentor Mapping.xlsx")
            if os.path.exists(mapping):
                self.mapping_file_label_text.set(mapping)
            else:
                self.mapping_file_label_text.set(f"{mapping} (not found)")
        else:
            self.mapping_file_label_text.set("Select a folder first")

    def _load_mapping(self):
        if self.sending:
            self._log("Cannot reload the mapping while emails are being sent.")
            return

        self._clear_mapping_state()
        self._set_mapping_status("Loading mapping...", "#B26A00")

        folder = self.folder_path.get()
        if not folder or not os.path.isdir(folder):
            self._log("Please select a valid folder first.")
            self.status_text.set("No folder selected.")
            self._set_mapping_status("Mapping file not found", "#B42318")
            return

        mapping_path = self._get_mapping_path()
        if not os.path.exists(mapping_path):
            self._log(f"Mapping file not found: {mapping_path}")
            self.status_text.set("Mapping file not found.")
            self._set_mapping_status("Mapping file not found", "#B42318")
            return

        try:
            df = pd.read_excel(mapping_path)
            self.mapping_df = df

            cols = list(df.columns)
            file_col = None
            email_col = None
            for c in cols:
                if "filename" in c.lower() or "file" in c.lower():
                    file_col = c
                if "email" in c.lower() or "mentor" in c.lower():
                    email_col = c

            if file_col and email_col:
                file_patterns = df[file_col].astype(str).tolist()
                mentor_emails = df[email_col].tolist()
            elif len(cols) >= 2:
                file_patterns = df[cols[0]].astype(str).tolist()
                mentor_emails = df[cols[1]].tolist()
                self._log(f"Could not auto-detect columns, using first two: '{cols[0]}' and '{cols[1]}'")
            else:
                self._log(f"Mapping file needs at least 2 columns, found {len(cols)}")
                self.status_text.set("Invalid mapping file.")
                self._set_mapping_status("Mapping load failed", "#B42318")
                return

            total_with_attachments = 0
            invalid_recipient_count = 0
            ready_tree_ids = []

            for idx, (pattern, email) in enumerate(zip(file_patterns, mentor_emails), 1):
                pattern_stripped = pattern.replace(".xlsx", "").strip()
                search_pattern = os.path.join(folder, f"{pattern_stripped}*")
                matched_files = glob.glob(search_pattern)
                matched_names = [os.path.basename(f) for f in sorted(matched_files)] if matched_files else []
                attachment_str = ", ".join(matched_names) if matched_names else "(none)"
                mentor_email = self._clean_mapping_value(email)
                recipient_email = mentor_email

                row_data = {
                    "idx": idx,
                    "file_pattern": pattern_stripped,
                    "mentor_email": mentor_email,
                    "recipient_email": recipient_email,
                    "attachments": matched_files or [],
                    "attachment_display": attachment_str,
                    "status": ""
                }
                row_data["status"] = self._row_status(row_data)

                tags = ("evenrow",) if idx % 2 == 0 else ("oddrow",)
                if not matched_names:
                    tags = tags + ("no_attach",)
                if row_data["status"] == "Invalid IMU email":
                    tags = tags + ("invalid_recipient",)

                tree_id = self.tree.insert(
                    "",
                    "end",
                    values=self._row_display_values(row_data),
                    tags=tags
                )
                row_data["tree_id"] = tree_id
                row_data["tags"] = tags
                self.data_rows.append(row_data)

                if matched_names:
                    total_with_attachments += 1
                if row_data["status"] == "Invalid IMU email":
                    invalid_recipient_count += 1
                if self._row_is_sendable(row_data):
                    ready_tree_ids.append(tree_id)

            self.tree.tag_configure("oddrow", background=TABLE_BG)
            self.tree.tag_configure("evenrow", background=TABLE_ALT_BG)
            self.tree.tag_configure("no_attach", foreground="#8B95A1")
            self.tree.tag_configure("invalid_recipient", foreground="#B42318")
            self.tree.selection_set(ready_tree_ids)
            self.count_label.configure(
                text=(
                    f"{len(self.data_rows)} mentor(s) loaded | "
                    f"{total_with_attachments} with attachments | "
                    f"{len(self.data_rows) - total_with_attachments} without | "
                    f"{invalid_recipient_count} invalid IMU email(s)"
                )
            )
            self._update_send_summary()
            mapping_stat = os.stat(mapping_path)
            self.mapping_loaded_path = mapping_path
            self.mapping_loaded_mtime_ns = mapping_stat.st_mtime_ns
            self.mapping_loaded_at = datetime.now()
            self._set_mapping_status(self._latest_mapping_status(), SUCCESS)
            self.status_text.set(f"Loaded {len(self.data_rows)} mentor row(s).")
            self._log(f"Loaded {len(self.data_rows)} mentors from mapping file")

        except Exception as e:
            self._clear_mapping_state()
            self._set_mapping_status("Mapping load failed", "#B42318")
            self._log(f"Error loading mapping: {e}")
            self.status_text.set("Load failed.")

    def _preview_html(self):
        subject, preview_body = self._render_email_content("mentor@imu.edu.my")

        html_content = f"""<!DOCTYPE html><html><head><meta charset="UTF-8"><title>{subject}</title></head>
<body style="font-family:sans-serif;color:#333;padding:20px;">
<p style="color:#999;font-size:0.8em;border-bottom:1px solid #ddd;padding-bottom:8px;">
<strong>Subject:</strong> {subject}</p>
{preview_body}
</body></html>"""

        try:
            with tempfile.NamedTemporaryFile(mode="w", suffix=".html", delete=False, encoding="utf-8") as f:
                f.write(html_content)
                temp_path = f.name
            webbrowser.open(f"file://{temp_path}")
            self._log("Preview opened in browser")
        except Exception as e:
            self._log(f"Preview error: {e}")

    def _save_email_template(self):
        self._store_current_mode_template()
        payload = self.email_templates
        try:
            with open(self.email_template_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=True, indent=2)
            self.status_text.set("Email subject and content saved.")
            self.email_save_status.set("Email content saved.")
            self._log(f"Saved email content to {os.path.basename(self.email_template_path)}")
        except Exception as e:
            self.status_text.set("Save failed.")
            self.email_save_status.set("Save failed.")
            self._log(f"Save error: {e}")
            messagebox.showerror("Save Failed", f"Could not save the email content.\n\n{e}")

    def _send_selected(self):
        if self.sending:
            return
        if not self.data_rows:
            self._log("No mapping loaded. Click 'Load Mapping' first.")
            self.status_text.set("No mapping loaded.")
            return

        if not self._mapping_is_current():
            self._log("The mapping file is not the latest loaded version. Reload the mapping before sending.")
            self.status_text.set("Mapping is outdated. Reload mapping before sending.")
            return

        selected_rows = self._get_selected_rows()
        if not selected_rows:
            self._log("No mentor rows selected.")
            self.status_text.set("No mentor rows selected.")
            return

        rows_to_send = []
        skipped_no_attachment = 0
        skipped_recipient = 0
        for row in selected_rows:
            if not row["attachments"]:
                skipped_no_attachment += 1
                continue
            if not self._is_valid_recipient(row["recipient_email"]):
                skipped_recipient += 1
                continue
            rows_to_send.append(row)

        if skipped_no_attachment:
            self._log(f"Skipped {skipped_no_attachment} selected row(s) without attachments.")
        if skipped_recipient:
            self._log(f"Skipped {skipped_recipient} selected row(s) without a valid recipient.")

        if not rows_to_send:
            self._log("No selected rows are ready to send.")
            self.status_text.set("No selected rows are ready to send.")
            return

        self._store_current_mode_template()
        send_account_name = self.send_from.get().strip()
        from_address = self.from_address.get().strip()
        if not send_account_name:
            self._log("Enter the Outlook account to send through.")
            self.status_text.set("Outlook sending account is required.")
            return
        if not from_address:
            self._log("Enter the address recipients should see in the From line.")
            self.status_text.set("From address is required.")
            return

        send_plan = []
        for row in rows_to_send:
            subject, body = self._render_email_content(row["recipient_email"])
            send_plan.append({
                **row,
                "subject": subject,
                "body": body
            })

        self.sending = True
        self.send_total = len(send_plan)
        self.send_btn.configure(state="disabled", text="Sending...")
        self.status_text.set(f"Sending 0 of {self.send_total} email(s)...")

        t = threading.Thread(target=self._send_thread, args=(send_plan, send_account_name, from_address), daemon=True)
        t.start()

    def _refresh_outlook_accounts(self):
        if self._outlook_accounts_loading:
            return
        self._outlook_accounts_loading = True
        self.refresh_accounts_btn.configure(state="disabled", text="Loading")
        self.status_text.set("Loading accounts from Outlook...")
        threading.Thread(target=self._read_outlook_accounts, daemon=True).start()

    def _read_outlook_accounts(self):
        pythoncom = None
        com_initialized = False
        accounts = []
        error_message = ""
        try:
            import pythoncom as pythoncom_module
            pythoncom = pythoncom_module
            pythoncom.CoInitialize()
            com_initialized = True

            import win32com.client
            outlook = win32com.client.Dispatch("Outlook.Application")
            seen = set()
            for account in outlook.Session.Accounts:
                smtp_address = (getattr(account, "SmtpAddress", "") or "").strip()
                display_name = (getattr(account, "DisplayName", "") or "").strip()
                choice = smtp_address or display_name
                if choice and choice.casefold() not in seen:
                    accounts.append(choice)
                    seen.add(choice.casefold())
            if not accounts:
                error_message = "No accounts were found in the active Outlook profile."
        except Exception as exc:
            error_message = str(exc)
        finally:
            if com_initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
        self.after(0, self._apply_outlook_accounts, accounts, error_message)

    def _apply_outlook_accounts(self, accounts, error_message):
        self._outlook_accounts_loading = False
        self.refresh_accounts_btn.configure(state="normal", text="Refresh")
        if error_message:
            self.status_text.set("Could not load Outlook accounts. Check Classic Outlook and try Refresh again.")
            self._log(f"Outlook account loading failed: {error_message}")
            return

        self.send_from_combo.configure(values=accounts)
        current = self.send_from.get().strip().casefold()
        selected = next((account for account in accounts if account.casefold() == current), None)
        if selected is None:
            preferred = DEFAULT_SEND_FROM.strip().casefold()
            selected = next((account for account in accounts if account.casefold() == preferred), "")
        self.send_from.set(selected)
        if selected:
            self.status_text.set(f"Loaded {len(accounts)} Outlook account(s). Selected: {selected}")
        else:
            self.status_text.set("Choose an Outlook account before sending.")
        self._log(f"Loaded {len(accounts)} account(s) from the active Outlook profile.")

    def _send_thread(self, rows, send_account_name, from_address):
        pythoncom = None
        com_initialized = False
        try:
            import pythoncom as pythoncom_module
            pythoncom = pythoncom_module
            pythoncom.CoInitialize()
            com_initialized = True

            import win32com.client
            outlook = win32com.client.Dispatch("Outlook.Application")

            requested_sender = (send_account_name or "").strip().casefold()
            if not requested_sender:
                raise RuntimeError("The Outlook sending account field is blank.")

            profile_accounts = list(outlook.Session.Accounts)
            send_account = None
            for account in profile_accounts:
                smtp_address = (getattr(account, "SmtpAddress", "") or "").strip().casefold()
                display_name = (getattr(account, "DisplayName", "") or "").strip().casefold()
                if requested_sender == smtp_address or requested_sender == display_name:
                    send_account = account
                    break

            if send_account is None:
                raise RuntimeError(
                    "The Outlook sending account does not match an account in the active Outlook profile. "
                    "Choose its exact SMTP address or display name. No emails were sent."
                )

            expected_smtp = (getattr(send_account, "SmtpAddress", "") or "").strip()
            expected_display = (getattr(send_account, "DisplayName", "") or "").strip()
            self.after(
                0,
                self._log,
                f"Selected Outlook account: {expected_smtp or expected_display}; From address: {from_address}"
            )

            for i, row in enumerate(rows):
                if not self.sending:
                    break

                try:
                    mail = outlook.CreateItem(0)
                    mail.To = row["recipient_email"]
                    mail.Subject = row["subject"]
                    mail.HTMLBody = row["body"]
                    mail.SentOnBehalfOfName = from_address
                    # Outlook's Account is a COM object. A normal Python property
                    # assignment can use PROPERTYPUT instead of PROPERTYPUTREF and
                    # silently leave SendUsingAccount unset in some pywin32 builds.
                    account_dispid = mail._oleobj_.GetIDsOfNames("SendUsingAccount")
                    mail._oleobj_.Invoke(
                        account_dispid, 0, pythoncom.DISPATCH_PROPERTYPUTREF, 0, send_account
                    )

                    for filepath in row["attachments"]:
                        mail.Attachments.Add(os.path.abspath(filepath))

                    actual_account = mail.SendUsingAccount
                    if actual_account is None:
                        raise RuntimeError(
                            "Outlook did not confirm the selected sending account. "
                            "This message was not sent."
                        )
                    else:
                        actual_smtp = (getattr(actual_account, "SmtpAddress", "") or "").strip()
                        actual_display = (getattr(actual_account, "DisplayName", "") or "").strip()
                        if expected_smtp:
                            account_matches = bool(actual_smtp and expected_smtp.casefold() == actual_smtp.casefold())
                        else:
                            account_matches = bool(expected_display and actual_display and expected_display.casefold() == actual_display.casefold())
                        if not account_matches:
                            raise RuntimeError(
                                f"Outlook could not confirm the selected sending account ({expected_smtp or expected_display}); this message was not sent."
                            )

                    mail.Send()
                    self.after(0, self._update_tree_status, row["tree_id"], "Sent")
                    self.after(0, self._log, f"Sent to {row['recipient_email']} ({len(row['attachments'])} attachment(s))")
                except Exception as e:
                    self.after(0, self._update_tree_status, row["tree_id"], "Error")
                    self.after(0, self._log, f"Failed for {row['recipient_email']}: {e}")

                self.after(0, self._update_progress, i + 1)

            self.after(0, self._send_done, len(rows))
        except Exception as e:
            self.after(0, self._log, f"Outlook error: {e}")
            self.after(0, self._send_done, 0)
        finally:
            if com_initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    def _update_tree_status(self, tree_id, status):
        row = self._get_row_by_tree_id(tree_id)
        if not row or not self.tree.exists(tree_id):
            return
        row["status"] = status
        self.tree.item(tree_id, values=self._row_display_values(row))

    def _update_progress(self, value):
        if self.send_total:
            self.status_text.set(f"Sending {value} of {self.send_total} email(s)...")

    def _send_done(self, total):
        self.sending = False
        self.send_total = 0
        self.send_btn.configure(state="normal", text="Send Selected Emails")
        self.status_text.set(f"Completed: {total} email(s) processed.")
        self._log("Done")

    def _log(self, msg):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_queue.put(f"[{timestamp}] {msg}")

    def _on_close(self):
        if self.sending:
            if not messagebox.askyesno("Sending in Progress", "Emails are still being sent. Close the application anyway?"):
                return
            self.sending = False
        self.winfo_toplevel().destroy()


class BlastEmailGUI(ctk.CTk):
    """Standalone compatibility launcher for the blast email frame."""

    def __init__(self):
        super().__init__()
        self.title("Mentor Mentee Blast Email")
        if WINDOW_ICON_PATH.is_file():
            try:
                self.iconbitmap(str(WINDOW_ICON_PATH))
            except TclError:
                pass
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        self.geometry(f"{min(1420, max(920, screen_width - 72))}x{min(900, max(640, screen_height - 96))}")
        self.minsize(min(980, max(720, screen_width - 48)), min(620, max(560, screen_height - 80)))
        self.configure(fg_color=BG_COLOR)
        self.email_frame = BlastEmailFrame(self)
        self.email_frame.pack(fill="both", expand=True)
        self.protocol("WM_DELETE_WINDOW", self.email_frame._on_close)
        self._center_window()

    def _center_window(self):
        self.update_idletasks()
        w = self.winfo_width()
        h = self.winfo_height()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        h = min(h, sh - 80)
        x = (sw - w) // 2
        y = max((sh - h) // 2, 20)
        self.geometry(f"{w}x{h}+{x}+{y}")


if __name__ == "__main__":
    app = BlastEmailGUI()
    app.mainloop()
'''

processor = types.ModuleType("mm_processor_embedded")
processor.__file__ = str(BASE_DIR / "_embedded_processor.py")
exec(compile(_PROCESSOR_SOURCE, processor.__file__, "exec"), processor.__dict__)

blast_email = types.ModuleType("mm_blast_email_embedded")
blast_email.__file__ = str(BASE_DIR / "_embedded_blast_email.py")
exec(compile(_BLAST_EMAIL_SOURCE, blast_email.__file__, "exec"), blast_email.__dict__)

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


class UnifiedMentorMenteeApp(ctk.CTk):
    MODES = ("ICA", "EOS", "MasterData")
    MODE_LABELS = {"ICA": "ICA", "EOS": "EOS/REOS", "MasterData": "MasterData"}
    STAGES = ("generate", "handoff", "send")
    STAGE_LABELS = {
        "generate": "Generate files",
        "handoff": "Upload & approval",
        "send": "Review & send",
        "settings": "Settings",
    }
    STAGE_DESCRIPTIONS = {
        "generate": "Choose the request type and enter the details from the Exam Unit request.",
        "handoff": "Upload and share the generated folder, then wait for Exam Unit approval.",
        "send": "Review the mentor mapping and recipients before sending selected emails.",
        "settings": "Manage the connections, folders, and saved app settings.",
    }

    def __init__(self):
        super().__init__()
        self.settings_manager = processor.SettingsManager()
        self.title("Mentor-Mentee Results Workflow")
        self._set_window_icon()
        self.configure(fg_color=BG_COLOR)

        # Tk reports screen dimensions in pixels; CTk geometry uses scaled units.
        screen_width = self._reverse_window_scaling(self.winfo_screenwidth())
        screen_height = self._reverse_window_scaling(self.winfo_screenheight())
        available_width = max(720, screen_width - 48)
        available_height = max(560, screen_height - 80)
        min_width = min(980, available_width)
        min_height = min(620, available_height)
        start_width = min(1420, max(min_width, screen_width - 72))
        start_height = min(900, max(min_height, screen_height - 96))
        self.minsize(min_width, min_height)
        self._startup_window_size = (start_width, start_height)
        self.geometry(f"{start_width}x{start_height}")

        saved_mode = self.settings_manager.get_selected_tab(default="ICA")
        if saved_mode not in self.MODES:
            saved_mode = "ICA"
        self.current_mode = ctk.StringVar(value=saved_mode)
        self.current_stage = "generate"
        self.frames = {}
        self.stage_buttons = {}
        self.mode_buttons = {}
        self.generated_output_dir = None
        self.generated_mode = None
        self.generated_metadata = {}

        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._build_sidebar()
        self._build_main_area()
        self._build_stage_frames()
        self._set_mode(saved_mode, persist=False)
        self._show_stage("generate")
        self._center_window()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _set_window_icon(self):
        if WINDOW_ICON_PATH.is_file():
            try:
                self.iconbitmap(str(WINDOW_ICON_PATH))
            except TclError:
                pass

    def _build_sidebar(self):
        self.sidebar = ctk.CTkFrame(self, width=236, fg_color=SIDEBAR_COLOR, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)
        self.sidebar.grid_columnconfigure(0, weight=1)
        self.sidebar.grid_rowconfigure(9, weight=1)

        brand = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        brand.grid(row=0, column=0, padx=18, pady=(10, 10), sticky="ew")
        brand.grid_columnconfigure(0, weight=1)
        logo_image = None
        if UNIVERSITY_LOGO_PATH.is_file():
            try:
                with Image.open(UNIVERSITY_LOGO_PATH) as image:
                    logo_image = ctk.CTkImage(
                        light_image=image.copy(),
                        dark_image=image.copy(),
                        size=(180, 81),
                    )
            except (OSError, ValueError):
                logo_image = None

        if logo_image is not None:
            self.university_logo_image = logo_image
            ctk.CTkLabel(
                brand,
                image=self.university_logo_image,
                text="",
                fg_color="transparent",
            ).grid(row=0, column=0, sticky="w")
            ctk.CTkLabel(
                brand,
                text="Mentor-Mentee",
                text_color=TEXT_PRIMARY,
                font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
                anchor="w",
            ).grid(row=1, column=0, pady=(7, 0), sticky="w")
            ctk.CTkLabel(
                brand,
                text="Results workflow",
                text_color=TEXT_SECONDARY,
                font=ctk.CTkFont(family="Segoe UI", size=12),
                anchor="w",
            ).grid(row=2, column=0, sticky="w")
        else:
            mark = ctk.CTkLabel(
                brand,
                text="MM",
                width=42,
                height=42,
                corner_radius=12,
                fg_color=PRIMARY,
                text_color=SURFACE_COLOR,
                font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            )
            mark.grid(row=0, column=0, rowspan=2, padx=(0, 11), sticky="w")
            ctk.CTkLabel(
                brand,
                text="Mentor-Mentee",
                text_color=TEXT_PRIMARY,
                font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"),
                anchor="w",
            ).grid(row=0, column=1, sticky="w")
            ctk.CTkLabel(
                brand,
                text="Results workflow",
                text_color=TEXT_SECONDARY,
                font=ctk.CTkFont(family="Segoe UI", size=12),
                anchor="w",
            ).grid(row=1, column=1, sticky="w")

        ctk.CTkLabel(
            self.sidebar,
            text="REQUEST TYPE",
            text_color=TEXT_SECONDARY,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            anchor="w",
        ).grid(row=1, column=0, padx=20, pady=(0, 8), sticky="ew")

        mode_panel = ctk.CTkFrame(
            self.sidebar,
            fg_color=SURFACE_COLOR,
            corner_radius=14,
            border_width=1,
            border_color=BORDER_COLOR,
        )
        mode_panel.grid(row=2, column=0, padx=12, pady=(0, 22), sticky="ew")
        mode_panel.grid_columnconfigure(0, weight=1)
        for row, mode in enumerate(self.MODES):
            button = ctk.CTkButton(
                mode_panel,
                text=self.MODE_LABELS[mode],
                command=lambda selected_mode=mode: self._set_mode(selected_mode),
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                height=38,
                corner_radius=9,
                anchor="w",
                border_width=1,
                border_color=SURFACE_COLOR,
                fg_color="transparent",
                hover_color=SOFT_BLUE_HOVER,
                text_color=TEXT_SECONDARY,
            )
            button.grid(row=row, column=0, padx=7, pady=(7 if row == 0 else 2, 2 if row < 2 else 7), sticky="ew")
            self.mode_buttons[mode] = button

        ctk.CTkLabel(
            self.sidebar,
            text="WORKFLOW",
            text_color=TEXT_SECONDARY,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            anchor="w",
        ).grid(row=3, column=0, padx=20, pady=(0, 8), sticky="ew")

        for row, stage in enumerate(self.STAGES, start=4):
            button = ctk.CTkButton(
                self.sidebar,
                text=self.STAGE_LABELS[stage],
                command=lambda selected_stage=stage: self._show_stage(selected_stage),
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                height=44,
                corner_radius=10,
                anchor="w",
                fg_color="transparent",
                hover_color=SOFT_BLUE_HOVER,
                text_color=TEXT_SECONDARY,
                border_width=1,
                border_color=SIDEBAR_COLOR,
            )
            button.grid(row=row, column=0, padx=12, pady=3, sticky="ew")
            self.stage_buttons[stage] = button

        self.settings_button = ctk.CTkButton(
            self.sidebar,
            text="Settings",
            command=lambda: self._show_stage("settings"),
            font=ctk.CTkFont(family="Segoe UI", size=13),
            height=42,
            corner_radius=10,
            anchor="w",
            fg_color="transparent",
            hover_color=SOFT_BLUE_HOVER,
            text_color=TEXT_SECONDARY,
        )
        self.settings_button.grid(row=10, column=0, padx=12, pady=(8, 18), sticky="ew")

    def _build_main_area(self):
        self.main_area = ctk.CTkFrame(self, fg_color=BG_COLOR, corner_radius=0)
        self.main_area.grid(row=0, column=1, sticky="nsew")
        self.main_area.grid_columnconfigure(0, weight=1)
        self.main_area.grid_rowconfigure(2, weight=1)

        self.header = ctk.CTkFrame(self.main_area, fg_color="transparent")
        self.header.grid(row=0, column=0, padx=26, pady=(22, 8), sticky="ew")
        self.header.grid_columnconfigure(0, weight=1)
        self.stage_title = ctk.CTkLabel(
            self.header,
            text="Generate files",
            text_color=TEXT_PRIMARY,
            font=ctk.CTkFont(family="Segoe UI", size=25, weight="bold"),
            anchor="w",
        )
        self.stage_title.grid(row=0, column=0, sticky="w")
        self.stage_description = ctk.CTkLabel(
            self.header,
            text="",
            text_color=TEXT_SECONDARY,
            font=ctk.CTkFont(family="Segoe UI", size=13),
            anchor="w",
            justify="left",
            wraplength=700,
        )
        self.stage_description.grid(row=1, column=0, pady=(4, 0), sticky="w")
        self.stage_count = ctk.CTkLabel(
            self.header,
            text="STEP 1 OF 3",
            fg_color=SOFT_BLUE,
            text_color=SOFT_BLUE_TEXT,
            corner_radius=10,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            padx=12,
            pady=7,
        )
        self.stage_count.grid(row=0, column=1, rowspan=2, padx=(16, 0), sticky="e")

        progress = ctk.CTkFrame(self.main_area, fg_color="transparent")
        progress.grid(row=1, column=0, padx=26, pady=(0, 14), sticky="ew")
        for column in range(3):
            progress.grid_columnconfigure(column, weight=1, uniform="stage_progress")
        self.progress_segments = []
        for column in range(3):
            segment = ctk.CTkFrame(progress, height=4, corner_radius=3, fg_color=BORDER_COLOR)
            segment.grid(row=0, column=column, padx=(0 if column == 0 else 4, 4 if column < 2 else 0), sticky="ew")
            segment.grid_propagate(False)
            self.progress_segments.append(segment)

        self.stage_content = ctk.CTkFrame(self.main_area, fg_color="transparent")
        self.stage_content.grid(row=2, column=0, padx=(18, 18), pady=(0, 18), sticky="nsew")
        self.stage_content.grid_columnconfigure(0, weight=1)
        self.stage_content.grid_rowconfigure(0, weight=1)

    def _build_stage_frames(self):
        self.generator_host = ctk.CTkFrame(self.stage_content, fg_color="transparent")
        self.generator_host.grid(row=0, column=0, sticky="nsew")
        self.generator_host.grid_columnconfigure(0, weight=1)
        self.generator_host.grid_rowconfigure(0, weight=1)

        self.ica_frame = processor.ICAFrame(self.generator_host)
        self.eos_frame = processor.EOSFrame(self.generator_host)
        self.masterdata_frame = processor.MasterDataFrame(self.generator_host)
        self.generator_frames = {
            "ICA": self.ica_frame,
            "EOS": self.eos_frame,
            "MasterData": self.masterdata_frame,
        }
        for frame in self.generator_frames.values():
            frame.grid(row=0, column=0, sticky="nsew")

        self.handoff_frame = ctk.CTkScrollableFrame(
            self.stage_content,
            fg_color="transparent",
            scrollbar_button_color="#B6C8DA",
            scrollbar_button_hover_color="#91A9C1",
        )
        self.handoff_frame.grid(row=0, column=0, sticky="nsew")
        self.handoff_frame.grid_columnconfigure(0, weight=1)
        self._build_handoff_view()

        self.blast_email_frame = blast_email.BlastEmailFrame(
            self.stage_content,
            show_mode_tabs=False,
            show_header=False,
        )
        self.blast_email_frame.grid(row=0, column=0, sticky="nsew")

        self.settings_frame = processor.SettingsFrame(self.stage_content)
        self.settings_frame.grid(row=0, column=0, sticky="nsew")
        self.frames = {
            "generate": self.generator_host,
            "handoff": self.handoff_frame,
            "send": self.blast_email_frame,
            "settings": self.settings_frame,
        }
        self.refresh_sharepoint_visibility()

    def _build_handoff_view(self):
        card = ctk.CTkFrame(
            self.handoff_frame,
            fg_color=SURFACE_COLOR,
            corner_radius=16,
            border_width=1,
            border_color=BORDER_COLOR,
        )
        card.grid(row=0, column=0, padx=12, pady=(8, 14), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            card,
            text="Generated folder",
            text_color=TEXT_PRIMARY,
            font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
            anchor="w",
        ).grid(row=0, column=0, padx=20, pady=(18, 4), sticky="w")
        self.handoff_status = ctk.CTkLabel(
            card,
            text="Generate files first. Your output folder will appear here.",
            text_color=TEXT_SECONDARY,
            font=ctk.CTkFont(family="Segoe UI", size=13),
            anchor="w",
            justify="left",
            wraplength=600,
        )
        self.handoff_status.grid(row=1, column=0, padx=20, pady=(0, 7), sticky="ew")
        self.handoff_path = ctk.CTkLabel(
            card,
            text="No output folder in this session yet.",
            text_color=TEXT_SECONDARY,
            fg_color=BG_COLOR,
            corner_radius=9,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            anchor="w",
            justify="left",
            wraplength=600,
        )
        self.handoff_path.grid(row=2, column=0, padx=20, pady=(0, 10), sticky="ew")

        action_row = ctk.CTkFrame(card, fg_color="transparent")
        action_row.grid(row=3, column=0, padx=20, pady=(0, 16), sticky="w")
        self.open_output_button = ctk.CTkButton(
            action_row,
            text="Open output folder",
            command=self._open_generated_folder,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOVER,
            text_color=SURFACE_COLOR,
            corner_radius=9,
            height=40,
            state="disabled",
        )
        self.open_output_button.grid(row=0, column=0, padx=(0, 9))
        self.open_sharepoint_button = ctk.CTkButton(
            action_row,
            text="Open SharePoint",
            command=self._open_sharepoint_library,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            fg_color=SOFT_BLUE,
            hover_color=SOFT_BLUE_HOVER,
            text_color=SOFT_BLUE_TEXT,
            corner_radius=9,
            height=40,
        )
        self.open_sharepoint_button.grid(row=0, column=1)

        instructions = ctk.CTkFrame(
            self.handoff_frame,
            fg_color=SURFACE_COLOR,
            corner_radius=16,
            border_width=1,
            border_color=BORDER_COLOR,
        )
        instructions.grid(row=1, column=0, padx=12, pady=(0, 14), sticky="ew")
        instructions.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(
            instructions,
            text="Before sending to mentors",
            text_color=TEXT_PRIMARY,
            font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
            anchor="w",
        ).grid(row=0, column=0, columnspan=2, padx=20, pady=(18, 10), sticky="w")

        steps = (
            ("1", "Check the output", "Confirm the folder contains the mentor files and 1.Mentor Mapping.xlsx."),
            ("2", "Upload and share", "Upload the complete folder to the correct SharePoint location and share it with the Exam Unit contact if upload is manual."),
            ("3", "Wait for approval", "Do not email mentors until the Exam Unit confirms the folder is approved for release."),
        )
        for row, (number, title, detail) in enumerate(steps, start=1):
            number_label = ctk.CTkLabel(
                instructions,
                text=number,
                width=30,
                height=30,
                corner_radius=15,
                fg_color=SOFT_BLUE,
                text_color=SOFT_BLUE_TEXT,
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            )
            number_label.grid(row=row, column=0, padx=(20, 12), pady=(6, 8), sticky="n")
            text_frame = ctk.CTkFrame(instructions, fg_color="transparent")
            text_frame.grid(row=row, column=1, padx=(0, 20), pady=(4, 8), sticky="ew")
            text_frame.grid_columnconfigure(0, weight=1)
            ctk.CTkLabel(
                text_frame,
                text=title,
                text_color=TEXT_PRIMARY,
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                anchor="w",
            ).grid(row=0, column=0, sticky="w")
            ctk.CTkLabel(
                text_frame,
                text=detail,
                text_color=TEXT_SECONDARY,
                font=ctk.CTkFont(family="Segoe UI", size=12),
                anchor="w",
                justify="left",
                wraplength=520,
            ).grid(row=1, column=0, pady=(2, 0), sticky="ew")

        ctk.CTkLabel(
            instructions,
            text="The app does not check whether approval has been received. Confirm it before using Review & send.",
            text_color=WARNING,
            fg_color="#FFF4E5",
            corner_radius=9,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            anchor="w",
            justify="left",
            wraplength=600,
        ).grid(row=4, column=0, columnspan=2, padx=20, pady=(10, 18), sticky="ew")

        self.review_button = ctk.CTkButton(
            self.handoff_frame,
            text="Continue to review and send",
            command=lambda: self._show_stage("send"),
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOVER,
            text_color=SURFACE_COLOR,
            corner_radius=10,
            height=46,
        )
        self.review_button.grid(row=2, column=0, padx=12, pady=(0, 20), sticky="w")

    def _refresh_mode_buttons(self):
        selected = self.current_mode.get()
        for mode, button in self.mode_buttons.items():
            active = mode == selected
            button.configure(
                fg_color=SOFT_BLUE if active else "transparent",
                hover_color=SOFT_BLUE_HOVER,
                text_color=SOFT_BLUE_TEXT if active else TEXT_SECONDARY,
                border_color=PRIMARY if active else SURFACE_COLOR,
            )

    def _set_mode(self, mode, persist=True):
        if mode not in self.MODES:
            return
        self.current_mode.set(mode)
        for name, frame in self.generator_frames.items():
            if name == mode:
                frame.grid()
                frame.tkraise()
            else:
                frame.grid_remove()
        email_frame = getattr(self, "blast_email_frame", None)
        if email_frame is not None:
            email_frame.set_mode(mode)
        if persist:
            try:
                self.settings_manager.set_selected_tab(mode)
            except Exception:
                pass
        self._refresh_mode_buttons()

    def _show_stage(self, stage):
        if stage not in (*self.STAGES, "settings"):
            stage = "generate"
        self.current_stage = stage
        for name, frame in self.frames.items():
            if name == stage:
                frame.grid()
                frame.tkraise()
            else:
                frame.grid_remove()

        self.stage_title.configure(text=self.STAGE_LABELS[stage])
        self.stage_description.configure(text=self.STAGE_DESCRIPTIONS[stage])
        if stage in self.STAGES:
            step_number = self.STAGES.index(stage) + 1
            self.stage_count.configure(text=f"STEP {step_number} OF 3")
            for index, segment in enumerate(self.progress_segments, start=1):
                segment.configure(fg_color=PRIMARY if index <= step_number else BORDER_COLOR)
        else:
            self.stage_count.configure(text="APP SETTINGS")
            for segment in self.progress_segments:
                segment.configure(fg_color=BORDER_COLOR)

        for name, button in self.stage_buttons.items():
            active = name == stage
            button.configure(
                fg_color=SOFT_BLUE if active else "transparent",
                hover_color=SOFT_BLUE_HOVER,
                text_color=SOFT_BLUE_TEXT if active else TEXT_SECONDARY,
                border_color=PRIMARY if active else SIDEBAR_COLOR,
            )
        self.settings_button.configure(
            fg_color=SOFT_BLUE if stage == "settings" else "transparent",
            text_color=SOFT_BLUE_TEXT if stage == "settings" else TEXT_SECONDARY,
        )

    def get_runtime_settings(self):
        return self.settings_manager.get_runtime_settings()

    def refresh_sharepoint_visibility(self):
        for frame in (
            getattr(self, "ica_frame", None),
            getattr(self, "eos_frame", None),
            getattr(self, "masterdata_frame", None),
        ):
            if frame and hasattr(frame, "_refresh_sharepoint_run_ui"):
                frame._refresh_sharepoint_run_ui()

        settings_frame = getattr(self, "settings_frame", None)
        if settings_frame and hasattr(settings_frame, "_refresh_sharepoint_settings_ui"):
            settings_frame._refresh_sharepoint_settings_ui()

    def on_generation_complete(self, output_dir, mode, metadata=None):
        """Move the operator to the manual handoff stage after file generation."""
        output_path = Path(output_dir)
        if not output_path.exists():
            return

        self.generated_output_dir = output_path
        self.generated_mode = mode if mode in self.MODES else self.current_mode.get()
        self.generated_metadata = metadata if isinstance(metadata, dict) else {}
        self._set_mode(self.generated_mode)
        self.blast_email_frame.load_generated_folder(
            str(output_path),
            mode=self.generated_mode,
            metadata=self.generated_metadata,
        )
        self._update_handoff_summary()
        self._show_stage("handoff")

    def _update_handoff_summary(self):
        if self.generated_output_dir is None:
            return
        self.handoff_path.configure(text=str(self.generated_output_dir), text_color=TEXT_PRIMARY)
        self.open_output_button.configure(state="normal")
        upload = self.generated_metadata.get("sharepoint_result", {})
        if isinstance(upload, dict) and upload.get("attempted"):
            uploaded = int(upload.get("uploaded_count", 0) or 0)
            failed = int(upload.get("failed_count", 0) or 0)
            share_failed = int(upload.get("share_failed_count", 0) or 0)
            if failed or share_failed:
                self.handoff_status.configure(
                    text=f"Files generated for {self.generated_mode}. SharePoint reported upload or sharing issues; check the run log before continuing.",
                    text_color=WARNING,
                )
            else:
                self.handoff_status.configure(
                    text=f"Files generated for {self.generated_mode}; {uploaded} file(s) uploaded. Confirm the folder is shared correctly, then wait for Exam Unit approval.",
                    text_color=SUCCESS,
                )
        else:
            self.handoff_status.configure(
                text=f"Files generated for {self.generated_mode}. Upload the complete folder to SharePoint and share it with the Exam Unit contact.",
                text_color=SUCCESS,
            )

    def _open_generated_folder(self):
        folder = self.generated_output_dir
        if folder is None or not folder.is_dir():
            messagebox.showerror("Output folder unavailable", "The generated folder could not be found. Check the output location and run log.", parent=self)
            return
        os.startfile(str(folder))

    def _open_sharepoint_library(self):
        os.startfile(processor.MANUAL_SHAREPOINT_LIBRARY_URL)

    def _on_close(self):
        if getattr(self.blast_email_frame, "sending", False):
            if not messagebox.askyesno(
                "Sending in Progress",
                "Emails are still being sent. Close the application anyway?",
                parent=self,
            ):
                return
            self.blast_email_frame.sending = False
        self.destroy()

    def _center_window(self):
        # Use the intended size; Tk may still report its initial 200x200 window.
        width = self._apply_window_scaling(self._startup_window_size[0])
        height = self._apply_window_scaling(self._startup_window_size[1])
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = max((screen_width - width) // 2, 12)
        y = max((screen_height - height) // 2, 12)
        # Positions are already screen pixels; do not rescale the measured window size.
        self.geometry(f"+{x}+{y}")


if __name__ == "__main__":
    app = UnifiedMentorMenteeApp()
    app.mainloop()
