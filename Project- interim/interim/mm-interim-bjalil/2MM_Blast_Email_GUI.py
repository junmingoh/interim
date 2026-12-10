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
DEFAULT_FROM = "dataops_user1@imu.edu.my"
DEFAULT_SEND_FROM = "no-reply@imu.edu.my"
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
        self.from_email = ctk.StringVar(value=DEFAULT_FROM)
        self.send_from = ctk.StringVar(value=DEFAULT_SEND_FROM)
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
            text="Email From",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        from_label.grid(row=0, column=0, padx=(0, 8), pady=(0, 4), sticky="w")

        send_from_label = ctk.CTkLabel(
            sender_frame,
            text="Send From",
            font=ctk.CTkFont(family="Helvetica", size=13, weight="bold"),
            text_color=TEXT_PRIMARY,
            anchor="w"
        )
        send_from_label.grid(row=0, column=1, padx=(8, 0), pady=(0, 4), sticky="w")

        self.from_email_entry = ctk.CTkEntry(
            sender_frame,
            textvariable=self.from_email,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=38
        )
        self.from_email_entry.grid(row=1, column=0, padx=(0, 8), sticky="ew")

        self.send_from_entry = ctk.CTkEntry(
            sender_frame,
            textvariable=self.send_from,
            font=ctk.CTkFont(family="Helvetica", size=13),
            fg_color=INPUT_BG,
            border_color=INPUT_BORDER,
            corner_radius=8,
            height=38
        )
        self.send_from_entry.grid(row=1, column=1, padx=(8, 0), sticky="ew")

        sender_help = ctk.CTkLabel(
            card,
            text="`Email From` is the reference sender address, while `Send From` is the Outlook account or shared mailbox used to send the emails.",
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
        self.email_content_frame.grid_remove()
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
        send_from = self.send_from.get().strip()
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

        t = threading.Thread(target=self._send_thread, args=(send_plan, send_from), daemon=True)
        t.start()

    def _send_thread(self, rows, send_from):
        try:
            import win32com.client
            outlook = win32com.client.Dispatch("Outlook.Application")

            send_account = None
            for account in outlook.Session.Accounts:
                if account.SmtpAddress.lower() == send_from.lower():
                    send_account = account
                    break
                if account.DisplayName and send_from.lower() in account.DisplayName.lower():
                    send_account = account
                    break

            for i, row in enumerate(rows):
                if not self.sending:
                    break

                try:
                    mail = outlook.CreateItem(0)
                    mail.To = row["recipient_email"]
                    mail.Subject = row["subject"]
                    mail.HTMLBody = row["body"]
                    mail.SentOnBehalfOfName = send_from

                    if send_account:
                        mail.SendUsingAccount = send_account

                    for filepath in row["attachments"]:
                        mail.Attachments.Add(os.path.abspath(filepath))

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
