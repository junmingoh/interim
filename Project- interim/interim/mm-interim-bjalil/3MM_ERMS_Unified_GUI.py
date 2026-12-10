import importlib.util
import os
from pathlib import Path
from tkinter import TclError, messagebox

import customtkinter as ctk
from PIL import Image
from dotenv import load_dotenv


BASE_DIR = Path(__file__).resolve().parent
PROCESSOR_PATH = BASE_DIR / "1Proceess_MM_Combined_GUI.py"
BLAST_EMAIL_PATH = BASE_DIR / "2MM_Blast_Email_GUI.py"
ASSET_DIR = BASE_DIR / "Asset"
UNIVERSITY_LOGO_PATH = ASSET_DIR / "IMU_University_Malaysia_Logo.png"
WINDOW_ICON_PATH = ASSET_DIR / "IMU_Logo_Icon.ico"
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


def _load_module(module_name, file_path):
    spec = importlib.util.spec_from_file_location(module_name, file_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Could not load module from {file_path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


processor = _load_module("mm_processor_gui", PROCESSOR_PATH)
blast_email = _load_module("mm_blast_email_gui", BLAST_EMAIL_PATH)


ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


class UnifiedMentorMenteeApp(ctk.CTk):
    MODES = ("ICA", "EOS", "MasterData")
    MODE_LABELS = {"ICA": "ICA", "EOS": "EOS", "MasterData": "MasterData"}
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

        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        available_width = max(720, screen_width - 48)
        available_height = max(560, screen_height - 80)
        min_width = min(980, available_width)
        min_height = min(620, available_height)
        start_width = min(1420, max(min_width, screen_width - 72))
        start_height = min(900, max(min_height, screen_height - 96))
        self.minsize(min_width, min_height)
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
        self.update_idletasks()
        width = self.winfo_width()
        height = self.winfo_height()
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = max((screen_width - width) // 2, 12)
        y = max((screen_height - height) // 2, 12)
        self.geometry(f"{width}x{height}+{x}+{y}")


if __name__ == "__main__":
    app = UnifiedMentorMenteeApp()
    app.mainloop()
