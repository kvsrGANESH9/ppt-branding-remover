import os
import sys
import io
import base64
import json
import queue
import threading


def _redirect_streams_for_frozen_windowed_app():
    """
    A windowed (no-console) PyInstaller build has sys.stdout/stderr set to None,
    which makes any print() call raise AttributeError and crash the app - and this
    codebase prints extensively for diagnostics. Redirect to a log file next to the
    executable instead, so those diagnostics are preserved rather than lost or fatal.
    """
    if getattr(sys, "frozen", False) and (sys.stdout is None or sys.stderr is None):
        log_path = os.path.join(os.path.dirname(sys.executable), "ppt_brand_remover.log")
        try:
            log_file = open(log_path, "a", encoding="utf-8", buffering=1)
        except Exception:
            log_file = open(os.devnull, "w")
        if sys.stdout is None:
            sys.stdout = log_file
        if sys.stderr is None:
            sys.stderr = log_file


_redirect_streams_for_frozen_windowed_app()

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from PIL import Image, ImageTk
import imagehash


def _require_display():
    if os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY"):
        return True
    if sys.platform.startswith("win"):
        return True
    return False

from ppt_processor import PPTProcessor
from matcher import Matcher

class AppStyle:
    # Corporate Premium Dark Theme
    BG_DARK = "#181824"
    BG_PANEL = "#222232"
    BG_HOVER = "#2e2e42"
    
    TEXT_COLOR = "#f0f2f5"
    TEXT_MUTED = "#8c94a5"
    
    ACCENT = "#5d5fef"
    ACCENT_HOVER = "#4a4cd6"
    SUCCESS = "#2ec4b6"
    DANGER = "#ff4b4b"
    DANGER_HOVER = "#e04040"
    
    FONT_TITLE = ("Segoe UI", 12, "bold")
    FONT_NORMAL = ("Segoe UI", 10)
    FONT_MUTED = ("Segoe UI", 9, "italic")
    FONT_CODE = ("Consolas", 9)

class PPTBrandingRemoverApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PowerPoint Branding Remover")
        self.root.geometry("1280x768")
        self.root.configure(bg=AppStyle.BG_DARK)
        
        # App State
        self.processor = PPTProcessor()
        self.sample_ppt_path = ""
        self.slides_data = [] # List of slide dicts from ppt_processor
        self.selected_slide_index = None # 1-based index
        self.hovered_shape = None
        self.profile = {
            "text_patterns": [],
            "image_signatures": [],
            "shape_patterns": [],
            "region_overlays": [],
            "match_threshold": 0.90
        }
        self.drag_start = None
        self.drag_rect_id = None
        self.drag_moved = False
        
        # Loaded preview images cache to avoid garbage collection
        self.slide_images_cache = {} # path -> ImageTk.PhotoImage
        self.thumbnail_images_cache = [] # list of ImageTk.PhotoImage
        
        # Threading Queue
        self.ui_queue = queue.Queue()
        
        # Set up UI Components
        self._build_style()
        self._build_layout()
        
        # Load profile if it already exists in output / workspace
        self._load_existing_profile()
        
        # Start queue polling
        self.root.after(100, self._poll_queue)

    def _build_style(self):
        style = ttk.Style()
        style.theme_use('clam')
        
        # Configure scrollbar
        style.configure("TScrollbar", gripcount=0, background=AppStyle.BG_PANEL, troughcolor=AppStyle.BG_DARK, bordercolor=AppStyle.BG_DARK, arrowcolor=AppStyle.TEXT_MUTED)
        style.map("TScrollbar", background=[('active', AppStyle.BG_HOVER)])
        
        # Configure Progressbar
        style.configure("Horizontal.TProgressbar", thickness=8, troughcolor=AppStyle.BG_PANEL, background=AppStyle.ACCENT, bordercolor=AppStyle.BG_PANEL)

    def _build_layout(self):
        # 1. TOP CONTROL BAR
        top_bar = tk.Frame(self.root, bg=AppStyle.BG_PANEL, height=80)
        top_bar.pack(side=tk.TOP, fill=tk.X, padx=10, pady=10)
        
        # Load / Profile Creation / Deletion buttons
        btn_frame = tk.Frame(top_bar, bg=AppStyle.BG_PANEL)
        btn_frame.pack(side=tk.LEFT, padx=10, pady=10)
        
        self.btn_load = tk.Button(btn_frame, text="📁 Load Sample PPT", font=AppStyle.FONT_NORMAL, bg=AppStyle.ACCENT, fg=AppStyle.TEXT_COLOR, activebackground=AppStyle.ACCENT_HOVER, activeforeground=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, padx=10, pady=6, command=self._on_load_sample_ppt)
        self.btn_load.pack(side=tk.LEFT, padx=5)
        
        self.btn_save_profile = tk.Button(btn_frame, text="💾 Save Training Profile", font=AppStyle.FONT_NORMAL, bg=AppStyle.SUCCESS, fg=AppStyle.TEXT_COLOR, activebackground=AppStyle.SUCCESS, activeforeground=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, padx=10, pady=6, command=self._on_save_profile)
        self.btn_save_profile.pack(side=tk.LEFT, padx=5)
        
        self.btn_preview_del = tk.Button(btn_frame, text="👁️ Preview Deletion", font=AppStyle.FONT_NORMAL, bg=AppStyle.BG_HOVER, fg=AppStyle.TEXT_COLOR, activebackground=AppStyle.BG_PANEL, activeforeground=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, padx=10, pady=6, command=self._on_preview_deletion)
        self.btn_preview_del.pack(side=tk.LEFT, padx=5)

        # Folder paths selection frame
        folder_frame = tk.Frame(top_bar, bg=AppStyle.BG_PANEL)
        folder_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=20)
        
        # Input folder
        in_row = tk.Frame(folder_frame, bg=AppStyle.BG_PANEL)
        in_row.pack(fill=tk.X, pady=2)
        tk.Label(in_row, text="Input Folder:", font=AppStyle.FONT_NORMAL, fg=AppStyle.TEXT_MUTED, bg=AppStyle.BG_PANEL, width=12, anchor="w").pack(side=tk.LEFT)
        self.ent_input_dir = tk.Entry(in_row, font=AppStyle.FONT_NORMAL, bg=AppStyle.BG_DARK, fg=AppStyle.TEXT_COLOR, insertbackground=AppStyle.TEXT_COLOR, bd=1, relief=tk.SOLID)
        self.ent_input_dir.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        tk.Button(in_row, text="Browse...", font=AppStyle.FONT_MUTED, bg=AppStyle.BG_HOVER, fg=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, padx=8, command=self._on_browse_input).pack(side=tk.RIGHT)
        
        # Output folder
        out_row = tk.Frame(folder_frame, bg=AppStyle.BG_PANEL)
        out_row.pack(fill=tk.X, pady=2)
        tk.Label(out_row, text="Output Folder:", font=AppStyle.FONT_NORMAL, fg=AppStyle.TEXT_MUTED, bg=AppStyle.BG_PANEL, width=12, anchor="w").pack(side=tk.LEFT)
        self.ent_output_dir = tk.Entry(out_row, font=AppStyle.FONT_NORMAL, bg=AppStyle.BG_DARK, fg=AppStyle.TEXT_COLOR, insertbackground=AppStyle.TEXT_COLOR, bd=1, relief=tk.SOLID)
        self.ent_output_dir.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        tk.Button(out_row, text="Browse...", font=AppStyle.FONT_MUTED, bg=AppStyle.BG_HOVER, fg=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, padx=8, command=self._on_browse_output).pack(side=tk.RIGHT)

        # Run process button
        self.btn_process = tk.Button(top_bar, text="⚡ Process Folder", font=AppStyle.FONT_TITLE, bg=AppStyle.ACCENT, fg=AppStyle.TEXT_COLOR, activebackground=AppStyle.ACCENT_HOVER, activeforeground=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, padx=15, pady=12, command=self._on_process_folder)
        self.btn_process.pack(side=tk.RIGHT, padx=10, pady=10)

        # 2. MAIN MIDDLE WORKSPACE
        workspace_frame = tk.Frame(self.root, bg=AppStyle.BG_DARK)
        workspace_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10)
        
        # Left Panel (Slide Thumbnails)
        left_panel = tk.Frame(workspace_frame, bg=AppStyle.BG_PANEL, width=160)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 5))
        left_panel.pack_propagate(False)
        tk.Label(left_panel, text="Slides", font=AppStyle.FONT_TITLE, fg=AppStyle.TEXT_COLOR, bg=AppStyle.BG_PANEL, pady=5).pack(fill=tk.X)
        
        # Scrollable Thumbnail Area
        thumb_canvas = tk.Canvas(left_panel, bg=AppStyle.BG_PANEL, bd=0, highlightthickness=0)
        thumb_scrollbar = ttk.Scrollbar(left_panel, orient="vertical", command=thumb_canvas.yview)
        self.thumb_scroll_frame = tk.Frame(thumb_canvas, bg=AppStyle.BG_PANEL)
        
        self.thumb_scroll_frame.bind(
            "<Configure>",
            lambda e: thumb_canvas.configure(scrollregion=thumb_canvas.bbox("all"))
        )
        thumb_canvas.create_window((0, 0), window=self.thumb_scroll_frame, anchor="nw", width=140)
        thumb_canvas.configure(yscrollcommand=thumb_scrollbar.set)

        thumb_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        thumb_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.thumb_canvas = thumb_canvas
        self.thumb_canvas.bind("<MouseWheel>", self._on_thumb_scroll)
        self.thumb_scroll_frame.bind("<MouseWheel>", self._on_thumb_scroll)

        # Right Panel (Selected Objects List)
        right_panel = tk.Frame(workspace_frame, bg=AppStyle.BG_PANEL, width=320)
        right_panel.pack(side=tk.RIGHT, fill=tk.Y, padx=(5, 0))
        right_panel.pack_propagate(False)
        
        tk.Label(right_panel, text="Training Profile Objects", font=AppStyle.FONT_TITLE, fg=AppStyle.TEXT_COLOR, bg=AppStyle.BG_PANEL, pady=5).pack(fill=tk.X)
        
        # Listbox for trained items
        list_frame = tk.Frame(right_panel, bg=AppStyle.BG_PANEL)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        self.tree_profile = ttk.Treeview(list_frame, columns=("Type", "Value"), show="headings", selectmode="browse")
        self.tree_profile.heading("Type", text="Type")
        self.tree_profile.heading("Value", text="Pattern / Details")
        self.tree_profile.column("Type", width=80, anchor="w")
        self.tree_profile.column("Value", width=200, anchor="w")
        
        tree_scroll = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree_profile.yview)
        self.tree_profile.configure(yscrollcommand=tree_scroll.set)
        
        self.tree_profile.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        btn_del_item = tk.Button(right_panel, text="❌ Remove From Profile", font=AppStyle.FONT_NORMAL, bg=AppStyle.DANGER, fg=AppStyle.TEXT_COLOR, activebackground=AppStyle.DANGER_HOVER, activeforeground=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, pady=8, command=self._on_remove_selected_profile_item)
        btn_del_item.pack(fill=tk.X, padx=10, pady=10)

        # Center Panel (Large slide preview Canvas)
        center_panel = tk.Frame(workspace_frame, bg=AppStyle.BG_DARK)
        center_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)

        nav_frame = tk.Frame(center_panel, bg=AppStyle.BG_DARK)
        nav_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 5))

        self.btn_prev_slide = tk.Button(nav_frame, text="< Previous", font=AppStyle.FONT_NORMAL, bg=AppStyle.BG_HOVER, fg=AppStyle.TEXT_COLOR, activebackground=AppStyle.BG_PANEL, activeforeground=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, padx=10, pady=5, command=self._on_prev_slide)
        self.btn_prev_slide.pack(side=tk.LEFT)

        self.lbl_slide_nav = tk.Label(nav_frame, text="Slide 0 / 0", font=AppStyle.FONT_NORMAL, fg=AppStyle.TEXT_MUTED, bg=AppStyle.BG_DARK)
        self.lbl_slide_nav.pack(side=tk.LEFT, padx=12)

        self.btn_next_slide = tk.Button(nav_frame, text="Next >", font=AppStyle.FONT_NORMAL, bg=AppStyle.BG_HOVER, fg=AppStyle.TEXT_COLOR, activebackground=AppStyle.BG_PANEL, activeforeground=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, padx=10, pady=5, command=self._on_next_slide)
        self.btn_next_slide.pack(side=tk.LEFT)
        
        self.preview_canvas = tk.Canvas(center_panel, bg=AppStyle.BG_PANEL, bd=0, highlightthickness=0)
        self.preview_canvas.pack(fill=tk.BOTH, expand=True)
        self.preview_canvas.bind("<Motion>", self._on_canvas_mouse_move)
        self.preview_canvas.bind("<ButtonPress-1>", self._on_canvas_press)
        self.preview_canvas.bind("<B1-Motion>", self._on_canvas_drag)
        self.preview_canvas.bind("<ButtonRelease-1>", self._on_canvas_release)
        self.preview_canvas.bind("<MouseWheel>", self._on_preview_scroll)

        # 3. BOTTOM PANEL (Progress and Logs)
        bottom_panel = tk.Frame(self.root, bg=AppStyle.BG_PANEL, height=180)
        bottom_panel.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=(10, 10))
        
        # Status & Progress row
        prog_row = tk.Frame(bottom_panel, bg=AppStyle.BG_PANEL)
        prog_row.pack(fill=tk.X, padx=10, pady=5)
        
        self.lbl_status = tk.Label(prog_row, text="Status: Ready", font=AppStyle.FONT_NORMAL, fg=AppStyle.TEXT_COLOR, bg=AppStyle.BG_PANEL)
        self.lbl_status.pack(side=tk.LEFT)
        
        self.progress_bar = ttk.Progressbar(prog_row, orient="horizontal", mode="determinate", style="Horizontal.TProgressbar")
        self.progress_bar.pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(20, 0))

        # Log Window
        log_frame = tk.Frame(bottom_panel, bg=AppStyle.BG_PANEL)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 5))
        
        self.txt_log = scrolledtext.ScrolledText(log_frame, font=AppStyle.FONT_CODE, bg=AppStyle.BG_DARK, fg=AppStyle.TEXT_MUTED, insertbackground=AppStyle.TEXT_COLOR, bd=1, relief=tk.SOLID)
        self.txt_log.pack(fill=tk.BOTH, expand=True)

    # --- File/Folder Picker Command Handlers ---

    def _on_browse_input(self):
        folder = filedialog.askdirectory(title="Select Input Folder Containing PowerPoint Files")
        if folder:
            self.ent_input_dir.delete(0, tk.END)
            self.ent_input_dir.insert(0, os.path.normpath(folder))

    def _on_browse_output(self):
        folder = filedialog.askdirectory(title="Select Output Folder to Save Cleaned Copies")
        if folder:
            self.ent_output_dir.delete(0, tk.END)
            self.ent_output_dir.insert(0, os.path.normpath(folder))

    # --- Loading Sample Presentation ---

    def _on_load_sample_ppt(self):
        ppt_file = filedialog.askopenfilename(
            title="Open Sample PowerPoint Presentation or PDF",
            filetypes=[("Presentations", "*.pptx *.pdf"), ("PowerPoint", "*.pptx"), ("PDF", "*.pdf")]
        )
        if not ppt_file:
            return
            
        self.sample_ppt_path = os.path.normpath(ppt_file)
        self._write_log(f"Loading sample PPT: {self.sample_ppt_path}...")
        self.lbl_status.config(text="Status: Loading presentation...")
        
        # Disable load button during load
        self.btn_load.config(state=tk.DISABLED)
        self.btn_process.config(state=tk.DISABLED)
        
        # Clear previous slide visual cache
        self.slide_images_cache.clear()
        self.thumbnail_images_cache.clear()
        self.selected_slide_index = None
        self.slides_data = []
        for child in self.thumb_scroll_frame.winfo_children():
            child.destroy()
        self.preview_canvas.delete("all")

        # Start loading in background thread
        threading.Thread(
            target=self._bg_load_sample_ppt,
            args=(self.sample_ppt_path,),
            daemon=True
        ).start()

    def _bg_load_sample_ppt(self, path):
        try:
            def status_cb(msg):
                self.ui_queue.put(('status', msg))
                self.ui_queue.put(('log', msg))
                
            data = self.processor.get_slide_previews(path, status_callback=status_cb)
            self.ui_queue.put(('load_success', data))
        except Exception as e:
            self.ui_queue.put(('load_failed', str(e)))

    # --- Deletion Preview Command Handlers ---

    def _on_preview_deletion(self):
        if not self.sample_ppt_path:
            messagebox.showwarning("Warning", "Please load a sample PowerPoint file first.")
            return
        if self.selected_slide_index is None:
            messagebox.showwarning("Warning", "Please select a slide from the thumbnail list on the left.")
            return
        
        self._write_log(f"Generating deletion preview for slide {self.selected_slide_index}...")
        self.lbl_status.config(text="Status: Generating deletion preview...")
        self.btn_preview_del.config(state=tk.DISABLED)

        # Run preview deletion in background thread
        threading.Thread(
            target=self._bg_preview_deletion,
            args=(self.sample_ppt_path, self.selected_slide_index, self.profile),
            daemon=True
        ).start()

    def _bg_preview_deletion(self, path, idx, profile):
        try:
            before_png, after_png = self.processor.get_deletion_preview(path, idx, profile)
            self.ui_queue.put(('preview_success', (before_png, after_png)))
        except Exception as e:
            self.ui_queue.put(('preview_failed', str(e)))

    def _show_preview_window(self, before_path, after_path):
        popup = tk.Toplevel(self.root)
        popup.title("Verification: Before and After Preview")
        popup.geometry("1100x600")
        popup.configure(bg=AppStyle.BG_DARK)
        
        # Title
        tk.Label(popup, text="Verify Branding Removal Results (Side-by-Side)", font=AppStyle.FONT_TITLE, fg=AppStyle.TEXT_COLOR, bg=AppStyle.BG_DARK, pady=10).pack(fill=tk.X)
        
        frames_row = tk.Frame(popup, bg=AppStyle.BG_DARK)
        frames_row.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        # Before Frame
        before_frame = tk.LabelFrame(frames_row, text="Before (Original Slide)", font=AppStyle.FONT_NORMAL, fg=AppStyle.TEXT_MUTED, bg=AppStyle.BG_PANEL, labelanchor="n", bd=1, relief=tk.SOLID)
        before_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        before_canvas = tk.Canvas(before_frame, bg=AppStyle.BG_DARK, bd=0, highlightthickness=0)
        before_canvas.pack(fill=tk.BOTH, expand=True)

        # After Frame
        after_frame = tk.LabelFrame(frames_row, text="After (Cleaned Slide Preview)", font=AppStyle.FONT_NORMAL, fg=AppStyle.SUCCESS, bg=AppStyle.BG_PANEL, labelanchor="n", bd=1, relief=tk.SOLID)
        after_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        after_canvas = tk.Canvas(after_frame, bg=AppStyle.BG_DARK, bd=0, highlightthickness=0)
        after_canvas.pack(fill=tk.BOTH, expand=True)
        
        # Load and resize images to fit canvases
        popup.update() # Update dimensions to get actual widths/heights
        cw = before_canvas.winfo_width()
        ch = before_canvas.winfo_height()
        
        if cw < 10 or ch < 10:
            cw, ch = 520, 420
            
        def fit_and_display(img_path, canvas):
            try:
                img = Image.open(img_path)
                # Fit keeping aspect ratio
                img.thumbnail((cw, ch), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(img)
                # Keep reference to avoid GC
                if not hasattr(popup, 'img_refs'):
                    popup.img_refs = []
                popup.img_refs.append(photo)
                
                # Draw in center
                canvas.create_image(cw//2, ch//2, image=photo, anchor="center")
            except Exception as e:
                canvas.create_text(cw//2, ch//2, text=f"Error loading image:\n{e}", fill=AppStyle.DANGER, justify=tk.CENTER)

        fit_and_display(before_path, before_canvas)
        fit_and_display(after_path, after_canvas)
        
        # Accept / Close button row
        bottom_row = tk.Frame(popup, bg=AppStyle.BG_DARK)
        bottom_row.pack(fill=tk.X, pady=10)
        
        tk.Button(bottom_row, text="✔️ Confirm & Close", font=AppStyle.FONT_NORMAL, bg=AppStyle.SUCCESS, fg=AppStyle.TEXT_COLOR, relief=tk.FLAT, bd=0, padx=20, pady=8, command=popup.destroy).pack(anchor="center")

    # --- Profile Creation / Management Command Handlers ---

    def _on_remove_selected_profile_item(self):
        selected_item = self.tree_profile.selection()
        if not selected_item:
            return
            
        values = self.tree_profile.item(selected_item, "values")
        item_type = values[0]
        item_val = values[1]
        
        # Find and remove from profile structure
        removed = False
        if item_type == "Text":
            for pat in self.profile["text_patterns"]:
                pat_text = pat if isinstance(pat, str) else pat.get('text', '')
                if pat_text == item_val:
                    self.profile["text_patterns"].remove(pat)
                    removed = True
                    break
        elif item_type == "Image":
            for sig in self.profile["image_signatures"]:
                pat_hash = sig.get('hash', '') if isinstance(sig, dict) else sig
                if pat_hash == item_val:
                    self.profile["image_signatures"].remove(sig)
                    removed = True
                    break
        elif item_type == "Shape":
            for shp in self.profile["shape_patterns"]:
                val_repr = f"Type {shp.get('shape_type')}"
                if val_repr == item_val:
                    self.profile["shape_patterns"].remove(shp)
                    removed = True
                    break
        elif item_type == "Region":
            for region in self.profile.get("region_overlays", []):
                if region.get("name") == item_val:
                    self.profile["region_overlays"].remove(region)
                    removed = True
                    break
                    
        if removed:
            self._write_log(f"Removed '{item_val}' from training profile.")
            self._update_profile_tree()
            self._redraw_slide_canvas()

    def _on_save_profile(self):
        profile_path = os.path.join(os.getcwd(), "profile.json")
        try:
            with open(profile_path, "w", encoding="utf-8") as f:
                json.dump(self.profile, f, indent=4)
            self._write_log(f"Training Profile saved successfully to: {profile_path}")
            messagebox.showinfo("Success", f"Training Profile saved successfully to:\n{profile_path}")
        except Exception as e:
            self._write_log(f"Error saving profile: {e}")
            messagebox.showerror("Error", f"Failed to save profile:\n{e}")

    def _load_existing_profile(self):
        profile_path = os.path.join(os.getcwd(), "profile.json")
        if os.path.exists(profile_path):
            try:
                with open(profile_path, "r", encoding="utf-8") as f:
                    self.profile = json.load(f)
                # Validate keys
                for key in ["text_patterns", "image_signatures", "shape_patterns", "region_overlays"]:
                    if key not in self.profile:
                        self.profile[key] = []
                self._update_profile_tree()
                self._write_log("Loaded existing training profile from profile.json.")
            except Exception as e:
                self._write_log(f"Error loading existing profile.json: {e}")

    def _update_profile_tree(self):
        # Clear tree
        for item in self.tree_profile.get_children():
            self.tree_profile.delete(item)
            
        # Add text rules
        for pat in self.profile.get("text_patterns", []):
            txt = pat if isinstance(pat, str) else pat.get('text', '') or pat.get('normalized_text', '')
            if txt:
                self.tree_profile.insert("", tk.END, values=("Text", txt))
            
        # Add image signatures
        for sig in self.profile.get("image_signatures", []):
            im_hash = sig.get('hash', '') if isinstance(sig, dict) else sig
            if im_hash:
                self.tree_profile.insert("", tk.END, values=("Image", im_hash))
            elif isinstance(sig, dict) and sig.get('image_features'):
                self.tree_profile.insert("", tk.END, values=("Image", sig.get('name', 'Image Profile')))
            
        # Add shapes
        for shp in self.profile.get("shape_patterns", []):
            shape_type = shp.get('shape_type', 'Shape')
            self.tree_profile.insert("", tk.END, values=("Shape", f"Type {shape_type}"))

        for region in self.profile.get("region_overlays", []):
            name = region.get("name", "Selected Region")
            self.tree_profile.insert("", tk.END, values=("Region", name))

    # --- Bulk Processing Folder Command Handlers ---

    def _on_process_folder(self):
        input_dir = self.ent_input_dir.get().strip()
        output_dir = self.ent_output_dir.get().strip()
        
        if not input_dir:
            messagebox.showwarning("Warning", "Please select an Input Folder.")
            return
        if not output_dir:
            messagebox.showwarning("Warning", "Please select an Output Folder.")
            return
            
        # Check if profile has any elements trained
        total_items = (
            len(self.profile["text_patterns"]) +
            len(self.profile["image_signatures"]) +
            len(self.profile["shape_patterns"]) +
            len(self.profile.get("region_overlays", []))
        )
        if total_items == 0:
            confirm = messagebox.askyesno(
                "Empty Profile",
                "Your training profile is empty. Processing folder will not remove any items. Proceed anyway?"
            )
            if not confirm:
                return

        self._write_log(f"Starting bulk processing:\nInput: {input_dir}\nOutput: {output_dir}...")
        self.lbl_status.config(text="Status: Processing presentations...")
        self.progress_bar.config(value=0)
        
        # Disable buttons
        self.btn_load.config(state=tk.DISABLED)
        self.btn_process.config(state=tk.DISABLED)
        self.btn_preview_del.config(state=tk.DISABLED)

        # Run process in background thread
        threading.Thread(
            target=self._bg_bulk_process,
            args=(input_dir, output_dir, self.profile),
            daemon=True
        ).start()

    def _bg_bulk_process(self, in_dir, out_dir, profile):
        try:
            def status_cb(msg):
                self.ui_queue.put(('status', msg))
                self.ui_queue.put(('log', msg))
                
            def progress_cb(current, total, filename, status):
                self.ui_queue.put(('progress', (current, total, filename, status)))
                
            self.processor.bulk_process_folder(
                in_dir, out_dir, profile,
                status_callback=status_cb,
                progress_callback=progress_cb
            )
            self.ui_queue.put(('process_success', None))
        except Exception as e:
            self.ui_queue.put(('process_failed', str(e)))

    # --- Thread Safe Queue Polling & UI Sync ---

    def _poll_queue(self):
        try:
            while True:
                msg_type, data = self.ui_queue.get_nowait()
                
                if msg_type == 'status':
                    self.lbl_status.config(text=f"Status: {data}")
                elif msg_type == 'log':
                    self._write_log(data)
                elif msg_type == 'load_success':
                    self.slides_data = data
                    self._write_log(f"Successfully loaded {len(self.slides_data)} slides from sample presentation.")
                    self._populate_thumbnails()
                    self.btn_load.config(state=tk.NORMAL)
                    self.btn_process.config(state=tk.NORMAL)
                    self.lbl_status.config(text="Status: Loaded presentation. Click a slide thumbnail to start training.")
                    # Select first slide automatically
                    if len(self.slides_data) > 0:
                        self._on_select_slide(1)
                elif msg_type == 'load_failed':
                    self._write_log(f"Failed to load sample presentation: {data}")
                    self.btn_load.config(state=tk.NORMAL)
                    self.btn_process.config(state=tk.NORMAL)
                    self.lbl_status.config(text="Status: Load failed.")
                    messagebox.showerror("Error", f"Failed to load sample presentation:\n{data}")
                elif msg_type == 'preview_success':
                    before_png, after_png = data
                    self.btn_preview_del.config(state=tk.NORMAL)
                    self.lbl_status.config(text="Status: Ready")
                    self._show_preview_window(before_png, after_png)
                elif msg_type == 'preview_failed':
                    self._write_log(f"Failed to generate deletion preview: {data}")
                    self.btn_preview_del.config(state=tk.NORMAL)
                    self.lbl_status.config(text="Status: Deletion preview failed.")
                    messagebox.showerror("Error", f"Failed to generate deletion preview:\n{data}")
                elif msg_type == 'progress':
                    curr, tot, fname, status = data
                    pct = (curr / tot) * 100
                    self.progress_bar.config(value=pct)
                    self._write_log(f"Processed ({curr}/{tot}): {fname} - {status}")
                elif msg_type == 'process_success':
                    self.btn_load.config(state=tk.NORMAL)
                    self.btn_process.config(state=tk.NORMAL)
                    self.btn_preview_del.config(state=tk.NORMAL)
                    self.lbl_status.config(text="Status: Bulk processing complete!")
                    messagebox.showinfo("Success", "Bulk cleaning of PowerPoint files completed successfully!")
                elif msg_type == 'process_failed':
                    self._write_log(f"Bulk processing encountered an error: {data}")
                    self.btn_load.config(state=tk.NORMAL)
                    self.btn_process.config(state=tk.NORMAL)
                    self.btn_preview_del.config(state=tk.NORMAL)
                    self.lbl_status.config(text="Status: Bulk processing failed.")
                    messagebox.showerror("Error", f"Bulk processing failed:\n{data}")
                    
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self._poll_queue)

    def _write_log(self, text):
        self.txt_log.insert(tk.END, text + "\n")
        self.txt_log.see(tk.END)

    # --- Thumbnail List UI Population ---

    def _populate_thumbnails(self):
        for idx, slide_meta in enumerate(self.slides_data):
            slide_idx = slide_meta['index']
            
            # Load and resize slide preview for thumbnail
            img_path = slide_meta['image_path']
            try:
                img = Image.open(img_path)
                img.thumbnail((120, 90), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(img)
                self.thumbnail_images_cache.append(photo)
                
                thumb_btn = tk.Button(
                    self.thumb_scroll_frame,
                    image=photo,
                    bg=AppStyle.BG_PANEL,
                    activebackground=AppStyle.ACCENT,
                    relief=tk.FLAT,
                    bd=1,
                    highlightbackground=AppStyle.BG_DARK,
                    command=lambda s_idx=slide_idx: self._on_select_slide(s_idx)
                )
                thumb_btn.pack(pady=5, padx=5)
                thumb_btn.bind("<MouseWheel>", self._on_thumb_scroll)

                lbl = tk.Label(self.thumb_scroll_frame, text=f"Slide {slide_idx}", font=AppStyle.FONT_MUTED, fg=AppStyle.TEXT_MUTED, bg=AppStyle.BG_PANEL)
                lbl.pack(pady=(0, 5))
                lbl.bind("<MouseWheel>", self._on_thumb_scroll)
            except Exception as e:
                print(f"Error creating thumbnail for slide {slide_idx}: {e}")

    def _on_select_slide(self, index):
        if not self.slides_data:
            return
        index = max(1, min(index, len(self.slides_data)))
        self.selected_slide_index = index
        self._write_log(f"Selected Slide {index}")
        
        # Redraw highlight borders on thumbnails
        # We can find thumbnail buttons in self.thumb_scroll_frame children
        btn_count = 0
        for child in self.thumb_scroll_frame.winfo_children():
            if isinstance(child, tk.Button):
                btn_count += 1
                if btn_count == index:
                    child.config(bd=2, relief=tk.SOLID, highlightcolor=AppStyle.ACCENT, bg=AppStyle.ACCENT)
                else:
                    child.config(bd=1, relief=tk.FLAT, bg=AppStyle.BG_PANEL)

        self._redraw_slide_canvas()
        self._update_slide_nav()

    def _on_prev_slide(self):
        if self.selected_slide_index is None:
            return
        self._on_select_slide(self.selected_slide_index - 1)

    def _on_next_slide(self):
        if self.selected_slide_index is None:
            return
        self._on_select_slide(self.selected_slide_index + 1)

    def _on_preview_scroll(self, event):
        """Scroll the mouse wheel over the slide preview to move between slides."""
        if self.selected_slide_index is None:
            return
        if event.delta > 0:
            self._on_prev_slide()
        elif event.delta < 0:
            self._on_next_slide()

    def _on_thumb_scroll(self, event):
        """Scroll the mouse wheel over the thumbnail list to scroll through it."""
        self.thumb_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _update_slide_nav(self):
        total = len(self.slides_data)
        current = self.selected_slide_index or 0
        if hasattr(self, "lbl_slide_nav"):
            self.lbl_slide_nav.config(text=f"Slide {current} / {total}")
        if hasattr(self, "btn_prev_slide"):
            self.btn_prev_slide.config(state=tk.NORMAL if current > 1 else tk.DISABLED)
        if hasattr(self, "btn_next_slide"):
            self.btn_next_slide.config(state=tk.NORMAL if current and current < total else tk.DISABLED)

    # --- Large Slide Canvas Drawing & Interactions ---

    def _redraw_slide_canvas(self):
        if self.selected_slide_index is None:
            return
            
        slide_meta = self.slides_data[self.selected_slide_index - 1]
        img_path = slide_meta['image_path']
        
        # Get canvas size
        self.preview_canvas.update()
        cw = self.preview_canvas.winfo_width()
        ch = self.preview_canvas.winfo_height()
        
        if cw < 100 or ch < 100:
            cw, ch = 720, 540 # Fallback
            
        try:
            # Resize image to fit canvas while preserving aspect ratio
            img = Image.open(img_path)
            img.thumbnail((cw - 10, ch - 10), Image.Resampling.LANCZOS)
            
            # Record current scaled dimensions
            self.preview_w, self.preview_h = img.size
            
            # Map points to canvas coordinates
            slide_w_points = slide_meta['slide_w_points']
            slide_h_points = slide_meta['slide_h_points']
            
            self.scale_x = self.preview_w / slide_w_points
            self.scale_y = self.preview_h / slide_h_points
            
            photo = ImageTk.PhotoImage(img)
            self.slide_images_cache[img_path] = photo # Prevent garbage collection
            
            self.preview_canvas.delete("all")
            
            # Calculate top-left offset to center the image on the canvas
            self.offset_x = (cw - self.preview_w) // 2
            self.offset_y = (ch - self.preview_h) // 2
            
            self.preview_canvas.create_image(
                self.offset_x, self.offset_y,
                image=photo, anchor="nw", tags="slide_image"
            )
            
            self._draw_shape_highlights()
            
        except Exception as e:
            print(f"Error drawing slide preview: {e}")
            self.preview_canvas.create_text(cw//2, ch//2, text=f"Error rendering slide preview:\n{e}", fill=AppStyle.DANGER, justify=tk.CENTER)

    def _draw_shape_highlights(self):
        if self.selected_slide_index is None:
            return
            
        slide_meta = self.slides_data[self.selected_slide_index - 1]
        shapes = slide_meta['shapes']
        
        self.preview_canvas.delete("shape_rect")
        self.preview_canvas.delete("region_rect")
        
        for shape in shapes:
            # Draw shapes bounding boxes scaled to canvas
            x1 = self.offset_x + shape['left'] * self.scale_x
            y1 = self.offset_y + shape['top'] * self.scale_y
            x2 = x1 + shape['width'] * self.scale_x
            y2 = y1 + shape['height'] * self.scale_y
            
            # Determine highlight border style
            is_selected = self._is_shape_selected(shape)
            is_hovered = (self.hovered_shape and self.hovered_shape['path'] == shape['path'])
            
            if is_selected:
                outline_color = AppStyle.SUCCESS
                border_width = 3
                dash_pattern = ()
            elif is_hovered:
                outline_color = AppStyle.ACCENT
                border_width = 2
                dash_pattern = ()
            else:
                # Dim placeholder borders so it doesn't look too cluttered
                outline_color = AppStyle.TEXT_MUTED
                border_width = 1
                dash_pattern = (4, 4)
                
            self.preview_canvas.create_rectangle(
                x1, y1, x2, y2,
                outline=outline_color,
                width=border_width,
                dash=dash_pattern,
                tags="shape_rect"
            )

        slide_w = slide_meta['slide_w_points']
        slide_h = slide_meta['slide_h_points']
        for region in self.profile.get("region_overlays", []):
            x1 = self.offset_x + region.get('rel_left', 0) * slide_w * self.scale_x
            y1 = self.offset_y + region.get('rel_top', 0) * slide_h * self.scale_y
            x2 = x1 + region.get('rel_width', 0) * slide_w * self.scale_x
            y2 = y1 + region.get('rel_height', 0) * slide_h * self.scale_y
            self.preview_canvas.create_rectangle(
                x1, y1, x2, y2,
                outline=AppStyle.SUCCESS,
                width=3,
                tags="region_rect"
            )

    def _is_shape_selected(self, shape_meta):
        result = Matcher.matches_profile_item(shape_meta, self.profile)
        return bool(result and result.get('matched'))

    def _on_canvas_mouse_move(self, event):
        if self.selected_slide_index is None or not hasattr(self, 'offset_x'):
            return
            
        slide_meta = self.slides_data[self.selected_slide_index - 1]
        shapes = slide_meta['shapes']
        
        # Translate canvas mouse coordinates to image pixels (adjusting for offsets)
        mx = event.x - self.offset_x
        my = event.y - self.offset_y
        
        # Translate to PowerPoint points
        pt_x = mx / self.scale_x if self.scale_x else 0
        pt_y = my / self.scale_y if self.scale_y else 0
        
        # Find Z-order topmost (smallest area) shape containing the coordinates
        hovered = None
        smallest_area = float('inf')
        
        for shape in shapes:
            x1 = shape['left']
            y1 = shape['top']
            x2 = x1 + shape['width']
            y2 = y1 + shape['height']
            
            if x1 <= pt_x <= x2 and y1 <= pt_y <= y2:
                area = shape['width'] * shape['height']
                if area < smallest_area:
                    smallest_area = area
                    hovered = shape
                    
        if hovered != self.hovered_shape:
            self.hovered_shape = hovered
            self._draw_shape_highlights()

    def _is_event_inside_preview(self, event):
        if not hasattr(self, 'offset_x') or not hasattr(self, 'preview_w'):
            return False
        return (
            self.offset_x <= event.x <= self.offset_x + self.preview_w and
            self.offset_y <= event.y <= self.offset_y + self.preview_h
        )

    def _canvas_to_slide_points(self, x, y):
        rel_x = min(max(x - self.offset_x, 0), self.preview_w)
        rel_y = min(max(y - self.offset_y, 0), self.preview_h)
        pt_x = rel_x / self.scale_x if self.scale_x else 0
        pt_y = rel_y / self.scale_y if self.scale_y else 0
        return pt_x, pt_y

    def _on_canvas_press(self, event):
        self.drag_start = None
        self.drag_moved = False
        if self.selected_slide_index is None or not self._is_event_inside_preview(event):
            return
        self.drag_start = (event.x, event.y)
        self.preview_canvas.delete("drag_rect")

    def _on_canvas_drag(self, event):
        if not self.drag_start:
            return
        sx, sy = self.drag_start
        if abs(event.x - sx) > 4 or abs(event.y - sy) > 4:
            self.drag_moved = True
        self.preview_canvas.delete("drag_rect")
        self.drag_rect_id = self.preview_canvas.create_rectangle(
            sx, sy, event.x, event.y,
            outline=AppStyle.DANGER,
            width=2,
            dash=(3, 2),
            tags="drag_rect"
        )

    def _on_canvas_release(self, event):
        if self.selected_slide_index is None:
            return

        if self.drag_start and self.drag_moved:
            sx, sy = self.drag_start
            self.preview_canvas.delete("drag_rect")
            self._add_region_to_profile(sx, sy, event.x, event.y)
        else:
            self._on_canvas_click(event)

        self.drag_start = None
        self.drag_moved = False
        self.drag_rect_id = None

    def _add_region_to_profile(self, x1, y1, x2, y2):
        if self.selected_slide_index is None:
            return

        slide_meta = self.slides_data[self.selected_slide_index - 1]
        slide_w = slide_meta['slide_w_points']
        slide_h = slide_meta['slide_h_points']

        left_canvas = min(max(min(x1, x2), self.offset_x), self.offset_x + self.preview_w)
        top_canvas = min(max(min(y1, y2), self.offset_y), self.offset_y + self.preview_h)
        right_canvas = min(max(max(x1, x2), self.offset_x), self.offset_x + self.preview_w)
        bottom_canvas = min(max(max(y1, y2), self.offset_y), self.offset_y + self.preview_h)

        if right_canvas - left_canvas < 8 or bottom_canvas - top_canvas < 8:
            self._write_log("Selected region is too small; drag a larger box around the logo or footer text.")
            return

        left_pt, top_pt = self._canvas_to_slide_points(left_canvas, top_canvas)
        right_pt, bottom_pt = self._canvas_to_slide_points(right_canvas, bottom_canvas)
        width_pt = max(0, right_pt - left_pt)
        height_pt = max(0, bottom_pt - top_pt)

        crop_hash = None
        crop_b64 = None
        try:
            img_path = slide_meta['image_path']
            with Image.open(img_path) as img:
                ratio_x = img.width / self.preview_w if self.preview_w else 1
                ratio_y = img.height / self.preview_h if self.preview_h else 1
                crop_box = (
                    int((left_canvas - self.offset_x) * ratio_x),
                    int((top_canvas - self.offset_y) * ratio_y),
                    int((right_canvas - self.offset_x) * ratio_x),
                    int((bottom_canvas - self.offset_y) * ratio_y),
                )
                crop = img.crop(crop_box)
                crop_hash = str(imagehash.phash(crop))
                # Save the actual pixels too (not just the hash) so processing can
                # search a whole slide for this logo/watermark wherever it appears,
                # instead of only ever re-checking the one trained position.
                buf = io.BytesIO()
                crop.convert("RGB").save(buf, format="PNG")
                crop_b64 = base64.b64encode(buf.getvalue()).decode("ascii")
        except Exception:
            pass

        region_index = len(self.profile.get("region_overlays", [])) + 1
        region = {
            "name": f"Region {region_index}",
            "rel_left": left_pt / slide_w if slide_w else 0,
            "rel_top": top_pt / slide_h if slide_h else 0,
            "rel_width": width_pt / slide_w if slide_w else 0,
            "rel_height": height_pt / slide_h if slide_h else 0,
            "hash": crop_hash,
            "template_image_b64": crop_b64,
            "fill_color": "FFFFFF",
        }
        self.profile.setdefault("region_overlays", []).append(region)
        self._write_log(f"Added removal region: {region['name']}")
        self._update_profile_tree()
        self._draw_shape_highlights()

    def _on_canvas_click(self, event):
        if self.selected_slide_index is None or not self.hovered_shape:
            return
            
        shape = self.hovered_shape
        match_result = Matcher.matches_profile_item(shape, self.profile)
        self._write_log(
            f"Clicked shape: {shape['name']} (Type: {shape['shape_type']}, IsImage: {shape['is_image']}, HasText: {shape['has_text']})"
        )
        if match_result and match_result.get('matched'):
            self._write_log(f"Existing confidence: {match_result.get('confidence', 0):.2%} | reasons: {', '.join(match_result.get('reasons', []))}")
        
        is_sel = self._is_shape_selected(shape)
        
        if is_sel:
            # Deselect / Remove from profile
            self._remove_shape_from_profile(shape)
        else:
            # Select / Add to profile
            self._add_shape_to_profile(shape)
            
        self._update_profile_tree()
        self._draw_shape_highlights()

    def _add_shape_to_profile(self, shape_meta):
        # 1. Text Objects
        if shape_meta.get('has_text') and shape_meta.get('text'):
            txt = shape_meta['text'].strip()
            normalized = txt.lower().replace('\n', ' ').replace('\r', ' ')
            normalized = ' '.join(normalized.split())
            target_entry = None
            for pat in self.profile["text_patterns"]:
                if isinstance(pat, dict):
                    pat_text = pat.get('text', '') or pat.get('normalized_text', '')
                    if pat_text.lower() == normalized:
                        target_entry = pat
                        break
            if target_entry is None:
                target_entry = {
                    "text": txt,
                    "normalized_text": normalized,
                    "font_size": shape_meta.get('font_size'),
                    "shape_type": shape_meta.get('shape_type'),
                    "left": shape_meta.get('left'),
                    "top": shape_meta.get('top'),
                    "width": shape_meta.get('width'),
                    "height": shape_meta.get('height'),
                    "position": shape_meta.get('position'),
                    "examples": []
                }
                self.profile["text_patterns"].append(target_entry)
            target_entry.setdefault('examples', []).append({
                "text": txt,
                "normalized_text": normalized,
                "font_size": shape_meta.get('font_size'),
                "shape_type": shape_meta.get('shape_type'),
                "left": shape_meta.get('left'),
                "top": shape_meta.get('top'),
                "width": shape_meta.get('width'),
                "height": shape_meta.get('height'),
                "position": shape_meta.get('position')
            })
            self._write_log(f"Added Text pattern: '{txt}'")
                
        # 2. Image Objects
        elif shape_meta.get('is_image'):
            im_hash = shape_meta.get('image_hash')
            if im_hash:
                target_entry = None
                for sig in self.profile["image_signatures"]:
                    if isinstance(sig, dict) and (sig.get('hash', '') == im_hash or sig.get('name') == 'Branding Image'):
                        target_entry = sig
                        break
                if target_entry is None:
                    image_features = {
                        'pHash': shape_meta.get('image_hash'),
                        'dHash': shape_meta.get('d_hash'),
                        'aHash': shape_meta.get('a_hash'),
                        'width': shape_meta.get('width'),
                        'height': shape_meta.get('height'),
                        'aspect_ratio': shape_meta.get('width', 1) / shape_meta.get('height', 1) if shape_meta.get('height') else 1.0,
                        'position': shape_meta.get('position'),
                        'shape_type': shape_meta.get('shape_type'),
                        'auto_shape_type': shape_meta.get('auto_shape_type')
                    }
                    target_entry = {
                        "name": "Branding Image",
                        "hash": im_hash,
                        "image_features": image_features,
                        "width": shape_meta.get('width'),
                        "height": shape_meta.get('height'),
                        "left": shape_meta.get('left'),
                        "top": shape_meta.get('top'),
                        "aspect_ratio": shape_meta.get('width', 1) / shape_meta.get('height', 1) if shape_meta.get('height') else 1.0,
                        "position": shape_meta.get('position'),
                        "shape_type": shape_meta.get('shape_type'),
                        "auto_shape_type": shape_meta.get('auto_shape_type'),
                        "examples": []
                    }
                    self.profile["image_signatures"].append(target_entry)
                target_entry.setdefault('examples', []).append({
                    "hash": im_hash,
                    "image_features": {
                        'pHash': shape_meta.get('image_hash'),
                        'dHash': shape_meta.get('d_hash'),
                        'aHash': shape_meta.get('a_hash'),
                        'width': shape_meta.get('width'),
                        'height': shape_meta.get('height'),
                        'aspect_ratio': shape_meta.get('width', 1) / shape_meta.get('height', 1) if shape_meta.get('height') else 1.0,
                        'position': shape_meta.get('position'),
                        'shape_type': shape_meta.get('shape_type'),
                        'auto_shape_type': shape_meta.get('auto_shape_type')
                    },
                    "width": shape_meta.get('width'),
                    "height": shape_meta.get('height'),
                    "left": shape_meta.get('left'),
                    "top": shape_meta.get('top'),
                    "aspect_ratio": shape_meta.get('width', 1) / shape_meta.get('height', 1) if shape_meta.get('height') else 1.0,
                    "position": shape_meta.get('position'),
                    "shape_type": shape_meta.get('shape_type'),
                    "auto_shape_type": shape_meta.get('auto_shape_type')
                })
                self._write_log(f"Added Image Signature (pHash): {im_hash}")
            else:
                self._write_log("Could not compute image hash for this shape.")
                
        # 3. Shapes
        else:
            target_entry = None
            for shp in self.profile["shape_patterns"]:
                if isinstance(shp, dict) and shp.get('shape_type') == shape_meta.get('shape_type') and shp.get('auto_shape_type') == shape_meta.get('auto_shape_type'):
                    target_entry = shp
                    break
            if target_entry is None:
                target_entry = {
                    "shape_type": shape_meta.get('shape_type'),
                    "auto_shape_type": shape_meta.get('auto_shape_type'),
                    "left": shape_meta.get('left'),
                    "top": shape_meta.get('top'),
                    "width": shape_meta.get('width'),
                    "height": shape_meta.get('height'),
                    "position": shape_meta.get('position'),
                    "examples": []
                }
                self.profile["shape_patterns"].append(target_entry)
            target_entry.setdefault('examples', []).append({
                "shape_type": shape_meta.get('shape_type'),
                "auto_shape_type": shape_meta.get('auto_shape_type'),
                "left": shape_meta.get('left'),
                "top": shape_meta.get('top'),
                "width": shape_meta.get('width'),
                "height": shape_meta.get('height'),
                "position": shape_meta.get('position')
            })
            self._write_log(f"Added Shape template (Type: {shape_meta.get('shape_type')})")

    def _remove_shape_from_profile(self, shape_meta):
        # 1. Text check and removal
        if shape_meta.get('has_text') and shape_meta.get('text'):
            txt = shape_meta['text'].strip()
            for pat in self.profile["text_patterns"]:
                pat_text = pat if isinstance(pat, str) else pat.get('text', '')
                if pat_text.lower() == txt.lower():
                    self.profile["text_patterns"].remove(pat)
                    self._write_log(f"Removed Text pattern: '{txt}'")
                    break
                    
        # 2. Image check and removal
        elif shape_meta.get('is_image') and shape_meta.get('image_hash'):
            im_hash = shape_meta['image_hash']
            for sig in self.profile["image_signatures"]:
                pat_hash = sig.get('hash', '') if isinstance(sig, dict) else sig
                if pat_hash == im_hash:
                    self.profile["image_signatures"].remove(sig)
                    self._write_log(f"Removed Image Signature: {im_hash}")
                    break
                    
        # 3. Shape check and removal
        else:
            for shp in self.profile["shape_patterns"]:
                if (shp.get('shape_type') == shape_meta.get('shape_type') and
                    shp.get('auto_shape_type') == shape_meta.get('auto_shape_type') and
                    abs(shp.get('width', 0) - shape_meta.get('width', 0)) < 1.0 and
                    abs(shp.get('height', 0) - shape_meta.get('height', 0)) < 1.0):
                    self.profile["shape_patterns"].remove(shp)
                    self._write_log(f"Removed Shape template (Type: {shape_meta.get('shape_type')})")
                    break

def main():
    if not _require_display():
        print("This app requires a graphical desktop environment. Start it from a machine with a display server or on Windows with PowerPoint installed.")
        return 1

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        print(f"Unable to start the GUI: {exc}")
        return 1

    app = PPTBrandingRemoverApp(root)

    # Run loop
    try:
        root.mainloop()
    finally:
        # Clean up temp directories created by processor
        try:
            import shutil
            shutil.rmtree(app.processor._temp_dir, ignore_errors=True)
        except Exception:
            pass

    return 0

if __name__ == "__main__":
    raise SystemExit(main())
