import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
import re
import sys

# openpyxl is only required for the legacy Excel import fallback.
# Keep the app runnable even when it is not installed.
try:
    import openpyxl
except ImportError:
    openpyxl = None

# The macOS system Python 3.9 here ships Tk 8.5.9, which hangs while drawing
# a window on the current macOS. Fail fast with a clear message instead.
if tk.TkVersion < 8.6:
    raise SystemExit(
        f"CGPA Calculator V3.0 needs Tk 8.6+ (found Tk {tk.TkVersion}).\n"
        "On this Mac, use 'Double-Click to Run.command' or run:\n"
        "  ~/.local/bin/python3.15 cgpa_app.py"
    )

# Font definition
FONT_FAMILY = "Helvetica Neue"

# Grade conversion scale
GRADE_SCALE = {
    "A+": 5.0, "A": 5.0, "A-": 4.5,
    "B+": 4.0, "B": 3.5, "B-": 3.0,
    "C+": 2.5, "C": 2.0, "D+": 1.5,
    "D": 1.0, "F": 0.0, "IP": None   # IP = In Progress (not yet graded)
}

# Grades shown in the dropdown (personalization: hides lower grades)
VISIBLE_GRADES = ["A+", "A", "A-", "B+", "B", "B-", "IP"]

# Course type display order (left to right in table)
COURSE_TYPE_ORDER = {"Coding": 0, "Math": 1, "CC": 2, "BDE": 3}

# Color theme mapping (High legibility, soft modern pastels)
TYPE_COLORS = {
    "Coding": {"bg": "#EEF2FF", "fg": "#312E81"},  # Muted Indigo
    "Math": {"bg": "#F0FDFA", "fg": "#115E59"},    # Muted Teal
    "CC": {"bg": "#FFFBEB", "fg": "#78350F"},      # Muted Amber
    "BDE": {"bg": "#FFF1F2", "fg": "#9F1239"},     # Muted Rose
}

# Four course classifications:
#   MH*            -> Math
#   SC*            -> Coding
#   CC* / ML*      -> Common Core (CC)
#   everything else -> BDE (Broadening & Deepening Electives)
def get_course_type(code):
    code_str = str(code).upper().strip()
    if code_str.startswith("SC"):
        return "Coding"
    elif code_str.startswith("MH"):
        return "Math"
    elif code_str.startswith("CC") or code_str.startswith("ML"):
        return "CC"
    return "BDE"

def get_next_semester_name(existing_names):
    """Predicts and formats the next semester based on standard patterns."""
    if not existing_names:
        return "AY2025, Semester 1"
        
    last_name = str(existing_names[-1]).strip()
    
    # Format: "Academic Year 2025, Semester 1" or "Academic Year 2025, Semester 2"
    match_academic = re.search(r"Academic\s*Year\s*(\d{4}),?\s*Semester\s*(\d+)", last_name, re.IGNORECASE)
    if match_academic:
        ay = int(match_academic.group(1))
        sem = int(match_academic.group(2))
        if sem == 1:
            return f"Academic Year {ay}, Semester 2"
        else:
            return f"Academic Year {ay+1}, Semester 1"

    # Format: "AY2025, Semester 1" or "AY2025, Semester 2"
    match = re.search(r"AY\s*(\d{4}),\s*Semester\s*(\d+)", last_name, re.IGNORECASE)
    if match:
        ay = int(match.group(1))
        sem = int(match.group(2))
        if sem == 1:
            return f"AY{ay}, Semester 2"
        else:
            return f"AY{ay+1}, Semester 1"
            
    # Format: "Semester 1" or "Semester 2"
    match_num = re.search(r"Semester\s*(\d+)", last_name, re.IGNORECASE)
    if match_num:
        num = int(match_num.group(1))
        return f"Semester {num+1}"
        
    # Format: "Sem 1" or "Sem 2"
    match_sem = re.search(r"Sem\s*(\d+)", last_name, re.IGNORECASE)
    if match_sem:
        num = int(match_sem.group(1))
        return f"Sem {num+1}"
        
    # Fallback: if name ends in numbers, increment it
    match_end_num = re.search(r"(\d+)$", last_name)
    if match_end_num:
        num_str = match_end_num.group(1)
        num = int(num_str)
        prefix = last_name[:-len(num_str)]
        return f"{prefix}{num+1}"
        
    # Default fallback
    return f"{last_name} (Next)"

def shorten_sem_name(name):
    """Shortens academic semester names for graph X-axis formatting."""
    name = str(name).strip()

    # Format: "Academic Year 2025, Semester 1" -> "AY25 S1"
    match_academic = re.search(r"Academic\s*Year\s*(\d{4}),?\s*Semester\s*(\d+)", name, re.IGNORECASE)
    if match_academic:
        return f"AY{int(match_academic.group(1)) % 100:02d} S{match_academic.group(2)}"

    # Format: "AY2025, Semester 1" -> "AY25 S1"
    match = re.search(r"AY\s*(\d{4}),\s*Semester\s*(\d+)", name, re.IGNORECASE)
    if match:
        return f"AY{int(match.group(1)) % 100:02d} S{match.group(2)}"

    # Format: "Semester 1" -> "Sem 1"
    match2 = re.search(r"Semester\s*(\d+)", name, re.IGNORECASE)
    if match2:
        return f"Sem {match2.group(1)}"

    # Format: "Sem 1" -> "S1"
    match3 = re.search(r"Sem\s*(\d+)", name, re.IGNORECASE)
    if match3:
        return f"S{match3.group(1)}"

    return name[:10]


class FlatButton(tk.Label):
    """A custom Tkinter label-based button that works perfectly across platforms (including macOS) 
    supporting custom background colors, foreground colors, and hover effects."""
    def __init__(self, master, text, bg, fg, command, font=(FONT_FAMILY, 12, "bold"), padx=12, pady=6, width=None):
        super().__init__(master, text=text, font=font, bg=bg, fg=fg, relief="flat", bd=0, padx=padx, pady=pady, cursor="hand2", width=width)
        self.command = command
        self.bg = bg
        self.fg = fg
        
        self.bind("<Enter>", self.on_enter)
        self.bind("<Leave>", self.on_leave)
        self.bind("<Button-1>", self.on_click)
        
    def on_enter(self, event):
        self.config(bg=self.darken_color(self.bg))
        
    def on_leave(self, event):
        self.config(bg=self.bg)
        
    def on_click(self, event):
        self.command()
        
    def darken_color(self, hex_color):
        try:
            hex_color = hex_color.lstrip('#')
            rgb = [int(hex_color[i:i+2], 16) for i in (0, 2, 4)]
            darkened = [max(0, int(c * 0.85)) for c in rgb]
            return "#" + "".join(f"{x:02x}" for x in darkened)
        except Exception:
            return hex_color


class CGPACalculatorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        
        self.title("CGPA Calculator & Academic Tracker (V3.0)")
        self.geometry("1200x740")
        self.minsize(1200, 720)
        # Open maximized (fills the screen's usable area on macOS).
        self.state("zoomed")

        # Force window to the front on launch (macOS fix)
        self.lift()
        self.focus_force()
        self.attributes('-topmost', True)
        self.after_idle(self.attributes, '-topmost', False)
        self.configure(bg="#F8FAFC") # Soft modern background
        
        # Resolve path relative to script directory so it runs correctly from anywhere
        self.script_dir = os.path.dirname(os.path.abspath(__file__))
        self.data_file = os.path.join(self.script_dir, "cgpa_data.json")
        self.semesters = []
        self.active_semester_idx = 0
        self.edit_mode = False
        self.semesters_backup = [] # For discard option
        self.is_loading = False    # Initialize loading lock flag
        
        # Load initial data
        self.load_data()
        
        # Build UI layout
        self.create_layout()
        
        # Render widgets with loading lock enabled to prevent initial sync conflicts
        self.is_loading = True
        self.render_tab_bar()
        self.render_active_table()
        self.is_loading = False
        
        self.recalculate()
        
    def load_data(self):
        """Loads data from JSON file with migration. Falls back to Excel."""
        if os.path.exists(self.data_file):
            try:
                with open(self.data_file, "r") as f:
                    data = json.load(f)
                    
                    # Migration: check if old JSON format
                    if "semester_1" in data and "semester_2" in data:
                        self.semesters = [
                            {"name": "AY2025, Semester 1", "courses": data["semester_1"]},
                            {"name": "AY2025, Semester 2", "courses": data["semester_2"]}
                        ]
                        self.save_data() # Save in new format
                    else:
                        self.semesters = data.get("semesters", [])
                    return
            except Exception as e:
                messagebox.showerror("Error", f"Could not read JSON data: {e}\nFalling back to Excel import.")
        
        # Fallback to Excel import if JSON is missing
        excel_path = os.path.join(self.script_dir, "CGPA Calculator.xlsx")
        if os.path.exists(excel_path):
            if openpyxl is None:
                messagebox.showwarning(
                    "Excel import unavailable",
                    "openpyxl is not installed, so the Excel file could not be imported.\n"
                    f"Install it with:  {sys.executable} -m pip install openpyxl",
                )
                self.load_defaults()
                return
            try:
                wb = openpyxl.load_workbook(excel_path, data_only=True)
                ws = wb.active
                
                # Helper to import a semester from a column range dynamically
                def import_semester(start_row, code_col, name_col, au_col, grade_col, fgo_col):
                    courses = []
                    r = start_row
                    while True:
                        code = ws.cell(row=r, column=code_col).value
                        if not code:
                            break  # Stop at first empty code row
                        name = ws.cell(row=r, column=name_col).value
                        au = ws.cell(row=r, column=au_col).value
                        grade = ws.cell(row=r, column=grade_col).value
                        fgo_val = ws.cell(row=r, column=fgo_col).value
                        is_fgo = str(fgo_val).strip().lower() == "yes"
                        courses.append({
                            "code": str(code), "name": str(name or ""), "au": int(au or 0),
                            "grade": str(grade or "").strip(), "fgo": is_fgo
                        })
                        r += 1
                    return courses

                # Import Sem 1 (starts at A5)
                sem1_courses = import_semester(5, 1, 2, 3, 4, 5)

                # Import Sem 2 (starts at I5)
                sem2_courses = import_semester(5, 9, 10, 11, 12, 13)
                
                self.semesters = [
                    {"name": "AY2025, Semester 1", "courses": sem1_courses},
                    {"name": "AY2025, Semester 2", "courses": sem2_courses}
                ]
                self.save_data()
            except Exception as e:
                messagebox.showerror("Error", f"Failed to import data from Excel: {e}")
                self.load_defaults()
        else:
            self.load_defaults()

    def load_defaults(self):
        # Clean start: one empty semester, no sample data
        self.semesters = [
            {"name": "AY2025, Semester 1", "courses": []}
        ]
        self.save_data()

    def save_data(self):
        try:
            # Sync UI changes to model if currently in Edit Mode
            if self.edit_mode:
                self.sync_active_from_ui()
            
            with open(self.data_file, "w") as f:
                json.dump({"semesters": self.semesters}, f, indent=4)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save data: {e}")

    def create_layout(self):
        # 1. Slate Header Bar
        self.header_frame = tk.Frame(self, bg="#0F172A", height=65)
        self.header_frame.pack(fill="x", side="top")
        self.header_frame.pack_propagate(False)
        
        title_lbl = tk.Label(self.header_frame, text="CGPA Calculator & Academic Dashboard", font=(FONT_FAMILY, 19, "bold"), fg="#FFFFFF", bg="#0F172A")
        title_lbl.pack(pady=18, padx=25, side="left")
        
        # Mode buttons (Using FlatButton for cross-platform visual consistency)
        self.edit_btn = FlatButton(self.header_frame, text="✏️ Edit Mode", bg="#3B82F6", fg="#FFFFFF", font=(FONT_FAMILY, 12, "bold"), command=self.toggle_edit_mode)
        self.edit_btn.pack(pady=15, padx=25, side="right")
        
        self.save_btn = FlatButton(self.header_frame, text="💾 Save & View", bg="#10B981", fg="#FFFFFF", font=(FONT_FAMILY, 12, "bold"), command=self.save_and_view)
        self.discard_btn = FlatButton(self.header_frame, text="❌ Discard", bg="#EF4444", fg="#FFFFFF", font=(FONT_FAMILY, 12, "bold"), command=self.discard_changes)

        # Header Status (left of buttons)
        self.mode_lbl = tk.Label(self.header_frame, text="Mode: View Only", font=(FONT_FAMILY, 13, "bold"), fg="#94A3B8", bg="#0F172A")
        self.mode_lbl.pack(pady=20, padx=(0, 15), side="right")

        # 2. Tabs Frame (scrollable canvas so many tabs don't overflow)
        self.tabs_container = tk.Frame(self, bg="#F8FAFC")
        self.tabs_container.pack(fill="x", padx=25, pady=(15, 0))

        # Row holds tab buttons and action buttons side by side
        self.tabs_row = tk.Frame(self.tabs_container, bg="#F8FAFC")
        self.tabs_row.pack(fill="x")

        # Scrollable canvas for semester tab buttons (height=1 so row height
        # is driven by the action buttons; canvas expands to fill via pack)
        self.tabs_canvas = tk.Canvas(self.tabs_row, bg="#F8FAFC", height=1, highlightthickness=0)
        self.tabs_canvas.pack(side="left", fill="both", expand=True)

        # Horizontal scrollbar (appears below the row only when tabs overflow)
        self.tabs_scroll = tk.Scrollbar(self.tabs_container, orient="horizontal", command=self.tabs_canvas.xview)
        self.tabs_canvas.configure(xscrollcommand=self.tabs_scroll.set)

        # Inner frame inside canvas — natural height, buttons align with actions naturally
        self.tabs_inner = tk.Frame(self.tabs_canvas, bg="#F8FAFC")
        self.tabs_window = self.tabs_canvas.create_window((0, 0), window=self.tabs_inner, anchor="nw")
        self.tabs_inner.bind("<Configure>", self._on_tabs_inner_configure)
        self.tabs_canvas.bind("<MouseWheel>", self._on_tabs_mousewheel)

        # Action buttons frame (always visible, determines row height naturally)
        self.tabs_actions = tk.Frame(self.tabs_row, bg="#F8FAFC")
        self.tabs_actions.pack(side="right")
        
        # 3. Main Split Content Frame (holds table on left, linegraph on right)
        self.main_content_frame = tk.Frame(self, bg="#F8FAFC")
        self.main_content_frame.pack(fill="both", expand=True, padx=25, pady=15)
        
        # Grid splits: Table takes Column 0 (natural width), Spacer is Column 1, Linegraph takes Column 2 (takes remaining space)
        self.main_content_frame.columnconfigure(0, weight=1)
        self.main_content_frame.columnconfigure(1, minsize=24)
        self.main_content_frame.columnconfigure(2, weight=0, minsize=360)
        self.main_content_frame.rowconfigure(0, weight=1)
        
        # Left Panel Wrapper: static flat table (aligned nw so it doesn't stretch and occupies only necessary space)
        self.table_wrapper = tk.Frame(self.main_content_frame, bg="#E2E8F0", bd=1, relief="flat")
        self.table_wrapper.grid(row=0, column=0, sticky="nsew")
        
        # Right Panel Wrapper: Semester GPA Linegraph Card
        self.graph_wrapper = tk.Frame(self.main_content_frame, bg="#FFFFFF", bd=1, relief="solid", highlightbackground="#E2E8F0")
        self.graph_wrapper.grid(row=0, column=2, sticky="nsew")
        
        # Setup Graph Widgets inside wrapper
        graph_lbl = tk.Label(self.graph_wrapper, text="Semester GPA Trend Analysis", font=(FONT_FAMILY, 13, "bold"), fg="#334155", bg="#FFFFFF")
        graph_lbl.pack(anchor="w", padx=15, pady=(15, 2))
        
        # Filter select frame
        filter_frame = tk.Frame(self.graph_wrapper, bg="#FFFFFF")
        filter_frame.pack(fill="x", padx=15, pady=2)
        tk.Label(filter_frame, text="Filter: ", font=(FONT_FAMILY, 11, "bold"), bg="#FFFFFF", fg="#64748B").pack(side="left")
        
        self.filter_var = tk.StringVar(value="Overall SGPA")
        self.filter_cb = ttk.Combobox(filter_frame, textvariable=self.filter_var, values=["Overall SGPA", "Coding Courses", "Math Courses", "Core Courses (Coding+Math)"], font=(FONT_FAMILY, 11), width=24, state="readonly")
        self.filter_cb.pack(side="left", padx=5)
        self.filter_cb.bind("<<ComboboxSelected>>", self.draw_graph)
        
        # Canvas for Graph Drawing (dynamic drawing bound to <Configure> resize event)
        self.graph_canvas = tk.Canvas(self.graph_wrapper, bg="#FFFFFF", highlightthickness=0, width=260, height=260)
        self.graph_canvas.pack(fill="both", expand=True, padx=15, pady=(5, 15))
        self.graph_canvas.bind("<Configure>", self.draw_graph)

        # 4. Bottom Metrics Panel
        self.bottom_panel = tk.Frame(self, bg="#F8FAFC")
        self.bottom_panel.pack(fill="x", side="bottom", padx=25, pady=(0, 20))
        
        # Left Bottom Card (FGO)
        self.fgo_card = tk.Frame(self.bottom_panel, bg="#FFFFFF", bd=1, relief="solid", highlightbackground="#E2E8F0")
        self.fgo_card.pack(side="left", fill="both", expand=True, padx=(0, 15))
        fgo_lbl = tk.Label(self.fgo_card, text="FGO Tracking Summary", font=(FONT_FAMILY, 13, "bold"), fg="#334155", bg="#FFFFFF")
        fgo_lbl.pack(anchor="w", padx=15, pady=(10, 5))
        self.fgo_content = tk.Frame(self.fgo_card, bg="#FFFFFF")
        self.fgo_content.pack(fill="both", expand=True, padx=15, pady=5)
        
        # Right Bottom Card (GPAs)
        self.gpa_card = tk.Frame(self.bottom_panel, bg="#FFFFFF", bd=1, relief="solid", highlightbackground="#E2E8F0")
        self.gpa_card.pack(side="right", fill="both", expand=True)
        gpa_lbl = tk.Label(self.gpa_card, text="GPA & CGPA Calculations", font=(FONT_FAMILY, 13, "bold"), fg="#334155", bg="#FFFFFF")
        gpa_lbl.pack(anchor="w", padx=15, pady=(10, 5))
        self.gpa_content = tk.Frame(self.gpa_card, bg="#FFFFFF")
        self.gpa_content.pack(fill="both", expand=True, padx=15, pady=5)

    def _on_tabs_inner_configure(self, event):
        """Update scrollregion and show/hide the horizontal scrollbar when tabs overflow."""
        self.tabs_canvas.configure(scrollregion=self.tabs_canvas.bbox("all"))
        inner_width = self.tabs_inner.winfo_reqwidth()
        canvas_width = self.tabs_canvas.winfo_width()
        if inner_width > canvas_width + 5:
            self.tabs_scroll.pack(side="bottom", fill="x")
        else:
            self.tabs_scroll.pack_forget()

    def _on_tabs_mousewheel(self, event):
        """Horizontal scroll via mousewheel on the tab canvas (macOS)."""
        if self.tabs_scroll.winfo_ismapped():
            self.tabs_canvas.xview_scroll(int(-1 * (event.delta / 120)), "units")

    def render_tab_bar(self):
        """Renders tab buttons using modern flat labels for visual consistency."""
        # Clear tab buttons from scrollable inner frame
        for w in self.tabs_inner.winfo_children():
            w.destroy()
        # Clear action buttons
        for w in self.tabs_actions.winfo_children():
            w.destroy()

        for i, sem in enumerate(self.semesters):
            is_active = (i == self.active_semester_idx)
            bg_col = "#1E293B" if is_active else "#E2E8F0"
            fg_col = "#FFFFFF" if is_active else "#0F172A" # High contrast dark text for inactive

            btn = FlatButton(self.tabs_inner, text=sem["name"], bg=bg_col, fg=fg_col, font=(FONT_FAMILY, 12, "bold" if is_active else "normal"), command=lambda idx=i: self.switch_semester(idx))
            btn.pack(side="left", padx=2)

        # Action buttons (always visible, outside scrollable area)
        add_sem_btn = FlatButton(self.tabs_actions, text="➕ Add Semester", bg="#10B981", fg="#FFFFFF", font=(FONT_FAMILY, 12, "bold"), command=self.add_semester)
        add_sem_btn.pack(side="left", padx=(0, 6))

        # Delete Active Semester Button (Edit Mode only, when more than one semester exists)
        if self.edit_mode and len(self.semesters) > 1:
            del_sem_btn = FlatButton(self.tabs_actions, text="🗑️ Delete Semester", bg="#EF4444", fg="#FFFFFF", font=(FONT_FAMILY, 11, "bold"), command=self.delete_semester)
            del_sem_btn.pack(side="left")

    def toggle_edit_mode(self):
        """Transitions into Edit Mode with backup for discard capability."""
        # Deep copy current semesters state to support discard action
        self.semesters_backup = json.loads(json.dumps(self.semesters))
        
        self.edit_mode = True
        self.mode_lbl.config(text="Mode: Editing", fg="#F59E0B")
        
        # Swap header buttons
        self.edit_btn.pack_forget()
        self.save_btn.pack(pady=15, padx=(10, 25), side="right")
        self.discard_btn.pack(pady=15, padx=5, side="right")
        
        # Hide the linegraph card and make the table take up the full space
        self.graph_wrapper.grid_forget()
        self.main_content_frame.columnconfigure(0, weight=1)
        self.main_content_frame.columnconfigure(1, minsize=0)
        self.main_content_frame.columnconfigure(2, weight=0, minsize=0)
        self.table_wrapper.grid(row=0, column=0, sticky="nsew")
        
        self.render_tab_bar()
        self.render_active_table()
        self.recalculate()

    def save_and_view(self):
        """Saves current state and returns to View Mode."""
        self.sync_active_from_ui()
        self.edit_mode = False
        self.mode_lbl.config(text="Mode: View Only", fg="#94A3B8")
        
        # Swap header buttons back
        self.save_btn.pack_forget()
        self.discard_btn.pack_forget()
        self.edit_btn.pack(pady=15, padx=25, side="right")
        
        # Restore the linegraph card and compact table layout
        self.main_content_frame.columnconfigure(0, weight=1)
        self.main_content_frame.columnconfigure(1, minsize=24)
        self.main_content_frame.columnconfigure(2, weight=0, minsize=360)
        self.table_wrapper.grid(row=0, column=0, sticky="nsew")
        self.graph_wrapper.grid(row=0, column=2, sticky="nsew")
        
        self.save_data()
        self.render_tab_bar()
        self.render_active_table()
        self.recalculate()

    def discard_changes(self):
        """Discards active session changes, reloads from backup, and exits edit mode."""
        # Restore state from deep copy
        self.semesters = json.loads(json.dumps(self.semesters_backup))
        self.edit_mode = False
        self.mode_lbl.config(text="Mode: View Only", fg="#94A3B8")

        # Swap header buttons back
        self.save_btn.pack_forget()
        self.discard_btn.pack_forget()
        self.edit_btn.pack(pady=15, padx=25, side="right")

        # Restore the linegraph card and compact table layout
        self.main_content_frame.columnconfigure(0, weight=1)
        self.main_content_frame.columnconfigure(1, minsize=24)
        self.main_content_frame.columnconfigure(2, weight=0, minsize=360)
        self.table_wrapper.grid(row=0, column=0, sticky="nsew")
        self.graph_wrapper.grid(row=0, column=2, sticky="nsew")

        self.render_tab_bar()
        self.render_active_table()
        self.recalculate()

    def switch_semester(self, idx):
        if self.edit_mode:
            self.sync_active_from_ui()
        self.active_semester_idx = idx
        self.render_tab_bar()
        self.render_active_table()
        self.recalculate()

    def add_semester(self):
        """Predicts and appends the next semester name automatically."""
        existing_names = [sem["name"] for sem in self.semesters]
        next_name = get_next_semester_name(existing_names)
        
        if self.edit_mode:
            self.sync_active_from_ui()
            
        self.is_loading = True
        self.semesters.append({"name": next_name, "courses": []})
        self.active_semester_idx = len(self.semesters) - 1
        
        self.render_tab_bar()
        self.render_active_table()
        self.is_loading = False
        
        self.recalculate()
        self.save_data()

    def delete_semester(self):
        if len(self.semesters) <= 1:
            return
            
        self.is_loading = True
        self.semesters.pop(self.active_semester_idx)
        self.active_semester_idx = max(0, self.active_semester_idx - 1)
        
        self.render_tab_bar()
        self.render_active_table()
        self.is_loading = False
        
        self.recalculate()
        self.save_data()

    def render_active_table(self):
        """Renders grid-aligned static spreadsheet table (no vertical scrollbars)."""
        self.is_loading = True
        try:
            for w in self.table_wrapper.winfo_children():
                w.destroy()
                
            self.active_rows = []
            
            if len(self.semesters) == 0:
                lbl = tk.Label(self.table_wrapper, text="No semesters found. Click 'Add Semester' to get started.", font=(FONT_FAMILY, 13), bg="#FFFFFF", fg="#64748B")
                lbl.pack(pady=50)
                return
                
            courses = self.semesters[self.active_semester_idx]["courses"]

            # Sort by type: Coding → Math → CC → BDE
            courses = sorted(courses, key=lambda c: COURSE_TYPE_ORDER.get(get_course_type(c["code"]), 99))

            # Grid line background (1px border simulation) - static packed directly
            self.rows_container = tk.Frame(self.table_wrapper, bg="#E2E8F0")
            self.rows_container.pack(fill="both", expand=True)
            
            # Grid Columns layout weights
            self.rows_container.columnconfigure(1, weight=1) # Course Name stretches
            
            # Grid columns sizing definitions
            headers = ["Course Code", "Course Name", "AU", "Grade", "FGO?", "Grade Point", "Weighted Points"]
            if self.edit_mode:
                headers.append("")
                
            col_widths = [10, 26, 5, 7, 7, 10, 12]
            if self.edit_mode:
                col_widths.append(4)
                
            # Draw Headers (Row 0, slightly taller in Edit Mode)
            for col_idx, (h, w) in enumerate(zip(headers, col_widths)):
                align = "w" if col_idx == 1 else "center"
                pad_left = 12 if col_idx == 1 else 0
                lbl = tk.Label(self.rows_container, text=h, font=(FONT_FAMILY, 12, "bold"), bg="#F1F5F9", fg="#334155", width=w, padx=pad_left, pady=12 if self.edit_mode else 10, anchor=align)
                lbl.grid(row=0, column=col_idx, sticky="nsew", padx=1, pady=1)
                
            # Draw Course Rows
            if len(courses) == 0:
                empty_lbl = tk.Label(self.rows_container, text="No courses listed in this semester. Click 'Edit Mode' to add new courses.", font=(FONT_FAMILY, 12, "italic"), bg="#FFFFFF", fg="#94A3B8")
                empty_lbl.grid(row=1, column=0, columnspan=len(headers), sticky="nsew", padx=1, pady=1)
                self.rows_container.rowconfigure(1, minsize=80)
            else:
                for row_idx, course in enumerate(courses):
                    self.render_grid_row(row_idx + 1, course)
                    self.rows_container.rowconfigure(row_idx + 1, minsize=44 if self.edit_mode else 38)
                    
            # Draw "Add Course" Row (only in Edit Mode)
            if self.edit_mode:
                add_row_num = len(courses) + 1
                action_frame = tk.Frame(self.rows_container, bg="#FFFFFF")
                action_frame.grid(row=add_row_num, column=0, columnspan=len(headers), sticky="nsew", padx=1, pady=1)
                self.rows_container.rowconfigure(add_row_num, minsize=45)
                
                add_course_btn = FlatButton(action_frame, text="➕ Add Course", bg="#3B82F6", fg="#FFFFFF", font=(FONT_FAMILY, 11, "bold"), command=self.add_course_row)
                add_course_btn.pack(side="left", padx=10, pady=5)
        finally:
            self.is_loading = False

    def render_grid_row(self, grid_row_num, course):
        # Set colors by type
        c_type = get_course_type(course["code"])
        colors = TYPE_COLORS[c_type]
        bg_col = colors["bg"]
        fg_col = colors["fg"]
        
        # Variables linked to inputs
        code_var = tk.StringVar(value=course["code"])
        name_var = tk.StringVar(value=course["name"])
        au_var = tk.StringVar(value=str(course["au"]))
        grade_var = tk.StringVar(value=course["grade"])
        fgo_var = tk.BooleanVar(value=course["fgo"])
        
        if self.edit_mode:
            # ====== EDIT MODE CELLS (High visibility, larger inputs with clean thin gray borders and generous paddings) ======
            # 1. Code
            code_ent = tk.Entry(self.rows_container, textvariable=code_var, width=10, font=(FONT_FAMILY, 13, "bold"), justify="center", bg="#FFFFFF", fg="#0F172A", relief="solid", bd=1)
            code_ent.grid(row=grid_row_num, column=0, sticky="nsew", padx=2, pady=2, ipady=4)
            
            # 2. Name
            name_ent = tk.Entry(self.rows_container, textvariable=name_var, width=26, font=(FONT_FAMILY, 13), bg="#FFFFFF", fg="#0F172A", relief="solid", bd=1)
            name_ent.grid(row=grid_row_num, column=1, sticky="nsew", padx=2, pady=2, ipady=4)
            
            # 3. AU
            au_ent = tk.Entry(self.rows_container, textvariable=au_var, width=5, font=(FONT_FAMILY, 13), justify="center", bg="#FFFFFF", fg="#0F172A", relief="solid", bd=1)
            au_ent.grid(row=grid_row_num, column=2, sticky="nsew", padx=2, pady=2, ipady=4)
            
            # 4. Grade (ttk combobox — only shows B- and above + IP)
            grade_cb = ttk.Combobox(self.rows_container, textvariable=grade_var, values=VISIBLE_GRADES, font=(FONT_FAMILY, 13), width=7, justify="center", state="readonly")
            grade_cb.grid(row=grid_row_num, column=3, sticky="nsew", padx=2, pady=2)
            
            # 5. FGO Checkbutton (placed in a white frame for grid line consistency)
            fgo_cell_frame = tk.Frame(self.rows_container, bg="#FFFFFF")
            fgo_cell_frame.grid(row=grid_row_num, column=4, sticky="nsew", padx=1, pady=1)
            
            fgo_chb = tk.Checkbutton(fgo_cell_frame, variable=fgo_var, bg="#FFFFFF", activebackground="#FFFFFF", bd=0, command=self.recalculate)
            fgo_chb.pack(expand=True)
            
            # 6. GP Label (Calculated)
            gp_lbl = tk.Label(self.rows_container, text="-", font=(FONT_FAMILY, 13, "bold"), bg=bg_col, fg="#0F172A", width=10, anchor="center")
            gp_lbl.grid(row=grid_row_num, column=5, sticky="nsew", padx=1, pady=1)
            
            # 7. WP Label (Calculated)
            wp_lbl = tk.Label(self.rows_container, text="-", font=(FONT_FAMILY, 13, "bold"), bg=bg_col, fg="#0F172A", width=12, anchor="center")
            wp_lbl.grid(row=grid_row_num, column=6, sticky="nsew", padx=1, pady=1)
            
            # 8. Delete Button (Row Action using FlatButton)
            del_cell_frame = tk.Frame(self.rows_container, bg="#FFFFFF")
            del_cell_frame.grid(row=grid_row_num, column=7, sticky="nsew", padx=1, pady=1)
            
            del_btn = FlatButton(del_cell_frame, text="🗑️", bg="#FFFFFF", fg="#EF4444", font=(FONT_FAMILY, 12), command=lambda: self.delete_course_row(grid_row_num - 1))
            del_btn.pack(expand=True, fill="both")
            
            # Dynamic updates: update GP/WP background colors when code typing matches types
            def on_modify(*args):
                n_type = get_course_type(code_var.get())
                n_cols = TYPE_COLORS[n_type]
                gp_lbl.configure(bg=n_cols["bg"])
                wp_lbl.configure(bg=n_cols["bg"])
                self.recalculate()
                
            code_var.trace_add("write", on_modify)
            name_var.trace_add("write", on_modify)
            au_var.trace_add("write", on_modify)
            grade_var.trace_add("write", on_modify)
            
        else:
            # ====== VIEW MODE CELLS (High-contrast, bold, high legibility spreadsheet labels) ======
            # 1. Code
            code_ent = tk.Label(self.rows_container, text=course["code"], font=(FONT_FAMILY, 12, "bold"), fg=fg_col, bg=bg_col, width=10, anchor="center", pady=6)
            code_ent.grid(row=grid_row_num, column=0, sticky="nsew", padx=1, pady=1)
            
            # 2. Name
            name_ent = tk.Label(self.rows_container, text=course["name"], font=(FONT_FAMILY, 12, "bold"), fg="#0F172A", bg=bg_col, width=26, anchor="w", padx=10, pady=6, wraplength=230, justify="left")
            name_ent.grid(row=grid_row_num, column=1, sticky="nsew", padx=1, pady=1)
            name_ent.bind("<Configure>", self._on_name_label_configure)
            
            # 3. AU
            au_ent = tk.Label(self.rows_container, text=str(course["au"]), font=(FONT_FAMILY, 12, "bold"), fg="#0F172A", bg=bg_col, width=5, anchor="center", pady=6)
            au_ent.grid(row=grid_row_num, column=2, sticky="nsew", padx=1, pady=1)
            
            # 4. Grade
            grade_cb = tk.Label(self.rows_container, text=course["grade"] if course["grade"] else "-", font=(FONT_FAMILY, 12, "bold"), fg="#0F172A", bg=bg_col, width=7, anchor="center", pady=6)
            grade_cb.grid(row=grid_row_num, column=3, sticky="nsew", padx=1, pady=1)
            
            # 5. FGO?
            fgo_text = "Yes" if course["fgo"] else "-"
            fgo_color = "#3B82F6" if course["fgo"] else "#64748B"
            fgo_font = (FONT_FAMILY, 12, "bold") if course["fgo"] else (FONT_FAMILY, 12)
            fgo_chb = tk.Label(self.rows_container, text=fgo_text, font=fgo_font, fg=fgo_color, bg=bg_col, width=7, anchor="center", pady=6)
            fgo_chb.grid(row=grid_row_num, column=4, sticky="nsew", padx=1, pady=1)
            
            # 6. GP
            gp_lbl = tk.Label(self.rows_container, text="-", font=(FONT_FAMILY, 12, "bold"), fg="#0F172A", bg=bg_col, width=10, anchor="center", pady=6)
            gp_lbl.grid(row=grid_row_num, column=5, sticky="nsew", padx=1, pady=1)
            
            # 7. WP
            wp_lbl = tk.Label(self.rows_container, text="-", font=(FONT_FAMILY, 12, "bold"), fg="#0F172A", bg=bg_col, width=12, anchor="center", pady=6)
            wp_lbl.grid(row=grid_row_num, column=6, sticky="nsew", padx=1, pady=1)
            
        self.active_rows.append({
            "code_var": code_var, "name_var": name_var, "au_var": au_var,
            "grade_var": grade_var, "fgo_var": fgo_var, "gp_lbl": gp_lbl, "wp_lbl": wp_lbl
        })

    def _on_name_label_configure(self, event):
        """Keep the name wrap width in sync when the widened table resizes."""
        label = event.widget
        wrap = max(80, event.width - 20)
        try:
            current = int(float(label.cget("wraplength")))
        except (tk.TclError, ValueError):
            current = -1
        if abs(current - wrap) > 2:
            label.configure(wraplength=wrap)

    def sync_active_from_ui(self):
        """Collects edits from grid row variables and updates semester list model."""
        if getattr(self, "is_loading", False):
            return
        if not hasattr(self, "active_rows") or len(self.semesters) == 0:
            return
            
        courses = []
        for r in self.active_rows:
            try: au_val = int(r["au_var"].get() or 0)
            except ValueError: au_val = 0
            courses.append({
                "code": r["code_var"].get().upper().strip(),
                "name": r["name_var"].get().strip(),
                "au": au_val,
                "grade": r["grade_var"].get().upper().strip(),
                "fgo": r["fgo_var"].get()
            })
            courses.sort(key=lambda c: COURSE_TYPE_ORDER.get(get_course_type(c["code"]), 99))

        self.semesters[self.active_semester_idx]["courses"] = courses

    def add_course_row(self):
        self.sync_active_from_ui()
        self.semesters[self.active_semester_idx]["courses"].append({
            "code": "", "name": "", "au": 0, "grade": "IP", "fgo": False
        })
        self.render_active_table()
        self.recalculate()

    def delete_course_row(self, idx):
        self.sync_active_from_ui()
        courses = self.semesters[self.active_semester_idx]["courses"]
        if 0 <= idx < len(courses):
            courses.pop(idx)
        self.render_active_table()
        self.recalculate()

    def recalculate(self):
        """Applies math formulas, re-draws the line graph, and updates dashboard cards."""
        if len(self.semesters) == 0:
            self.update_fgo_summary_display(0, 12, 0, 12)
            self.update_gpa_summary_display(0, 0, 0, 0, 0)
            self.draw_graph()
            return

        # 1. Update GP & WP strings for each UI cell dynamically
        for r in self.active_rows:
            try: au = int(r["au_var"].get() or 0)
            except ValueError: au = 0
            grade = r["grade_var"].get().upper().strip()
            is_fgo = r["fgo_var"].get()
            
            if is_fgo:
                if not grade or grade == "IP":
                    gp_txt = "IP" if grade == "IP" else "-"
                    gp_fg = "#94A3B8"
                elif grade == "F":
                    gp_txt = "Not Pass"
                    gp_fg = "#EF4444"
                else:
                    gp_txt = "Pass"
                    gp_fg = "#10B981"
                r["gp_lbl"].config(text=gp_txt, fg=gp_fg)
                r["wp_lbl"].config(text="-")
            else:
                if grade == "IP":
                    r["gp_lbl"].config(text="IP", fg="#94A3B8")
                    r["wp_lbl"].config(text="-")
                else:
                    gp = GRADE_SCALE.get(grade, None)
                    if gp is not None:
                        wp = au * gp
                        r["gp_lbl"].config(text=f"{gp:.1f}", fg="#0F172A")
                        r["wp_lbl"].config(text=f"{wp:.2f}", fg="#0F172A")
                    else:
                        r["gp_lbl"].config(text="-", fg="#0F172A")
                        r["wp_lbl"].config(text="-", fg="#0F172A")

        # Sync active GUI inputs to local array model to recalculate overall stats
        self.sync_active_from_ui()
        
        # 2. Cumulative and Active Semester GPAs Calculations
        cum_total_graded_au = 0
        cum_total_wp = 0.0
        
        active_total_au = 0
        active_graded_au = 0
        active_total_wp = 0.0
        
        # FGO: total 24 AU, max 12 AU on non-BDE courses
        non_bde_fgo_used = 0  # CC + Coding + Math
        bde_fgo_used = 0

        for idx, sem in enumerate(self.semesters):
            is_active_sem = (idx == self.active_semester_idx)

            for course in sem["courses"]:
                code = course["code"]
                au = course["au"]
                grade = course["grade"]
                is_fgo = course["fgo"]

                # FGO usage tracker (aggregate across all semesters)
                if is_fgo:
                    c_type = get_course_type(code)
                    if c_type == "BDE":
                        bde_fgo_used += au
                    else:
                        non_bde_fgo_used += au  # CC, Coding, Math
                
                # Graded math
                gp = GRADE_SCALE.get(grade, None)
                
                if is_active_sem:
                    active_total_au += au
                    
                if gp is not None and not is_fgo:
                    wp = au * gp
                    cum_total_graded_au += au
                    cum_total_wp += wp
                    
                    if is_active_sem:
                        active_graded_au += au
                        active_total_wp += wp

        active_gpa = active_total_wp / active_graded_au if active_graded_au > 0 else 0.0
        cumulative_cgpa = cum_total_wp / cum_total_graded_au if cum_total_graded_au > 0 else 0.0
        
        # 3. Update bottom panels
        non_bde_rem = 12 - non_bde_fgo_used
        bde_rem = 12 - bde_fgo_used
        self.update_fgo_summary_display(non_bde_fgo_used, non_bde_rem, bde_fgo_used, bde_rem)
        self.update_gpa_summary_display(active_total_au, active_graded_au, active_gpa, cumulative_cgpa, cum_total_graded_au)
        
        # 4. Redraw Trend Linegraph in real-time
        self.draw_graph()

    def update_fgo_summary_display(self, non_bde_used, non_bde_rem, bde_used, bde_rem):
        for w in self.fgo_content.winfo_children():
            w.destroy()

        hdr_type = tk.Label(self.fgo_content, text="Course Type", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#475569")
        hdr_type.grid(row=0, column=0, sticky="w", pady=5)

        hdr_limit = tk.Label(self.fgo_content, text="Limit", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#475569", width=8)
        hdr_limit.grid(row=0, column=1, pady=5)

        hdr_used = tk.Label(self.fgo_content, text="Used AUs", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#475569", width=10)
        hdr_used.grid(row=0, column=2, pady=5)

        hdr_rem = tk.Label(self.fgo_content, text="Remaining", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#475569", width=12)
        hdr_rem.grid(row=0, column=3, pady=5)

        # Divider line
        div = tk.Frame(self.fgo_content, bg="#CBD5E1", height=1)
        div.grid(row=1, column=0, columnspan=4, sticky="ew", pady=(0, 5))

        # Non-BDE row (CC + Coding + Math combined, max 12 AU)
        lbl_cc = tk.Label(self.fgo_content, text="Non-BDE (CC/SC/MH)", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#0F172A")
        lbl_cc.grid(row=2, column=0, sticky="w", pady=3)

        val_cc_lim = tk.Label(self.fgo_content, text="12 AU", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#0F172A")
        val_cc_lim.grid(row=2, column=1, pady=3)

        val_cc_used = tk.Label(self.fgo_content, text=f"{non_bde_used} AU", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#0F172A" if non_bde_used <= 12 else "#EF4444")
        val_cc_used.grid(row=2, column=2, pady=3)

        non_bde_rem_text = f"{non_bde_rem} AU" if non_bde_rem >= 0 else f"{non_bde_rem} AU ⚠️"
        val_cc_rem = tk.Label(self.fgo_content, text=non_bde_rem_text, font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#10B981" if non_bde_rem >= 0 else "#EF4444")
        val_cc_rem.grid(row=2, column=3, pady=3)

        # BDE row (max 12 AU)
        lbl_bde = tk.Label(self.fgo_content, text="BDE Electives", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#0F172A")
        lbl_bde.grid(row=3, column=0, sticky="w", pady=3)

        val_bde_lim = tk.Label(self.fgo_content, text="12 AU", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#0F172A")
        val_bde_lim.grid(row=3, column=1, pady=3)

        val_bde_used = tk.Label(self.fgo_content, text=f"{bde_used} AU", font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#0F172A" if bde_used <= 12 else "#EF4444")
        val_bde_used.grid(row=3, column=2, pady=3)

        bde_rem_text = f"{bde_rem} AU" if bde_rem >= 0 else f"{bde_rem} AU ⚠️"
        val_bde_rem = tk.Label(self.fgo_content, text=bde_rem_text, font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#10B981" if bde_rem >= 0 else "#EF4444")
        val_bde_rem.grid(row=3, column=3, pady=3)

    def update_gpa_summary_display(self, active_total_au, active_graded_au, active_gpa, cumulative_cgpa, cum_graded_au):
        for w in self.gpa_content.winfo_children():
            w.destroy()

        self.gpa_content.columnconfigure(0, weight=1)
        self.gpa_content.columnconfigure(1, weight=1)

        # Current active semester GPA card
        active_name = self.semesters[self.active_semester_idx]["name"] if len(self.semesters) > 0 else "Active Semester"
        s_frame = tk.Frame(self.gpa_content, bg="#FFFFFF")
        s_frame.grid(row=0, column=0, sticky="nsew", pady=5)
        tk.Label(s_frame, text=active_name, font=(FONT_FAMILY, 12, "bold"), bg="#FFFFFF", fg="#64748B").pack(anchor="center")
        if active_graded_au > 0:
            tk.Label(s_frame, text=f"{active_gpa:.2f}", font=(FONT_FAMILY, 28, "bold"), bg="#FFFFFF", fg="#3B82F6").pack(anchor="center")
        else:
            tk.Label(s_frame, text="N/A", font=(FONT_FAMILY, 28, "bold"), bg="#FFFFFF", fg="#94A3B8").pack(anchor="center")
        tk.Label(s_frame, text=f"Semester Total: {active_total_au} AUs", font=(FONT_FAMILY, 11), bg="#FFFFFF", fg="#94A3B8").pack(anchor="center")

        # Cumulative CGPA card
        c_frame = tk.Frame(self.gpa_content, bg="#F1F5F9", bd=1, relief="solid", highlightbackground="#CBD5E1", padx=10, pady=5)
        c_frame.grid(row=0, column=1, sticky="nsew", pady=5, padx=5)
        tk.Label(c_frame, text="Cumulative CGPA", font=(FONT_FAMILY, 12, "bold"), bg="#F1F5F9", fg="#334155").pack(anchor="center")
        if cum_graded_au > 0:
            tk.Label(c_frame, text=f"{cumulative_cgpa:.3f}", font=(FONT_FAMILY, 34, "bold"), bg="#F1F5F9", fg="#0F172A").pack(anchor="center")
        else:
            tk.Label(c_frame, text="N/A", font=(FONT_FAMILY, 34, "bold"), bg="#F1F5F9", fg="#94A3B8").pack(anchor="center")
        tk.Label(c_frame, text=f"Total Graded: {cum_graded_au} AUs", font=(FONT_FAMILY, 11, "bold"), bg="#F1F5F9", fg="#64748B").pack(anchor="center")

    def draw_graph(self, event=None):
        """Draws dynamic GPA line trend chart with filter support on custom canvas."""
        if not hasattr(self, "graph_canvas"):
            return
            
        self.graph_canvas.delete("all")
        
        c_width = self.graph_canvas.winfo_width()
        c_height = self.graph_canvas.winfo_height()
        if c_width <= 1:
            c_width = 420
        if c_height <= 1:
            c_height = 320
            
        if not self.semesters:
            self.graph_canvas.create_text(c_width / 2, c_height / 2, text="No semesters added yet.", font=(FONT_FAMILY, 13, "italic"), fill="#94A3B8")
            return
            
        filter_type = self.filter_var.get()
        
        # Highlight colors for line trends
        graph_colors = {
            "Overall SGPA": "#0F172A",                  # Dark Slate
            "Coding Courses": "#4F46E5",                # Indigo
            "Math Courses": "#0D9488",                  # Teal
            "Core Courses (Coding+Math)": "#7C3AED"     # Purple
        }
        line_color = graph_colors.get(filter_type, "#0F172A")
        
        # Calculate matching GPA for each semester
        points = []
        for sem in self.semesters:
            sem_name = sem["name"]
            sem_short = shorten_sem_name(sem_name)
            
            total_wp = 0.0
            total_au = 0
            for course in sem["courses"]:
                code = course["code"]
                au = course["au"]
                grade = course["grade"]
                is_fgo = course["fgo"]
                
                if is_fgo:
                    continue
                    
                c_type = get_course_type(code)
                is_match = False
                if filter_type == "Overall SGPA":
                    is_match = True
                elif filter_type == "Coding Courses" and c_type == "Coding":
                    is_match = True
                elif filter_type == "Math Courses" and c_type == "Math":
                    is_match = True
                elif filter_type == "Core Courses (Coding+Math)" and c_type in ["Coding", "Math"]:
                    is_match = True
                    
                if is_match:
                    gp = GRADE_SCALE.get(grade, None)
                    if gp is not None:
                        total_wp += au * gp
                        total_au += au
            
            gpa = total_wp / total_au if total_au > 0 else None
            points.append((sem_short, gpa))
            
        pad_left = 45
        pad_right = 30
        pad_top = 35
        pad_bottom = 50
        
        g_width = c_width - pad_left - pad_right
        g_height = c_height - pad_top - pad_bottom
        # Keep the outer data points and their labels away from the Y-axis tick labels.
        plot_left = pad_left + 22
        plot_right = pad_left + g_width - 14
        plot_width = max(1, plot_right - plot_left)
        
        # Draw Y Gridlines & labels (0.0 to 5.0)
        for i in range(6):
            gpa_val = float(i)
            y = pad_top + g_height - (gpa_val / 5.0) * g_height
            
            # Grid line (dashed look for premium styling)
            self.graph_canvas.create_line(pad_left, y, pad_left + g_width, y, fill="#E2E8F0" if i > 0 else "#CBD5E1", width=1 if i > 0 else 2, dash=(4, 4) if i > 0 else ())
            # Label
            self.graph_canvas.create_text(pad_left - 12, y, text=f"{gpa_val:.1f}", font=(FONT_FAMILY, 11), fill="#64748B", anchor="e")
            
        # Generate coordinates
        num_sems = len(points)
        x_coords = []
        for i in range(num_sems):
            if num_sems == 1:
                x = (plot_left + plot_right) / 2
            else:
                x = plot_left + (i / (num_sems - 1)) * plot_width
            x_coords.append(x)
            
            # Draw axis tick marks
            self.graph_canvas.create_line(x, pad_top + g_height, x, pad_top + g_height + 4, fill="#CBD5E1", width=1.5)
            # Draw X Axis label
            self.graph_canvas.create_text(x, pad_top + g_height + 12, text=points[i][0], font=(FONT_FAMILY, 11, "bold"), fill="#475569", anchor="n")
            
        # Filter valid plot indices (exclude semesters with no data for filter)
        valid_indices = [i for i, pt in enumerate(points) if pt[1] is not None]
        
        if not valid_indices:
            self.graph_canvas.create_text(c_width / 2, c_height / 2, text="No courses matching filter in any semester.", font=(FONT_FAMILY, 12, "italic"), fill="#94A3B8", justify="center")
            return
            
        # Compile coordinates for trend line
        line_points = []
        for idx in valid_indices:
            x = x_coords[idx]
            gpa_val = points[idx][1]
            y = pad_top + g_height - (gpa_val / 5.0) * g_height
            line_points.extend([x, y])
            
        # Draw area fill under the line
        if len(valid_indices) > 1:
            first_x = x_coords[valid_indices[0]]
            last_x = x_coords[valid_indices[-1]]
            bottom_y = pad_top + g_height
            
            poly_points = [first_x, bottom_y] + line_points + [last_x, bottom_y]
            
            # Pastel fill colors matching course classification filters
            fill_colors = {
                "Overall SGPA": "#F1F5F9",                  # Light Slate
                "Coding Courses": "#EEF2FF",                # Light Indigo
                "Math Courses": "#F0FDFA",                  # Light Teal
                "Core Courses (Coding+Math)": "#F3E8FF"     # Light Purple
            }
            fill_color = fill_colors.get(filter_type, "#F8FAFC")
            self.graph_canvas.create_polygon(poly_points, fill=fill_color, outline="")
            
        # Draw connections
        if len(valid_indices) > 1:
            self.graph_canvas.create_line(line_points, fill=line_color, width=3)
            
        # Draw node circles and data labels
        for idx in valid_indices:
            x = x_coords[idx]
            gpa_val = points[idx][1]
            y = pad_top + g_height - (gpa_val / 5.0) * g_height
            
            # Circle dot
            r = 5
            self.graph_canvas.create_oval(x - r, y - r, x + r, y + r, fill="#FFFFFF", outline=line_color, width=2.5)
            
            # Text score
            self.graph_canvas.create_text(x, y - 14, text=f"{gpa_val:.2f}", font=(FONT_FAMILY, 11, "bold"), fill="#0F172A")


if __name__ == "__main__":
    app = CGPACalculatorApp()
    app.mainloop()
