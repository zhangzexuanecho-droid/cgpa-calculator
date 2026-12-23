#!/usr/bin/env python3
import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
import re

FONT_FAMILY = "Helvetica Neue"

# Grade conversion scale
GRADE_SCALE = {
    "A+": 4.0, "A": 3.6, "A-": 3.3,
    "B": 3.0, "B-": 2.5,
    "C": 2.0, "C-": 1.5,
    "D": 1.0, "F": 0.0,
    "bzd": None   # 未考（不计入绩点）
}

VISIBLE_GRADES = ["A+", "A", "A-", "B", "B-", "C", "C-", "D", "F", "bzd"]

# ── helpers ──────────────────────────────────────────────────

# Chinese numeral mapping for semester names
_CN_YEAR = {"一": 1, "二": 2, "三": 3, "四": 4}
_CN_SEM  = {"一": 1, "二": 2, "三": 3}
_NUM_YEAR = {1: "一", 2: "二", 3: "三", 4: "四"}
_NUM_SEM  = {1: "一", 2: "二", 3: "三"}


def get_next_semester_name(existing_names):
    """根据已有学期名称推断下一个学期：大一第一学期 → 大一第二学期 → ... → 大四第三学期"""
    if not existing_names:
        return "大一第一学期"

    last_name = str(existing_names[-1]).strip()

    # 格式: "大一第一学期", "大二第三学期" ...
    match = re.search(r"大([一二三四])\s*第([一二三])\s*学\s*期", last_name)
    if match:
        y = _CN_YEAR.get(match.group(1))
        s = _CN_SEM.get(match.group(2))
        if y is not None and s is not None:
            if s < 3:
                return f"大{_NUM_YEAR[y]}第{_NUM_SEM[s+1]}学期"
            elif y < 4:
                return f"大{_NUM_YEAR[y+1]}第{_NUM_SEM[1]}学期"
            else:
                return f"{last_name} (之后)"  # 大四第三学期已是最后一学期

    # 格式: "第1学期", "第2学期" ... (old data migration)
    match_num = re.search(r"第\s*(\d+)\s*学\s*期", last_name)
    if match_num:
        num = int(match_num.group(1))
        return f"第{num+1}学期"

    # 格式: "Semester 1" ...
    match_en = re.search(r"[Ss]emester\s*(\d+)", last_name)
    if match_en:
        num = int(match_en.group(1))
        return f"Semester {num+1}"

    # Fallback: 末尾数字递增
    match_end = re.search(r"(\d+)$", last_name)
    if match_end:
        num = int(match_end.group(1))
        prefix = last_name[:-len(match_end.group(1))]
        return f"{prefix}{num+1}"

    return f"{last_name} (下一个)"


def shorten_sem_name(name):
    """缩短学期名称用于图表 X 轴：大一第一学期 → Y1S1"""
    name = str(name).strip()

    match = re.search(r"大([一二三四])\s*第([一二三])\s*学\s*期", name)
    if match:
        y = _CN_YEAR.get(match.group(1))
        s = _CN_SEM.get(match.group(2))
        if y is not None and s is not None:
            return f"Y{y}S{s}"

    match_num = re.search(r"第\s*(\d+)\s*学\s*期", name)
    if match_num:
        return f"S{match_num.group(1)}"

    match_en = re.search(r"[Ss]emester\s*(\d+)", name)
    if match_en:
        return f"S{match_en.group(1)}"

    return name[:8]


# ── FlatButton ─────────────────────────────────────────────────

class FlatButton(tk.Label):
    """跨平台一致的扁平按钮，支持 hover 效果"""
    def __init__(self, master, text, bg, fg, command,
                 font=(FONT_FAMILY, 12, "bold"), padx=14, pady=8, width=None):
        super().__init__(master, text=text, font=font, bg=bg, fg=fg,
                         relief="flat", bd=0, padx=padx, pady=pady,
                         cursor="hand2", width=width)
        self.command = command
        self.bg = bg
        self.fg = fg
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)

    def _on_enter(self, e):
        self.config(bg=self._darken(self.bg))

    def _on_leave(self, e):
        self.config(bg=self.bg)

    def _on_click(self, e):
        self.command()

    def _darken(self, hex_color):
        try:
            hex_color = hex_color.lstrip('#')
            rgb = [int(hex_color[i:i+2], 16) for i in (0, 2, 4)]
            darkened = [max(0, int(c * 0.85)) for c in rgb]
            return "#" + "".join(f"{x:02x}" for x in darkened)
        except Exception:
            return hex_color


# ── Main App ───────────────────────────────────────────────────

class GPAApp(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("GPA 计算器")
        self.geometry("1120x760")
        self.minsize(960, 600)
        self.configure(bg="#F1F5F9")

        self.script_dir = os.path.dirname(os.path.abspath(__file__))
        self.data_file = os.path.join(self.script_dir, "gpa_data.json")
        self.semesters = []
        self.active_semester_idx = 0
        self.edit_mode = False
        self.semesters_backup = []
        self.is_loading = False

        self.load_data()
        self._build_layout()
        self.is_loading = True
        self._render_tabs()
        self._render_table()
        self.is_loading = False
        self._recalculate()

    # ── data ───────────────────────────────────────────────

    def load_data(self):
        if os.path.exists(self.data_file):
            try:
                with open(self.data_file, "r") as f:
                    data = json.load(f)
                if "semester_1" in data and "semester_2" in data:
                    self.semesters = [
                        {"name": "第1学期", "courses": data["semester_1"]},
                        {"name": "第2学期", "courses": data["semester_2"]},
                    ]
                    self.save_data()
                else:
                    self.semesters = data.get("semesters", [])
                return
            except Exception as e:
                messagebox.showerror("错误", f"无法读取数据文件：{e}")

        self._load_defaults()

    def _load_defaults(self):
        self.semesters = [{"name": "大一第一学期", "courses": []}]
        self.save_data()

    def save_data(self):
        try:
            if self.edit_mode:
                self._sync_ui()
            with open(self.data_file, "w") as f:
                json.dump({"semesters": self.semesters}, f, indent=4, ensure_ascii=False)
        except Exception as e:
            messagebox.showerror("错误", f"保存失败：{e}")

    # ── layout ─────────────────────────────────────────────

    def _build_layout(self):
        # Header
        header = tk.Frame(self, bg="#0F172A", height=56)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        tk.Label(header, text="📊  GPA 计算器", font=(FONT_FAMILY, 18, "bold"),
                 fg="#FFFFFF", bg="#0F172A").pack(pady=14, padx=20, side="left")

        self.mode_lbl = tk.Label(header, text="浏览模式", font=(FONT_FAMILY, 12, "bold"),
                                  fg="#94A3B8", bg="#0F172A")
        self.mode_lbl.pack(pady=18, padx=(0, 12), side="right")

        self.edit_btn = FlatButton(header, text="✏️ 编辑", bg="#3B82F6", fg="#FFFFFF",
                                    font=(FONT_FAMILY, 12, "bold"), command=self._toggle_edit)
        self.edit_btn.pack(pady=11, padx=20, side="right")

        self.save_btn = FlatButton(header, text="💾 保存", bg="#10B981", fg="#FFFFFF",
                                    font=(FONT_FAMILY, 12, "bold"), command=self._save_and_view)
        self.discard_btn = FlatButton(header, text="↩ 放弃", bg="#EF4444", fg="#FFFFFF",
                                       font=(FONT_FAMILY, 12, "bold"), command=self._discard)

        # Tabs (scrollable canvas so many tabs don't overflow)
        self.tabs_frame = tk.Frame(self, bg="#F1F5F9")
        self.tabs_frame.pack(fill="x", padx=20, pady=(12, 0))

        # Row holds tab buttons and action buttons side by side
        self.tabs_row = tk.Frame(self.tabs_frame, bg="#F1F5F9")
        self.tabs_row.pack(fill="x")

        # Scrollable canvas for semester tab buttons (height=1 so row height
        # is driven by the action buttons; canvas expands to fill via pack)
        self.tabs_canvas = tk.Canvas(self.tabs_row, bg="#F1F5F9", height=1, highlightthickness=0)
        self.tabs_canvas.pack(side="left", fill="both", expand=True)

        # Horizontal scrollbar (appears below the row only when tabs overflow)
        self.tabs_scroll = tk.Scrollbar(self.tabs_frame, orient="horizontal", command=self.tabs_canvas.xview)
        self.tabs_canvas.configure(xscrollcommand=self.tabs_scroll.set)

        # Inner frame inside canvas — natural height, buttons align with actions naturally
        self.tabs_inner = tk.Frame(self.tabs_canvas, bg="#F1F5F9")
        self.tabs_window = self.tabs_canvas.create_window((0, 0), window=self.tabs_inner, anchor="nw")
        self.tabs_inner.bind("<Configure>", self._on_tabs_inner_configure)
        self.tabs_canvas.bind("<MouseWheel>", self._on_tabs_mousewheel)

        # Action buttons frame (always visible, determines row height naturally)
        self.tabs_actions = tk.Frame(self.tabs_row, bg="#F1F5F9")
        self.tabs_actions.pack(side="right")

        # Main content
        self.main = tk.Frame(self, bg="#F1F5F9")
        self.main.pack(fill="both", expand=True, padx=20, pady=10)
        self.main.columnconfigure(0, weight=0)
        self.main.columnconfigure(1, minsize=20)
        self.main.columnconfigure(2, weight=1)
        self.main.rowconfigure(0, weight=1)

        # Table
        self.table_wrapper = tk.Frame(self.main, bg="#E2E8F0", bd=1, relief="flat")
        self.table_wrapper.grid(row=0, column=0, sticky="nw")

        # Graph
        self.graph_wrapper = tk.Frame(self.main, bg="#FFFFFF", bd=1,
                                       relief="solid", highlightbackground="#E2E8F0")
        self.graph_wrapper.grid(row=0, column=2, sticky="nsew")

        tk.Label(self.graph_wrapper, text="学期 GPA 趋势", font=(FONT_FAMILY, 13, "bold"),
                 fg="#334155", bg="#FFFFFF").pack(anchor="w", padx=16, pady=(14, 4))

        self.canvas = tk.Canvas(self.graph_wrapper, bg="#FFFFFF", highlightthickness=0,
                                 width=400, height=280)
        self.canvas.pack(fill="both", expand=True, padx=16, pady=(4, 14))
        self.canvas.bind("<Configure>", self._draw_graph)

        # Bottom panel
        self.bottom = tk.Frame(self, bg="#F1F5F9", height=155)
        self.bottom.pack(fill="x", side="bottom", padx=20, pady=(6, 16))
        self.bottom.pack_propagate(False)

        self.gpa_card = tk.Frame(self.bottom, bg="#FFFFFF", bd=1, relief="solid",
                                  highlightbackground="#E2E8F0")
        self.gpa_card.pack(fill="both", expand=True)
        self.gpa_content = tk.Frame(self.gpa_card, bg="#FFFFFF")
        self.gpa_content.pack(fill="both", expand=True, padx=24, pady=16)

    # ── tabs ───────────────────────────────────────────────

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

    def _render_tabs(self):
        # Clear tab buttons from scrollable inner frame
        for w in self.tabs_inner.winfo_children():
            w.destroy()
        # Clear action buttons
        for w in self.tabs_actions.winfo_children():
            w.destroy()

        for i, sem in enumerate(self.semesters):
            active = (i == self.active_semester_idx)
            bg = "#1E293B" if active else "#E2E8F0"
            fg = "#FFFFFF" if active else "#0F172A"
            f = (FONT_FAMILY, 12, "bold" if active else "normal")
            btn = FlatButton(self.tabs_inner, text=sem["name"], bg=bg, fg=fg, font=f,
                             command=lambda idx=i: self._switch_semester(idx))
            btn.pack(side="left", padx=2)

        # Action buttons (always visible, outside scrollable area)
        FlatButton(self.tabs_actions, text="＋ 添加学期", bg="#10B981", fg="#FFFFFF",
                   font=(FONT_FAMILY, 12, "bold"), command=self._add_semester
                   ).pack(side="left", padx=(0, 6))

        if self.edit_mode and len(self.semesters) > 1:
            FlatButton(self.tabs_actions, text="🗑️ 删除学期", bg="#EF4444", fg="#FFFFFF",
                       font=(FONT_FAMILY, 11, "bold"), command=self._delete_semester
                       ).pack(side="left")

    # ── table ──────────────────────────────────────────────

    def _render_table(self):
        self.is_loading = True
        try:
            for w in self.table_wrapper.winfo_children():
                w.destroy()
            self.active_rows = []

            if not self.semesters:
                tk.Label(self.table_wrapper, text="点击「添加学期」开始",
                         font=(FONT_FAMILY, 13), bg="#FFFFFF", fg="#94A3B8"
                         ).pack(pady=50)
                return

            courses = self.semesters[self.active_semester_idx]["courses"]

            self.rows_frame = tk.Frame(self.table_wrapper, bg="#E2E8F0")
            self.rows_frame.pack(fill="both", expand=True)
            self.rows_frame.columnconfigure(1, weight=1)

            headers = ["课程代码", "课程名称", "学分", "成绩", "绩点", "加权绩点"]
            widths  = [10, 38, 5, 6, 9, 12]
            if self.edit_mode:
                headers.append("")
                widths.append(4)

            for ci, (h, w) in enumerate(zip(headers, widths)):
                a = "w" if ci == 1 else "center"
                pl = 10 if ci == 1 else 0
                tk.Label(self.rows_frame, text=h, font=(FONT_FAMILY, 12, "bold"),
                         bg="#F1F5F9", fg="#334155", width=w, padx=pl,
                         pady=12 if self.edit_mode else 10, anchor=a
                         ).grid(row=0, column=ci, sticky="nsew", padx=1, pady=1)

            if not courses:
                tk.Label(self.rows_frame, text="本学期暂无课程，进入编辑模式添加",
                         font=(FONT_FAMILY, 12, "italic"), bg="#FFFFFF", fg="#94A3B8"
                         ).grid(row=1, column=0, columnspan=len(headers),
                                sticky="nsew", padx=1, pady=1)
                self.rows_frame.rowconfigure(1, minsize=70)
            else:
                for ri, c in enumerate(courses):
                    self._render_row(ri + 1, c)
                    self.rows_frame.rowconfigure(ri + 1,
                         minsize=44 if self.edit_mode else 38)

            if self.edit_mode:
                ar = len(courses) + 1
                af = tk.Frame(self.rows_frame, bg="#FFFFFF")
                af.grid(row=ar, column=0, columnspan=len(headers),
                        sticky="nsew", padx=1, pady=1)
                self.rows_frame.rowconfigure(ar, minsize=44)
                FlatButton(af, text="＋ 添加课程", bg="#3B82F6", fg="#FFFFFF",
                           font=(FONT_FAMILY, 11, "bold"),
                           command=self._add_course).pack(side="left", padx=10, pady=4)
        finally:
            self.is_loading = False

    def _render_row(self, row, course):
        code_var  = tk.StringVar(value=course["code"])
        name_var  = tk.StringVar(value=course["name"])
        au_var    = tk.StringVar(value=str(course["au"]))
        grade_var = tk.StringVar(value=course["grade"])

        if self.edit_mode:
            # 编辑模式
            tk.Entry(self.rows_frame, textvariable=code_var, width=10,
                     font=(FONT_FAMILY, 13, "bold"), justify="center",
                     bg="#FFFFFF", fg="#0F172A", relief="solid", bd=1
                     ).grid(row=row, column=0, sticky="nsew", padx=2, pady=2, ipady=5)

            tk.Entry(self.rows_frame, textvariable=name_var, width=38,
                     font=(FONT_FAMILY, 13), bg="#FFFFFF", fg="#0F172A",
                     relief="solid", bd=1
                     ).grid(row=row, column=1, sticky="nsew", padx=2, pady=2, ipady=5)

            tk.Entry(self.rows_frame, textvariable=au_var, width=5,
                     font=(FONT_FAMILY, 13), justify="center",
                     bg="#FFFFFF", fg="#0F172A", relief="solid", bd=1
                     ).grid(row=row, column=2, sticky="nsew", padx=2, pady=2, ipady=5)

            ttk.Combobox(self.rows_frame, textvariable=grade_var,
                         values=VISIBLE_GRADES, font=(FONT_FAMILY, 13),
                         width=8, justify="center", state="readonly"
                         ).grid(row=row, column=3, sticky="nsew", padx=2, pady=2)

            gp_lbl = tk.Label(self.rows_frame, text="-", font=(FONT_FAMILY, 13, "bold"),
                              bg="#FFFFFF", fg="#0F172A", width=9, anchor="center")
            gp_lbl.grid(row=row, column=4, sticky="nsew", padx=1, pady=1)

            wp_lbl = tk.Label(self.rows_frame, text="-", font=(FONT_FAMILY, 13, "bold"),
                              bg="#FFFFFF", fg="#0F172A", width=12, anchor="center")
            wp_lbl.grid(row=row, column=5, sticky="nsew", padx=1, pady=1)

            # Delete button
            df = tk.Frame(self.rows_frame, bg="#FFFFFF")
            df.grid(row=row, column=6, sticky="nsew", padx=1, pady=1)
            FlatButton(df, text="🗑️", bg="#FFFFFF", fg="#EF4444",
                       font=(FONT_FAMILY, 12),
                       command=lambda i=row-1: self._delete_course(i)
                       ).pack(expand=True, fill="both")

            def on_modify(*args):
                self._recalculate()
            for v in (code_var, name_var, au_var, grade_var):
                v.trace_add("write", on_modify)
        else:
            # 浏览模式
            tk.Label(self.rows_frame, text=course["code"],
                     font=(FONT_FAMILY, 12, "bold"), fg="#0F172A", bg="#FFFFFF",
                     width=10, anchor="center", pady=6
                     ).grid(row=row, column=0, sticky="nsew", padx=1, pady=1)

            tk.Label(self.rows_frame, text=course["name"],
                     font=(FONT_FAMILY, 12, "bold"), fg="#0F172A", bg="#FFFFFF",
                     width=38, anchor="w", padx=10, pady=6
                     ).grid(row=row, column=1, sticky="nsew", padx=1, pady=1)

            tk.Label(self.rows_frame, text=str(course["au"]),
                     font=(FONT_FAMILY, 12, "bold"), fg="#0F172A", bg="#FFFFFF",
                     width=5, anchor="center", pady=6
                     ).grid(row=row, column=2, sticky="nsew", padx=1, pady=1)

            tk.Label(self.rows_frame,
                     text=course["grade"] if course["grade"] else "-",
                     font=(FONT_FAMILY, 12, "bold"), fg="#0F172A", bg="#FFFFFF",
                     width=8, anchor="center", pady=6
                     ).grid(row=row, column=3, sticky="nsew", padx=1, pady=1)

            gp_lbl = tk.Label(self.rows_frame, text="-", font=(FONT_FAMILY, 12, "bold"),
                              fg="#0F172A", bg="#FFFFFF", width=9, anchor="center", pady=6)
            gp_lbl.grid(row=row, column=4, sticky="nsew", padx=1, pady=1)

            wp_lbl = tk.Label(self.rows_frame, text="-", font=(FONT_FAMILY, 12, "bold"),
                              fg="#0F172A", bg="#FFFFFF", width=12, anchor="center", pady=6)
            wp_lbl.grid(row=row, column=5, sticky="nsew", padx=1, pady=1)

        self.active_rows.append({
            "code_var": code_var, "name_var": name_var, "au_var": au_var,
            "grade_var": grade_var, "gp_lbl": gp_lbl, "wp_lbl": wp_lbl
        })

    # ── sync ───────────────────────────────────────────────

    def _sync_ui(self):
        if getattr(self, "is_loading", False):
            return
        if not hasattr(self, "active_rows") or not self.semesters:
            return

        courses = []
        for r in self.active_rows:
            try: au = int(r["au_var"].get() or 0)
            except ValueError: au = 0
            courses.append({
                "code": r["code_var"].get().upper().strip(),
                "name": r["name_var"].get().strip(),
                "au": au,
                "grade": r["grade_var"].get().upper().strip(),
            })
        self.semesters[self.active_semester_idx]["courses"] = courses

    # ── actions ────────────────────────────────────────────

    def _toggle_edit(self):
        self.semesters_backup = json.loads(json.dumps(self.semesters))
        self.edit_mode = True
        self.mode_lbl.config(text="编辑模式", fg="#F59E0B")
        self.edit_btn.pack_forget()
        self.save_btn.pack(pady=11, padx=(8, 20), side="right")
        self.discard_btn.pack(pady=11, padx=4, side="right")

        self.graph_wrapper.grid_forget()
        self.main.columnconfigure(0, weight=1)
        self.main.columnconfigure(1, minsize=0)
        self.main.columnconfigure(2, weight=0)
        self.table_wrapper.grid(row=0, column=0, sticky="nsew")

        self._render_tabs()
        self._render_table()
        self._recalculate()

    def _save_and_view(self):
        self._sync_ui()
        self.edit_mode = False
        self.mode_lbl.config(text="浏览模式", fg="#94A3B8")
        self.save_btn.pack_forget()
        self.discard_btn.pack_forget()
        self.edit_btn.pack(pady=11, padx=20, side="right")

        self.main.columnconfigure(0, weight=0)
        self.main.columnconfigure(1, minsize=20)
        self.main.columnconfigure(2, weight=1)
        self.table_wrapper.grid(row=0, column=0, sticky="nw")
        self.graph_wrapper.grid(row=0, column=2, sticky="nsew")

        self.save_data()
        self._render_tabs()
        self._render_table()
        self._recalculate()

    def _discard(self):
        self.semesters = json.loads(json.dumps(self.semesters_backup))
        self.edit_mode = False
        self.mode_lbl.config(text="浏览模式", fg="#94A3B8")
        self.save_btn.pack_forget()
        self.discard_btn.pack_forget()
        self.edit_btn.pack(pady=11, padx=20, side="right")

        self.main.columnconfigure(0, weight=0)
        self.main.columnconfigure(1, minsize=20)
        self.main.columnconfigure(2, weight=1)
        self.table_wrapper.grid(row=0, column=0, sticky="nw")
        self.graph_wrapper.grid(row=0, column=2, sticky="nsew")

        self._render_tabs()
        self._render_table()
        self._recalculate()

    def _switch_semester(self, idx):
        if self.edit_mode:
            self._sync_ui()
        self.active_semester_idx = idx
        self._render_tabs()
        self._render_table()
        self._recalculate()

    def _add_semester(self):
        existing_names = [s["name"] for s in self.semesters]
        next_name = get_next_semester_name(existing_names)
        if self.edit_mode:
            self._sync_ui()
        self.is_loading = True
        self.semesters.append({"name": next_name, "courses": []})
        self.active_semester_idx = len(self.semesters) - 1
        self._render_tabs()
        self._render_table()
        self.is_loading = False
        self._recalculate()
        self.save_data()

    def _delete_semester(self):
        if len(self.semesters) <= 1:
            return
        self.is_loading = True
        self.semesters.pop(self.active_semester_idx)
        self.active_semester_idx = max(0, self.active_semester_idx - 1)
        self._render_tabs()
        self._render_table()
        self.is_loading = False
        self._recalculate()
        self.save_data()

    def _add_course(self):
        self._sync_ui()
        self.semesters[self.active_semester_idx]["courses"].append({
            "code": "", "name": "", "au": 0, "grade": "bzd"
        })
        self._render_table()
        self._recalculate()

    def _delete_course(self, idx):
        self._sync_ui()
        courses = self.semesters[self.active_semester_idx]["courses"]
        if 0 <= idx < len(courses):
            courses.pop(idx)
        self._render_table()
        self._recalculate()

    # ── calculation ────────────────────────────────────────

    def _recalculate(self):
        if not self.semesters:
            self._update_gpa_display(0, 0, 0.0, 0, 0, 0.0)
            self._draw_graph()
            return

        # Update per-cell GP / WP
        for r in self.active_rows:
            try: au = int(r["au_var"].get() or 0)
            except ValueError: au = 0
            grade = r["grade_var"].get().upper().strip()

            if grade == "bzd":
                r["gp_lbl"].config(text="bzd", fg="#94A3B8")
                r["wp_lbl"].config(text="-")
            else:
                gp = GRADE_SCALE.get(grade, None)
                if gp is not None:
                    r["gp_lbl"].config(text=f"{gp:.1f}", fg="#0F172A")
                    r["wp_lbl"].config(text=f"{au * gp:.2f}", fg="#0F172A")
                else:
                    r["gp_lbl"].config(text="-", fg="#0F172A")
                    r["wp_lbl"].config(text="-", fg="#0F172A")

        self._sync_ui()

        cum_au = 0
        cum_wp = 0.0
        active_au = 0
        active_graded_au = 0
        active_wp = 0.0

        for idx, sem in enumerate(self.semesters):
            is_active = (idx == self.active_semester_idx)
            for c in sem["courses"]:
                au = c["au"]
                grade = c["grade"]

                if is_active:
                    active_au += au

                if grade != "bzd":
                    gp = GRADE_SCALE.get(grade, None)
                    if gp is not None:
                        cum_au += au
                        cum_wp += au * gp
                        if is_active:
                            active_graded_au += au
                            active_wp += au * gp

        sgpa = active_wp / active_graded_au if active_graded_au > 0 else None
        cgpa = cum_wp / cum_au if cum_au > 0 else None

        self._update_gpa_display(active_au, active_graded_au, sgpa,
                                  cum_au, cum_wp, cgpa)
        self._draw_graph()

    def _update_gpa_display(self, active_au, active_graded_au, sgpa,
                             cum_au, cum_wp, cgpa):
        for w in self.gpa_content.winfo_children():
            w.destroy()

        # Two equal columns with a thin divider in between
        self.gpa_content.columnconfigure(0, weight=1, uniform="gpa_col")
        self.gpa_content.columnconfigure(1, weight=0)
        self.gpa_content.columnconfigure(2, weight=1, uniform="gpa_col")
        self.gpa_content.rowconfigure(0, weight=1)

        sem_name = (self.semesters[self.active_semester_idx]["name"]
                    if self.semesters else "当前学期")

        # ── SGPA (left) ──
        left = tk.Frame(self.gpa_content, bg="#FFFFFF")
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        tk.Label(left, text="本学期 GPA", font=(FONT_FAMILY, 13, "bold"),
                 bg="#FFFFFF", fg="#475569").pack(anchor="center")
        tk.Label(left, text=sem_name, font=(FONT_FAMILY, 10),
                 bg="#FFFFFF", fg="#94A3B8").pack(anchor="center")

        val_l = tk.Label(left, font=(FONT_FAMILY, 36, "bold"), bg="#FFFFFF")
        val_l.pack(anchor="center", pady=(6, 2))
        if sgpa is not None:
            val_l.config(text=f"{sgpa:.2f}", fg="#3B82F6")
        else:
            val_l.config(text="—", fg="#CBD5E1")

        tk.Label(left,
                 text=f"总学分 {active_au}   已计分 {active_graded_au}",
                 font=(FONT_FAMILY, 11), bg="#FFFFFF", fg="#94A3B8"
                 ).pack(anchor="center")

        # ── divider ──
        tk.Frame(self.gpa_content, bg="#E2E8F0", width=1).grid(
            row=0, column=1, sticky="ns", padx=12, pady=10)

        # ── CGPA (right) ──
        right = tk.Frame(self.gpa_content, bg="#F8FAFC")
        right.grid(row=0, column=2, sticky="nsew", padx=(12, 0))

        tk.Label(right, text="累计 CGPA", font=(FONT_FAMILY, 13, "bold"),
                 bg="#F8FAFC", fg="#475569").pack(anchor="center")
        # spacer for vertical alignment with semester name
        tk.Label(right, text=" ", font=(FONT_FAMILY, 10),
                 bg="#F8FAFC").pack(anchor="center")

        val_r = tk.Label(right, font=(FONT_FAMILY, 36, "bold"), bg="#F8FAFC")
        val_r.pack(anchor="center", pady=(6, 2))
        if cgpa is not None:
            val_r.config(text=f"{cgpa:.3f}", fg="#0F172A")
        else:
            val_r.config(text="—", fg="#CBD5E1")

        tk.Label(right,
                 text=f"已计学分 {cum_au}   加权总分 {cum_wp:.1f}",
                 font=(FONT_FAMILY, 11, "bold"), bg="#F8FAFC", fg="#94A3B8"
                 ).pack(anchor="center")

    # ── graph ──────────────────────────────────────────────

    def _draw_graph(self, event=None):
        if not hasattr(self, "canvas"):
            return
        self.canvas.delete("all")
        cw = max(self.canvas.winfo_width(), 380)
        ch = max(self.canvas.winfo_height(), 260)

        if not self.semesters:
            self.canvas.create_text(cw/2, ch/2, text="暂无学期数据",
                                     font=(FONT_FAMILY, 13, "italic"), fill="#94A3B8")
            return

        points = []
        for sem in self.semesters:
            label = shorten_sem_name(sem["name"])
            wp = 0.0
            au = 0
            for c in sem["courses"]:
                if c["grade"] != "bzd":
                    gp = GRADE_SCALE.get(c["grade"], None)
                    if gp is not None:
                        wp += c["au"] * gp
                        au += c["au"]
            gpa = wp / au if au > 0 else None
            points.append((label, gpa))

        pl, pr, pt, pb = 45, 28, 30, 45
        gw = cw - pl - pr
        gh = ch - pt - pb

        # Y grid
        for i in range(5):
            v = float(i)
            y = pt + gh - (v / 4.0) * gh
            self.canvas.create_line(pl, y, pl + gw, y,
                                     fill="#E2E8F0" if i > 0 else "#CBD5E1",
                                     width=1 if i > 0 else 2, dash=(4, 4) if i > 0 else ())
            self.canvas.create_text(pl - 12, y, text=f"{v:.1f}",
                                     font=(FONT_FAMILY, 11), fill="#64748B", anchor="e")

        n = len(points)
        xs = [pl + (gw / 2 if n == 1 else (i / (n - 1)) * gw) for i in range(n)]

        for i, (lab, _) in enumerate(points):
            x = xs[i]
            self.canvas.create_line(x, pt + gh, x, pt + gh + 4,
                                     fill="#CBD5E1", width=1.5)
            self.canvas.create_text(x, pt + gh + 12, text=lab,
                                     font=(FONT_FAMILY, 11, "bold"),
                                     fill="#475569", anchor="n")

        valid = [(i, pt + gh - (points[i][1] / 4.0) * gh)
                 for i in range(n) if points[i][1] is not None]

        if not valid:
            self.canvas.create_text(cw/2, ch/2, text="暂无有效绩点数据",
                                     font=(FONT_FAMILY, 12, "italic"), fill="#94A3B8")
            return

        # Area fill
        if len(valid) > 1:
            poly = [xs[valid[0][0]], pt + gh]
            for vi, vy in valid:
                poly.extend([xs[vi], vy])
            poly.extend([xs[valid[-1][0]], pt + gh])
            self.canvas.create_polygon(poly, fill="#EEF2FF", outline="")

        # Line
        if len(valid) > 1:
            lp = []
            for vi, vy in valid:
                lp.extend([xs[vi], vy])
            self.canvas.create_line(lp, fill="#4F46E5", width=3)

        # Dots + labels
        for vi, vy in valid:
            x = xs[vi]
            r = 5
            self.canvas.create_oval(x-r, vy-r, x+r, vy+r,
                                     fill="#FFFFFF", outline="#4F46E5", width=2.5)
            self.canvas.create_text(x, vy - 14,
                                     text=f"{points[vi][1]:.2f}",
                                     font=(FONT_FAMILY, 11, "bold"), fill="#0F172A")


if __name__ == "__main__":
    app = GPAApp()
    # Force window to front on macOS
    app.lift()
    app.focus_force()
    app.attributes('-topmost', True)
    app.after_idle(app.attributes, '-topmost', False)
    app.mainloop()
