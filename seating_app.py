import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
import random
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
import os

# ─────────────────────────────────────────────
#  SEATING ALGORITHM
# ─────────────────────────────────────────────

def get_neighbors(row, col, rows, cols):
    """Return positions that cannot have same or adjacent grade (left, right, front, back)."""
    neighbors = []
    for dr, dc in [(-1,0),(1,0),(0,-1),(0,1)]:
        r, c = row+dr, col+dc
        if 0 <= r < rows and 0 <= c < cols:
            neighbors.append((r, c))
    return neighbors

def grade_ok(grade, room_grades):
    """Check ±1 grade rule for the whole room."""
    if not room_grades:
        return True
    mn, mx = min(room_grades), max(room_grades)
    return (grade >= mn - 1) and (grade <= mx + 1) and (mx - mn <= 1 or grade in room_grades)

def neighbor_grade_ok(grade, row, col, grid, rows, cols):
    """Check no same grade front/back/left/right."""
    for r, c in get_neighbors(row, col, rows, cols):
        if grid[r][c] is not None and grid[r][c]['grade'] == grade:
            return False
    return True

def assign_seats(students, rooms):
    """
    Assign students to rooms respecting:
    - Room capacity
    - ±1 grade difference in same room
    - No same grade adjacent (up/down/left/right)
    Returns dict: room_code -> 2D grid of student dicts or None
    """
    # Sort students by grade so we fill rooms grade-by-grade
    students = sorted(students, key=lambda s: s['grade'])
    unassigned = list(students)
    results = {}

    for room in rooms:
        code = room['code']
        capacity = room['capacity']
        cols = room['cols']
        rows = -(-capacity // cols)  # ceiling division
        grid = [[None]*cols for _ in range(rows)]
        room_grades = []
        placed = []

        # Try to fill room
        remaining = []
        random.shuffle(unassigned)

        for student in unassigned:
            grade = student['grade']
            placed_here = False

            # Check room-level grade rule first
            if not grade_ok(grade, room_grades):
                remaining.append(student)
                continue

            # Try every seat
            seats = [(r, c) for r in range(rows) for c in range(cols) if grid[r][c] is None]
            random.shuffle(seats)

            for r, c in seats:
                if neighbor_grade_ok(grade, r, c, grid, rows, cols):
                    grid[r][c] = student
                    room_grades.append(grade)
                    placed.append(student)
                    placed_here = True
                    break

            if not placed_here:
                remaining.append(student)

            if len(placed) >= capacity:
                break

        results[code] = {
            'grid': grid,
            'rows': rows,
            'cols': cols,
            'placed': placed,
            'room': room
        }
        unassigned = remaining

    return results, unassigned


# ─────────────────────────────────────────────
#  PDF GENERATOR
# ─────────────────────────────────────────────

def generate_pdf(results, unassigned, output_path):
    doc = SimpleDocTemplate(
        output_path,
        pagesize=landscape(A4),
        leftMargin=1.5*cm, rightMargin=1.5*cm,
        topMargin=1.5*cm, bottomMargin=1.5*cm
    )
    styles = getSampleStyleSheet()
    story = []

    title_style = ParagraphStyle('Title', fontSize=16, fontName='Helvetica-Bold',
                                  alignment=TA_CENTER, spaceAfter=6)
    room_style  = ParagraphStyle('Room',  fontSize=12, fontName='Helvetica-Bold',
                                  alignment=TA_CENTER, spaceAfter=4)
    sub_style   = ParagraphStyle('Sub',   fontSize=9,  fontName='Helvetica',
                                  alignment=TA_CENTER, spaceAfter=10, textColor=colors.grey)
    note_style  = ParagraphStyle('Note',  fontSize=8,  fontName='Helvetica-Oblique',
                                  textColor=colors.red)

    story.append(Paragraph("Exam Seating Plan", title_style))
    story.append(Spacer(1, 0.3*cm))

    GRADE_COLORS = [
        colors.HexColor('#E8F5E9'), colors.HexColor('#E3F2FD'),
        colors.HexColor('#FFF3E0'), colors.HexColor('#F3E5F5'),
        colors.HexColor('#FCE4EC'), colors.HexColor('#E0F7FA'),
        colors.HexColor('#FFFDE7'), colors.HexColor('#F1F8E9'),
    ]

    grade_color_map = {}
    color_idx = 0

    for room_code, data in results.items():
        grid = data['grid']
        rows = data['rows']
        cols = data['cols']
        room = data['room']
        placed = data['placed']

        story.append(Paragraph(f"Room: {room_code}", room_style))
        story.append(Paragraph(
            f"Capacity: {room['capacity']}  |  Students assigned: {len(placed)}  |  Layout: {rows} rows × {cols} cols",
            sub_style
        ))

        # Build table data — header row
        header = [f"Col {c+1}" for c in range(cols)]
        table_data = [[""] + header]

        for r in range(rows):
            row_label = f"Row {r+1}"
            row_data = [row_label]
            for c in range(cols):
                student = grid[r][c]
                if student:
                    cell = f"{student['name']}\nID: {student['id']}\nGrade: {student['grade']}"
                else:
                    cell = "—"
                row_data.append(cell)
            table_data.append(row_data)

        col_width = (25*cm) / (cols + 1)
        row_height = 1.6*cm

        t = Table(table_data,
                  colWidths=[col_width]*(cols+1),
                  rowHeights=[0.8*cm] + [row_height]*rows)

        # Base style
        style_cmds = [
            ('FONTNAME',  (0,0), (-1,0),  'Helvetica-Bold'),
            ('FONTSIZE',  (0,0), (-1,0),  8),
            ('BACKGROUND',(0,0), (-1,0),  colors.HexColor('#37474F')),
            ('TEXTCOLOR', (0,0), (-1,0),  colors.white),
            ('ALIGN',     (0,0), (-1,-1), 'CENTER'),
            ('VALIGN',    (0,0), (-1,-1), 'MIDDLE'),
            ('FONTNAME',  (0,1), (0,-1),  'Helvetica-Bold'),
            ('FONTSIZE',  (0,1), (0,-1),  8),
            ('BACKGROUND',(0,1), (0,-1),  colors.HexColor('#ECEFF1')),
            ('FONTNAME',  (1,1), (-1,-1), 'Helvetica'),
            ('FONTSIZE',  (1,1), (-1,-1), 7),
            ('GRID',      (0,0), (-1,-1), 0.5, colors.HexColor('#B0BEC5')),
            ('ROWBACKGROUNDS', (1,1), (-1,-1), [colors.white, colors.HexColor('#F9F9F9')]),
        ]

        # Color cells by grade
        for r in range(rows):
            for c in range(cols):
                student = grid[r][c]
                if student:
                    g = student['grade']
                    if g not in grade_color_map:
                        grade_color_map[g] = GRADE_COLORS[color_idx % len(GRADE_COLORS)]
                        color_idx += 1
                    style_cmds.append(('BACKGROUND', (c+1, r+1), (c+1, r+1), grade_color_map[g]))

        t.setStyle(TableStyle(style_cmds))
        story.append(t)
        story.append(Spacer(1, 0.8*cm))

    # Legend
    if grade_color_map:
        story.append(Paragraph("Grade colour legend:", sub_style))
        legend_data = [["Grade", "Colour"] + [f"Grade {g}" for g in sorted(grade_color_map)]]
        legend_row  = ["", ""] + [" ██ " for _ in sorted(grade_color_map)]
        legend_table_data = [
            [f"Grade {g}" for g in sorted(grade_color_map)]
        ]
        # Simple text legend
        legend_text = "   ".join([f"Grade {g}" for g in sorted(grade_color_map)])
        story.append(Paragraph(legend_text, sub_style))

    # Unassigned
    if unassigned:
        story.append(Spacer(1, 0.4*cm))
        story.append(Paragraph(
            f"⚠ {len(unassigned)} student(s) could not be assigned (check room capacity and grade rules):",
            note_style
        ))
        for s in unassigned:
            story.append(Paragraph(f"  • {s['name']} — ID: {s['id']} — Grade: {s['grade']}", note_style))

    doc.build(story)


# ─────────────────────────────────────────────
#  GUI
# ─────────────────────────────────────────────

class SeatingApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Exam Seating Planner")
        self.geometry("780x680")
        self.resizable(True, True)
        self.configure(bg="#F5F5F5")

        self.students = []
        self.rooms = []
        self.excel_path = tk.StringVar(value="No file selected")

        self._build_ui()

    # ── UI BUILDER ──────────────────────────

    def _build_ui(self):
        # Header
        hdr = tk.Frame(self, bg="#263238", pady=14)
        hdr.pack(fill="x")
        tk.Label(hdr, text="Exam Seating Planner", font=("Helvetica", 17, "bold"),
                 bg="#263238", fg="white").pack()
        tk.Label(hdr, text="Upload student database · Add rooms · Generate seating plan PDF",
                 font=("Helvetica", 9), bg="#263238", fg="#90A4AE").pack()

        # Main scroll area
        main = tk.Frame(self, bg="#F5F5F5")
        main.pack(fill="both", expand=True, padx=20, pady=14)

        # ── SECTION 1: Upload Excel
        self._section(main, "1  Upload Student Database")

        file_row = tk.Frame(main, bg="#F5F5F5")
        file_row.pack(fill="x", pady=(0,4))
        tk.Button(file_row, text="Browse Excel file", command=self._browse_excel,
                  bg="#37474F", fg="white", font=("Helvetica", 10),
                  relief="flat", padx=10, pady=5, cursor="hand2").pack(side="left")
        tk.Label(file_row, textvariable=self.excel_path, bg="#F5F5F5",
                 fg="#607D8B", font=("Helvetica", 9)).pack(side="left", padx=10)

        # Column mapping
        map_frame = tk.LabelFrame(main, text=" Column names in your Excel file ",
                                   bg="#F5F5F5", fg="#455A64", font=("Helvetica", 9))
        map_frame.pack(fill="x", pady=(4, 10))

        self.col_name  = self._labeled_entry(map_frame, "Student name column:", "Name", 0)
        self.col_id    = self._labeled_entry(map_frame, "Student ID column:",   "StudentID", 1)
        self.col_grade = self._labeled_entry(map_frame, "Grade column:",        "Grade", 2)

        # Student count label
        self.student_lbl = tk.Label(main, text="No students loaded", bg="#F5F5F5",
                                     fg="#78909C", font=("Helvetica", 9, "italic"))
        self.student_lbl.pack(anchor="w")

        # ── SECTION 2: Rooms
        self._section(main, "2  Add Exam Rooms")

        room_input = tk.Frame(main, bg="#F5F5F5")
        room_input.pack(fill="x", pady=(0, 6))

        self.room_code     = self._inline_entry(room_input, "Room code", 10)
        self.room_capacity = self._inline_entry(room_input, "Capacity", 6)
        self.room_cols     = self._inline_entry(room_input, "Seats per row", 6)

        tk.Button(room_input, text="Add room", command=self._add_room,
                  bg="#455A64", fg="white", font=("Helvetica", 10),
                  relief="flat", padx=10, pady=4, cursor="hand2").pack(side="left", padx=(10,0))

        # Room list
        list_frame = tk.Frame(main, bg="#F5F5F5")
        list_frame.pack(fill="x", pady=(0,10))

        cols = ("code","capacity","cols")
        self.room_tree = ttk.Treeview(list_frame, columns=cols, show="headings", height=5)
        self.room_tree.heading("code",     text="Room code")
        self.room_tree.heading("capacity", text="Capacity")
        self.room_tree.heading("cols",     text="Seats per row")
        self.room_tree.column("code",     width=160)
        self.room_tree.column("capacity", width=100)
        self.room_tree.column("cols",     width=120)
        self.room_tree.pack(side="left", fill="x", expand=True)

        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.room_tree.yview)
        self.room_tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")

        tk.Button(main, text="Remove selected room", command=self._remove_room,
                  bg="#F5F5F5", fg="#B71C1C", font=("Helvetica", 9),
                  relief="flat", cursor="hand2").pack(anchor="w")

        # ── SECTION 3: Generate
        self._section(main, "3  Generate Seating Plan")

        btn_row = tk.Frame(main, bg="#F5F5F5")
        btn_row.pack(fill="x", pady=(0,8))

        tk.Button(btn_row, text="⚡  Generate & Save PDF", command=self._generate,
                  bg="#1B5E20", fg="white", font=("Helvetica", 12, "bold"),
                  relief="flat", padx=16, pady=8, cursor="hand2").pack(side="left")

        # Status
        self.status_var = tk.StringVar(value="Ready.")
        tk.Label(main, textvariable=self.status_var, bg="#F5F5F5",
                 fg="#546E7A", font=("Helvetica", 9, "italic"),
                 wraplength=700, justify="left").pack(anchor="w")

    def _section(self, parent, text):
        tk.Label(parent, text=text, font=("Helvetica", 11, "bold"),
                 bg="#F5F5F5", fg="#263238").pack(anchor="w", pady=(10, 4))

    def _labeled_entry(self, parent, label, default, row):
        f = tk.Frame(parent, bg="#F5F5F5")
        f.grid(row=row, column=0, sticky="w", padx=10, pady=3)
        tk.Label(f, text=label, bg="#F5F5F5", fg="#455A64",
                 font=("Helvetica", 9), width=26, anchor="w").pack(side="left")
        e = tk.Entry(f, font=("Helvetica", 10), width=18,
                     relief="solid", bd=1)
        e.insert(0, default)
        e.pack(side="left")
        return e

    def _inline_entry(self, parent, placeholder, width):
        f = tk.Frame(parent, bg="#F5F5F5")
        f.pack(side="left", padx=(0,8))
        tk.Label(f, text=placeholder, bg="#F5F5F5", fg="#607D8B",
                 font=("Helvetica", 8)).pack(anchor="w")
        e = tk.Entry(f, font=("Helvetica", 10), width=width, relief="solid", bd=1)
        e.pack()
        return e

    # ── ACTIONS ──────────────────────────────

    def _browse_excel(self):
        path = filedialog.askopenfilename(
            title="Select student Excel file",
            filetypes=[("Excel files","*.xlsx *.xls")]
        )
        if not path:
            return
        try:
            wb = openpyxl.load_workbook(path)
            ws = wb.active
            headers = [str(cell.value).strip() if cell.value else "" for cell in next(ws.iter_rows(min_row=1, max_row=1))]

            name_col  = self.col_name.get().strip()
            id_col    = self.col_id.get().strip()
            grade_col = self.col_grade.get().strip()

            if name_col not in headers or id_col not in headers or grade_col not in headers:
                messagebox.showerror("Column Error",
                    f"Could not find columns: '{name_col}', '{id_col}', '{grade_col}'.\n\n"
                    f"Columns found in file: {', '.join(h for h in headers if h)}\n\n"
                    "Please update the column names above and try again.")
                return

            ni = headers.index(name_col)
            ii = headers.index(id_col)
            gi = headers.index(grade_col)

            self.students = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                name  = str(row[ni]).strip() if row[ni] else ""
                sid   = str(row[ii]).strip() if row[ii] else ""
                try:
                    grade = int(row[gi])
                except:
                    continue
                if name and sid:
                    self.students.append({'name': name, 'id': sid, 'grade': grade})

            self.excel_path.set(os.path.basename(path))
            self.student_lbl.config(
                text=f"✓ {len(self.students)} students loaded",
                fg="#2E7D32"
            )
            self.status_var.set(f"Loaded {len(self.students)} students from {os.path.basename(path)}")

        except Exception as ex:
            messagebox.showerror("Error loading file", str(ex))

    def _add_room(self):
        code = self.room_code.get().strip()
        cap  = self.room_capacity.get().strip()
        cols = self.room_cols.get().strip()

        if not code:
            messagebox.showwarning("Missing info", "Please enter a room code."); return
        if not cap.isdigit() or int(cap) < 1:
            messagebox.showwarning("Invalid capacity", "Capacity must be a positive number."); return
        if not cols.isdigit() or int(cols) < 1:
            messagebox.showwarning("Invalid seats/row", "Seats per row must be a positive number."); return
        if any(r['code'] == code for r in self.rooms):
            messagebox.showwarning("Duplicate", f"Room '{code}' already added."); return

        room = {'code': code, 'capacity': int(cap), 'cols': int(cols)}
        self.rooms.append(room)
        self.room_tree.insert("", "end", values=(code, cap, cols))
        self.room_code.delete(0, "end")
        self.room_capacity.delete(0, "end")
        self.room_cols.delete(0, "end")
        self.status_var.set(f"Room '{code}' added. Total rooms: {len(self.rooms)}")

    def _remove_room(self):
        sel = self.room_tree.selection()
        if not sel:
            messagebox.showinfo("Select a room", "Click a room in the list first."); return
        for item in sel:
            code = self.room_tree.item(item)['values'][0]
            self.rooms = [r for r in self.rooms if r['code'] != code]
            self.room_tree.delete(item)
        self.status_var.set(f"Room removed. Total rooms: {len(self.rooms)}")

    def _generate(self):
        if not self.students:
            messagebox.showwarning("No students", "Please load a student Excel file first."); return
        if not self.rooms:
            messagebox.showwarning("No rooms", "Please add at least one room."); return

        total_capacity = sum(r['capacity'] for r in self.rooms)
        if total_capacity < len(self.students):
            if not messagebox.askyesno("Capacity warning",
                f"Total room capacity ({total_capacity}) is less than students ({len(self.students)}).\n"
                "Some students may not be assigned. Continue?"):
                return

        out_path = filedialog.asksaveasfilename(
            title="Save seating plan PDF",
            defaultextension=".pdf",
            filetypes=[("PDF files","*.pdf")]
        )
        if not out_path:
            return

        self.status_var.set("Generating seating plan... please wait.")
        self.update()

        try:
            results, unassigned = assign_seats(list(self.students), list(self.rooms))
            generate_pdf(results, unassigned, out_path)

            msg = f"✓ PDF saved to: {os.path.basename(out_path)}\n"
            msg += f"  Students assigned: {len(self.students) - len(unassigned)} / {len(self.students)}"
            if unassigned:
                msg += f"\n  ⚠ {len(unassigned)} student(s) could not be placed — see PDF for details."
            self.status_var.set(msg)
            messagebox.showinfo("Done!", msg)

            # Open the PDF automatically
            os.startfile(out_path)

        except Exception as ex:
            messagebox.showerror("Error", f"Something went wrong:\n{str(ex)}")
            self.status_var.set("Error during generation.")


# ─────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────

if __name__ == "__main__":
    app = SeatingApp()
    app.mainloop()
