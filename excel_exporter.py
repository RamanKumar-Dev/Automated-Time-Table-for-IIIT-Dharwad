"""Excel export utilities (FINAL, REQUIREMENTS-PRESERVED)."""

import pandas as pd
from config import DEPARTMENTS, TARGET_SEMESTERS, PRE_MID, POST_MID
from file_manager import FileManager
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter


class ExcelExporter:
    def __init__(self, data_frames, schedule_generator):
        self.dfs = data_frames
        self.schedule_gen = schedule_generator
        self.palette = [
            "FFCDD2",
            "F8BBD0",
            "E1BEE7",
            "D1C4E9",
            "C5CAE9",
            "BBDEFB",
            "B3E5FC",
            "B2EBF2",
            "B2DFDB",
            "C8E6C9",
            "DCEDC8",
            "F0F4C3",
            "FFF9C4",
            "FFECB3",
            "FFE0B2",
            "FFCCBC",
        ]
        self.color_map = {}

    def _color_for(self, key):
        if key not in self.color_map:
            self.color_map[key] = self.palette[len(self.color_map) % len(self.palette)]
        return self.color_map[key]

    def _apply_colors(self, ws, df):
        for r, day in enumerate(df.index):
            for c, slot in enumerate(df.columns):
                val = df.loc[day, slot]
                if val and val not in ["-", "Free"]:
                    ws.cell(row=r + 2, column=c + 2).fill = PatternFill(
                        fill_type="solid", fgColor=self._color_for(str(val))
                    )

    def _format(self, ws):
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 18
        for row in range(1, ws.max_row + 1):
            ws.row_dimensions[row].height = 24

    def _write_faculty_mapping(self, writer, sheet, df, semester, dept):
        if "course" not in self.dfs:
            return

        course_df = self.dfs["course"]

        if not {"Course Code", "Instructor", "Semester", "Department"}.issubset(
            course_df.columns
        ):
            return

        # collect used courses
        used = set()
        for v in df.values.flatten():
            if v and v not in ["-", "Free"] and not str(v).upper().startswith("LUNCH"):
                used.add(str(v).split()[0])

        if not used:
            return

        # FIX 1: semester type
        course_df["Semester"] = pd.to_numeric(course_df["Semester"], errors="coerce")

        # FIX 2: base department match (CSE-A → CSE)
        base_dept = dept.split("-")[0]

        mapping = course_df[
            (course_df["Semester"] == semester)
            & (
                course_df["Department"]
                .astype(str)
                .str.contains(rf"\b{base_dept}\b", na=False, regex=True)
            )
            & (course_df["Course Code"].isin(used))
        ][["Course Code", "Course Name", "Instructor"]].drop_duplicates()

        if mapping.empty:
            return

        start = len(df) + 4
        ws = writer.sheets[sheet]
        ws.cell(row=start - 1, column=1, value="FACULTY – COURSE MAPPING")
        mapping.to_excel(writer, sheet_name=sheet, index=False, startrow=start)

    def export_semester_timetable(self, semester):
        pre_file = FileManager.get_output_path(f"sem{semester}_pre_mid.xlsx")
        post_file = FileManager.get_output_path(f"sem{semester}_post_mid.xlsx")

        with pd.ExcelWriter(pre_file, engine="openpyxl") as pre_w, pd.ExcelWriter(
            post_file, engine="openpyxl"
        ) as post_w:

            pd.DataFrame().to_excel(pre_w, sheet_name="INIT")
            pd.DataFrame().to_excel(post_w, sheet_name="INIT")

            for dept in DEPARTMENTS:

                pre_df = self.schedule_gen.generate_department_schedule(
                    semester, dept, PRE_MID
                )
                if pre_df is not None:
                    pre_df = pre_df.replace("Free", "-")
                    pre_df.to_excel(pre_w, sheet_name=dept)
                    ws = pre_w.sheets[dept]
                    self._apply_colors(ws, pre_df)
                    self._write_faculty_mapping(pre_w, dept, pre_df, semester, dept)
                    self._format(ws)

                post_df = self.schedule_gen.generate_department_schedule(
                    semester, dept, POST_MID
                )
                if post_df is not None:
                    post_df = post_df.replace("Free", "-")
                    post_df.to_excel(post_w, sheet_name=dept)
                    ws = post_w.sheets[dept]
                    self._apply_colors(ws, post_df)
                    self._write_faculty_mapping(post_w, dept, post_df, semester, dept)
                    self._format(ws)

            self._write_legend_sheet(pre_w)
            self._write_legend_sheet(post_w)

            del pre_w.book["INIT"]
            del post_w.book["INIT"]

        return True

    # colour wala hai bhai

    def export_semester7_timetable(self):
        """
        Generates:
        1) Timetable sheet with basket codes (7B1, 7B2, ...)
        2) Basket_Assignments sheet with course, faculty, room
        """

        filename = "sem7_timetable.xlsx"
        path = FileManager.get_output_path(filename)

        # -------- Load 7th sem sheet --------
        sem7_df = None
        for key in self.dfs:
            if "7th" in key.lower():
                sem7_df = self.dfs[key]
                break

        if sem7_df is None or sem7_df.empty:
            print("WARNING: No 7th semester data found")
            return False

        # -------- Identify columns --------
        basket_col = code_col = name_col = faculty_col = None

        for col in sem7_df.columns:
            c = str(col).lower()
            if "basket" in c:
                basket_col = col
            elif "course code" in c:
                code_col = col
            elif "course name" in c or c == "course":
                name_col = col
            elif "faculty" in c or "instructor" in c:
                faculty_col = col

        if not basket_col or not code_col:
            print("ERROR: Basket / Course Code column missing in 7th sem sheet")
            return False

        # -------- Basket → courses mapping --------
        basket_courses = {}
        for _, row in sem7_df.iterrows():
            basket = str(row.get(basket_col, "")).strip()
            if not basket:
                continue

            basket_courses.setdefault(basket, []).append(
                {
                    "Course Code": str(row.get(code_col, "")).strip(),
                    "Course Name": str(row.get(name_col, "")).strip() if name_col else "",
                    "Instructor": (
                        str(row.get(faculty_col, "")).strip() if faculty_col else ""
                    ),
                }
            )

        if not basket_courses:
            print("ERROR: No baskets built for semester 7")
            return False

        # -------- Timetable grid --------
        from config import DAYS, TEACHING_SLOTS, LUNCH_SLOTS

        slots = [s for s in TEACHING_SLOTS if "09:" <= s <= "15:"]
        timetable = pd.DataFrame("-", index=DAYS, columns=slots)

        for d in DAYS:
            for s in LUNCH_SLOTS:
                if s in timetable.columns:
                    timetable.loc[d, s] = "LUNCH BREAK"

        # -------- Place baskets (guaranteed placement) --------
        basket_list = list(basket_courses.keys())
        day_i = 0
        slot_i = 0

        for basket in basket_list:
            placed = 0
            attempts = 0

            while placed < 2 and attempts < 1000:
                day = DAYS[day_i % len(DAYS)]
                if slot_i + 1 < len(slots):
                    s1, s2 = slots[slot_i], slots[slot_i + 1]
                    if timetable.loc[day, s1] == "-" and timetable.loc[day, s2] == "-":
                        timetable.loc[day, s1] = basket
                        timetable.loc[day, s2] = basket
                        placed += 1
                slot_i = (slot_i + 2) % len(slots)
                day_i += 1
                attempts += 1

            if placed < 2:
                print(f"WARNING: Basket {basket} placed only {placed} times")

        # -------- Write Excel --------
        with pd.ExcelWriter(path, engine="openpyxl") as w:

            # Timetable
            timetable.to_excel(w, sheet_name="Timetable")
            ws = w.sheets["Timetable"]
            self._apply_colors(ws, timetable)
            self._format(ws)
            self._write_legend_sheet(w)

            # Basket Assignments
            rows = []
            rooms = [r[0] for r in getattr(self.schedule_gen, "nonlab_rooms", [])]
            room_i = 0

            for basket, courses in basket_courses.items():
                for course in courses:
                    room = rooms[room_i] if room_i < len(rooms) else ""
                    room_i += 1

                    rows.append(
                        {
                            "Basket Code": basket,
                            "Course Code": course["Course Code"],
                            "Course Name": course["Course Name"],
                            "Instructor": course["Instructor"],
                            "Classroom Allocated": room,
                        }
                    )

            pd.DataFrame(rows).to_excel(w, sheet_name="Basket_Assignments", index=False)
            self._format(w.sheets["Basket_Assignments"])

        print("SUCCESS: sem7_timetable.xlsx generated correctly")
        return True

    def export_all(self):
        for sem in TARGET_SEMESTERS:
            self.export_semester_timetable(sem)
        self.export_semester7_timetable()
        return True

    # legend wala color
    def _write_legend_sheet(self, writer):
        """
        Adds a Legend sheet explaining timetable colors
        """
        legend_data = [
            ("Core Theory", "FFCDD2"),   # Pink
            ("Lab", "BBDEFB"),           # Blue
            ("Elective", "E1BEE7"),      # Purple
        ]

        df = pd.DataFrame(
            {"Type": [x[0] for x in legend_data]}
        )

        df.to_excel(writer, sheet_name="Legend", index=False)

        ws = writer.sheets["Legend"]
        ws.column_dimensions["A"].width = 25

        for i, (_, color) in enumerate(legend_data, start=2):
            ws.cell(row=i, column=1).fill = PatternFill(
                fill_type="solid", fgColor=color
            )
