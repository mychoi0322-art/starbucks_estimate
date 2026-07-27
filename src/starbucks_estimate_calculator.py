import base64
import json
import os
import shutil
import subprocess
import sys

if getattr(sys, "frozen", False):
    sys.path.insert(0, getattr(sys, "_MEIPASS", os.path.dirname(sys.executable)))

import tkinter as tk
from datetime import date
from datetime import datetime
from tkinter import filedialog
from tkinter import messagebox
from tkinter import ttk

from openpyxl import load_workbook


def ko(text):
    return text.encode("ascii").decode("unicode_escape")


AREA_FIELDS = [
    ("hall", ko(r"\ud640")),
    ("bar", ko(r"\ubc14")),
    ("workroom", ko(r"\ubc31\ub8f8")),
    ("condiment_bar", ko(r"\ucee8\ub514\uba3c\ud2b8\ubc14")),
    ("rest_area", ko(r"\ud734\uac8c\uacf5\uac04")),
    ("locker_room", ko(r"\ub77d\ucee4\ub8f8")),
    ("toilet", ko(r"\ud654\uc7a5\uc2e4")),
]

RESULT_FIELDS = [
    ("work_total", ko(r"\ubc14+\ubc31\ub8f8+\ucee8\ub514\uba3c\ud2b8\ubc14")),
    ("total", ko(r"\uc804\uccb4\uba74\uc801")),
    ("toilet", ko(r"\ud654\uc7a5\uc2e4 \ucd1d\uba74\uc801")),
]

WORK_TYPES = [
    ko(r"\uc2e0\uaddc"),
    ko(r"\ub9ac\ub274\uc5bc(Major)"),
    ko(r"\ub9ac\ub274\uc5bc(Minor)"),
]

PROCESS_LABELS = {
    "plumbing": ko(r"\uae09\ubc30\uc218"),
    "hvac": ko(r"\uacf5\uc870"),
    "fire": ko(r"\uc18c\ubc29"),
    "toilet_work": ko(r"\ud654\uc7a5\uc2e4"),
}

PLUMBING_AREA_CELLS = {
    "water": "F5",
    "water_night": "F6",
    "drain": "F7",
    "drain_night": "F8",
}

HVAC_AREA_CELLS = {
    "hvac": "F22",
    "hvac_night": "F23",
    "duct_removal": "F24",
}

HVAC_COUNT_CELLS = {
    "diffuser": "F18",
    "sirocco_fan": "F20",
}

TOILET_AREA_CELLS = {
    "water": "F26",
    "drain": "F27",
}

TOILET_COUNT_CELLS = {
    "toilet_bowl": "F28",
    "urinal": "F29",
    "sink": "F30",
    "removal": "F31",
}

FIRE_AREA_CELLS = {
    "down": "F38",
    "down_night": "F39",
    "updown": "F40",
    "updown_night": "F41",
}

PLUMBING_LABELS = {
    "water": ko(r"\uae09\uc218"),
    "water_night": ko(r"\uae09\uc218(\uc57c)"),
    "drain": ko(r"\ubc30\uc218"),
    "drain_night": ko(r"\ubc30\uc218(\uc57c)"),
    "cleaning": ko(r"\uc138\ucc99"),
}

HVAC_LABELS = {
    "hvac": ko(r"\uacf5\uc870"),
    "hvac_night": ko(r"\uacf5\uc870(\uc57c)"),
    "duct_removal": ko(r"\ub2e5\ud2b8\ucca0\uac70"),
}

HVAC_COUNT_LABELS = {
    "sirocco_fan": ko(r"\uc2dc\ub85c\ucf54\ud32c"),
    "diffuser": ko(r"\ub514\ud4e8\uc800"),
}

TOILET_WORK_LABELS = {
    "water": ko(r"\uae09\uc218"),
    "drain": ko(r"\ubc30\uc218"),
}

TOILET_COUNT_LABELS = {
    "toilet_bowl": ko(r"\uc591\ubcc0\uae30"),
    "urinal": ko(r"\uc18c\ubcc0\uae30"),
    "sink": ko(r"\uc138\uba74\ub300"),
    "removal": ko(r"\ucca0\uac70"),
}

FIRE_LABELS = {
    "down": ko(r"\ud558\ud5a5\uc2dd"),
    "down_night": ko(r"\ud558\ud5a5\uc2dd(\uc57c)"),
    "updown": ko(r"\uc0c1\ud558\ud5a5\uc2dd"),
    "updown_night": ko(r"\uc0c1\ud558\ud5a5\uc2dd(\uc57c)"),
}

TOILET_DETAIL_LABELS = {
    "men_toilet": ko(r"\ub0a8\uc790\ud654\uc7a5\uc2e4"),
    "women_toilet": ko(r"\uc5ec\uc790\ud654\uc7a5\uc2e4"),
    "common_toilet": ko(r"\uae30\ud0c0/\uacf5\uc6a9"),
}


def calculate_totals(floor_rows):
    raw_totals = {
        "hall": 0.0,
        "bar": 0.0,
        "workroom": 0.0,
        "condiment_bar": 0.0,
        "rest_area": 0.0,
        "locker_room": 0.0,
        "toilet": 0.0,
        "men_toilet": 0.0,
        "women_toilet": 0.0,
        "common_toilet": 0.0,
    }
    for data in floor_rows:
        for key, value in data.items():
            if key in raw_totals:
                raw_totals[key] += value

    return {
        "work_total": round(raw_totals["bar"] + raw_totals["workroom"] + raw_totals["condiment_bar"], 2),
        "total": round(sum(raw_totals[key] for key, _ in AREA_FIELDS), 2),
        "toilet": round(raw_totals["toilet"], 2),
    }


def safe_filename(value):
    invalid_chars = '<>:"/\\|?*'
    cleaned = "".join("_" if char in invalid_chars else char for char in value.strip())
    return cleaned or "output"


def convert_xls_to_xlsx(input_path, output_path):
    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)
    script = f"""
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {{
    $workbook = $excel.Workbooks.Open('{input_path}')
    $workbook.SaveAs('{output_path}', 51)
    $workbook.Close($false)
}} finally {{
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}}
"""
    encoded = base64.b64encode(script.encode("utf-16le")).decode("ascii")
    result = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
        capture_output=True,
        text=False,
        timeout=120,
    )
    if result.returncode != 0:
        stderr = (result.stderr or b"").decode("utf-8", errors="ignore").strip()
        stdout = (result.stdout or b"").decode("utf-8", errors="ignore").strip()
        raise RuntimeError(stderr or stdout or "xls to xlsx conversion failed")


class FloorInput:
    def __init__(self, parent, floor_no, on_change):
        self.frame = ttk.LabelFrame(parent, text=f"{floor_no}{ko(r'\uce35')}")
        self.floor_no = floor_no
        self.on_change = on_change
        self.entries = {}
        self.auto_condiment = tk.BooleanVar(value=False)
        self.auto_condiment_applied = False
        self.split_toilet = tk.BooleanVar(value=False)

        for col, (key, label) in enumerate(AREA_FIELDS):
            ttk.Label(self.frame, text=label).grid(row=0, column=col, padx=4, pady=3)
            entry = ttk.Entry(self.frame, width=9)
            entry.grid(row=1, column=col, padx=4, pady=3)
            entry.bind("<KeyRelease>", self.handle_change)
            self.entries[key] = entry

        ttk.Checkbutton(
            self.frame,
            text=ko(r"\ucee8\ub514\uba3c\ud2b8\ubc14 \uc790\ub3d9 \uacc4\uc0b0"),
            variable=self.auto_condiment,
            command=self.apply_auto_condiment,
        ).grid(row=2, column=0, columnspan=2, sticky="w", padx=4, pady=4)

        ttk.Checkbutton(
            self.frame,
            text=ko(r"\ud654\uc7a5\uc2e4 \uc138\ubd84\ud654"),
            variable=self.split_toilet,
            command=self.toggle_toilet_split,
        ).grid(row=2, column=2, columnspan=2, sticky="w", padx=4, pady=4)

        self.toilet_detail_frame = ttk.Frame(self.frame)
        self.toilet_entries = {}
        for col, (key, label) in enumerate(
            [
                ("men_toilet", ko(r"\ub0a8\uc790\ud654\uc7a5\uc2e4")),
                ("women_toilet", ko(r"\uc5ec\uc790\ud654\uc7a5\uc2e4")),
                ("common_toilet", ko(r"\uae30\ud0c0/\uacf5\uc6a9")),
            ]
        ):
            ttk.Label(self.toilet_detail_frame, text=label).grid(row=0, column=col, padx=4, pady=3)
            entry = ttk.Entry(self.toilet_detail_frame, width=11)
            entry.grid(row=1, column=col, padx=4, pady=3)
            entry.bind("<KeyRelease>", self.handle_change)
            self.toilet_entries[key] = entry

    def grid(self, row):
        self.frame.grid(row=row, column=0, sticky="ew", padx=6, pady=4)

    def handle_change(self, event=None):
        self.on_change()

    def number(self, entry):
        value = entry.get().strip()
        if not value:
            return 0.0
        return float(value)

    def set_entry(self, key, value):
        entry = self.entries[key]
        entry.delete(0, tk.END)
        if value != "":
            entry.insert(0, str(value))

    def apply_auto_condiment(self):
        if self.auto_condiment.get() and not self.auto_condiment_applied:
            hall = self.number(self.entries["hall"])
            self.set_entry("hall", round(max(hall - 1.1, 0), 2))
            self.set_entry("condiment_bar", 1.1)
            self.entries["condiment_bar"].state(["disabled"])
            self.auto_condiment_applied = True
            self.on_change()
            return

        if not self.auto_condiment.get() and self.auto_condiment_applied:
            self.entries["condiment_bar"].state(["!disabled"])
            hall = self.number(self.entries["hall"])
            self.set_entry("hall", round(hall + 1.1, 2))
            self.set_entry("condiment_bar", "")
            self.auto_condiment_applied = False
            self.on_change()

    def toggle_toilet_split(self):
        if self.split_toilet.get():
            self.toilet_detail_frame.grid(row=3, column=0, columnspan=7, sticky="w", padx=4, pady=4)
            self.entries["toilet"].state(["disabled"])
        else:
            self.toilet_detail_frame.grid_forget()
            self.entries["toilet"].state(["!disabled"])
        self.on_change()

    def load_values(self, data):
        for key, value in data.items():
            if key in self.entries:
                self.set_entry(key, value if value != 0 else "")

        auto_condiment = bool(data.get("auto_condiment", False))
        self.auto_condiment.set(auto_condiment)
        self.auto_condiment_applied = auto_condiment
        if auto_condiment:
            self.entries["condiment_bar"].state(["disabled"])
        else:
            self.entries["condiment_bar"].state(["!disabled"])

        split_toilet = bool(data.get("split_toilet", False))
        self.split_toilet.set(split_toilet)
        if split_toilet:
            self.toilet_detail_frame.grid(row=3, column=0, columnspan=7, sticky="w", padx=4, pady=4)
            self.entries["toilet"].state(["disabled"])
            for key in ["men_toilet", "women_toilet", "common_toilet"]:
                value = data.get(key, 0)
                self.toilet_entries[key].delete(0, tk.END)
                if value != 0:
                    self.toilet_entries[key].insert(0, str(value))
        else:
            self.toilet_detail_frame.grid_forget()
            self.entries["toilet"].state(["!disabled"])

    def values(self):
        data = {key: self.number(entry) for key, entry in self.entries.items()}
        data["men_toilet"] = 0.0
        data["women_toilet"] = 0.0
        data["common_toilet"] = 0.0

        if self.split_toilet.get():
            data["men_toilet"] = self.number(self.toilet_entries["men_toilet"])
            data["women_toilet"] = self.number(self.toilet_entries["women_toilet"])
            data["common_toilet"] = self.number(self.toilet_entries["common_toilet"])
            data["toilet"] = data["men_toilet"] + data["women_toilet"] + data["common_toilet"]

        data["split_toilet"] = self.split_toilet.get()
        data["auto_condiment"] = self.auto_condiment.get()
        return data


class EstimateCalculatorApp:
    def __init__(self, root):
        self.root = root
        self.root.title(ko(r"\uc0d8\ud50c\uacac\uc801\uc11c \uc790\ub3d9\uc0dd\uc131\uae30"))
        self.root.geometry("980x720")
        self.root.minsize(900, 640)

        self.floor_checks = {
            1: tk.BooleanVar(value=True),
            2: tk.BooleanVar(value=False),
            3: tk.BooleanVar(value=False),
            4: tk.BooleanVar(value=False),
        }
        self.floor_inputs_by_no = {}
        self.floor_inputs = []
        self.result_vars = {key: tk.StringVar(value="0") for key, _ in RESULT_FIELDS}
        self.selected_file_path = ""
        self.selected_file_var = tk.StringVar(value=ko(r"\uc120\ud0dd\ub41c \ud30c\uc77c \uc5c6\uc74c"))
        self.store_name_var = tk.StringVar(value="")
        self.work_type_var = tk.StringVar(value=ko(r"\ub9ac\ub274\uc5bc(Major)"))
        self.multiplier_var = tk.StringVar(value="1")
        self.start_year_var = tk.StringVar(value="")
        self.start_month_var = tk.StringVar(value="")
        self.start_day_var = tk.StringVar(value="")
        self.finish_year_var = self.start_year_var
        self.finish_month_var = tk.StringVar(value="")
        self.finish_day_var = tk.StringVar(value="")
        self.open_year_var = self.start_year_var
        self.open_month_var = tk.StringVar(value="")
        self.open_day_var = tk.StringVar(value="")
        self.process_vars = {key: tk.BooleanVar(value=False) for key in PROCESS_LABELS}
        self.process_detail_frames = {}
        self.plumbing_vars = {
            "water": tk.BooleanVar(value=False),
            "water_night": tk.BooleanVar(value=False),
            "drain": tk.BooleanVar(value=False),
            "drain_night": tk.BooleanVar(value=False),
            "cleaning": tk.BooleanVar(value=False),
        }
        self.hvac_vars = {
            "hvac": tk.BooleanVar(value=False),
            "hvac_night": tk.BooleanVar(value=False),
            "duct_removal": tk.BooleanVar(value=False),
        }
        self.hvac_count_vars = {
            "sirocco_fan": tk.StringVar(value=""),
            "diffuser": tk.StringVar(value=""),
        }
        self.toilet_work_vars = {
            "water": tk.BooleanVar(value=False),
            "drain": tk.BooleanVar(value=False),
        }
        self.toilet_count_vars = {
            "toilet_bowl": tk.StringVar(value=""),
            "urinal": tk.StringVar(value=""),
            "sink": tk.StringVar(value=""),
            "removal": tk.StringVar(value=""),
        }
        self.fire_vars = {
            "down": tk.BooleanVar(value=False),
            "down_night": tk.BooleanVar(value=False),
            "updown": tk.BooleanVar(value=False),
            "updown_night": tk.BooleanVar(value=False),
        }

        self.build_ui()
        self.rebuild_floors()

    def build_ui(self):
        file_frame = ttk.Frame(self.root)
        file_frame.pack(fill="x", padx=12, pady=(10, 4))
        ttk.Button(file_frame, text=ko(r"\ud30c\uc77c \uc120\ud0dd"), command=self.select_file).pack(side="left")
        ttk.Button(file_frame, text=ko(r"\uc791\uc5c5 \uc800\uc7a5"), command=self.save_work).pack(side="left", padx=(6, 0))
        ttk.Button(file_frame, text=ko(r"\uc791\uc5c5 \ubd88\ub7ec\uc624\uae30"), command=self.load_work).pack(side="left", padx=(6, 0))
        ttk.Label(file_frame, textvariable=self.selected_file_var, width=70).pack(side="left", padx=8)

        info_frame = ttk.Frame(self.root)
        info_frame.pack(fill="x", padx=12, pady=(0, 8))
        ttk.Label(info_frame, text=ko(r"\uc810\ud3ec\uba85")).pack(side="left", padx=(0, 4))
        ttk.Entry(info_frame, textvariable=self.store_name_var, width=22).pack(side="left")

        ttk.Label(info_frame, text=ko(r"\uc810\ud3ec\uad6c\ubd84")).pack(side="left", padx=(20, 4))
        for work_type in WORK_TYPES:
            ttk.Radiobutton(
                info_frame,
                text=work_type,
                value=work_type,
                variable=self.work_type_var,
            ).pack(side="left", padx=3)

        date_frame = ttk.Frame(self.root)
        date_frame.pack(fill="x", padx=12, pady=(0, 8))
        digit_cmd = (self.root.register(self.validate_digits), "%P")
        self.add_date_inputs(
            date_frame,
            ko(r"\uacf5\uc0ac \ucc29\uacf5\uc77c"),
            self.start_year_var,
            self.start_month_var,
            self.start_day_var,
            digit_cmd,
        )
        ttk.Label(date_frame, text="   ").pack(side="left")
        self.add_date_inputs(
            date_frame,
            ko(r"\uacf5\uc0ac \uc900\uacf5\uc77c"),
            self.finish_year_var,
            self.finish_month_var,
            self.finish_day_var,
            digit_cmd,
            include_year=False,
        )
        ttk.Label(date_frame, text="   ").pack(side="left")
        self.add_date_inputs(
            date_frame,
            ko(r"\uc624\ud508\uc77c"),
            self.open_year_var,
            self.open_month_var,
            self.open_day_var,
            digit_cmd,
            include_year=False,
        )

        top = ttk.Frame(self.root)
        top.pack(fill="x", padx=12, pady=(0, 6))
        ttk.Label(top, text=ko(r"\uce35 \uc120\ud0dd")).pack(side="left")
        for floor_no in range(1, 5):
            cb = ttk.Checkbutton(
                top,
                text=f"{floor_no}{ko(r'\uce35')}",
                variable=self.floor_checks[floor_no],
                command=lambda n=floor_no: self.toggle_floor(n),
            )
            cb.pack(side="left", padx=4)
            if floor_no == 1:
                cb.state(["disabled"])

        ttk.Label(top, text=ko(r"\uac00\uc911\uce58")).pack(side="left", padx=(18, 4))
        multiplier_entry = ttk.Entry(top, textvariable=self.multiplier_var, width=8)
        multiplier_entry.pack(side="left")
        multiplier_entry.bind("<KeyRelease>", lambda event: self.update_results())

        ttk.Button(
            top,
            text=ko(r"\ud30c\uc77c \ub0b4\ubcf4\ub0b4\uae30"),
            command=self.export_file,
        ).pack(side="left", padx=(20, 4))

        result_frame = ttk.LabelFrame(self.root, text=ko(r"\uacc4\uc0b0 \uacb0\uacfc"))
        result_frame.pack(fill="x", padx=12, pady=(0, 6))
        for col, (key, label) in enumerate(RESULT_FIELDS):
            box = ttk.Frame(result_frame)
            box.grid(row=0, column=col, sticky="ew", padx=8, pady=6)
            result_frame.columnconfigure(col, weight=1)
            ttk.Label(box, text=label).pack(anchor="w")
            ttk.Label(box, textvariable=self.result_vars[key], font=("", 14, "bold")).pack(anchor="w")

        process_frame = ttk.LabelFrame(self.root, text=ko(r"\uacf5\uc815\uc120\ud0dd"))
        process_frame.pack(fill="x", padx=12, pady=(0, 6))
        for key, label in PROCESS_LABELS.items():
            ttk.Checkbutton(
                process_frame,
                text=label,
                variable=self.process_vars[key],
                command=lambda k=key: self.toggle_process(k),
            ).pack(side="left", padx=8, pady=6)

        detail_wrap = ttk.Frame(self.root)
        detail_wrap.pack(fill="x", padx=12, pady=(0, 6))
        self.build_process_detail_frames(detail_wrap)

        body = ttk.Frame(self.root)
        body.pack(fill="both", expand=True, padx=8, pady=(0, 4))
        canvas = tk.Canvas(body)
        scrollbar = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
        self.floor_container = ttk.Frame(canvas)
        self.floor_container.bind(
            "<Configure>",
            lambda event: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas.create_window((0, 0), window=self.floor_container, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def validate_digits(self, value):
        return value == "" or value.isdigit()

    def add_date_inputs(self, parent, label, year_var, month_var, day_var, digit_cmd, include_year=True):
        ttk.Label(parent, text=label).pack(side="left", padx=(0, 4))
        if include_year:
            ttk.Entry(parent, textvariable=year_var, width=6, validate="key", validatecommand=digit_cmd).pack(side="left")
            ttk.Label(parent, text=ko(r"\ub144")).pack(side="left", padx=(2, 4))
        ttk.Entry(parent, textvariable=month_var, width=4, validate="key", validatecommand=digit_cmd).pack(side="left")
        ttk.Label(parent, text=ko(r"\uc6d4")).pack(side="left", padx=(2, 4))
        ttk.Entry(parent, textvariable=day_var, width=4, validate="key", validatecommand=digit_cmd).pack(side="left")
        ttk.Label(parent, text=ko(r"\uc77c")).pack(side="left", padx=(2, 4))

    def build_process_detail_frames(self, parent):
        plumbing = ttk.LabelFrame(parent, text=PROCESS_LABELS["plumbing"])
        self.process_detail_frames["plumbing"] = plumbing
        for col, (key, label) in enumerate(
            [
                ("water", ko(r"\uae09\uc218")),
                ("water_night", ko(r"\uae09\uc218(\uc57c)")),
                ("drain", ko(r"\ubc30\uc218")),
                ("drain_night", ko(r"\ubc30\uc218(\uc57c)")),
                ("cleaning", ko(r"\uc138\ucc99")),
            ]
        ):
            ttk.Checkbutton(plumbing, text=label, variable=self.plumbing_vars[key]).grid(
                row=0, column=col, sticky="w", padx=5, pady=4
            )

        hvac = ttk.LabelFrame(parent, text=PROCESS_LABELS["hvac"])
        self.process_detail_frames["hvac"] = hvac
        for col, (key, label) in enumerate(
            [
                ("hvac", ko(r"\uacf5\uc870")),
                ("hvac_night", ko(r"\uacf5\uc870(\uc57c)")),
                ("duct_removal", ko(r"\ub2e5\ud2b8\ucca0\uac70")),
            ]
        ):
            ttk.Checkbutton(hvac, text=label, variable=self.hvac_vars[key]).grid(
                row=0, column=col, sticky="w", padx=5, pady=4
            )
        ttk.Label(hvac, text=ko(r"\uc2dc\ub85c\ucf54\ud32c")).grid(row=0, column=3, padx=(14, 3), pady=4)
        sirocco = ttk.Entry(hvac, textvariable=self.hvac_count_vars["sirocco_fan"], width=7)
        sirocco.grid(row=0, column=4, padx=3, pady=4)
        sirocco.bind("<KeyRelease>", lambda event: self.update_results())
        ttk.Label(hvac, text=ko(r"\ub514\ud4e8\uc800")).grid(row=1, column=3, padx=(14, 3), pady=4)
        diffuser = ttk.Entry(hvac, textvariable=self.hvac_count_vars["diffuser"], width=7)
        diffuser.grid(row=1, column=4, padx=3, pady=4)
        diffuser.bind("<KeyRelease>", lambda event: self.update_results())

        toilet_work = ttk.LabelFrame(parent, text=PROCESS_LABELS["toilet_work"])
        self.process_detail_frames["toilet_work"] = toilet_work
        for col, (key, label) in enumerate(
            [
                ("water", ko(r"\uae09\uc218")),
                ("drain", ko(r"\ubc30\uc218")),
            ]
        ):
            ttk.Checkbutton(toilet_work, text=label, variable=self.toilet_work_vars[key]).grid(
                row=0, column=col, sticky="w", padx=5, pady=4
            )
        for col, (key, label) in enumerate(
            [
                ("toilet_bowl", ko(r"\uc591\ubcc0\uae30")),
                ("urinal", ko(r"\uc18c\ubcc0\uae30")),
                ("sink", ko(r"\uc138\uba74\ub300")),
                ("removal", ko(r"\ucca0\uac70")),
            ],
            start=0,
        ):
            ttk.Label(toilet_work, text=label).grid(row=1, column=col * 2, padx=(5, 3), pady=4)
            entry = ttk.Entry(toilet_work, textvariable=self.toilet_count_vars[key], width=7)
            entry.grid(row=1, column=col * 2 + 1, padx=3, pady=4)
            entry.bind("<KeyRelease>", lambda event: self.update_results())

        fire = ttk.LabelFrame(parent, text=PROCESS_LABELS["fire"])
        self.process_detail_frames["fire"] = fire
        for col, (key, label) in enumerate(
            [
                ("down", ko(r"\ud558\ud5a5\uc2dd")),
                ("down_night", ko(r"\ud558\ud5a5\uc2dd(\uc57c)")),
                ("updown", ko(r"\uc0c1\ud558\ud5a5\uc2dd")),
                ("updown_night", ko(r"\uc0c1\ud558\ud5a5\uc2dd(\uc57c)")),
            ]
        ):
            ttk.Checkbutton(fire, text=label, variable=self.fire_vars[key]).grid(
                row=0, column=col, sticky="w", padx=5, pady=4
            )

    def rebuild_floors(self):
        saved_values = {}
        for floor_input in self.floor_inputs:
            saved_values[floor_input.floor_no] = floor_input.values()

        for widget in self.floor_container.winfo_children():
            widget.destroy()

        self.floor_inputs = []
        self.floor_inputs_by_no = {}
        for floor_no in range(1, 5):
            if self.floor_checks[floor_no].get():
                floor_input = FloorInput(self.floor_container, floor_no, self.update_results)
                if floor_no in saved_values:
                    floor_input.load_values(saved_values[floor_no])
                floor_input.grid(len(self.floor_inputs))
                self.floor_inputs.append(floor_input)
                self.floor_inputs_by_no[floor_no] = floor_input
        self.update_results()

    def toggle_process(self, process_key):
        if not self.process_vars[process_key].get():
            self.reset_process(process_key)
        self.refresh_process_details()

    def refresh_process_details(self):
        row = 0
        for key in PROCESS_LABELS:
            frame = self.process_detail_frames[key]
            frame.grid_forget()
            if self.process_vars[key].get():
                frame.grid(row=row, column=0, sticky="ew", pady=2)
                row += 1

    def reset_process(self, process_key):
        bool_groups = {
            "plumbing": [self.plumbing_vars],
            "hvac": [self.hvac_vars],
            "toilet_work": [self.toilet_work_vars],
            "fire": [self.fire_vars],
        }
        text_groups = {
            "hvac": [self.hvac_count_vars],
            "toilet_work": [self.toilet_count_vars],
        }
        for group in bool_groups.get(process_key, []):
            for var in group.values():
                var.set(False)
        for group in text_groups.get(process_key, []):
            for var in group.values():
                var.set("")

    def parse_count(self, value):
        value = value.strip()
        if not value:
            return 0
        number = float(value)
        return int(number) if number.is_integer() else number

    def parse_date(self, year_var, month_var, day_var, label):
        year = year_var.get().strip()
        month = month_var.get().strip()
        day = day_var.get().strip()
        if not year or not month or not day:
            raise ValueError(label + ko(r"\uc744/\ub97c \ubaa8\ub450 \uc785\ub825\ud574\uc8fc\uc138\uc694."))
        parsed = date(int(year), int(month), int(day))
        return parsed, f"{parsed.year:04d}{ko(r'\ub144')} {parsed.month}{ko(r'\uc6d4')} {parsed.day}{ko(r'\uc77c')}"

    def construction_dates(self):
        start_date, start_text = self.parse_date(
            self.start_year_var,
            self.start_month_var,
            self.start_day_var,
            ko(r"\uacf5\uc0ac \ucc29\uacf5\uc77c"),
        )
        finish_date, finish_text = self.parse_date(
            self.finish_year_var,
            self.finish_month_var,
            self.finish_day_var,
            ko(r"\uacf5\uc0ac \uc900\uacf5\uc77c"),
        )
        open_date, open_text = self.parse_date(
            self.open_year_var,
            self.open_month_var,
            self.open_day_var,
            ko(r"\uc624\ud508\uc77c"),
        )
        duration_days = (finish_date - start_date).days
        if duration_days < 0:
            raise ValueError(ko(r"\uacf5\uc0ac \uc900\uacf5\uc77c\uc740 \ucc29\uacf5\uc77c\ubcf4\ub2e4 \ube60\ub97c \uc218 \uc5c6\uc2b5\ub2c8\ub2e4."))
        return start_text, finish_text, open_text, duration_days

    def scaled_totals(self):
        totals = self.calculate()
        multiplier = float(self.multiplier_var.get().strip() or 1)
        return {key: round(value * multiplier, 2) for key, value in totals.items()}

    def write_process_values(self, ws, totals):
        work_total = totals["work_total"]
        total = totals["total"]
        toilet_total = totals["toilet"]

        for key, cell in PLUMBING_AREA_CELLS.items():
            if self.process_vars["plumbing"].get() and self.plumbing_vars[key].get():
                ws[cell] = work_total
        if self.process_vars["plumbing"].get() and self.plumbing_vars["cleaning"].get():
            ws["F12"] = 1

        for key, cell in HVAC_AREA_CELLS.items():
            if self.process_vars["hvac"].get() and self.hvac_vars[key].get():
                ws[cell] = total
        if self.process_vars["hvac"].get():
            for key, cell in HVAC_COUNT_CELLS.items():
                ws[cell] = self.parse_count(self.hvac_count_vars[key].get())

        for key, cell in TOILET_AREA_CELLS.items():
            if self.process_vars["toilet_work"].get() and self.toilet_work_vars[key].get():
                ws[cell] = toilet_total
        if self.process_vars["toilet_work"].get():
            for key, cell in TOILET_COUNT_CELLS.items():
                ws[cell] = self.parse_count(self.toilet_count_vars[key].get())

        for key, cell in FIRE_AREA_CELLS.items():
            if self.process_vars["fire"].get() and self.fire_vars[key].get():
                ws[cell] = total

    def yes_no(self, value):
        return ko(r"\uc608") if value else ko(r"\uc544\ub2c8\uc624")

    def format_history_value(self, value):
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)

    def selected_detail_text(self, enabled, vars_by_key, labels_by_key):
        if not enabled:
            return ko(r"\uc120\ud0dd \uc548\ud568")
        selected = [labels_by_key[key] for key, var in vars_by_key.items() if var.get()]
        return ", ".join(selected) if selected else ko(r"\uc138\ubd80 \uc120\ud0dd \uc5c6\uc74c")

    def count_detail_lines(self, title, vars_by_key, labels_by_key):
        lines = [f"[{title} {ko(r'\uc218\ub7c9')}]"]
        for key, label in labels_by_key.items():
            lines.append(f"- {label}: {vars_by_key[key].get().strip() or '0'}")
        return lines

    def build_history_text(self, output_path, start_text, finish_text, open_text, duration_days, totals):
        timestamp = datetime.now()
        lines = [
            ko(r"\uc0d8\ud50c\uacac\uc801\uc11c \uc790\ub3d9\uc0dd\uc131\uae30 \ud788\uc2a4\ud1a0\ub9ac"),
            "=" * 44,
            f"{ko(r'\uc800\uc7a5\uc2dc\uac01')}: {timestamp.strftime('%Y-%m-%d %H:%M:%S')}",
            f"{ko(r'\uc6d0\ubcf8\ud30c\uc77c')}: {self.selected_file_path}",
            f"{ko(r'\uacb0\uacfc\ud30c\uc77c')}: {output_path}",
            "",
            ko(r"[\uae30\ubcf8 \uc815\ubcf4]"),
            f"- {ko(r'\uc810\ud3ec\uba85')}: {self.store_name_var.get().strip()}",
            f"- {ko(r'\uc810\ud3ec\uad6c\ubd84')}: {self.work_type_var.get().strip()}",
            f"- {ko(r'\uacf5\uc0ac \ucc29\uacf5\uc77c')}: {start_text}",
            f"- {ko(r'\uacf5\uc0ac \uc900\uacf5\uc77c')}: {finish_text}",
            f"- {ko(r'\uc624\ud508\uc77c')}: {open_text}",
            f"- {ko(r'\uacf5\uc0ac\uae30\uac04')}: {duration_days}{ko(r'\uc77c')}",
            f"- {ko(r'\uac00\uc911\uce58')}: {self.multiplier_var.get().strip() or '1'}",
            "",
            ko(r"[\uacc4\uc0b0 \uacb0\uacfc]"),
        ]

        for key, label in RESULT_FIELDS:
            lines.append(f"- {label}: {self.format_history_value(totals[key])}")

        lines.extend(["", ko(r"[\uce35\ubcc4 \uc785\ub825\uac12]")])
        for floor_input in self.floor_inputs:
            data = floor_input.values()
            lines.append(f"{floor_input.floor_no}{ko(r'\uce35')}")
            lines.append(f"- {ko(r'\ucee8\ub514\uba3c\ud2b8\ubc14 \uc790\ub3d9 \uacc4\uc0b0')}: {self.yes_no(floor_input.auto_condiment.get())}")
            lines.append(f"- {ko(r'\ud654\uc7a5\uc2e4 \uc138\ubd84\ud654')}: {self.yes_no(data['split_toilet'])}")
            for key, label in AREA_FIELDS:
                lines.append(f"- {label}: {self.format_history_value(data[key])}")
            if data["split_toilet"]:
                for key, label in TOILET_DETAIL_LABELS.items():
                    lines.append(f"- {label}: {self.format_history_value(data[key])}")
            lines.append("")

        lines.extend(
            [
                ko(r"[\uacf5\uc815 \uc120\ud0dd]"),
                f"- {PROCESS_LABELS['plumbing']}: {self.yes_no(self.process_vars['plumbing'].get())} / "
                f"{self.selected_detail_text(self.process_vars['plumbing'].get(), self.plumbing_vars, PLUMBING_LABELS)}",
                f"- {PROCESS_LABELS['hvac']}: {self.yes_no(self.process_vars['hvac'].get())} / "
                f"{self.selected_detail_text(self.process_vars['hvac'].get(), self.hvac_vars, HVAC_LABELS)}",
                f"- {PROCESS_LABELS['toilet_work']}: {self.yes_no(self.process_vars['toilet_work'].get())} / "
                f"{self.selected_detail_text(self.process_vars['toilet_work'].get(), self.toilet_work_vars, TOILET_WORK_LABELS)}",
                f"- {PROCESS_LABELS['fire']}: {self.yes_no(self.process_vars['fire'].get())} / "
                f"{self.selected_detail_text(self.process_vars['fire'].get(), self.fire_vars, FIRE_LABELS)}",
                "",
            ]
        )
        lines.extend(self.count_detail_lines(PROCESS_LABELS["hvac"], self.hvac_count_vars, HVAC_COUNT_LABELS))
        lines.extend([""])
        lines.extend(self.count_detail_lines(PROCESS_LABELS["toilet_work"], self.toilet_count_vars, TOILET_COUNT_LABELS))
        lines.append("")
        return "\n".join(lines)

    def save_history_file(self, output_path, start_text, finish_text, open_text, duration_days, totals):
        folder = os.path.dirname(output_path)
        base_name = os.path.splitext(os.path.basename(output_path))[0]
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        history_path = os.path.join(folder, f"{base_name}_{ko(r'\ud788\uc2a4\ud1a0\ub9ac')}_{timestamp}.txt")
        text = self.build_history_text(output_path, start_text, finish_text, open_text, duration_days, totals)
        with open(history_path, "w", encoding="utf-8-sig") as history_file:
            history_file.write(text)
        return history_path

    def build_work_data(self, output_path=""):
        floors = []
        for floor_input in self.floor_inputs:
            floor_data = floor_input.values()
            floor_data["floor"] = floor_input.floor_no
            floors.append(floor_data)

        return {
            "version": 1,
            "saved_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "source_file": self.selected_file_path,
            "output_file": output_path,
            "store": {
                "name": self.store_name_var.get().strip(),
                "work_type": self.work_type_var.get().strip(),
            },
            "dates": {
                "start": {
                    "year": self.start_year_var.get().strip(),
                    "month": self.start_month_var.get().strip(),
                    "day": self.start_day_var.get().strip(),
                },
                "finish": {
                    "year": self.finish_year_var.get().strip(),
                    "month": self.finish_month_var.get().strip(),
                    "day": self.finish_day_var.get().strip(),
                },
                "open": {
                    "year": self.open_year_var.get().strip(),
                    "month": self.open_month_var.get().strip(),
                    "day": self.open_day_var.get().strip(),
                },
            },
            "multiplier": self.multiplier_var.get().strip() or "1",
            "floors": floors,
            "processes": {
                "plumbing": {
                    "enabled": self.process_vars["plumbing"].get(),
                    "options": {key: var.get() for key, var in self.plumbing_vars.items()},
                },
                "hvac": {
                    "enabled": self.process_vars["hvac"].get(),
                    "options": {key: var.get() for key, var in self.hvac_vars.items()},
                    "counts": {key: var.get().strip() for key, var in self.hvac_count_vars.items()},
                },
                "toilet_work": {
                    "enabled": self.process_vars["toilet_work"].get(),
                    "options": {key: var.get() for key, var in self.toilet_work_vars.items()},
                    "counts": {key: var.get().strip() for key, var in self.toilet_count_vars.items()},
                },
                "fire": {
                    "enabled": self.process_vars["fire"].get(),
                    "options": {key: var.get() for key, var in self.fire_vars.items()},
                },
            },
        }

    def write_work_file(self, path, output_path=""):
        data = self.build_work_data(output_path)
        with open(path, "w", encoding="utf-8-sig") as work_file:
            json.dump(data, work_file, ensure_ascii=False, indent=2)
        return path

    def set_vars(self, variables, values):
        if not isinstance(values, dict):
            return
        for key, var in variables.items():
            if key in values:
                var.set(values[key])

    def apply_work_data(self, data):
        if not isinstance(data, dict) or data.get("version") != 1:
            raise ValueError(ko(r"\uc9c0\uc6d0\ud558\uc9c0 \uc54a\ub294 \uc791\uc5c5 \ud30c\uc77c\uc785\ub2c8\ub2e4."))

        store = data.get("store", {})
        self.store_name_var.set(store.get("name", ""))
        self.work_type_var.set(store.get("work_type", WORK_TYPES[1]))
        self.multiplier_var.set(str(data.get("multiplier", "1")))

        dates = data.get("dates", {})
        date_groups = {
            "start": (self.start_year_var, self.start_month_var, self.start_day_var),
            "finish": (self.finish_year_var, self.finish_month_var, self.finish_day_var),
            "open": (self.open_year_var, self.open_month_var, self.open_day_var),
        }
        for key, variables in date_groups.items():
            values = dates.get(key, {})
            parts = ("year", "month", "day") if key == "start" else ("month", "day")
            target_vars = variables if key == "start" else variables[1:]
            for part, var in zip(parts, target_vars):
                var.set(str(values.get(part, "")))

        floor_rows = data.get("floors", [])
        floor_map = {}
        for row in floor_rows:
            if not isinstance(row, dict):
                continue
            try:
                floor_no = int(row.get("floor"))
            except (TypeError, ValueError):
                continue
            if 1 <= floor_no <= 4:
                floor_map[floor_no] = row

        enabled_floors = set(floor_map)
        enabled_floors.add(1)
        for floor_no, var in self.floor_checks.items():
            var.set(floor_no in enabled_floors)
        self.floor_inputs = []
        self.floor_inputs_by_no = {}
        self.rebuild_floors()
        for floor_no, row in floor_map.items():
            if floor_no in self.floor_inputs_by_no:
                self.floor_inputs_by_no[floor_no].load_values(row)

        processes = data.get("processes", {})
        process_groups = {
            "plumbing": (self.plumbing_vars, None),
            "hvac": (self.hvac_vars, self.hvac_count_vars),
            "toilet_work": (self.toilet_work_vars, self.toilet_count_vars),
            "fire": (self.fire_vars, None),
        }
        for key, (option_vars, count_vars) in process_groups.items():
            process_data = processes.get(key, {})
            self.process_vars[key].set(bool(process_data.get("enabled", False)))
            self.set_vars(option_vars, process_data.get("options", {}))
            if count_vars is not None:
                self.set_vars(count_vars, process_data.get("counts", {}))
        self.refresh_process_details()

        source_path = str(data.get("source_file", "") or "")
        missing_source = ""
        if source_path and os.path.isfile(source_path):
            self.selected_file_path = source_path
            self.selected_file_var.set(source_path)
        else:
            self.selected_file_path = ""
            missing_source = source_path
            if source_path:
                self.selected_file_var.set(
                    ko(r"\uc6d0\ubcf8 \ud30c\uc77c\uc744 \ub2e4\uc2dc \uc120\ud0dd\ud574\uc8fc\uc138\uc694: ") + source_path
                )
            else:
                self.selected_file_var.set(ko(r"\uc120\ud0dd\ub41c \ud30c\uc77c \uc5c6\uc74c"))

        self.update_results()
        return missing_source

    def save_work(self):
        try:
            initial_dir = os.path.dirname(self.selected_file_path) if self.selected_file_path else os.getcwd()
            initial_name = safe_filename(self.store_name_var.get().strip() or ko(r"\uc791\uc5c5"))
            path = filedialog.asksaveasfilename(
                title=ko(r"\uc791\uc5c5 \uc800\uc7a5"),
                initialdir=initial_dir,
                initialfile=initial_name + ".json",
                defaultextension=".json",
                filetypes=[("JSON work files", "*.json"), ("All files", "*.*")],
            )
            if not path:
                return
            self.write_work_file(path)
            messagebox.showinfo(ko(r"\uc791\uc5c5 \uc800\uc7a5 \uc644\ub8cc"), path)
        except Exception as exc:
            messagebox.showerror(ko(r"\uc624\ub958"), str(exc))

    def load_work(self):
        path = filedialog.askopenfilename(
            title=ko(r"\uc791\uc5c5 \ubd88\ub7ec\uc624\uae30"),
            filetypes=[("JSON work files", "*.json"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8-sig") as work_file:
                data = json.load(work_file)
            missing_source = self.apply_work_data(data)
            message = ko(r"\uc791\uc5c5 \uc815\ubcf4\ub97c \ubd88\ub7ec\uc654\uc2b5\ub2c8\ub2e4.") + f"\n\n{path}"
            if missing_source:
                message += (
                    "\n\n"
                    + ko(r"\uc6d0\ubcf8 \uc5d1\uc140 \ud30c\uc77c\uc744 \ucc3e\uc744 \uc218 \uc5c6\uc2b5\ub2c8\ub2e4. ")
                    + ko(r"\ud30c\uc77c \uc120\ud0dd \ubc84\ud2bc\uc73c\ub85c \ub2e4\uc2dc \uc120\ud0dd\ud574\uc8fc\uc138\uc694.")
                )
            messagebox.showinfo(ko(r"\uc791\uc5c5 \ubd88\ub7ec\uc624\uae30 \uc644\ub8cc"), message)
        except Exception as exc:
            messagebox.showerror(ko(r"\uc624\ub958"), str(exc))

    def select_file(self):
        file_path = filedialog.askopenfilename(
            title=ko(r"\ud30c\uc77c \uc120\ud0dd"),
            filetypes=[
                ("Excel files", "*.xls *.xlsx"),
                ("All files", "*.*"),
            ],
        )
        if not file_path:
            return
        self.selected_file_path = file_path
        self.selected_file_var.set(file_path)

    def export_file(self):
        file_path = self.selected_file_path
        store_name = self.store_name_var.get().strip()
        work_type = self.work_type_var.get().strip()

        if not file_path:
            messagebox.showwarning(ko(r"\ud655\uc778"), ko(r"\uba3c\uc800 \ud30c\uc77c\uc744 \uc120\ud0dd\ud574\uc8fc\uc138\uc694."))
            return
        if not store_name:
            messagebox.showwarning(ko(r"\ud655\uc778"), ko(r"\uc810\ud3ec\uba85\uc744 \uc785\ub825\ud574\uc8fc\uc138\uc694."))
            return

        try:
            start_text, finish_text, open_text, duration_days = self.construction_dates()
            source_folder = os.path.dirname(file_path)
            folder_name = f"{datetime.now().strftime('%Y%m%d')}_{safe_filename(store_name)}"
            folder = os.path.join(source_folder, folder_name)
            os.makedirs(folder, exist_ok=True)
            base_name = os.path.splitext(os.path.basename(file_path))[0]
            output_base = base_name.replace("0000", safe_filename(store_name))
            output_path = os.path.join(folder, output_base + ".xlsx")

            ext = os.path.splitext(file_path)[1].lower()
            if ext == ".xls":
                convert_xls_to_xlsx(file_path, output_path)
            elif ext == ".xlsx":
                shutil.copyfile(file_path, output_path)
            else:
                raise ValueError(ko(r".xls \ub610\ub294 .xlsx \ud30c\uc77c\ub9cc \uc0ac\uc6a9\ud560 \uc218 \uc788\uc2b5\ub2c8\ub2e4."))

            wb = load_workbook(output_path)
            info_ws = wb["Information"]
            info_ws["B3"] = store_name
            info_ws["B4"] = work_type
            info_ws["B6"] = start_text
            info_ws["B7"] = finish_text
            info_ws["B8"] = open_text
            info_ws["B6"].number_format = "@"
            info_ws["B7"].number_format = "@"
            info_ws["B8"].number_format = "@"
            info_ws["B9"] = f"{ko(r'\uacf5\uc0ac\uae30\uac04')} {duration_days}{ko(r'\uc77c')}"
            info_ws["B9"].number_format = "@"

            quantity_ws = wb[ko(r"\uc218\ub7c9\uc0b0\ucd9c\uadfc\uac70")]
            totals = self.scaled_totals()
            self.write_process_values(quantity_ws, totals)
            wb.save(output_path)
            wb.close()
            history_path = self.save_history_file(
                output_path,
                start_text,
                finish_text,
                open_text,
                duration_days,
                totals,
            )
            work_path = os.path.splitext(history_path)[0] + ".json"
            self.write_work_file(work_path, output_path)

            messagebox.showinfo(
                ko(r"\ub0b4\ubcf4\ub0b4\uae30 \uc644\ub8cc"),
                ko(r"\ud30c\uc77c\uc774 \uc0dd\uc131\ub418\uc5c8\uc2b5\ub2c8\ub2e4.")
                + f"\n\n{output_path}\n\n{ko(r'\ud788\uc2a4\ud1a0\ub9ac')}\n{history_path}"
                + f"\n\n{ko(r'\uc791\uc5c5 \ubcf5\uc6d0 \ud30c\uc77c')}\n{work_path}",
            )
        except Exception as exc:
            messagebox.showerror(ko(r"\uc624\ub958"), str(exc))

    def calculate(self):
        return calculate_totals([floor_input.values() for floor_input in self.floor_inputs])

    def update_results(self):
        try:
            totals = self.scaled_totals()
        except ValueError:
            for key, _ in RESULT_FIELDS:
                self.result_vars[key].set(ko(r"\uc22b\uc790 \uc624\ub958"))
            return

        for key, _ in RESULT_FIELDS:
            self.result_vars[key].set(str(totals[key]))

    def toggle_floor(self, floor_no):
        if floor_no == 1:
            self.floor_checks[1].set(True)
            return

        if floor_no == 3 and not self.floor_checks[2].get():
            self.floor_checks[3].set(False)
            return

        if floor_no == 4 and not self.floor_checks[3].get():
            self.floor_checks[4].set(False)
            return

        if floor_no == 2 and not self.floor_checks[2].get():
            self.floor_checks[3].set(False)
            self.floor_checks[4].set(False)

        if floor_no == 3 and not self.floor_checks[3].get():
            self.floor_checks[4].set(False)

        self.rebuild_floors()


if __name__ == "__main__":
    root = tk.Tk()
    EstimateCalculatorApp(root)
    root.mainloop()
