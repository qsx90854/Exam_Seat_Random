"""教室座位隨機安排產生器 - 多年級/多班級 UI (Tkinter)"""

import collections
import ctypes
import datetime
import itertools
import json
import os
import random
import re
import shutil
import sys
import tempfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    from PIL import Image, ImageGrab
except ImportError:
    Image = None
    ImageGrab = None

try:
    import docx
    from docx.enum.section import WD_ORIENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, RGBColor
except ImportError:
    docx = None

ROWS, COLS = 8, 8
TOTAL = ROWS * COLS
# 匯出「試場編號」用的讀取順序：最左上是第1個，再來是往下一格(同一直行)，
# 一直行讀完才換下一行，所以是直行優先(先欄後列)，不是一般閱讀習慣的先列後欄。
READING_ORDER = [r * COLS + c for c in range(COLS) for r in range(ROWS)]
# 座位在 READING_ORDER 裡排第幾個(0 = 試場編號最前面、TOTAL-1 = 最後面)，國際組
# 學生「無條件排在原班級最後面的位置」就是照試場編號的順序從後面保留座位。
READING_ORDER_RANK = {pos: rank for rank, pos in enumerate(READING_ORDER)}
GRADE_COUNT = 3
CLASS_COUNT = 6
CLASS_CHARS = ["忠", "孝", "仁", "愛", "信", "義"]
DEFAULT_GRADE_LABELS = ["七年級", "八年級", "九年級"]
# UI 上的分頁(年級索引 0/1/2)實際對應國中七/八/九年級，匯出 Excel 的年級/試場
# 編號都要用這個真實年級數字，不是分頁索引也不是分頁上可能被改掉的顯示文字。
GRADE_NUMBERS = [7, 8, 9]
# 國際組分法：校內考需要幫國際組學生在原班級教室留最後面的位置；廠商考的
# 國際組學生不用考，完全不排進考場(跟獨立考場一樣)。
INTL_MODE_SCHOOL = "校內考(須排國際組)"
INTL_MODE_VENDOR = "廠商考(不排國際組)"
INTL_MODE_OPTIONS = [INTL_MODE_SCHOOL, INTL_MODE_VENDOR]
# 存檔時用固定代碼，不直接存上面的顯示文字，以後改文字時舊檔才認得出來。
INTL_MODE_CODES = {"school": INTL_MODE_SCHOOL, "vendor": INTL_MODE_VENDOR}

def _build_pairing_catalog():
    """把 6 班兩兩配對成 3 對的所有可能組合固定編號 1~15 號，順序不會變，
    這樣不管什麼時候按自動選擇對應，都可以用「第幾號配對」來指出結果。
    每個班級的來源1固定是自己，只有來源2(配對對象)是可以改的，而且一定
    是雙向的(A 配 B，B 也自動配 A)，所以整體結構就是「把 6 班兩兩分組」。
    """
    def matchings(elements):
        if not elements:
            yield []
            return
        first = elements[0]
        rest = elements[1:]
        for i in range(len(rest)):
            partner = rest[i]
            remaining = rest[:i] + rest[i + 1:]
            for sub in matchings(remaining):
                yield [(first, partner)] + sub

    return list(matchings(list(range(CLASS_COUNT))))


PAIRING_CATALOG = _build_pairing_catalog()

FONT_NAME = "Microsoft JhengHei"
BG = "#f2f4f7"
PRIMARY = "#2563eb"
PRIMARY_DARK = "#1d4ed8"
SEAT_ON = "#16a34a"
SEAT_OFF = "#d1d5db"
BORDER = "#d9dee4"
TEXT_BLUE = "#000000"  # 座位格文字顏色，原本是藍色，改成黑色比較清楚(變數名稱沿用，沒特別改)
CELL_BG_ON = "white"
INTL_HIGHLIGHT_BG = "#fde68a"  # 勾選「標示國際組座位」時，國際組學生座位的底色
CELL_BG_OFF = "#e5e7eb"
# 保留空位：座位存在，但骰座位時不排人。只有螢幕上是淺藍色，匯出 Word 時畫成一般的白色空格。
SEAT_BLOCKED_BG = "#bfdbfe"
SHOW_RESET_BUTTON = False  # 「還原」按鈕先隱藏，暫時用不到；要恢復顯示改成 True 即可


CELL_W, CELL_H = 76, 44
GRID_PAD = 1  # 座位畫布四周的留白，避免最外圈的框線被裁掉
UNDO_LIMIT = 50  # 「復原上一動」最多記幾步；每一步都是一份完整快照，不設上限記憶體會一直長大


def seat_usable(seat):
    """這個座位骰座位時能不能排人：有勾選、而且不是保留空位。凡是要決定「人可以坐哪、
    教室坐得下幾個人」都要用這個判斷，只看 enabled 會把人排進保留空位。"""
    return seat["enabled"] and not seat["blocked"]


class ClassBlock:
    """一個班級的 8x8 座位表：每格顯示 班級中文字 + 座號 + 姓名，並保留勾選功能。

    用單一 Canvas 畫整個 8x8 格線(而不是每格用一堆 Frame/Label/Checkbutton),
    因為 3 年級 x 6 班 x 64 格如果每格都是好幾個小元件，元件總數會破萬，
    Tkinter 在畫面還沒完全重繪完之前截圖/操作就會看到大片黑色方塊的殘影。
    """

    def __init__(self, parent, app, grade_idx, class_idx):
        self.app = app
        self.grade_idx = grade_idx
        self.class_idx = class_idx
        self.class_char = CLASS_CHARS[class_idx]

        # 座位(物理位置)：是否啟用、目前指派的學生({"g":年級,"c":班級,"idx":名冊索引}，None = 尚未排定)
        # 預設每個座位指向「自己班級」同序號的名冊，等於沒有混班。
        # blocked = 保留空位(淺藍)：座位存在、匯出 Word 會畫出空格，但骰座位時不排人。
        self.seats = [
            {"enabled": True, "blocked": False, "assigned": {"g": grade_idx, "c": class_idx, "idx": i}}
            for i in range(TOTAL)
        ]
        # 名冊(學生身分)：座號固定 1~64、姓名可編輯；性別從 Excel 匯入時一併帶入，
        # 只用來給「匯出骰完教室名單」標性別代碼，UI 不提供編輯。
        # 個人規則：
        #   stay_home    留在原班：骰座位時一定要留在自己班級的教室，不能被分去配對班的教室
        #   separate_room 獨立考場：骰座位時完全不用幫他排進任何教室
        #   avoid_with   不與特定人士同考場：存對方的「年級班級座號」代碼(如 "70101")清單
        # is_international 是否為國際組學生(從 Excel「國際」欄位匯入)，校內考模式下
        # 骰座位時會無條件排到原班級教室最後面的位置，詳見 App._roll_grade。
        # removed 是否已被「移除此人」：None = 沒有，{"room": 移除前的座位, "time": 移除時間}
        # = 已移除。姓名刻意留在名冊裡不清掉：清掉的話，載入移除前的座位表會出現
        # 「座位上有人但沒有姓名」的空白列，補回來時也得另外記住他原本叫什麼。
        self.roster = [
            {
                "seatNo": i + 1, "name": "", "gender": "",
                "stay_home": False, "separate_room": False, "avoid_with": [],
                "is_international": False, "removed": None,
            }
            for i in range(TOTAL)
        ]

        self.frame = tk.Frame(parent, bg="white", highlightthickness=1, highlightbackground=BORDER)

        header = tk.Frame(self.frame, bg="white")
        header.pack(side="top", fill="x")
        # 用 grid 做左右對稱的空白欄位，中間的班級名稱才會是真正置中，
        # 不會因為右邊的人數文字把它推偏。
        header.columnconfigure(0, weight=1)
        header.columnconfigure(1, weight=0)
        header.columnconfigure(2, weight=1)

        # 班級顯示文字可以雙擊改成任何文字(預設「忠班」這種)，置中顯示。
        self.class_label_text = f"{self.class_char}班(可雙擊編輯)"
        self.class_label = tk.Label(
            header, text=self.class_label_text, bg="white", fg="black",
            font=(FONT_NAME, 10, "bold"), cursor="xterm",
        )
        self.class_label.grid(row=0, column=1, pady=3)
        self.class_label.bind("<Double-Button-1>", self._edit_class_label)

        # 右側區塊(人數 + 選擇性顯示的還原按鈕)放在最右側。
        right_box = tk.Frame(header, bg="white")
        right_box.grid(row=0, column=2, sticky="e")

        self.count_label = tk.Label(
            right_box, text="", bg="white", fg="#4b5563", font=(FONT_NAME, 9, "bold"),
        )
        self.count_label.pack(side="left", padx=(0, 8), pady=3)

        self.reset_button = tk.Button(
            right_box, text="還原", font=(FONT_NAME, 8), bd=0, padx=4,
            command=self.reset_order, cursor="hand2",
        )
        if SHOW_RESET_BUTTON:
            self.reset_button.pack(side="left", padx=(0, 2), pady=2)

        # 講台橫幅：直接依「年級+班級」自動產生，例如「七年忠班講台」，不能手動改。
        self.podium_label = tk.Label(
            self.frame, bg="#9ca3af", fg="white", font=(FONT_NAME, 10, "bold"),
        )
        self.podium_label.pack(side="top", fill="x", padx=3, pady=(3, 6))
        self._update_podium_label()

        # 畫布四周各多留 GRID_PAD 像素：最右、最下那條外框線剛好畫在格子座標的
        # 邊界上，畫布如果剛好等寬等高，那條線會落在畫布外面被裁掉。
        self.canvas = tk.Canvas(
            self.frame, width=COLS * CELL_W + 2 * GRID_PAD, height=ROWS * CELL_H + 2 * GRID_PAD,
            bg="white", highlightthickness=0,
        )
        self.canvas.pack(side="top", padx=3, pady=3)
        self.canvas.bind("<Button-1>", self._on_canvas_click)
        self.canvas.bind("<Button-3>", self._on_canvas_right_click)

        # 教室下方的組成統計(這間教室的人分別來自哪些班)，由 update_count_label 一起更新。
        self.composition_label = tk.Label(
            self.frame, text="", bg="white", fg="#374151", font=(FONT_NAME, 9),
            anchor="w", justify="left", wraplength=COLS * CELL_W,
        )
        self.composition_label.pack(side="top", fill="x", padx=6, pady=(0, 2))

        self.cell_items = []
        self._build_cells()
        self.refresh_all()

    # ---- 建立格線 ----
    def _build_cells(self):
        for i in range(TOTAL):
            bg_id = self.canvas.create_rectangle(0, 0, 0, 0, outline="black", fill=CELL_BG_ON, width=1)
            line_ids = [self.canvas.create_line(0, 0, 0, 0, fill="black") for _ in range(2)]
            topleft_id = self.canvas.create_text(
                0, 0, text=self.class_char, font=(FONT_NAME, 8, "bold"), fill=TEXT_BLUE,
            )
            topright_id = self.canvas.create_text(0, 0, text="", font=(FONT_NAME, 8, "bold"), fill=TEXT_BLUE)
            name_id = self.canvas.create_text(0, 0, text="", font=(FONT_NAME, 10, "bold"), fill=TEXT_BLUE)
            self.cell_items.append({
                "bg": bg_id, "topleft": topleft_id, "topright": topright_id,
                "name": name_id, "lines": line_ids,
            })
        self._column_layout = None
        self.apply_layout()

    def _place_cell(self, i, x0, x1):
        """把第 i 格的所有圖形放到 x0~x1 這個寬度(列的高度固定)。"""
        items = self.cell_items[i]
        x0, x1 = x0 + GRID_PAD, x1 + GRID_PAD
        y0 = (i // COLS) * CELL_H + GRID_PAD
        y1 = y0 + CELL_H
        y_split = y0 + int(CELL_H * 0.4)
        y_top_mid = y0 + (y_split - y0) / 2
        # 上排分兩欄：[班級字] [座號]；下排整排放姓名
        text_mid = (x0 + x1) / 2

        self.canvas.coords(items["bg"], x0, y0, x1, y1)
        mid_line, split_line = items["lines"]
        self.canvas.coords(mid_line, text_mid, y0, text_mid, y_split)
        self.canvas.coords(split_line, x0, y_split, x1, y_split)
        self.canvas.coords(items["topleft"], (x0 + text_mid) / 2, y_top_mid)
        self.canvas.coords(items["topright"], (text_mid + x1) / 2, y_top_mid)
        self.canvas.coords(items["name"], (x0 + x1) / 2, y_split + (y1 - y_split) / 2)

    def _column_has_content(self, col):
        for r in range(ROWS):
            seat = self.seats[r * COLS + col]
            student = self.app.student_of(seat["assigned"])
            if seat["enabled"] or (student is not None and student["name"].strip()):
                return True
        return False

    def apply_layout(self):
        """決定每個直行畫在哪裡。平常 8 個直行固定等寬；列印模式(匯出 Word)時，
        最左、最右整行沒東西可畫的直行拿掉，剩下的直行以講台中心平均散開、
        每行稍微加寬，座位表才不會整體偏一邊。中間整行空著的直行照樣保留。"""
        total_w = COLS * CELL_W
        layout = [(c * CELL_W, (c + 1) * CELL_W) for c in range(COLS)]
        if self.app.print_mode:
            used = [c for c in range(COLS) if self._column_has_content(c)]
            if used:
                first, last = used[0], used[-1]
                span = last - first + 1
                slot = total_w / span
                cell_w = min(slot, CELL_W * 1.2)
                layout = [(0, 0)] * COLS
                for k, c in enumerate(range(first, last + 1)):
                    x0 = slot * k + (slot - cell_w) / 2
                    layout[c] = (x0, x0 + cell_w)
        if layout == self._column_layout:
            return
        self._column_layout = layout
        for i in range(TOTAL):
            x0, x1 = layout[i % COLS]
            self._place_cell(i, x0, x1)

    # ---- 互動 ----
    def _on_canvas_click(self, event):
        c, r = (event.x - GRID_PAD) // CELL_W, (event.y - GRID_PAD) // CELL_H
        if 0 <= r < ROWS and 0 <= c < COLS:
            i = r * COLS + c
            seat = self.seats[i]
            if self.app.block_mode_var.get():
                # 標記保留空位模式：點一下變淺藍，再點一下恢復一般座位。
                seat["blocked"] = not seat["blocked"]
                seat["enabled"] = True
                action = "標記保留空位" if seat["blocked"] else "取消保留空位"
            else:
                seat["enabled"] = not seat["enabled"]
                seat["blocked"] = False
                action = "開啟座位" if seat["enabled"] else "關閉座位"
            self.refresh_cell(i)
            self.update_count_label()
            room_popup = getattr(self.app, "room_popup", None)
            if room_popup is not None:
                room_popup.refresh_feasible_count()
            self.app.commit(f"{self.room_name()}{action}")

    def _on_canvas_right_click(self, event):
        c, r = (event.x - GRID_PAD) // CELL_W, (event.y - GRID_PAD) // CELL_H
        if not (0 <= r < ROWS and 0 <= c < COLS):
            return
        i = r * COLS + c
        student = self.app.student_of(self.seats[i]["assigned"])
        occupied = student is not None and student["name"].strip() != ""
        if not occupied and not self.seats[i]["enabled"]:
            return
        self.app.open_seat_dialog(self, i, event.x_root, event.y_root)

    def _update_podium_label(self):
        grade_prefix = self.app.grade_labels[self.grade_idx].get()
        if grade_prefix.endswith("級"):
            grade_prefix = grade_prefix[:-1]
        self.podium_label.configure(text=f"{grade_prefix}{self.class_char}班講台")

    def _edit_class_label(self, _event=None):
        new_text = simpledialog.askstring(
            "編輯班級顯示文字", "輸入要顯示的班級名稱：", initialvalue=self.class_label_text,
        )
        if new_text and new_text.strip():
            self.class_label_text = new_text.strip()
            self.class_label.configure(text=self.class_label_text)
            self.app.commit("修改班級顯示文字")

    def room_name(self):
        """這間教室給人看的名稱，例如「七年級忠班」，用在提示訊息和復原按鈕上。"""
        return f"{self.app.grade_labels[self.grade_idx].get()}{self.class_char}班"

    def update_count_label(self):
        # 顯示「骰進這間教室的人數」，不是座位(容量)總數：要有指派到的座位、
        # 而且那個座位對應的學生真的有填姓名，才算一個人。
        #
        # 組成統計跟人數用同一次計算的結果一起更新：任何會改變人數的動作本來就會
        # 呼叫這裡，兩個數字才不會發生「人數變了、統計還停在舊結果」。
        by_class = collections.Counter()
        for s in self.seats:
            assigned = s["assigned"]
            if assigned is None or not s["enabled"]:
                continue
            if assigned["g"] == self.grade_idx and assigned["c"] == self.class_idx:
                student = self.roster[assigned["idx"]]
            else:
                student = self.app.get_class(assigned["g"], assigned["c"]).roster[assigned["idx"]]
            if student["name"].strip():
                by_class[(assigned["g"], assigned["c"])] += 1
        self.count_label.configure(text=f"({sum(by_class.values())}人)")

        # 匯出 Word 截圖(print_mode)時藏起來，不要印進座位表，版面也跟以前一樣。
        if self.app.print_mode:
            self.composition_label.pack_forget()
            return
        if not self.composition_label.winfo_manager():
            self.composition_label.pack(side="top", fill="x", padx=6, pady=(0, 2))
        if by_class:
            # 強制換位置可以跨年級，別的年級的人前面加上年級數字(例如「8忠」)才分得出來。
            parts = "、".join(
                f"{'' if g == self.grade_idx else GRADE_NUMBERS[g]}{CLASS_CHARS[c]} {n}"
                for (g, c), n in sorted(by_class.items())
            )
            text = f"組成：{parts}（共 {sum(by_class.values())} 人）"
        else:
            text = "組成：(尚未排入學生)"
        self.composition_label.configure(text=text)

    def named_indices(self):
        return [i for i, r in enumerate(self.roster) if r["name"].strip() != ""]

    def rollable_indices(self):
        """有填姓名、沒有勾選「獨立考場」、沒有被移除的學生才需要骰進某間教室的
        座位；廠商考模式下國際組學生也不排進考場。"""
        skip_intl = self.app.intl_mode_var.get() == INTL_MODE_VENDOR
        return [
            i for i, r in enumerate(self.roster)
            if r["name"].strip() != "" and not r.get("separate_room", False) and not r.get("removed")
            and not (skip_intl and r.get("is_international", False))
        ]

    def reset_order(self):
        for i, s in enumerate(self.seats):
            s["assigned"] = {"g": self.grade_idx, "c": self.class_idx, "idx": i}
        self.refresh_all()

    # ---- 繪製 ----
    def refresh_cell(self, i):
        seat = self.seats[i]
        items = self.cell_items[i]
        assigned = seat["assigned"]

        student = None
        if assigned is not None:
            if assigned["g"] == self.grade_idx and assigned["c"] == self.class_idx:
                student = self.roster[assigned["idx"]]
            else:
                student = self.app.get_class(assigned["g"], assigned["c"]).roster[assigned["idx"]]

        if student is not None and student["name"].strip():
            # 只有真的骰進一個有填姓名的學生，才顯示他原班級的中文字；
            # 單純指到一個還沒填姓名的名冊格(預設身分對應)不算數。
            topleft_text = CLASS_CHARS[assigned["c"]]
            seatno_text = f"{student['seatNo']:02d}"
            name = student["name"]
            name_text = (name[:4] + "…") if len(name) > 4 else name
        else:
            topleft_text = ""
            seatno_text = "--"
            name_text = ""

        enabled = seat["enabled"]
        highlight = (
            enabled and student is not None and student["name"].strip()
            and student.get("is_international", False) and self.app.highlight_intl_var.get()
        )
        bg = INTL_HIGHLIGHT_BG if highlight else (CELL_BG_ON if enabled else CELL_BG_OFF)
        if seat["blocked"] and not self.app.print_mode:
            bg = SEAT_BLOCKED_BG
        fg = TEXT_BLUE if enabled else "#4b5563"

        # 列印模式(匯出 Word 截圖時)：沒坐人的座位裡面全白；有勾選的留外框，
        # 沒勾選的連外框一起隱藏。旁邊有人坐的座位自己的外框四邊都還在。
        blank = self.app.print_mode and not (student is not None and student["name"].strip())
        if blank:
            seatno_text = ""
            bg = CELL_BG_ON
        inner_state = "hidden" if blank else "normal"
        box_state = "hidden" if blank and not enabled else "normal"

        self.canvas.itemconfigure(items["bg"], fill=bg, state=box_state)
        self.canvas.itemconfigure(items["topleft"], text=topleft_text, fill=fg)
        self.canvas.itemconfigure(items["topright"], text=seatno_text, fill=fg)
        self.canvas.itemconfigure(items["name"], text=name_text, fill=fg)
        for line_id in items["lines"]:
            self.canvas.itemconfigure(line_id, state=inner_state)

    def refresh_all(self):
        self.apply_layout()
        for i in range(TOTAL):
            self.refresh_cell(i)
        self.update_count_label()

    # ---- 存取 ----
    def seats_to_dict(self):
        return {
            "classLabel": self.class_label_text,
            "seats": [
                {"enabled": s["enabled"], "blocked": s["blocked"], "assigned": s["assigned"]} for s in self.seats
            ],
        }

    def seats_from_dict(self, data):
        if isinstance(data, dict):
            # 新版格式：{"classLabel": ..., "seats": [64 筆]}
            if data.get("classLabel"):
                self.class_label_text = data["classLabel"]
                self.class_label.configure(text=self.class_label_text)
            seat_list = data.get("seats", [])
        else:
            # 舊版格式：data 直接就是 64 筆座位資料的 list，沒有班級顯示文字。
            seat_list = data

        if not isinstance(seat_list, list) or len(seat_list) != TOTAL:
            raise ValueError("座位資料筆數需為 64。")
        for i, d in enumerate(seat_list):
            self.seats[i]["enabled"] = bool(d.get("enabled", True))
            # 舊版座位表沒有 blocked，當作沒有保留空位。
            self.seats[i]["blocked"] = bool(d.get("blocked", False)) and self.seats[i]["enabled"]
            assigned = d.get("assigned")
            if isinstance(assigned, int):
                # 舊版格式：assigned 直接存名冊索引，一律代表「自己班級」。
                assigned = {"g": self.grade_idx, "c": self.class_idx, "idx": assigned}
            self.seats[i]["assigned"] = assigned
        self.refresh_all()

    def roster_to_dict(self):
        return [dict(r) for r in self.roster]

    def roster_from_dict(self, data):
        if not isinstance(data, list) or len(data) != TOTAL:
            raise ValueError("名冊資料筆數需為 64。")
        for i, d in enumerate(data):
            self.roster[i]["seatNo"] = d.get("seatNo", i + 1)
            self.roster[i]["name"] = d.get("name", "")
            self.roster[i]["gender"] = d.get("gender", "")
            self.roster[i]["stay_home"] = bool(d.get("stay_home", False))
            self.roster[i]["separate_room"] = bool(d.get("separate_room", False))
            avoid_with = d.get("avoid_with", [])
            self.roster[i]["avoid_with"] = [str(x) for x in avoid_with] if isinstance(avoid_with, list) else []
            # 舊版規則表沒有這個欄位：保留目前(Excel 匯入)的值，不要被清成 False。
            if "is_international" in d:
                self.roster[i]["is_international"] = bool(d["is_international"])
            # 舊版規則表沒有 removed：那時候還沒有移除功能，所以一律當作「沒有被移除」，
            # 不能沿用目前的值，不然載回舊名單時會有人莫名其妙不見。
            removed = d.get("removed")
            self.roster[i]["removed"] = (
                {"room": str(removed.get("room", "")), "time": str(removed.get("time", ""))}
                if isinstance(removed, dict) else None
            )
        self.refresh_all()


class RulesPopup:
    """按下「學生名單與規則表」按鈕才會跳出的視窗：姓名 + 個人規則編輯表。"""

    PERSONAL_COLUMNS = ["留在原班", "獨立考場", "不與特定人士同考場"]

    def __init__(self, root, app):
        self.app = app

        self.win = tk.Toplevel(root)
        self.win.title("學生名單與規則表")
        self.win.geometry("920x760")
        self.win.configure(bg=BG)
        self.win.protocol("WM_DELETE_WINDOW", self.cancel)
        self.win.withdraw()

        self._snapshot = None  # 開啟視窗當下的資料快照，取消時用來還原
        self._loading = False  # 正在把名冊資料填進畫面，不是使用者在打字

        self.win.columnconfigure(0, weight=1)
        self.win.rowconfigure(0, weight=1)
        self.win.rowconfigure(1, weight=0)

        # ---- 個人規則 / 姓名 ----
        personal_frame = tk.Frame(self.win, bg=BG, padx=12, pady=10)
        personal_frame.grid(row=0, column=0, sticky="nsew")
        personal_frame.columnconfigure(0, weight=1)
        personal_frame.rowconfigure(2, weight=1)

        top_row = tk.Frame(personal_frame, bg=BG)
        top_row.grid(row=0, column=0, sticky="ew")
        tk.Label(top_row, text="個人規則與姓名", bg=BG, font=(FONT_NAME, 12, "bold")).pack(side="left")
        tk.Label(top_row, text="班級：", bg=BG, font=(FONT_NAME, 9)).pack(side="left", padx=(16, 4))

        self.class_choice = tk.StringVar()
        self.class_options = [
            f"{app.grade_labels[g].get()} - {CLASS_CHARS[c]}班"
            for g in range(GRADE_COUNT) for c in range(CLASS_COUNT)
        ]
        self.combo = ttk.Combobox(
            top_row, textvariable=self.class_choice, values=self.class_options,
            state="readonly", width=20, font=(FONT_NAME, 9),
        )
        self.combo.current(0)
        self.combo.pack(side="left")
        self.combo.bind("<<ComboboxSelected>>", lambda _e: self.load_selected_class())

        tk.Button(
            top_row, text="📤 匯出學生規則表(Excel)", command=self.app.export_personal_rules_excel,
            bg="#0d9488", fg="white", font=(FONT_NAME, 9), relief="flat", padx=8, pady=4, cursor="hand2",
        ).pack(side="right")

        self.current_grade = 0
        self.current_class = 0

        self.header_frame = tk.Frame(personal_frame, bg="#f3f4f6")
        self.header_frame.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self._render_header()

        table_wrap = tk.Frame(personal_frame, bg="white", highlightthickness=1, highlightbackground=BORDER)
        table_wrap.grid(row=2, column=0, sticky="nsew")
        table_wrap.columnconfigure(0, weight=1)
        table_wrap.rowconfigure(0, weight=1)

        canvas = tk.Canvas(table_wrap, bg="white", highlightthickness=0)
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar = tk.Scrollbar(table_wrap, orient="vertical", command=canvas.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        canvas.configure(yscrollcommand=scrollbar.set)

        self.body_frame = tk.Frame(canvas, bg="white")
        body_window = canvas.create_window((0, 0), window=self.body_frame, anchor="nw")

        def on_body_configure(_e):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def on_canvas_configure(event):
            canvas.itemconfigure(body_window, width=event.width)

        self.body_frame.bind("<Configure>", on_body_configure)
        canvas.bind("<Configure>", on_canvas_configure)

        def on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        canvas.bind_all("<MouseWheel>", on_mousewheel)

        self.row_widgets = []
        self._build_rows()
        self.load_selected_class()

        # ---- 確認／取消 ----
        bottom_bar = tk.Frame(self.win, bg=BG, padx=12, pady=10)
        bottom_bar.grid(row=1, column=0, sticky="ew")
        tk.Label(
            bottom_bar, text="修改姓名或規則後，記得按「確認」才會真的套用；不想保留這次的修改就按「取消」。",
            bg=BG, fg="#6b7280", font=(FONT_NAME, 8),
        ).pack(side="left")
        tk.Button(
            bottom_bar, text="✅ 確認", command=self.confirm,
            bg="#16a34a", fg="white", font=(FONT_NAME, 10, "bold"), relief="flat", padx=16, pady=6, cursor="hand2",
        ).pack(side="right", padx=(6, 0))
        tk.Button(
            bottom_bar, text="✖ 取消", command=self.cancel,
            bg="#6b7280", fg="white", font=(FONT_NAME, 10), relief="flat", padx=16, pady=6, cursor="hand2",
        ).pack(side="right")

    # ---- UI 元件 ----
    def _render_header(self):
        for w in self.header_frame.winfo_children():
            w.destroy()
        self.header_frame.columnconfigure(0, minsize=50)
        self.header_frame.columnconfigure(1, minsize=120, weight=1)
        self.header_frame.columnconfigure(2, weight=1)
        self.header_frame.columnconfigure(3, weight=1)
        self.header_frame.columnconfigure(4, weight=2, minsize=160)

        tk.Label(self.header_frame, text="座號", bg="#f3f4f6", font=(FONT_NAME, 9, "bold")).grid(
            row=0, column=0, sticky="nsew", ipady=6)
        tk.Label(self.header_frame, text="姓名", bg="#f3f4f6", font=(FONT_NAME, 9, "bold")).grid(
            row=0, column=1, sticky="nsew", ipady=6, padx=(1, 0))

        for idx, label in enumerate(self.PERSONAL_COLUMNS):
            tk.Label(self.header_frame, text=label, bg="#f3f4f6", font=(FONT_NAME, 9, "bold")).grid(
                row=0, column=idx + 2, sticky="nsew", ipady=6, padx=(1, 0))

    def _build_rows(self):
        for w in self.body_frame.winfo_children():
            w.destroy()
        self.row_widgets = []

        self.body_frame.columnconfigure(0, minsize=50)
        self.body_frame.columnconfigure(1, minsize=120, weight=1)
        self.body_frame.columnconfigure(2, weight=1)
        self.body_frame.columnconfigure(3, weight=1)
        self.body_frame.columnconfigure(4, weight=2, minsize=160)

        for i in range(TOTAL):
            row_bg = "#fafafa" if i % 2 else "white"

            seat_label = tk.Label(
                self.body_frame, text=f"{i + 1:02d}", bg=row_bg, fg="#6b7280", font=(FONT_NAME, 9, "bold"),
            )
            seat_label.grid(row=i, column=0, sticky="nsew", ipady=3)

            name_var = tk.StringVar()
            entry = tk.Entry(self.body_frame, textvariable=name_var, font=(FONT_NAME, 9), bd=1, relief="solid")
            entry.grid(row=i, column=1, sticky="nsew", padx=2, pady=1)
            name_var.trace_add("write", lambda *_a, i=i: self._on_name_change(i))

            stay_home_var = tk.BooleanVar(value=False)
            tk.Checkbutton(
                self.body_frame, variable=stay_home_var, bg=row_bg, activebackground=row_bg,
                command=lambda i=i: self._on_stay_home_change(i),
            ).grid(row=i, column=2, sticky="nsew", ipady=1)

            separate_var = tk.BooleanVar(value=False)
            tk.Checkbutton(
                self.body_frame, variable=separate_var, bg=row_bg, activebackground=row_bg,
                command=lambda i=i: self._on_separate_room_change(i),
            ).grid(row=i, column=3, sticky="nsew", ipady=1)

            avoid_cell = tk.Frame(self.body_frame, bg=row_bg)
            avoid_cell.grid(row=i, column=4, sticky="nsew")
            avoid_cell.columnconfigure(1, weight=1)

            avoid_var = tk.BooleanVar(value=False)
            avoid_cb = tk.Checkbutton(
                avoid_cell, variable=avoid_var, bg=row_bg, activebackground=row_bg,
                command=lambda i=i: self._on_avoid_with_toggle(i),
            )
            avoid_cb.grid(row=0, column=0, sticky="w")
            avoid_cb.bind("<Double-Button-1>", lambda _e, i=i: self._edit_avoid_with(i))

            # 右邊的下拉選單只用來「顯示」之前輸入過哪些代號，方便一眼看到目前
            # 設定的內容，不用每次都重新打開輸入視窗；要修改還是雙擊勾勾或選單。
            avoid_list_var = tk.StringVar()
            avoid_combo = ttk.Combobox(
                avoid_cell, textvariable=avoid_list_var, state="readonly",
                font=(FONT_NAME, 8), values=[], width=12,
            )
            avoid_combo.grid(row=0, column=1, sticky="ew", padx=(4, 2))
            avoid_combo.bind("<Double-Button-1>", lambda _e, i=i: self._edit_avoid_with(i))

            self.row_widgets.append({
                "name_var": name_var, "seat_label": seat_label,
                "stay_home_var": stay_home_var, "separate_var": separate_var,
                "avoid_var": avoid_var, "avoid_list_var": avoid_list_var, "avoid_combo": avoid_combo,
            })

    # ---- 資料同步 ----
    def load_selected_class(self):
        idx = self.combo.current()
        self.current_grade, self.current_class = divmod(idx, CLASS_COUNT)
        roster = self.app.get_class(self.current_grade, self.current_class).roster
        # name_var 一被 set 就會觸發 _on_name_change。這裡只是把名冊填進畫面，不是使用者
        # 在改姓名，不擋掉的話會重畫 64 次整個年級，還會被當成修改記進「復原上一動」。
        self._loading = True
        try:
            for i, row in enumerate(self.row_widgets):
                row["name_var"].set(roster[i]["name"])
                row["stay_home_var"].set(roster[i].get("stay_home", False))
                row["separate_var"].set(roster[i].get("separate_room", False))
                row["avoid_var"].set(bool(roster[i].get("avoid_with")))
                self._refresh_avoid_combo(i, roster[i].get("avoid_with", []))
                removed = bool(roster[i].get("removed"))
                row["seat_label"].configure(
                    text=f"{i + 1:02d} 已移除" if removed else f"{i + 1:02d}",
                    fg="#dc2626" if removed else "#6b7280",
                )
        finally:
            self._loading = False

    def _student_text(self, i):
        return (
            f"{self.app.grade_labels[self.current_grade].get()}{CLASS_CHARS[self.current_class]}{i + 1:02d}"
        )

    def _refresh_avoid_combo(self, i, codes):
        """把右邊下拉選單的內容更新成目前這個學生的「不與特定人士同考場」代號清單。"""
        row = self.row_widgets[i]
        row["avoid_combo"].configure(values=codes)
        row["avoid_list_var"].set(codes[0] if codes else "")

    def _on_name_change(self, i):
        if self._loading:
            return
        cls = self.app.get_class(self.current_grade, self.current_class)
        cls.roster[i]["name"] = self.row_widgets[i]["name_var"].get()
        # 這個學生可能坐在任何一間教室(混班、或被強制換到別的年級)，找到他坐的那間重畫。
        self.app.refresh_student((self.current_grade, self.current_class, i))
        room_popup = getattr(self.app, "room_popup", None)
        if room_popup is not None:
            room_popup.refresh_feasible_count()
        # 打字是一個字一個字觸發的，同一格連續打的字合併成一步，復原才不會一次只退一個字。
        self.app.commit(
            f"修改{self._student_text(i)}姓名", merge_key=("name", self.current_grade, self.current_class, i),
        )

    def _on_stay_home_change(self, i):
        cls = self.app.get_class(self.current_grade, self.current_class)
        cls.roster[i]["stay_home"] = self.row_widgets[i]["stay_home_var"].get()
        self.app.commit(f"修改{self._student_text(i)}規則")

    def _on_separate_room_change(self, i):
        cls = self.app.get_class(self.current_grade, self.current_class)
        cls.roster[i]["separate_room"] = self.row_widgets[i]["separate_var"].get()
        room_popup = getattr(self.app, "room_popup", None)
        if room_popup is not None:
            room_popup.refresh_feasible_count()
        self.app.commit(f"修改{self._student_text(i)}規則")

    def _on_avoid_with_toggle(self, i):
        row = self.row_widgets[i]
        cls = self.app.get_class(self.current_grade, self.current_class)
        if row["avoid_var"].get():
            # 剛勾選：立刻跳出輸入視窗；如果沒輸入任何有效代號就自動取消勾選。
            if not self._edit_avoid_with(i):
                row["avoid_var"].set(False)
        else:
            cls.roster[i]["avoid_with"] = []
            self._refresh_avoid_combo(i, [])
            self.app.commit(f"修改{self._student_text(i)}規則")

    def _edit_avoid_with(self, i):
        """跳出視窗輸入(可複數、用逗號或空白分隔)像 70101 這種「年級班級座號」
        代號，代表這個學生不能跟代號指到的人被分到同一個考場。回傳是否有存到資料。"""
        cls = self.app.get_class(self.current_grade, self.current_class)
        current = cls.roster[i].get("avoid_with", [])
        text = simpledialog.askstring(
            "不與特定人士同考場",
            "輸入對方的「年級班級座號」代號(5碼)，可以輸入多個，用逗號或空白分開。\n"
            "例如 70101 代表七年忠班座號1號；忠孝仁愛信義對應01~06。",
            initialvalue="、".join(current),
            parent=self.win,
        )
        if text is None:
            return bool(current)
        codes = [c for c in re.split(r"[,，\s、]+", text.strip()) if c]
        valid_codes = [c for c in codes if App._parse_exam_code(c) is not None]
        invalid_codes = [c for c in codes if c not in valid_codes]
        if invalid_codes:
            messagebox.showwarning(
                "部分代號格式錯誤",
                f"以下代號格式不對(需為5碼數字，例如70101)，已略過：\n{'、'.join(invalid_codes)}",
                parent=self.win,
            )
        cls.roster[i]["avoid_with"] = valid_codes
        self.row_widgets[i]["avoid_var"].set(bool(valid_codes))
        self._refresh_avoid_combo(i, valid_codes)
        self.app.commit(f"修改{self._student_text(i)}規則")
        return bool(valid_codes)

    def refresh_class_options(self):
        self.class_options = [
            f"{self.app.grade_labels[g].get()} - {CLASS_CHARS[c]}班"
            for g in range(GRADE_COUNT) for c in range(CLASS_COUNT)
        ]
        self.combo.configure(values=self.class_options)
        self.combo.current(self.current_grade * CLASS_COUNT + self.current_class)

    def show(self):
        self._snapshot = {
            (g, c): self.app.get_class(g, c).roster_to_dict()
            for g in range(GRADE_COUNT) for c in range(CLASS_COUNT)
        }
        self.win.deiconify()
        self.win.lift()

    def confirm(self):
        # 修改本來就是即時套用(主畫面才能一邊打字一邊預覽)，確認只是關掉視窗、
        # 不用還原，快照留著也沒用了。
        self._snapshot = None
        self.win.withdraw()

    def cancel(self):
        if self._snapshot is not None:
            # 只還原這個視窗改得到的欄位。視窗開著時主畫面還是可以操作，如果整份名冊
            # 蓋回去，這段期間在座位上「移除此人」的結果會跟著不見。
            for (g, c), data in self._snapshot.items():
                for r, old in zip(self.app.get_class(g, c).roster, data):
                    for k in ("name", "stay_home", "separate_room", "avoid_with"):
                        r[k] = old[k]
            self._snapshot = None
            self.load_selected_class()
            for g in range(GRADE_COUNT):
                self.app.refresh_grade(g)
            room_popup = getattr(self.app, "room_popup", None)
            if room_popup is not None:
                room_popup.refresh_feasible_count()
            self.app.commit("取消學生規則表的修改")
        self.win.withdraw()


class RoomMixPopup:
    """按下「教室用規則表」按鈕才會跳出的視窗：設定每間教室骰座位時由哪兩個班級混合組成。"""

    def __init__(self, root, app):
        self.app = app

        self.win = tk.Toplevel(root)
        self.win.title("教室用規則表")
        self.win.geometry("900x600")
        self.win.configure(bg=BG)
        self.win.protocol("WM_DELETE_WINDOW", self.cancel)
        self.win.withdraw()

        self._snapshot = None  # 開啟視窗當下的 room_configs 快照，取消時用來還原

        top_bar = tk.Frame(self.win, bg=BG)
        top_bar.pack(fill="x", padx=14, pady=(12, 4))

        tk.Label(
            top_bar,
            text="設定每間教室骰座位時的學生來源：來源1固定是自己班，只能選來源2(配對班)，一定雙向對應",
            bg=BG, font=(FONT_NAME, 10, "bold"),
        ).pack(side="left")

        tk.Button(
            top_bar, text="🔀 自動選擇對應(全部年級)", command=self.auto_match_all_grades,
            bg="#dc2626", fg="white", font=(FONT_NAME, 9, "bold"), relief="flat", padx=8, pady=4, cursor="hand2",
        ).pack(side="right", padx=(6, 0))

        tk.Button(
            top_bar, text="🔀 自動選擇對應(本年級)", command=self.auto_match_current_grade,
            bg="#ea580c", fg="white", font=(FONT_NAME, 9), relief="flat", padx=8, pady=4, cursor="hand2",
        ).pack(side="right")

        info_row = tk.Frame(self.win, bg=BG)
        info_row.pack(fill="x", padx=14, pady=(0, 6))

        tk.Label(
            info_row,
            text="自動選擇對應：把 6 班兩兩配對成 3 對(每班最多配 1 班)，挑座位數跟學生數配得最好的配對。"
                 "「本年級」只套用到目前這個分頁；要按「開始骰全部教室」前，記得用「全部年級」確保 3 個年級都配對過。",
            bg=BG, fg="#6b7280", font=(FONT_NAME, 8), anchor="w", justify="left", wraplength=620,
        ).pack(side="left")

        self.feasible_label = tk.Label(
            info_row, text="", bg=BG, fg="#16a34a", font=(FONT_NAME, 9, "bold"),
        )
        self.feasible_label.pack(side="right")

        self.match_result_label = tk.Label(
            self.win, text="", bg="#fffbeb", fg="#92400e", font=(FONT_NAME, 9, "bold"),
            anchor="w", justify="left", wraplength=850, padx=10, pady=6,
        )
        self.match_result_label.pack(fill="x", padx=14, pady=(0, 6))

        bottom_bar = tk.Frame(self.win, bg=BG, padx=12, pady=10)
        bottom_bar.pack(side="bottom", fill="x")
        tk.Label(
            bottom_bar, text="修改配對或組成方式後，記得按「確認」才會真的套用；不想保留這次的修改就按「取消」。",
            bg=BG, fg="#6b7280", font=(FONT_NAME, 8),
        ).pack(side="left")
        tk.Button(
            bottom_bar, text="✅ 確認", command=self.confirm,
            bg="#16a34a", fg="white", font=(FONT_NAME, 10, "bold"), relief="flat", padx=16, pady=6, cursor="hand2",
        ).pack(side="right", padx=(6, 0))
        tk.Button(
            bottom_bar, text="✖ 取消", command=self.cancel,
            bg="#6b7280", fg="white", font=(FONT_NAME, 10), relief="flat", padx=16, pady=6, cursor="hand2",
        ).pack(side="right")

        self.notebook = ttk.Notebook(self.win)
        self.notebook.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        self.notebook.bind("<<NotebookTabChanged>>", lambda _e: self._on_tab_changed())

        self.row_widgets = {}
        self.tabs = []
        self.last_match = {}  # grade_idx -> (idx, combo, other, shortfall) 最近一次自動選擇對應的結果
        for g in range(GRADE_COUNT):
            tab = tk.Frame(self.notebook, bg=BG, padx=10, pady=10)
            self.notebook.add(tab, text=app.grade_labels[g].get())
            self.tabs.append(tab)
            for c in range(CLASS_COUNT):
                self._build_row(tab, g, c)

        self.refresh_feasible_count()
        self._update_match_result_label()

    def _build_row(self, parent, g, c):
        cfg = self.app.room_configs[(g, c)]

        row = tk.Frame(parent, bg="white", highlightthickness=1, highlightbackground=BORDER)
        row.pack(fill="x", pady=4)

        tk.Label(
            row, text=f"{CLASS_CHARS[c]} 班教室", bg="white", font=(FONT_NAME, 10, "bold"), width=9, anchor="w",
        ).pack(side="left", padx=(10, 4), pady=8)

        tk.Label(
            row, text=f"來源1：{CLASS_CHARS[c]}班(自己，固定)", bg="white", fg="#6b7280", font=(FONT_NAME, 9),
        ).pack(side="left", padx=(4, 14))

        tk.Label(row, text="配對(來源2)：", bg="white", font=(FONT_NAME, 9)).pack(side="left")
        partner_var = tk.StringVar()
        partner_combo = ttk.Combobox(
            row, textvariable=partner_var, state="readonly", width=10, font=(FONT_NAME, 9),
            values=[*(CLASS_CHARS[x] for x in range(CLASS_COUNT) if x != c), "(不混班)"],
        )
        partner_combo.pack(side="left", padx=(2, 14))
        partner_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_partner_change(g, c))

        tk.Label(row, text="組成方式：", bg="white", font=(FONT_NAME, 9)).pack(side="left")
        mode_var = tk.StringVar(value="完全亂數" if cfg["mode"] == "random" else "整行分班")
        mode_combo = ttk.Combobox(
            row, textvariable=mode_var, state="disabled", width=10, font=(FONT_NAME, 9),
            values=["完全亂數", "整行分班"],
        )
        mode_combo.pack(side="left", padx=(2, 10))
        mode_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_mode_change(g, c))

        partner_var.set(CLASS_CHARS[cfg["source_b"]] if cfg["enabled"] and cfg["source_b"] is not None else "(不混班)")

        self.row_widgets[(g, c)] = {
            "partner_var": partner_var, "partner_combo": partner_combo,
            "mode_var": mode_var, "mode_combo": mode_combo,
        }
        self._set_row_state(g, c, cfg["enabled"])

    def _on_partner_change(self, g, c):
        w = self.row_widgets[(g, c)]
        value = w["partner_var"].get()
        partner = None if value == "(不混班)" else CLASS_CHARS.index(value)
        self.app.set_room_partner(g, c, partner)
        # 配對一定是雙向的，而且舊的配對對象會被自動解除，所以可能有好幾列
        # 同時變化，整批重新整理畫面最保險。
        self.refresh_all_rows()
        self.app.commit(f"修改{self.app.get_class(g, c).room_name()}配對")

    def _on_mode_change(self, g, c):
        w = self.row_widgets[(g, c)]
        cfg = self.app.room_configs[(g, c)]
        cfg["mode"] = "random" if w["mode_var"].get() == "完全亂數" else "column"
        self.app.commit(f"修改{self.app.get_class(g, c).room_name()}組成方式")

    def _set_row_state(self, g, c, enabled):
        w = self.row_widgets[(g, c)]
        w["mode_combo"].configure(state="readonly" if enabled else "disabled")

    def refresh_feasible_count(self):
        g = self.notebook.index(self.notebook.select())
        feasible, total = self.app.count_feasible_partitions(g)
        label = f"{self.app.grade_labels[g].get()}目前可行分組：{feasible} / {total} 種(能讓全部學生都坐下)"
        self.feasible_label.configure(text=label, fg="#16a34a" if feasible > 0 else "#dc2626")

    def _on_tab_changed(self):
        self.refresh_feasible_count()
        self._update_match_result_label()

    def _format_match_result(self, g, idx, pairs, shortfall):
        pairs_str = "、".join(f"{CLASS_CHARS[a]}配{CLASS_CHARS[b]}" for a, b in pairs)
        status = "座位都坐得下" if shortfall == 0 else f"還缺 {shortfall} 個座位坐不下"
        return f"{self.app.grade_labels[g].get()} 本次選擇：第 {idx + 1} 號配對(共15號)— {pairs_str}（{status}）"

    def _update_match_result_label(self):
        g = self.notebook.index(self.notebook.select())
        result = self.last_match.get(g)
        if result is None:
            self.match_result_label.configure(
                text=f"{self.app.grade_labels[g].get()} 尚未使用過「自動選擇對應」。",
                fg="#6b7280", bg=BG,
            )
            return
        idx, pairs, shortfall = result
        self.match_result_label.configure(
            text=self._format_match_result(g, idx, pairs, shortfall),
            fg="#92400e" if shortfall == 0 else "#dc2626",
            bg="#fffbeb" if shortfall == 0 else "#fee2e2",
        )

    def auto_match_current_grade(self):
        g = self.notebook.index(self.notebook.select())
        shortfall, idx, pairs = self.app.auto_match_room_sources(g)
        self.last_match[g] = (idx, pairs, shortfall)
        self.refresh_all_rows()
        self.refresh_feasible_count()
        self._update_match_result_label()
        self.app.commit(f"自動選擇對應({self.app.grade_labels[g].get()})")
        if shortfall:
            messagebox.showwarning(
                "分組完成(容量仍然偏緊)",
                f"已經挑了缺額最小的配對方式(第 {idx + 1} 號)，但{self.app.grade_labels[g].get()}目前教室勾選的座位"
                f"總數還是比學生總數少 {shortfall} 個，可能是座位勾選得太少，或是座位表還沒載入。"
                "建議檢查座位表的勾選狀況，或在骰座位前增加可用座位。",
                parent=self.win,
            )

    def auto_match_all_grades(self):
        """「自動選擇對應(本年級)」只會套用到目前打開的那個分頁，很容易漏掉其他
        年級——用這顆按鈕一次把 3 個年級都重新配對，跟「開始骰全部教室」的範圍一致。"""
        results = []
        for g in range(GRADE_COUNT):
            shortfall, idx, pairs = self.app.auto_match_room_sources(g)
            self.last_match[g] = (idx, pairs, shortfall)
            results.append((g, idx, shortfall))
        self.refresh_all_rows()
        self.refresh_feasible_count()
        self._update_match_result_label()
        self.app.commit("自動選擇對應(全部年級)")

        tight = [(g, idx, s) for g, idx, s in results if s]
        if tight:
            lines = [f"{self.app.grade_labels[g].get()}(第 {idx + 1} 號)：還少 {s} 個座位" for g, idx, s in tight]
            messagebox.showwarning(
                "分組完成(部分年級容量仍然偏緊)",
                "已經幫每個年級都挑了缺額最小的配對方式，但以下年級座位還是不夠：\n" + "\n".join(lines) +
                "\n建議檢查座位表的勾選狀況，或在骰座位前增加可用座位。",
                parent=self.win,
            )

    def refresh_grade_tabs(self):
        for g in range(GRADE_COUNT):
            self.notebook.tab(g, text=self.app.grade_labels[g].get())

    def refresh_all_rows(self):
        for (g, c), w in self.row_widgets.items():
            cfg = self.app.room_configs[(g, c)]
            w["partner_var"].set(
                CLASS_CHARS[cfg["source_b"]] if cfg["enabled"] and cfg["source_b"] is not None else "(不混班)"
            )
            w["mode_var"].set("完全亂數" if cfg["mode"] == "random" else "整行分班")
            self._set_row_state(g, c, cfg["enabled"])

    def show(self):
        self._snapshot = {k: dict(v) for k, v in self.app.room_configs.items()}
        self.refresh_feasible_count()
        self.win.deiconify()
        self.win.lift()

    def confirm(self):
        self._snapshot = None
        self.win.withdraw()

    def cancel(self):
        if self._snapshot is not None:
            for key, data in self._snapshot.items():
                self.app.room_configs[key] = dict(data)
            self._snapshot = None
            self.refresh_all_rows()
            self.refresh_feasible_count()
            for g in range(GRADE_COUNT):
                self.app.refresh_grade(g)
            self.app.commit("取消教室規則表的修改")
        self.win.withdraw()


class App:
    def __init__(self, root):
        self.root = root
        root.title("教室座位隨機安排產生器")
        root.geometry("1980x1200")
        root.minsize(1600, 860)
        root.configure(bg=BG)

        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=0)
        root.rowconfigure(1, weight=1)

        self.grade_labels = [tk.StringVar(value=lbl) for lbl in DEFAULT_GRADE_LABELS]
        self.classes = [[None] * CLASS_COUNT for _ in range(GRADE_COUNT)]
        # 每間教室(年級,班級)的混班設定：來源1固定是自己班(source_a==c，不給改)，
        # 來源2(source_b)是配對的另一班，一定雙向對應；enabled 代表有沒有配對。
        # 預設每班都還沒配對(只坐自己班)，要配對請用「自動選擇對應」或手動選來源2。
        self.room_configs = {
            (g, c): {"enabled": False, "source_a": c, "source_b": None, "mode": "column"}
            for g in range(GRADE_COUNT) for c in range(CLASS_COUNT)
        }

        self.print_mode = False  # 匯出 Word 截圖時暫時打開，空座位畫成全白

        # 復原上一動：_undo_stack 每筆是 {"label", "merge_key", "state"(動作之前的快照)}，
        # _last_state 是最近一次 commit 時的快照，詳見 commit()。
        # _redo_stack 是被復原掉的步驟 {"label", "state"(復原之前的快照)}，給「取消復原」用。
        self._undo_stack = []
        self._redo_stack = []
        self._last_state = None

        self._build_topbar()
        self._build_notebook()

        self.rules_popup = RulesPopup(root, self)
        self.room_popup = RoomMixPopup(root, self)

        self._last_state = self._capture_state()
        self._refresh_undo_button()
        # Caps Lock 開著時 Tk 收到的是大寫 Z，兩種都要綁。
        root.bind_all("<Control-z>", self._on_undo_key)
        root.bind_all("<Control-Z>", self._on_undo_key)
        root.bind_all("<Control-y>", self._on_redo_key)
        root.bind_all("<Control-Y>", self._on_redo_key)

    # ---------------- 復原上一動 ----------------
    # 做法是「整份快照」：每次動作做完呼叫 commit()，跟上一次的快照比對，有變才記一步。
    # 不是每種動作各寫一個反向操作，因為骰座位、載入檔案這種一次改幾百格的動作很難反著做，
    # 而且以後新增功能時只要記得在最後呼叫 commit() 就能復原。就算忘了呼叫，undo() 也會先
    # 檢查有沒有還沒記到的變動，所以不會漏掉或一次退太多步。

    def _capture_state(self):
        """目前所有使用者改得到的資料。assigned / avoid_with / removed 在程式裡都是整個換新的、
        不會就地修改，所以快照直接共用同一個物件就好，不用 deepcopy(快很多)。"""
        blocks = [block for row in self.classes for block in row]
        return {
            "grade_labels": [v.get() for v in self.grade_labels],
            "class_labels": [b.class_label_text for b in blocks],
            "seats": [[(s["enabled"], s["blocked"], s["assigned"]) for s in b.seats] for b in blocks],
            "rosters": [b.roster_to_dict() for b in blocks],
            "room_configs": {k: dict(v) for k, v in self.room_configs.items()},
            "last_match": dict(self.room_popup.last_match),
            "grade_roll": [v.get() for v in self.grade_roll_vars],
            "intl_mode": self.intl_mode_var.get(),
            "highlight_intl": self.highlight_intl_var.get(),
        }

    def _restore_state(self, state):
        for g, label in enumerate(state["grade_labels"]):
            self._set_grade_label(g, label)
        blocks = [block for row in self.classes for block in row]
        for n, block in enumerate(blocks):
            block.class_label_text = state["class_labels"][n]
            block.class_label.configure(text=block.class_label_text)
            for seat, (enabled, blocked, assigned) in zip(block.seats, state["seats"][n]):
                seat["enabled"], seat["blocked"], seat["assigned"] = enabled, blocked, assigned
            for r, old in zip(block.roster, state["rosters"][n]):
                r.clear()
                r.update(old)
        self.room_configs = {k: dict(v) for k, v in state["room_configs"].items()}
        self.room_popup.last_match = dict(state["last_match"])
        for var, value in zip(self.grade_roll_vars, state["grade_roll"]):
            var.set(value)
        self.intl_mode_var.set(state["intl_mode"])
        self.highlight_intl_var.set(state["highlight_intl"])

        self.refresh_all_grades()
        self.rules_popup.refresh_class_options()
        self.rules_popup.load_selected_class()
        self.room_popup.refresh_grade_tabs()
        self.room_popup.refresh_all_rows()
        self.room_popup.refresh_feasible_count()
        self.room_popup._update_match_result_label()
        self.refresh_removed_tab()

    def commit(self, label, merge_key=None):
        """動作做完後呼叫，把「動作之前」的狀態記成可以復原的一步；實際上沒有東西改變
        就不會記。merge_key 跟上一步相同時(例如在同一格連續打字)併進上一步。"""
        if self._last_state is None:
            return  # 畫面還在建立中
        state = self._capture_state()
        if state == self._last_state:
            return
        # 復原之後又做了新的修改，被復原掉的那些步驟就接不回來了。
        self._redo_stack.clear()
        top = self._undo_stack[-1] if self._undo_stack else None
        if merge_key is None or top is None or top["merge_key"] != merge_key:
            self._undo_stack.append({"label": label, "merge_key": merge_key, "state": self._last_state})
            del self._undo_stack[:-UNDO_LIMIT]
        self._last_state = state
        self.refresh_removed_tab()
        self._refresh_undo_button()

    def undo(self):
        """把上一次的修改整個還原，可以連續按、一步一步往回退。"""
        self.commit("其他修改")  # 萬一有動作忘了 commit，先補記，不要混進上一步一起退掉
        while self._undo_stack:
            step = self._undo_stack.pop()
            state = step["state"]
            if state != self._last_state:  # 改完又改回原樣的步驟直接跳過，不然按了會像沒反應
                self._redo_stack.append({"label": step["label"], "state": self._last_state})
                self._restore_state(state)
                self._last_state = state
                break
        self._refresh_undo_button()

    def redo(self):
        """取消復原：把剛才復原掉的動作重新套用回去，可以連續按。"""
        self.commit("其他修改")  # 有還沒記到的新修改時，這裡會清掉 _redo_stack，不會蓋掉新修改
        if self._redo_stack:
            step = self._redo_stack.pop()
            self._undo_stack.append({"label": step["label"], "merge_key": None, "state": self._last_state})
            self._restore_state(step["state"])
            self._last_state = step["state"]
        self._refresh_undo_button()

    def _on_redo_key(self, _event=None):
        if self.root.grab_current() is None:
            self.redo()
        return "break"

    def _on_undo_key(self, _event=None):
        # 右鍵視窗、輸入視窗開著時不理會：那些視窗記著目前座位上的人，底下的資料先變會對不起來。
        if self.root.grab_current() is None:
            self.undo()
        return "break"

    def _refresh_undo_button(self):
        if self._undo_stack:
            label = self._undo_stack[-1]["label"]
            self.undo_button.configure(
                state="normal", text=f"↩ 復原上一動：{label}", bg="#f59e0b", cursor="hand2",
            )
        else:
            self.undo_button.configure(state="disabled", text="↩ 復原上一動", bg="#e5e7eb", cursor="")
        if self._redo_stack:
            label = self._redo_stack[-1]["label"]
            self.redo_button.configure(
                state="normal", text=f"↪ 取消復原：{label}", bg="#93c5fd", cursor="hand2",
            )
        else:
            self.redo_button.configure(state="disabled", text="↪ 取消復原", bg="#e5e7eb", cursor="")

    def get_class(self, grade_idx, class_idx):
        return self.classes[grade_idx][class_idx]

    def refresh_grade(self, grade_idx):
        for block in self.classes[grade_idx]:
            block.refresh_all()

    def refresh_all_grades(self):
        for g in range(GRADE_COUNT):
            self.refresh_grade(g)

    def student_of(self, assigned):
        if assigned is None:
            return None
        return self.classes[assigned["g"]][assigned["c"]].roster[assigned["idx"]]

    def refresh_student(self, key):
        """重畫 key=(年級, 班級, 名冊索引) 這個學生坐的座位(可能在別的班、別的年級)。"""
        for row in self.classes:
            for block in row:
                for pos, seat in enumerate(block.seats):
                    a = seat["assigned"]
                    if a is not None and (a["g"], a["c"], a["idx"]) == key:
                        block.refresh_cell(pos)
                        block.update_count_label()

    def _find_seat_of(self, key):
        """找出 key=(年級, 班級, 名冊索引) 這個學生目前坐在哪間教室的哪個座位。"""
        for row in self.classes:
            for block in row:
                for pos, seat in enumerate(block.seats):
                    a = seat["assigned"]
                    if a is not None and (a["g"], a["c"], a["idx"]) == key:
                        return block, pos
        return None

    def open_seat_dialog(self, block, pos, x_root, y_root):
        """右鍵座位，無視所有規則直接調整：
        有人的座位 → 輸入另一個人的 5 碼代號，兩人交換座位；或是「移除此人」。
        空位 → 輸入要移過來的人的 5 碼代號，他移到這個空位，原本的座位留空；
               或是讓同一直行後面的人都往前移一格；或是從沒排到座位／被移除的名單選人補進來。"""
        a = block.seats[pos]["assigned"]
        student = self.student_of(a)
        occupied = student is not None and student["name"].strip() != ""

        win = tk.Toplevel(self.root)
        win.transient(self.root)
        win.resizable(False, False)
        win.geometry(f"+{x_root}+{y_root}")

        if occupied:
            my_code = f"{GRADE_NUMBERS[a['g']]}{a['c'] + 1:02d}{student['seatNo']:02d}"
            win.title("強制換位置")
            header = f"目前座位：{CLASS_CHARS[a['c']]}{student['seatNo']:02d} {student['name']}（{my_code}）"
            prompt = "輸入要跟他交換位置的人的 5 碼代號(年級+班級+座號，例如 70101)，\n會無視所有規則直接交換："
        else:
            win.title("移動到空位")
            blocked = block.seats[pos]["blocked"]
            header = f"目前座位：{block.room_name()}教室的{'保留空位' if blocked else '空位'}"
            prompt = ("輸入要移到這個空位的人的 5 碼代號(年級+班級+座號，例如 70101)，\n"
                      "會無視所有規則直接移動，他原本的座位會空出來：")

        tk.Label(win, text=header, font=(FONT_NAME, 10, "bold")).pack(padx=16, pady=(14, 6), anchor="w")
        tk.Label(win, text=prompt, font=(FONT_NAME, 9), justify="left").pack(padx=16, anchor="w")
        code_var = tk.StringVar()
        entry = tk.Entry(win, textvariable=code_var, font=(FONT_NAME, 12), width=10)
        entry.pack(padx=16, pady=8, anchor="w")

        def confirm(_event=None):
            code = code_var.get().strip()
            key = self._parse_exam_code(code)
            if key is None:
                messagebox.showerror(
                    "代號格式錯誤", "請輸入 5 碼數字：年級(1碼)+班級(2碼)+座號(2碼)，例如 70101。", parent=win,
                )
                return
            target = self.classes[key[0]][key[1]].roster[key[2]]
            if not target["name"].strip():
                messagebox.showerror("找不到這個人", f"{code} 沒有對應到有姓名的學生。", parent=win)
                return
            found = self._find_seat_of(key)
            if found is None:
                if not occupied:
                    fill_in(key)
                elif target.get("removed"):
                    messagebox.showerror(
                        "這個人已被移除",
                        f"{target['name']}（{code}）在被移除名單裡，請改在空位上按右鍵把他補回來。", parent=win,
                    )
                else:
                    messagebox.showerror(
                        "這個人沒有座位",
                        f"{target['name']}（{code}）目前沒有坐在任何教室的座位上，沒辦法交換。"
                        "請改在空位上按右鍵把他補進去。",
                        parent=win,
                    )
                return
            other_block, other_pos = found
            if other_block is not block or other_pos != pos:
                if occupied:
                    block.seats[pos]["assigned"], other_block.seats[other_pos]["assigned"] = (
                        other_block.seats[other_pos]["assigned"], block.seats[pos]["assigned"],
                    )
                else:
                    block.seats[pos]["assigned"] = other_block.seats[other_pos]["assigned"]
                    other_block.seats[other_pos]["assigned"] = None
                for b, p in ((block, pos), (other_block, other_pos)):
                    b.refresh_cell(p)
                    b.update_count_label()
                self.commit(
                    f"交換{student['name']}和{target['name']}" if occupied else f"移動{target['name']}"
                )
            win.destroy()

        def remove():
            if self._ask_and_remove_student(block, pos, win):
                win.destroy()

        def fill_in(key):
            target = self.classes[key[0]][key[1]].roster[key[2]]
            if key[0] != block.grade_idx and not messagebox.askyesno(
                "不同年級",
                f"{target['name']} 不是{self.grade_labels[block.grade_idx].get()}的學生，確定要補進這間教室嗎？",
                parent=win,
            ):
                return
            # 直接輸入代號時，有可能是本來就不該排進考場的人，先問清楚。
            reason = self._not_rolled_reason(key)
            if reason and not messagebox.askyesno(
                "這個人原本不排座位", f"{target['name']} {reason}，確定要排進這間教室嗎？", parent=win,
            ):
                return
            self.place_student(key, block, pos)
            win.destroy()

        buttons = tk.Frame(win)
        buttons.pack(padx=16, pady=(4, 14), fill="x")
        if occupied:
            tk.Button(
                buttons, text="🗑 移除此人", width=10, command=remove,
                bg="#dc2626", fg="white", activebackground="#ef4444", relief="flat", cursor="hand2",
            ).pack(side="left", padx=(0, 20))
        tk.Button(buttons, text="取消", width=8, command=win.destroy).pack(side="right")
        tk.Button(buttons, text="確定", width=8, command=confirm).pack(side="right", padx=(0, 6))

        if not occupied:
            behind = self._people_behind(block, pos)

            def shift_forward():
                self.fill_gap_from_behind(block, pos)
                win.destroy()

            shift_box = tk.LabelFrame(
                win, text="用同一直行的人遞補", font=(FONT_NAME, 9, "bold"), padx=10, pady=8,
            )
            shift_box.pack(padx=16, pady=(0, 10), fill="x")
            if blocked:
                tk.Label(
                    shift_box, text="這是保留空位，後面的人不會往前遞補進來。", font=(FONT_NAME, 9), fg="#6b7280",
                ).pack(anchor="w")
            elif behind:
                tk.Button(
                    shift_box, text=f"⬆ 後面 {behind} 個人往前移一格", command=shift_forward,
                    bg="#2563eb", fg="white", activebackground="#3b82f6", relief="flat", cursor="hand2", padx=8,
                ).pack(anchor="w")
            else:
                tk.Label(
                    shift_box, text="這個空位後面沒有人可以往前移。", font=(FONT_NAME, 9), fg="#6b7280",
                ).pack(anchor="w")

            def add_pick_box(title, keys, empty_text):
                box = tk.LabelFrame(win, text=title, font=(FONT_NAME, 9, "bold"), padx=10, pady=8)
                box.pack(padx=16, pady=(0, 10), fill="x")
                if not keys:
                    tk.Label(box, text=empty_text, font=(FONT_NAME, 9), fg="#6b7280").pack(anchor="w")
                    return
                combo = ttk.Combobox(
                    box, values=[self._student_label(k) for k in keys], state="readonly", width=30,
                    font=(FONT_NAME, 10),
                )
                combo.current(0)
                combo.pack(side="left")
                tk.Button(
                    box, text="補到這個座位", command=lambda: fill_in(keys[combo.current()]),
                    bg="#16a34a", fg="white", activebackground="#22c55e", relief="flat", cursor="hand2", padx=8,
                ).pack(side="left", padx=(8, 0))

            # 只列同年級：沒勾選的年級骰完座位會全部清空，整個年級都列出來反而找不到人。
            # 別年級的人還是可以在上面直接輸入代號。
            unseated = self.unseated_keys(block.grade_idx)
            if unseated:
                add_pick_box(f"從沒排到座位的名單補入({len(unseated)}人)", unseated, "")
            add_pick_box(
                "從被移除名單補回",
                # 同年級的排前面，其他年級的放後面
                sorted(self.removed_keys(), key=lambda k: (k[0] != block.grade_idx, k)),
                "目前沒有被移除的學生。",
            )

        entry.bind("<Return>", confirm)
        win.bind("<Escape>", lambda _e: win.destroy())
        entry.focus_set()
        win.grab_set()

    # ---------------- 移除學生 / 補回 ----------------
    def removed_keys(self):
        """所有被移除的學生 [(年級, 班級, 名冊索引), ...]。"""
        return [
            (g, c, i) for g in range(GRADE_COUNT) for c in range(CLASS_COUNT)
            for i, r in enumerate(self.classes[g][c].roster) if r.get("removed") and r["name"].strip()
        ]

    def unseated_keys(self, g):
        """這個年級應該要排座位、但目前沒有坐在任何座位上的學生(獨立考場、廠商考的國際組、
        被移除的人本來就不排，不算在內)。"""
        seated = {
            (s["assigned"]["g"], s["assigned"]["c"], s["assigned"]["idx"])
            for row in self.classes for block in row for s in block.seats if s["assigned"] is not None
        }
        return [
            (g, c, i) for c in range(CLASS_COUNT) for i in self.classes[g][c].rollable_indices()
            if (g, c, i) not in seated
        ]

    def _not_rolled_reason(self, key):
        """這個人為什麼不參加骰座位；會參加就回傳 None。被移除的人要補回來是正常操作，不算。"""
        student = self.classes[key[0]][key[1]].roster[key[2]]
        if student.get("separate_room"):
            return "設定為獨立考場"
        if student.get("is_international") and self.intl_mode_var.get() == INTL_MODE_VENDOR:
            return "是國際組，目前選的「廠商考」不排國際組"
        return None

    def _student_label(self, key):
        g, c, i = key
        r = self.classes[g][c].roster[i]
        code = f"{GRADE_NUMBERS[g]}{c + 1:02d}{r['seatNo']:02d}"
        return f"{self.grade_labels[g].get()} {CLASS_CHARS[c]}{r['seatNo']:02d} {r['name']}（{code}）"

    @staticmethod
    def _seats_behind(block, pos):
        """同一直行裡，pos 後面(離講台更遠)可以坐人的座位，由前到後。"""
        return [p for p in range(pos + COLS, TOTAL, COLS) if seat_usable(block.seats[p])]

    def _people_behind(self, block, pos):
        """同一直行裡，pos 後面可以坐人的座位上坐了幾個人。"""
        students = (self.student_of(block.seats[p]["assigned"]) for p in self._seats_behind(block, pos))
        return sum(1 for s in students if s is not None and s["name"].strip())

    def _shift_column_forward(self, block, pos):
        """pos 是空位，同一直行後面的人各往前(講台方向)一格。每個人剛好前進一格
        (跳過沒勾選的座位和保留空位)，後面原本就有的其他空位相對位置不變。"""
        chain = [pos] + self._seats_behind(block, pos)
        for front, back in zip(chain, chain[1:]):
            block.seats[front]["assigned"] = block.seats[back]["assigned"]
        block.seats[chain[-1]]["assigned"] = None

    def fill_gap_from_behind(self, block, pos):
        """右鍵空位的「後面的人往前移一格」。"""
        self._shift_column_forward(block, pos)
        block.refresh_all()
        self.commit(f"{block.room_name()}第{pos % COLS + 1}行往前移")

    def _ask_and_remove_student(self, block, pos, parent_win):
        """問清楚要不要讓後面的人往前遞補，再移除 pos 這個座位上的人。回傳有沒有真的移除。"""
        a = block.seats[pos]["assigned"]
        who = self._student_label((a["g"], a["c"], a["idx"]))
        note = "\n\n他會移到「被移除學生」分頁，之後可以在空位上按右鍵補回來，或按「復原上一動」。"
        behind = self._people_behind(block, pos)
        # 後面沒有人、或這個座位本身不該再坐人(取消勾選、保留空位)，就沒有遞補的問題，
        # 只確認要不要移除。
        if behind == 0 or not seat_usable(block.seats[pos]):
            if not messagebox.askokcancel(
                "移除此人", f"確定要移除 {who} 嗎？{note}", icon="warning", default="cancel", parent=parent_win,
            ):
                return False
            shift = False
        else:
            answer = messagebox.askyesnocancel(
                "移除此人",
                f"要移除 {who}。\n\n同一直行後面還有 {behind} 個人，要讓他們都往前(講台方向)移一格，"
                "把空位補起來嗎？\n\n"
                "　是：移除，後面的人往前遞補\n"
                "　否：移除，座位留空，其他人不動\n"
                f"　取消：不移除{note}",
                icon="warning", default="cancel", parent=parent_win,
            )
            if answer is None:
                return False
            shift = answer
        self.remove_student(block, pos, shift)
        return True

    def remove_student(self, block, pos, shift):
        """把座位上的人移到被移除名單。shift=True 時同一直行後面的人各往前一格。"""
        a = block.seats[pos]["assigned"]
        student = self.student_of(a)
        student["removed"] = {
            "room": f"{block.room_name()}教室 第{pos // COLS + 1}排第{pos % COLS + 1}行",
            "time": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        block.seats[pos]["assigned"] = None
        if shift:
            self._shift_column_forward(block, pos)
        block.refresh_all()
        self.rules_popup.load_selected_class()
        self.room_popup.refresh_feasible_count()
        self.commit(f"移除{student['name']}")

    def place_student(self, key, block, pos):
        """把目前沒有座位的學生(被移除的、或骰座位沒排到的)補到 block 的第 pos 個座位。"""
        g, c, i = key
        student = self.classes[g][c].roster[i]
        action = "補回" if student["removed"] else "補入"
        student["removed"] = None
        block.seats[pos]["assigned"] = {"g": g, "c": c, "idx": i}
        block.refresh_cell(pos)
        block.update_count_label()
        self.rules_popup.load_selected_class()
        self.room_popup.refresh_feasible_count()
        self.commit(f"{action}{student['name']}")

    def _clear_removed_from_seats(self):
        """載入檔案後呼叫：座位表跟規則表是分開的檔案，可能載入「某人移除前」的座位表，
        這時被移除的人會同時出現在座位上和被移除名單裡，以移除名單為準把座位清空。
        載回整個資料夾時要等規則表也還原完才能呼叫，不然會用舊的移除名單誤清座位。"""
        for row in self.classes:
            for block in row:
                hit = False
                for seat in block.seats:
                    student = self.student_of(seat["assigned"])
                    if student is not None and student.get("removed"):
                        seat["assigned"] = None
                        hit = True
                if hit:
                    block.refresh_all()

    def _build_removed_tab(self):
        frame = tk.Frame(self.notebook, bg=BG, padx=12, pady=10)
        self.notebook.add(frame, text="🗑 被移除學生")
        self.removed_tab = frame
        self.removed_summary = tk.Label(
            frame, text="", bg=BG, fg="#374151", font=(FONT_NAME, 10, "bold"), anchor="w",
        )
        self.removed_summary.pack(fill="x")
        tk.Label(
            frame, text="要把人補回座位：到年級分頁，在任一個空位上按右鍵，從「從被移除名單補回」選人。",
            bg=BG, fg="#6b7280", font=(FONT_NAME, 9), anchor="w",
        ).pack(fill="x", pady=(2, 8))

        table = tk.Frame(frame, bg=BG)
        table.pack(fill="both", expand=True)
        columns = (
            ("grade", "年級", 90), ("cls", "班級", 70), ("seat", "座號", 60), ("name", "姓名", 140),
            ("room", "移除前的座位", 280), ("time", "移除時間", 180),
        )
        style = ttk.Style()
        style.configure("Removed.Treeview", font=(FONT_NAME, 10), rowheight=30)
        style.configure("Removed.Treeview.Heading", font=(FONT_NAME, 10, "bold"))
        self.removed_tree = ttk.Treeview(
            table, columns=[col for col, _t, _w in columns], show="headings", style="Removed.Treeview",
        )
        for col, text, width in columns:
            self.removed_tree.heading(col, text=text)
            self.removed_tree.column(col, width=width, anchor="w" if col in ("name", "room") else "center")
        scrollbar = ttk.Scrollbar(table, orient="vertical", command=self.removed_tree.yview)
        self.removed_tree.configure(yscrollcommand=scrollbar.set)
        self.removed_tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="left", fill="y")
        self.refresh_removed_tab()

    def refresh_removed_tab(self):
        self.removed_tree.delete(*self.removed_tree.get_children())
        keys = self.removed_keys()
        for g, c, i in keys:
            r = self.classes[g][c].roster[i]
            self.removed_tree.insert("", "end", values=(
                self.grade_labels[g].get(), f"{CLASS_CHARS[c]}班", f"{r['seatNo']:02d}",
                r["name"], r["removed"]["room"], r["removed"]["time"],
            ))
        n = len(keys)
        self.removed_summary.configure(text=f"目前共有 {n} 位被移除的學生" if n else "目前沒有被移除的學生")
        self.notebook.tab(self.removed_tab, text=f"🗑 被移除學生({n})")

    def set_room_partner(self, g, c, partner):
        """把 c 班教室的配對對象設成 partner(整數班級索引)，或 partner=None 解除配對。

        一定是雙向的：c 配 partner，partner 也會自動配回 c。如果 c 或 partner
        原本已經配對別人，原本的對象會自動被解除配對(變回只坐自己班)，這樣
        才能保持「每班最多配一間教室」的規則，不會發生三角、多對一的情況。
        """
        def unpair(x):
            cfg_x = self.room_configs[(g, x)]
            self.room_configs[(g, x)] = {
                "enabled": False, "source_a": x, "source_b": None, "mode": cfg_x["mode"],
            }

        cfg_c = self.room_configs[(g, c)]
        old_partner = cfg_c["source_b"] if cfg_c["enabled"] else None
        if old_partner is not None and old_partner != partner:
            unpair(old_partner)

        if partner is None:
            unpair(c)
            return

        cfg_p = self.room_configs[(g, partner)]
        old_partner_of_partner = cfg_p["source_b"] if cfg_p["enabled"] else None
        if old_partner_of_partner is not None and old_partner_of_partner != c:
            unpair(old_partner_of_partner)

        mode = self.room_configs[(g, c)]["mode"]
        self.room_configs[(g, c)] = {"enabled": True, "source_a": c, "source_b": partner, "mode": mode}
        self.room_configs[(g, partner)] = {
            "enabled": True, "source_a": partner, "source_b": c, "mode": self.room_configs[(g, partner)]["mode"],
        }

    def _enumerate_grade_pairings(self, g):
        """列出把這個年級 6 班兩兩配對成 3 對的所有可能(固定編號 1~15 號，
        對照 PAIRING_CATALOG)，每一種都附上「缺額」：每一對兩班的學生
        總數比兩間教室的座位總數多出多少，三對加起來(0 代表絕對坐得下)。"""
        classes = self.classes[g]
        capacity = {c: sum(1 for s in classes[c].seats if seat_usable(s)) for c in range(CLASS_COUNT)}
        size = {c: len(classes[c].rollable_indices()) for c in range(CLASS_COUNT)}

        results = []
        for idx, pairs in enumerate(PAIRING_CATALOG):
            shortfall = 0
            for a, b in pairs:
                shortfall += max(0, size[a] + size[b] - capacity[a] - capacity[b])
            results.append((idx, pairs, shortfall))
        return results

    def count_feasible_partitions(self, g):
        """以目前的學生名單(姓名已填)跟教室座位(已勾選)，算出 15 種配對方式
        裡有幾種「三對都坐得下」，給 UI 即時顯示用。"""
        pairings = self._enumerate_grade_pairings(g)
        feasible = sum(1 for _idx, _pairs, shortfall in pairings if shortfall == 0)
        return feasible, len(pairings)

    def auto_match_room_sources(self, g):
        """把這個年級的 6 班兩兩配對(每班來源1固定是自己，來源2是配對對象)，
        挑「教室實際勾選座位數」跟「班級實際學生數」配得最好的配對方式。

        每個教室的可用座位數不一定一樣多(載入座位表之後，有些座位會被取消
        勾選)，每班學生人數也不一定一樣。這裡把 6 班兩兩配對成 3 對的所有
        組合都算一遍(總共只有 15 種)，看哪一種配對方式「每對兩間教室的座位
        總數」最不會輸給「這兩班的學生總數」，挑缺額最小的那一種。

        回傳 (缺額, 選中的第幾號配對, 該配對的 3 對班級)，方便 UI 顯示。
        """
        pairings = self._enumerate_grade_pairings(g)
        random.shuffle(pairings)  # 缺額相同時隨機挑一種，每次按結果才會不一樣
        best = None
        for idx, pairs, shortfall in pairings:
            if best is None or shortfall < best[2]:
                best = (idx, pairs, shortfall)
        idx, pairs, shortfall = best

        for a, b in pairs:
            self.room_configs[(g, a)] = {"enabled": True, "source_a": a, "source_b": b, "mode": "column"}
            self.room_configs[(g, b)] = {"enabled": True, "source_a": b, "source_b": a, "mode": "column"}

        return shortfall, idx, pairs

    # ---------------- 頂部工具列 ----------------
    def _build_topbar(self):
        bar = tk.Frame(self.root, bg=PRIMARY_DARK)
        bar.grid(row=0, column=0, sticky="ew")

        # 整條工具列只有一個「兩顆按鈕高」的橫帶：左邊是各功能按鈕群組(都排成
        # 兩列的小方塊)，右邊是骰座位設定(上下兩行)跟大顆骰座位按鈕。右邊先
        # pack，視窗變窄時才不會被左邊的按鈕擠掉。
        band = tk.Frame(bar, bg=PRIMARY_DARK)
        band.pack(side="top", fill="x", padx=8, pady=8)

        # 骰座位是整個流程的最終動作，放在最右邊、做成大顆紅色按鈕，跟其他
        # 設定用的按鈕分開，一眼就找得到。
        tk.Button(
            band, text="🎲 開始骰\n全部教室", command=self.roll_all_clicked,
            bg="#dc2626", fg="white", font=(FONT_NAME, 13, "bold"),
            activebackground="#ef4444", relief="flat", padx=18, cursor="hand2",
        ).pack(side="right", fill="y")

        settings_box = tk.Frame(band, bg=PRIMARY_DARK)
        settings_box.pack(side="right", padx=(0, 10))

        # 骰座位範圍勾選：預設全部勾選(跟以前「骰全部教室」行為一樣)，取消
        # 勾選某個年級，骰座位、匯出 Word 都只會處理有勾選的年級。
        grade_select_box = tk.Frame(settings_box, bg=PRIMARY_DARK)
        grade_select_box.pack(side="top", anchor="w", pady=(0, 4))
        tk.Label(
            grade_select_box, text="骰座位範圍：", bg=PRIMARY_DARK, fg="white", font=(FONT_NAME, 9),
        ).pack(side="left")
        self.grade_roll_vars = [tk.BooleanVar(value=True) for _ in range(GRADE_COUNT)]
        self.grade_roll_checks = []
        for g in range(GRADE_COUNT):
            cb = tk.Checkbutton(
                grade_select_box, text=self.grade_labels[g].get(), variable=self.grade_roll_vars[g],
                bg=PRIMARY_DARK, fg="white", selectcolor="#1d4ed8", activebackground=PRIMARY_DARK,
                activeforeground="white", font=(FONT_NAME, 9), command=lambda: self.commit("修改骰座位範圍"),
            )
            cb.pack(side="left", padx=4)
            self.grade_roll_checks.append(cb)

        # 國際組分法：校內考要幫國際組學生在原班級教室留最後面的位置，廠商考
        # 的國際組學生不排進考場。
        intl_mode_box = tk.Frame(settings_box, bg=PRIMARY_DARK)
        intl_mode_box.pack(side="top", anchor="w")
        tk.Label(
            intl_mode_box, text="國際組分法：", bg=PRIMARY_DARK, fg="white", font=(FONT_NAME, 9),
        ).pack(side="left")
        self.intl_mode_var = tk.StringVar(value=INTL_MODE_SCHOOL)
        intl_mode_combo = ttk.Combobox(
            intl_mode_box, textvariable=self.intl_mode_var, values=INTL_MODE_OPTIONS,
            state="readonly", width=16, font=(FONT_NAME, 9),
        )
        intl_mode_combo.pack(side="left")
        # 切換國際組分法會改變各班要排進考場的人數，教室用規則表的可行分組數要跟著更新。
        def on_intl_mode_change(_event):
            self.room_popup.refresh_feasible_count()
            self.commit("修改國際組分法")

        intl_mode_combo.bind("<<ComboboxSelected>>", on_intl_mode_change)

        def on_highlight_change():
            self.refresh_all_grades()
            self.commit("切換標示國際組座位")

        self.highlight_intl_var = tk.BooleanVar(value=False)
        tk.Checkbutton(
            intl_mode_box, text="標示國際組座位", variable=self.highlight_intl_var,
            command=on_highlight_change,
            bg=PRIMARY_DARK, fg="white", selectcolor="#1d4ed8", activebackground=PRIMARY_DARK,
            activeforeground="white", font=(FONT_NAME, 9),
        ).pack(side="left", padx=(8, 0))

        # 只是切換「點座位」要做什麼，不是資料，所以不放進復原的快照。
        self.block_mode_var = tk.BooleanVar(value=False)
        tk.Checkbutton(
            settings_box, text="點座位標記保留空位(淺藍，不排人)", variable=self.block_mode_var,
            bg=PRIMARY_DARK, fg="white", selectcolor="#1d4ed8", activebackground=PRIMARY_DARK,
            activeforeground="white", font=(FONT_NAME, 9), pady=0,
        ).pack(side="top", anchor="w")

        def mk_btn(parent, text, cmd, bg):
            return tk.Button(
                parent, text=text, command=cmd, font=(FONT_NAME, 9),
                bg=bg, fg="white", activebackground="#4f6fe0",
                relief="flat", padx=5, pady=6, cursor="hand2",
            )

        def mk_grid_group(buttons, cols=2):
            """buttons: [(text, cmd, bg), ...]，排成兩列的小區塊(由左而右、上而下)，
            群組之間用一條直線隔開；格子不足時剩下的就空著。"""
            group = tk.Frame(band, bg=PRIMARY_DARK)
            group.pack(side="left", padx=(0, 6))
            for idx, (text, cmd, bg) in enumerate(buttons):
                r, c = divmod(idx, cols)
                mk_btn(group, text, cmd, bg).grid(row=r, column=c, padx=2, pady=2, sticky="ew")
            tk.Frame(band, bg="#5b73d1", width=1).pack(side="left", fill="y", padx=(0, 6), pady=4)

        mk_grid_group([
            ("📂 載入座位表", self.load_seat_table, "#3b5fd9"),
            ("💾 存出座位表", self.save_seat_table, "#3b5fd9"),
        ], cols=1)
        mk_grid_group([
            ("📊 載入學生名單(Excel)", self.load_student_list_excel, "#0d9488"),
            ("📋 學生名單＆規則表", self.open_rules_popup, "#16a34a"),
            ("📂 載入學生個人規則表", self.load_rule_table, "#3b5fd9"),
            ("💾 存出學生個人規則表", self.save_rule_table, "#3b5fd9"),
        ])
        mk_grid_group([
            ("🏫 教室用規則表", self.open_room_popup, "#9333ea"),
            ("📂 載入教室規則表", self.load_room_config_table, "#7c3aed"),
            ("💾 存出教室規則表", self.save_room_config_table, "#7c3aed"),
        ])
        mk_grid_group([
            ("📤 匯出骰完教室名單(Excel)", self.export_roll_result_excel, "#0d9488"),
            ("📥 載回骰完教室名單", self.load_roll_result_folder, "#0d9488"),
            ("📝 匯出座位表(表格版)", self.export_word_table_report, "#475569"),
            ("📸 座位表截圖(PNG)", self.export_seat_table_screenshot, "#475569"),
            ("📄 匯出座位表(Word)", self.export_roll_word_report, "#475569"),
        ], cols=3)

    def open_rules_popup(self):
        self.rules_popup.refresh_class_options()
        self.rules_popup.show()

    def open_room_popup(self):
        self.room_popup.refresh_grade_tabs()
        self.room_popup.show()

    # ---------------- 分頁(年級) + 座位表 ----------------
    def _build_notebook(self):
        self.notebook = ttk.Notebook(self.root)
        self.notebook.grid(row=1, column=0, sticky="nsew")
        self.notebook.bind("<Double-Button-1>", self._rename_grade_tab)

        self.tab_frames = []
        for g in range(GRADE_COUNT):
            tab = tk.Frame(self.notebook, bg=BG, padx=8, pady=8)
            self.notebook.add(tab, text=self.grade_labels[g].get())
            self.tab_frames.append(tab)

            for col in range(3):
                tab.columnconfigure(col, weight=1)
            for row in range(2):
                tab.rowconfigure(row, weight=1)

            for class_idx in range(CLASS_COUNT):
                r, c = divmod(class_idx, 3)
                block = ClassBlock(tab, self, g, class_idx)
                block.frame.grid(row=r, column=c, sticky="n", padx=6, pady=6)
                self.classes[g][class_idx] = block

        self._build_removed_tab()

        # 復原按鈕放在分頁標籤那一列右邊的空白處：工具列在預設視窗寬度下已經全滿，再塞一顆
        # 會把左邊的按鈕擠出畫面；放這裡離座位表近，也不佔空間。
        self.undo_box = tk.Frame(self.root, bg=BG)
        self.undo_button = tk.Button(
            self.undo_box, command=self.undo, bg="#f59e0b", fg="black", font=(FONT_NAME, 9, "bold"),
            disabledforeground="#6b7280", activebackground="#fbbf24", relief="flat", bd=0, padx=12, pady=0,
        )
        self.redo_button = tk.Button(
            self.undo_box, command=self.redo, bg="#93c5fd", fg="black", font=(FONT_NAME, 9, "bold"),
            disabledforeground="#6b7280", activebackground="#bfdbfe", relief="flat", bd=0, padx=12, pady=0,
        )
        self.undo_button.pack(side="left", padx=(0, 6))
        self.redo_button.pack(side="left")
        self._place_undo_button()

    def _place_undo_button(self):
        self.undo_box.place(in_=self.notebook, relx=1.0, x=-8, y=0, anchor="ne")

    def _set_grade_label(self, g, label):
        """改年級名稱，並更新主畫面上所有用到它的地方。"""
        self.grade_labels[g].set(label)
        self.notebook.tab(g, text=label)
        self.grade_roll_checks[g].configure(text=label)
        for block in self.classes[g]:
            block._update_podium_label()

    def _rename_grade_tab(self, event):
        try:
            idx = self.notebook.index(f"@{event.x},{event.y}")
        except tk.TclError:
            return
        # 最後一頁是「被移除學生」，不是年級，不能改名。
        if not isinstance(idx, int) or idx >= GRADE_COUNT:
            return
        new_label = simpledialog.askstring("修改年級名稱", "年級名稱：", initialvalue=self.grade_labels[idx].get())
        if new_label and new_label.strip():
            self._set_grade_label(idx, new_label.strip())
            self.rules_popup.refresh_class_options()
            self.room_popup.refresh_grade_tabs()
            self.commit("修改年級名稱")

    # ---------------- 檔案存取 ----------------
    # ---- 座位表／學生個人規則表／教室規則表：共用的「打包」「套用」邏輯 ----
    # 存出入口(save_xxx)跟備份(匯出骰完教室名單時自動存一份)共用 _build_xxx_data；
    # 載入入口(load_xxx)跟還原(載回骰完教室名單時自動還原)共用 _apply_xxx_data。

    def _build_seat_table_data(self):
        return {
            "rows": ROWS, "cols": COLS,
            "grades": [
                {"classes": [self.classes[g][c].seats_to_dict() for c in range(CLASS_COUNT)]}
                for g in range(GRADE_COUNT)
            ],
        }

    def _apply_seat_table_data(self, data):
        grades = data.get("grades", [])
        if len(grades) != GRADE_COUNT:
            raise ValueError("座位表格式不正確（年級數量需為 3）。")
        for g, grade_data in enumerate(grades):
            classes = grade_data.get("classes", [])
            if len(classes) != CLASS_COUNT:
                raise ValueError("座位表格式不正確（每個年級班級數量需為 6）。")
            for c, seat_list in enumerate(classes):
                self.classes[g][c].seats_from_dict(seat_list)
        self.room_popup.refresh_feasible_count()

    def _build_rule_table_data(self):
        return {
            "gradeLabels": [v.get() for v in self.grade_labels],
            # 國際組分法以前沒有存：用「廠商考」骰的名單載回來會變成預設的「校內考」，
            # 一重骰就把國際組也排進教室。
            "intlMode": next(k for k, v in INTL_MODE_CODES.items() if v == self.intl_mode_var.get()),
            "grades": [
                {"classes": [self.classes[g][c].roster_to_dict() for c in range(CLASS_COUNT)]}
                for g in range(GRADE_COUNT)
            ],
            "roomConfigs": [
                {"grade": g, "class": c, **self.room_configs[(g, c)]}
                for g in range(GRADE_COUNT) for c in range(CLASS_COUNT)
            ],
        }

    def _apply_rule_table_data(self, data):
        labels = data.get("gradeLabels")
        if isinstance(labels, list) and len(labels) == GRADE_COUNT:
            for i, lbl in enumerate(labels):
                self._set_grade_label(i, lbl)

        grades = data.get("grades", [])
        if len(grades) == GRADE_COUNT:
            for g, grade_data in enumerate(grades):
                classes = grade_data.get("classes", [])
                if len(classes) == CLASS_COUNT:
                    for c, roster_list in enumerate(classes):
                        self.classes[g][c].roster_from_dict(roster_list)

        # 舊檔沒有 intlMode，維持目前畫面上的選擇。
        if data.get("intlMode") in INTL_MODE_CODES:
            self.intl_mode_var.set(INTL_MODE_CODES[data["intlMode"]])

        room_configs = data.get("roomConfigs", [])
        self._apply_room_configs_list(room_configs)

        self.rules_popup.refresh_class_options()
        self.rules_popup.load_selected_class()
        for g in range(GRADE_COUNT):
            self.refresh_grade(g)

    def _build_room_config_data(self):
        return {
            "roomConfigs": [
                {"grade": g, "class": c, **self.room_configs[(g, c)]}
                for g in range(GRADE_COUNT) for c in range(CLASS_COUNT)
            ],
        }

    def _apply_room_configs_list(self, room_configs):
        for entry in room_configs:
            g, c = entry.get("grade"), entry.get("class")
            if (g, c) in self.room_configs:
                self.room_configs[(g, c)] = {
                    "enabled": bool(entry.get("enabled", False)),
                    "source_a": entry.get("source_a"),
                    "source_b": entry.get("source_b"),
                    "mode": entry.get("mode", "random"),
                }
        self.room_popup.refresh_all_rows()
        self.room_popup.refresh_feasible_count()

    def _apply_room_config_data(self, data):
        room_configs = data.get("roomConfigs", [])
        if not room_configs:
            raise ValueError("這個檔案裡沒有找到 roomConfigs 資料，格式不正確。")
        self._apply_room_configs_list(room_configs)

    def save_seat_table(self):
        path = filedialog.asksaveasfilename(
            title="存出座位表", defaultextension=".json",
            initialfile="座位表.json", filetypes=[("JSON 檔案", "*.json")],
        )
        if not path:
            return
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self._build_seat_table_data(), f, ensure_ascii=False, indent=2)
        messagebox.showinfo("完成", f"座位表已存出：\n{path}")

    def load_seat_table(self):
        path = filedialog.askopenfilename(title="載入座位表", filetypes=[("JSON 檔案", "*.json")])
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            self._apply_seat_table_data(data)
            self._clear_removed_from_seats()
            self.commit("載入座位表")
            messagebox.showinfo("完成", f"座位表已載入：\n{path}")
        except Exception as e:
            messagebox.showerror("載入失敗", str(e))
        finally:
            self.commit("載入座位表")  # 載入到一半才出錯時，已經改掉的部分也要能復原

    def save_rule_table(self):
        path = filedialog.asksaveasfilename(
            title="存出學生個人規則表", defaultextension=".json",
            initialfile="學生個人規則表.json", filetypes=[("JSON 檔案", "*.json")],
        )
        if not path:
            return
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self._build_rule_table_data(), f, ensure_ascii=False, indent=2)
        messagebox.showinfo("完成", f"學生個人規則表已存出：\n{path}")

    def load_rule_table(self):
        path = filedialog.askopenfilename(title="載入學生個人規則表", filetypes=[("JSON 檔案", "*.json")])
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            self._apply_rule_table_data(data)
            self._clear_removed_from_seats()
            self.commit("載入學生個人規則表")
            messagebox.showinfo("完成", f"學生個人規則表已載入：\n{path}")
        except Exception as e:
            messagebox.showerror("載入失敗", str(e))
        finally:
            self.commit("載入學生個人規則表")

    def load_student_list_excel(self):
        if openpyxl is None:
            messagebox.showerror(
                "缺少套件",
                "讀取 Excel 需要 openpyxl 套件，請先執行：pip install openpyxl",
            )
            return

        path = filedialog.askopenfilename(
            title="載入學生名單 Excel", filetypes=[("Excel 檔案", "*.xlsx")],
        )
        if not path:
            return

        try:
            wb = openpyxl.load_workbook(path, data_only=True)

            grade_sheet_names = [f"G{n}" for n in GRADE_NUMBERS]
            if any(name in wb.sheetnames for name in grade_sheet_names):
                imported, skipped, touched_grades = self._import_student_list_by_grade_sheets(
                    wb, grade_sheet_names
                )
            elif "學生名單" in wb.sheetnames:
                imported, skipped, touched_grades = self._import_student_list_legacy_sheet(wb)
            else:
                raise ValueError(
                    "這個 Excel 檔案裡找不到「G7/G8/G9」或「學生名單」分頁，格式跟範例檔不一樣。"
                )

            for g in touched_grades:
                self.refresh_grade(g)
            self.rules_popup.load_selected_class()
            self.room_popup.refresh_feasible_count()

            self.commit("載入學生名單")

            msg = f"已匯入 {imported} 位學生姓名。"
            if skipped:
                msg += f"\n有 {skipped} 筆資料因為年級/班級/座號對不上(需為{CLASS_COUNT}班、座號1~{TOTAL})而被跳過。"
            messagebox.showinfo("匯入完成", msg)
        except Exception as e:
            messagebox.showerror("載入失敗", str(e))
        finally:
            self.commit("載入學生名單")

    def _import_student_list_by_grade_sheets(self, wb, grade_sheet_names):
        """新格式(如「115-1國中各分組名單」)：每個年級各自一個分頁，分頁名稱
        固定是 G7/G8/G9(對應 GRADE_NUMBERS)，七年級的學生從 G7 分頁找，八年級
        從 G8 找，以此類推。每個分頁用表頭文字(年級/班級/座號/姓名/性別/國際)
        動態找欄位位置，不假設固定欄數——不同年級分頁的欄位順序可能不一樣
        (例如「國際」欄位在 G7/G8 跟 G9 的位置就不同)。「班級」欄位是數字
        (1~6)，對應忠孝仁愛信義。「國際」欄位只要內容包含「國際」兩個字，
        就記成這位學生是國際組學生(is_international)，校內考模式骰座位時
        會用到。"""
        imported, skipped = 0, 0
        touched_grades = set()
        for g, sheet_name in zip(range(GRADE_COUNT), grade_sheet_names):
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
            col_idx = {v: i for i, v in enumerate(header) if v is not None}
            missing = [k for k in ("年級", "班級", "座號", "姓名") if k not in col_idx]
            if missing:
                raise ValueError(f"「{sheet_name}」分頁缺少欄位：{'、'.join(missing)}，格式跟範例檔不一樣。")

            def col(row, name):
                i = col_idx.get(name)
                return row[i] if i is not None and i < len(row) else None

            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
                name = col(row, "姓名")
                if not name or not str(name).strip():
                    continue
                cls_num = col(row, "班級")
                seat = col(row, "座號")
                gender = col(row, "性別")
                intl = col(row, "國際")
                try:
                    c = int(cls_num) - 1
                except (TypeError, ValueError):
                    c = None
                try:
                    seat_no = int(seat)
                except (TypeError, ValueError):
                    seat_no = None

                if c is None or not (0 <= c < CLASS_COUNT) or seat_no is None or not (1 <= seat_no <= TOTAL):
                    skipped += 1
                    continue

                roster_entry = self.classes[g][c].roster[seat_no - 1]
                roster_entry["name"] = str(name).strip()
                roster_entry["gender"] = str(gender).strip() if gender is not None else ""
                roster_entry["is_international"] = bool(intl and "國際" in str(intl))
                roster_entry["removed"] = None  # 重新載入名單，名單上有的人就不算被移除了
                imported += 1
                touched_grades.add(g)

        return imported, skipped, touched_grades

    def _import_student_list_legacy_sheet(self, wb):
        """舊格式：單一「學生名單」分頁，一列表頭裡並排好幾個年級的區塊，每個
        區塊都是「年級,班級,座號,姓名」四欄一組，用表頭文字 "年級" 自動找出
        每個區塊的起始欄，不假設固定欄數。性別欄位在每個區塊裡的位置也用
        表頭文字 "性別" 動態找，找不到就當作沒有性別資料。這個格式沒有「國際」
        欄位，不會動到 is_international。"""
        ws = wb["學生名單"]

        header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        block_starts = [i for i, v in enumerate(header) if v == "年級"]
        if not block_starts:
            raise ValueError("「學生名單」分頁的表頭找不到「年級」欄位，格式跟範例檔不一樣。")

        next_start = block_starts[1:] + [len(header)]
        gender_offsets = {}
        for start, end in zip(block_starts, next_start):
            gender_offsets[start] = next(
                (i for i in range(start, min(end, len(header))) if header[i] == "性別"), None
            )

        raw_rows = []
        grade_values = set()
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
            for start in block_starts:
                if start + 3 >= len(row):
                    continue
                grade, cls, seat, name = row[start], row[start + 1], row[start + 2], row[start + 3]
                if grade is None and cls is None and seat is None and name is None:
                    continue
                gender_col = gender_offsets.get(start)
                gender = row[gender_col] if gender_col is not None and gender_col < len(row) else None
                raw_rows.append((grade, cls, seat, name, gender))
                if grade is not None:
                    grade_values.add(grade)

        grade_order = sorted(grade_values, key=lambda v: (str(type(v)), v))[:GRADE_COUNT]
        grade_map = {v: i for i, v in enumerate(grade_order)}

        imported, skipped = 0, 0
        touched_grades = set()
        for grade, cls, seat, name, gender in raw_rows:
            if not name or not str(name).strip():
                continue
            g = grade_map.get(grade)
            c = CLASS_CHARS.index(cls) if cls in CLASS_CHARS else None
            try:
                seat_no = int(seat)
            except (TypeError, ValueError):
                seat_no = None

            if g is None or c is None or seat_no is None or not (1 <= seat_no <= TOTAL):
                skipped += 1
                continue

            roster_entry = self.classes[g][c].roster[seat_no - 1]
            roster_entry["name"] = str(name).strip()
            roster_entry["gender"] = str(gender).strip() if gender is not None else ""
            roster_entry["removed"] = None
            imported += 1
            touched_grades.add(g)

        return imported, skipped, touched_grades

    def export_seat_table_screenshot(self):
        """把下方座位表(目前分頁顯示的 6 個教室)存成 PNG 截圖。

        Tkinter 本身沒有「用更高解析度重畫」這種功能，這裡是先把畫面實際的
        螢幕畫素截下來，再用高品質的方式放大兩倍存檔，所以嚴格來說不是真的
        多出細節，是放大後比較不會糊的截圖；如果視窗被其他視窗擋住，截到的
        會是擋住的東西，所以截圖前會先把視窗拉到最前面。
        """
        if ImageGrab is None or Image is None:
            messagebox.showerror(
                "缺少套件",
                "截圖功能需要 Pillow 套件，請先執行：pip install Pillow",
            )
            return

        path = filedialog.asksaveasfilename(
            title="儲存座位表截圖", defaultextension=".png",
            initialfile="座位表截圖.png", filetypes=[("PNG 圖片", "*.png")],
        )
        if not path:
            return

        try:
            self.undo_box.place_forget()  # 按鈕疊在分頁列上，不要一起截進去
            self.root.lift()
            self.root.focus_force()
            self.root.update()

            x0 = self.notebook.winfo_rootx()
            y0 = self.notebook.winfo_rooty()
            w = self.notebook.winfo_width()
            h = self.notebook.winfo_height()

            shot = ImageGrab.grab(bbox=(x0, y0, x0 + w, y0 + h))
            shot_2x = shot.resize((w * 2, h * 2), Image.LANCZOS)
            shot_2x.save(path)
            messagebox.showinfo("完成", f"座位表截圖已儲存(放大兩倍，{w * 2} x {h * 2})：\n{path}")
        except Exception as e:
            messagebox.showerror("截圖失敗", str(e))
        finally:
            self._place_undo_button()

    def export_roll_word_report(self):
        """把「骰座位範圍」勾選的年級、每個年級 6 個教室的座位表各截一張圖，
        一張圖一頁(橫向)貼進 Word 文件，方便直接列印。例如勾了七、八年級，
        就是 2 x 6 = 12 間教室、12 頁。"""
        if ImageGrab is None or Image is None:
            messagebox.showerror(
                "缺少套件",
                "這個功能需要 Pillow 套件，請先執行：pip install Pillow",
            )
            return
        if docx is None:
            messagebox.showerror(
                "缺少套件",
                "匯出 Word 需要 python-docx 套件，請先執行：pip install python-docx",
            )
            return

        grades = self.selected_grades()
        if not grades:
            messagebox.showwarning("沒有勾選年級", "請先在右上角「骰座位範圍」至少勾選一個年級。")
            return

        path = filedialog.asksaveasfilename(
            title="匯出座位表 Word 文件", defaultextension=".docx",
            initialfile="座位表.docx", filetypes=[("Word 文件", "*.docx")],
        )
        if not path:
            return

        original_tab = self.notebook.index(self.notebook.select())
        tmp_dir = tempfile.mkdtemp(prefix="seat_word_")
        try:
            self.root.lift()
            self.root.focus_force()

            # 截圖：依序切到每個勾選的年級分頁(切頁後要讓畫面先畫完才能截到正確內容)，
            # 把該年級 6 間教室各自的座位表範圍截下來，個別存成暫存 PNG。
            shots = []  # [(標題文字, 圖片路徑), ...]
            self.print_mode = True
            for g in grades:
                self.refresh_grade(g)
            for g in grades:
                self.notebook.select(g)
                self.root.update()
                self.root.update_idletasks()
                grade_name = self.grade_labels[g].get()
                for c in range(CLASS_COUNT):
                    block = self.classes[g][c]
                    x0 = block.frame.winfo_rootx()
                    y0 = block.frame.winfo_rooty()
                    w = block.frame.winfo_width()
                    h = block.frame.winfo_height()
                    shot = ImageGrab.grab(bbox=(x0, y0, x0 + w, y0 + h))
                    shot = shot.resize((w * 2, h * 2), Image.LANCZOS)
                    img_path = os.path.join(tmp_dir, f"{g}_{c}.png")
                    shot.save(img_path)
                    shots.append((f"{grade_name} {block.class_label_text}　座位表", img_path, w, h))

            self._end_print_mode()
            self.notebook.select(original_tab)

            # 組 Word：整份文件用同一個 section，設成橫向，每張圖後面插分頁，
            # 這樣每張座位表就會自己獨立一頁、方向都是橫的。
            doc = docx.Document()
            section = doc.sections[0]
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width, section.page_height = section.page_height, section.page_width
            margin = Mm(12)
            section.top_margin = margin
            section.bottom_margin = margin
            section.left_margin = margin
            section.right_margin = margin
            usable_width = section.page_width - section.left_margin - section.right_margin

            # 圖片直接佔滿一頁、不另外加標題文字列，避免文字跟圖片分開變成
            # 多一頁(標題獨自一頁、圖片被擠到下一頁)。班級／年級資訊已經畫
            # 在截圖裡面(座位表上方本來就有「七年忠班講台」等字樣)。
            usable_height = section.page_height - section.top_margin - section.bottom_margin
            for i, (_title, img_path, w, h) in enumerate(shots):
                if i > 0:
                    doc.add_page_break()
                pic_width = usable_width
                if h > 0 and (pic_width * h / w) > usable_height:
                    # 圖片太高塞不進一頁時，改用限制高度來縮小，避免溢出到下一頁。
                    pic_width = None
                pic_paragraph = doc.add_paragraph()
                pic_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run2 = pic_paragraph.add_run()
                if pic_width is not None:
                    run2.add_picture(img_path, width=pic_width)
                else:
                    run2.add_picture(img_path, height=usable_height)

            doc.save(path)
            messagebox.showinfo("完成", f"已把 {len(shots)} 間教室的座位表匯出到 Word 文件：\n{path}")
        except Exception as e:
            self._end_print_mode()
            self.notebook.select(original_tab)
            messagebox.showerror("匯出失敗", str(e))
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    def _end_print_mode(self):
        if self.print_mode:
            self.print_mode = False
            self.refresh_all_grades()

    # ---------------- 匯出座位表(Word 表格版) ----------------
    # 跟截圖版不同：每間教室直接用 Word 表格排出來，字是 Word 裡真正的文字，
    # 列印跟直接在 Word 打字一樣清楚，匯出後也能直接在 Word 修改。
    TABLE_PAGE_W, TABLE_PAGE_H, TABLE_MARGIN = 297, 210, 12  # A4 橫向，單位 mm
    TABLE_SEAT_MAX_W, TABLE_MIN_GAP = 40, 3                  # 座位最寬 / 直行間走道最窄(mm)
    TABLE_TOP_ROW_H, TABLE_NAME_ROW_H = 8, 11                # 座位上排(班級字/座號) / 下排(姓名)高度(mm)
    TABLE_SEAT_AREA_H = 142                                  # 整個座位表最高(mm)，超過就把每一排等比例縮矮

    @staticmethod
    def _docx_run(paragraph, text, size, bold=False, color=None):
        run = paragraph.add_run(text)
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = FONT_NAME
        run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), FONT_NAME)
        if color:
            run.font.color.rgb = RGBColor.from_string(color)
        return run

    @staticmethod
    def _docx_cell_borders(cell, top=False, left=False, bottom=False, right=False):
        tc_pr = cell._tc.get_or_add_tcPr()
        old = tc_pr.find(qn("w:tcBorders"))
        if old is not None:
            tc_pr.remove(old)
        borders = OxmlElement("w:tcBorders")
        for edge, on in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
            el = OxmlElement(f"w:{edge}")
            if on:
                el.set(qn("w:val"), "single")
                el.set(qn("w:sz"), "8")
                el.set(qn("w:space"), "0")
                el.set(qn("w:color"), "000000")
            else:
                el.set(qn("w:val"), "nil")
            borders.append(el)
        # Word 對 tcPr 子元素的順序很嚴格，要插在 shd/vAlign 等元素前面。
        tc_pr.insert_element_before(
            borders, "w:shd", "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText",
            "w:vAlign", "w:hideMark", "w:headers", "w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange",
        )

    @staticmethod
    def _docx_cell_shading(cell, fill_hex):
        tc_pr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill_hex)
        tc_pr.insert_element_before(
            shd, "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText",
            "w:vAlign", "w:hideMark", "w:headers", "w:cellIns", "w:cellDel", "w:cellMerge", "w:tcPrChange",
        )

    def _docx_table(self, doc, widths_mm, row_heights_mm):
        """建一個沒有框線、固定欄寬列高、置中的表格。"""
        table = doc.add_table(rows=len(row_heights_mm), cols=len(widths_mm))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        tbl_pr = table._tbl.tblPr
        cell_mar = OxmlElement("w:tblCellMar")
        for side in ("top", "left", "bottom", "right"):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:w"), "28")
            el.set(qn("w:type"), "dxa")
            cell_mar.append(el)
        tbl_pr.insert_element_before(cell_mar, "w:tblLook", "w:tblCaption", "w:tblDescription", "w:tblPrChange")
        for i, w in enumerate(widths_mm):
            table.columns[i].width = Mm(w)
        for r, h in enumerate(row_heights_mm):
            row = table.rows[r]
            row.height = Mm(h)
            row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            for i, cell in enumerate(row.cells):
                cell.width = Mm(widths_mm[i])
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        return table

    def _docx_spacer(self, doc, size_pt, page_break=False):
        p = doc.add_paragraph()
        p.paragraph_format.page_break_before = page_break
        self._docx_run(p, "", size_pt)
        p.paragraph_format.line_spacing = Pt(size_pt)
        return p

    def _add_room_table_page(self, doc, block, first_page):
        usable_w = self.TABLE_PAGE_W - 2 * self.TABLE_MARGIN
        # 開頭的小段落：不是第一頁就從新的一頁開始；同時把表格隔開，Word 才不會把相鄰表格黏成一個。
        self._docx_spacer(doc, 1, page_break=not first_page)

        label = block.class_label_text
        if label.endswith("(可雙擊編輯)"):
            label = label[: -len("(可雙擊編輯)")]
        header = self._docx_table(doc, [50, usable_w - 100, 50], [9])
        self._docx_run(header.cell(0, 1).paragraphs[0], label, 16, bold=True)
        count_p = header.cell(0, 2).paragraphs[0]
        count_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        self._docx_run(count_p, block.count_label.cget("text"), 11, bold=True, color="4B5563")

        self._docx_spacer(doc, 4)
        podium = self._docx_table(doc, [usable_w], [9])
        self._docx_cell_shading(podium.cell(0, 0), "9CA3AF")
        self._docx_run(podium.cell(0, 0).paragraphs[0], block.podium_label.cget("text"), 14, bold=True, color="FFFFFF")
        self._docx_spacer(doc, 6)

        def seat_info(r, col):
            seat = block.seats[r * COLS + col]
            student = self.student_of(seat["assigned"])
            occupied = student is not None and student["name"].strip() != ""
            return seat, student, occupied

        def visible(r, col):
            seat, _student, occupied = seat_info(r, col)
            return occupied or seat["enabled"]

        used_cols = [col for col in range(COLS) if any(visible(r, col) for r in range(ROWS))]
        if not used_cols:
            return
        used_rows = [r for r in range(ROWS) if any(visible(r, col) for col in range(COLS))]
        first, last = used_cols[0], used_cols[-1]
        span = last - first + 1
        n_rows = used_rows[-1] + 1  # 只把最後面整排沒東西的排拿掉，前面的排照樣保留

        # 跟螢幕的列印模式一樣：左右整行沒東西的直行拿掉，剩下的直行平均散開、以講台為中心。
        if span == 1:
            seat_w, gap = self.TABLE_SEAT_MAX_W, 0
        else:
            seat_w = min((usable_w - self.TABLE_MIN_GAP * (span - 1)) / span, self.TABLE_SEAT_MAX_W)
            gap = (usable_w - seat_w * span) / (span - 1)
        widths, seat_col_index = [], []
        for k in range(span):
            seat_col_index.append(len(widths))
            widths += [seat_w / 2, seat_w / 2]
            if k < span - 1:
                widths.append(gap)
        # 座位表下方還要留位置印人員組成，8 排座位的教室照原本的列高會多擠出一頁，
        # 所以總高度超過上限時把每一排縮矮一點；7 排以下的教室不受影響。
        row_h = self.TABLE_TOP_ROW_H + self.TABLE_NAME_ROW_H
        scale = min(1, self.TABLE_SEAT_AREA_H / (n_rows * row_h))
        heights = []
        for _ in range(n_rows):
            heights += [self.TABLE_TOP_ROW_H * scale, self.TABLE_NAME_ROW_H * scale]
        table = self._docx_table(doc, widths, heights)

        # 先把所有格子(含走道)的框線清掉，再一格一格畫座位。
        for row in table.rows:
            for cell in row.cells:
                self._docx_cell_borders(cell)

        highlight_intl = self.highlight_intl_var.get()
        for r in range(n_rows):
            for k, col in enumerate(range(first, last + 1)):
                seat, student, occupied = seat_info(r, col)
                ci = seat_col_index[k]
                top_l, top_r = table.cell(2 * r, ci), table.cell(2 * r, ci + 1)
                name_cell = table.cell(2 * r + 1, ci).merge(table.cell(2 * r + 1, ci + 1))
                if occupied:
                    self._docx_cell_borders(top_l, top=True, left=True, bottom=True, right=True)
                    self._docx_cell_borders(top_r, top=True, left=True, bottom=True, right=True)
                    self._docx_cell_borders(name_cell, top=True, left=True, bottom=True, right=True)
                    a = seat["assigned"]
                    self._docx_run(top_l.paragraphs[0], CLASS_CHARS[a["c"]], 12, bold=True)
                    self._docx_run(top_r.paragraphs[0], f"{student['seatNo']:02d}", 12, bold=True)
                    name = student["name"].strip()
                    name_size = min(16, (seat_w - 2) / (max(len(name), 1) * 0.3528))
                    self._docx_run(name_cell.paragraphs[0], name, round(name_size, 1), bold=True)
                    if highlight_intl and student.get("is_international", False):
                        for cell in (top_l, top_r, name_cell):
                            self._docx_cell_shading(cell, INTL_HIGHLIGHT_BG.lstrip("#").upper())
                elif seat["enabled"]:
                    # 有勾選但沒人坐：只畫外框，裡面全白。
                    self._docx_cell_borders(top_l, top=True, left=True)
                    self._docx_cell_borders(top_r, top=True, right=True)
                    self._docx_cell_borders(name_cell, left=True, bottom=True, right=True)

        # 人員組成印在座位表下方，跟畫面上的位置一樣；直接用畫面上那行字，兩邊才不會不一致。
        self._docx_spacer(doc, 4)
        comp = self._docx_table(doc, [usable_w], [7])
        comp_p = comp.cell(0, 0).paragraphs[0]
        comp_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        self._docx_run(comp_p, block.composition_label.cget("text"), 11, bold=True)

    def export_word_table_report(self):
        """「骰座位範圍」勾選的年級，每間教室一頁(A4 橫向)，用 Word 表格排出座位表。"""
        if docx is None:
            messagebox.showerror(
                "缺少套件",
                "匯出 Word 需要 python-docx 套件，請先執行：pip install python-docx",
            )
            return

        grades = self.selected_grades()
        if not grades:
            messagebox.showwarning("沒有勾選年級", "請先在右上角「骰座位範圍」至少勾選一個年級。")
            return

        path = filedialog.asksaveasfilename(
            title="匯出座位表 Word 文件(表格版)", defaultextension=".docx",
            initialfile="座位表_表格版.docx", filetypes=[("Word 文件", "*.docx")],
        )
        if not path:
            return

        try:
            doc = docx.Document()
            section = doc.sections[0]
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width, section.page_height = Mm(self.TABLE_PAGE_W), Mm(self.TABLE_PAGE_H)
            for side in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
                setattr(section, side, Mm(self.TABLE_MARGIN))
            normal = doc.styles["Normal"]
            normal.font.name = FONT_NAME
            normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), FONT_NAME)
            normal.paragraph_format.space_before = Pt(0)
            normal.paragraph_format.space_after = Pt(0)
            normal.paragraph_format.line_spacing = 1.0

            first_page = True
            for g in grades:
                for c in range(CLASS_COUNT):
                    self._add_room_table_page(doc, self.classes[g][c], first_page)
                    first_page = False
            self._docx_spacer(doc, 1)

            doc.save(path)
            messagebox.showinfo(
                "完成", f"已把 {len(grades) * CLASS_COUNT} 間教室的座位表(表格版)匯出到 Word 文件：\n{path}",
            )
        except Exception as e:
            messagebox.showerror("匯出失敗", str(e))

    def export_personal_rules_excel(self):
        """把學生名單與個人規則(留在原班／獨立考場／不與特定人士同考場)匯出成 Excel，
        涵蓋 3 個年級、6 班、所有已填姓名的學生。"""
        if openpyxl is None:
            messagebox.showerror(
                "缺少套件",
                "匯出 Excel 需要 openpyxl 套件，請先執行：pip install openpyxl",
            )
            return

        path = filedialog.asksaveasfilename(
            title="匯出學生規則表", defaultextension=".xlsx",
            initialfile="學生規則表.xlsx", filetypes=[("Excel 檔案", "*.xlsx")],
        )
        if not path:
            return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "學生規則表"
            ws.append([
                "年級(2碼)", "班級(2碼)", "座號(2碼)", "姓名",
                "留在原班", "獨立考場", "不與特定人士同考場", "國際組",
            ])

            row_count = 0
            for g in range(GRADE_COUNT):
                grade_num = GRADE_NUMBERS[g]
                for c in range(CLASS_COUNT):
                    for student in self.classes[g][c].roster:
                        if not student["name"].strip() or student.get("removed"):
                            continue
                        ws.append([
                            f"{grade_num:02d}",
                            f"{c + 1:02d}",
                            f"{student['seatNo']:02d}",
                            student["name"],
                            "V" if student.get("stay_home") else "",
                            "V" if student.get("separate_room") else "",
                            "、".join(student.get("avoid_with", [])),
                            "V" if student.get("is_international") else "",
                        ])
                        row_count += 1

            if row_count == 0:
                messagebox.showwarning("沒有資料", "目前所有班級的名單都是空的，沒有東西可以匯出。")
                return

            wb.save(path)
            messagebox.showinfo("完成", f"已匯出 {row_count} 位學生的規則資料：\n{path}")
        except Exception as e:
            messagebox.showerror("匯出失敗", str(e))

    # 匯出骰完教室名單用的資料夾裡，三份備份固定用這些檔名，載回時才找得到。
    ROLL_BACKUP_SEAT_FILE = "座位表.json"
    ROLL_BACKUP_RULE_FILE = "學生個人規則表.json"
    ROLL_BACKUP_ROOM_FILE = "教室規則表.json"
    ROLL_RESULT_FILE = "骰完教室名單.xlsx"

    def _build_roll_result_rows(self):
        """依照 忠孝仁愛信義 的順序、每間教室照 READING_ORDER(直行優先，最左上
        第1個、往下第2個)讀座位，整理成要寫進 Excel 的資料列。只包含「骰座位
        範圍」有勾選的年級。"""
        gender_code = {"男": 1, "女": 2}
        rows = []
        for g in self.selected_grades():
            grade_num = GRADE_NUMBERS[g]
            for c in range(CLASS_COUNT):
                block = self.classes[g][c]
                exam_room = f"{grade_num}{c + 1:02d}"  # 例如七年忠班教室 -> 701
                exam_seq = 0
                for i in READING_ORDER:
                    assigned = block.seats[i]["assigned"]
                    if assigned is None:
                        continue
                    exam_seq += 1
                    student = self.classes[assigned["g"]][assigned["c"]].roster[assigned["idx"]]
                    rows.append([
                        f"{grade_num:02d}",
                        f"{assigned['c'] + 1:02d}",
                        f"{student['seatNo']:02d}",
                        gender_code.get(student.get("gender", ""), ""),
                        student["name"],
                        exam_room,
                        f"{exam_seq:02d}",
                    ])
        return rows

    def export_roll_result_excel(self):
        """把骰完教室的結果匯出成一個資料夾：裡面有 Excel 名單(年級/班級/座號/
        性別/姓名是學生原本的身分，試場/試場編號是這次骰完分配到的教室和教室內
        第幾個位置)，同時備份當時用的座位表／學生個人規則表／教室規則表，方便之後
        用「載回骰完教室名單」整套還原。"""
        if openpyxl is None:
            messagebox.showerror(
                "缺少套件",
                "匯出 Excel 需要 openpyxl 套件，請先執行：pip install openpyxl",
            )
            return

        rows = self._build_roll_result_rows()
        if not rows:
            messagebox.showwarning(
                "還沒有骰座位結果",
                "「骰座位範圍」勾選的年級都還沒有排定學生座位，請先按「🎲 開始骰全部教室」再匯出。",
            )
            return

        parent_dir = filedialog.askdirectory(title="選擇要存放「骰完教室名單」資料夾的位置")
        if not parent_dir:
            return

        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        folder = os.path.join(parent_dir, f"骰完教室名單_{timestamp}")
        try:
            os.makedirs(folder, exist_ok=False)

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "骰完教室名單"
            ws.append(["年級(2碼)", "班級(2碼)", "座號(2碼)", "性別(1:男,2:女)", "姓名", "試場", "試場編號"])
            for row in rows:
                ws.append(row)

            ws_label = wb.create_sheet("試場名稱")
            ws_label.append(["年級", "班級", "試場", "可編輯顯示名稱"])
            for g in self.selected_grades():
                grade_num = GRADE_NUMBERS[g]
                for c in range(CLASS_COUNT):
                    ws_label.append([
                        self.grade_labels[g].get(),
                        f"{CLASS_CHARS[c]}班",
                        f"{grade_num}{c + 1:02d}",
                        self.classes[g][c].class_label_text,
                    ])

            wb.save(os.path.join(folder, self.ROLL_RESULT_FILE))

            with open(os.path.join(folder, self.ROLL_BACKUP_SEAT_FILE), "w", encoding="utf-8") as f:
                json.dump(self._build_seat_table_data(), f, ensure_ascii=False, indent=2)
            with open(os.path.join(folder, self.ROLL_BACKUP_RULE_FILE), "w", encoding="utf-8") as f:
                json.dump(self._build_rule_table_data(), f, ensure_ascii=False, indent=2)
            with open(os.path.join(folder, self.ROLL_BACKUP_ROOM_FILE), "w", encoding="utf-8") as f:
                json.dump(self._build_room_config_data(), f, ensure_ascii=False, indent=2)

            messagebox.showinfo(
                "完成",
                f"已匯出 {len(rows)} 筆學生座位資料，並備份當時的座位表／學生個人規則表／教室規則表：\n{folder}",
            )
        except Exception as e:
            messagebox.showerror("匯出失敗", str(e))

    def load_roll_result_folder(self):
        """載回「匯出骰完教室名單」產生的資料夾：選那份 Excel，會自動從同一個
        資料夾找回當初一起備份的座位表／學生個人規則表／教室規則表並整套還原。
        最早期的版本只有一份 Excel、沒有備份，這時改用 Excel 的內容排回座位。"""
        path = filedialog.askopenfilename(
            title="選擇要載回的「骰完教室名單.xlsx」", filetypes=[("Excel 檔案", "*.xlsx")],
        )
        if not path:
            return

        folder = os.path.dirname(path)
        restored, missing = [], []
        try:
            seat_path = os.path.join(folder, self.ROLL_BACKUP_SEAT_FILE)
            if os.path.exists(seat_path):
                with open(seat_path, "r", encoding="utf-8") as f:
                    self._apply_seat_table_data(json.load(f))
                restored.append("座位表")
            else:
                missing.append("座位表")

            rule_path = os.path.join(folder, self.ROLL_BACKUP_RULE_FILE)
            if os.path.exists(rule_path):
                with open(rule_path, "r", encoding="utf-8") as f:
                    self._apply_rule_table_data(json.load(f))
                restored.append("學生個人規則表")
            else:
                missing.append("學生個人規則表")

            room_path = os.path.join(folder, self.ROLL_BACKUP_ROOM_FILE)
            if os.path.exists(room_path):
                with open(room_path, "r", encoding="utf-8") as f:
                    self._apply_room_config_data(json.load(f))
                restored.append("教室規則表")
            else:
                missing.append("教室規則表")

            excel_note = ""
            if not os.path.exists(seat_path):
                if openpyxl is None:
                    raise ValueError("這個資料夾沒有座位表備份，要改從 Excel 還原，但是缺少 openpyxl 套件。")
                count = self._apply_roll_result_excel(path)
                restored.append("Excel 裡的座位")
                excel_note = (
                    f"\n\n因為沒有座位表備份，改用 Excel 把 {count} 位學生照「試場編號」依序排進目前有勾選的座位。"
                    "每個人的教室和試場編號跟 Excel 一樣，但 Excel 沒有記錄空位在哪裡，"
                    "實際坐在第幾排第幾行可能跟當初不同，請核對。"
                )
            self._clear_removed_from_seats()
            self.rules_popup.load_selected_class()
            self.room_popup.refresh_feasible_count()
            self.commit("載回骰完教室名單")

            msg = f"已從資料夾載回：{folder}\n還原了：{'、'.join(restored) if restored else '(無)'}"
            if missing:
                msg += f"\n這個資料夾裡找不到：{'、'.join(missing)}(可能被移動或刪除了)"
            messagebox.showinfo("載回完成", msg + excel_note + self._intl_mode_hint())
        except Exception as e:
            messagebox.showerror("載回失敗", str(e))
        finally:
            self.commit("載回骰完教室名單")

    def _intl_mode_hint(self):
        """舊名單沒有存國際組分法。如果載回來的國際組學生全部都沒有座位、畫面上選的卻是
        「校內考」，多半是當初用「廠商考」骰的，提醒老師自己切換(只是推測，不自動改)。"""
        if self.intl_mode_var.get() != INTL_MODE_SCHOOL:
            return ""
        total = sum(
            1 for row in self.classes for block in row for i in block.rollable_indices()
            if block.roster[i].get("is_international")
        )
        seated = sum(
            1 for row in self.classes for block in row for s in block.seats
            if (self.student_of(s["assigned"]) or {}).get("is_international")
        )
        if total == 0 or seated > 0:
            return ""
        return (
            f"\n\n注意：這份名單裡的 {total} 位國際組學生都沒有座位，當初可能是用「廠商考」骰的，"
            "但目前右上角選的是「校內考」。如果要重新骰座位，請先把「國際組分法」改成「廠商考」，"
            "不然國際組會被排進教室。"
        )

    def _apply_roll_result_excel(self, path):
        """只有「骰完教室名單.xlsx」、沒有座位表備份時，用 Excel 的內容還原姓名、性別和座位，
        回傳排了幾個人。試場編號 = 教室裡第幾個有坐人的座位，所以同一間教室的人依編號
        放進前面幾個有勾選的座位，再匯出時編號就會一樣。"""
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb["骰完教室名單"] if "骰完教室名單" in wb.sheetnames else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        header = [str(v or "") for v in rows[0]] if rows else []

        def find_col(*names):
            # 表頭帶有說明文字，例如「年級(2碼)」，只比對括號前面。
            return next((i for i, v in enumerate(header) if v.split("(")[0].strip() in names), None)

        cols = {k: find_col(k) for k in ("年級", "班級", "座號", "姓名", "試場", "試場編號")}
        missing = [k for k, i in cols.items() if i is None]
        if missing:
            raise ValueError(f"這份 Excel 缺少欄位：{'、'.join(missing)}，不是「骰完教室名單」。")
        gender_col = find_col("性別")

        # 先全部讀完、確認沒問題才開始改資料，中途遇到看不懂的列就不會留下改到一半的座位。
        students, rooms = {}, {}
        for n, row in enumerate(rows[1:], start=2):
            if row[cols["姓名"]] is None or not str(row[cols["姓名"]]).strip():
                continue
            try:
                g = GRADE_NUMBERS.index(int(row[cols["年級"]]))
                c, i = int(row[cols["班級"]]) - 1, int(row[cols["座號"]]) - 1
                room = int(row[cols["試場"]])
                room_g, room_c = GRADE_NUMBERS.index(room // 100), room % 100 - 1
                seq = int(row[cols["試場編號"]])
            except (TypeError, ValueError):
                raise ValueError(f"Excel 第 {n} 列的年級／班級／座號／試場資料看不懂。")
            if not (0 <= c < CLASS_COUNT and 0 <= room_c < CLASS_COUNT and 0 <= i < TOTAL):
                raise ValueError(f"Excel 第 {n} 列的班級／座號／試場超出範圍。")
            if (g, c, i) in students:
                raise ValueError(f"Excel 第 {n} 列的學生重複出現。")
            gender = str(row[gender_col]).strip() if gender_col is not None and row[gender_col] is not None else ""
            students[(g, c, i)] = (str(row[cols["姓名"]]).strip(), {"1": "男", "2": "女"}.get(gender, ""))
            rooms.setdefault((room_g, room_c), []).append((seq, (g, c, i)))
        for (room_g, room_c), people in rooms.items():
            if len(people) > TOTAL:
                raise ValueError(f"試場 {GRADE_NUMBERS[room_g]}{room_c + 1:02d} 超過 {TOTAL} 人。")

        for (g, c, i), (name, gender) in students.items():
            entry = self.classes[g][c].roster[i]
            entry["name"], entry["gender"], entry["removed"] = name, gender, None
        room_grades = {g for g, _c in rooms}
        for g in range(GRADE_COUNT):
            for block in self.classes[g]:
                for seat in block.seats:
                    a = seat["assigned"]
                    if g in room_grades or (a is not None and (a["g"], a["c"], a["idx"]) in students):
                        seat["assigned"] = None
        for (room_g, room_c), people in rooms.items():
            seats = self.classes[room_g][room_c].seats
            enabled = [p for p in READING_ORDER if seat_usable(seats[p])]
            # 目前可以坐的座位比 Excel 的人數少：把最前面還沒勾的座位打開到夠坐為止，
            # 全部打開還不夠才動用保留空位，不能讓名單上的人沒有座位。
            spare = [p for p in READING_ORDER if not seats[p]["enabled"]]
            spare += [p for p in READING_ORDER if seats[p]["blocked"]]
            for p in spare[:max(0, len(people) - len(enabled))]:
                seats[p]["enabled"], seats[p]["blocked"] = True, False
                enabled.append(p)
            enabled.sort(key=READING_ORDER_RANK.get)
            for p, (_seq, (g, c, i)) in zip(enabled, sorted(people)):
                seats[p]["assigned"] = {"g": g, "c": c, "idx": i}
        self.refresh_all_grades()
        return len(students)

    # ---------------- 教室規則表(混班設定)存取 ----------------
    def save_room_config_table(self):
        path = filedialog.asksaveasfilename(
            title="存出教室規則表", defaultextension=".json",
            initialfile="教室規則表.json", filetypes=[("JSON 檔案", "*.json")],
        )
        if not path:
            return
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self._build_room_config_data(), f, ensure_ascii=False, indent=2)
        messagebox.showinfo("完成", f"教室規則表已存出：\n{path}")

    def load_room_config_table(self):
        path = filedialog.askopenfilename(title="載入教室規則表", filetypes=[("JSON 檔案", "*.json")])
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            self._apply_room_config_data(data)
            self.commit("載入教室規則表")
            messagebox.showinfo("完成", f"教室規則表已載入：\n{path}")
        except Exception as e:
            messagebox.showerror("載入失敗", str(e))
        finally:
            self.commit("載入教室規則表")

    # ---------------- 全部教室一起骰 ----------------
    def selected_grades(self):
        """目前「骰座位範圍」勾選的年級索引列表，骰座位、匯出 Word 都共用這個範圍。"""
        return [g for g in range(GRADE_COUNT) if self.grade_roll_vars[g].get()]

    def roll_all_clicked(self):
        grades = self.selected_grades()
        if not grades:
            messagebox.showwarning("沒有勾選年級", "請先在右上角「骰座位範圍」至少勾選一個年級。")
            return

        # 先算座位夠不夠，骰之前就講清楚差在哪裡，不要等骰完才發現有人沒位子。
        lines = [line for g in grades for line in self._seat_shortage_lines(g)]
        if lines and not messagebox.askyesno(
            "座位不夠",
            "以下教室的座位不夠，骰完會有人沒有座位：\n\n" + "\n".join(lines) +
            "\n\n可以先取消一些保留空位、多勾選座位，或到「教室用規則表」重新配對。\n\n還是要繼續骰嗎？",
            icon="warning", default="no",
        ):
            return

        # 沒勾選的年級這次不考：座位全部清空，匯出骰完教室名單時也就不會有這些年級。
        for g in range(GRADE_COUNT):
            if g not in grades:
                for block in self.classes[g]:
                    for s in block.seats:
                        s["assigned"] = None
                self.refresh_grade(g)

        shortages, warnings = [], []
        for g in grades:
            grade_shortages, grade_warnings = self._roll_grade(g)
            shortages.extend(grade_shortages)
            warnings.extend(grade_warnings)
        self.commit("骰座位")

        grade_names = "、".join(self.grade_labels[g].get() for g in grades)
        if shortages:
            blocked = sum(1 for g in grades for block in self.classes[g] for s in block.seats if s["blocked"])
            shortages.append(
                "\n可以在空位上按右鍵，從「沒排到座位的名單」把人補進去；或是按「復原上一動」，"
                + (f"取消一些保留空位(目前共 {blocked} 個)、" if blocked else "")
                + "多勾選座位或重新配對後再骰一次。"
            )
            if warnings:
                shortages.append("")
        if shortages or warnings:
            messagebox.showwarning(
                "骰座位完成(有人沒排到座位)" if shortages else "骰座位完成(有規則沒辦法滿足)",
                "\n".join(shortages + warnings),
            )
        else:
            messagebox.showinfo("完成", f"已依照教室用規則表，把 {grade_names} 的學生骰進教室了。")

    def _seat_shortage_lines(self, g):
        """骰座位之前估算這個年級哪些教室坐不下，每組教室一行說明，坐得下就不列。

        互相配對的教室要合在一起算(人可以互相流動)；但「留在原班」和校內考的國際組只能坐
        自己班的教室，就算整組座位夠，自己班教室不夠一樣會有人沒位子。算出來的是理論上最少的人數，很多人「留在原班」時實際可能再多幾個。"""
        classes = self.classes[g]
        intl_school_mode = self.intl_mode_var.get() == INTL_MODE_SCHOOL
        capacity = [sum(1 for s in block.seats if seat_usable(s)) for block in classes]
        home = [
            sum(
                1 for i in block.rollable_indices()
                if block.roster[i].get("stay_home")
                or (intl_school_mode and block.roster[i].get("is_international"))
            )
            for block in classes
        ]
        total = [len(block.rollable_indices()) for block in classes]

        groups = {c: {c} for c in range(CLASS_COUNT)}
        for c in range(CLASS_COUNT):
            cfg = self.room_configs[(g, c)]
            if cfg["enabled"]:
                merged = set(groups[c])
                for src in (cfg["source_a"], cfg["source_b"]):
                    if src is not None:
                        merged |= groups[src]
                for x in merged:
                    groups[x] = merged

        lines = []
        for c in range(CLASS_COUNT):
            group = sorted(groups[c])
            if group[0] != c:
                continue  # 同一組只在第一間教室時算一次
            people, seats = sum(total[x] for x in group), sum(capacity[x] for x in group)
            seated_home = sum(min(home[x], capacity[x]) for x in group)
            seated = seated_home + min(people - sum(home[x] for x in group), seats - seated_home)
            if seated >= people:
                continue
            name = f"{self.grade_labels[g].get()}{'、'.join(CLASS_CHARS[x] for x in group)}班"
            blocked = sum(1 for x in group for s in classes[x].seats if s["blocked"])
            line = f"{name}：{people} 人，可以坐 {seats} 個"
            if blocked:
                line += f"(另有 {blocked} 個保留空位)"
            line += f"，至少會有 {people - seated} 人沒有座位"
            if people <= seats:
                line += "(留在原班或國際組的人比自己班教室的座位多)"
            lines.append(line)
        return lines

    def _solve_group_targets(self, rooms, mixed_rooms, capacity, sizes, iterations=40):
        """算出每間教室該留多少座位給它的兩個來源班。

        注意：教室的座位總數通常遠多於實際學生數(例如 2 間 64 人的教室只要
        坐 40 人)，所以不能像標準的「迭代比例調整」那樣每一輪都硬把每間
        教室的座位總數也校正成跟座位數相等，那樣會因為「班級人數總和」跟
        「教室座位總和」兩個目標對不上而不斷互相拉扯，最後可能收斂成「全部
        學生擠進同一間教室、另一間完全空著」這種荒謬結果。改成：班級人數
        這邊每輪都校正成剛好等於實際人數(等式)；教室座位這邊只有「超過」
        座位數時才往下縮(不等式)，座位有剩就讓它空著，不會硬塞滿。

        起始值是「每班平均分到它要去的每一間教室」(不是照教室容量比例)，
        只有某間教室真的坐不下時，才會把多出來的人往配對教室推，所以座位
        夠的時候同一班學生會平均分在兩間教室，不會集中在其中一間。
        """
        contributors = {}
        for r in rooms:
            s1, s2, _mode = mixed_rooms[r]
            for s in (s1, s2):
                keys = contributors.setdefault(s, [])
                if (r, s) not in keys:
                    keys.append((r, s))

        targets = {}
        for s, keys in contributors.items():
            for key in keys:
                targets[key] = sizes[s] / len(keys)

        for _ in range(iterations):
            allocated = {c: 0.0 for c in sizes}
            for (_r, s), v in targets.items():
                allocated[s] += v
            for c, want in sizes.items():
                if allocated.get(c, 0) > 1e-9:
                    factor = want / allocated[c]
                    for key in contributors.get(c, []):
                        targets[key] *= factor
            for r in rooms:
                s1, s2, _mode = mixed_rooms[r]
                total = targets[(r, s1)] + targets[(r, s2)]
                cap = capacity[r]
                if total > cap and total > 1e-9:
                    factor = cap / total
                    targets[(r, s1)] *= factor
                    targets[(r, s2)] *= factor

        return targets

    def _roll_grade(self, g):
        """依照教室用規則表，把這個年級 6 班的學生一次分配進對應的教室座位。

        因為同一個班級的學生可能同時被兩間不同教室當作來源(例如孝班學生
        分別被忠班教室跟仁班教室取用)，所以不能讓每間教室各自獨立抽籤，
        而是要先把每班「有填姓名」的學生洗牌成一份名單，再依序從對應名單
        裡領取，確保同一個學生不會被分配到兩個地方。

        每間教室實際可用座位數(載入座位表後可能不是 64)、每班實際學生數
        也都不一定一樣多，所以「一間教室該留多少座位給某個來源班」改用
        _solve_group_targets 統一算好目標值，而不是簡單對半分或依照處理
        順序貪心領取，才不會發生「明明整組座位數夠，卻因為分配不均而有
        學生被排不進教室」的狀況。

        個人規則：
          獨立考場 的學生(以及廠商考模式下的國際組學生)從一開始就不會進入
          名單池(rollable_indices 已排除)。
          留在原班 的學生拆成獨立的 home_only 池，只能在「自己班級的教室」
          被領取；其他(flexible)學生才可以被配對教室領走。
          不與特定人士同考場 在全部分配完後統一檢查、嘗試換座解決。
        """
        classes = self.classes[g]
        intl_school_mode = self.intl_mode_var.get() == INTL_MODE_SCHOOL

        # 國際組學生(intl_pool)在校內考模式下整批抽離出一般名單池，無條件只能
        # 排進自己班級的教室(跟 stay_home 一樣)，而且要排在那間教室最後面的
        # 位置，所以連「可不可以被配對教室領走」都不適用，獨立處理。
        pools = {}
        intl_pool = {}
        for c in range(CLASS_COUNT):
            home_only, flexible, intl_list = [], [], []
            for i in classes[c].rollable_indices():
                student = classes[c].roster[i]
                if intl_school_mode and student.get("is_international", False):
                    intl_list.append(i)
                elif student.get("stay_home", False):
                    home_only.append(i)
                else:
                    flexible.append(i)
            random.shuffle(home_only)
            random.shuffle(flexible)
            random.shuffle(intl_list)
            pools[c] = {"home_only": home_only, "flexible": flexible}
            intl_pool[c] = intl_list
        cursors = {c: {"home": 0, "flex": 0} for c in range(CLASS_COUNT)}

        def take(c, n, home_slot):
            cur = cursors[c]
            pool = pools[c]
            taken = []
            if home_slot:
                while len(taken) < n and cur["home"] < len(pool["home_only"]):
                    taken.append(pool["home_only"][cur["home"]])
                    cur["home"] += 1
            while len(taken) < n and cur["flex"] < len(pool["flexible"]):
                taken.append(pool["flexible"][cur["flex"]])
                cur["flex"] += 1
            return taken

        def remaining(c):
            cur = cursors[c]
            pool = pools[c]
            return (len(pool["home_only"]) - cur["home"]) + (len(pool["flexible"]) - cur["flex"])

        def remaining_home(c):
            return len(pools[c]["home_only"]) - cursors[c]["home"]

        def remaining_flex(c):
            return len(pools[c]["flexible"]) - cursors[c]["flex"]

        for block in classes:
            for s in block.seats:
                s["assigned"] = None

        # 決定每間教室的來源設定(混班、或單一來源)，純讀取 room_configs、不做
        # 任何實際排位動作，好讓後面算「國際組保留座位」時可以先估出每間教室
        # 大概會坐進多少一般學生。
        mixed_rooms = {}
        single_source = {}
        for c in range(CLASS_COUNT):
            cfg = self.room_configs[(g, c)]
            if cfg["enabled"] and cfg["source_a"] is not None and cfg["source_b"] is not None:
                mixed_rooms[c] = (cfg["source_a"], cfg["source_b"], cfg["mode"])
            elif cfg["enabled"] and (cfg["source_a"] is not None or cfg["source_b"] is not None):
                single_source[c] = cfg["source_a"] if cfg["source_a"] is not None else cfg["source_b"]
            else:
                single_source[c] = c

        parent = {c: c for c in range(CLASS_COUNT)}

        def find(x):
            while parent[x] != x:
                parent[x] = parent[parent[x]]
                x = parent[x]
            return x

        def union(a, b):
            ra, rb = find(a), find(b)
            if ra != rb:
                parent[ra] = rb

        for r, (s1, s2, _mode) in mixed_rooms.items():
            union(r, s1)
            union(r, s2)

        group_rooms = {}
        for r in mixed_rooms:
            group_rooms.setdefault(find(r), set()).add(r)

        # 每間教室幫自己班級的國際組學生(intl_pool[c])保留「試場編號最後面」
        # 的座位：照 READING_ORDER(直行優先)取這間教室已勾選座位裡排最後的
        # 幾格。一般學生完全不能坐這些格子，所以不管一般學生坐哪、中間有沒有
        # 空位，國際組學生的試場編號一定接在所有一般學生後面。例如教室勾了 45
        # 個座位、國際組 6 人，國際組就是試場編號 40~45。
        reserved_positions = {}
        for c in range(CLASS_COUNT):
            enabled_sorted = sorted(
                (i for i, s in enumerate(classes[c].seats) if seat_usable(s)),
                key=lambda p: READING_ORDER_RANK[p],
            )
            k = min(len(intl_pool[c]), len(enabled_sorted))
            reserved_positions[c] = set(enabled_sorted[len(enabled_sorted) - k:]) if k > 0 else set()

        def positions_for(c, cols):
            block = classes[c]
            reserved = reserved_positions[c]
            return [
                r * COLS + col for r in range(ROWS) for col in cols
                if seat_usable(block.seats[r * COLS + col]) and (r * COLS + col) not in reserved
            ]

        def enabled_positions(c):
            block = classes[c]
            reserved = reserved_positions[c]
            return [i for i, s in enumerate(block.seats) if seat_usable(s) and i not in reserved]

        def fill_room_single(c, src_class):
            block = classes[c]
            positions = enabled_positions(c)
            random.shuffle(positions)
            taken = take(src_class, len(positions), home_slot=(src_class == c))
            for pos, ridx in zip(positions, taken):
                block.seats[pos]["assigned"] = {"g": g, "c": src_class, "idx": ridx}

        def fill_room_split(c, s1, s2, mode, target1, target2):
            # s1 固定是 c 自己班(來源1)，s2 是配對班(來源2)；s1 在這間教室是
            # 「home slot」，可以領 home_only 的學生，s2 不行(它的 home slot
            # 是它自己那間教室)。
            block = classes[c]
            if mode == "column":
                # 兩班學生交叉放在不同直行(防作弊用)：單數行給 s1、雙數行給 s2，
                # 每次隨機決定哪一班拿單數行，座位數不會死板地照目標比例硬湊。
                # 如果某一班的人數真的不夠填滿它分到的那幾行，剩下的空位會在
                # 後面的收尾步驟(找還空著、配得上的座位)補上另一班的學生。
                even_cols = [i for i in range(COLS) if i % 2 == 0]
                odd_cols = [i for i in range(COLS) if i % 2 == 1]
                if random.random() < 0.5:
                    cols1, cols2 = even_cols, odd_cols
                else:
                    cols1, cols2 = odd_cols, even_cols
                pos1, pos2 = positions_for(c, cols1), positions_for(c, cols2)
                # 每班只坐到目標人數就好，不能把分到的直行全部坐滿：不然先處理的
                # 教室會把某班學生幾乎領光，配對教室只剩幾個人，同一班就集中在
                # 一間教室。positions_for 是一排一排橫著列出來的，取前面幾個等於
                # 從前排開始、平均分散到這班的每個直行。
                pos1 = pos1[:max(0, min(len(pos1), round(target1)))]
                pos2 = pos2[:max(0, min(len(pos2), round(target2)))]
            else:
                # 注意：這裡兩班的名額都要各自照 target 上限分配，不能把 s1
                # 分完之後「剩下的座位全部」都給 s2，不然座位數遠大於學生數
                # 時(教室通常比實際人數多)，s2 會在這間教室就把名額領光，
                # 另一間配對教室反而分不到人。
                positions = enabled_positions(c)
                random.shuffle(positions)
                n1 = max(0, min(len(positions), round(target1)))
                n2 = max(0, min(len(positions) - n1, round(target2)))
                pos1, pos2 = positions[:n1], positions[n1:n1 + n2]

            random.shuffle(pos1)
            random.shuffle(pos2)
            for src_class, positions, home_slot in ((s1, pos1, True), (s2, pos2, False)):
                taken = take(src_class, len(positions), home_slot)
                for pos, ridx in zip(positions, taken):
                    block.seats[pos]["assigned"] = {"g": g, "c": src_class, "idx": ridx}

        # 第一步：沒有啟用混班的教室，直接用自己班級(或唯一來源班)的學生填滿
        # 自己的座位(mixed_rooms/single_source 已經在前面決定好了)。
        for c, src in single_source.items():
            fill_room_single(c, src)

        # 第二步：有混班的教室依照「誰跟誰互相牽連」分組統一計算，容量要扣掉
        # 國際組保留座位，一般學生才不會被分配到比實際可坐還多的名額。
        capacity = {
            c: sum(1 for s in classes[c].seats if seat_usable(s)) - len(reserved_positions[c])
            for c in range(CLASS_COUNT)
        }

        for rooms_in_group in group_rooms.values():
            members = set(rooms_in_group)
            for r in rooms_in_group:
                s1, s2, _mode = mixed_rooms[r]
                members.update((s1, s2))
            sizes = {c: remaining(c) for c in members}

            targets = self._solve_group_targets(list(rooms_in_group), mixed_rooms, capacity, sizes)

            for r in rooms_in_group:
                s1, s2, mode = mixed_rooms[r]
                fill_room_split(r, s1, s2, mode, targets[(r, s1)], targets[(r, s2)])

        # 收尾：四捨五入(尤其是整行分班只能用整行為單位湊)難免會有一兩位學生
        # 剛好沒分配到，但同一組的教室可能還留有空位，這裡把還沒排到的學生
        # 補進還空著的座位，盡量補到滿。留在原班的學生只能補自己班級的教室，
        # 其餘(flexible)學生才可以補進配對教室。
        valid_rooms_for_class = {c: [] for c in range(CLASS_COUNT)}
        for r, (s1, s2, _mode) in mixed_rooms.items():
            valid_rooms_for_class[s1].append(r)
            valid_rooms_for_class[s2].append(r)
        for c in range(CLASS_COUNT):
            if c not in mixed_rooms:
                cfg = self.room_configs[(g, c)]
                if cfg["enabled"] and cfg["source_a"] is not None:
                    valid_rooms_for_class[cfg["source_a"]].append(c)
                elif cfg["enabled"] and cfg["source_b"] is not None:
                    valid_rooms_for_class[cfg["source_b"]].append(c)
                else:
                    valid_rooms_for_class[c].append(c)

        def fill_empty(c, n, rooms):
            filled = 0
            for r in rooms:
                if filled >= n:
                    break
                block = classes[r]
                reserved = reserved_positions[r]
                empty_positions = [
                    i for i, s in enumerate(block.seats)
                    if seat_usable(s) and s["assigned"] is None and i not in reserved
                ]
                random.shuffle(empty_positions)
                take_n = min(n - filled, len(empty_positions))
                taken = take(c, take_n, home_slot=(r == c))
                for pos, ridx in zip(empty_positions, taken):
                    block.seats[pos]["assigned"] = {"g": g, "c": c, "idx": ridx}
                filled += len(taken)
            return filled

        for c in range(CLASS_COUNT):
            need_home = remaining_home(c)
            if need_home > 0:
                fill_empty(c, need_home, [c])  # 留在原班只能補自己教室
            need_flex = remaining_flex(c)
            if need_flex > 0:
                fill_empty(c, need_flex, valid_rooms_for_class[c])

        # 國際組學生最後才排：每個人保留的座位(reserved_positions)就是這間教室
        # 試場編號排最後面的那幾格，所以不管誰先排完一般學生，國際組學生的
        # 試場編號一定會接在一般學生後面，符合「先排完一般學生、再排他們」的規則。
        for c in range(CLASS_COUNT):
            if not intl_pool[c]:
                continue
            block = classes[c]
            reserved_list = list(reserved_positions[c])
            random.shuffle(reserved_list)
            for pos, ridx in zip(reserved_list, intl_pool[c]):
                block.seats[pos]["assigned"] = {"g": g, "c": c, "idx": ridx}

        # 沒排到的人列出姓名，老師才知道要補誰；太多時只列前幾個，完整名單在空位按右鍵看得到。
        shortages = []
        for c in range(CLASS_COUNT):
            left = (
                pools[c]["home_only"][cursors[c]["home"]:] + pools[c]["flexible"][cursors[c]["flex"]:]
                + intl_pool[c][len(reserved_positions[c]):]
            )
            if left:
                names = [f"{i + 1:02d} {classes[c].roster[i]['name']}" for i in sorted(left)]
                more = "…等" if len(names) > 10 else ""
                shortages.append(
                    f"{self.grade_labels[g].get()}{CLASS_CHARS[c]}班還有 {len(left)} 位學生沒有座位："
                    f"{'、'.join(names[:10])}{more}"
                )

        warnings = self._resolve_avoid_conflicts(g)

        # 人數比座位少時，空位只能在每一直行的最後面：每個直行各自把有坐人的
        # 往前(講台方向)補齊、保持原本的前後順序，空位自然就集中到直行尾端。
        # 學生不會換到別的直行，所以整行分班的直行配置不受影響；國際組學生本來
        # 就在試場編號最後面，同一直行內往前補也不會跑到一般學生前面。
        for block in classes:
            for col in range(COLS):
                column_positions = [
                    r * COLS + col for r in range(ROWS) if seat_usable(block.seats[r * COLS + col])
                ]
                occupants = [
                    block.seats[p]["assigned"] for p in column_positions
                    if block.seats[p]["assigned"] is not None
                ]
                for n, p in enumerate(column_positions):
                    block.seats[p]["assigned"] = occupants[n] if n < len(occupants) else None

        self.refresh_grade(g)
        return shortages, warnings

    # ---------------- 不與特定人士同考場 ----------------
    @staticmethod
    def _parse_exam_code(code):
        """把「70101」這種 5 碼代號拆成 (年級索引, 班級索引, 名冊索引)。"""
        code = str(code).strip()
        if len(code) != 5 or not code.isdigit():
            return None
        grade_num, class_code, seat_no = int(code[0]), int(code[1:3]), int(code[3:5])
        grade_idx, class_idx = grade_num - 7, class_code - 1
        if not (0 <= grade_idx < GRADE_COUNT and 0 <= class_idx < CLASS_COUNT and 1 <= seat_no <= TOTAL):
            return None
        return (grade_idx, class_idx, seat_no - 1)

    def _resolve_avoid_conflicts(self, g):
        """骰完之後檢查「不與特定人士同考場」有沒有被違反；能跟配對教室裡的
        其他人互換座位化解的就直接換，換不了的回傳警告文字讓老師自己調整。"""
        classes = self.classes[g]
        intl_school_mode = self.intl_mode_var.get() == INTL_MODE_SCHOOL

        location = {}
        for room_c in range(CLASS_COUNT):
            for pos, seat in enumerate(classes[room_c].seats):
                a = seat["assigned"]
                if a is not None:
                    location[(a["g"], a["c"], a["idx"])] = (room_c, pos)

        def student_at(key):
            gi, ci, idx = key
            return self.classes[gi][ci].roster[idx]

        def has_conflict(key, room_c):
            """key 這個學生如果坐在 room_c，會不會跟自己 avoid_with 名單裡的人同教室，
            或是變成別人 avoid_with 名單裡不想見到的人。"""
            student = student_at(key)
            for code in student.get("avoid_with", []):
                target_key = self._parse_exam_code(code)
                if target_key and target_key != key and target_key[0] == g:
                    target_loc = location.get(target_key)
                    if target_loc and target_loc[0] == room_c:
                        return True
            my_code = f"{GRADE_NUMBERS[key[0]]}{key[1] + 1:02d}{classes[key[1]].roster[key[2]]['seatNo']:02d}"
            for other_key, (other_room, _pos) in location.items():
                if other_room != room_c or other_key == key:
                    continue
                if my_code in student_at(other_key).get("avoid_with", []):
                    return True
            return False

        warnings = []
        for room_c in range(CLASS_COUNT):
            block = classes[room_c]
            for pos in range(TOTAL):
                a = block.seats[pos]["assigned"]
                if a is None:
                    continue
                key = (a["g"], a["c"], a["idx"])
                if not has_conflict(key, room_c):
                    continue

                resolved = False
                cfg = self.room_configs[(g, room_c)]
                # 國際組學生(校內考模式)無條件只能坐在原班級教室最後面的位置，
                # 不能被換去配對教室，所以這裡直接當成跟 stay_home 一樣不能換。
                key_is_intl_home = intl_school_mode and student_at(key).get("is_international", False)
                partner_room = (
                    cfg["source_b"] if cfg["enabled"] and cfg["source_a"] == room_c and not key_is_intl_home
                    else None
                )
                if partner_room is not None:
                    partner_block = classes[partner_room]
                    candidates = [
                        p for p in range(TOTAL)
                        if partner_block.seats[p]["enabled"] and partner_block.seats[p]["assigned"] is not None
                    ]
                    random.shuffle(candidates)
                    for cand_pos in candidates:
                        cand_a = partner_block.seats[cand_pos]["assigned"]
                        cand_key = (cand_a["g"], cand_a["c"], cand_a["idx"])
                        if student_at(cand_key).get("stay_home", False):
                            continue
                        if intl_school_mode and student_at(cand_key).get("is_international", False):
                            continue
                        if not has_conflict(key, partner_room) and not has_conflict(cand_key, room_c):
                            block.seats[pos]["assigned"], partner_block.seats[cand_pos]["assigned"] = cand_a, a
                            location[key] = (partner_room, cand_pos)
                            location[cand_key] = (room_c, pos)
                            resolved = True
                            break

                if not resolved:
                    target_names = []
                    for code in student_at(key).get("avoid_with", []):
                        target_key = self._parse_exam_code(code)
                        if target_key and target_key in location and location[target_key][0] == room_c:
                            target_names.append(student_at(target_key)["name"])
                    if target_names:
                        warnings.append(
                            f"{self.grade_labels[g].get()}{CLASS_CHARS[room_c]}班教室：{student_at(key)['name']} "
                            f"跟不能同考場的 {'、'.join(target_names)} 仍在同一間教室，請手動調整。"
                        )
        return warnings


def _enable_dpi_awareness():
    """Windows 在螢幕縮放(例如 125%/150%)時，沒有宣告 DPI 感知的程式會被系統
    用「虛擬座標」整個縮放顯示，這會讓 Tkinter 回報的 winfo_rootx/width 等
    座標跟螢幕實際的物理像素對不起來。截圖功能(座位表截圖)就是用 winfo 座標
    去告訴 ImageGrab 要抓哪個範圍，對不起來就會抓到旁邊的工具列、或是抓不滿
    座位表——這就是之前「截到上方按鈕、座位區沒截完整」的原因。
    在建立視窗之前先宣告這個程式是 DPI 感知的，就能讓兩邊座標系統一致。"""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def main():
    _enable_dpi_awareness()
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
