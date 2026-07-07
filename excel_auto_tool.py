"""
Excel 自動化工具 v2.2 — 座標點擊 + 貼上 Excel + 下載等待
=================================================================
功能變更（v2.2）：
  - 移除自動重新命名功能
  - 加入滑鼠右鍵點擊類型
  - 執行完成後自動開啟下載目錄

依賴：pip install pyautogui pyperclip openpyxl pillow
打包：pyinstaller --onefile --noconsole --name "ExcelAutoTool" excel_auto_tool.py
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import time
import json
import os
import threading
import sys
from datetime import datetime

try:
    import pyautogui
except ImportError:
    pyautogui = None

try:
    import pyperclip
except ImportError:
    pyperclip = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

CONFIG_FILE = "excel_auto_config.json"

def get_app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def get_download_dir():
    d = os.path.join(get_app_dir(), "downloads")
    os.makedirs(d, exist_ok=True)
    return d

def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def save_config_to_file(data):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

def col_letter_to_num(letter: str) -> int:
    letter = letter.strip().upper()
    num = 0
    for ch in letter:
        num = num * 26 + (ord(ch) - ord("A") + 1)
    return num

def col_num_to_letter(num: int) -> str:
    result = ""
    while num > 0:
        num, rem = divmod(num - 1, 26)
        result = chr(rem + ord("A")) + result
    return result


# ═══════════════════════════════════════════════════════
#  Excel 讀取
# ═══════════════════════════════════════════════════════
class ExcelReader:
    @staticmethod
    def read_column(filepath, col_index, start_row, end_row=None):
        if openpyxl is None:
            raise ImportError("請安裝 openpyxl")
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.active
        max_row = ws.max_row or 1
        if end_row is None or end_row > max_row:
            end_row = max_row
        results = []
        for r in range(start_row, end_row + 1):
            v = ws.cell(row=r, column=col_index).value
            results.append((r, str(v).strip() if v is not None else ""))
        wb.close()
        return results

    @staticmethod
    def read_rows(filepath, col_indices, start_row, end_row=None):
        """讀取多個欄位，回傳 [(row_number, {col_index: cell_value}), ...]"""
        if openpyxl is None:
            raise ImportError("請安裝 openpyxl")
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.active
        max_row = ws.max_row or 1
        if end_row is None or end_row > max_row:
            end_row = max_row
        results = []
        for r in range(start_row, end_row + 1):
            row_data = {}
            for ci in col_indices:
                v = ws.cell(row=r, column=ci).value
                row_data[ci] = str(v).strip() if v is not None else ""
            results.append((r, row_data))
        wb.close()
        return results

    @staticmethod
    def preview_columns(filepath, col_indices, max_rows=20):
        if openpyxl is None:
            raise ImportError("請安裝 openpyxl")
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.active
        total = ws.max_row or 1
        headers = []
        for ci in col_indices:
            v = ws.cell(row=1, column=ci).value
            headers.append(str(v) if v is not None else f"({col_num_to_letter(ci)})")
        rows = []
        for r in range(2, min(total + 1, max_rows + 1)):
            row_data = {}
            for ci in col_indices:
                v = ws.cell(row=r, column=ci).value
                row_data[ci] = str(v).strip() if v is not None else ""
            rows.append((r, row_data))
        wb.close()
        return headers, rows, total


# ═══════════════════════════════════════════════════════
#  自動化邏輯（背景執行緒）
# ═══════════════════════════════════════════════════════
def run_automation(coord_list, excel_data, download_wait,
                   click_interval, log_func, stop_event, progress_callback=None):
    origin_x, origin_y = pyautogui.position()
    total_rows = len(excel_data)
    success_count = 0
    fail_count = 0

    for idx, (row_num, col_values) in enumerate(excel_data):
        if stop_event.is_set():
            log_func(f"已中止（第 {idx+1} 行前）")
            break

        log_func("-" * 50)
        log_func(f"第 {idx+1}/{total_rows} 行（Excel 第 {row_num} 行）")

        if progress_callback:
            progress_callback(idx + 1, total_rows)

        for ci, coord in enumerate(coord_list):
            if stop_event.is_set():
                log_func("執行中止")
                return

            x           = coord["x"]
            y           = coord["y"]
            ctype       = coord["click_type"]
            wait_before = coord.get("wait_before", 0.0)
            wait_after  = coord.get("wait_after", 0.0)
            key_before  = coord.get("key_before", "none")
            key_after   = coord.get("key_after", "none")
            paste_col   = coord.get("paste_col", "")
            label       = f"座標{ci+1} ({x},{y})"

            if wait_before > 0:
                log_func(f"   ⏳ {label} 點擊前等待 {wait_before}s")
                for _ in range(int(wait_before * 10)):
                    if stop_event.is_set():
                        return
                    time.sleep(0.1)

            if key_before and key_before != "none":
                _press_key(key_before, log_func, label, "點擊前")

            pyautogui.moveTo(x, y, duration=0.3)
            if ctype == "double+single":
                pyautogui.click()
                time.sleep(click_interval)
                pyautogui.click()
                time.sleep(click_interval)
                pyautogui.click()
                log_func(f"   ✅ {label} 雙擊＋單擊")
            elif ctype == "double":
                pyautogui.click()
                time.sleep(click_interval)
                pyautogui.click()
                log_func(f"   ✅ {label} 雙擊")
            elif ctype == "right":
                pyautogui.rightClick()
                log_func(f"   ✅ {label} 右鍵")
            elif ctype == "none":
                log_func(f"   ✅ {label} 無點擊（僅移動）")
            else:
                pyautogui.click()
                log_func(f"   ✅ {label} 單擊")

            if paste_col:
                try:
                    col_idx = int(paste_col)
                    cell_val = col_values.get(col_idx, "")
                except ValueError:
                    cell_val = ""
                if cell_val:
                    pyperclip.copy(cell_val)
                    time.sleep(0.15)
                    pyautogui.hotkey("ctrl", "v")
                    log_func(f"   📋 {label} 貼上（欄{col_num_to_letter(col_idx)}）：{cell_val[:30]}")
                    time.sleep(0.3)

            if key_after and key_after != "none":
                _press_key(key_after, log_func, label, "點擊後")

            if wait_after > 0:
                log_func(f"   ⏳ {label} 點擊後等待 {wait_after}s")
                for _ in range(int(wait_after * 10)):
                    if stop_event.is_set():
                        return
                    time.sleep(0.1)

        pyautogui.moveTo(origin_x, origin_y, duration=0.3)

        log_func("📥 等待下載完成...")
        dl = _wait_for_download(get_download_dir(), download_wait, log_func, stop_event)
        if dl:
            log_func(f"   ✅ 下載完成：{os.path.basename(dl)}")
            success_count += 1
        else:
            log_func("   ⚠️ 未偵測到下載活動")
            fail_count += 1
        time.sleep(0.3)

    # 自動開啟下載目錄
    if not stop_event.is_set():
        try:
            import subprocess
            dl = get_download_dir()
            subprocess.Popen(["explorer", dl])
            log_func(f"📂 已自動開啟下載目錄：{dl}")
        except Exception as e2:
            log_func(f"   ⚠️ 無法自動開啟：{e2}")

    log_func("")
    log_func(f"✅ 全部完成！成功 {success_count}/{total_rows} 行")
    if progress_callback:
        progress_callback(total_rows, total_rows)


def _press_key(key_name, log_func, label, timing):
    key_map = {"escape": "escape", "enter": "enter", "tab": "tab", "m": "m"}
    k = key_map.get(key_name, key_name)
    pyautogui.press(k)
    log_func(f"   🔘 {label} {timing} {key_name.upper()}")


def _wait_for_download(download_dir, max_wait, log_func, stop_event):
    os.makedirs(download_dir, exist_ok=True)
    start_time = time.time()

    # 第 1 階段：等待 .crdownload 出現
    crd_appeared = False
    for _ in range(min(max_wait, 10)):
        if stop_event.is_set():
            return None
        files = os.listdir(download_dir)
        crd_files = [f for f in files if f.endswith(".crdownload")]
        if crd_files:
            crd_appeared = True
            log_func(f"   📥 偵測到下載開始：{crd_files[0]}")
            break
        time.sleep(1)

    if not crd_appeared:
        existing = [
            f for f in os.listdir(download_dir)
            if f.endswith((".pdf", ".doc", ".docx")) and not f.endswith(".crdownload")
        ]
        if existing:
            fp = os.path.join(download_dir, max(existing,
                key=lambda f: os.path.getmtime(os.path.join(download_dir, f))))
            log_func(f"   ✅ 偵測到新檔案（無 .crdownload）：{os.path.basename(fp)}")
            return fp
        log_func("   ⚠️ 未偵測到下載活動")
        return None

    # 第 2 階段：等待 .crdownload 消失
    stable_count = 0
    for _ in range(max_wait):
        if stop_event.is_set():
            return None
        time.sleep(1)
        files = os.listdir(download_dir)
        crd_files = [f for f in files if f.endswith(".crdownload")]
        if not crd_files:
            stable_count += 1
            if stable_count >= 2:
                break
        else:
            stable_count = 0
        elapsed = int(time.time() - start_time)
        if elapsed % 5 == 0 and elapsed > 0:
            log_func(f"   ⏳ 等待下載完成...（{elapsed}s）")

    # 第 3 階段：找出剛下載完成的新檔案
    all_files = []
    for f in os.listdir(download_dir):
        fp = os.path.join(download_dir, f)
        if os.path.isfile(fp) and not f.endswith(".crdownload"):
            mtime = os.path.getmtime(fp)
            if mtime >= start_time - 2:
                all_files.append((f, mtime))

    if not all_files:
        log_func("   ⚠️ 下載完成但未找到新檔案")
        return None

    newest_file, _ = max(all_files, key=lambda x: x[1])
    fp = os.path.join(download_dir, newest_file)
    log_func(f"   🆕 偵測到新檔案：{newest_file}")
    return fp


# ═══════════════════════════════════════════════════════
#  CoordRow — 座標設定列（可捲動）
# ═══════════════════════════════════════════════════════
class CoordRow:
    CLICK_TYPES  = ["雙擊＋單擊", "雙擊", "單擊", "右鍵", "無"]
    CLICK_KEYS   = ["double+single", "double", "single", "right", "none"]
    KEY_OPTIONS  = ["none", "escape", "enter", "tab", "m"]
    KEY_LABELS   = ["無", "ESC", "Enter", "Tab", "M"]

    def __init__(self, parent_frame, index, config_data=None,
                 on_delete=None, log_func=None):
        self.parent_frame = parent_frame
        self.index        = index
        self.on_delete    = on_delete
        self.log_func     = log_func
        c = config_data or {}

        self.frame = ttk.LabelFrame(parent_frame,
            text=f"  座標 {index + 1}  ", padding=8)
        self.frame.pack(fill="x", pady=4, padx=6)

        # 第一行：X/Y + 點擊類型 + 取得位置 + 刪除
        row1 = ttk.Frame(self.frame)
        row1.pack(fill="x", pady=2)

        ttk.Label(row1, text="X:").pack(side="left")
        self.x_var = tk.StringVar(value=str(c.get("x", 100)))
        ttk.Entry(row1, textvariable=self.x_var, width=8).pack(side="left", padx=3)

        ttk.Label(row1, text="Y:").pack(side="left")
        self.y_var = tk.StringVar(value=str(c.get("y", 100)))
        ttk.Entry(row1, textvariable=self.y_var, width=8).pack(side="left", padx=3)

        ttk.Label(row1, text="  點擊類型:").pack(side="left")
        saved = c.get("click_type", "double")
        display = self.CLICK_TYPES[self.CLICK_KEYS.index(saved)] \
                  if saved in self.CLICK_KEYS else "雙擊"
        self.click_var = tk.StringVar(value=display)
        ttk.Combobox(row1, textvariable=self.click_var,
                     values=self.CLICK_TYPES, width=14,
                     state="readonly").pack(side="left", padx=5)

        self.cd_btn = ttk.Button(row1, text="取得位置（3s）",
                                 command=self.get_pos)
        self.cd_btn.pack(side="left", padx=8)
        self.cd_label = ttk.Label(row1, text="", foreground="blue", width=18)
        self.cd_label.pack(side="left")

        ttk.Button(row1, text="刪除",
                   command=self._delete).pack(side="right", padx=5)

        # 第二行：點擊前後等待
        row2 = ttk.Frame(self.frame)
        row2.pack(fill="x", pady=2)

        ttk.Label(row2, text="點擊前等待(s):").pack(side="left")
        self.wait_before_var = tk.StringVar(value=str(c.get("wait_before", 0)))
        ttk.Entry(row2, textvariable=self.wait_before_var, width=7).pack(side="left", padx=4)

        ttk.Label(row2, text="  點擊後等待(s):").pack(side="left")
        self.wait_after_var = tk.StringVar(value=str(c.get("wait_after", 0)))
        ttk.Entry(row2, textvariable=self.wait_after_var, width=7).pack(side="left", padx=4)

        ttk.Label(row2, text="  （0=不等待）", foreground="gray").pack(side="left")

        # 第三行：點擊前後按鍵
        row3 = ttk.Frame(self.frame)
        row3.pack(fill="x", pady=2)

        ttk.Label(row3, text="點擊前按鍵:").pack(side="left")
        saved_kb = c.get("key_before", "none")
        kb_display = self.KEY_LABELS[self.KEY_OPTIONS.index(saved_kb)] \
                     if saved_kb in self.KEY_OPTIONS else "無"
        self.key_before_var = tk.StringVar(value=kb_display)
        ttk.Combobox(row3, textvariable=self.key_before_var,
                     values=self.KEY_LABELS, width=8,
                     state="readonly").pack(side="left", padx=5)

        ttk.Label(row3, text="  點擊後按鍵:").pack(side="left")
        saved_ka = c.get("key_after", "none")
        ka_display = self.KEY_LABELS[self.KEY_OPTIONS.index(saved_ka)] \
                     if saved_ka in self.KEY_OPTIONS else "無"
        self.key_after_var = tk.StringVar(value=ka_display)
        ttk.Combobox(row3, textvariable=self.key_after_var,
                     values=self.KEY_LABELS, width=8,
                     state="readonly").pack(side="left", padx=5)

        ttk.Label(row3, text="  (ESC/Enter/Tab/M)", foreground="gray").pack(side="left")

        # 第四行：貼上 Excel 欄位
        row4 = ttk.Frame(self.frame)
        row4.pack(fill="x", pady=2)

        ttk.Label(row4, text="貼上 Excel 欄位:").pack(side="left")
        col_options = ["無"] + [col_num_to_letter(i) for i in range(1, 703)]  # A ~ ZZ
        pc_val = "無"
        if c.get("paste_col") and str(c["paste_col"]).isdigit():
            pc_val = col_num_to_letter(int(c["paste_col"]))
        self.paste_col_var = tk.StringVar(value=pc_val)
        ttk.Combobox(row4, textvariable=self.paste_col_var,
                     values=col_options, width=8,
                     state="readonly").pack(side="left", padx=5)
        ttk.Label(row4, text="（選擇要從 Excel 哪一欄貼上內容，選「無」則不貼上）",
                  foreground="gray").pack(side="left", padx=3)

    def update_label(self):
        self.frame.config(text=f"  座標 {self.index + 1}  ")

    def _delete(self):
        if self.on_delete:
            self.on_delete(self)

    def get_pos(self):
        self.cd_btn.config(state="disabled")
        def countdown():
            for i in range(3, 0, -1):
                self.cd_label.config(text=f"{i} 秒後記錄位置...")
                time.sleep(1)
            pos = pyautogui.position()
            self.x_var.set(str(pos.x))
            self.y_var.set(str(pos.y))
            self.cd_label.config(text=f"({pos.x}, {pos.y})")
            self.cd_btn.config(state="normal")
        threading.Thread(target=countdown, daemon=True).start()

    def get_data(self):
        x = int(self.x_var.get())
        y = int(self.y_var.get())
        click_display = self.click_var.get()
        click_key = self.CLICK_KEYS[self.CLICK_TYPES.index(click_display)]
        kb_display = self.key_before_var.get()
        kb_key = self.KEY_OPTIONS[self.KEY_LABELS.index(kb_display)]
        ka_display = self.key_after_var.get()
        ka_key = self.KEY_OPTIONS[self.KEY_LABELS.index(ka_display)]
        paste_col = ""
        pc = self.paste_col_var.get()
        if pc != "無":
            paste_col = str(col_letter_to_num(pc))
        return {
            "x": x, "y": y,
            "click_type": click_key,
            "wait_before": float(self.wait_before_var.get()),
            "wait_after":  float(self.wait_after_var.get()),
            "key_before": kb_key,
            "key_after":  ka_key,
            "paste_col":  paste_col,
        }


# ═══════════════════════════════════════════════════════
#  App — 主介面
# ═══════════════════════════════════════════════════════
class App:
    def __init__(self, root):
        self.root = root
        root.title("Excel 自動化工具 v2.2")
        root.geometry("950x800")
        root.resizable(True, True)
        root.configure(bg="#f0f0f0")

        self.stop_event = threading.Event()
        self.coord_rows = []
        config = load_config()

        # 區塊 0：Excel 選擇 + 預覽
        f0 = ttk.LabelFrame(root, text="Excel 檔案", padding=8)
        f0.pack(fill="x", padx=18, pady=5)

        ttk.Label(f0, text="檔案路徑：").pack(side="left")
        self.excel_path_var = tk.StringVar(value=config.get("excel_path", ""))
        ttk.Entry(f0, textvariable=self.excel_path_var, width=40).pack(side="left", padx=5)
        ttk.Button(f0, text="選擇 Excel",
                   command=self._browse_excel).pack(side="left", padx=5)
        ttk.Button(f0, text="預覽 Excel",
                   command=self._preview_excel).pack(side="left", padx=5)

        pf = ttk.Frame(f0)
        pf.pack(fill="x", pady=4)
        ttk.Label(pf, text="搜尋欄（Excel 欄位）：").pack(side="left")
        self.search_col_var = tk.StringVar(value=config.get("search_col", "Z"))
        ttk.Combobox(pf, textvariable=self.search_col_var,
                     values=[col_num_to_letter(i) for i in range(1, 703)],
                     width=6, state="readonly").pack(side="left", padx=4)
        ttk.Label(pf, text="  預覽顯示欄位：Z / A / E（固定）",
                  foreground="gray").pack(side="left", padx=8)

        # 區塊 1：執行範圍 + 參數
        f1 = ttk.LabelFrame(root, text="執行設定", padding=8)
        f1.pack(fill="x", padx=18, pady=5)

        rf = ttk.Frame(f1)
        rf.pack(fill="x", pady=2)
        ttk.Label(rf, text="起始行（含）：").pack(side="left")
        self.row_start_var = tk.StringVar(value=config.get("row_start", "2"))
        ttk.Entry(rf, textvariable=self.row_start_var, width=8).pack(side="left", padx=4)
        ttk.Label(rf, text="  結束行（含，留空=全部）：").pack(side="left")
        self.row_end_var = tk.StringVar(value=config.get("row_end", ""))
        ttk.Entry(rf, textvariable=self.row_end_var, width=8).pack(side="left", padx=4)

        af = ttk.Frame(f1)
        af.pack(fill="x", pady=2)
        ttk.Label(af, text="點擊間隔(s)：").pack(side="left")
        self.click_interval = tk.StringVar(value=config.get("click_interval", "0.3"))
        ttk.Entry(af, textvariable=self.click_interval, width=8).pack(side="left", padx=4)
        ttk.Label(af, text="  下載等待最長(s)：").pack(side="left")
        self.download_wait = tk.StringVar(value=config.get("download_wait", "60"))
        ttk.Entry(af, textvariable=self.download_wait, width=8).pack(side="left", padx=4)

        # 區塊 2：座標列表（可捲動）
        f2 = ttk.LabelFrame(root, text="座標設定（可新增多組）", padding=8)
        f2.pack(fill="both", expand=True, padx=18, pady=5)

        self.coord_canvas = tk.Canvas(f2, height=200)
        coord_scroll = ttk.Scrollbar(f2, orient="vertical", command=self.coord_canvas.yview)
        self.coord_canvas.configure(yscrollcommand=coord_scroll.set)
        coord_scroll.pack(side="right", fill="y")
        self.coord_canvas.pack(side="left", fill="both", expand=True)

        self.coord_inner = ttk.Frame(self.coord_canvas)
        self.coord_win = self.coord_canvas.create_window((0, 0), window=self.coord_inner, anchor="nw")
        self.coord_inner.bind("<Configure>", lambda e: self.coord_canvas.configure(scrollregion=self.coord_canvas.bbox("all")))
        self.coord_canvas.bind("<Configure>", lambda e: self.coord_canvas.itemconfig(self.coord_win, width=e.width))

        ttk.Button(f2, text="新增座標",
                   command=self._add_coord).pack(pady=4)

        # 載入已儲存的座標
        for i, cd in enumerate(config.get("coords", [])):
            self._add_coord(data=cd)

        # 區塊 3：進度條
        prog_frame = ttk.Frame(root)
        prog_frame.pack(fill="x", padx=18, pady=3)
        self.progress_var = tk.IntVar(value=0)
        self.progress_bar = ttk.Progressbar(prog_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill="x")
        self.progress_label = ttk.Label(prog_frame, text="準備就緒")
        self.progress_label.pack()

        # 區塊 4：按鈕列
        btn_frame = ttk.Frame(root)
        btn_frame.pack(fill="x", padx=18, pady=6)
        ttk.Button(btn_frame, text="儲存設定",
                   command=self._save_config).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="開始執行",
                   command=self._start).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="停止",
                   command=self._stop).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="開啟下載目錄",
                   command=self._open_download_dir).pack(side="left", padx=5)

        # 區塊 5：日誌
        f5 = ttk.LabelFrame(root, text="執行日誌", padding=8)
        f5.pack(fill="both", expand=True, padx=18, pady=5)

        self.log_box = tk.Text(f5, height=10, state="disabled", wrap="word")
        log_scroll = ttk.Scrollbar(f5, command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=log_scroll.set)
        log_scroll.pack(side="right", fill="y")
        self.log_box.pack(side="left", fill="both", expand=True)


    # ── 日誌 ─────────────────────────────────────
    def log(self, msg):
        def _write():
            self.log_box.config(state="normal")
            ts = datetime.now().strftime("%H:%M:%S")
            self.log_box.insert(tk.END, f"[{ts}] {msg}\n")
            self.log_box.see(tk.END)
            self.log_box.config(state="disabled")
        self.root.after(0, _write)

    # ── 設定儲存 / 讀取 ─────────────────────────
    def _save_config(self):
        coords_data = [r.get_data() for r in self.coord_rows]
        data = {
            "excel_path":      self.excel_path_var.get().strip(),
            "row_start":       self.row_start_var.get().strip(),
            "row_end":         self.row_end_var.get().strip(),
            "search_col":      self.search_col_var.get().strip(),
            "click_interval":  self.click_interval.get(),
            "download_wait":   self.download_wait.get(),
            "coords":          coords_data,
        }
        save_config_to_file(data)
        messagebox.showinfo("儲存成功", f"設定已儲存至 {CONFIG_FILE}")
        self.log("設定已儲存")

    def _browse_excel(self):
        path = filedialog.askopenfilename(
            title="選擇 Excel 檔案",
            filetypes=[("Excel 檔案", "*.xlsx *.xls *.xlsm"), ("所有檔案", "*.*")]
        )
        if path:
            self.excel_path_var.set(path)
            self.log(f"已選擇：{path}")

    def _preview_excel(self):
        path = self.excel_path_var.get().strip()
        if not path:
            messagebox.showwarning("提示", "請先選擇 Excel 檔案")
            return
        if not os.path.exists(path):
            messagebox.showerror("錯誤", f"檔案不存在：{path}")
            return
        try:
            search_col = col_letter_to_num(self.search_col_var.get().strip() or "Z")
            preview_cols = [search_col, 1, 5]
            headers, rows, total = ExcelReader.preview_columns(path, preview_cols, max_rows=15)
        except Exception as e:
            messagebox.showerror("讀取錯誤", f"無法讀取 Excel：{e}")
            return
        self.log("-" * 50)
        self.log(f"Excel 預覽（共 {total} 行，顯示前 {len(rows)} 行資料）")
        self.log(f"   欄位：{' | '.join(headers)}")
        for rn, rv in rows:
            vals = " | ".join(rv.get(ci, "") for ci in preview_cols)
            self.log(f"   第{rn:>3}行：{vals}")
        self.log("-" * 50)

    # ── 座標管理 ───────────────────────────────
    def _add_coord(self, data=None):
        idx = len(self.coord_rows)
        row = CoordRow(self.coord_inner, idx,
                       config_data=data,
                       on_delete=self._on_coord_deleted,
                       log_func=self.log)
        self.coord_rows.append(row)

    def _on_coord_deleted(self, row_obj):
        row_obj.frame.destroy()
        self.coord_rows.remove(row_obj)
        for i, r in enumerate(self.coord_rows):
            r.index = i
            r.update_label()
        self.log(f"已刪除座標，剩餘 {len(self.coord_rows)} 組")

    # ── 開始 / 停止 ────────────────────────────
    def _start(self):
        excel_path = self.excel_path_var.get().strip()
        if not excel_path:
            messagebox.showerror("錯誤", "請先選擇 Excel 檔案")
            return
        if not os.path.exists(excel_path):
            messagebox.showerror("錯誤", f"Excel 檔案不存在：{excel_path}")
            return
        if openpyxl is None:
            messagebox.showerror("錯誤", "請安裝 openpyxl：pip install openpyxl")
            return

        try:
            click_interval = float(self.click_interval.get())
            download_wait  = int(self.download_wait.get())
            row_start      = int(self.row_start_var.get())
            row_end_str    = self.row_end_var.get().strip()
            row_end        = int(row_end_str) if row_end_str else None
            search_col     = col_letter_to_num(self.search_col_var.get().strip() or "Z")
        except ValueError as e:
            messagebox.showerror("輸入錯誤", f"數值格式錯誤：{e}")
            return

        coords = []
        for r in self.coord_rows:
            try:
                coords.append(r.get_data())
            except ValueError:
                messagebox.showerror("輸入錯誤",
                    f"座標 {r.index+1} 的數值格式錯誤，請檢查 X/Y 及等待時間")
                return

        if not coords:
            messagebox.showwarning("提示", "請先新增至少一組座標")
            return

        self.log(f"讀取 Excel：{os.path.basename(excel_path)}")
        try:
            all_col_indices = {search_col}
            for c in coords:
                if c.get("paste_col"):
                    all_col_indices.add(int(c["paste_col"]))
            excel_data = ExcelReader.read_rows(excel_path, list(all_col_indices), row_start, row_end)
        except Exception as e:
            self.log(f"讀取 Excel 失敗：{e}")
            return

        if not excel_data:
            self.log("Excel 中沒有可讀取的資料")
            return

        total = len(excel_data)
        self.log(f"共 {total} 行待處理（第 {row_start} ~ {excel_data[-1][0]} 行）")

        self.stop_event.clear()
        self.progress_var.set(0)
        self.progress_label.config(text="執行中...")
        self.log("開始執行...")
        self.log("")

        def progress_cb(cur, tot):
            if tot > 0:
                pct = int(cur / tot * 100)
                self.root.after(0, lambda: self.progress_var.set(pct))
                self.root.after(0, lambda: self.progress_label.config(text=f"{cur}/{tot}"))

        def done():
            self.root.after(0, lambda: self.progress_label.config(text="完成"))

        def wrapper():
            run_automation(coords, excel_data, download_wait,
                           click_interval, self.log, self.stop_event, progress_cb)
            done()

        threading.Thread(target=wrapper, daemon=True).start()

    def _stop(self):
        self.stop_event.set()
        self.log("停止指令已發送，請等待當前操作完成...")
        self.progress_label.config(text="已停止")

    def _open_download_dir(self):
        dl = get_download_dir()
        os.startfile(dl)
        self.log(f"開啟下載目錄：{dl}")


# ═══════════════════════════════════════════════════════
#  程式入口
# ═══════════════════════════════════════════════════════
if __name__ == "__main__":
    missing_required = []
    if pyautogui is None:
        missing_required.append("pyautogui")
    if pyperclip is None:
        missing_required.append("pyperclip")

    if missing_required:
        root_check = tk.Tk()
        root_check.withdraw()
        msg = "缺少必要模組，無法執行座標自動化：\n\n"
        msg += "\n".join(f"  pip install {m}" for m in missing_required)
        msg += "\n\n請先安裝後再執行，或重新使用 build_exe.bat 打包 .exe。"
        messagebox.showerror("缺少必要模組", msg)
        sys.exit(1)

    if openpyxl is None:
        root_check = tk.Tk()
        root_check.withdraw()
        msg = "缺少 openpyxl 模組。\n\n請執行：pip install openpyxl\n\n"
        msg += "若您正在使用 .exe，請重新使用 build_exe.bat 打包。"
        messagebox.showerror("缺少 openpyxl", msg)
        sys.exit(1)

    root = tk.Tk()
    app = App(root)
    root.mainloop()
