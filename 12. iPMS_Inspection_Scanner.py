
# -*- coding: utf-8 -*-
# =====================================================================
# 프로그램명 : i-PMS 검사실적 스캐너 (현장 입력용)
# 주요기능 : 바코드 스캔을 통한 검사실적 자동 DB 저장, 마스터 엑셀 연동, 도면 검색 등
# =====================================================================

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import tkinter.font as tkfont
import sqlite3
from datetime import datetime
import time
import os
import sys
import shutil
import pandas as pd
import unicodedata
import re
import threading
import keyboard
import pickle
import win32com.client as win32
import pythoncom
import json
from tkinter import filedialog
import uuid
import socket

# =====================================================================
# 1. [환경 설정] 데이터베이스 및 파일 경로 설정 블록
# =====================================================================
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ---------------------------------------------------------------------
# [DB 경로 설정 저장] config.json에 DB 경로 저장해서 재빌드 없이 변경
#  - exe 실행 시: exe와 같은 폴더에 ipms_scanner_config.json 생성/사용
#  - py 실행 시: .py 파일과 같은 폴더에 생성/사용
# ---------------------------------------------------------------------
APP_CONFIG_PATH = os.path.join(BASE_DIR, "ipms_scanner_config.json")

def load_app_config():
    try:
        if os.path.exists(APP_CONFIG_PATH):
            with open(APP_CONFIG_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {}

def save_app_config(cfg: dict):
    try:
        with open(APP_CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False

def get_default_db_path():
    r"""
    기본 DB 경로(기존 로직 유지):
      1) \\Daintech\i-PMS\01. DATABASE (★실적데이터)
      2) Z:\01. DATABASE (★실적데이터)
      3) BASE_DIR
    """
    db_folder = r"\\Daintech\i-PMS\01. DATABASE (★실적데이터)"
    if not os.path.exists(db_folder):
        db_folder = r"Z:\01. DATABASE (★실적데이터)"
    if not os.path.exists(db_folder):
        db_folder = BASE_DIR

    db_name = "Inspector_data_final_v01.db"
    return os.path.join(db_folder, db_name)

def resolve_db_path():
    """config에 저장된 db_path가 있으면 우선 사용, 없거나 없으면 기본 DB 사용"""
    cfg = load_app_config()
    p = (cfg.get("db_path") or "").strip()
    if p and os.path.exists(p):
        return p
    return get_default_db_path()

# ✅ 최종 DB 경로 (여기서 결정됨)
DB_PATH = resolve_db_path()

# ---------------------------------------------------------------------
# 나머지 경로(기존 그대로)
# ---------------------------------------------------------------------
MASTER_EXCEL_PATH = r"\\Daintech\i-PMS\00. MASTER_DATA (★기준정보)\01. Lot 정보 Master(★★).xlsx"
DRAWING_DIR = r"\\Daintech\i-PMS\02. DRAWING(도면)"

FILE_VENDOR = os.path.join(BASE_DIR, "vendor_list.txt")
FILE_DEFECT = os.path.join(BASE_DIR, "defect_list.txt")
FILE_INSPECTOR = os.path.join(BASE_DIR, "inspector_list.txt")

# =====================================================================
# 2. [DB 초기화] 검사 테이블(inspection_log) 생성 및 컬럼 추가
# =====================================================================
def init_db():
    try:
        # 대기 시간 0.2초 단축
        conn = sqlite3.connect(DB_PATH, timeout=0.2)
        conn.text_factory = str
        cursor = conn.cursor()

        cursor.execute("""
            CREATE TABLE IF NOT EXISTS inspection_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                inspect_type TEXT,
                inspect_date TEXT,
                vendor TEXT,
                prod_no TEXT,
                seq_no TEXT,
                receive_qty INTEGER,
                ng_total_qty INTEGER,
                ng_appearance INTEGER,
                ng_dimension INTEGER,
                ng_welding INTEGER,
                ng_missing INTEGER,
                ng_etc INTEGER,
                inspector TEXT,
                remarks TEXT,
                timestamp TEXT
            )
        """)

        columns_to_add = [
            ("customer", "TEXT"), ("dwg_no", "TEXT"), ("item_name", "TEXT"),
            ("manager", "TEXT"), ("prod_date", "TEXT"), ("rev", "TEXT"), ("due_date", "TEXT"),
            ("client_id", "TEXT"), ("client_txid", "TEXT"),
        ]

        for col_name, col_type in columns_to_add:
            try:
                cursor.execute(f"ALTER TABLE inspection_log ADD COLUMN {col_name} {col_type}")
            except Exception:
                pass

        try:
            cursor.execute("CREATE UNIQUE INDEX IF NOT EXISTS ux_inspection_txid ON inspection_log(client_txid)")
        except Exception:
            pass

        try:
            conn.commit()
        except Exception:
            pass

    except Exception as e:
        # DB가 잠겨서 실패해도 화면 멈춤 없이 쿨하게 넘어감
        print(f"DB 초기화 패스 (현재 잠김 상태): {e}")
    finally:
        # 에러를 발생시키지 않는 안전한 연결 닫기 (오류의 핵심 원인 제거)
        try:
            if 'conn' in locals() and conn:
                conn.close()
        except Exception:
            pass

def apply_global_korean_font(root):
    try: families = set(tkfont.families(root))
    except: families = set(tkfont.families())
    font_family = "Malgun Gothic" if "Malgun Gothic" in families else "굴림"
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        try: tkfont.nametofont(name).configure(family=font_family, size=10)
        except: pass

class NumericKeypad(tk.Toplevel):
    """Entry 더블탭 시 띄우는 숫자 키패드 (0~9, 백스페이스, 클리어, Enter)"""
    def __init__(self, master, target_entry: tk.Entry, on_enter=None, title="숫자 키패드"):
        super().__init__(master)
        self.target_entry = target_entry
        self.on_enter = on_enter

        self.title(title)
        self.resizable(False, False)
        self.attributes("-topmost", True)

        # 팝업 위치: 대상 Entry 근처
        try:
            x = target_entry.winfo_rootx() + 20
            y = target_entry.winfo_rooty() + target_entry.winfo_height() + 10
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

        self.transient(master)
        self.grab_set()

        self._build_ui()

        self.bind("<Escape>", lambda e: self.close())
        self.bind("<Return>", lambda e: self.enter())
        self.protocol("WM_DELETE_WINDOW", self.close)

    def _build_ui(self):
        frame = tk.Frame(self, padx=10, pady=10)
        frame.pack()

        btn_cfg = dict(width=5, height=2, font=("Malgun Gothic", 16, "bold"))

        keys = [
            ["7", "8", "9"],
            ["4", "5", "6"],
            ["1", "2", "3"],
            ["0", "⌫", "C"],
        ]

        for r, row in enumerate(keys):
            for c, k in enumerate(row):
                if k.isdigit():
                    b = tk.Button(frame, text=k, command=lambda v=k: self.insert(v), **btn_cfg)
                elif k == "⌫":
                    b = tk.Button(frame, text=k, command=self.backspace, **btn_cfg)
                else:  # "C"
                    b = tk.Button(frame, text=k, command=self.clear, **btn_cfg)
                b.grid(row=r, column=c, padx=6, pady=6, sticky="nsew")

        enter_btn = tk.Button(
            frame, text="Enter", font=("Malgun Gothic", 16, "bold"),
            width=18, height=2, command=self.enter
        )
        enter_btn.grid(row=4, column=0, columnspan=3, padx=6, pady=(10, 0), sticky="nsew")

    def insert(self, value: str):
        self.target_entry.focus_set()
        self.target_entry.insert(tk.END, value)

    def backspace(self):
        self.target_entry.focus_set()
        cur = self.target_entry.get()
        if cur:
            self.target_entry.delete(len(cur) - 1, tk.END)

    def clear(self):
        self.target_entry.focus_set()
        self.target_entry.delete(0, tk.END)

    def enter(self):
        master = self.master  # root 참조 보관

        # ✅ 먼저 닫아서(grab_release 포함) 포커스/이벤트 막힘 제거
        self.close()

        # ✅ 닫힌 다음에 엔트리 Return 처리 실행
        def _fire():
            try:
                self.target_entry.focus_force()
            except Exception:
                pass

            if callable(self.on_enter):
                self.on_enter()
            else:
                try:
                    self.target_entry.event_generate("<Return>")
                except Exception:
                    pass

        master.after(10, _fire)

    def close(self):
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.target_entry.focus_force()
        except Exception:
            pass
        self.destroy()

# =====================================================================
# 3. [메인 클래스] 검사실적 스캐너 화면 및 비즈니스 로직
# =====================================================================
class InspectionScannerApp:
    def __init__(self, root):
        # =============================================================
        # 1단계: UI와 직접 관련된 모든 변수를 먼저 초기화합니다.
        # =============================================================
        self.root = root
        apply_global_korean_font(self.root)
        self.root.title("i-PMS 검사실적 입력 스캐너")
        self.root.state('zoomed')
        self.root.configure(bg="#f0f0f0")
        
        self.current_vendor = tk.StringVar(value="")
        self.current_inspect_type = tk.StringVar(value="")
        self.current_inspector = tk.StringVar(value="")
        self.current_prod_no = tk.StringVar(value="")
        self.current_receive_qty = tk.IntVar(value=0)
        self.current_prod_no_display = tk.StringVar(value="")
        self.current_prod_no.trace_add("write", lambda *_: self.update_prod_no_display())
        self.current_qty = tk.IntVar(value=0)
        self.current_customer = tk.StringVar(value="")
        self.current_dwg_no = tk.StringVar(value="")
        self.current_item_name = tk.StringVar(value="")
        self.current_manager = tk.StringVar(value="")
        self.current_prod_date = tk.StringVar(value="")
        self.current_rev = tk.StringVar(value="")
        self.current_due_date = tk.StringVar(value="")
        self.ng_appearance = tk.IntVar(value=0)
        self.ng_dimension = tk.IntVar(value=0)
        self.ng_welding = tk.IntVar(value=0)
        self.ng_missing = tk.IntVar(value=0)
        self.ng_etc = tk.IntVar(value=0)
        self.status_var = tk.StringVar(value="UI 준비 완료") # 시작 메시지 변경
        self.active_lot = tk.StringVar(value="")
        self.ng_by_lot = {}
        self.lot_order = []
        self.active_lot_idx = -1
        self.master_df = None
        self.scan_map = {}
        self.vendors = self.load_txt_list(FILE_VENDOR, ["사내", "상일정밀", "에이스정밀"])
        self.defects = self.load_txt_list(FILE_DEFECT, ["외관", "치수", "용접", "누락", "기타"])
        self.inspectors = self.load_txt_list(FILE_INSPECTOR, ["장정윤", "김정민", "정지선"])
        self.client_id = f"{socket.gethostname()}-{uuid.getnode()}"
        self.current_log_data = []
        self.active_filters = {}
        self.page_size = 200
        self.page_offset = 0
        self.total_rows = 0
        self.page_info_var = tk.StringVar(value="")

        # =============================================================
        # 2단계: ★★★ 핵심 ★★★
        # UI를 먼저 그리고, 시간이 많이 걸리는 작업은 모두 백그라운드로 넘깁니다.
        # =============================================================
        # (1) UI를 먼저 즉시 그립니다. 이 과정은 DB에 접근하지 않아 절대 멈추지 않습니다.
        self.setup_ui()
        self.entry_scan.focus_force()

        # (2) 시간이 걸리는 모든 초기화 작업을 백그라운드에서 실행하도록 예약합니다.
        threading.Thread(target=self._initial_load_in_background, daemon=True).start()

        # (3) 나머지 백그라운드 작업(키보드 훅, 대기열)을 시작합니다.
        self.barcode_buffer = []
        self.last_key_time = time.time()
        threading.Thread(target=self._global_scanner_hook, daemon=True).start()
        threading.Thread(target=self._queue_worker, daemon=True).start()

        # =========================
        # [페이징 설정]
        # =========================
        self.page_size = 200          # 한 페이지에 보여줄 건수
        self.page_offset = 0          # SQL OFFSET
        self.total_rows = 0           # (필터 포함) 전체 건수
        self.load_mode = "page"       # "page"=이전/다음, "more"=더보기(append)

        # 현재 화면에 표시된 row 범위 라벨(옵션)
        self.page_info_var = tk.StringVar(value="")

        threading.Thread(target=self._queue_worker, daemon=True).start()

    def _initial_load_in_background(self):
        """프로그램 시작 시 DB, 엑셀 등 시간이 걸리는 작업을 백그라운드에서 처리"""
        try:
            # 1. DB 테이블 구조 확인 및 생성
            self.root.after(0, lambda: self.set_status("DB 초기화 중...", level="info"))
            init_db()

            # 2. 마스터 엑셀 로딩 (쿼리 새로고침 포함)
            self.root.after(0, lambda: self.set_status("마스터 엑셀 로딩 중...", level="info"))
            self.load_master_excel()
            self.build_scan_map()

            # 3. 모든 준비가 끝나면, 메인 UI 스레드에게 로그 목록을 그려달라고 요청
            self.root.after(0, lambda: self.set_status("데이터 조회 중...", level="info"))
            self.root.after(0, self.update_log_view)
            
            # 4. 최종적으로 상태를 '준비'로 변경
            self.root.after(1000, lambda: self.set_status("준비", level="info"))

        except Exception as e:
            error_msg = f"초기 로딩 실패: {type(e).__name__} - {e}"
            print(error_msg)
            # 메인 스레드에서 안전하게 UI 업데이트
            self.root.after(0, lambda: self.set_status(error_msg, level="error"))
            self.root.after(0, lambda: messagebox.showerror("초기화 오류", error_msg))

    def redirect_to_scan(self, event):
        """프로그램 내 다른 곳이 클릭되어 있어도 스캔 시 바코드 칸으로 자동 입력시키는 함수"""
        
        # 1. 특이사항(비고) 팝업 등 다른 '글자 입력칸'을 쓰고 있을 때는 방해하지 않음
        focus_widget = self.root.focus_get()
        if isinstance(focus_widget, (tk.Entry, tk.Text)):
            return

        # 2. 엔터, 탭, 방향키 등 기능키가 눌렸을 때는 무시 (오작동 방지)
        if event.keysym in ("Return", "Tab", "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R", "Up", "Down", "Left", "Right", "Escape"):
            return

        # 3. 바코드 입력칸으로 포커스 강제 이동
        self.entry_scan.focus_force()
        
        # 4. 스캔된 첫 글자를 바코드 칸에 집어넣기
        if event.char and event.char.isprintable():
            self.entry_scan.insert(tk.END, event.char)
            return "break" # 다른 곳에 중복으로 글자가 써지는 것을 차단

    def get_eng_keystrokes(self, text):
        CHO = ["r", "R", "s", "e", "E", "f", "a", "q", "Q", "t", "T", "d", "w", "W", "c", "z", "x", "v", "g"]
        JUNG = ["k", "o", "i", "O", "j", "p", "u", "P", "h", "hk", "ho", "hl", "y", "n", "nj", "np", "nl", "b", "m", "ml", "l"]
        JONG = ["", "r", "R", "rt", "s", "sw", "sg", "e", "f", "fr", "fa", "fq", "ft", "fx", "fv", "fg", "a", "q", "qt", "t", "T", "d", "w", "c", "z", "x", "v", "g"]
        result = ""
        for ch in text:
            if 0xAC00 <= ord(ch) <= 0xD7A3:
                code = ord(ch) - 0xAC00
                cho_idx = code // (21 * 28)
                jung_idx = (code % (21 * 28)) // 28
                jong_idx = code % 28
                result += CHO[cho_idx] + JUNG[jung_idx] + JONG[jong_idx]
            else:
                result += ch
        return result.lower()

    def load_txt_list(self, filepath, default_list):
        if not os.path.exists(filepath): return default_list.copy()
        encodings = ['utf-8', 'cp949', 'euc-kr']
        for enc in encodings:
            try:
                with open(filepath, 'r', encoding=enc) as f:
                    return [line.strip() for line in f if line.strip()]
            except UnicodeDecodeError: continue
        return default_list.copy()

    def build_scan_map(self):
        self.scan_map.clear()
        for idx, v in enumerate(self.vendors):
            self.scan_map[self.get_eng_keystrokes(f"VEN|{idx}")] = {"type": "vendor", "value": v}
        for idx, d in enumerate(self.defects):
            self.scan_map[self.get_eng_keystrokes(f"NG|{idx}")] = {"type": "defect", "value": d}
        for idx, i in enumerate(self.inspectors):
            self.scan_map[self.get_eng_keystrokes(f"EMP|{idx}")] = {"type": "inspector", "value": i}

    def clean_text(self, text):
        if pd.isna(text) or text is None: return ""
        text = str(text).replace('\xa0', ' ')
        text = unicodedata.normalize('NFC', text)
        cleaned = re.sub(r'[^\w\s\(\)\-\_\[\]\.\,\/\+\*\#\:]', '', text).strip()
        return cleaned

    def load_master_excel(self, force_update=False):
        """실행 최적화 및 엑셀 쿼리(DB) 자동 새로고침 통합 함수"""
        if not os.path.exists(MASTER_EXCEL_PATH):
            self.master_df = None
            return

        temp_dir = os.environ.get('TEMP', 'C:/Temp')
        if not os.path.exists(temp_dir): 
            os.makedirs(temp_dir, exist_ok=True)
            
        # 파이썬 전용 0.1초 쾌속 로딩용 파일
        cache_path = os.path.join(temp_dir, "master_df_cache.pkl")
        current_mtime = os.path.getmtime(MASTER_EXCEL_PATH)

        # =========================================================
        # [최적화 1] 엑셀 원본 수정이 없고 강제 업데이트가 아니면 0.1초 만에 켜짐!
        # =========================================================
        if not force_update and os.path.exists(cache_path):
            try:
                with open(cache_path, 'rb') as f:
                    cache_data = pickle.load(f)
                    if cache_data.get('mtime') == current_mtime:
                        self.master_df = cache_data['df']
                        print("⚡ 최적화 모드: 캐시에서 마스터 데이터를 불러왔습니다.")
                        return # 쿼리 돌리지 않고 초고속 실행 완료
            except: pass

        # =========================================================
        # [최적화 2] 투명 엑셀을 켜서 쿼리를 새로고침(Refresh) 하고 데이터 뽑기
        # =========================================================
        print("🔄 엑셀 쿼리 데이터를 갱신합니다. 잠시만 기다려주세요...")
        temp_path = os.path.join(temp_dir, f"scan_master_copy_{int(time.time())}.xlsx")
        
        try:
            # 네트워크 파일 엉킴(읽기 전용 에러) 방지를 위해 임시 복사본 사용
            shutil.copy2(MASTER_EXCEL_PATH, temp_path)
            
            # 파이썬이 윈도우 백그라운드에서 엑셀을 몰래 엽니다.
            pythoncom.CoInitialize()
            excel = win32.DispatchEx("Excel.Application")
            excel.Visible = False       # 화면에 안 보이게
            excel.DisplayAlerts = False # 경고창 무시
            
            abs_path = os.path.abspath(temp_path)
            wb = excel.Workbooks.Open(abs_path)
            
            # ★ 핵심: 엑셀 [모두 새로 고침] 강제 실행
            wb.RefreshAll() 
            excel.CalculateUntilAsyncQueriesDone() # DB에서 데이터를 다 받아올 때까지 대기!
            
            wb.Save()
            wb.Close(True)
            excel.Quit()
            pythoncom.CoUninitialize()

            # 새로고침된 최신 임시 파일을 빠르고 가볍게 읽어옵니다.
            self.master_df = pd.read_excel(temp_path, dtype=str, engine='openpyxl')
            self.master_df.columns = [self.clean_text(c) for c in self.master_df.columns]
            try: self.master_df = self.master_df.map(self.clean_text)
            except AttributeError: self.master_df = self.master_df.applymap(self.clean_text)
            
            # 다음번 초고속 실행을 위해 파이썬용 파일로 저장해 둡니다.
            with open(cache_path, 'wb') as f:
                pickle.dump({'mtime': current_mtime, 'df': self.master_df}, f)
                
        except Exception as e:
            print(f"엑셀 쿼리 로딩 실패: {e}")
            try: excel.Quit() 
            except: pass
            self.master_df = None
        finally:
            if os.path.exists(temp_path):
                try: os.remove(temp_path)
                except: pass

    def flash_screen(self, status="success"):
        color = "#66ff66" if status == "success" else "#ff6666"
        self.root.configure(bg=color)
        # 기존 타이머가 있으면 취소하고 새로 설정 (초록색 화면 멈춤 방지)
        if hasattr(self, '_flash_timer'):
            self.root.after_cancel(self._flash_timer)
            
        self._flash_timer = self.root.after(200, lambda: self.root.configure(bg="#f0f0f0"))

    def get_val(self, row, target_cols):
        for col in target_cols:
            for actual_col in row.index:
                cleaned_actual = str(actual_col).replace(" ", "").lower()
                cleaned_target = str(col).replace(" ", "").lower()
                
                if cleaned_target in cleaned_actual:
                    val = row[actual_col]
                    if pd.isna(val): return ""
                    val_str = str(val).strip()
                    if len(val_str) > 10 and val_str[10] in (' ', 'T'):
                        val_str = val_str[:10]
                    return val_str
        return ""

    # =================================================================
    # 4. [화면 구성 UI] 
    # =================================================================
    def setup_ui(self):
        # 0. 스타일 설정
        style = ttk.Style()
        style.configure("Treeview.Heading", font=("Malgun Gothic", 10, "bold"))
        style.configure("Treeview", font=("Malgun Gothic", 10), rowheight=25)
        # ✅ 스크롤바 두께(터치용) 키우기
        style.configure("Big.Vertical.TScrollbar", width=26)     # 24~32 추천
        style.configure("Big.Horizontal.TScrollbar", width=22)

        # ====================================================================
        # [A] 상단: 바코드 스캔 영역
        # ====================================================================
        scan_frame = tk.Frame(self.root, bg="#e6f2ff", pady=15)
        scan_frame.pack(fill="x")
        
        tk.Label(scan_frame, text="바코드 스캔:", font=("Malgun Gothic", 18, "bold"), bg="#e6f2ff").pack(side="left", padx=20)
        
        self.entry_scan = tk.Entry(scan_frame, font=("Arial", 24), width=30)
        self.entry_scan.pack(side="left", padx=10, fill="x", expand=True)
        self.entry_scan.bind('<Return>', self.process_scan)
        self._bind_scan_entry_keypad()

        # ★ [여기부터 추가] 마스터 데이터 수동 새로고침 버튼
        def force_reload_master():
            btn_refresh.config(text="🔄 쿼리 갱신 중...", state="disabled", bg="gray")
            self.root.update()

            # 백그라운드에서 엑셀 쿼리를 새로 돌려서 최신화
            self.load_master_excel(force_update=True)

            btn_refresh.config(text="🔄 마스터 엑셀 갱신", state="normal", bg="#0055AA")
            messagebox.showinfo("업데이트 완료", "마스터 엑셀 쿼리를 새로고침하여 최신 데이터를 반영했습니다.")
            self.entry_scan.focus_force()

        btn_refresh = tk.Button(
            scan_frame,
            text="🔄 마스터 엑셀 갱신",
            font=("Malgun Gothic", 12, "bold"),
            bg="#0055AA",
            fg="white",
            command=force_reload_master
        )
        btn_refresh.pack(side="left", padx=10, ipady=5, ipadx=5)

        # ★ [추가] DB 파일 선택 버튼 기능
        def choose_db_file():
            """DB 파일(.db) 선택 후 config 저장 + 즉시 적용"""
            global DB_PATH

            initial_dir = os.path.dirname(DB_PATH) if DB_PATH else BASE_DIR

            selected = filedialog.askopenfilename(
                title="연결할 DB 파일 선택",
                initialdir=initial_dir,
                filetypes=[
                    ("SQLite DB", "*.db;*.sqlite;*.sqlite3"),
                    ("All Files", "*.*")
                ]
            )
            if not selected:
                self.entry_scan.focus_force()
                return

            if not os.path.exists(selected):
                messagebox.showerror("오류", "선택한 DB 파일이 존재하지 않습니다.")
                self.entry_scan.focus_force()
                return

            cfg = load_app_config()
            cfg["db_path"] = selected
            if not save_app_config(cfg):
                messagebox.showerror("오류", "설정 파일 저장 실패!\n권한/경로를 확인하세요.")
                self.entry_scan.focus_force()
                return

            DB_PATH = selected
            init_db()
            self.update_log_view()

            if hasattr(self, "lbl_db_path"):
                self.lbl_db_path.config(text=f"DB: {DB_PATH}")

            messagebox.showinfo("DB 연결 완료", f"DB가 변경되었습니다.\n\n{selected}")
            self.entry_scan.focus_force()

        btn_db = tk.Button(
            scan_frame,
            text="🗄 DB 선택",
            font=("Malgun Gothic", 12, "bold"),
            bg="#008060",
            fg="white",
            command=choose_db_file
        )
        btn_db.pack(side="left", padx=10, ipady=5, ipadx=5)


        # 로고
        logo_path = os.path.join(BASE_DIR, "다인메카텍.png")
        if os.path.exists(logo_path):
            try:
                from PIL import Image, ImageTk
                img = Image.open(logo_path)
                img.thumbnail((250, 60))
                self.logo_img = ImageTk.PhotoImage(img)
                tk.Label(scan_frame, image=self.logo_img, bg="#e6f2ff").pack(side="right", padx=20)
            except Exception: pass
        else:
            tk.Label(scan_frame, text="[다인메카텍]", font=("Malgun Gothic", 16, "bold"), bg="#e6f2ff", fg="#0055AA").pack(side="right", padx=20)


        # --------------------------------------------------------------------
        # ★ [통합] 1번, 2번, 4번 영역을 가로 한 줄로 묶어주는 컨테이너 생성
        # --------------------------------------------------------------------
        mid_info_container = tk.Frame(self.root, bg="#f0f0f0")
        mid_info_container.pack(fill="x", padx=20, pady=5)

        # [B-1] 좌측: 1. 생산번호 정보
        self.info_frame = tk.LabelFrame(mid_info_container, text="1. 생산번호 정보[연속 스캔 시 자동 묶음]", font=("Malgun Gothic", 12, "bold"), bg="#ffffe6")
        self.info_frame.pack(side="left", fill="both", expand=True, padx=(0, 5))

        # (1) 윗줄: 생산번호 + 입고수 (가로 배치)
        frame_top = tk.Frame(self.info_frame, bg="#ffffe6")
        frame_top.pack(fill="x", pady=5)
        
        # ✅ 5컬럼: [0 left][1 spacer][2 mid][3 spacer][4 right]
        frame_top.grid_columnconfigure(0, weight=0)   # left
        frame_top.grid_columnconfigure(1, weight=3)   # spacer (좌측 여백)
        frame_top.grid_columnconfigure(2, weight=0)   # mid (중앙 고정)
        frame_top.grid_columnconfigure(3, weight=2)   # spacer (우측 여백)
        frame_top.grid_columnconfigure(4, weight=0)   # right

        left_area  = tk.Frame(frame_top, bg="#ffffe6")
        mid_area   = tk.Frame(frame_top, bg="#ffffe6")
        right_area = tk.Frame(frame_top, bg="#ffffe6")

        left_area.grid(row=0, column=0, sticky="w", padx=(5, 10))
        mid_area.grid(row=0, column=2, sticky="n")              # ✅ 가운데로
        right_area.grid(row=0, column=4, sticky="e", padx=(10, 5))

        # -----------------------------
        # [좌] 생산번호(요약 표시)
        # -----------------------------
        tk.Label(left_area, text="생산번호:", font=("Malgun Gothic", 12, "bold"), bg="#ffffe6").pack(side="left", padx=(0, 6))
        tk.Label(left_area, textvariable=self.current_prod_no_display, font=("Malgun Gothic", 18, "bold"), fg="blue", bg="#ffffe6").pack(side="left", padx=(0, 10))
        
        # -----------------------------
        # [중] 선택한 생산번호 + ◀ ▶
        # -----------------------------
        tk.Label(mid_area, text="선택한 생산번호:", font=("Malgun Gothic", 12, "bold"), bg="#ffffe6").pack(side="left", padx=(0, 10))                       # ✅ 문구와 값 사이 간격
        tk.Label(mid_area, textvariable=self.active_lot, font=("Malgun Gothic", 18, "bold"), fg="red", bg="#ffffe6").pack(side="left", padx=(0, 14))      # ✅ 값과 버튼 사이 간격
        tk.Button(mid_area, text="◀", font=("Malgun Gothic", 14, "bold"), width=4, bg="#e6f2ff", command=self.prev_lot).pack(side="left", padx=(0, 8), ipady=3)
        tk.Button(mid_area, text="▶", font=("Malgun Gothic", 14, "bold"), width=4, bg="#e6f2ff", command=self.next_lot).pack(side="left", padx=(0, 0), ipady=3)

        # -----------------------------
        # [우] 입고수 + 취소/삭제 (우측 끝 고정)
        # -----------------------------
        tk.Label(right_area, text="입고수:", font=("Malgun Gothic", 12, "bold"), bg="#ffffe6").pack(side="left", padx=(0, 6))
        tk.Label(right_area, textvariable=self.current_receive_qty, font=("Malgun Gothic", 20, "bold"), fg="green", bg="#ffffe6").pack(side="left", padx=(0, 18))     # ✅ 입고수와 버튼 사이 간격(요청사항)
        tk.Button(right_area, text="↩ 취소", font=("Malgun Gothic", 12, "bold"), width=8, bg="#fff0f0", command=self.undo_last_lot).pack(side="left", padx=(0, 10), ipady=3)
        tk.Button(right_area, text="🗑 삭제", font=("Malgun Gothic", 12, "bold"), width=8, bg="#ffe6e6", fg="red", command=self.remove_active_lot).pack(side="left", padx=(0, 0), ipady=3)

        # (2) 구분선
        tk.Frame(self.info_frame, height=2, bd=1, relief="sunken").pack(fill="x", padx=5, pady=2)

        # (3) 아랫줄: 상세정보 (★ 사장님 요청대로 무조건 가로 한 줄 ★)
        frame_bot = tk.Frame(self.info_frame, bg="#ffffe6")
        frame_bot.pack(fill="x", pady=5)
        
        # 항목들 (제목, 이름표이름, 너비) - side="left"로 쫙 붙임
        details_list = [("고객사:", "lbl_cust_val", 13),
                        ("담당자:", "lbl_mngr_val", 13),
                        ("접수일:", "lbl_date_val", 13),
                        ("도번:", "lbl_dwg_val", 20),
                        ("품명:", "lbl_name_val", 25),
                        ("Rev:", "lbl_rev_val", 10),
                        ("납기일:", "lbl_dlv_val", 13)]
        
        for txt, attr, w in details_list:
            tk.Label(frame_bot, text=txt, font=("Malgun Gothic", 10, "bold"), bg="#ffffe6").pack(side="left", padx=(5, 0))
            lbl = tk.Label(frame_bot, text="-", font=("Malgun Gothic", 10), bg="#ffffe6", width=w, anchor="w")
            lbl.pack(side="left", padx=(2, 10))
            setattr(self, attr, lbl) # 데이터 입력 시 필요한 이름표 연결

        # [B-2] 중앙: 2. 업체 정보 (1번 옆에 가로로 배치)
        self.frame_vendor = tk.LabelFrame(mid_info_container, text="2. 업체 정보", font=("Malgun Gothic", 12, "bold"), bg="white", width=220)
        self.frame_vendor.pack(side="left", fill="both", padx=5)
        self.frame_vendor.pack_propagate(False) # 크기 고정
        
        v_inner = tk.Frame(self.frame_vendor, bg="white")
        v_inner.pack(expand=True)
        tk.Label(v_inner, textvariable=self.current_vendor, font=("Malgun Gothic", 16, "bold"), fg="blue", bg="white").pack()

        # [B-3] 우측: 4. 검사자[최종 입력] (2번 옆에 가로로 배치)
        self.frame_inspector = tk.LabelFrame(mid_info_container, text="4. 검사자[최종 입력]", font=("Malgun Gothic", 12, "bold"), bg="white", width=200)
        self.frame_inspector.pack(side="left", fill="both", padx=(5, 0))
        self.frame_inspector.pack_propagate(False) # 크기 고정
        
        i_inner = tk.Frame(self.frame_inspector, bg="white")
        i_inner.pack(expand=True)
        tk.Label(i_inner, textvariable=self.current_inspector, font=("Malgun Gothic", 16, "bold"), fg="purple", bg="white").pack()

        # ====================================================================
        # [C] 하단: 3. 불량 항목 (빨간 테두리 박스 디자인 적용)
        # ====================================================================
        ng_frame = tk.LabelFrame(self.root, text="3. 불량 항목 [스캔 시 카운트 +1 증가]", 
                                          font=("Malgun Gothic", 12, "bold"), bg="#ffe6e6")
        ng_frame.pack(fill="x", padx=10, pady=5)
        self.frame_defect = ng_frame 

        # ★ 박스 디자인 함수 (내부 정의)
        def create_ng_box(parent, title, var):
            f = tk.Frame(parent, bg="white", highlightbackground="red", highlightthickness=2)
            tk.Label(f, text=title, font=("Malgun Gothic", 12, "bold"), bg="white").pack(pady=(2,0)) 

            ng_frame.configure(height=90)      # 원하는 높이 (예: 80~110에서 조절)
            ng_frame.pack_propagate(False)     # 내부 위젯 때문에 프레임이 커지는 것 방지
            
            disp_var = tk.StringVar(value="-")
            def update_disp(*args, v=var, d=disp_var):
                val = v.get()
                d.set("-" if val == 0 else str(val))
                
            var.trace_add("write", update_disp)
            update_disp() # 초기화
            
            # 라벨 저장 (필요시 사용)
            l = tk.Label(f, textvariable=disp_var, font=("Arial", 20, "bold"), fg="red", bg="white")
            l.pack(pady=(0,1))
            
            # 매핑 저장 (기존 코드 호환용)
            if title == "외관": self.lbl_ng_appearance = l
            elif title == "치수": self.lbl_ng_dimension = l
            elif title == "용접": self.lbl_ng_welding = l
            elif title == "누락": self.lbl_ng_missing = l
            elif title == "기타": self.lbl_ng_etc = l
            
            return f

        # 불량 박스 배치
        create_ng_box(ng_frame, "외관", self.ng_appearance).pack(side="left", fill="both", expand=True, padx=5)
        create_ng_box(ng_frame, "치수", self.ng_dimension).pack(side="left", fill="both", expand=True, padx=5)
        create_ng_box(ng_frame, "용접", self.ng_welding).pack(side="left", fill="both", expand=True, padx=5)
        create_ng_box(ng_frame, "누락", self.ng_missing).pack(side="left", fill="both", expand=True, padx=5)
        create_ng_box(ng_frame, "기타", self.ng_etc).pack(side="left", fill="both", expand=True, padx=5)

        # 불량 초기화 버튼
        tk.Button(ng_frame, text="불량 초기화", font=("Malgun Gothic", 11, "bold"), 
                  bg="#666666", fg="white", height=3, command=self.reset_ng_counts).pack(side="right", padx=10, pady=5)


        # ====================================================================
        # [D] 최하단: 로그(Treeview) + 페이징(이전/다음/더보기)
        # ====================================================================
        tree_frame = tk.Frame(self.root)
        tree_frame.pack(fill="both", expand=True, padx=20, pady=10)

        # -----------------------------
        # ✅ (1) 페이지/더보기 바
        # -----------------------------
        page_bar = tk.Frame(tree_frame, bg="#f0f0f0")
        page_bar.pack(fill="x", pady=(0, 6))

        btn_prev = tk.Button(
            page_bar, text="◀ 이전",
            font=("Malgun Gothic", 10, "bold"),
            width=8,
            command=self.prev_page
        )
        btn_prev.pack(side="left", padx=(0, 6))

        btn_next = tk.Button(
            page_bar, text="다음 ▶",
            font=("Malgun Gothic", 10, "bold"),
            width=8,
            command=self.next_page
        )
        btn_next.pack(side="left", padx=(0, 6))

        btn_more = tk.Button(
            page_bar, text=f"더보기 +{getattr(self, 'page_size', 200)}",
            font=("Malgun Gothic", 10, "bold"),
            width=12,
            command=self.load_more
        )
        btn_more.pack(side="left", padx=(0, 10))

        # 표시 정보 라벨 (self.page_info_var는 __init__에서 만든다고 했던 변수)
        if not hasattr(self, "page_info_var"):
            self.page_info_var = tk.StringVar(value="")
        lbl_page = tk.Label(
            page_bar, textvariable=self.page_info_var,
            font=("Malgun Gothic", 10),
            bg="#f0f0f0", fg="gray"
        )
        lbl_page.pack(side="left")

        # -----------------------------
        # ✅ (2) 트리뷰 + 스크롤 영역(별도 프레임)
        # -----------------------------
        tree_area = tk.Frame(tree_frame)
        tree_area.pack(fill="both", expand=True)

        # 컬럼 정의 (ID 포함된 풀 버전)
        cols = ("ID", "구분", "검사일", "협력업체", "생산번호", "담당자", "일자", "고객사",
                "도번", "품명", "Rev", "입고수", "불량합", "외관", "치수", "용접", "누락",
                "기타", "납기일", "검사자", "비고")

        # ID 컬럼 숨기기 (displaycolumns 사용)
        self.tree = ttk.Treeview(tree_area, columns=cols, show="headings", displaycolumns=cols[1:])

        # 열 너비 설정
        widths = [0, 40, 95, 135, 100, 130, 100, 110, 200, 280, 50, 60, 60, 45, 45, 45, 45, 45, 100, 75, 150]
        for col, w in zip(cols, widths):
            self.tree.heading(col, text=col)
            align = "w" if col in ("품명", "도번", "비고") else "center"
            self.tree.column(col, width=w, minwidth=w, stretch=False, anchor=align)
        
        self.tree.column("비고", stretch=True)
        self.tree.column("비고", stretch=True)    

        # 스크롤바 (너가 원한 "두께" 유지)
        # ✅ ttk.Scrollbar는 width 먹는 경우가 들쭉날쭉해서 tk.Scrollbar를 쓰는 게 확실함
        y_scroll = tk.Scrollbar(tree_area, orient="vertical", width=26, command=self.tree.yview)
        x_scroll = tk.Scrollbar(tree_area, orient="horizontal", width=22, command=self.tree.xview)
        self.tree.configure(yscroll=y_scroll.set, xscroll=x_scroll.set)

        y_scroll.pack(side="right", fill="y")
        x_scroll.pack(side="bottom", fill="x")
        self.tree.pack(side="left", fill="both", expand=True)

        # -----------------------------
        # ✅ (3) 팝업 메뉴 / 이벤트 바인딩 (기존 유지)
        # -----------------------------
        self.popup_menu = tk.Menu(self.tree, tearoff=0, font=("Malgun Gothic", 11))
        if hasattr(self, 'input_remarks'):
            self.popup_menu.add_command(label="📝 특이사항 입력", command=self.input_remarks)
        if hasattr(self, 'modify_qty'):
            self.popup_menu.add_command(label="🔢 수량 수정", command=self.modify_qty)
        if hasattr(self, 'search_drawing'):
            self.popup_menu.add_command(label="📑 PDF 도면 열기", command=self.search_drawing)
        self.popup_menu.add_separator()
        if hasattr(self, 'delete_record'):
            self.popup_menu.add_command(label="❌ 데이터 삭제", command=self.delete_record, foreground="red")

        # 이벤트 바인딩
        if hasattr(self, 'show_popup'):
            self.tree.bind("<Button-3>", self.show_popup)
        if hasattr(self, 'on_drag_start'):
            self.tree.bind("<ButtonPress-1>", self.on_drag_start)
        if hasattr(self, 'on_drag_motion'):
            self.tree.bind("<B1-Motion>", self.on_drag_motion)

        # ★ [추가] 표 제목(헤더) 좌클릭 시 필터 창 띄우기
        self.tree.bind("<ButtonRelease-1>", self.on_tree_header_click)

        # ============================================================
        # ✅ [추가] 트리뷰 하단 상태 메시지 바 (DB 대기열/알림 표시용)
        # ============================================================
        status_bar = tk.Label(
            tree_frame,
            textvariable=self.status_var,
            anchor="w",
            font=("Malgun Gothic", 9),
            bg="#f0f0f0",
            fg="gray"
        )
        status_bar.pack(side="bottom", fill="x", pady=(2, 0))


    def _open_scan_keypad(self, event=None):
        """스캐너 입력창 더블탭 시 숫자 키패드 팝업"""
        # 이미 떠있으면 앞으로만 올림(중복 생성 방지)
        if hasattr(self, "_keypad_win") and self._keypad_win is not None:
            try:
                if self._keypad_win.winfo_exists():
                    self._keypad_win.lift()
                    return "break"
            except Exception:
                pass

        def _on_enter():
            # 키패드 Enter → 기존 흐름 그대로: entry_scan Return 처리
            try:
                self.root.after(0, lambda: self.entry_scan.event_generate("<Return>"))
            except Exception:
                # fallback
                class DummyEvent: pass
                self.process_scan(DummyEvent())

        self._keypad_win = NumericKeypad(self.root, self.entry_scan, on_enter=_on_enter)
        return "break"

    def _bind_scan_entry_keypad(self):
        """setup_ui 완료 후 호출: entry_scan 더블탭 바인딩"""
        # 더블클릭/더블탭
        self.entry_scan.bind("<Double-Button-1>", self._open_scan_keypad)

    def on_drag_start(self, event):
        """터치가 시작된(손가락이 닿은) X, Y 좌표를 기억합니다."""
        self._drag_start_y = event.y
        self._drag_start_x = event.x

    def on_drag_motion(self, event):
        """손가락을 움직이면 그 거리만큼 표를 반대로(자연스럽게) 밀어줍니다."""
        dy = event.y - self._drag_start_y
        dx = event.x - self._drag_start_x
        
        # 상하 스크롤 (손가락이 15픽셀 이상 움직일 때만 작동 - 민감도 조절)
        if abs(dy) > 15:   # 터치 민감도 조정 코드 : 민감할 땐 수치 25, 30 / 둔감하다 싶을 땐 10정도
            # dy가 양수(아래로 드래그)면 화면은 위로(-1), 음수면 아래로(1) 이동
            direction = -1 if dy > 0 else 1
            self.tree.yview_scroll(direction, "units")
            self._drag_start_y = event.y # 현재 위치 갱신
            
        # 좌우 스크롤
        if abs(dx) > 15:
            direction = -1 if dx > 0 else 1
            self.tree.xview_scroll(direction, "units")
            self._drag_start_x = event.x

    def show_popup(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.popup_menu.post(event.x_root, event.y_root)

    def input_remarks(self):
        selected = self.tree.selection()
        if not selected: return
        val = self.tree.item(selected[0])['values']
        row_id, current_remark = val[0], val[-1]
        if current_remark == "None" or not current_remark: current_remark = ""
        
        new_remark = simpledialog.askstring("특이사항 입력", "특이사항(비고)을 입력하세요:", initialvalue=current_remark, parent=self.root)
        if new_remark is not None:
            self.execute_db_query("UPDATE inspection_log SET remarks=? WHERE id=?", (new_remark, row_id))
            self.update_log_view()

    def modify_qty(self):
        selected = self.tree.selection()
        if not selected: return
        val = self.tree.item(selected[0])['values']
        row_id, current_qty = val[0], val[11] 
        
        new_qty = simpledialog.askinteger("수량 수정", "실제 검사 수량을 입력하세요:", initialvalue=current_qty if current_qty != "-" else 0, parent=self.root)
        if new_qty is not None:
            self.execute_db_query("UPDATE inspection_log SET receive_qty=? WHERE id=?", (new_qty, row_id))
            self.update_log_view()

    def delete_record(self):
        selected = self.tree.selection()
        if not selected: return
        val = self.tree.item(selected[0])['values']
        row_id, prod_no = val[0], val[4]
        
        if messagebox.askyesno("입력 취소", f"생산번호 [{prod_no}]의 검사 실적을 완전히 삭제하시겠습니까?"):
            self.execute_db_query("DELETE FROM inspection_log WHERE id=?", (row_id,))
            self.update_log_view()

    def search_drawing(self):
        selected = self.tree.selection()
        if not selected: return
        val = self.tree.item(selected[0])['values']
        prod_no_full = str(val[4])
        
        base_no = prod_no_full.split(",")[0].strip().split("-")[0]
        clean_val = re.sub(r'[^0-9]', '', base_no)
        
        if len(clean_val) < 6:
            messagebox.showerror("오류", f"생산번호 형식이 아닙니다: {base_no}")
            return
            
        try:
            main_key = clean_val[:6]
            year_folder = "202" + main_key[0]     
            month_folder = main_key[1:3] + "월달" 

            base_path = fr"\\DAINTECH\생산관리팀\11 스캔\{year_folder}\{month_folder}"
            target_filename = f"{main_key}.pdf"
            full_path = os.path.join(base_path, target_filename)

            if os.path.exists(full_path):
                os.startfile(full_path)
                self.flash_screen("success")
            else:
                messagebox.showinfo("결과 없음", f"PDF 파일이 없습니다.\n\n찾는 위치: {base_path}\n파일 이름: {target_filename}")
        except Exception as e:
            messagebox.showerror("오류", f"PDF 열기 실패: {e}")

    def execute_db_query(self, query, params=(), fetch_all=False, fetch_one=False, retries=7, timeout=10, fast_fail_locked=False):
        import sqlite3, time

        # ★ 핵심: 빠른 실패가 필요할 때는 대기시간을 0.1초로 극단적으로 줄임
        if fast_fail_locked:
            retries = 1
            timeout = 0.1 

        # 초(s) 단위를 밀리초(ms)로 변환
        busy_ms = int(timeout * 1000)

        for attempt in range(retries):
            conn = None
            try:
                conn = sqlite3.connect(DB_PATH, timeout=timeout)
                conn.text_factory = str
                
                # ★ 원흉 제거: 무조건 5초(5000) 기다리게 하던 설정을 가변적으로 변경!
                conn.execute(f"PRAGMA busy_timeout = {busy_ms}")

                cursor = conn.cursor()
                cursor.execute(query, params)

                if fetch_all: res = cursor.fetchall()
                elif fetch_one: res = cursor.fetchone()
                else:
                    conn.commit()
                    res = True
                
                return res

            except sqlite3.IntegrityError:
                return True # 중복 무시
            except sqlite3.OperationalError as e:
                msg = str(e).lower()
                if "locked" in msg or "busy" in msg:
                    if fast_fail_locked:
                        return "LOCKED" # 0.1초 만에 즉시 잠김 상태 보고!
                    time.sleep(0.1)
                    continue
                return None
            except Exception as e:
                return None
            finally:
                if conn:
                    try: conn.close()
                    except: pass

        return "LOCKED"
        
    def finalize_input(self):
        """검사자 스캔(최종 입력) 시 DB 저장 후 다음 입력을 위해 초기화 - LOT별 개별 저장 + LOT별 불량 저장"""
        
        prod_text = (self.current_prod_no.get() or "").strip()
        vendor = (self.current_vendor.get() or "").strip()
        inspector = (self.current_inspector.get() or "").strip()

        # =========================================================
        # ★ 중복 실행으로 인한 미입력 팝업 방지 (DB 지연 시 이중 실행 억제)
        # =========================================================
        if not prod_text:
            now = time.time()
            # 만약 최근 2초 이내에 성공적으로 저장을 끝마친 이력이 있다면, 
            # 이것은 100% 백그라운드 스캐너의 지연된 중복 신호이므로 팝업 띄우지 않고 꿀꺽 삼킴!
            if now - getattr(self, "_last_finalize_time", 0.0) < 2.0:
                self.entry_scan.delete(0, tk.END)
                return
            messagebox.showwarning("미입력", "생산번호(LOT)를 먼저 스캔하세요.")
            return
            
        if not vendor:
            messagebox.showwarning("미입력", "협력업체(QR)를 먼저 스캔하세요.")
            return
        if not inspector:
            messagebox.showwarning("미입력", "검사자(QR)를 먼저 스캔하세요.")
            return

        # =========================================================
        # ★ 저장 시작 시간 기록 (다음 중복 입력을 막기 위해)
        # =========================================================
        self._last_finalize_time = time.time()


        # LOT 리스트로 분해 (콤마/공백/LOT| 대응)
        if hasattr(self, "parse_lot_list"):
            lots = self.parse_lot_list(prod_text)
        else:
            lots = [x.strip() for x in prod_text.split(",") if x.strip()]

        if not lots:
            messagebox.showwarning("오류", "LOT를 인식하지 못했습니다.")
            return

        # 마스터에서 LOT별 정보(수량/상세)를 다시 가져오기 위한 컬럼 resolve
        if hasattr(self, "resolve_master_col"):
            prod_col = self.resolve_master_col(["생산번호", "No", "No."])
            qty_col  = self.resolve_master_col(["수량", "입고수량"])
            cust_col = self.resolve_master_col(["거래처", "고객사"])
            mngr_col = self.resolve_master_col(["담당자"])
            date_col = self.resolve_master_col(["일자", "생산일"])
            dwg_col  = self.resolve_master_col(["도번", "도면"])
            name_col = self.resolve_master_col(["품명"])
            rev_col  = self.resolve_master_col(["REV", "rev"])
            dlv_col  = self.resolve_master_col(["납기일", "납기"])
        else:
            prod_col = qty_col = cust_col = mngr_col = date_col = dwg_col = name_col = rev_col = dlv_col = None

        use_master = (self.master_df is not None and prod_col is not None)

        # =========================================================
        # [검사 구분 자동 결정] 사내=출하, 그 외=수입
        # =========================================================
        vendor_norm = (vendor or "").strip().replace(" ", "")
        inspect_type = "출하" if vendor_norm == "사내" else "수입"
        inspect_date = datetime.now().strftime("%Y-%m-%d")
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        q = """
            INSERT INTO inspection_log
            (inspect_type, inspect_date, vendor, prod_no, receive_qty,
            ng_total_qty, ng_appearance, ng_dimension, ng_welding, ng_missing, ng_etc,
            inspector, remarks, timestamp,
            customer, dwg_no, item_name, manager, prod_date, rev, due_date,
            client_id, client_txid)
            VALUES (?, ?, ?, ?, ?,
                    ?, ?, ?, ?, ?, ?,
                    ?, ?, ?,
                    ?, ?, ?, ?, ?, ?, ?,
                    ?, ?)
        """

        queued_cnt = 0   # ← 여기(루프 시작 직전)

        # ✅ LOT별 개별 INSERT
        for lot in lots:
            lot = str(lot).strip()
            if not lot:
                continue

            # =========================================================
            # [LOT별 불량 가져오기] ✅ 여기서 lot마다 불량을 다르게 저장
            # =========================================================
            d = self.ng_by_lot.get(lot, None) if hasattr(self, "ng_by_lot") else None
            if not d:
                n_app = n_dim = n_wel = n_mis = n_etc = 0
            else:
                n_app = int(d.get("app", 0))
                n_dim = int(d.get("dim", 0))
                n_wel = int(d.get("wel", 0))
                n_mis = int(d.get("mis", 0))
                n_etc = int(d.get("etc", 0))
            n_total = n_app + n_dim + n_wel + n_mis + n_etc

            # 기본값(마스터 못 읽을 때 대비)
            customer = manager = prod_date = dwg_no = item_name = rev = due_date = ""
            receive_qty = 0

            if use_master:
                df = self.master_df
                target = df[df[prod_col].astype(str) == lot]

                if not target.empty:
                    row = target.iloc[0]

                    def pick(col):
                        if not col:
                            return ""
                        v = row.get(col, "")
                        return "" if v is None else str(v).strip()

                    customer  = pick(cust_col)
                    manager   = pick(mngr_col)
                    prod_date = pick(date_col)[:10]
                    dwg_no    = pick(dwg_col)
                    item_name = pick(name_col)
                    rev       = pick(rev_col)
                    due_date  = pick(dlv_col)[:10]

                    try:
                        v = pick(qty_col).replace(",", "")
                        if v.replace(".", "").isdigit():
                            receive_qty = int(float(v))
                    except:
                        receive_qty = 0

            txid = f"{self.client_id}-{uuid.uuid4().hex}"

            params = (
                inspect_type, inspect_date, vendor, lot, receive_qty,
                n_total, n_app, n_dim, n_wel, n_mis, n_etc,
                inspector, "", ts,
                customer, dwg_no, item_name, manager, prod_date, rev, due_date,
                self.client_id, txid
            )
        
            ok = self.execute_db_query(q, params, fast_fail_locked=True, timeout=0.2, retries=1)

            if ok == "LOCKED":
                self._enqueue_ops([{"query": q, "params": list(params)}])
                queued_cnt += 1

                # ✅ 즉시 사용자에게 표시 (누적 표시)
                pending = len(self._read_queue_ops())
                self.set_status(f"DB 사용 중 → {queued_cnt}건 대기열 저장 (잔여 {pending}건) - 자동 반영", "warn", 0)
                continue

            if not ok:
                messagebox.showerror("저장 실패", f"DB 저장 중 오류가 발생했습니다.\nLOT: {lot}")
                return

        pending = len(self._read_queue_ops())
        if queued_cnt > 0:
            # ✅ DB 잠금으로 큐에 저장됨 → 팝업 대신 하단 상태바로 표시
            self.set_status(f"DB 사용 중: {queued_cnt}건 대기열 저장됨 (잔여 {pending}건) - 자동 반영", level="warn", auto_clear_ms=8000)
        else:
            self.set_status("저장 완료", level="info", auto_clear_ms=3000)

        # =========================================================
        # [저장 완료 후 초기화]
        # =========================================================
        self.update_log_view()

        # LOT별 불량/선택 LOT 상태 초기화
        if hasattr(self, "ng_by_lot"):
            self.ng_by_lot.clear()
        if hasattr(self, "active_lot"):
            self.active_lot.set("")
        if hasattr(self, "lot_order"):
            self.lot_order = []
        if hasattr(self, "active_lot_idx"):
            self.active_lot_idx = -1

        # 화면 표시용 불량 카운터 초기화
        self.ng_appearance.set(0)
        self.ng_dimension.set(0)
        self.ng_welding.set(0)
        self.ng_missing.set(0)
        self.ng_etc.set(0)

        self.current_prod_no.set("")
        self.update_prod_no_display()
        self.current_receive_qty.set(0)

        # 상세 라벨 초기화
        for attr in ["lbl_cust_val","lbl_mngr_val","lbl_date_val","lbl_dwg_val","lbl_name_val","lbl_rev_val","lbl_dlv_val"]:
            if hasattr(self, attr):
                getattr(self, attr).config(text="-")

        self.entry_scan.delete(0, tk.END)
        self.entry_scan.focus_force()
        self.flash_screen("success")


    def reset_ng_counts(self):
        lot = (self.active_lot.get() or "").strip()
        if lot and lot in self.ng_by_lot:
            self.ng_by_lot[lot] = {"app":0,"dim":0,"wel":0,"mis":0,"etc":0}
        self.load_ng_vars_from_active()
        self.entry_scan.focus_force()

    def _get_current_lots(self):
        txt = (self.current_prod_no.get() or "").strip()
        if not txt:
            return []
        if hasattr(self, "parse_lot_list"):
            return self.parse_lot_list(txt)
        return [x.strip() for x in txt.split(",") if x.strip()]

    def _recalc_total_qty(self, lots):
        """현재 lots 기준으로 입고수 재계산 (마스터 있으면 합산, 없으면 0)"""
        if not lots:
            self.current_receive_qty.set(0)
            return

        if self.master_df is None or not hasattr(self, "resolve_master_col"):
            self.current_receive_qty.set(0)
            return

        prod_col = self.resolve_master_col(["생산번호", "No", "No."])
        qty_col  = self.resolve_master_col(["수량", "입고수량"])
        if not prod_col or not qty_col:
            self.current_receive_qty.set(0)
            return

        total = 0
        df = self.master_df
        for lot in lots:
            target = df[df[prod_col].astype(str) == str(lot)]
            if target.empty:
                continue
            v = str(target.iloc[0].get(qty_col, "0")).replace(",", "").strip()
            try:
                if v.replace(".", "").isdigit():
                    total += int(float(v))
            except:
                pass
        self.current_receive_qty.set(total)

    def undo_last_lot(self):
        """마지막으로 추가된 LOT 1개 취소"""
        lots = self._get_current_lots()
        if not lots:
            return

        last = lots.pop()  # 마지막 1개 제거

        # LOT 문자열/화면 갱신
        self.current_prod_no.set(", ".join(lots))

        # 불량도 LOT별 관리 중이면 마지막 LOT 불량도 같이 제거
        if hasattr(self, "ng_by_lot") and last in self.ng_by_lot:
            del self.ng_by_lot[last]

        # active_lot 재지정
        if lots:
            self.set_active_lot(lots[-1])
        else:
            if hasattr(self, "active_lot"):
                self.active_lot.set("")
            self.reset_ng_counts()
            for attr in ["lbl_cust_val","lbl_mngr_val","lbl_date_val","lbl_dwg_val","lbl_name_val","lbl_rev_val","lbl_dlv_val"]:
                if hasattr(self, attr):
                    getattr(self, attr).config(text="-")

        # 입고수 재계산
        self._recalc_total_qty(lots)

        self.entry_scan.delete(0, tk.END)
        self.entry_scan.focus_force()

    def remove_active_lot(self):
        """현재 선택된 생산번호를 목록에서 제거"""
        lots = self._get_current_lots()
        if not lots:
            return

        active = (self.active_lot.get() or "").strip() if hasattr(self, "active_lot") else ""
        if not active:
            return

        if active not in lots:
            return

        lots = [x for x in lots if x != active]
        self.current_prod_no.set(", ".join(lots))

        if hasattr(self, "ng_by_lot") and active in self.ng_by_lot:
            del self.ng_by_lot[active]

        if lots:
            self.set_active_lot(lots[-1])
        else:
            if hasattr(self, "active_lot"):
                self.active_lot.set("")
            self.reset_ng_counts()
            for attr in ["lbl_cust_val","lbl_mngr_val","lbl_date_val","lbl_dwg_val","lbl_name_val","lbl_rev_val","lbl_dlv_val"]:
                if hasattr(self, attr):
                    getattr(self, attr).config(text="-")

        self._recalc_total_qty(lots)

        self.entry_scan.delete(0, tk.END)
        self.entry_scan.focus_force()

    def clear_current_input(self):
        """입력 중인 생산번호/불량 전체 초기화 (DB에는 영향 없음)"""
        self.current_prod_no.set("")
        self.current_receive_qty.set(0)

        if hasattr(self, "active_lot"):
            self.active_lot.set("")

        if hasattr(self, "ng_by_lot"):
            self.ng_by_lot.clear()

        self.reset_ng_counts()

        for attr in ["lbl_cust_val","lbl_mngr_val","lbl_date_val","lbl_dwg_val","lbl_name_val","lbl_rev_val","lbl_dlv_val"]:
            if hasattr(self, attr):
                getattr(self, attr).config(text="-")

        self.entry_scan.delete(0, tk.END)
        self.entry_scan.focus_force()


    # =================================================================
    # [필터 기능 및 트리뷰 업데이트 함수들]
    # 아래 def 들은 모두 띄어쓰기 4칸(Tab 1번)으로 줄이 맞아야 합니다!
    # =================================================================

    def update_log_view(self):
        """DB에서 데이터를 불러와 메모리에 저장한 뒤 필터를 적용하여 출력 (페이징)"""
        try:
            # 1) 전체 건수(선택: 페이지 끝 판단용)
            count_query = "SELECT COUNT(*) FROM inspection_log"
            total = self.execute_db_query(count_query, fetch_one=True, fast_fail_locked=True, retries=1, timeout=0.2)
            
            # DB가 잠겨있으면 에러 내지 않고 조용히 빠져나감 (나중에 갱신됨)
            if total == "LOCKED" or total is None:
                return

            try:
                if isinstance(total, (tuple, list)):
                    self.total_rows = int(total[0] or 0)
                else:
                    self.total_rows = int(total or 0)
            except Exception:
                self.total_rows = 0

            if self.total_rows > 0 and self.page_offset >= self.total_rows:
                last_page_offset = ((self.total_rows - 1) // self.page_size) * self.page_size
                self.page_offset = max(0, last_page_offset)

            # 3) 페이지 데이터 조회
            query = """
                SELECT id, inspect_type, inspect_date, vendor, prod_no, manager, prod_date, customer, dwg_no, item_name, rev, receive_qty,
                    ng_total_qty, ng_appearance, ng_dimension, ng_welding, ng_missing, ng_etc, due_date, inspector, remarks
                FROM inspection_log
                ORDER BY id DESC
                LIMIT ? OFFSET ?
            """
            rows = self.execute_db_query(query, (self.page_size, self.page_offset), fetch_all=True, fast_fail_locked=True, retries=1, timeout=0.2)

            if rows == "LOCKED" or rows is None:
                return

            self.current_log_data = []

            if rows:
                for row in rows:
                    processed_row = list(row)
                    for idx in range(12, 18):
                        if str(processed_row[idx]) == "0":
                            processed_row[idx] = "-"

                    processed_row = ["" if x is None else str(x) for x in processed_row]
                    self.current_log_data.append(processed_row)

            # 4) 필터 적용해서 화면에 그리기
            self.apply_filters()
            
        except Exception as e:
            # 이 구역에서 어떤 끔찍한 에러가 나더라도 팝업을 띄우지 않고 꿀꺽 삼킴
            print(f"로그 갱신 패스 (현재 잠김 상태): {e}")

    def apply_filters(self):
        """저장된 필터 조건에 맞춰 트리뷰(표)를 다시 그리는 함수"""
        for i in self.tree.get_children():
            self.tree.delete(i)
            
        cols = self.tree["columns"]
        
        for row in self.current_log_data:
            match = True
            for f_col_name, f_val in getattr(self, "active_filters", {}).items():
                if f_col_name in cols:
                    c_idx = cols.index(f_col_name)
                    if str(row[c_idx]) != str(f_val):
                        match = False
                        break
            
            if match:
                self.tree.insert("", "end", values=row)
                
        for c in cols:
            base_text = c.replace(" (▼)", "")
            if c in getattr(self, "active_filters", {}):
                base_text += " (▼)"
            self.tree.heading(c, text=base_text)
            
        # ✅ 로딩/페이지 전환 시 버벅임 방지: 열너비 자동조정은 비활성화
        # self.auto_adjust_columns()

    def on_tree_header_click(self, event):
        """트리뷰의 헤더(제목)를 터치/클릭했을 때 심플한 기본 윈도우 필터 창 띄우기"""
        region = self.tree.identify("region", event.x, event.y)
        if region != "heading": return
        
        col_id = self.tree.identify_column(event.x)
        if not col_id: return
        
        col_name_raw = self.tree.heading(col_id, "text")
        col_name = col_name_raw.replace(" (▼)", "").strip()
        
        cols = self.tree["columns"]
        if col_name not in cols: return
        c_idx = cols.index(col_name)
        
        # 데이터 갱신 보장
        if not hasattr(self, "current_log_data") or not self.current_log_data:
            self.update_log_view()
            
        unique_vals = set(str(row[c_idx]) for row in self.current_log_data if str(row[c_idx]).strip() and str(row[c_idx]) != "-")
        unique_vals = sorted(list(unique_vals))
        
        # =========================================================
        # ★ [수정] 03. Scanner.py 스타일의 심플한 기본 팝업 창
        # =========================================================
        popup = tk.Toplevel(self.root)
        popup.title(f"필터: {col_name}") # 창 제목
        popup.geometry("300x350")        # 기본 창 크기 설정
        popup.transient(self.root)       # 메인 창 위로 띄우기
        popup.grab_set()                 # 팝업이 떠 있는 동안 다른 곳 터치 방지 (오류 방지용)

        # 팝업을 클릭한 마우스 위치 근처로 부드럽게 이동
        x = event.x_root + 10
        y = event.y_root + 10
        popup.geometry(f"+{x}+{y}")
        
        # 상단 안내 문구
        tk.Label(popup, text="보고 싶은 값을 선택하세요:", font=("Malgun Gothic", 10)).pack(pady=10)
        
        # 리스트박스 및 스크롤바 영역
        list_frame = tk.Frame(popup)
        list_frame.pack(fill="both", expand=True, padx=15, pady=5)
        
        scrollbar = tk.Scrollbar(list_frame, orient="vertical")
        listbox = tk.Listbox(list_frame, font=("Malgun Gothic", 9), selectmode="single", yscrollcommand=scrollbar.set, activestyle="none")
        scrollbar.config(command=listbox.yview)
        
        scrollbar.pack(side="right", fill="y")
        listbox.pack(side="left", fill="both", expand=True)

        # 항목 추가 (첫 번째는 항상 필터 해제)
        items = ["(필터 해제)"] + [val for val in unique_vals]
        for item in items:
            listbox.insert("end", item)

        # 항목을 마우스/터치로 눌렀을 때 작동하는 로직
        def on_select(evt):
            sel = listbox.curselection()
            if not sel: return
            idx = sel[0]
            
            if not hasattr(self, "active_filters"):
                self.active_filters = {}
                
            if idx == 0: # (필터 해제) 선택 시
                if col_name in self.active_filters:
                    del self.active_filters[col_name]
            else: # 특정 값 선택 시
                self.active_filters[col_name] = unique_vals[idx-1]
                
            self.apply_filters()
            popup.destroy()

        # 리스트를 클릭하면 즉시 적용 후 창 닫기
        listbox.bind("<ButtonRelease-1>", on_select)
        
        # 하단 닫기 버튼
        tk.Button(popup, text="닫기", font=("Malgun Gothic", 10), width=8, command=popup.destroy).pack(pady=10)
        
        # ESC 키를 눌러도 창이 닫히도록 설정
        popup.bind("<Escape>", lambda e: popup.destroy())
    
    # ▼▼▼ [UI 디자인 수정] 터치/마우스/키보드 팝업 (버튼 정렬 및 텍스트 수정) ▼▼▼
    def open_touch_select_popup(self, base_no, matched_rows):
        # 1. 팝업창 뼈대 설정
        popup = tk.Toplevel(self.root)
        popup.title(f"생산번호 순번 선택 ({base_no})")

        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        w, h = 765, 700
        x = (sw - w) // 2
        y = (sh - h) // 2
        popup.geometry(f"{w}x{h}+{x}+{y}")

        popup.grab_set()
        popup.bind("<Escape>", lambda e: popup.destroy())

        tk.Label(
            popup,
            text="생산번호 순번을 선택하세요(대칭Part 자동 숨김)",
            font=("Malgun Gothic", 20, "bold"),
            pady=15,
        ).pack(fill="x")

        # --- 스크롤바 영역 설정 ---
        container = tk.Frame(popup)
        container.pack(fill="both", expand=True, padx=10, pady=5)

        canvas = tk.Canvas(container, bg="#f9f9f9", highlightthickness=0)
        scrollbar = tk.Scrollbar(container, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#f9f9f9")

        def _on_frame_configure(e):
            canvas.configure(scrollregion=canvas.bbox("all"))

        scrollable_frame.bind("<Configure>", _on_frame_configure)
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # ---------------------------
        # ✅ 스크롤: 마우스휠(PC) 지원
        # ---------------------------
        def _on_mousewheel(event):
            # Windows: event.delta
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        canvas.bind("<MouseWheel>", _on_mousewheel)

        # Linux 대비(필요 시)
        canvas.bind("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        canvas.bind("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))

        # ---------------------------
        # ✅ 스크롤: 터치/마우스 드래그 (어디서든 드래그하면 스크롤)
        # ---------------------------
        def _canvas_xy(ev):
            # root 좌표를 canvas 상대좌표로 변환
            return ev.x_root - canvas.winfo_rootx(), ev.y_root - canvas.winfo_rooty()

        def _touch_scroll_start(ev):
            x, y = _canvas_xy(ev)
            canvas.scan_mark(x, y)

        def _touch_scroll_move(ev):
            x, y = _canvas_xy(ev)
            canvas.scan_dragto(x, y, gain=1)

        # 빈 공간에서 드래그해도 스크롤
        canvas.bind("<ButtonPress-1>", _touch_scroll_start)
        canvas.bind("<B1-Motion>", _touch_scroll_move)
        # 프레임 영역(버튼 사이 빈 공간)에서도 드래그해도 스크롤
        scrollable_frame.bind("<ButtonPress-1>", _touch_scroll_start)
        scrollable_frame.bind("<B1-Motion>", _touch_scroll_move)

        # --- 버튼 생성 및 숨김 로직 ---
        selected_suffixes = {}
        buttons = {}
        prod_col = self.resolve_master_col(["생산번호", "No", "No."])
        dwg_col = self.resolve_master_col(["도번", "도면", "DWG", "DRAWING"])

        if not prod_col:
            popup.destroy()
            return

        sorted_rows = matched_rows.sort_values(by=prod_col)

        def toggle_btn(suffix):
            is_selected = selected_suffixes.get(suffix, False)
            selected_suffixes[suffix] = not is_selected
            btn = buttons[suffix]
            if not is_selected:
                btn.config(bg="#0055AA", fg="white", relief="sunken")
            else:
                btn.config(bg="white", fg="black", relief="raised")

        row_idx, col_idx = 0, 0

        for _, row in sorted_rows.iterrows():
            full_no = str(row[prod_col])

            if "-" in full_no:
                suffix_only = full_no.split("-")[-1]  # "02"
                full_suffix = "-" + suffix_only       # "-02"
            else:
                continue

            # ==========================================================
            # ★ [핵심] 대칭 도번(Symmetric) 숨김 로직
            # ==========================================================
            should_hide = False

            # 1. "-00" 번은 무조건 숨김 (이미 본도에 합산됨)
            if suffix_only == "00":
                should_hide = True

            # 2. 도번 규칙에 따른 숨김 (1xx->2xx, 3xx->4xx)
            dwg_no = str(row.get(dwg_col, "") if dwg_col else "").strip()
            try:
                last_3_digits = re.findall(r"\d{3}", dwg_no)
                if last_3_digits:
                    last_part_num = int(last_3_digits[-1])
                    if 200 <= last_part_num < 300:
                        should_hide = True
                    elif 400 <= last_part_num < 500:
                        should_hide = True
            except:
                pass

            if should_hide:
                continue
            # ==========================================================

            selected_suffixes[full_suffix] = False

            btn = tk.Button(
                scrollable_frame,
                text=suffix_only,
                font=("Malgun Gothic", 22, "bold"),
                width=8,
                height=3,
                bg="white",
            )

            # ----------------------------------------------------------
            # ✅ 버튼 터치 UX 핵심:
            # - 탭(움직임 거의 없음) => toggle
            # - 드래그(일정 픽셀 이상 이동) => 스크롤만, toggle 금지
            # ----------------------------------------------------------
            def _btn_press(ev, b=btn):
                b._press_xy = (ev.x_root, ev.y_root)
                b._moved = False
                b.config(relief="sunken")
                # 버튼 위에서 드래그 시작해도 스크롤 되게
                _touch_scroll_start(ev)

            def _btn_motion(ev, b=btn):
                x0, y0 = getattr(b, "_press_xy", (ev.x_root, ev.y_root))
                if abs(ev.x_root - x0) > 8 or abs(ev.y_root - y0) > 8:
                    b._moved = True
                    _touch_scroll_move(ev)
                    return "break"  # 드래그 중 버튼 기본 동작 방지

            def _btn_release(ev, s=full_suffix, b=btn):
                b.config(relief="raised")
                if getattr(b, "_moved", False):
                    return "break"  # ✅ 드래그였으면 토글 금지
                toggle_btn(s)
                return "break"      # ✅ 중복 동작 차단

            btn.bind("<ButtonPress-1>", _btn_press)
            btn.bind("<B1-Motion>", _btn_motion)
            btn.bind("<ButtonRelease-1>", _btn_release)

            btn.grid(row=row_idx, column=col_idx, padx=15, pady=15)
            buttons[full_suffix] = btn

            col_idx += 1
            if col_idx > 3:
                col_idx = 0
                row_idx += 1

        # --- 하단 버튼 ---
        bottom_frame = tk.Frame(popup, pady=15, bg="#f0f0f0")
        bottom_frame.pack(side="bottom", fill="x")

        def on_confirm(event=None):
            canvas.unbind("<MouseWheel>")
            final_lots = [base_no + suf for suf, is_sel in selected_suffixes.items() if is_sel]

            if final_lots:
                combined_str = ", ".join(final_lots)
                self.entry_scan.delete(0, tk.END)
                self.entry_scan.insert(0, combined_str)
                popup.destroy()
                self.process_scan(None)
            else:
                popup.destroy()

        def on_cancel():
            canvas.unbind("<MouseWheel>")
            popup.destroy()

        popup.bind("<Return>", on_confirm)

        tk.Button(
            bottom_frame,
            text="선택 완료 (Enter)",
            font=("Malgun Gothic", 16, "bold"),
            bg="#0055AA",
            fg="white",
            width=20,
            height=2,
            command=on_confirm,
        ).pack(side="left", padx=30, expand=True)

        tk.Button(
            bottom_frame,
            text="취소 (Esc)",
            font=("Malgun Gothic", 16, "bold"),
            bg="#666666",
            fg="white",
            width=12,
            height=2,
            command=on_cancel,
        ).pack(side="right", padx=30, expand=True)

        popup.focus_force()

    def parse_lot_list(self, raw: str):
        raw = (raw or "").strip()
        if not raw:
            return []

        # 콤마/공백으로 토큰 분리
        tokens = re.split(r'[\s,]+', raw)
        lots = []
        for t in tokens:
            t = t.strip()
            if not t:
                continue

            # LOT|xxxx 형태면 | 뒤만 사용
            if "|" in t:
                head, tail = t.split("|", 1)
                # ★ 핵심 수정: LOT가 아닌 VEN, EMP, NG 등의 제어 QR은 철저히 무시
                if head.strip().lower() == "lot":
                    t = tail.strip()
                else:
                    continue 

            # LOT 번호에서 숫자/하이픈만 남김
            t = re.sub(r'[^0-9\-]', '', t)
            if t:
                lots.append(t)

        return lots

    def ensure_lot_ng(self, lot: str):
        lot = (lot or "").strip()
        if not lot:
            return None
        if lot not in self.ng_by_lot:
            self.ng_by_lot[lot] = {"app": 0, "dim": 0, "wel": 0, "mis": 0, "etc": 0}
        return self.ng_by_lot[lot]

    def set_active_lot(self, lot: str):
        lot = (lot or "").strip()
        if not lot:
            return
        self.ensure_lot_ng(lot)
        self.active_lot.set(lot)
        self.load_ng_vars_from_active()

    def load_ng_vars_from_active(self):
        lot = (self.active_lot.get() or "").strip()
        d = self.ng_by_lot.get(lot, None) if lot else None
        if not d:
            self.ng_appearance.set(0)
            self.ng_dimension.set(0)
            self.ng_welding.set(0)
            self.ng_missing.set(0)
            self.ng_etc.set(0)
            return

        self.ng_appearance.set(int(d.get("app", 0)))
        self.ng_dimension.set(int(d.get("dim", 0)))
        self.ng_welding.set(int(d.get("wel", 0)))
        self.ng_missing.set(int(d.get("mis", 0)))
        self.ng_etc.set(int(d.get("etc", 0)))

    def refresh_lot_order_from_current(self):
        """현재 화면에 표시된 생산번호 문자열에서 LOT 순서를 재구성"""
        lots = self.parse_lot_list(self.current_prod_no.get()) if hasattr(self, "parse_lot_list") else []
        self.lot_order = lots

        # active_lot이 목록에 있으면 그 위치로, 없으면 마지막으로
        cur = (self.active_lot.get() or "").strip()
        if cur and cur in lots:
            self.active_lot_idx = lots.index(cur)
        else:
            self.active_lot_idx = len(lots) - 1
            if self.active_lot_idx >= 0:
                self.set_active_lot(lots[self.active_lot_idx])

    def prev_active_lot(self):
        self.refresh_lot_order_from_current()
        if not self.lot_order:
            return
        self.active_lot_idx = (self.active_lot_idx - 1) % len(self.lot_order)
        self.set_active_lot(self.lot_order[self.active_lot_idx])

    def next_active_lot(self):
        self.refresh_lot_order_from_current()
        if not self.lot_order:
            return
        self.active_lot_idx = (self.active_lot_idx + 1) % len(self.lot_order)
        self.set_active_lot(self.lot_order[self.active_lot_idx])

    def inc_ng_for_active(self, defect_name: str):
        lot = (self.active_lot.get() or "").strip()
        if not lot:
            return
        d = self.ensure_lot_ng(lot)
        if not d:
            return

        if defect_name == "외관":
            d["app"] += 1
        elif defect_name == "치수":
            d["dim"] += 1
        elif defect_name == "용접":
            d["wel"] += 1
        elif defect_name == "누락":
            d["mis"] += 1
        else:  # "기타"
            d["etc"] += 1

        # ✅ 화면 반영
        self.load_ng_vars_from_active()

    
    # =================================================================
    # 7. [핵심 엔진] 스캐너 입력 처리 프로세스 (LOT 개별 분리 저장)
    # =================================================================
    def process_scan(self, event):
        try:
            raw_data = self.entry_scan.get().strip()
            if not raw_data:
                return

            now = time.time()
            if raw_data == getattr(self, "_last_scan_text", ""):
                if now - getattr(self, "_last_scan_time", 0.0) < 0.35:
                    self.entry_scan.delete(0, tk.END)
                    self.entry_scan.focus_force()
                    return

            self._last_scan_text = raw_data
            self._last_scan_time = now
            s = raw_data.strip()

            if "," in s and "|" in s:
                tokens = [x.strip() for x in s.split(",") if x.strip()]
                self.entry_scan.delete(0, tk.END)
                for t in tokens:
                    if t:
                        self.entry_scan.insert(0, t)
                        self.process_scan(None)
                        self.root.update()
                return

            # =========================================================
            # 1) 제어 QR 처리
            # =========================================================
            if "|" in s:
                parts = s.split("|", 1)
                prefix = parts[0].strip().lower()
                payload = parts[1].strip() if len(parts) > 1 else ""
                
                if len(parts) >= 2:
                    idx_str = parts[1].strip()
                    if prefix in ("ven", "emp", "ng") and idx_str.isdigit():
                        idx = int(idx_str)

                        if prefix == "ven" and 0 <= idx < len(self.vendors):
                            self.current_vendor.set(self.vendors[idx])
                            self.entry_scan.delete(0, tk.END)
                            self.flash_screen("success")
                            return

                        if prefix == "ng":
                            if not (self.active_lot.get() or "").strip():
                                messagebox.showwarning("선택 LOT 없음", "불량을 입력할 LOT를 먼저 선택하세요.")
                                self.entry_scan.delete(0, tk.END)
                                self.entry_scan.focus_force()
                                return
                            if 0 <= idx < len(self.defects):
                                dname = self.defects[idx]
                                self.inc_ng_for_active(dname)
                                self.flash_screen("success")
                            self.entry_scan.delete(0, tk.END)
                            self.entry_scan.focus_force()
                            return 

                        if prefix == "emp" and 0 <= idx < len(self.inspectors):
                            self.current_inspector.set(self.inspectors[idx])
                            self.entry_scan.delete(0, tk.END)
                            self.finalize_input()
                            return

            # =========================================================
            # 2) 6자리 숫자 입력(수기) → 파생 LOT 팝업
            # =========================================================
            if event is not None and s.isdigit() and len(s) == 6:
                if self.master_df is not None:
                    prod_col = self.resolve_master_col(["생산번호", "No", "No."])
                    if prod_col:
                        ser = self.master_df[prod_col].astype(str)
                        matched = self.master_df[ser.str.startswith(s + "-", na=False)]
                        if matched.empty:
                            matched = self.master_df[ser.str.contains(s, na=False)]
                        
                        self.entry_scan.delete(0, tk.END)
                        if not matched.empty:
                            self.open_touch_select_popup(s, matched)
                return

            # =========================================================
            # 3) LOT 입력 확인 (★ DB 잠김 강제 돌파 로직 적용 ★)
            # =========================================================
            lot_list = self.parse_lot_list(s)
            if not lot_list:
                self.entry_scan.delete(0, tk.END)
                return
            
            valid_lots = []
            duplicated_lots = []
            
            for lot in lot_list:
                # 상태 메시지를 바꾸고 self.root.update()를 쳐서 화면에 강제로 띄웁니다!
                self.set_status(f"[{lot}] DB 상태 확인 중...", "info")
                self.root.update() 

                query = "SELECT id FROM inspection_log WHERE prod_no = ?"
                
                # 0.1초 만에 튕겨져 나오도록 설정
                res = self.execute_db_query(query, (lot,), fetch_all=True, fast_fail_locked=True)
                
                if res == "LOCKED" or res is None:
                    # DB 잠김 감지 즉시 강렬한 경고 메시지 출력 및 UI 강제 갱신!
                    self.set_status(f"⚠️ DB 사용 중(잠김): [{lot}] 정보 임시 저장. 잠시 후 자동 반영됩니다.", "warn")
                    self.root.update()
                    valid_lots.append(lot)
                    
                    # 사용자가 메시지를 인지할 수 있도록 0.5초 잠깐 대기
                    time.sleep(0.5) 
                elif len(res) > 0:
                    duplicated_lots.append(lot)
                else:
                    valid_lots.append(lot)      

            self.set_status("준비")
            self.root.update()

            if duplicated_lots:
                dup_str = "\n".join(duplicated_lots)
                messagebox.showwarning("중복 스캔 방지", f"아래 생산번호는 이미 DB에 저장되어 있습니다.\n\n{dup_str}\n\n자동 제외됩니다.")
            
            lot_list = valid_lots 

            if not lot_list:
                self.entry_scan.delete(0, tk.END)
                self.entry_scan.focus_force()
                return

            if len(lot_list) >= 2:
                reviewed = self.open_bundle_review_popup(lot_list)
                if not reviewed:
                    self.entry_scan.delete(0, tk.END)
                    self.entry_scan.focus_force()
                    return
                lot_list = reviewed

            # =========================================================
            # 4) 화면 세팅
            # =========================================================
            if self.master_df is None:
                messagebox.showerror("오류", "마스터 엑셀 파일이 로드되지 않았습니다.")
                self.entry_scan.delete(0, tk.END)
                return

            col_prod = self.resolve_master_col(["생산번호", "No", "No."])
            if not col_prod:
                self.entry_scan.delete(0, tk.END)
                return
                
            col_mngr = self.resolve_master_col(["담당자"])
            col_date = self.resolve_master_col(["일자", "생산일"])
            col_cust = self.resolve_master_col(["거래처", "고객사"])
            col_dwg  = self.resolve_master_col(["도번", "도면"])
            col_name = self.resolve_master_col(["품명"])
            col_rev  = self.resolve_master_col(["REV", "rev"])
            col_qty  = self.resolve_master_col(["수량", "입고수량"])
            col_dlv  = self.resolve_master_col(["납기일", "납기"])

            current_text = self.current_prod_no.get()
            existing = [x.strip() for x in current_text.replace(',', ' ').split() if x.strip()]
            
            seen = set(existing)
            for lot in lot_list:
                if lot not in seen:
                    existing.append(lot)
                    seen.add(lot)
            self.current_prod_no.set(", ".join(existing))
            
            last_lot = lot_list[-1]
            self.set_active_lot(last_lot)

            total_qty = 0
            calculated_lots = set()

            for code in existing:
                if code in calculated_lots:
                    continue

                target = self.master_df[self.master_df[col_prod].astype(str) == code]
                if target.empty:
                    continue
                
                row = target.iloc[0]

                try:
                    if col_qty:
                        val_str = str(row.get(col_qty, '0')).replace(',', '')
                        if val_str.replace('.', '').isdigit():
                            total_qty += int(float(val_str))
                            calculated_lots.add(code)
                    
                    if col_dwg:
                        curr_dwg = str(row.get(col_dwg, "")).strip()
                        if "-" in curr_dwg:
                            parts = curr_dwg.rsplit("-", 1)
                            if len(parts) == 2 and len(parts[1]) == 3 and parts[1].isdigit():
                                prefix_d, suffix = parts[0], parts[1]
                                digit, rest = suffix[0], suffix[1:]
                                pair_map = {"1": "2", "2": "1", "3": "4", "4": "3"}
                                if digit in pair_map:
                                    pair_dwg = f"{prefix_d}-{pair_map[digit]}{rest}"
                                    lot_prefix = code.split("-")[0]
                                    partners = self.master_df[
                                        (self.master_df[col_prod].astype(str).str.contains(lot_prefix, na=False)) &
                                        (self.master_df[col_dwg].astype(str) == pair_dwg)
                                    ]
                                    if not partners.empty:
                                        p_code = str(partners.iloc[0].get(col_prod, "")).strip()
                                        if p_code and p_code not in calculated_lots:
                                            if col_qty:
                                                p_val_str = str(partners.iloc[0].get(col_qty, '0')).replace(',', '')
                                                if p_val_str.replace('.', '').isdigit():
                                                    total_qty += int(float(p_val_str))
                                                    calculated_lots.add(p_code)
                except Exception:
                    pass

                if code == last_lot:
                    def format_date(val):
                        ss = str(val).strip()
                        return ss[:10] if ss not in ("nan", "NaT", "", "-") else "-"
                    def set_lbl(lbl, val):
                        if hasattr(self, lbl): getattr(self, lbl).config(text=str(val) if val not in (None, "") else "-")
                    
                    set_lbl('lbl_cust_val', row.get(col_cust, '-') if col_cust else "-")
                    set_lbl('lbl_mngr_val', row.get(col_mngr, '-') if col_mngr else "-")
                    set_lbl('lbl_dwg_val',  row.get(col_dwg,  '-') if col_dwg  else "-")
                    set_lbl('lbl_name_val', row.get(col_name, '-') if col_name else "-")
                    set_lbl('lbl_rev_val',  row.get(col_rev,  '-') if col_rev  else "-")
                    set_lbl('lbl_date_val', format_date(row.get(col_date, '-')) if col_date else "-")
                    set_lbl('lbl_dlv_val',  format_date(row.get(col_dlv,  '-')) if col_dlv  else "-")

            self.current_receive_qty.set(total_qty)
            self.entry_scan.delete(0, tk.END)
            self.flash_screen("success")
            return

        except Exception as e:
            print(f"스캔 오류 발생: {e}")
            self.entry_scan.delete(0, tk.END)
            return

    def _global_scanner_hook(self):
        """백그라운드에서 모든 키보드 입력을 감시하는 함수"""
        try:
            keyboard.on_press(self._on_key_press)
            keyboard.wait()
        except Exception as e:
            print("키보드 후킹 오류 (관리자 권한 필요할 수 있음):", e)

    def _on_key_press(self, event):
        now = time.time()
        # 사람이 직접 치는 속도보다 빠르면 스캐너로 간주
        if hasattr(self, 'last_key_time') and now - self.last_key_time > 0.05:
            self.barcode_buffer = []
        self.last_key_time = now

        if event.name == 'enter':
            if len(self.barcode_buffer) >= 4:
                scanned_str = "".join(self.barcode_buffer)
                
                # ★ [핵심] 여러 번 들어오는 스캔 데이터를 리스트에 보관
                if not hasattr(self, 'batch_scan_list'):
                    self.batch_scan_list = []
                self.batch_scan_list.append(scanned_str)
                
                # 0.2초 이내에 다음 엔터가 들어오면 타이머를 리셋하고 다시 기다림
                if hasattr(self, 'scan_timer'):
                    self.root.after_cancel(self.scan_timer)
                self.scan_timer = self.root.after(200, self._process_batch_scans)
                
            self.barcode_buffer = []
        elif event.name == 'space':
            self.barcode_buffer.append(' ')
        elif len(event.name) == 1:
            self.barcode_buffer.append(event.name)

    def _process_batch_scans(self):
        """0.2초 동안 모인 모든 바코드 데이터를 콤마로 연결해 한 번에 전달"""
        if not hasattr(self, 'batch_scan_list') or not self.batch_scan_list:
            return
            
        combined_str = ", ".join(self.batch_scan_list) # 묶음 처리용 콤마 연결
        self.batch_scan_list = []
        self.root.after(0, self._bring_to_front_and_scan, combined_str)

    def _bring_to_front_and_scan(self, scanned_str):
        # 실행창 자동 전환(활성화) 로직
        self.root.attributes('-topmost', True)
        self.root.deiconify() 
        self.root.lift()
        self.root.focus_force()
        self.root.attributes('-topmost', False)
        
        # 입력창에 묶인 문자열 세팅
        self.entry_scan.delete(0, tk.END)
        self.entry_scan.insert(0, scanned_str)
        
        # 가짜 이벤트를 넘겨서 process_scan이 '다중 입력'으로 인식하게 함
        class DummyEvent: pass
        self.process_scan(DummyEvent())

    def auto_adjust_columns(self):
        """글자 길이를 측정하여 열 너비를 자동으로 맞추는 마법의 함수"""
        # 현재 표에 설정된 폰트 크기와 동일한 측정기 생성
        measure_font = tkfont.Font(family="Malgun Gothic", size=11)
        
        for col in self.tree["columns"]:
            if col == "ID": continue # 숨긴 컬럼은 무시
            
            # 1. 헤더(제목) 글자 길이 측정 (+ 여백 20px)
            max_width = measure_font.measure(col) + 20
            
            # 2. 표에 입력된 모든 데이터의 글자 길이를 측정하여 가장 긴 놈 찾기
            for item in self.tree.get_children():
                val = self.tree.set(item, col)
                if val:
                    val_width = measure_font.measure(str(val)) + 30 # 여백 30px
                    if val_width > max_width:
                        max_width = val_width
            
            # 3. 너무 넓어지는 것을 방지 (최대 350px로 제한)
            if max_width > 350:
                max_width = 350
                
            # 4. 가장 긴 길이에 맞춰 해당 열 너비 적용
            self.tree.column(col, width=max_width)
        
    def resolve_master_col(self, candidates):
        """마스터 엑셀에서 후보 이름(예: No, 생산번호 등)에 해당하는 실제 컬럼명을 찾아 반환"""
        if self.master_df is None:
            return None

        def norm(x):
            # 공백/특수문자 제거하고 비교 (No / No. / 생산번호 모두 잡기)
            return re.sub(r'[^0-9a-zA-Z가-힣]', '', str(x)).lower()

        wants = [norm(c) for c in candidates]
        for col in self.master_df.columns:
            n = norm(col)
            for w in wants:
                if w and w == n:
                    return col
        # 완전 일치가 없으면 포함 매칭도 시도
        for col in self.master_df.columns:
            n = norm(col)
            for w in wants:
                if w and w in n:
                    return col
        return None
    def prev_lot(self):
        """Active LOT를 이전 LOT로 이동"""
        lots = self._get_current_lots() if hasattr(self, "_get_current_lots") else \
            [x.strip() for x in (self.current_prod_no.get() or "").split(",") if x.strip()]

        if not lots:
            return

        active = (self.active_lot.get() or "").strip() if hasattr(self, "active_lot") else ""
        if active not in lots:
            # 정책: 없으면 마지막 LOT로 맞춤
            self.set_active_lot(lots[-1])
            return

        i = lots.index(active)
        new_i = (i - 1) % len(lots)
        self.set_active_lot(lots[new_i])

    def next_lot(self):
        """Active LOT를 다음 LOT로 이동"""
        lots = self._get_current_lots() if hasattr(self, "_get_current_lots") else \
            [x.strip() for x in (self.current_prod_no.get() or "").split(",") if x.strip()]

        if not lots:
            return

        active = (self.active_lot.get() or "").strip() if hasattr(self, "active_lot") else ""
        if active not in lots:
            self.set_active_lot(lots[-1])
            return

        i = lots.index(active)
        new_i = (i + 1) % len(lots)
        self.set_active_lot(lots[new_i])

    def open_bundle_review_popup(self, lot_list):
        """다중 생산번호 인식 시, 목록 확인/삭제 후 확정하는 팝업"""
        lot_list = [str(x).strip() for x in (lot_list or []) if str(x).strip()]
        if len(lot_list) < 2:
            return None

        popup = tk.Toplevel(self.root)
        popup.title("다중 생산번호 확인")
        popup.transient(self.root)
        popup.grab_set()

        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        w, h = 520, 520
        x = (sw - w) // 2
        y = (sh - h) // 2
        popup.geometry(f"{w}x{h}+{x}+{y}")

        tk.Label(
            popup,
            text="다중 생산번호가 인식되었습니다.\n확인 후 [적용]을 누르세요.",
            font=("Malgun Gothic", 16, "bold"),
            pady=10,
        ).pack(fill="x")

        # 목록 영역
        list_frame = tk.Frame(popup)
        list_frame.pack(fill="both", expand=True, padx=15, pady=10)

        lb = tk.Listbox(list_frame, font=("Arial", 16), selectmode="extended")
        sb = tk.Scrollbar(list_frame, orient="vertical", command=lb.yview)
        lb.configure(yscrollcommand=sb.set)

        lb.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # ----------------------------------------------------------
        # ✅ 터치 드래그 스크롤 + "선택 꼬임" 방지
        # - 탭: 기본 선택 동작 유지
        # - 드래그: 스크롤만 + 선택은 원복(가능한 한)
        # ----------------------------------------------------------
        def _lb_touch_start(e):
            lb._drag_y = e.y_root
            lb._dragging = False
            lb._sel_before = lb.curselection()

        def _lb_touch_move(e):
            dy = e.y_root - getattr(lb, "_drag_y", e.y_root)
            if abs(dy) > 10:
                lb._dragging = True
                direction = -1 if dy > 0 else 1
                lb.yview_scroll(direction, "units")
                lb._drag_y = e.y_root
                return "break"  # ✅ 드래그 중 기본 선택/드래그선택 동작 차단

        def _lb_touch_release(e):
            if getattr(lb, "_dragging", False):
                # 드래그였으면 선택을 최대한 원복(선택 꼬임 방지)
                lb.selection_clear(0, tk.END)
                for i in getattr(lb, "_sel_before", ()):
                    lb.selection_set(i)
                lb._dragging = False
                return "break"

        lb.bind("<ButtonPress-1>", _lb_touch_start)
        lb.bind("<B1-Motion>", _lb_touch_move)
        lb.bind("<ButtonRelease-1>", _lb_touch_release)

        # 마우스 휠도 지원
        lb.bind("<MouseWheel>", lambda e: lb.yview_scroll(int(-1 * (e.delta / 120)), "units"))
        lb.bind("<Button-4>", lambda e: lb.yview_scroll(-1, "units"))
        lb.bind("<Button-5>", lambda e: lb.yview_scroll(1, "units"))

        for lot in lot_list:
            lb.insert(tk.END, lot)

        # 버튼 영역
        btn_frame = tk.Frame(popup, pady=10)
        btn_frame.pack(fill="x")

        def delete_selected():
            sel = list(lb.curselection())
            if not sel:
                return
            for i in reversed(sel):
                lb.delete(i)

        def apply_and_close():
            popup.final_lots = [lb.get(i) for i in range(lb.size())]
            popup.destroy()

        def cancel_and_close():
            popup.final_lots = None
            popup.destroy()

        tk.Button(
            btn_frame, text="선택 삭제", font=("Malgun Gothic", 12, "bold"), width=10, command=delete_selected
        ).pack(side="left", padx=10)

        tk.Button(
            btn_frame, text="취소", font=("Malgun Gothic", 12, "bold"), width=10, command=cancel_and_close
        ).pack(side="right", padx=10)

        tk.Button(
            btn_frame, text="적용", font=("Malgun Gothic", 12, "bold"),
            width=10, bg="#0055AA", fg="white", command=apply_and_close
        ).pack(side="right", padx=10)

        popup.bind("<Escape>", lambda e: cancel_and_close())
        popup.bind("<Return>", lambda e: apply_and_close())

        popup.wait_window()
        return getattr(popup, "final_lots", None)


    def apply_lot_list_to_screen(self, lot_list):
        """lot_list를 화면 누적(유니크) + active 지정까지 처리"""
        lot_list = [str(x).strip() for x in (lot_list or []) if str(x).strip()]
        if not lot_list:
            return

        current_text = self.current_prod_no.get()
        existing = [x.strip() for x in current_text.replace(',', ' ').split() if x.strip()]

        seen = set(existing)
        for lot in lot_list:
            if lot not in seen:
                existing.append(lot)
                seen.add(lot)

        self.current_prod_no.set(", ".join(existing))

        # 마지막 LOT를 active로
        self.set_active_lot(lot_list[-1])
        self.update_prod_no_display()
    
    def update_prod_no_display(self):
        lots = self.parse_lot_list(self.current_prod_no.get()) if hasattr(self, "parse_lot_list") else \
            [x.strip() for x in (self.current_prod_no.get() or "").replace(",", " ").split() if x.strip()]

        if not lots:
            self.current_prod_no_display.set("")
            return

        if len(lots) == 1:
            self.current_prod_no_display.set(lots[0])
            return

        # ✅ 첫 LOT만 보여주고 나머지는 "외 N종"
        head = lots[0]
        rest = len(lots) - 1
        self.current_prod_no_display.set(f"{head} 외 {rest}종")

    def reset_paging(self):
        """필터/DB변경/삭제/추가 후 처음 페이지로"""
        self.page_offset = 0

    def next_page(self):
        self.page_offset += self.page_size
        self.update_log_view()

    def prev_page(self):
        self.page_offset = max(0, self.page_offset - self.page_size)
        self.update_log_view()

    def load_more(self):
        self.page_size += 100
        self.update_log_view()

    def _get_local_queue_path(self):
        base = os.environ.get("LOCALAPPDATA", BASE_DIR)
        d = os.path.join(base, "iPMS", "queue")
        os.makedirs(d, exist_ok=True)
        return os.path.join(d, "inspection_queue.jsonl")

    def _get_client_id(self):
        # PC 고유 식별(간단/충분)
        try:
            host = socket.gethostname()
        except:
            host = "unknown"
        user = os.environ.get("USERNAME", "user")
        return f"{host}_{user}"

    def _enqueue_ops(self, ops):
        """
        ops: [{"query": "...", "params": [...], "txid": "..."}...]
        """
        path = self._get_local_queue_path()
        try:
            with open(path, "a", encoding="utf-8") as f:
                for op in ops:
                    f.write(json.dumps(op, ensure_ascii=False) + "\n")
            return True
        except Exception as e:
            print("QUEUE WRITE ERROR:", e)
            return False

    def _read_queue_ops(self):
        path = self._get_local_queue_path()
        if not os.path.exists(path):
            return []
        ops = []
        try:
            with open(path, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if not line:
                        continue
                    try:
                        ops.append(json.loads(line))
                    except:
                        pass
        except Exception as e:
            print("QUEUE READ ERROR:", e)
        return ops

    def _rewrite_queue_ops(self, ops):
        path = self._get_local_queue_path()
        try:
            if not ops:
                # 비우기
                if os.path.exists(path):
                    os.remove(path)
                return True
            with open(path, "w", encoding="utf-8") as f:
                for op in ops:
                    f.write(json.dumps(op, ensure_ascii=False) + "\n")
            return True
        except Exception as e:
            print("QUEUE REWRITE ERROR:", e)
            return False

    def _flush_queue_once(self):
        ops = self._read_queue_ops()
        if not ops:
            return 0

        remain = []
        done = 0
        for op in ops:
            q = op.get("query", "")
            params = op.get("params", [])
            # 큐 플러시도 락이면 남겨둠
            ok = self.execute_db_query(q, tuple(params), retries=5, timeout=5, fast_fail_locked=False)
            if ok is True:
                done += 1
            else:
                remain.append(op)

        self._rewrite_queue_ops(remain)
        return done

    def _queue_worker(self):
        # 주기적으로 큐 flush
        while True:
            try:
                done = self._flush_queue_once()
                if done > 0:
                    pending = len(self._read_queue_ops())
                    self.root.after(0, lambda: self.set_status(
                        f"대기열 {done}건 DB 반영 완료 (잔여 {pending}건)", "info", 4000
                    ))
                    # 로그 뷰도 최신화 (무거우면 주석)
                    self.root.after(50, self.update_log_view)
            except Exception as e:
                print("QUEUE WORKER ERROR:", e)
            time.sleep(1.0)
    
    def set_status(self, msg: str, level: str = "info", auto_clear_ms: int = 0):
        """
        level: info / warn / error
        auto_clear_ms: 0이면 유지, 값이 있으면 해당 ms 후 '준비'로 복귀
        """
        prefix = {"info": "ℹ ", "warn": "⚠ ", "error": "⛔ "}.get(level, "")
        self.status_var.set(prefix + msg)

        if auto_clear_ms and auto_clear_ms > 0:
            self.root.after(auto_clear_ms, lambda: self.status_var.set("준비"))

    def append_status(self, msg: str):
        cur = self.status_var.get().strip()
        if not cur or cur == "준비":
            self.status_var.set(msg)
        else:
            self.status_var.set(cur + " | " + msg)
            
if __name__ == "__main__":
    root = tk.Tk()
    app = InspectionScannerApp(root)
    root.mainloop()