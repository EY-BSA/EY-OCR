import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import os
from datetime import datetime
import threading
from copy import copy
import json
import re
import warnings
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
import openpyxl.utils

try:
    import python_calamine
    READ_ENGINE = 'calamine'
except ImportError:
    READ_ENGINE = 'openpyxl'

warnings.filterwarnings('ignore', category=FutureWarning)

class FinancialMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("금융조회서 잔액명세서 병합 프로그램")
        self.root.geometry("950x700")
        
        self.base_path = None
        self.template_file = None
        
        self.history_file = None
        self.merged_dates = set()
        
        self.header_cache = None
        
        # Sheet 구분 정보 캐시
        self.sheet_divisions = None
        
        style = ttk.Style()
        style.theme_use('clam')
        
        title_frame = tk.Frame(root, bg="#0066cc", height=60)
        title_frame.pack(fill="x")
        title_label = tk.Label(
            title_frame, 
            text="금융조회서 잔액명세서 병합 프로그램",
            font=("맑은 고딕", 16, "bold"),
            bg="#0066cc",
            fg="white"
        )
        title_label.pack(pady=15)
        
        self.tab_control = ttk.Notebook(root)
        
        self.tab1 = ttk.Frame(self.tab_control)
        self.tab_control.add(self.tab1, text="Step 1: 일자별 파일 취합")
        self.create_tab1()
        
        self.tab2 = ttk.Frame(self.tab_control)
        self.tab_control.add(self.tab2, text="Step 2: 마스터 파일 생성")
        self.create_tab2()
        
        self.tab3 = ttk.Frame(self.tab_control)
        self.tab_control.add(self.tab3, text="Step 3: 조건별 추출")
        self.create_tab3()
        
        self.tab_control.pack(expand=1, fill="both", padx=10, pady=10)
        
        status_text = f"준비됨"
        self.status_bar = tk.Label(
            root, 
            text=status_text, 
            bd=1, 
            relief=tk.SUNKEN, 
            anchor=tk.W,
            font=("맑은 고딕", 9),
            fg="blue" if READ_ENGINE == 'calamine' else "black"
        )
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)
    
    def load_merge_history(self):
        if self.history_file and os.path.exists(self.history_file):
            try:
                with open(self.history_file, 'r', encoding='utf-8') as f:
                    return set(json.load(f))
            except:
                return set()
        return set()
    
    def save_merge_history(self):
        if self.history_file:
            try:
                with open(self.history_file, 'w', encoding='utf-8') as f:
                    json.dump(list(self.merged_dates), f)
            except:
                pass
    
    def reset_merge_history(self):
        if messagebox.askyesno("확인", "병합 이력을 초기화하시겠습니까?\n(모든 일자를 다시 선택할 수 있게 됩니다)"):
            self.merged_dates.clear()
            self.save_merge_history()
            self.refresh_date_list()
            messagebox.showinfo("완료", "병합 이력이 초기화되었습니다.")
    
    def create_tab1(self):
        frame = ttk.LabelFrame(self.tab1, text="일자별 엑셀 파일 취합 (회사별 폴더 자동 병합)", padding=15)
        frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        ttk.Label(frame, text="일자 폴더:", font=("맑은 고딕", 9, "bold")).grid(row=0, column=0, sticky="w", pady=5)
        self.date_folder_entry = ttk.Entry(frame, width=60, font=("맑은 고딕", 9))
        self.date_folder_entry.grid(row=0, column=1, padx=5, pady=5, sticky="ew")
        ttk.Button(frame, text="폴더 선택", command=self.browse_date_folder, width=12).grid(row=0, column=2, padx=7, pady=5)
        
        ttk.Label(frame, text="예: 0106_A, 0107_A 폴더를 직접 선택", font=("맑은 고딕", 8), foreground="gray").grid(row=1, column=1, sticky="w", padx=5)
        
        ttk.Label(frame, text="진행 상태:", font=("맑은 고딕", 9, "bold")).grid(row=2, column=0, sticky="w", pady=(15, 5))
        self.progress1 = ttk.Progressbar(frame, mode='determinate', length=400)
        self.progress1.grid(row=2, column=1, columnspan=2, sticky="ew", padx=(5,5), pady=(15, 5))
        
        self.progress1_label = tk.Label(frame, text="", font=("맑은 고딕", 8), foreground="blue", bg="#dadada")
        self.progress1_label.grid(row=3, column=1, sticky="w", padx=5)
        
        button_frame1 = tk.Frame(frame)
        button_frame1.grid(row=4, column=0, columnspan=3, pady=30)
        ttk.Button(
            button_frame1, 
            text="일자별 취합 실행", 
            command=self.merge_daily_files,
            width=30
        ).pack()
        
        frame.grid_columnconfigure(1, weight=1)
    
    def create_tab2(self):
        frame = ttk.LabelFrame(self.tab2, text="일자별 파일을 마스터 파일로 병합 (중복 방지)", padding=15)
        frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        ttk.Label(frame, text="취합 파일 경로:", font=("맑은 고딕", 9, "bold")).grid(row=0, column=0, sticky="w", pady=5)
        self.master_input_entry = ttk.Entry(frame, width=60, font=("맑은 고딕", 9))
        self.master_input_entry.grid(row=0, column=1, padx=(3,5), pady=5, sticky="ew")
        ttk.Button(frame, text="경로 선택", command=lambda: self.browse_folder(self.master_input_entry), width=12).grid(row=0, column=2, pady=5)
        
        ttk.Label(frame, text="병합할 일자:", font=("맑은 고딕", 9, "bold")).grid(row=1, column=0, sticky="nw", pady=5)
        
        dates_frame = tk.Frame(frame, bg="#f0f0f0")
        dates_frame.grid(row=1, column=1, sticky="ew", padx=5, pady=5)
        
        refresh_frame = tk.Frame(dates_frame, bg="#f0f0f0")
        refresh_frame.pack(anchor="w", pady=(0, 5))
        ttk.Button(refresh_frame, text="일자 목록 새로고침", command=self.refresh_date_list, width=20).pack(side=tk.LEFT)
        tk.Label(refresh_frame, text="(병합 파일 자동 감지)", font=("맑은 고딕", 8), foreground="gray", bg="#f0f0f0").pack(side=tk.LEFT, padx=5)
        
        list_frame = tk.Frame(dates_frame, relief=tk.SUNKEN, borderwidth=1)
        list_frame.pack(fill="both", expand=True)
        
        scrollbar = tk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.dates_listbox = tk.Listbox(list_frame, selectmode=tk.MULTIPLE, height=6, 
                                        yscrollcommand=scrollbar.set, font=("맑은 고딕", 9))
        self.dates_listbox.pack(side=tk.LEFT, fill="both", expand=True)
        scrollbar.config(command=self.dates_listbox.yview)
        
        select_frame = tk.Frame(dates_frame, bg="#f0f0f0")
        select_frame.pack(anchor="w", pady=(5, 0))
        ttk.Button(select_frame, text="전체 선택", command=self.select_all_dates, width=12).pack(side=tk.LEFT, padx=2)
        ttk.Button(select_frame, text="전체 해제", command=self.deselect_all_dates, width=12).pack(side=tk.LEFT, padx=2)
        
        self.merged_info_label = tk.Label(dates_frame, text="", font=("맑은 고딕", 8), foreground="red", bg="#f0f0f0")
        self.merged_info_label.pack(anchor="w", pady=(5, 0))
        
        ttk.Label(frame, text="중복 방지: 이미 마스터에\n포함된 일자는 자동 제외", 
                 font=("맑은 고딕", 8), foreground="blue").grid(row=1, column=2, sticky="nw", pady=5)
        
        ttk.Label(frame, text="분할 기준 (행):", font=("맑은 고딕", 9, "bold")).grid(row=2, column=0, sticky="w", pady=5)
        self.split_entry = ttk.Entry(frame, width=20, font=("맑은 고딕", 9))
        self.split_entry.grid(row=2, column=1, sticky="w", padx=5, pady=5)
        self.split_entry.insert(0, "300000")
        ttk.Label(frame, text="기본값: 300,000", font=("맑은 고딕", 9), foreground="gray").grid(row=2, column=2, sticky="w")
        
        ttk.Label(frame, text="출력 경로:", font=("맑은 고딕", 9, "bold")).grid(row=3, column=0, sticky="w", pady=5)
        self.output2_entry = ttk.Entry(frame, width=60, font=("맑은 고딕", 9))
        self.output2_entry.grid(row=3, column=1, padx=5, pady=5, sticky="ew")
        ttk.Button(frame, text="경로 선택", command=lambda: self.browse_output(self.output2_entry), width=12).grid(row=3, column=2, pady=5)
        
        ttk.Label(frame, text="진행 상태:", font=("맑은 고딕", 9, "bold")).grid(row=4, column=0, sticky="w", pady=5)
        self.progress2 = ttk.Progressbar(frame, mode='determinate', length=400)
        self.progress2.grid(row=4, column=1, columnspan=2, sticky="ew", padx=(5,13), pady=5)
        
        self.progress2_label = tk.Label(frame, text="", font=("맑은 고딕", 8), foreground="blue", bg="#dadada")
        self.progress2_label.grid(row=5, column=1, sticky="w", padx=5)
        
        button_frame2 = tk.Frame(frame, bg="#dadada")
        button_frame2.grid(row=6, column=0, columnspan=3, pady=15)
        ttk.Button(
            button_frame2, 
            text="마스터 파일 생성", 
            command=self.create_master_file,
            width=30
        ).pack(side=tk.LEFT, padx=5)
        ttk.Button(
            button_frame2, 
            text="병합 이력 초기화", 
            command=self.reset_merge_history,
            width=20
        ).pack(side=tk.LEFT, padx=5)
        
        frame.grid_columnconfigure(1, weight=1)
    
    def create_tab3(self):
        frame = ttk.LabelFrame(self.tab3, text="Engagement Code별, 변환일별 추출", padding=15)
        frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        ttk.Label(frame, text="마스터 파일 폴더:", font=("맑은 고딕", 9, "bold")).grid(row=0, column=0, sticky="w", pady=5)
        self.master_folder_entry = ttk.Entry(frame, width=60, font=("맑은 고딕", 9))
        self.master_folder_entry.grid(row=0, column=1, padx=5, pady=5, sticky="ew")
        ttk.Button(frame, text="폴더 선택", command=self.browse_master_folder, width=12).grid(row=0, column=2, pady=5)
        ttk.Label(frame, text="Master 파일들이 있는 폴더", font=("맑은 고딕", 8), foreground="gray").grid(row=1, column=1, sticky="w", padx=5)
        
        ttk.Label(frame, text="Engagement Code:", font=("맑은 고딕", 9, "bold")).grid(row=2, column=0, sticky="w", pady=5)
        self.eng_code_entry = ttk.Entry(frame, width=60, font=("맑은 고딕", 9))
        self.eng_code_entry.grid(row=2, column=1, padx=5, pady=5, sticky="ew")
        ttk.Label(frame, text="여러 개는 쉼표로 구분 (예: ENG001,ENG002)", font=("맑은 고딕", 8), foreground="gray").grid(row=2, column=2, sticky="w")
        
        ttk.Label(frame, text="변환일:", font=("맑은 고딕", 9, "bold")).grid(row=3, column=0, sticky="w", pady=5)
        self.conv_date_entry = ttk.Entry(frame, width=60, font=("맑은 고딕", 9))
        self.conv_date_entry.grid(row=3, column=1, padx=5, pady=5, sticky="ew")
        ttk.Label(frame, text="선택사항 (예: 2025-01-01)", font=("맑은 고딕", 8), foreground="gray").grid(row=3, column=2, sticky="w")
        
        ttk.Label(frame, text="출력 경로:", font=("맑은 고딕", 9, "bold")).grid(row=4, column=0, sticky="w", pady=5)
        self.output3_entry = ttk.Entry(frame, width=60, font=("맑은 고딕", 9))
        self.output3_entry.grid(row=4, column=1, padx=5, pady=5, sticky="ew")
        ttk.Button(frame, text="경로 선택", command=lambda: self.browse_output(self.output3_entry), width=12).grid(row=4, column=2, pady=5)
        
        ttk.Label(frame, text="진행 상태:", font=("맑은 고딕", 9, "bold")).grid(row=5, column=0, sticky="w", pady=(15,5))
        self.progress3 = ttk.Progressbar(frame, mode='determinate', length=400)
        self.progress3.grid(row=5, column=1, columnspan=2, sticky="ew", padx=(5,14), pady=(15,5))
        
        self.progress3_label = tk.Label(frame, text="", font=("맑은 고딕", 8), foreground="blue", bg="#dadada")
        self.progress3_label.grid(row=6, column=1, sticky="w", padx=5)
        
        button_frame3 = tk.Frame(frame, bg="#dadada")
        button_frame3.grid(row=7, column=0, columnspan=3, pady=30)
        ttk.Button(
            button_frame3, 
            text="Result 추출", 
            command=self.extract_by_condition,
            width=20
        ).pack(side=tk.LEFT, padx=5)
        ttk.Button(
            button_frame3, 
            text="Sheet 분할 추출", 
            command=self.extract_and_split_sheets,
            width=20
        ).pack(side=tk.LEFT, padx=5)
        
        frame.grid_columnconfigure(1, weight=1)
    
    def browse_date_folder(self):
        initial_dir = self.base_path if self.base_path else os.path.expanduser("~")
        folder = filedialog.askdirectory(initialdir=initial_dir, title="일자 폴더 선택")
        if folder:
            self.date_folder_entry.delete(0, tk.END)
            self.date_folder_entry.insert(0, folder)
            
            self.base_path = os.path.dirname(folder)
            
            self.template_file = os.path.join(self.base_path, "금융조회서_잔액명세서_형식_v6.xlsx")
            
            self.history_file = os.path.join(self.base_path, ".merge_history.json")
            self.merged_dates = self.load_merge_history()
            
            self.master_input_entry.delete(0, tk.END)
            self.master_input_entry.insert(0, self.base_path)
            
            self.output2_entry.delete(0, tk.END)
            self.output2_entry.insert(0, self.base_path)
            
            self.master_folder_entry.delete(0, tk.END)
            self.master_folder_entry.insert(0, self.base_path)
            
            self.output3_entry.delete(0, tk.END)
            self.output3_entry.insert(0, self.base_path)
            
            self.refresh_date_list()
            
            self.update_status(f"기본 경로 설정됨: {self.base_path}")
    
    def browse_folder(self, entry_widget):
        initial_dir = self.base_path if self.base_path else os.path.expanduser("~")
        folder = filedialog.askdirectory(initialdir=initial_dir)
        if folder:
            entry_widget.delete(0, tk.END)
            entry_widget.insert(0, folder)
    
    def browse_output(self, entry_widget):
        initial_dir = self.base_path if self.base_path else os.path.expanduser("~")
        folder = filedialog.askdirectory(initialdir=initial_dir)
        if folder:
            entry_widget.delete(0, tk.END)
            entry_widget.insert(0, folder)
    
    def browse_master_folder(self):
        initial_dir = self.base_path if self.base_path else os.path.expanduser("~")
        folder = filedialog.askdirectory(initialdir=initial_dir, title="마스터 파일이 있는 폴더 선택")
        if folder:
            self.master_folder_entry.delete(0, tk.END)
            self.master_folder_entry.insert(0, folder)
    
    def refresh_date_list(self):
        if not self.base_path:
            return
            
        input_path = self.master_input_entry.get()
        if not input_path or not os.path.exists(input_path):
            return
        
        self.dates_listbox.delete(0, tk.END)
        
        dates = []
        try:
            for folder_name in os.listdir(input_path):
                folder_path = os.path.join(input_path, folder_name)
                if os.path.isdir(folder_path) and not folder_name.startswith('.'):
                    for file in os.listdir(folder_path):
                        if file.endswith('.xlsx') and not file.startswith('~$'):
                            dates.append(folder_name)
                            break
        except:
            pass
        
        dates = sorted(set(dates))
        
        for date in dates:
            display_text = date
            if date in self.merged_dates:
                display_text += " (이미 병합됨)"
            self.dates_listbox.insert(tk.END, display_text)
            
            if date in self.merged_dates:
                self.dates_listbox.itemconfig(tk.END, foreground="gray")
        
        if self.merged_dates:
            self.merged_info_label.config(text=f"이미 병합된 일자: {', '.join(sorted(self.merged_dates))}")
        else:
            self.merged_info_label.config(text="")
    
    def select_all_dates(self):
        self.dates_listbox.selection_clear(0, tk.END)
        for i in range(self.dates_listbox.size()):
            item = self.dates_listbox.get(i)
            date = item.split()[0]
            if date not in self.merged_dates:
                self.dates_listbox.selection_set(i)
    
    def deselect_all_dates(self):
        self.dates_listbox.selection_clear(0, tk.END)
    
    def update_status(self, message):
        self.status_bar.config(text=message)
        self.root.update()

    def normalize_date_column(self, df):
        """변환일 칼럼의 날짜를 YYYY-MM-DD 형식으로 정규화"""
        if '변환일' not in df.columns:
            return df
        
        def format_date(val):
            if pd.isna(val) or val == '' or val == 'None':
                return None
            try:
                if isinstance(val, datetime):
                    return val.strftime('%Y-%m-%d')
                elif isinstance(val, str):
                    val = val.strip()
                    if len(val) == 10 and val[4] == '-' and val[7] == '-':
                        return val
                    else:
                        parsed = pd.to_datetime(val, errors='coerce')
                        if pd.notna(parsed):
                            return parsed.strftime('%Y-%m-%d')
                        return val
                else:
                    parsed = pd.to_datetime(val, errors='coerce')
                    if pd.notna(parsed):
                        return parsed.strftime('%Y-%m-%d')
                    return str(val)
            except:
                return str(val) if val else None
        
        df['변환일'] = df['변환일'].apply(format_date)
        return df
    
    def convert_columns_to_numeric(self, df):
        """지정된 열들을 숫자 타입으로 변환"""
        # 변환할 열 정의 (열 문자 기준) - V6 업데이트: 48개 컬럼 (A~R 구분 전체)
        numeric_columns = [
            'M', 'O', 'P', 'W', 'Y', 'AA', 'AC', 'AG', 'AI', 'AJ', 'AL', 'AQ', 'AU', 'AW', 'AZ',
            'BF', 'BH', 'BI', 'BR', 'BT', 'BV', 'BX', 'BZ', 'CB', 'CD', 'CF', 'CK', 'CU',
            'DC', 'DK', 'DM', 'DP', 'DT', 'DV', 'DX', 'EB', 'ED', 'EL', 'EN', 'EP', 'EW', 'EY',
            'FE', 'FG', 'FJ', 'FL', 'FQ', 'FT'
        ]
        
        def clean_and_convert(val):
            """문자열 값을 숫자로 변환"""
            if pd.isna(val) or val == '' or str(val).strip() == '':
                return None
            
            try:
                str_val = str(val).strip()
                
                # 괄호로 묶인 음수 처리
                is_negative = False
                if str_val.startswith('(') and str_val.endswith(')'):
                    is_negative = True
                    str_val = str_val[1:-1].strip()
                
                # 쉼표 제거
                str_val = str_val.replace(',', '')
                
                # 빈 문자열 체크
                if not str_val or str_val.lower() in ['nan', 'none']:
                    return None
                
                # 숫자로 변환
                num_val = float(str_val)
                if is_negative:
                    num_val = -num_val
                
                return num_val
            except:
                return val  # 변환 실패시 원본 반환
        
        # 열 인덱스를 열 이름으로 변환
        col_names = df.columns.tolist()
        
        for col_letter in numeric_columns:
            try:
                col_idx = column_index_from_string(col_letter) - 1  # 0-based
                if col_idx < len(col_names):
                    col_name = col_names[col_idx]
                    # 숫자로 변환
                    df[col_name] = df[col_name].apply(clean_and_convert)
            except Exception as e:
                continue
        
        return df
    
    def apply_number_formats(self, ws, start_row, column_formats, division_info=None):
        """특정 열에 숫자 포맷 적용 (값은 이미 숫자로 변환됨)
        
        Args:
            ws: 워크시트 객체
            start_row: 시작 행 (보통 4 또는 5)
            column_formats: 열 문자(M, O, P 등)와 포맷 형식의 딕셔너리
            division_info: division 정보 (split 시트용, start_col과 end_col 포함)
                          이 값이 있으면 열 위치를 재계산하여 적용
        """
        for row_idx in range(start_row, ws.max_row + 1):
            for col_letter, format_type in column_formats.items():
                try:
                    col_idx = column_index_from_string(col_letter)
                    
                    if division_info:
                        # Split 시트의 경우: 열 위치 재계산
                        # 원본 시트의 열 위치가 division 범위에 포함되는지 확인
                        div_start = division_info['start_col']
                        div_end = division_info['end_col']
                        
                        if col_idx < div_start or col_idx > div_end:
                            # 이 포맷이 현재 division에 포함되지 않으면 스킵
                            continue
                        
                        # 원본에서의 상대 위치 계산
                        # 예: M열(13)이 division A의 시작이 M열이면, split 시트에서는 F열(6) + offset
                        offset = col_idx - div_start
                        new_col_idx = 6 + offset  # F열(6)부터 데이터 시작
                        cell = ws.cell(row_idx, new_col_idx)
                    else:
                        # Total 시트의 경우: 원래대로
                        cell = ws.cell(row_idx, col_idx)
                    
                    # 값이 숫자인 경우에만 포맷 적용
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = format_type
                    else:
                        # 문자열로 저장된 숫자도 포맷 적용 시도
                        try:
                            if cell.value and str(cell.value).strip():
                                # 숫자 문자열을 float로 변환하여 포맷만 적용
                                cell.number_format = format_type
                        except:
                            pass
                        
                except Exception as e:
                    continue
    
    def auto_fit_columns_xlsxwriter(self, worksheet, df, header_cache=None, start_row=3):
        """xlsxwriter에서 열 너비 자동 맞춤"""
        for idx, col in enumerate(df.columns):
            # 헤더의 길이 계산
            max_length = 0
            if header_cache and idx < len(header_cache['data'][2]):
                header_val = header_cache['data'][2][idx]
                if header_val:
                    # 한글은 2배로 계산
                    header_len = sum(2 if ord(c) > 127 else 1 for c in str(header_val))
                    max_length = header_len
            
            # 데이터의 최대 길이 계산 (최대 100행만 샘플링)
            sample_size = min(len(df), 100)
            for i in range(sample_size):
                val = df.iloc[i, idx]
                if val is not None and str(val) != 'nan':
                    # 한글은 2배로 계산
                    val_len = sum(2 if ord(c) > 127 else 1 for c in str(val))
                    max_length = max(max_length, val_len)
            
            # 최소 8, 최대 50으로 제한
            adjusted_width = min(max(max_length * 0.6 + 2, 8), 50)
            worksheet.set_column(idx, idx, adjusted_width)
    
    def auto_fit_columns_openpyxl(self, ws):
        """openpyxl에서 열 너비 자동 맞춤"""
        for column_cells in ws.columns:
            column_letter = get_column_letter(column_cells[0].column)
            if column_letter == 'B':  # 변환일 칼럼은 자동 맞춤에서 제외
                continue
            max_length = 0
            # 최대 100행만 샘플링
            sample_cells = list(column_cells)[:min(len(list(column_cells)), 100)]
            for cell in sample_cells:
                try:
                    if cell.value:
                        cell_value = str(cell.value)
                        # 한글은 2배로 계산
                        cell_len = sum(2 if ord(c) > 127 else 1 for c in cell_value)
                        max_length = max(max_length, cell_len)
                except:
                    pass
            
            # 최소 8, 최대 50으로 제한
            adjusted_width = min(max(max_length * 0.6 + 2, 8), 50)
            ws.column_dimensions[column_letter].width = adjusted_width

    def get_master_formats(self):
        """v6 데이터타입 기준 숫자 포맷 딕셔너리 반환 (48개 컬럼)"""
        std = '#,##0.00;[Red]-#,##0.00'
        return {
            'M': std, 'O': std, 'P': '#,##0.0000',
            'W': std, 'Y': std, 'AA': std, 'AC': std,
            'AG': std, 'AI': std, 'AJ': std, 'AL': std,
            'AQ': std, 'AU': std, 'AW': std, 'AZ': '#,##0.00000',
            'BF': std, 'BH': std, 'BI': '#,##0.00000',
            'BR': std, 'BT': std, 'BV': std, 'BX': '#,##0',
            'BZ': std, 'CB': '#,##0.00', 'CD': std, 'CF': '#,##0.0',
            'CK': std, 'CU': std, 'DC': std, 'DK': std,
            'DM': std, 'DP': std, 'DT': std, 'DV': std, 'DX': std,
            'EB': std, 'ED': std, 'EL': std, 'EN': std, 'EP': std,
            'EW': std, 'EY': std, 'FE': std, 'FG': std,
            'FJ': std, 'FL': std, 'FQ': std, 'FT': std,
        }

    def convert_dataframe_dtypes(self, df, column_formats):
        """DataFrame 데이터 타입 변환: 포맷에 정의된 열을 숫자로 변환
        
        Args:
            df: DataFrame 객체
            column_formats: 열 문자(M, O, P 등)와 포맷 형식의 딕셔너리
        
        Returns:
            변환된 DataFrame
        """
        df_copy = df.copy()
        
        for col_letter in column_formats.keys():
            try:
                col_idx = column_index_from_string(col_letter) - 1  # 0-based index
                
                # 열 인덱스가 유효한지 확인
                if col_idx >= len(df_copy.columns):
                    continue
                
                col_name = df_copy.columns[col_idx]
                
                # 해당 열을 숫자로 변환 시도
                try:
                    df_copy[col_name] = pd.to_numeric(df_copy[col_name], errors='coerce')
                except:
                    pass
            except:
                continue
        
        return df_copy

    def load_header_styles(self):
        """템플릿 파일에서 헤더 스타일 로드 (3행)"""
        if self.header_cache:
            return self.header_cache
        if not self.template_file or not os.path.exists(self.template_file):
            return None
        
        try:
            wb = load_workbook(self.template_file, read_only=False, data_only=True)
            ws = wb.active
            header_data = []
            for r in range(1, 4):  # 1-3행
                row_vals = []
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(r, c)
                    if isinstance(cell, MergedCell):
                        row_vals.append(None)
                    else:
                        row_vals.append(cell.value)
                header_data.append(row_vals)
            
            merged_ranges = [str(r) for r in ws.merged_cells.ranges if r.min_row <= 3]  # 3행까지
            wb.close()
            self.header_cache = {'data': header_data, 'merged': merged_ranges}
            return self.header_cache
        except:
            return None
    
    def load_lead_engagement_template(self):
        """EY한영 템플릿에서 Lead_Engagement 시트 로드"""
        ey_template = os.path.join(self.base_path, "(EY한영) 잔액명세서 마스터파일 탬플릿_v6.xlsx")
        if not os.path.exists(ey_template):
            return None
        
        try:
            wb = load_workbook(ey_template, read_only=False)
            if 'Lead_Engagement' not in wb.sheetnames:
                wb.close()
                return None
            
            ws_template = wb['Lead_Engagement']
            
            # 전체 시트 복사
            lead_data = []
            for row in ws_template.iter_rows():
                row_data = []
                for cell in row:
                    row_data.append(cell.value)
                lead_data.append(row_data)
            
            # 셀 스타일 및 병합 정보 저장
            cell_styles = {}
            for row_idx, row in enumerate(ws_template.iter_rows(), 1):
                for col_idx, cell in enumerate(row, 1):
                    if cell.value is not None or cell.fill.start_color.index != '00000000':
                        cell_styles[(row_idx, col_idx)] = {
                            'font': copy(cell.font),
                            'fill': copy(cell.fill),
                            'border': copy(cell.border),
                            'alignment': copy(cell.alignment)
                        }
            
            merged_cells = [str(r) for r in ws_template.merged_cells.ranges]
            
            wb.close()
            
            return {
                'data': lead_data,
                'styles': cell_styles,
                'merged': merged_cells
            }
        except Exception as e:
            print(f"Lead template load error: {e}")
            return None
    
    def load_sheet_divisions(self):
        """Result 시트의 2행에서 Sheet 구분 정보 로드"""
        if self.sheet_divisions:
            return self.sheet_divisions
        
        if not self.template_file or not os.path.exists(self.template_file):
            return None
        
        try:
            wb = load_workbook(self.template_file, read_only=False, data_only=True)
            ws = wb.active
            
            divisions = {}
            
            # 2행의 병합된 셀 정보 확인
            for merged_range in ws.merged_cells.ranges:
                if merged_range.min_row == 2 and merged_range.max_row == 2:
                    # 병합된 첫 번째 셀의 값 확인
                    cell = ws.cell(2, merged_range.min_col)
                    if cell.value and ' - ' in str(cell.value):
                        division_letter = str(cell.value).split(' - ')[0].strip()
                        divisions[division_letter] = {
                            'start_col': merged_range.min_col,
                            'end_col': merged_range.max_col,
                            'name': str(cell.value)
                        }
            
            wb.close()
            self.sheet_divisions = divisions
            return divisions
        except Exception as e:
            print(f"Sheet divisions load error: {e}")
            return None
    
    def write_with_header(self, output_file, df_or_dfs, progress_callback=None, sheet_name='Total'):
        """헤더와 함께 엑셀 파일 작성 (3행 헤더) - openpyxl 사용"""
        df_list = [df_or_dfs] if isinstance(df_or_dfs, pd.DataFrame) else df_or_dfs
        
        #  xlsxwriter 대신 openpyxl 사용 
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # 병합된 DataFrame 생성
            merged_df = pd.concat(df_list, ignore_index=True) if len(df_list) > 1 else df_list[0]
            
            # 데이터 쓰기 (3행 헤더 공간 확보)
            merged_df.to_excel(writer, sheet_name=sheet_name, index=False, header=False, startrow=3)
            
            ws = writer.sheets[sheet_name]
            
            # 헤더 작성
            header_cache = self.load_header_styles()
            if header_cache:
                for r_idx, row_data in enumerate(header_cache['data'], 1):
                    for c_idx, val in enumerate(row_data, 1):
                        if val:
                            cell = ws.cell(r_idx, c_idx, val)
                            cell.font = Font(name='맑은 고딕', size=10, bold=True)
                            cell.fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
                            cell.border = Border(
                                left=Side(style='thin'),
                                right=Side(style='thin'),
                                top=Side(style='thin'),
                                bottom=Side(style='thin')
                            )
                            cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # 병합 셀 적용
                for merged_range in header_cache['merged']:
                    ws.merge_cells(merged_range)
            
            # 탭 컬러
            ws.sheet_properties.tabColor = "002060"
            
            # 틀고정 및 줌 설정
            ws.freeze_panes = 'J4'
            ws.sheet_view.zoomScale = 60
            
            # V6: 48개 컬럼 포맷 적용
            master_formats = self.get_master_formats()
            self.apply_number_formats(ws, 4, master_formats)
            
            # 자동 맞춤 적용 (먼저)
            self.auto_fit_columns_openpyxl(ws)
            # 변환일 칼럼 너비 명시적 설정 (자동 맞춤 이후에 덮어씀)
            ws.column_dimensions['B'].width = 15
        
    def write_master_with_lead(self, output_file, df, eng_code="", company_name="", query_date=""):
        """Lead 시트와 Total 시트를 포함한 마스터 파일 작성"""
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # Lead 시트 작성
            lead_template = self.load_lead_engagement_template()
            if lead_template:
                lead_ws = writer.book.create_sheet('Lead', 0)
                
                # 데이터 쓰기
                for row_idx, row_data in enumerate(lead_template['data'], 1):
                    for col_idx, val in enumerate(row_data, 1):
                        lead_ws.cell(row_idx, col_idx, val)
                
                # Engagement 정보 입력 (C열)
                if eng_code:
                    lead_ws.cell(2, 3, eng_code)
                if company_name:
                    lead_ws.cell(3, 3, company_name)
                if query_date:
                    lead_ws.cell(5, 3, query_date)
                
                # 스타일 적용
                for (row_idx, col_idx), style_info in lead_template['styles'].items():
                    cell = lead_ws.cell(row_idx, col_idx)
                    if 'font' in style_info:
                        cell.font = style_info['font']
                    if 'fill' in style_info:
                        cell.fill = style_info['fill']
                    if 'border' in style_info:
                        cell.border = style_info['border']
                    if 'alignment' in style_info:
                        cell.alignment = style_info['alignment']
                
                # 병합 셀 적용
                for merged_range in lead_template['merged']:
                    lead_ws.merge_cells(merged_range)
                
                # 탭 컬러 네이비
                lead_ws.sheet_properties.tabColor = "002060"
            
            # Total 시트 작성
            df.to_excel(writer, sheet_name='Total', index=False, header=False, startrow=3)
            
            total_ws = writer.sheets['Total']
            
            # 헤더 작성
            header_cache = self.load_header_styles()
            if header_cache:
                for r_idx, row_data in enumerate(header_cache['data'], 1):
                    for c_idx, val in enumerate(row_data, 1):
                        if val:
                            cell = total_ws.cell(r_idx, c_idx, val)
                            cell.font = Font(name='맑은 고딕', size=10, bold=True)
                            cell.fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
                            cell.border = Border(
                                left=Side(style='thin'),
                                right=Side(style='thin'),
                                top=Side(style='thin'),
                                bottom=Side(style='thin')
                            )
                            cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # 병합 셀 적용
                for merged_range in header_cache['merged']:
                    total_ws.merge_cells(merged_range)
            
            # 탭 컬러 네이비
            total_ws.sheet_properties.tabColor = "002060"
            
            # 틀고정 및 줌 설정
            total_ws.freeze_panes = 'J4'
            total_ws.sheet_view.zoomScale = 60
            
            # V6 업데이트: 48개 컬럼 포맷 적용
            master_formats = self.get_master_formats()
            self.apply_number_formats(total_ws, 4, master_formats)
            
            # 자동 맞춤 적용 (먼저)
            self.auto_fit_columns_openpyxl(total_ws)
            # 변환일 칼럼 너비 명시적 설정 (자동 맞춤 이후에 덮어씀)
            total_ws.column_dimensions['B'].width = 15
    
    def write_result_with_lead(self, output_file, df, eng_code="", company_name="", query_date=""):
        """Lead 시트와 Result 시트를 포함한 파일 작성"""
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # Lead 시트 직접 생성
            lead_ws = writer.book.create_sheet('Lead', 0)
            
            # 네이비 탭 컬러
            lead_ws.sheet_properties.tabColor = "002060"
            
            # B2-C2 병합: 구분
            lead_ws.merge_cells('B2:B3')
            lead_ws.cell(2, 2, "구분")
            
            # C2-C3 병합: 조회서 항목
            lead_ws.merge_cells('C2:C3')
            lead_ws.cell(2, 3, "조회서 항목")
            
            # D2-G2 병합: 온라인 조회서
            lead_ws.merge_cells('D2:G2')
            lead_ws.cell(2, 4, "온라인 조회서")
            
            # D3-G3: 서브 헤더
            lead_ws.cell(3, 4, "[은행]")
            lead_ws.cell(3, 5, "[보험]")
            lead_ws.cell(3, 6, "[증권]")
            lead_ws.cell(3, 7, "[연금보험]")
            
            # I2: (*) 각 조회서별 구분 번호
            lead_ws.cell(2, 9, "(*) 각 조회서별 구분 번호")
            
            # 헤더 스타일 (Gold, Accent 4 배경)
            for row in [2, 3]:
                for col in range(2, 8):
                    cell = lead_ws.cell(row, col)
                    cell.font = Font(name='맑은 고딕', size=10, bold=True)
                    cell.fill = PatternFill(start_color='FFC000', end_color='FFC000', fill_type='solid')
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = Border(
                        left=Side(style='thin', color='000000'),
                        right=Side(style='thin', color='000000'),
                        top=Side(style='thin', color='000000'),
                        bottom=Side(style='thin', color='000000')
                    )
            
            # Sheet 구분 데이터
            sheet_divisions = [
                ("A", "금융상품", "1번", "", "", ""),
                ("B", "유가증권 금융상품", "", "1번", "", ""),
                ("C", "유가증권 금융상품의 상세명세", "", "2번", "", ""),
                ("D", "대출거래", "2번", "3번", "2번", "4번"),
                ("E", "지급보증 및 기타 약정사항", "3번", "4번", "3번", "6번"),
                ("F", "미결제 파생상품 계약 등(선물환, 스왑, 옵션, 기타 이와 유사한 계약 포함)", "4번", "5번", "", ""),
                ("G", "타 법인(개인)을 위하여 당사 앞으로 제공한 담보 및 연대보증", "5번", "6번", "5번", "8번"),
                ("H", "조회대상에 교부한 전자어음", "6번", "", "", ""),
                ("I", "조회대상에 교부한 어음수표의 용지", "6번", "", "", ""),
                ("J", "미발행 되거나 미결제된 전자어음", "7번", "", "", ""),
                ("K", "미회수된 어음수표", "7번", "", "", ""),
                ("L", "담보, 견질 목적으로 보관하고 있는 어음이나 수표", "8번", "7번", "4번", "7번"),
                ("M", "대출금 등 모든 신용공여와 관련하여 조회대상회사의 자산 등이 당 금융회사에 담보와 보증 등으로 제공된 내역과 제3자로부터 제공받은 담보와 보증 등", "9번", "8번", "6번", "9번"),
                ("N", "보험거래", "", "", "1번", ""),
                ("O", "조회대상회사에 제공한 보증(보험)", "", "", "", "1번"),
                ("P", "신용보험", "", "", "", "2번"),
                ("Q", "사고 등의 발생으로 입은 손해를 보상받기 위하여 당사에 가입한 기타 공제, 보험 상품의 내용", "", "", "", "3번"),
                ("R", "출자금", "", "", "", "5번"),
                ("", "OCR 제외대상", "10", "6", "", ""),
            ]
            
            row = 4
            for data in sheet_divisions:
                lead_ws.cell(row, 2, data[0])
                lead_ws.cell(row, 3, data[1])
                lead_ws.cell(row, 4, data[2])
                lead_ws.cell(row, 5, data[3])
                lead_ws.cell(row, 6, data[4])
                lead_ws.cell(row, 7, data[5])
                
                # 테두리 추가
                for col in range(2, 8):
                    cell = lead_ws.cell(row, col)
                    cell.border = Border(
                        left=Side(style='thin', color='000000'),
                        right=Side(style='thin', color='000000'),
                        top=Side(style='thin', color='000000'),
                        bottom=Side(style='thin', color='000000')
                    )
                    if col == 3:
                        cell.alignment = Alignment(horizontal='left', vertical='center')
                    else:
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.font = Font(name='맑은 고딕', size=10)
                
                row += 1
            
            # 칸 너비 설정
            lead_ws.column_dimensions['B'].width = 15
            lead_ws.column_dimensions['C'].width = 80
            lead_ws.column_dimensions['D'].width = 10
            lead_ws.column_dimensions['E'].width = 10
            lead_ws.column_dimensions['F'].width = 10
            lead_ws.column_dimensions['G'].width = 15
            
            # 줌 설정
            lead_ws.sheet_view.zoomScale = 60
            
            # Result 시트 작성
            df.to_excel(writer, sheet_name='Result', index=False, header=False, startrow=3)
            
            result_ws = writer.sheets['Result']
            
            # 헤더 작성
            header_cache = self.load_header_styles()
            if header_cache:
                for r_idx, row_data in enumerate(header_cache['data'], 1):
                    for c_idx, val in enumerate(row_data, 1):
                        if val:
                            cell = result_ws.cell(r_idx, c_idx, val)
                            cell.font = Font(name='맑은 고딕', size=10, bold=True)
                            cell.fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
                            cell.border = Border(
                                left=Side(style='thin'),
                                right=Side(style='thin'),
                                top=Side(style='thin'),
                                bottom=Side(style='thin')
                            )
                            cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # 병합 셀 적용
                for merged_range in header_cache['merged']:
                    result_ws.merge_cells(merged_range)
            
            # 탭 컬러 네이비
            result_ws.sheet_properties.tabColor = "002060"
            
            # 틀고정 및 줌 설정
            result_ws.freeze_panes = 'J4'
            result_ws.sheet_view.zoomScale = 60
            
            # V6 업데이트: Result 시트에도 48개 컬럼 포맷 적용
            master_formats = self.get_master_formats()
            self.apply_number_formats(result_ws, 4, master_formats)
            
            # 자동 맞춤 적용 (먼저)
            self.auto_fit_columns_openpyxl(result_ws)
            # 변환일 칼럼 너비 명시적 설정 (자동 맞춤 이후에 덮어씀)
            result_ws.column_dimensions['B'].width = 15
    
    def write_split_sheets(self, output_file, df, eng_code="", company_name="", query_date="", business_number="", conversion_date="", bank_name="", institution_type="은행"):
        """Sheet 구분별로 분할하여 엑셀 파일 작성 - 은행/보험/증권/보증보험 구분 지원"""
        # 각 구분별 설명 문구
        DIVISION_DESCRIPTIONS = {
            "A": "조회기준일 현재 조회대상회사의 당사에 대한 금융상품의 내용은 다음과 같습니다.",
            "B": "조회기준일 현재 조회대상회사의 당사에 대한 유가증권 금융상품의 내용은 다음과 같습니다.",
            "C": "조회기준일 현재 조회대상회사의 당사에 대한 유가증권 금융상품의 상세명세는 다음과 같습니다.",
            "D": "조회기준일 현재 조회대상회사에 대한 당사의 대출, 융자, 투자거래(할부금액, 어음할인, 팩토링, 신기술사업 융자 등)의 내용은 다음과 같습니다",
            "E": "조회기준일 현재 조회대상회사에 대한 당사의 지급보증 및 기타 약정사항의 내용은 다음과 같습니다.",
            "F": "조회기준일 현재 조회대상회사의 미결제 파생상품 계약 등(선물환, 스왑, 옵션, 기타 이와 유사한 계약 포함)의 내용은 다음과 같습니다.",
            "G": "조회기준일 현재 조회대상회사가 타 법인(개인)을 위하여 당사 앞으로 제공한 담보 및 연대보증의 내용은 다음과 같습니다. (담보현황표 등으로 대체하여 제출 가능)",
            "H": "당 은행이 조회대상에 교부한 전자어음의 용지는 다음과 같습니다.",
            "I": "당 은행이 조회대상에 교부한 어음수표의 용지는 다음과 같습니다.",
            "J": "당 은행이 조회대상회사에게 교부한 전자어음 중 조회기준일 현재 미발행되거나 미결제된 전자어음의 내역은 다음과 같습니다.",
            "K": "당 은행이 조회대상회사에게 교부한 어음수표 중 조회기준일 현재 미회수된 어음수표의 내역은 다음과 같습니다.",
            "L": "당사가 조회대상회사로부터 조회기준일 현재 담보, 견질 목적으로 보관하고 있는 어음이나 수표의 내역은 다음과 같습니다.",
            "M": "조회기준일 현재 조회대상회사의 당사에 대한 대출금 등 모든 신용공여와 관련하여 조회대상회사의 자산 등이 당 금융회사에 담보와 보증 등으로 제공된 내역과 제3자로부터 제공받은 담보와 보증 등의 내역은 다음과 같으며, 이는 참고 목적으로 제공되므로 그 정확성을 보증할 수는 없습니다.(담보현황표 등으로 대체하여 제출 가능)",
            "N": "조회기준일 현재 조회대상회사의 당사에 대한 보험거래의 내용은 다음과 같습니다.",
            "O": "조회기준일 현재 조회대상회사에 제공한 보증(보험)의 내용은 다음과 같습니다.",
            "P": "조회기준일 현재 조회대상회사의 당사에 대한 신용보험의 내용은 다음과 같습니다.",
            "Q": "조회기준일 현재 사고 등의 발생으로 입은 손해를 보상받기 위하여 당사에 가입한 기타 공제, 보험 상품의 내용은 다음과 같습니다.",
            "R": "조회기준일 현재 조회대상회사의 당사에 대한 출자금의 내용은 다음과 같습니다.",
        }

        # 기관 유형별 구분 설정 (이미지 기준 — 구분 코드는 유형 간 공유됨)
        # divisions: 해당 유형에 포함할 구분코드 목록 (시트 생성 순서)
        # number_map: 각 코드에 대한 번호 (시트명에 사용)
        INSTITUTION_CONFIGS = {
            "은행": {
                "divisions": ['A', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M'],
                "number_map": {
                    "A": "1번", "D": "2번", "E": "3번", "F": "4번", "G": "5번",
                    "H": "6-1번", "I": "6-2번", "J": "7-1번", "K": "7-2번", "L": "8번", "M": "9번",
                },
                "lead_items": [
                    ("1번", "금융상품"),
                    ("2번", "대출거래"),
                    ("3번", "지급보증 및 기타 약정사항"),
                    ("4번", "미결제 파생상품 계약 등(선물환, 스왑, 옵션, 기타 이와 유사한 계약 포함)"),
                    ("5번", "타 법인(개인)을 위하여 당사 앞으로 제공한 담보 및 연대보증"),
                    ("6-1번", "조회대상에 교부한 전자어음"),
                    ("6-2번", "조회대상에 교부한 어음수표의 용지"),
                    ("7-1번", "미발행 되거나 미결제된 전자어음"),
                    ("7-2번", "미회수된 어음수표"),
                    ("8번", "담보, 견질 목적으로 보관하고 있는 어음이나 수표"),
                    ("9번", "대출금 등 모든 신용공여와 관련하여 조회대상회사의 자산 등이 당 금융회사에 담보와 보증 등으로 제공된 내역과 제3자로부터 제공받은 담보와 보증 등"),
                ],
                "ocr_note": "* 10번 거래 항목 OCR 제외",
            },
            "증권": {
                # B(1), C(2), D(3), E(4), F(5), G(6), L(7), M(8) — OCR 제외 9번
                "divisions": ['B', 'C', 'D', 'E', 'F', 'G', 'L', 'M'],
                "number_map": {
                    "B": "1번", "C": "2번", "D": "3번", "E": "4번",
                    "F": "5번", "G": "6번", "L": "7번", "M": "8번",
                },
                "lead_items": [
                    ("1번", "유가증권 금융상품"),
                    ("2번", "유가증권 금융상품의 상세명세"),
                    ("3번", "대출거래"),
                    ("4번", "지급보증 및 기타 약정사항"),
                    ("5번", "미결제 파생상품 계약 등(선물환, 스왑, 옵션, 기타 이와 유사한 계약 포함)"),
                    ("6번", "타 법인(개인)을 위하여 당사 앞으로 제공한 담보 및 연대보증"),
                    ("7번", "담보, 견질 목적으로 보관하고 있는 어음이나 수표"),
                    ("8번", "대출금 등 모든 신용공여와 관련하여 조회대상회사의 자산 등이 당 금융회사에 담보와 보증 등으로 제공된 내역과 제3자로부터 제공받은 담보와 보증 등"),
                ],
                "ocr_note": "* 9번 거래 항목 OCR 제외",
            },
            "보험": {
                # N(1), D(2), E(3), L(4), G(5), M(6)
                "divisions": ['N', 'D', 'E', 'L', 'G', 'M'],
                "number_map": {
                    "N": "1번", "D": "2번", "E": "3번",
                    "L": "4번", "G": "5번", "M": "6번",
                },
                "lead_items": [
                    ("1번", "보험거래"),
                    ("2번", "대출거래"),
                    ("3번", "지급보증 및 기타 약정사항"),
                    ("4번", "담보, 견질 목적으로 보관하고 있는 어음이나 수표"),
                    ("5번", "타 법인(개인)을 위하여 당사 앞으로 제공한 담보 및 연대보증"),
                    ("6번", "대출금 등 모든 신용공여와 관련하여 조회대상회사의 자산 등이 당 금융회사에 담보와 보증 등으로 제공된 내역과 제3자로부터 제공받은 담보와 보증 등"),
                ],
                "ocr_note": None,
            },
            "보증보험": {
                # O(1), P(2), Q(3), D(4), R(5), E(6), L(7), G(8), M(9)
                "divisions": ['O', 'P', 'Q', 'D', 'R', 'E', 'L', 'G', 'M'],
                "number_map": {
                    "O": "1번", "P": "2번", "Q": "3번", "D": "4번", "R": "5번",
                    "E": "6번", "L": "7번", "G": "8번", "M": "9번",
                },
                "lead_items": [
                    ("1번", "조회대상회사에 제공한 보증(보험)"),
                    ("2번", "신용보험"),
                    ("3번", "사고 등의 발생으로 입은 손해를 보상받기 위하여 당사에 가입한 기타 공제, 보험 상품의 내용"),
                    ("4번", "대출거래"),
                    ("5번", "출자금"),
                    ("6번", "지급보증 및 기타 약정사항"),
                    ("7번", "담보, 견질 목적으로 보관하고 있는 어음이나 수표"),
                    ("8번", "타 법인(개인)을 위하여 당사 앞으로 제공한 담보 및 연대보증"),
                    ("9번", "대출금 등 모든 신용공여와 관련하여 조회대상회사의 자산 등이 당 금융회사에 담보와 보증 등으로 제공된 내역과 제3자로부터 제공받은 담보와 보증 등"),
                ],
                "ocr_note": None,
            },
        }

        config = INSTITUTION_CONFIGS.get(institution_type, INSTITUTION_CONFIGS["은행"])
        TARGET_DIVISIONS = config["divisions"]
        DIVISION_TO_NUMBER = config["number_map"]
        
        divisions = self.load_sheet_divisions()
        if not divisions:
            messagebox.showerror("오류", "Sheet 구분 정보를 로드할 수 없습니다.")
            return
        
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # Lead 시트 직접 생성
            lead_ws = writer.book.create_sheet('Lead', 0)
            
            # 네이비 탭 컬러
            lead_ws.sheet_properties.tabColor = "002060"
            
            # B2: Engagement code
            lead_ws.cell(2, 2, "Engagement code")
            lead_ws.cell(2, 3, eng_code)
            
            # B3: 조회대상회사
            lead_ws.cell(3, 2, "조회대상회사")
            lead_ws.cell(3, 3, company_name)
            
            # B4: 사업자등록번호
            lead_ws.cell(4, 2, "사업자등록번호")
            lead_ws.cell(4, 3, business_number)
            
            # B5: 조회기준일
            lead_ws.cell(5, 2, "조회기준일")
            lead_ws.cell(5, 3, query_date)
            
            # Engagement code 정보 표 스타일 적용
            for row in [2, 3, 4, 5]:
                # 헤더 셀 (B열)
                header_cell = lead_ws.cell(row, 2)
                header_cell.font = Font(name='맑은 고딕', size=10, bold=True)
                header_cell.fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
                header_cell.alignment = Alignment(horizontal='center', vertical='center')
                header_cell.border = Border(
                    left=Side(style='thin', color='000000'),
                    right=Side(style='thin', color='000000'),
                    top=Side(style='thin', color='000000'),
                    bottom=Side(style='thin', color='000000')
                )
                
                # 데이터 셀 (C열)
                data_cell = lead_ws.cell(row, 3)
                data_cell.font = Font(name='맑은 고딕', size=10)
                data_cell.alignment = Alignment(horizontal='left', vertical='center')
                data_cell.border = Border(
                    left=Side(style='thin', color='000000'),
                    right=Side(style='thin', color='000000'),
                    top=Side(style='thin', color='000000'),
                    bottom=Side(style='thin', color='000000')
                )
            
            # B7: [Sheet 구분]
            lead_ws.cell(7, 2, "[Sheet 구분]")
            lead_ws.cell(7, 2).font = Font(name='맑은 고딕', size=10, bold=True)
            
            # B8-C8: 헤더
            lead_ws.cell(8, 2, "구분")
            lead_ws.cell(8, 3, "조회서 항목")
            
            # 헤더 스타일 (Gold, Accent 4 배경)
            for col in [2, 3]:
                cell = lead_ws.cell(8, col)
                cell.font = Font(name='맑은 고딕', size=10, bold=True)
                cell.fill = PatternFill(start_color='FFC000', end_color='FFC000', fill_type='solid')
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = Border(
                    left=Side(style='thin', color='000000'),
                    right=Side(style='thin', color='000000'),
                    top=Side(style='thin', color='000000'),
                    bottom=Side(style='thin', color='000000')
                )
            
            # Sheet 구분 데이터 (기관 유형별 동적 구성)
            sheet_divisions_data = config["lead_items"]

            row = 9
            for number, desc in sheet_divisions_data:
                lead_ws.cell(row, 2, number)
                lead_ws.cell(row, 3, desc)
                
                # 테두리 추가
                for col in [2, 3]:
                    cell = lead_ws.cell(row, col)
                    cell.border = Border(
                        left=Side(style='thin', color='000000'),
                        right=Side(style='thin', color='000000'),
                        top=Side(style='thin', color='000000'),
                        bottom=Side(style='thin', color='000000')
                    )
                    cell.font = Font(name='맑은 고딕', size=10)
                
                row += 1

            # OCR 제외 안내 문구 추가 (은행만 해당)
            if config["ocr_note"]:
                lead_ws.cell(row + 1, 2, config["ocr_note"])
                note_cell = lead_ws.cell(row + 1, 2)
                note_cell.font = Font(name='맑은 고딕', size=10, bold=True, color='FF0000')
                note_cell.alignment = Alignment(horizontal='left', vertical='center')
            
            # 칸 너비 설정
            lead_ws.column_dimensions['B'].width = 15
            lead_ws.column_dimensions['C'].width = 80
            
            # 줌 설정
            lead_ws.sheet_view.zoomScale = 60
            
            # V7: Total 시트 추가 - TARGET_DIVISIONS 데이터만 필터링
            code_col_idx = 8  # I열 (항목구분코드)
            if code_col_idx < len(df.columns):
                mask = df.iloc[:, code_col_idx].astype(str).str.strip().isin(TARGET_DIVISIONS)
                df_total = df[mask].copy()
            else:
                df_total = df.copy()
            
            df_total.to_excel(writer, sheet_name='Total', index=False, header=False, startrow=3)
            
            total_ws = writer.sheets['Total']
            
            # 헤더 작성
            header_cache = self.load_header_styles()
            if header_cache:
                for r_idx, row_data in enumerate(header_cache['data'], 1):
                    for c_idx, val in enumerate(row_data, 1):
                        if val:
                            cell = total_ws.cell(r_idx, c_idx, val)
                            cell.font = Font(name='맑은 고딕', size=10, bold=True)
                            cell.fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
                            cell.border = Border(
                                left=Side(style='thin'),
                                right=Side(style='thin'),
                                top=Side(style='thin'),
                                bottom=Side(style='thin')
                            )
                            cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # 병합 셀 적용
                for merged_range in header_cache['merged']:
                    total_ws.merge_cells(merged_range)
            
            # 탭 컬러 네이비
            total_ws.sheet_properties.tabColor = "002060"
            
            # 틀고정 및 줌 설정
            total_ws.freeze_panes = 'J4'
            total_ws.sheet_view.zoomScale = 60
            
            # Total 시트에 48개 컬럼 포맷 적용
            master_formats = self.get_master_formats()
            self.apply_number_formats(total_ws, 4, master_formats)
            
            # 자동 맞춤 적용 (먼저)
            self.auto_fit_columns_openpyxl(total_ws)
            # 변환일 칼럼 너비 명시적 설정 (자동 맞춤 이후에 덮어씀)
            total_ws.column_dimensions['B'].width = 15
            
            # 각 구분별 시트 작성 - TARGET_DIVISIONS만 처리
            for div_letter in TARGET_DIVISIONS:
                if div_letter not in divisions:
                    continue
                    
                div_info = divisions[div_letter]
                start_col = div_info['start_col'] - 1  # 0-based index
                end_col = div_info['end_col']
                
                # 구분별 컬럼만 추출
                div_cols = list(range(start_col, end_col))
                valid_cols = [c for c in div_cols if c < len(df.columns)]
                
                if not valid_cols:
                    continue
                
                # I열(항목구분코드)로 행 필터링 추가
                # I열은 9번째 열 (0-based index: 8)
                code_col_idx = 8
                if code_col_idx < len(df.columns):
                    # 항목구분코드가 현재 division letter와 일치하는 행만 선택
                    mask = df.iloc[:, code_col_idx].astype(str).str.strip() == div_letter
                    df_filtered = df[mask].copy()
                    
                    # 필터링된 데이터에서 해당 컬럼만 추출
                    df_subset = df_filtered.iloc[:, valid_cols].copy()
                    
                    # 변환일과 금융기관명 데이터 추출 (각 행마다 다른 값)
                    conversion_dates = []
                    bank_names = []
                    company_names = []
                    business_numbers = []
                    
                    if '변환일' in df_filtered.columns:
                        conversion_dates = df_filtered['변환일'].astype(str).tolist()
                    if '금융기관명' in df_filtered.columns:
                        bank_names = df_filtered['금융기관명'].astype(str).tolist()
                    if '조회대상회사(금결원상)' in df_filtered.columns:
                        company_names = df_filtered['조회대상회사(금결원상)'].astype(str).tolist()
                    if '사업자등록번호' in df_filtered.columns:
                        business_numbers = df_filtered['사업자등록번호'].astype(str).tolist()
                else:
                    # I열이 없는 경우 기존 방식대로 (모든 행 포함)
                    df_subset = df.iloc[:, valid_cols].copy()
                    conversion_dates = []
                    bank_names = []
                    company_names = []
                    business_numbers = []
                    
                    if '변환일' in df.columns:
                        conversion_dates = df['변환일'].astype(str).tolist()
                    if '금융기관명' in df.columns:
                        bank_names = df['금융기관명'].astype(str).tolist()
                    if '조회대상회사(금결원상)' in df.columns:
                        company_names = df['조회대상회사(금결원상)'].astype(str).tolist()
                    if '사업자등록번호' in df.columns:
                        business_numbers = df['사업자등록번호'].astype(str).tolist()

                
                # 시트명 생성 - 번호(알파벳) 형식
                sheet_name = f"{DIVISION_TO_NUMBER[div_letter]}({div_letter})"
                
                # 시트에 쓰기
                df_subset.to_excel(writer, sheet_name=sheet_name, index=False, header=False, startrow=4, startcol=5)
                
                ws = writer.sheets[sheet_name]
                
                # 그리드 라인 제거
                ws.sheet_view.showGridLines = False
                
                # 2행에 설명 문구 추가 및 병합 (B2:P2)
                description = DIVISION_DESCRIPTIONS.get(div_letter, "")
                if description:
                    ws.merge_cells('B2:P2')
                    ws.cell(2, 2, description)
                    cell = ws.cell(2, 2)
                    cell.font = Font(name='맑은 고딕', size=10, bold=False)
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                
                # 4행에 추가 컬럼 헤더 작성 (B, C, D, E열)
                green_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
                
                ws.cell(4, 2, "변환일")
                ws.cell(4, 3, "조회대상회사")
                ws.cell(4, 4, "사업자등록번호")
                ws.cell(4, 5, "금융기관명")
                
                for col in [2, 3, 4, 5]:
                    cell = ws.cell(4, col)
                    cell.font = Font(name='맑은 고딕', size=10, bold=True)
                    cell.fill = green_fill
                    cell.border = Border(
                        left=Side(style='thin'),
                        right=Side(style='thin'),
                        top=Side(style='thin'),
                        bottom=Side(style='thin')
                    )
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # 4행에 구분별 헤더 작성 (F열부터)
                gray_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
                
                header_cache = self.load_header_styles()
                if header_cache:
                    for idx, src_col in enumerate(range(start_col, end_col)):
                        if src_col < len(header_cache['data'][2]):
                            val = header_cache['data'][2][src_col]
                            if val:
                                dest_col = 6 + idx
                                cell = ws.cell(4, dest_col, val)
                                cell.font = Font(name='맑은 고딕', size=10, bold=True)
                                cell.fill = gray_fill
                                cell.border = Border(
                                    left=Side(style='thin'),
                                    right=Side(style='thin'),
                                    top=Side(style='thin'),
                                    bottom=Side(style='thin')
                                )
                                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # 5행부터 데이터 행에 B~E열 값 채우기 (각 행마다 다른 변환일, 금융기관명, 조회대상회사, 사업자등록번호 적용)
                for row_idx in range(5, 5 + len(df_subset)):
                    data_row_idx = row_idx - 5  # df_subset 인덱스
                    
                    # 각 행의 값 가져오기
                    conv_date_val = conversion_dates[data_row_idx] if data_row_idx < len(conversion_dates) else ""
                    bank_name_val = bank_names[data_row_idx] if data_row_idx < len(bank_names) else ""
                    company_val = company_names[data_row_idx] if data_row_idx < len(company_names) else company_name
                    bn_val = business_numbers[data_row_idx] if data_row_idx < len(business_numbers) else business_number
                    
                    ws.cell(row_idx, 2, conv_date_val)
                    ws.cell(row_idx, 3, company_val)
                    ws.cell(row_idx, 4, bn_val)
                    ws.cell(row_idx, 5, bank_name_val)
                
                # 5행의 Top Border를 실선으로 설정
                max_col = 5 + len(df_subset.columns)
                for col in range(2, max_col + 1):
                    cell = ws.cell(5, col)
                    cell.border = Border(
                        top=Side(style='thin'),
                        left=Side(style='hair') if col > 2 else None,
                        right=Side(style='hair'),
                        bottom=Side(style='hair')
                    )
                
                # 6행부터는 점선 테두리
                for row_idx in range(6, 5 + len(df_subset)):
                    for col in range(2, max_col+1):
                        cell = ws.cell(row_idx, col)
                        cell.border = Border(
                            left=Side(style='hair') if col > 2 else None,
                            right=Side(style='hair'),
                            top=Side(style='hair'),
                            bottom=Side(style='hair')
                        )
                
                # 탭 컬러 네이비
                ws.sheet_properties.tabColor = "002060"
                
                # 줌 설정 및 틀고정
                ws.sheet_view.zoomScale = 60
                ws.freeze_panes = 'B5'
                
                # V8: 구분별 시트에 포맷 적용 (열 위치 재계산 포함)
                division_info_for_format = {
                    'start_col': start_col + 1,  # 1-based column index
                    'end_col': end_col
                }
                self.apply_number_formats(ws, 5, master_formats, division_info_for_format)
                
                # 자동 맞춤 적용 (먼저)
                self.auto_fit_columns_openpyxl(ws)
                # 변환일 칼럼 너비 명시적 설정 (자동 맞춤 이후에 덮어씀)
                ws.column_dimensions['B'].width = 15
    
    def merge_daily_files(self):
        def task():
            try:
                self.update_status("Step 1: 일자별 취합 중...")
                
                date_folder = self.date_folder_entry.get().strip()
                
                if not date_folder:
                    messagebox.showerror("오류", "일자 폴더를 선택해주세요.")
                    return
                
                if not os.path.exists(date_folder):
                    messagebox.showerror("오류", f"폴더를 찾을 수 없습니다:\n{date_folder}")
                    return
                
                if not self.template_file or not os.path.exists(self.template_file):
                    messagebox.showerror("오류", f"템플릿 파일을 찾을 수 없습니다:\n{self.template_file}")
                    return
                
                date_str = os.path.basename(date_folder)
                
                excel_files = []

                # 먼저 일자 폴더 바로 아래에서 엑셀 파일 찾기
                for item in os.listdir(date_folder):                    
                    item_path = os.path.join(date_folder, item)

                # 파일인 경우 - 직접 엑셀 파일
                    if os.path.isfile(item_path):
                        # 병합결과 파일은 제외 (중복 방지) 
                        if item.startswith('병합결과_') or item.startswith('Master_'):
                            continue
                        if item.endswith(('.xlsx', '.xls')) and not item.startswith('~$'):
                            excel_files.append(item_path)
                    
                    # 폴더인 경우 - 회사별 폴더 구조
                    elif os.path.isdir(item_path):
                        for file in os.listdir(item_path):
                            if file.endswith(('.xlsx', '.xls')) and not file.startswith('~$'):
                                file_path = os.path.join(item_path, file)
                                excel_files.append(file_path)
                
                if not excel_files:
                    messagebox.showerror("오류", "폴더 내에 엑셀 파일을 찾을 수 없습니다.")
                    return
                
                self.progress1['maximum'] = len(excel_files)
                self.progress1['value'] = 0
                
                self.progress1_label.config(text=f"파일 읽는 중... (0/{len(excel_files)})")
                self.root.update()
                
                all_dfs = []
                for idx, file_path in enumerate(excel_files):
                    # dtype을 지정하지 않아 자동으로 데이터 타입 추론
                    df = pd.read_excel(file_path, header=2, engine=READ_ENGINE)
                    df = df.dropna(how='all')
                    
                    if not df.empty:
                        all_dfs.append(df)
                    
                    self.progress1['value'] = idx + 1
                    if idx % 5 == 0:
                        self.progress1_label.config(text=f"파일 읽는 중... ({idx+1}/{len(excel_files)})")
                        self.root.update()
                
                if not all_dfs:
                    messagebox.showerror("오류", "데이터가 없습니다.")
                    return
                
                self.progress1_label.config(text="데이터 병합 중...")
                self.root.update()
                
                merged_df = pd.concat(all_dfs, ignore_index=True)
                merged_df = self.normalize_date_column(merged_df)
                
                # 숫자 변환 적용 
                merged_df = self.convert_columns_to_numeric(merged_df)
                
                total_rows = len(merged_df)
                
                output_file = os.path.join(date_folder, f"병합결과_{date_str}.xlsx")
                
                self.progress1_label.config(text=f"파일 저장 중... ({total_rows:,}행)")
                self.root.update()
                
                self.write_with_header(output_file, merged_df)
                
                self.progress1['value'] = self.progress1['maximum']
                self.progress1_label.config(text=f"완료 총 {total_rows:,}행")
                self.update_status(f"준비됨")
                
                messagebox.showinfo("완료", 
                    f"일자별 취합 완료\n\n"
                    f"총 {total_rows:,}행\n"
                    f"저장: {output_file}")
                
            except Exception as e:
                messagebox.showerror("오류", f"처리 중 오류 발생:\n{str(e)}")
                import traceback
                traceback.print_exc()
            finally:
                self.progress1['value'] = 0
                self.progress1_label.config(text="")
                self.update_status(f"준비됨")
        
        thread = threading.Thread(target=task)
        thread.daemon = True
        thread.start()
    
    def create_master_file(self):
        def task():
            try:
                self.update_status("Step 2: 마스터 파일 생성 중...")
                
                input_path = self.master_input_entry.get()
                split_rows = int(self.split_entry.get())
                output_path = self.output2_entry.get()
                
                if not self.template_file or not os.path.exists(self.template_file):
                    messagebox.showerror("오류", f"템플릿 파일을 찾을 수 없습니다:\n{self.template_file}")
                    return
                
                selected_indices = self.dates_listbox.curselection()
                if not selected_indices:
                    messagebox.showerror("오류", "병합할 일자를 선택해주세요.")
                    return
                
                dates = []
                for idx in selected_indices:
                    date = self.dates_listbox.get(idx).split()[0]
                    if date not in self.merged_dates:
                        dates.append(date)
                
                if not dates:
                    messagebox.showwarning("알림", "새로 병합할 일자가 없습니다.\n(선택한 일자가 모두 이미 병합되었습니다)")
                    return
                
                dates_sorted = sorted(dates)
                first_date = dates_sorted[0]
                last_date = dates_sorted[-1]
                
                self.progress2['maximum'] = len(dates)
                self.progress2['value'] = 0
                
                all_dfs = []
                for idx, date in enumerate(dates):
                    self.progress2_label.config(text=f"읽는 중: {date} ({idx+1}/{len(dates)})")
                    self.root.update()
                    
                    date_folder = os.path.join(input_path, date)
                    
                    file_path = None
                    if os.path.exists(date_folder):
                        for file in os.listdir(date_folder):
                            if file.endswith('.xlsx') and not file.startswith('~$'):
                                file_path = os.path.join(date_folder, file)
                                break
                    
                    if not file_path or not os.path.exists(file_path):
                        continue
                    
                    # dtype을 지정하지 않아 자동으로 데이터 타입 추론
                    df = pd.read_excel(file_path, header=2, engine=READ_ENGINE)
                    df = df.dropna(how='all')

                    if not df.empty:
                        all_dfs.append(df)
                    
                    self.merged_dates.add(date)
                    
                    self.progress2['value'] = idx + 1
                    self.root.update()
                
                if not all_dfs:
                    messagebox.showerror("오류", "병합할 데이터가 없습니다.")
                    return
                
                self.progress2_label.config(text="데이터 병합 중...")
                self.root.update()
                
                merged_df = pd.concat(all_dfs, ignore_index=True)
                merged_df = self.normalize_date_column(merged_df)
                
                # 숫자 변환 적용 
                merged_df = self.convert_columns_to_numeric(merged_df)
                
                total_rows = len(merged_df)
                
                if total_rows > split_rows:
                    num_files = (total_rows // split_rows) + (1 if total_rows % split_rows > 0 else 0)
                    
                    self.progress2_label.config(text=f"분할 저장 중 ({num_files}개 파일)...")
                    self.root.update()
                    
                    for i in range(num_files):
                        start_idx = i * split_rows
                        end_idx = min((i + 1) * split_rows, total_rows)
                        chunk_df = merged_df.iloc[start_idx:end_idx]
                        
                        output_file = os.path.join(output_path, f"Master_{first_date}_{last_date}_part{i+1}.xlsx")
                        self.write_master_with_lead(output_file, chunk_df)
                else:
                    self.progress2_label.config(text=f"파일 저장 중... ({total_rows:,}행)")
                    self.root.update()
                    
                    output_file = os.path.join(output_path, f"Master_{first_date}_{last_date}.xlsx")
                    self.write_master_with_lead(output_file, merged_df)
                
                self.save_merge_history()
                
                self.refresh_date_list()
                
                self.progress2['value'] = self.progress2['maximum']
                self.progress2_label.config(text=f"완료 총 {total_rows:,}행")
                self.update_status(f"준비됨")
                
                messagebox.showinfo("완료", 
                    f"마스터 파일 생성 완료\n\n"
                    f"총 {total_rows:,}행\n"
                    f"병합된 일자: {', '.join(dates)}\n"
                    f"파일명: Master_{first_date}_{last_date}.xlsx")
                
            except Exception as e:
                messagebox.showerror("오류", f"처리 중 오류 발생:\n{str(e)}")
                import traceback
                traceback.print_exc()
            finally:
                self.progress2['value'] = 0
                self.progress2_label.config(text="")
                self.update_status(f"준비됨")
        
        thread = threading.Thread(target=task)
        thread.daemon = True
        thread.start()
    
    def extract_by_condition(self):
        """Result 시트로 추출 (기존 기능)"""
        def task():
            try:
                self.update_status("Step 3: 조건별 추출 중...")
                
                master_folder = self.master_folder_entry.get()
                eng_codes_input = self.eng_code_entry.get().strip()
                conv_date = self.conv_date_entry.get().strip()
                output_path = self.output3_entry.get()
                
                if not self.template_file or not os.path.exists(self.template_file):
                    messagebox.showerror("오류", f"템플릿 파일을 찾을 수 없습니다:\n{self.template_file}")
                    return
                
                if not master_folder or not os.path.exists(master_folder):
                    messagebox.showerror("오류", "마스터 파일 폴더를 선택해주세요.")
                    return
                
                if not eng_codes_input and not conv_date:
                    messagebox.showwarning("경고", "최소 하나의 조건을 입력해주세요.")
                    return
                
                # Engagement code 파싱 (쉼표로 구분)
                eng_codes = [code.strip() for code in eng_codes_input.split(',') if code.strip()] if eng_codes_input else []
                
                master_files = []
                for file in os.listdir(master_folder):
                    if 'master' in file.lower() and file.endswith('.xlsx') and not file.startswith('~$'):
                        master_files.append(os.path.join(master_folder, file))
                
                if not master_files:
                    messagebox.showerror("오류", "Master 파일을 찾을 수 없습니다.")
                    return
                
                self.progress3['mode'] = 'indeterminate'
                self.progress3.start()
                self.progress3_label.config(text=f"Master 파일 읽는 중... ({len(master_files)}개)")
                self.root.update()
                
                all_dfs = []
                for master_file in master_files:
                    # Total 시트에서 읽기 (dtype을 지정하지 않아 자동으로 데이터 타입 추론)
                    df = pd.read_excel(master_file, sheet_name='Total', header=2, engine=READ_ENGINE)
                    df = df.dropna(how='all')

                    if not df.empty:
                        all_dfs.append(df)
                
                if not all_dfs:
                    messagebox.showerror("오류", "읽을 수 있는 데이터가 없습니다.")
                    return
                
                self.progress3_label.config(text="데이터 병합 중...")
                self.root.update()
                
                df = pd.concat(all_dfs, ignore_index=True)
                df = self.normalize_date_column(df)
                
                # 숫자 변환 적용 
                df = self.convert_columns_to_numeric(df)
                
                self.progress3.stop()
                self.progress3['mode'] = 'determinate'
                self.progress3['maximum'] = 100
                self.progress3['value'] = 30
                self.progress3_label.config(text="조건 필터링 중...")
                self.root.update()
                
                if eng_codes:
                    # 마스터 파일에 존재하는 Engagement code 목록 추출
                    existing_eng_codes = set()
                    if 'Engagement code' in df.columns:
                        existing_eng_codes = set(df['Engagement code'].astype(str).str.strip().unique())
                    
                    # 입력된 engagement code 중에서 마스터 파일에 없는 것 확인
                    missing_eng_codes = [code for code in eng_codes if code not in existing_eng_codes]
                    
                    # 여러 Engagement 코드로 필터링
                    if 'Engagement code' in df.columns:
                        mask = df['Engagement code'].astype(str).str.strip().isin(eng_codes)
                    else:
                        messagebox.showerror("오류", "'Engagement code' 컬럼을 찾을 수 없습니다.")
                        return
                    
                    # 누락된 engagement code 경고 메시지
                    if missing_eng_codes:
                        missing_message = f"마스터 파일에 존재하지 않는 Engagement Code:\n\n" + "\n".join(missing_eng_codes)
                        messagebox.showwarning("경고", missing_message)
                else:
                    mask = pd.Series([True] * len(df))
                
                # 변환일 필터 (공란 허용)
                if conv_date:
                    if '변환일' in df.columns:
                        mask &= (df['변환일'].astype(str).str.contains(conv_date, na=False, regex=False))
                    else:
                        messagebox.showerror("오류", "'변환일' 컬럼을 찾을 수 없습니다.")
                        return
                
                filtered_df = df[mask]
                filtered_count = len(filtered_df)
                
                self.progress3['value'] = 60
                self.root.update()
                
                if filtered_count == 0:
                    messagebox.showwarning("결과 없음", "조건에 맞는 데이터가 없습니다.")
                    return
                
                self.progress3_label.config(text=f"파일 저장 중 ({filtered_count:,}행)...")
                self.root.update()
                
                # 조회대상회사 추출
                company_name = ""
                if '조회대상회사(금결원상)' in filtered_df.columns:
                    company_name = filtered_df['조회대상회사(금결원상)'].iloc[0] if len(filtered_df) > 0 else ""
                
                # 단일 파일 출력
                filename_parts = ["Result"]
                if eng_codes:
                    filename_parts.append('_'.join(eng_codes))
                if conv_date:
                    filename_parts.append(conv_date.replace('-', ''))
                
                output_file = os.path.join(output_path, f"{'_'.join(filename_parts)}.xlsx")
                
                # Result 시트로 작성 (Lead 시트 포함)
                eng_code_str = eng_codes[0] if eng_codes else ""
                self.write_result_with_lead(output_file, filtered_df, eng_code_str, company_name, conv_date)
                
                self.progress3['value'] = 100
                self.progress3_label.config(text=f"완료 {filtered_count:,}행 추출")
                self.update_status(f"준비됨")
                
                messagebox.showinfo("완료", 
                    f"조건별 추출 완료\n\n"
                    f"추출된 행: {filtered_count:,}\n"
                    f"저장: {output_file}")
                
            except Exception as e:
                messagebox.showerror("오류", f"처리 중 오류 발생:\n{str(e)}")
                import traceback
                traceback.print_exc()
            finally:
                self.progress3.stop()
                self.progress3['value'] = 0
                self.progress3_label.config(text="")
                self.update_status(f"준비됨")
        
        thread = threading.Thread(target=task)
        thread.daemon = True
        thread.start()
    
    def extract_and_split_sheets(self):
        """Sheet 분할 추출"""
        def task():
            try:
                self.update_status("Step 3: Sheet 분할 추출 중...")
                
                master_folder = self.master_folder_entry.get()
                eng_codes_input = self.eng_code_entry.get().strip()
                conv_date = self.conv_date_entry.get().strip()
                output_path = self.output3_entry.get()
                
                if not self.template_file or not os.path.exists(self.template_file):
                    messagebox.showerror("오류", f"템플릿 파일을 찾을 수 없습니다:\n{self.template_file}")
                    return
                
                if not master_folder or not os.path.exists(master_folder):
                    messagebox.showerror("오류", "마스터 파일 폴더를 선택해주세요.")
                    return
                
                if not eng_codes_input:
                    messagebox.showwarning("경고", "Engagement Code를 입력해주세요.")
                    return
                
                # Engagement code 파싱 (쉼표로 구분)
                eng_codes = [code.strip() for code in eng_codes_input.split(',') if code.strip()]
                
                master_files = []
                for file in os.listdir(master_folder):
                    if 'master' in file.lower() and file.endswith('.xlsx') and not file.startswith('~$'):
                        master_files.append(os.path.join(master_folder, file))
                
                if not master_files:
                    messagebox.showerror("오류", "Master 파일을 찾을 수 없습니다.")
                    return
                
                self.progress3['mode'] = 'indeterminate'
                self.progress3.start()
                self.progress3_label.config(text=f"Master 파일 읽는 중... ({len(master_files)}개)")
                self.root.update()
                
                all_dfs = []
                for master_file in master_files:
                    # Total 시트에서 읽기 (dtype을 지정하지 않아 자동으로 데이터 타입 추론)
                    df = pd.read_excel(master_file, sheet_name='Total', header=2, engine=READ_ENGINE)
                    df = df.dropna(how='all')

                    if not df.empty:
                        all_dfs.append(df)
                
                if not all_dfs:
                    messagebox.showerror("오류", "읽을 수 있는 데이터가 없습니다.")
                    return
                
                self.progress3_label.config(text="데이터 병합 중...")
                self.root.update()
                
                df = pd.concat(all_dfs, ignore_index=True)
                df = self.normalize_date_column(df)
                
                # 숫자 변환 적용 
                df = self.convert_columns_to_numeric(df)
                
                self.progress3.stop()
                self.progress3['mode'] = 'determinate'
                self.progress3['maximum'] = len(eng_codes)
                self.progress3['value'] = 0
                
                # 마스터 파일에 존재하는 Engagement code 목록 추출
                existing_eng_codes = set()
                if 'Engagement code' in df.columns:
                    existing_eng_codes = set(df['Engagement code'].astype(str).str.strip().unique())
                
                # 각 Engagement별로 파일 생성
                created_files = []
                missing_eng_codes = []
                
                for idx, eng_code in enumerate(eng_codes):
                    self.progress3_label.config(text=f"처리 중: {eng_code} ({idx+1}/{len(eng_codes)})")
                    self.root.update()
                    
                    # Engagement 코드로 필터링
                    if 'Engagement code' in df.columns:
                        mask = df['Engagement code'].astype(str).str.strip() == eng_code
                    else:
                        continue
                    
                    # 변환일 필터 (선택사항)
                    if conv_date:
                        if '변환일' in df.columns:
                            mask &= (df['변환일'].astype(str).str.contains(conv_date, na=False, regex=False))
                    
                    filtered_df = df[mask]
                    
                    if len(filtered_df) == 0:
                        # 마스터 파일에 존재하지 않는 engagement code 기록
                        if eng_code not in existing_eng_codes:
                            missing_eng_codes.append(eng_code)
                        continue
                    
                    # 조회대상회사 추출
                    company_name = ""
                    business_number = ""
                    query_date = ""
                    conversion_date = ""
                    bank_name = ""
                    
                    if '조회대상회사(금결원상)' in filtered_df.columns:
                        company_name = filtered_df['조회대상회사(금결원상)'].iloc[0] if len(filtered_df) > 0 else ""
                    
                    # 사업자등록번호 추출
                    if '사업자등록번호' in filtered_df.columns:
                        business_number = filtered_df['사업자등록번호'].iloc[0] if len(filtered_df) > 0 else ""
                    
                    # 변환일 추출
                    if '변환일' in filtered_df.columns:
                        conversion_date = filtered_df['변환일'].iloc[0] if len(filtered_df) > 0 else ""
                    
                    # 금융기관명 추출
                    if '금융기관명' in filtered_df.columns:
                        bank_name = filtered_df['금융기관명'].iloc[0] if len(filtered_df) > 0 else ""
                    
                    # 조회기준일 추출 (파일명의 (YYYYMMDD-YYYYMMDD) 형식에서 "-" 앞의 날짜만 추출)
                    if '파일명' in filtered_df.columns:
                        filename = filtered_df['파일명'].iloc[0] if len(filtered_df) > 0 else ""
                        # (YYYYMMDD-YYYYMMDD) 형식 검색
                        match = re.search(r'\((\d{8})-\d{8}\)', filename)
                        if match:
                            query_date = match.group(1)  # "-" 앞의 8자리 날짜 추출
                        else:
                            query_date = conv_date if conv_date else ""
                    else:
                        query_date = conv_date if conv_date else ""
                    
                    # 기관 유형별 파일 생성 (데이터가 있는 유형만)
                    extract_date = datetime.now().strftime('%Y%m%d')

                    INSTITUTION_DIVISION_MAP = {
                        "은행":    ['A', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M'],
                        "증권":    ['B', 'C', 'D', 'E', 'F', 'G', 'L', 'M'],
                        "보험":    ['N', 'D', 'E', 'L', 'G', 'M'],
                        "보증보험": ['O', 'P', 'Q', 'D', 'R', 'E', 'L', 'G', 'M'],
                    }

                    code_col_idx = 8  # I열 (항목구분코드)

                    for inst_type, divisions in INSTITUTION_DIVISION_MAP.items():
                        if code_col_idx < len(filtered_df.columns):
                            type_mask = filtered_df.iloc[:, code_col_idx].astype(str).str.strip().isin(divisions)
                            type_df = filtered_df[type_mask]
                        else:
                            type_df = filtered_df if inst_type == "은행" else filtered_df.iloc[0:0]

                        if len(type_df) == 0:
                            continue

                        filename = f"잔액명세서({inst_type})_{eng_code}_{company_name}_{extract_date}.xlsx"
                        output_file = os.path.join(output_path, filename)
                        self.write_split_sheets(output_file, type_df, eng_code, company_name, query_date, business_number, conversion_date, bank_name, inst_type)
                        created_files.append(output_file)
                    
                    self.progress3['value'] = idx + 1
                    self.root.update()
                
                self.progress3['value'] = self.progress3['maximum']
                self.progress3_label.config(text=f"완료 {len(created_files)}개 파일 생성")
                self.update_status(f"준비됨")
                
                # 누락된 engagement code 팝업 표시
                if missing_eng_codes:
                    missing_message = f"마스터 파일에 존재하지 않는 Engagement Code:\n\n" + "\n".join(missing_eng_codes)
                    messagebox.showwarning("경고", missing_message)
                
                if created_files:
                    messagebox.showinfo("완료", 
                        f"Sheet 분할 추출 완료\n\n"
                        f"생성된 파일: {len(created_files)}개\n"
                        f"위치: {output_path}")
                else:
                    messagebox.showwarning("결과 없음", "조건에 맞는 데이터가 없습니다.")
                
            except Exception as e:
                messagebox.showerror("오류", f"처리 중 오류 발생:\n{str(e)}")
                import traceback
                traceback.print_exc()
            finally:
                self.progress3.stop()
                self.progress3['value'] = 0
                self.progress3_label.config(text="")
                self.update_status(f"준비됨")
        
        thread = threading.Thread(target=task)
        thread.daemon = True
        thread.start()

if __name__ == "__main__":
    root = tk.Tk()
    app = FinancialMergerApp(root)
    root.mainloop()