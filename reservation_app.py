# reservation_app.py
# -*- coding: utf-8 -*-
"""
우주탐사공학실험 동아리 부스 예약자 명단 관리 앱 (Python + Tkinter + Google Sheets)

기능
- 이름, 전화번호 뒷 4자리, 체험 유형(우주정거장/우주탐사차량) 입력
- 저장 버튼: Google 스프레드시트에 행 추가
- 예약자 명단 버튼: 스프레드시트 전체를 창에서 표로 보기
- 스프레드시트 열기 버튼: 브라우저에서 해당 시트 열기
- 전화번호(뒷 4자리) 중복 감지 경고
- 기본 검증(이름 비어있음, 전화번호 4자리 숫자)
- (추가) 명단에서 '완료'/'불참' 상태 표시 (회색/붉은색 배경) 및 취소 기능
- (추가) 명단에서 선택 항목 삭제 기능
- (추가) 수동 새로고침 기능으로 렉 현상 해결
- (추가) 체험 유형별 재고 분리 관리 기능 (초기/실제/예상 재고)
- (추가) 계산된 재고를 Google Sheet에 실시간 기록

작성: ChatGPT 및 Gemini
"""
import sys
import webbrowser
from datetime import datetime
import os
import time

import tkinter as tk
from tkinter import ttk, messagebox

import gspread
from google.oauth2.service_account import Credentials

# --- Google Sheets 설정 ---
def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# ====== 환경설정: 여기만 수정하면 됨 ======
CREDENTIALS_PATH = "C:\\Users\\무조림.000\\Desktop\\Gemini\\프로그램 예약기\\소스코드\\gen-lang-client-0094187890-a949d3db2173.json"
SPREADSHEET_ID = '1I3TX_cojXWnRCn4fq-Wli47n8XFS0hGydUS04FI4pnA'
RESERVATIONS_SHEET_NAME = '시트1'
INVENTORY_SHEET_NAME = '재고'
# =======================================

HEADERS = ['Timestamp', 'Name', 'PhoneLast4', 'Experience', 'Status']
EXP_TYPES = ['우주정거장', '우주탐사차량']
STATUS_COMPLETE = '참석'
STATUS_NOSHOW = '불참'

def connect_sheet():
    scopes = [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/drive',
    ]
    creds = Credentials.from_service_account_file(CREDENTIALS_PATH, scopes=scopes)
    client = gspread.authorize(creds)
    sh = client.open_by_key(SPREADSHEET_ID)
    
    try:
        ws_reservations = sh.worksheet(RESERVATIONS_SHEET_NAME)
    except gspread.WorksheetNotFound:
        ws_reservations = sh.add_worksheet(title=RESERVATIONS_SHEET_NAME, rows=1000, cols=20)
    
    existing = ws_reservations.get_all_values()
    if not existing or (existing and (existing[0][:len(HEADERS)] != HEADERS)):
        ws_reservations.update(range_name='A1:E1', values=[HEADERS])

    try:
        ws_inventory = sh.worksheet(INVENTORY_SHEET_NAME)
    except gspread.WorksheetNotFound:
        ws_inventory = sh.add_worksheet(title=INVENTORY_SHEET_NAME, rows=10, cols=10)

    inv_headers = [
        ['항목', '초기 재고', '실제 재고', '예상 재고'],
        [EXP_TYPES[0], '0', '0', '0'],
        [EXP_TYPES[1], '0', '0', '0']
    ]
    try:
        current_headers = ws_inventory.get('A1:D1')
        if not current_headers or current_headers[0] != inv_headers[0]:
             ws_inventory.update(values=inv_headers, range_name='A1:D3')
    except gspread.exceptions.APIError:
         ws_inventory.update(values=inv_headers, range_name='A1:D3')

    return ws_reservations, ws_inventory, sh

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('우주탐사공학실험 동아리 부스 예약자 명단')
        self.geometry('850x650')
        self.resizable(False, False)

        self.ws = None
        self.ws_inventory = None
        self.sh = None

        try:
            self.ws, self.ws_inventory, self.sh = connect_sheet()
        except Exception as e:
            messagebox.showerror('연결 오류', f'Google 스프레드시트 연결에 실패했습니다.\n\n{e}')
        
        self._build_ui()
        self.init_inventory()

    def _build_ui(self):
        main = ttk.Frame(self, padding=20)
        main.pack(fill='both', expand=True)

        style = ttk.Style()
        try: style.theme_use('vista')
        except Exception: pass

        form_frame = ttk.LabelFrame(main, text="예약 정보 입력", padding=15)
        form_frame.pack(fill='x', expand=True)

        form_frame.grid_columnconfigure(1, weight=1)
        ttk.Label(form_frame, text='이름', width=12).grid(row=0, column=0, sticky='w', pady=6)
        self.name_var = tk.StringVar()
        self.name_entry = ttk.Entry(form_frame, textvariable=self.name_var)
        self.name_entry.grid(row=0, column=1, sticky='ew', pady=6, columnspan=2)

        ttk.Label(form_frame, text='전화번호 뒷 4자리', width=15).grid(row=1, column=0, sticky='w', pady=6)
        self.phone_var = tk.StringVar()
        vcmd = (self.register(self._validate_phone), '%P')
        self.phone_entry = ttk.Entry(form_frame, textvariable=self.phone_var, validate='key', validatecommand=vcmd)
        self.phone_entry.grid(row=1, column=1, sticky='ew', pady=6, columnspan=2)

        ttk.Label(form_frame, text='체험 선택', width=12).grid(row=2, column=0, sticky='w', pady=6)
        self.exp_var = tk.StringVar(value=EXP_TYPES[0])
        rb_frame = ttk.Frame(form_frame)
        rb_frame.grid(row=2, column=1, sticky='w', pady=6, columnspan=2)
        ttk.Radiobutton(rb_frame, text=EXP_TYPES[0], variable=self.exp_var, value=EXP_TYPES[0]).pack(side='left', padx=8)
        ttk.Radiobutton(rb_frame, text=EXP_TYPES[1], variable=self.exp_var, value=EXP_TYPES[1]).pack(side='left', padx=8)

        btn_frame = ttk.Frame(form_frame)
        btn_frame.grid(row=3, column=0, columnspan=3, pady=(16, 6), sticky='w')
        ttk.Button(btn_frame, text='저장', command=self.on_save, width=16).pack(side='left', padx=(0, 10))
        ttk.Button(btn_frame, text='예약자 명단', command=self.show_list, width=16).pack(side='left', padx=4)
        ttk.Button(btn_frame, text='엑셀 파일 열기', command=self.open_sheet, width=16).pack(side='left', padx=4)

        inv_frame = ttk.LabelFrame(main, text="재고 관리", padding=15)
        inv_frame.pack(fill='x', expand=True, pady=(20, 0))
        inv_frame.columnconfigure(0, weight=1)
        inv_frame.columnconfigure(1, weight=1)

        self.inventory_vars = {}
        font_big = ('TkDefaultFont', 12, 'bold')

        for i, exp_type in enumerate(EXP_TYPES):
            col_frame = ttk.Frame(inv_frame)
            col_frame.grid(row=0, column=i, sticky='nsew', padx=10)
            col_frame.columnconfigure(1, weight=1)

            self.inventory_vars[exp_type] = {
                'initial': tk.StringVar(value="0"),
                'actual': tk.StringVar(value="0"),
                'expected': tk.StringVar(value="0")
            }

            ttk.Label(col_frame, text=f"--- {exp_type} ---", font=('TkDefaultFont', 10, 'bold')).grid(row=0, column=0, columnspan=3, pady=(0,10), sticky='w')

            ttk.Label(col_frame, text="초기 재고 설정:").grid(row=1, column=0, sticky='w')
            entry = ttk.Entry(col_frame, width=10)
            entry.grid(row=1, column=1, sticky='w', padx=5)
            self.inventory_vars[exp_type]['entry'] = entry
            ttk.Button(col_frame, text="설정", width=8, command=lambda et=exp_type: self.set_initial_inventory(et)).grid(row=1, column=2, sticky='w')

            ttk.Separator(col_frame, orient='horizontal').grid(row=2, column=0, columnspan=3, sticky='ew', pady=10)

            res_frame = ttk.Frame(col_frame)
            res_frame.grid(row=3, column=0, columnspan=3, sticky='ew')
            res_frame.columnconfigure(1, weight=1)
            ttk.Label(res_frame, text="초기 재고:").grid(row=0, column=0, sticky='w', pady=3)
            ttk.Label(res_frame, textvariable=self.inventory_vars[exp_type]['initial'], font=font_big).grid(row=0, column=1, sticky='w', padx=5)
            ttk.Label(res_frame, text="실제 재고:").grid(row=1, column=0, sticky='w', pady=3)
            ttk.Label(res_frame, textvariable=self.inventory_vars[exp_type]['actual'], font=font_big).grid(row=1, column=1, sticky='w', padx=5)
            ttk.Label(res_frame, text="예상 재고:").grid(row=2, column=0, sticky='w', pady=3)
            ttk.Label(res_frame, textvariable=self.inventory_vars[exp_type]['expected'], font=font_big).grid(row=2, column=1, sticky='w', padx=5)

    def _ensure_ws(self):
        if self.ws is None or self.ws_inventory is None:
            self.ws, self.ws_inventory, self.sh = connect_sheet()
        return self.ws, self.ws_inventory

    def init_inventory(self):
        if self.ws_inventory is None: return
        try:
            inv_values = self.ws_inventory.get('B2:B3')
            for i, exp_type in enumerate(EXP_TYPES):
                val = inv_values[i][0] if i < len(inv_values) and inv_values[i] else "0"
                self.inventory_vars[exp_type]['initial'].set(val)
                self.inventory_vars[exp_type]['entry'].delete(0, tk.END)
                self.inventory_vars[exp_type]['entry'].insert(0, val)
        except Exception as e:
            messagebox.showerror("재고 로딩 실패", f"초기 재고 로딩 중 오류: {e}")
        
        self.update_inventory_display()

    def set_initial_inventory(self, exp_type):
        new_val = self.inventory_vars[exp_type]['entry'].get()
        if not new_val.isdigit():
            messagebox.showerror("오류", "숫자만 입력하세요.")
            return
        
        try:
            _, ws_inv = self._ensure_ws()
            row_to_update = EXP_TYPES.index(exp_type) + 2
            ws_inv.update_cell(row_to_update, 2, int(new_val))
            self.inventory_vars[exp_type]['initial'].set(new_val)
            self.update_inventory_display()
            messagebox.showinfo("성공", f"'{exp_type}' 초기 재고가 {new_val}으로 설정되었습니다.")
        except Exception as e:
            messagebox.showerror("업데이트 실패", f"재고 업데이트 중 오류 발생: {e}")

    def update_inventory_display(self, all_reservations_data=None):
        if self.ws is None: return
        try:
            if all_reservations_data is None:
                all_reservations = self.ws.get_all_values()[1:]
            else:
                all_reservations = all_reservations_data[1:]

            sheet_update_data = []

            for exp_type in EXP_TYPES:
                initial_inv = int(self.inventory_vars[exp_type]['initial'].get())
                
                exp_col_idx = HEADERS.index('Experience')
                status_col_idx = HEADERS.index('Status')

                active_reservations = [r for r in all_reservations if len(r) > status_col_idx and r[status_col_idx] != STATUS_NOSHOW]

                total_res = sum(1 for r in active_reservations if len(r) > exp_col_idx and r[exp_col_idx] == exp_type)
                completed_res = sum(1 for r in active_reservations if len(r) > status_col_idx and r[exp_col_idx] == exp_type and r[status_col_idx] == STATUS_COMPLETE)
                
                actual_inv = initial_inv - completed_res
                expected_inv = initial_inv - total_res

                self.inventory_vars[exp_type]['actual'].set(str(actual_inv))
                self.inventory_vars[exp_type]['expected'].set(str(expected_inv))
                
                sheet_update_data.append([initial_inv, actual_inv, expected_inv])

            if self.ws_inventory:
                self.ws_inventory.update(range_name='B2:D3', values=sheet_update_data)

        except (ValueError, gspread.exceptions.APIError) as e:
            pass

    def _validate_phone(self, proposed: str) -> bool:
        return (proposed.isdigit() or proposed == '') and len(proposed) <= 4

    def on_save(self):
        name = self.name_var.get().strip()
        phone = self.phone_var.get().strip()
        exp = self.exp_var.get()

        if not name or (len(phone) != 4 or not phone.isdigit()):
            messagebox.showwarning('입력 확인', '이름과 전화번호 4자리를 정확히 입력하세요.')
            return

        try:
            if int(self.inventory_vars[exp]['expected'].get()) <= 0:
                if not messagebox.askyesno("재고 경고", f"'{exp}'의 예상 재고가 모두 소진되었습니다. 그래도 예약하시겠습니까?"):
                    return
        except ValueError: pass

        try:
            ws, _ = self._ensure_ws()
            existing_phones = ws.col_values(3)[1:]
            if phone in existing_phones:
                if not messagebox.askyesno('중복 경고', '같은 전화번호가 이미 있습니다. 그래도 저장할까요?'):
                    return
            
            ws.append_row([datetime.now().strftime('%Y-%m-%d %H:%M:%S'), name, phone, exp, ''])
            self.update_inventory_display()
            
            messagebox.showinfo('완료', '저장되었습니다.')
            self.name_var.set('')
            self.phone_var.set('')
            self.name_entry.focus_set()
        except Exception as e:
            messagebox.showerror('저장 실패', f'오류가 발생했습니다: {e}')

    def show_list(self):
        top = tk.Toplevel(self)
        top.title('예약자 명단')
        top.geometry('800x550')

        action_frame = ttk.Frame(top)
        action_frame.pack(fill='x', padx=10, pady=5)

        cols = HEADERS
        tree = ttk.Treeview(top, columns=cols, show='headings')
        tree.tag_configure('attended', background='lightgrey')
        tree.tag_configure('no_show', background='#ffdddd')

        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=140 if c != 'Timestamp' else 160, anchor='center')
        
        tree.pack(side='top', fill='both', expand=True, padx=10, pady=(0, 10))
        
        vsb = ttk.Scrollbar(top, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side='right', fill='y')
        
        # --- Action Buttons --- #
        ttk.Button(action_frame, text="새로고침", command=lambda: self.manual_refresh(tree)).pack(side='left')

        selection_frame = ttk.Frame(action_frame)
        selection_frame.pack(side='right')

        delete_btn = ttk.Button(selection_frame, text="삭제", command=lambda: self.on_delete_selected(tree))
        complete_btn = ttk.Button(selection_frame, text="완료", command=lambda: self.on_set_status(tree, STATUS_COMPLETE))
        noshow_btn = ttk.Button(selection_frame, text="불참", command=lambda: self.on_set_status(tree, STATUS_NOSHOW))

        tree.bind('<<TreeviewSelect>>', lambda e: self.on_treeview_select(tree, delete_btn, complete_btn, noshow_btn, selection_frame))
        
        # Initial data load
        self.manual_refresh(tree)

    def populate_treeview(self, tree, rows):
        for item in tree.get_children():
            tree.delete(item)
        
        for i, row in enumerate(rows[1:], start=2):
            vals = (row + [''] * len(HEADERS))[:len(HEADERS)]
            status = vals[HEADERS.index('Status')] if len(vals) > HEADERS.index('Status') else ''
            
            tags = ()
            if status == STATUS_COMPLETE:
                tags = ('attended',)
            elif status == STATUS_NOSHOW:
                tags = ('no_show',)

            tree.insert('', 'end', values=vals, iid=str(i), tags=tags)

    def manual_refresh(self, tree):
        try:
            ws, _ = self._ensure_ws()
            rows = ws.get_all_values()
            self.populate_treeview(tree, rows)
            self.update_inventory_display(rows)
        except Exception as e:
            messagebox.showerror("새로고침 실패", f"데이터를 불러오는 중 오류가 발생했습니다.\n{e}")

    def on_treeview_select(self, tree, delete_btn, complete_btn, noshow_btn, frame):
        if tree.selection():
            frame.pack(side='right')
            delete_btn.pack(side='left', padx=5)
            complete_btn.pack(side='left', padx=5)
            noshow_btn.pack(side='left', padx=5)
            
            selected_item = tree.selection()[0]
            current_status = tree.item(selected_item, 'values')[HEADERS.index('Status')]

            if current_status == STATUS_COMPLETE:
                complete_btn.config(text="완료 취소")
            else:
                complete_btn.config(text="완료")

            if current_status == STATUS_NOSHOW:
                noshow_btn.config(text="불참 취소")
            else:
                noshow_btn.config(text="불참")
        else:
            # Hide the frame itself
            frame.pack_forget()

    def on_set_status(self, tree, new_status):
        if not tree.selection():
            messagebox.showwarning("선택 필요", "항목을 먼저 선택하세요.")
            return

        selected_item = tree.selection()[0]
        current_status = tree.item(selected_item, 'values')[HEADERS.index('Status')]

        status_to_set = new_status if current_status != new_status else ''
        
        row_num = int(selected_item)
        try:
            ws, _ = self._ensure_ws()
            status_col = HEADERS.index('Status') + 1
            ws.update_cell(row_num, status_col, status_to_set)
            self.manual_refresh(tree)

        except Exception as e:
            messagebox.showerror("업데이트 실패", f"Google 시트 상태 업데이트에 실패했습니다.\n{e}")

    def on_delete_selected(self, tree):
        if not tree.selection():
            messagebox.showwarning("선택 필요", "삭제할 항목을 먼저 선택하세요.")
            return

        if not messagebox.askyesno("삭제 확인", "정말로 선택된 항목을 삭제하시겠습니까?"):
            return

        sorted_items = sorted(tree.selection(), key=lambda x: int(x), reverse=True)
        
        try:
            ws, _ = self._ensure_ws()
            for item_id in sorted_items:
                ws.delete_rows(int(item_id))
                time.sleep(0.5)
            
            messagebox.showinfo("완료", "선택한 항목이 삭제되었습니다.")
            self.manual_refresh(tree)
        except Exception as e:
            messagebox.showerror("삭제 실패", f"항목 삭제 중 오류가 발생했습니다.\n{e}")

    def open_sheet(self):
        url = f'https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/edit'
        webbrowser.open(url)

if __name__ == '__main__':
    app = App()
    app.mainloop()