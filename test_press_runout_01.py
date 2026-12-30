import time
import socket
import os
import datetime
import sys
import ctypes
import traceback

def show_fatal_error(exc_type, exc, tb):
    """콘솔 창이 없으므로, 시작 중 발생한 오류를 로그에 남기고 창으로 알림"""
    detail = ''.join(traceback.format_exception(exc_type, exc, tb))
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'error_log.txt')
    try:
        with open(path, 'a', errors='replace') as f:
            f.write(f"[{datetime.datetime.now():%Y-%m-%d %H:%M:%S}] 프로그램 오류:\n{detail}\n")
    except Exception: pass
    ctypes.windll.user32.MessageBoxW(None, f"{exc_type.__name__}: {exc}\n\n자세한 내용: {path}", "프로그램 실행 오류", 0x10)

sys.excepthook = show_fatal_error

import openpyxl
from openpyxl import Workbook
from pymodbus.client import ModbusSerialClient
import serial
import re
import threading
import tkinter as tk
from tkinter import ttk, messagebox
import matplotlib.pyplot as plt
import platform
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import json

# Modbus RTU 설정
MODBUS_PORT = 'COM6'
BAUDRATE = 19200
STOPBITS = 1
PARITY = 'N'
BYTESIZE = 8
SLAVE_ID = 2
COIL_ADDRESS_SERIAL = 1700
COIL_ADDRESS_RS232 = 1703
REGISTER_ADDRESS_SERIAL = 41088 + 150

SERIAL_PORT = 'COM4'
SERIAL_BAUDRATE = 9600
SERIAL_TIMEOUT = 2
SEND_BYTES = bytes([0x02, 0x30, 0x31, 0x52, 0x43, 0x57, 0x54, 0x03])

RS232_PORT = 'COM1'
RS232_BAUDRATE = 38400
RS232_TIMEOUT = 2
RS232_RTSCTS = True
RS232_SEND = b'*r\r'

DATA_DIR = os.path.join(os.path.dirname(__file__), 'data')
if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)

CONFIG_FILE = os.path.join(os.path.dirname(__file__), 'config.json')
ERROR_LOG = os.path.join(os.path.dirname(__file__), 'error_log.txt')

# 판정 및 보정 설정 기본값
LOWER_LIMIT = 100
UPPER_LIMIT = 200
RUNOUT_FACTOR = 0.333
RUNOUT_LIMIT = 0.2
Y_LIM = 0.4

# 통신 관리용 전역 변수
consecutive_error_count = 0 # 연속적인 치명적 오류 횟수

def load_config():
    global RUNOUT_FACTOR, RUNOUT_LIMIT, LOWER_LIMIT, UPPER_LIMIT
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r') as f:
                config = json.load(f)
                RUNOUT_FACTOR = config.get('RUNOUT_FACTOR', 0.333)
                RUNOUT_LIMIT = config.get('RUNOUT_LIMIT', 0.2)
                LOWER_LIMIT = config.get('LOWER_LIMIT', 100)
                UPPER_LIMIT = config.get('UPPER_LIMIT', 200)
        except: pass

def save_config():
    try:
        config = {
            'RUNOUT_FACTOR': RUNOUT_FACTOR, 
            'RUNOUT_LIMIT': RUNOUT_LIMIT,
            'LOWER_LIMIT': LOWER_LIMIT,
            'UPPER_LIMIT': UPPER_LIMIT
        }
        with open(CONFIG_FILE, 'w') as f:
            json.dump(config, f, indent=4)
    except: pass

last_message = ('', 'black') # 화면 메시지 칸에 표시할 (내용, 색상)

def show_message(msg, color='black'):
    """메시지 칸에 표시할 내용을 지정 (실제 화면 갱신은 메인 스레드의 refresh_message에서 수행)"""
    global last_message
    one_line = ' '.join(str(msg).split())
    last_message = (f"[{datetime.datetime.now().strftime('%H:%M:%S')}] {one_line}", color)

def log_error(msg, color='red'):
    show_message(msg, color)
    now = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    try:
        with open(ERROR_LOG, 'a') as f:
            f.write(f"[{now}] {msg}\n")
    except Exception: pass # 로그 기록 실패로 통신 스레드가 멈추지 않도록 함

load_config()

data_list = []
runout_data_list = []
excel_filename = None
runout_excel_filename = None
current_date = None

# 1. 날짜별 파일 경로 설정 및 기존 데이터 불러오기
def open_daily_file(path, header):
    """파일이 있으면 기존 데이터를 읽어 반환하고, 없으면 새로 만든다"""
    values = []
    if os.path.exists(path):
        try:
            for row in openpyxl.load_workbook(path).active.iter_rows(min_row=2, values_only=True):
                if row[2] is not None: values.append(row[2])
        except Exception as e:
            log_error(f"기존 데이터 불러오기 실패 ({path}): {e}")
    else:
        new_wb = Workbook(); new_wb.active.append(header); new_wb.save(path)
    return values

def switch_daily_files(now):
    """날짜가 바뀌었으면 저장 파일과 그래프 데이터를 해당 날짜 것으로 교체"""
    global excel_filename, runout_excel_filename, data_list, runout_data_list, current_date
    date_str = now.strftime('%Y%m%d')
    if date_str == current_date:
        return
    press_path = os.path.join(DATA_DIR, date_str + '.xlsx')
    runout_path = os.path.join(DATA_DIR, date_str + '_runout.xlsx')
    press_values = open_daily_file(press_path, ['순번', '시간', '데이터', '판정'])
    runout_values = open_daily_file(runout_path, ['순번', '시간', '흔들림데이터', '판정'])
    # 두 파일이 모두 준비된 뒤에 교체 (실패 시 다음 시도에서 다시 처리)
    excel_filename, runout_excel_filename = press_path, runout_path
    data_list, runout_data_list = press_values, runout_values
    current_date = date_str

switch_daily_files(datetime.datetime.now())

def create_modbus_client():
    return ModbusSerialClient(
        port=MODBUS_PORT, baudrate=BAUDRATE, stopbits=STOPBITS, parity=PARITY, bytesize=BYTESIZE, timeout=3
    )

modbus_client = create_modbus_client()

# GUI 설정
if platform.system() == 'Windows': plt.rcParams['font.family'] = 'Malgun Gothic'
else: plt.rcParams['font.family'] = 'AppleGothic'
plt.rcParams['axes.unicode_minus'] = False

root = tk.Tk()
root.title('웜샤프트 통합 모니터링 시스템 (V11.0 - 통신 알람 기능)')
root.state('zoomed')

def on_closing():
    try: modbus_client.close()
    except: pass
    root.destroy()
    sys.exit(0)

root.protocol("WM_DELETE_WINDOW", on_closing)

fig, (ax, ax_runout) = plt.subplots(1, 2, figsize=(12, 5))
canvas = FigureCanvasTkAgg(fig, master=root)
canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

# 화면 맨 아래 한 줄 메시지 칸 (읽기 전용, 내용 복사 가능)
message_var = tk.StringVar()
message_entry = tk.Entry(root, textvariable=message_var, state='readonly', readonlybackground='#f5f5f5', font=('맑은 고딕', 12), relief=tk.SUNKEN, bd=2)
message_entry.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=(0, 5), before=canvas.get_tk_widget()) # 창이 작아도 가려지지 않도록 먼저 배치

def refresh_message():
    text, color = last_message
    if text != message_var.get():
        message_var.set(text)
        message_entry.config(fg=color)
    root.after(200, refresh_message)

def on_callback_error(exc_type, exc, tb):
    """버튼 등 화면 동작 중 발생한 오류를 메시지 칸과 로그에 표시"""
    log_error(f"화면 처리 오류: {exc_type.__name__}: {exc}")

root.report_callback_exception = on_callback_error
if not last_message[0]: show_message('프로그램 시작')
refresh_message()

status_label = tk.Label(root, text='상태: 대기중', font=('맑은 고딕', 12), fg='blue')
status_label.pack(pady=5)

control_frame = tk.Frame(root)
control_frame.pack(pady=10)

def restart_program(force=False):
    if force or messagebox.askyesno("재시작", "프로그램을 재시작하시겠습니까?"):
        try: modbus_client.close()
        except: pass
        python = sys.executable
        os.execl(python, python, *sys.argv)

def open_settings():
    settings_win = tk.Toplevel(root)
    settings_win.title("공정 설정 수정")
    settings_win.geometry("350x350")
    s_frame = tk.Frame(settings_win, padx=20, pady=20)
    s_frame.pack(expand=True)
    
    tk.Label(s_frame, text="흔들림 보정 계수:").grid(row=0, column=0, pady=10)
    factor_entry = tk.Entry(s_frame, width=10); factor_entry.insert(0, str(RUNOUT_FACTOR)); factor_entry.grid(row=0, column=1)
    
    tk.Label(s_frame, text="흔들림 상한값:").grid(row=1, column=0, pady=10)
    limit_entry = tk.Entry(s_frame, width=10); limit_entry.insert(0, str(RUNOUT_LIMIT)); limit_entry.grid(row=1, column=1)

    tk.Label(s_frame, text="압입력 하한값:").grid(row=2, column=0, pady=10)
    lower_entry = tk.Entry(s_frame, width=10); lower_entry.insert(0, str(LOWER_LIMIT)); lower_entry.grid(row=2, column=1)
    
    tk.Label(s_frame, text="압입력 상한값:").grid(row=3, column=0, pady=10)
    upper_entry = tk.Entry(s_frame, width=10); upper_entry.insert(0, str(UPPER_LIMIT)); upper_entry.grid(row=3, column=1)

    def save_settings_action():
        global RUNOUT_FACTOR, RUNOUT_LIMIT, LOWER_LIMIT, UPPER_LIMIT
        try:
            RUNOUT_FACTOR = float(factor_entry.get())
            RUNOUT_LIMIT = float(limit_entry.get())
            LOWER_LIMIT = float(lower_entry.get())
            UPPER_LIMIT = float(upper_entry.get())
            save_config(); update_graph(); messagebox.showinfo("성공", "저장되었습니다."); settings_win.destroy()
        except: messagebox.showerror("오류", "숫자를 입력하세요.")
    tk.Button(s_frame, text="적용 및 저장", command=save_settings_action, bg='#e1e1e1', width=15).grid(row=4, column=0, columnspan=2, pady=20)

tk.Button(control_frame, text="설정", command=open_settings, width=15, height=2).pack(side=tk.LEFT, padx=10)
tk.Button(control_frame, text="프로그램 재시작", command=lambda: restart_program(False), width=15, height=2, bg='#fff3cd').pack(side=tk.LEFT, padx=10)
tk.Button(control_frame, text="프로그램 종료", command=on_closing, width=15, height=2, bg='#f8d7da').pack(side=tk.LEFT, padx=10)

def update_graph():
    ax.clear(); ax.grid(True); ax.set_title('웜샤프트 압입력 추이'); ax.set_ylim(0, 300); ax.set_ylabel('압입력 (kg)')
    ax.axhline(LOWER_LIMIT, color='red', ls='--'); ax.axhline(UPPER_LIMIT, color='red', ls='--')
    
    if data_list:
        display_data = data_list[-50:]
        start_x = max(1, len(data_list) - 49)
        x_indices = range(start_x, start_x + len(display_data))
        ax.plot(x_indices, display_data, 'b-o', markersize=3)
        ax.set_xlim(start_x, start_x + 49)
        ax.text(0.5, 0.5, f'{data_list[-1]} kg', transform=ax.transAxes, fontsize=60, color='blue', alpha=0.3, ha='center', va='center', fontweight='bold')
    else:
        ax.set_xlim(1, 50)
    
    ax_runout.clear(); ax_runout.grid(True); ax_runout.set_title('흔들림 데이터 추이'); ax_runout.set_ylim(0, Y_LIM); ax_runout.set_ylabel('흔들림 (mm)')
    ax_runout.axhline(RUNOUT_LIMIT, color='red', ls='--')
    
    if runout_data_list:
        display_runout = runout_data_list[-50:]
        start_x_runout = max(1, len(runout_data_list) - 49)
        x_indices_runout = range(start_x_runout, start_x_runout + len(display_runout))
        ax_runout.plot(x_indices_runout, display_runout, 'g-o', markersize=3)
        ax_runout.set_xlim(start_x_runout, start_x_runout + 49)
        ax_runout.text(0.5, 0.5, f'{runout_data_list[-1]} mm', transform=ax_runout.transAxes, fontsize=60, color='green', alpha=0.3, ha='center', va='center', fontweight='bold')
    else:
        ax_runout.set_xlim(1, 50)
    canvas.draw()

update_graph()

# --- 통신 알람 (프로그램을 멈추지 않고, 통신이 복구되면 자동 해제) ---
active_alarms = {} # {구분: 표시할 메시지}
alarm_label = tk.Label(root, font=('맑은 고딕', 16, 'bold'), fg='white', bg='#c62828', pady=10)

def set_alarm(key, msg):
    if key not in active_alarms:
        started = datetime.datetime.now().strftime('%m-%d %H:%M:%S')
        active_alarms[key] = f'[통신 알람 {started}] {msg}'
        log_error(f"알람 발생: {msg}")

def clear_alarm(key):
    if active_alarms.pop(key, None) is not None:
        log_error(f"알람 자동 해제: {key} 통신 복구", color='green')
        return True
    return False

def refresh_alarm_label():
    """화면 갱신은 메인 스레드에서만 수행"""
    text = '\n'.join(list(active_alarms.values()))
    if text != alarm_label.cget('text'):
        alarm_label.config(text=text, wraplength=max(400, root.winfo_width() - 40)) # 좁은 화면에서는 줄바꿈
        if text: alarm_label.pack(fill=tk.X, before=canvas.get_tk_widget())
        else: alarm_label.pack_forget()
    root.after(500, refresh_alarm_label)

refresh_alarm_label()

def data_thread():
    global consecutive_error_count, modbus_client
    prev_state_serial = False
    prev_state_rs232 = False

    while True: # 전체 루프: Modbus 재연결을 위해
        if modbus_client.connect():
            # 포트가 열려도 설비 전원이 꺼져 있을 수 있으므로, 알람은 실제 응답을 받은 뒤에 해제
            consecutive_error_count = 0
            comm_ok = False
            while True:
                try:
                    # 1. Modbus 폴링
                    coil_result_serial = modbus_client.read_coils(address=COIL_ADDRESS_SERIAL, count=1, device_id=SLAVE_ID)
                    coil_result_rs232 = modbus_client.read_coils(address=COIL_ADDRESS_RS232, count=1, device_id=SLAVE_ID)
                    
                    if coil_result_serial.isError() or coil_result_rs232.isError():
                        raise Exception("Modbus Read Error")
                    
                    consecutive_error_count = 0 
                    recovered = clear_alarm('Modbus')
                    if not comm_ok:
                        comm_ok = True
                        status_label.config(text='Modbus 통신 복구 - 정상 운용 중' if recovered else 'Modbus 통신 정상 (COM6)', fg='green')
                    # --- 압입력 수집 로직 ---
                    current_state_serial = coil_result_serial.bits[0]
                    if not prev_state_serial and current_state_serial:
                        success = False
                        for i in range(1, 6):
                            try:
                                with serial.Serial(SERIAL_PORT, SERIAL_BAUDRATE, timeout=SERIAL_TIMEOUT) as ser:
                                    ser.write(SEND_BYTES); time.sleep(0.2)
                                    response = ser.read(32).decode(errors='ignore')
                                    match = re.search(r'(\d{6})kg', response)
                                    if match:
                                        value_int = int(match.group(1))
                                        judge = 'OK' if LOWER_LIMIT <= value_int <= UPPER_LIMIT else 'NG'
                                        now = datetime.datetime.now()
                                        switch_daily_files(now)
                                        wb = openpyxl.load_workbook(excel_filename); ws = wb.active
                                        ws.append([ws.max_row, now.strftime('%H:%M:%S'), value_int, judge]); wb.save(excel_filename)
                                        data_list.append(value_int); update_graph()
                                        modbus_client.write_register(address=REGISTER_ADDRESS_SERIAL, value=value_int, device_id=SLAVE_ID)
                                        status_label.config(text=f'압입 완료: {value_int}kg', fg='black')
                                        show_message(f'압입력 {value_int}kg {judge} 저장', 'black' if judge == 'OK' else 'red')
                                        success = True; break
                            except Exception as e:
                                show_message(f'압입 센서(COM4) 오류 ({i}/5): {e}', 'red')
                                status_label.config(text=f'압입 센서 재시도 중 ({i}/5)...', fg='orange')
                                time.sleep(1)
                        if success:
                            clear_alarm('압입 센서')
                        else:
                            log_error("압입 센서 수집 5회 실패")
                            set_alarm('압입 센서', "압입 센서(COM4) 수집 5회 실패 - 케이블 연결을 확인하세요. (다음 측정 성공 시 자동 해제)")

                    prev_state_serial = current_state_serial

                    # --- 흔들림 수집 로직 ---
                    current_state_rs232 = coil_result_rs232.bits[0]
                    if not prev_state_rs232 and current_state_rs232:
                        success = False
                        for i in range(1, 6):
                            try:
                                with serial.Serial(RS232_PORT, RS232_BAUDRATE, timeout=RS232_TIMEOUT, rtscts=RS232_RTSCTS) as ser:
                                    ser.write(RS232_SEND); time.sleep(0.2)
                                    response = ser.readline().decode(errors='ignore').strip()
                                    if re.match(r'^A\+\d+\.\d+$', response):
                                        val = round(float(response.replace('A+', '')) * RUNOUT_FACTOR, 3)
                                        judge = 'OK' if val <= RUNOUT_LIMIT else 'NG'
                                        now = datetime.datetime.now()
                                        switch_daily_files(now)
                                        wb_r = openpyxl.load_workbook(runout_excel_filename); ws_r = wb_r.active
                                        ws_r.append([ws_r.max_row, now.strftime('%H:%M:%S'), val, judge]); wb_r.save(runout_excel_filename)
                                        runout_data_list.append(val); update_graph()
                                        status_label.config(text=f'흔들림 완료: {val}mm', fg='black')
                                        show_message(f'흔들림 {val}mm {judge} 저장', 'black' if judge == 'OK' else 'red')
                                        success = True; break
                            except Exception as e:
                                show_message(f'흔들림 센서(COM1) 오류 ({i}/5): {e}', 'red')
                                status_label.config(text=f'흔들림 센서 재시도 중 ({i}/5)...', fg='orange')
                                time.sleep(1)
                        if success:
                            clear_alarm('흔들림 센서')
                        else:
                            log_error("흔들림 센서 수집 5회 실패")
                            set_alarm('흔들림 센서', "흔들림 센서(COM1) 수집 5회 실패 - 전원 및 연결을 확인하세요. (다음 측정 성공 시 자동 해제)")

                    prev_state_rs232 = current_state_rs232

                except Exception as e:
                    consecutive_error_count += 1
                    comm_ok = False
                    if 'Modbus' in active_alarms:
                        # 알람 중에는 같은 오류를 반복 기록하지 않고 재시도만 계속
                        status_label.config(text='설비(PLC) 응답 대기 중 - 자동 재시도 중...', fg='red')
                    else:
                        status_label.config(text=f'Modbus 오류 ({consecutive_error_count}/5): {e}', fg='red')
                        log_error(f"Modbus 폴링 에러: {e}")
                    if consecutive_error_count >= 5:
                        set_alarm('Modbus', "설비(PLC, COM6) 응답 없음 - 설비 전원 또는 통신선을 확인하세요. (통신 복구 시 자동 해제)")
                        break # 내측 루프를 빠져나가 재연결 시도
                    time.sleep(0.5)

                time.sleep(0.5)
        else:
            status_label.config(text='Modbus 포트(COM6) 연결 실패 - 자동 재시도 중...', fg='red')
            set_alarm('Modbus', "COM6 포트를 열 수 없음 - 포트 연결을 확인하세요. (통신 복구 시 자동 해제)")
            time.sleep(5)

        # 이전 연결을 정리하고 새 클라이언트로 재연결
        try: modbus_client.close()
        except Exception: pass
        modbus_client = create_modbus_client()
threading.Thread(target=data_thread, daemon=True).start()
root.mainloop()
