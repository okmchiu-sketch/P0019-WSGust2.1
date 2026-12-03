import configparser
import csv
import json
import math
import os
import logging
import re
import subprocess
import sys
import msvcrt
import zlib
from pathlib import Path
from datetime import datetime, timedelta
import pandas as pd
from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, PatternFill, Font

DATE_PATTERN = re.compile(r'(?<!\d)(\d{4}-\d{2}-\d{2})(?!\d)')
DATETIME_PATTERN = re.compile(r'^\d{4}-\d{2}-\d{2}-\d{2}$')
POLICY_STATION_COLUMNS = ('主測站代號', '備用測站1代號', '備用測站2代號')

def get_app_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)

    return os.path.dirname(os.path.abspath(__file__))

def get_resource_path(file_name):
    resource_directory = getattr(sys, '_MEIPASS', get_app_dir())
    return os.path.join(resource_directory, file_name)

def open_with_default_app(file_path):
    """開啟外部程式時，避免其繼承 PyInstaller 的暫存 DLL 搜尋路徑。"""
    if not getattr(sys, 'frozen', False):
        os.startfile(file_path)
        return

    import ctypes

    kernel32 = ctypes.windll.kernel32
    kernel32.SetDllDirectoryW(None)
    try:
        os.startfile(file_path)
    finally:
        kernel32.SetDllDirectoryW(getattr(sys, '_MEIPASS', None))

def resolve_config_path(config_file):
    if os.path.isabs(config_file):
        return config_file

    if os.path.exists(config_file):
        return os.path.abspath(config_file)

    script_dir = get_app_dir()
    script_config = os.path.join(script_dir, config_file)
    if os.path.exists(script_config):
        return script_config

    return os.path.abspath(config_file)

def _is_finite_number(value):
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return False
    return not isinstance(value, float) or math.isfinite(value)

def _load_rule_rows(config, option_name, value_name, require_integer_value=False):
    if not config.has_section('RULES'):
        raise ValueError('config-codis.ini 缺少 [RULES] 區段')
    if not config.has_option('RULES', option_name):
        raise ValueError(f'config-codis.ini 的 [RULES] 缺少 {option_name} 參數')

    try:
        rows = json.loads(config.get('RULES', option_name))
    except (json.JSONDecodeError, TypeError) as error:
        raise ValueError(
            f'config-codis.ini 的 [RULES] {option_name} 不是有效的 JSON 陣列: {error}'
        ) from error

    if not isinstance(rows, list) or not rows:
        raise ValueError(f'config-codis.ini 的 [RULES] {option_name} 必須是非空白陣列')

    validated_rows = []
    previous_upper = None
    for row_number, row in enumerate(rows, start=1):
        if not isinstance(row, list) or len(row) != 3:
            raise ValueError(
                f'config-codis.ini 的 [RULES] {option_name} 第 {row_number} 筆必須包含 3 個值'
            )

        if option_name == 'payout_rules':
            lower, upper, rule_value = row
        else:
            rule_value, lower, upper = row

        if not _is_finite_number(lower):
            raise ValueError(f'{option_name} 第 {row_number} 筆下限必須是有限數字')
        if upper is not None and not _is_finite_number(upper):
            raise ValueError(f'{option_name} 第 {row_number} 筆上限必須是有限數字或 null')
        if upper is not None and lower > upper:
            raise ValueError(f'{option_name} 第 {row_number} 筆下限不可大於上限')
        if previous_upper is None and validated_rows:
            raise ValueError(f'{option_name} 的 null 上限只能出現在最後一筆')
        if previous_upper is not None and lower <= previous_upper:
            raise ValueError(f'{option_name} 第 {row_number} 筆與前一筆區間重疊或順序錯誤')

        if require_integer_value:
            if not isinstance(rule_value, int) or isinstance(rule_value, bool):
                raise ValueError(f'{option_name} 第 {row_number} 筆{value_name}必須是整數')
        elif not _is_finite_number(rule_value):
            raise ValueError(f'{option_name} 第 {row_number} 筆{value_name}必須是有限數字')

        validated_rows.append(tuple(row))
        previous_upper = upper

    return tuple(validated_rows)

def parse_calculation_rules(config):
    payout_rules = _load_rule_rows(config, 'payout_rules', '賠付比例')
    wind_level_rules = _load_rule_rows(
        config,
        'wind_level_rules',
        '風力級數',
        require_integer_value=True,
    )
    return payout_rules, wind_level_rules

def load_calculation_rules(config_file='config-codis.ini'):
    config_file = resolve_config_path(config_file)
    if not os.path.exists(config_file):
        raise FileNotFoundError(f'找不到config-codis.ini: {config_file}')

    config = configparser.ConfigParser()
    loaded_files = config.read(config_file, encoding='utf-8')
    if not loaded_files:
        raise ValueError(f'無法讀取config-codis.ini: {config_file}')
    return parse_calculation_rules(config)

def extract_date_from_filename(file_path):
    match = DATE_PATTERN.search(file_path.stem)
    if not match:
        return None

    try:
        return datetime.strptime(match.group(1), '%Y-%m-%d').date()
    except ValueError:
        return None

def extract_station_from_filename(file_path):
    match = DATE_PATTERN.search(file_path.stem)
    if not match:
        return None

    station_code = file_path.stem[:match.start()].rstrip('-_ ')
    return station_code or None

def prompt_date(prompt_text):
    while True:
        value = input(prompt_text).strip()
        if not DATETIME_PATTERN.fullmatch(value):
            print("日期格式錯誤，請輸入 YYYY-MM-DD-HH，小時 HH 範圍為 01-24，例如：2026-05-01-01")
            continue

        try:
            return parse_datetime_with_hour_24(value, allow_zero_hour=False)
        except ValueError:
            print("日期格式錯誤，請輸入 YYYY-MM-DD-HH，小時 HH 範圍為 01-24，例如：2026-05-01-01")

def prompt_datetime_range_gui():
    import calendar
    import tkinter as tk
    from tkinter import messagebox, ttk

    result = {}
    root = tk.Tk()
    root.title("富邦產險－香蕉參數保險－P0019 最大風速資料處理")
    root.resizable(False, False)

    today = datetime.now()
    year_values = [str(year) for year in range(2000, today.year + 6)]
    month_values = [f'{month:02d}' for month in range(1, 13)]
    hour_values = [f'{hour:02d}' for hour in range(1, 25)]

    frame = ttk.Frame(root, padding=20)
    frame.grid(row=0, column=0, sticky='nsew')

    banana_image_path = get_resource_path('banana_gui.png')
    if os.path.exists(banana_image_path):
        banana_image = tk.PhotoImage(file=banana_image_path)
        largest_dimension = max(banana_image.width(), banana_image.height())
        subsample_factor = max(1, (largest_dimension + 95) // 96)
        banana_image = banana_image.subsample(subsample_factor, subsample_factor)
        ttk.Label(frame, image=banana_image).grid(row=0, column=0, columnspan=5, pady=(0, 8))
        root.banana_image = banana_image

    ttk.Label(frame, text="請輸入資料處理的日期時間範圍", font=('Microsoft JhengHei UI', 12, 'bold')).grid(
        row=1, column=0, columnspan=5, pady=(0, 16)
    )
    ttk.Label(frame, text="請使用下拉選單選擇年、月、日、時").grid(
        row=2, column=0, columnspan=5, pady=(0, 12)
    )

    for column, label in enumerate(('年', '月', '日', '時'), start=1):
        ttk.Label(frame, text=label).grid(row=3, column=column, pady=(0, 2))

    def create_datetime_selectors(row, label, default_hour):
        variables = {
            'year': tk.StringVar(value=str(today.year)),
            'month': tk.StringVar(value=f'{today.month:02d}'),
            'day': tk.StringVar(value=f'{today.day:02d}'),
            'hour': tk.StringVar(value=default_hour),
        }

        ttk.Label(frame, text=label).grid(row=row, column=0, sticky='e', padx=(0, 8), pady=5)
        year_box = ttk.Combobox(
            frame, textvariable=variables['year'], values=year_values, width=6, state='readonly'
        )
        month_box = ttk.Combobox(
            frame, textvariable=variables['month'], values=month_values, width=4, state='readonly'
        )
        day_box = ttk.Combobox(frame, textvariable=variables['day'], width=4, state='readonly')
        hour_box = ttk.Combobox(
            frame, textvariable=variables['hour'], values=hour_values, width=4, state='readonly'
        )
        year_box.grid(row=row, column=1, padx=3, pady=5)
        month_box.grid(row=row, column=2, padx=3, pady=5)
        day_box.grid(row=row, column=3, padx=3, pady=5)
        hour_box.grid(row=row, column=4, padx=3, pady=5)

        def refresh_days(_event=None):
            last_day = calendar.monthrange(int(variables['year'].get()), int(variables['month'].get()))[1]
            day_values = [f'{day:02d}' for day in range(1, last_day + 1)]
            day_box.configure(values=day_values)
            if variables['day'].get() not in day_values:
                variables['day'].set(day_values[-1])

        year_box.bind('<<ComboboxSelected>>', refresh_days)
        month_box.bind('<<ComboboxSelected>>', refresh_days)
        refresh_days()
        return variables, year_box

    start_vars, start_year_box = create_datetime_selectors(4, "開始時間", '01')
    end_vars, _ = create_datetime_selectors(5, "結束時間", '24')

    manual_adjust_var = tk.BooleanVar(value=False)
    option_frame = ttk.Frame(frame)
    option_frame.grid(row=6, column=0, columnspan=5, pady=(12, 0))
    ttk.Label(option_frame, text="是否手動調整風速資料檔：").grid(row=0, column=0, padx=(0, 6))
    ttk.Radiobutton(option_frame, text="否", variable=manual_adjust_var, value=False).grid(
        row=0, column=1, padx=4
    )
    ttk.Radiobutton(
        option_frame,
        text="是（開啟 merged_WSGust.xlsx）",
        variable=manual_adjust_var,
        value=True,
    ).grid(row=0, column=2, padx=4)

    button_frame = ttk.Frame(frame)
    button_frame.grid(row=7, column=0, columnspan=5, pady=(18, 0))

    def submit():
        try:
            start_date = parse_datetime_with_hour_24(
                f"{start_vars['year'].get()}-{start_vars['month'].get()}-{start_vars['day'].get()}-{start_vars['hour'].get()}",
                allow_zero_hour=False,
            )
            end_date = parse_datetime_with_hour_24(
                f"{end_vars['year'].get()}-{end_vars['month'].get()}-{end_vars['day'].get()}-{end_vars['hour'].get()}",
                allow_zero_hour=False,
            )
        except ValueError:
            messagebox.showerror(
                "日期時間格式錯誤",
                "請重新選擇有效的年、月、日、時。",
                parent=root,
            )
            return

        if start_date > end_date:
            messagebox.showerror("日期範圍錯誤", "開始日期時間不可晚於結束日期時間。", parent=root)
            return

        result['value'] = (start_date, end_date, manual_adjust_var.get())
        root.destroy()

    def cancel():
        root.destroy()

    ttk.Button(button_frame, text="開始執行", command=submit).grid(row=0, column=0, padx=6)
    ttk.Button(button_frame, text="取消", command=cancel).grid(row=0, column=1, padx=6)

    root.bind('<Return>', lambda _event: submit())
    root.bind('<Escape>', lambda _event: cancel())
    root.protocol('WM_DELETE_WINDOW', cancel)
    start_year_box.focus_set()

    root.update_idletasks()
    x = (root.winfo_screenwidth() - root.winfo_width()) // 2
    y = (root.winfo_screenheight() - root.winfo_height()) // 2
    root.geometry(f'+{x}+{y}')
    root.mainloop()
    return result.get('value')

def show_gui_message(message_type, title, message):
    import tkinter as tk
    from tkinter import messagebox

    root = tk.Tk()
    root.withdraw()
    if message_type == 'error':
        messagebox.showerror(title, message, parent=root)
    else:
        messagebox.showinfo(title, message, parent=root)
    root.destroy()

def show_auto_close_message(title, message, seconds=10):
    import tkinter as tk
    from tkinter import ttk

    root = tk.Tk()
    root.title(title)
    root.resizable(False, False)
    root.attributes('-topmost', True)

    frame = ttk.Frame(root, padding=24)
    frame.grid(row=0, column=0, sticky='nsew')
    ttk.Label(frame, text=message, justify='left', wraplength=480).grid(row=0, column=0)

    countdown_var = tk.StringVar()
    ttk.Label(frame, textvariable=countdown_var, foreground='#666666').grid(row=1, column=0, pady=(16, 0))

    def update_countdown(remaining):
        if remaining <= 0:
            root.destroy()
            return
        countdown_var.set(f'{remaining} 秒後自動關閉')
        root.after(1000, update_countdown, remaining - 1)

    root.update_idletasks()
    x = (root.winfo_screenwidth() - root.winfo_width()) // 2
    y = (root.winfo_screenheight() - root.winfo_height()) // 2
    root.geometry(f'+{x}+{y}')
    root.bind('<Escape>', lambda _event: root.destroy())
    root.after(500, lambda: root.attributes('-topmost', False))
    update_countdown(seconds)
    root.mainloop()

def create_policy_progress_window(total_count):
    import tkinter as tk
    from tkinter import ttk

    root = tk.Tk()
    root.title('保單資料處理進度')
    root.resizable(False, False)
    root.attributes('-topmost', True)
    root.protocol('WM_DELETE_WINDOW', lambda: None)

    frame = ttk.Frame(root, padding=24)
    frame.grid(row=0, column=0, sticky='nsew')
    content_column = 0
    progress_image_path = get_resource_path('banana_gui.png')
    if os.path.exists(progress_image_path):
        progress_image = tk.PhotoImage(file=progress_image_path)
        largest_dimension = max(progress_image.width(), progress_image.height())
        subsample_factor = max(1, (largest_dimension + 71) // 72)
        progress_image = progress_image.subsample(subsample_factor, subsample_factor)
        root.iconphoto(True, progress_image)
        ttk.Label(frame, image=progress_image).grid(row=0, column=0, rowspan=3, padx=(0, 18))
        root.progress_image = progress_image
        content_column = 1

    status_var = tk.StringVar(value=f'處理共 {total_count} 筆，目前處理第 0 筆資料')
    percentage_var = tk.StringVar(value='完成度：0.0%')
    ttk.Label(frame, textvariable=status_var, font=('Microsoft JhengHei UI', 11, 'bold')).grid(
        row=0, column=content_column, sticky='w'
    )
    ttk.Label(frame, textvariable=percentage_var, foreground='#555555').grid(
        row=1, column=content_column, sticky='w', pady=(8, 0)
    )
    progress_bar = ttk.Progressbar(frame, length=420, maximum=max(total_count, 1), mode='determinate')
    progress_bar.grid(row=2, column=content_column, pady=(10, 0))

    root.update_idletasks()
    x = (root.winfo_screenwidth() - root.winfo_width()) // 2
    y = (root.winfo_screenheight() - root.winfo_height()) // 2
    root.geometry(f'+{x}+{y}')
    root.update()

    def update_progress(current_count):
        status_var.set(f'處理共 {total_count} 筆，目前處理第 {current_count} 筆資料')
        percentage = current_count / total_count * 100 if total_count else 100
        percentage_var.set(f'完成度：{percentage:.1f}%')
        progress_bar['value'] = current_count
        root.update_idletasks()
        root.update()

    return root, update_progress

def iter_policy_rows_with_progress(policy_df, show_progress):
    if not show_progress:
        yield from policy_df.iterrows()
        return

    progress_window, update_progress = create_policy_progress_window(len(policy_df))
    try:
        for current_count, policy_item in enumerate(policy_df.iterrows(), start=1):
            update_progress(current_count)
            yield policy_item
    finally:
        try:
            progress_window.destroy()
        except Exception:
            pass

def open_policy_excel_file(config_file='config-codis.ini'):
    config_file = resolve_config_path(config_file)
    config = configparser.ConfigParser()
    config.read(config_file, encoding='utf-8')
    policy_file = get_config_value_path(config, config_file, 'policy_file')
    if not policy_file:
        raise ValueError('config-codis.ini 缺少 policy_file 參數')
    if not os.path.exists(policy_file):
        raise FileNotFoundError(f'找不到保單 Excel 檔案: {policy_file}')
    open_with_default_app(policy_file)
    return policy_file

def manually_adjust_wind_data_file(config_file='config-codis.ini'):
    import tkinter as tk
    from tkinter import messagebox

    config_file = resolve_config_path(config_file)
    config = configparser.ConfigParser()
    config.read(config_file, encoding='utf-8')
    output_directory = get_config_value_path(config, config_file, 'output_directory')
    wind_data_file = get_output_file_path(config, config_file, output_directory)

    if not os.path.exists(wind_data_file):
        raise FileNotFoundError(f"找不到風速資料檔: {wind_data_file}")

    open_with_default_app(wind_data_file)

    root = tk.Tk()
    root.withdraw()
    should_continue = messagebox.askokcancel(
        "手動調整風速資料檔－重要提醒",
        f"已開啟風速資料檔：\n{wind_data_file}\n\n"
        "！！！請勿手動關閉 EXCEL！！！\n\n"
        "完成調整後，請保持 EXCEL 開啟，並回到此視窗按「確定」。\n"
        "程式會自動儲存並關閉所有 Excel 活頁簿，再繼續處理。\n\n"
        "按「取消」將中止後續處理。",
        parent=root,
    )
    root.destroy()
    if should_continue:
        save_and_close_all_excel_workbooks(wind_data_file)
    return should_continue

def save_and_close_all_excel_workbooks(file_path):
    powershell_script = r'''
$targetPath = [IO.Path]::GetFullPath($env:P0019_WIND_DATA_FILE)
$excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
$targetWorkbook = $null
$openWorkbooks = @($excel.Workbooks)

foreach ($workbook in $openWorkbooks) {
    if ([IO.Path]::GetFullPath($workbook.FullName) -ieq $targetPath) {
        $targetWorkbook = $workbook
        break
    }
}

if ($null -eq $targetWorkbook) {
    Write-Error "找不到已開啟的風速資料檔：$targetPath"
    exit 2
}

foreach ($workbook in $openWorkbooks) {
    if ([string]::IsNullOrWhiteSpace($workbook.Path)) {
        Write-Error "發現尚未命名的 Excel 活頁簿，為避免資料遺失，已取消自動關閉。"
        exit 3
    }
}

foreach ($workbook in $openWorkbooks) {
    $workbook.Save()
}

foreach ($workbook in @($excel.Workbooks)) {
    $workbook.Close($true)
}

$excel.Quit()
'''
    environment = os.environ.copy()
    environment['P0019_WIND_DATA_FILE'] = os.path.abspath(file_path)
    creation_flags = subprocess.CREATE_NO_WINDOW if hasattr(subprocess, 'CREATE_NO_WINDOW') else 0
    completed = subprocess.run(
        [
            'powershell.exe',
            '-NoLogo',
            '-NoProfile',
            '-NonInteractive',
            '-Command',
            powershell_script,
        ],
        env=environment,
        capture_output=True,
        text=True,
        creationflags=creation_flags,
    )
    if completed.returncode != 0:
        error_message = completed.stderr.strip() or completed.stdout.strip()
        raise RuntimeError(f"無法自動儲存並關閉所有 Excel 活頁簿：{error_message}")

def parse_datetime_with_hour_24(value, allow_zero_hour=True):
    match = re.fullmatch(r'(\d{4}-\d{2}-\d{2})-(\d{2})', str(value).strip())
    if not match:
        raise ValueError(f"日期格式錯誤: {value}")

    date_part, hour_part = match.groups()
    hour = int(hour_part)
    base_date = datetime.strptime(date_part, '%Y-%m-%d')

    if hour == 0 and not allow_zero_hour:
        raise ValueError(f"小時必須為 01-24: {value}")
    if 0 <= hour <= 23:
        return base_date + timedelta(hours=hour)
    if hour == 24:
        return base_date + timedelta(days=1)

    raise ValueError(f"小時必須為 00-24: {value}")

def format_datetime_with_hour_24(value):
    if value.hour == 0:
        source_date = (value - timedelta(days=1)).strftime('%Y-%m-%d')
        return f'{source_date}-24'
    return value.strftime('%Y-%m-%d-%H')

def build_timestamp_from_csv_hour(date_str, hour_value):
    hour_int = int(float(str(hour_value).strip()))
    if not 0 <= hour_int <= 24:
        raise ValueError(f"小時必須為 00-24: {hour_value}")

    timestamp_key = f"{date_str}-{hour_int:02d}"
    timestamp_dt = parse_datetime_with_hour_24(timestamp_key)
    return timestamp_key, timestamp_dt

def wait_for_any_key(message="請按任意鍵，繼續執行......"):
    print(message, end='', flush=True)
    msvcrt.getch()
    print()

def load_policy_station_codes(config_file='config-codis.ini'):
    config_file = resolve_config_path(config_file)
    if not os.path.exists(config_file):
        raise FileNotFoundError(f"找不到config-codis.ini: {config_file}")

    config = configparser.ConfigParser()
    config.read(config_file, encoding='utf-8')
    policy_file = config.get('DEFAULT', 'policy_file', fallback='').strip()
    if not policy_file:
        raise ValueError("config-codis.ini 缺少 policy_file 參數")

    if not os.path.isabs(policy_file):
        policy_file = os.path.join(os.path.dirname(config_file), policy_file)

    ensure_parent_directory(policy_file)
    if not os.path.exists(policy_file):
        raise FileNotFoundError(f"找不到 policy_file: {policy_file}")

    df = pd.read_excel(policy_file, dtype=str)
    station_codes = set()
    for column in POLICY_STATION_COLUMNS:
        if column not in df.columns:
            raise ValueError(f"policy_file 缺少欄位: {column}")

        for value in df[column].dropna():
            station_code = str(value).strip()
            if station_code:
                station_codes.add(station_code)

    return station_codes, policy_file

def get_config_value_path(config, config_file, key, fallback=''):
    value = config.get('DEFAULT', key, fallback=fallback).strip()
    if not value:
        return ''

    if os.path.isabs(value):
        return value

    return os.path.join(os.path.dirname(config_file), value)

def ensure_directory(directory, logger=None, label='目錄'):
    if not directory:
        return

    if not os.path.exists(directory):
        os.makedirs(directory)
        message = f"創建{label}: {directory}"
        if logger is not None:
            logger.info(message)
        else:
            print(message)

def ensure_parent_directory(file_path, logger=None, label='檔案目錄'):
    directory = os.path.dirname(file_path)
    ensure_directory(directory, logger, label)

def get_output_file_path(config, config_file, output_directory=None):
    wind_data_file = config.get('DEFAULT', 'wind_data_file', fallback='').strip()
    if not wind_data_file:
        raise ValueError("config-codis.ini 缺少 wind_data_file 參數")

    if os.path.isabs(wind_data_file):
        return wind_data_file

    if output_directory is None:
        output_directory = get_config_value_path(config, config_file, 'output_directory')
    if not output_directory:
        output_directory = os.path.dirname(config_file)

    return os.path.join(output_directory, wind_data_file)

def get_source_date_and_hour(timestamp):
    if timestamp.hour == 0:
        return (timestamp - timedelta(days=1)).date(), 24
    return timestamp.date(), timestamp.hour

def get_source_date_bounds(start_date, end_date):
    start_source_date, _ = get_source_date_and_hour(start_date)
    end_source_date, _ = get_source_date_and_hour(end_date)
    return start_source_date, end_source_date

def write_missing_codis_log(missing_items, start_date, end_date):
    log_directory = os.path.join(get_app_dir(), 'LOG')
    ensure_directory(log_directory, label='缺漏觀測站 Log 目錄')
    log_timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    log_path = os.path.join(log_directory, f'CODIS缺漏觀測站_{log_timestamp}.log')
    log_lines = [
        'CODIS 缺漏觀測站資料檢查',
        f"檢查時間: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"開始時間: {format_datetime_with_hour_24(start_date)}",
        f"結束時間: {format_datetime_with_hour_24(end_date)}",
        f'缺漏筆數: {len(missing_items)}',
        '',
        '測站代號\t日期\t缺漏原因',
    ]
    log_lines.extend(
        f'{station_code}\t{source_date}\t{reason}'
        for station_code, source_date, reason in missing_items
    )
    with open(log_path, 'w', encoding='utf-8-sig') as log_file:
        log_file.write('\n'.join(log_lines))
    return log_path

def find_wsgust_column_index(columns):
    for column_index, column_name in enumerate(columns):
        normalized_name = str(column_name).strip()
        if (
            normalized_name in {'最大瞬間風(m/s) ', '最大瞬間風'}
            or 'WSGust' in normalized_name
        ):
            return column_index
    return None

def check_codis_station_data(config_file, start_date, end_date, logger=None):
    config_file = resolve_config_path(config_file)
    if logger is None:
        logger = setup_logging()

    config = configparser.ConfigParser()
    config.read(config_file, encoding='utf-8')
    codis_directory = get_config_value_path(
        config,
        config_file,
        'codis_directory',
        fallback=config.get('DEFAULT', 'directory', fallback=''),
    )
    if not codis_directory:
        raise ValueError('config-codis.ini 缺少 codis_directory 參數')
    if not os.path.isdir(codis_directory):
        raise FileNotFoundError(f'找不到 CODIS 目錄: {codis_directory}')

    station_codes, _ = load_policy_station_codes(config_file)
    normalized_station_codes = {str(code).strip().upper() for code in station_codes if str(code).strip()}

    source_start_date, source_end_date = get_source_date_bounds(start_date, end_date)
    expected_dates = []
    current_date = source_start_date
    while current_date <= source_end_date:
        expected_dates.append(current_date)
        current_date += timedelta(days=1)

    missing_items = []
    logger.info(
        '開始檢查 CODIS 資料完整性: 測站數=%s, 開始時間=%s, 結束時間=%s',
        len(normalized_station_codes),
        format_datetime_with_hour_24(start_date),
        format_datetime_with_hour_24(end_date),
    )

    for station_code in sorted(normalized_station_codes):
        for source_date in expected_dates:
            expected_filename = f'{station_code}-{source_date:%Y-%m-%d}.csv'
            expected_file = os.path.join(codis_directory, expected_filename)
            if not os.path.isfile(expected_file):
                missing_items.append((station_code, source_date, f'找不到檔案: {expected_filename}'))
                continue

            try:
                try:
                    header_df = pd.read_csv(expected_file, encoding='utf-8', nrows=0)
                except UnicodeDecodeError:
                    header_df = pd.read_csv(expected_file, encoding='big5', nrows=0)
                if find_wsgust_column_index(header_df.columns) is None:
                    missing_items.append((
                        station_code,
                        source_date,
                        f'標題列缺少「最大瞬間風(m/s)」欄位: {expected_filename}',
                    ))
            except Exception as error:
                missing_items.append((
                    station_code,
                    source_date,
                    f'無法讀取 CSV 標題列: {expected_filename} ({error})',
                ))

    if missing_items:
        missing_log_path = write_missing_codis_log(missing_items, start_date, end_date)
        logger.warning(
            'CODIS 資料完整性檢查發現 %s 筆缺漏，獨立 Log: %s',
            len(missing_items),
            missing_log_path,
        )
    else:
        missing_log_path = None
        logger.info('CODIS 資料完整性檢查完成，所有保單測站資料齊全')

    return missing_items, missing_log_path

def confirm_run_with_missing_codis_data(missing_items, missing_log_path):
    import tkinter as tk
    from tkinter import messagebox

    preview_limit = 15
    preview_lines = [
        f'{station_code}｜{source_date}｜{reason}'
        for station_code, source_date, reason in missing_items[:preview_limit]
    ]
    if len(missing_items) > preview_limit:
        preview_lines.append(f'……另有 {len(missing_items) - preview_limit} 筆。')

    root = tk.Tk()
    root.withdraw()
    should_continue = messagebox.askyesno(
        'CODIS 資料缺漏',
        f'檢查到 {len(missing_items)} 筆 CODIS 資料缺漏：\n\n'
        + '\n'.join(preview_lines)
        + f'\n\n完整紀錄：\n{missing_log_path}\n\n是否仍要繼續執行？',
        parent=root,
    )
    root.destroy()
    return should_continue

def is_invalid_wsgust(value):
    if pd.isna(value):
        return True

    value_text = str(value).strip()
    return value_text == '' or value_text.upper() == 'X'

def parse_number(value):
    if pd.isna(value):
        return None

    value_text = str(value).strip().replace(',', '')
    if not value_text:
        return None

    try:
        return float(value_text)
    except ValueError:
        return None

def calculate_payout_ratio(max_wind, payout_rules=None):
    max_wind = parse_number(max_wind)
    if max_wind is None:
        return 0

    if payout_rules is None:
        payout_rules, _ = load_calculation_rules()

    for lower, upper, ratio in payout_rules:
        if max_wind >= lower and (upper is None or max_wind <= upper):
            return ratio

    return 0

def calculate_wind_level(max_wind, wind_level_rules=None):
    max_wind = parse_number(max_wind)
    if max_wind is None:
        return None

    if wind_level_rules is None:
        _, wind_level_rules = load_calculation_rules()

    for level, lower, upper in wind_level_rules:
        if upper is None:
            if max_wind > lower:
                return level
        elif lower <= max_wind <= upper:
            return level

    return None

def get_row_station_value(row, station_code):
    station_code = str(station_code).strip()
    if not station_code:
        return None, ''

    if station_code in row.index:
        return row[station_code], station_code

    for column in row.index:
        column_text = str(column).strip()
        if column_text.startswith(station_code):
            return row[column], column_text

    return None, station_code

def choose_wsgust_value(row, station_codes):
    for station_code in station_codes:
        value, matched_station = get_row_station_value(row, station_code)
        if not is_invalid_wsgust(value):
            return value, matched_station

    return None, ''

def safe_log_filename(value):
    value = str(value).strip()
    for char in '<>:"/\\|?*':
        value = value.replace(char, '-')
    return value or 'NA'

def get_or_create_header_column(ws, header_name):
    for cell in ws[1]:
        if str(cell.value).strip() == header_name:
            return cell.column

    next_column = ws.max_column + 1
    ws.cell(row=1, column=next_column).value = header_name
    return next_column

def clear_policy_result_columns(ws):
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=9, max_col=15):
        for cell in row:
            cell.value = None

def update_policy_wsgust_from_merged(
    config_file='config-codis.ini',
    start_date=None,
    end_date=None,
    logger=None,
    missing_codis_data=None,
    show_progress=False,
):
    config_file = resolve_config_path(config_file)
    if logger is None:
        logger = setup_logging()

    if not os.path.exists(config_file):
        raise FileNotFoundError(f"找不到config-codis.ini: {config_file}")

    config = configparser.ConfigParser()
    config.read(config_file, encoding='utf-8')
    payout_rules, wind_level_rules = parse_calculation_rules(config)

    policy_file = get_config_value_path(config, config_file, 'policy_file')
    output_directory = get_config_value_path(config, config_file, 'output_directory')
    wind_data_file = get_output_file_path(config, config_file, output_directory)
    log_directory = os.path.join(get_app_dir(), 'LOG')

    if not policy_file:
        raise ValueError("config-codis.ini 缺少 policy_file 參數")
    ensure_directory(output_directory, logger, '輸出目錄')
    ensure_parent_directory(policy_file, logger, '保單檔案目錄')
    ensure_parent_directory(wind_data_file, logger, '風速資料檔案目錄')
    if not os.path.exists(policy_file):
        raise FileNotFoundError(f"找不到 policy_file: {policy_file}")
    if not os.path.exists(wind_data_file):
        raise FileNotFoundError(f"找不到 wind_data_file: {wind_data_file}")

    if not os.path.exists(log_directory):
        os.makedirs(log_directory)

    policy_df = pd.read_excel(policy_file, dtype=str)
    wsgust_df = pd.read_excel(wind_data_file)

    for column in ('保單號碼', '主測站代號', '備用測站1代號', '備用測站2代號', '保額'):
        if column not in policy_df.columns:
            raise ValueError(f"policy_file 缺少欄位: {column}")
    if '時間' not in wsgust_df.columns:
        raise ValueError("wind_data_file 缺少欄位: 時間")

    results = []
    missing_station_codes = {
        str(station_code).strip().upper()
        for station_code, _, _ in (missing_codis_data or [])
        if str(station_code).strip()
    }
    for idx, policy_row in iter_policy_rows_with_progress(policy_df, show_progress):
        policy_no = str(policy_row.get('保單號碼', '')).strip()
        station_codes = [
            str(policy_row.get('主測站代號', '')).strip(),
            str(policy_row.get('備用測站1代號', '')).strip(),
            str(policy_row.get('備用測站2代號', '')).strip(),
        ]

        max_value = None
        max_timestamp = ''
        max_station = ''
        insured_amount = parse_number(policy_row.get('保額', ''))
        log_entries = [
            f"保單號碼: {policy_no}",
            f"開始日期: {format_datetime_with_hour_24(start_date) if start_date else ''}",
            f"結束日期: {format_datetime_with_hour_24(end_date) if end_date else ''}",
            f"主測站代號: {station_codes[0]}",
            f"備用測站1代號: {station_codes[1]}",
            f"備用測站2代號: {station_codes[2]}",
            "日期時間,使用測站代號,WSGust",
        ]

        for _, wind_row in wsgust_df.iterrows():
            timestamp = str(wind_row.get('時間', '')).strip()
            value, used_station = choose_wsgust_value(wind_row, station_codes)
            if value is None:
                log_entries.append(f"{timestamp},,")
                continue

            log_entries.append(f"{timestamp},{used_station},{value}")
            try:
                value_float = float(value)
            except (TypeError, ValueError):
                continue

            if max_value is None or value_float > max_value:
                max_value = value_float
                max_timestamp = timestamp
                max_station = used_station

        payout_ratio = calculate_payout_ratio(max_value, payout_rules)
        wind_level = calculate_wind_level(max_value, wind_level_rules)
        excel_wind_level = wind_level if wind_level is not None else 0
        estimated_claim = insured_amount * payout_ratio / 100 if insured_amount is not None else 0
        missing_policy_stations = []
        for station_code in station_codes:
            if station_code and station_code.upper() in missing_station_codes and station_code not in missing_policy_stations:
                missing_policy_stations.append(station_code)
        note = '、'.join(f'{station_code}-無CODIS資料' for station_code in missing_policy_stations)
        results.append(
            (idx + 2, max_value, max_station, max_timestamp, excel_wind_level, payout_ratio, estimated_claim, note)
        )

        log_timestamp = datetime.now().strftime('%Y-%m-%d-%H-%M')
        log_policy_no = safe_log_filename(policy_no)
        log_path = os.path.join(log_directory, f"{log_policy_no}-WSGust-{log_timestamp}.txt")
        log_entries.append(f"最大風速: {max_value}")
        log_entries.append(f"級數: {wind_level if wind_level is not None else ''}")
        log_entries.append(f"日期時間: {max_timestamp}")
        log_entries.append(f"使用測站代號: {max_station}")
        log_entries.append(f"賠付比例: {payout_ratio}")
        log_entries.append(f"預估理賠金額: {estimated_claim}")

        with open(log_path, 'w', encoding='utf-8') as log_file:
            log_file.write('\n'.join(log_entries))

        logger.info(f"保單 {policy_no}: 最大風速={max_value}, 日期時間={max_timestamp}, 測站={max_station}, 賠付比例={payout_ratio}, 預估理賠金額={estimated_claim}")
        logger.info(f"WSGust LOG: {log_path}")

    wb = load_workbook(policy_file)
    ws = wb.active
    clear_policy_result_columns(ws)
    logger.info('已清空保單 Excel 第 2 列以下的 I 至 O 欄舊資料')
    timestamp_col = 9
    max_wind_col = 10
    wind_level_col = 11
    payout_ratio_col = 12
    estimated_claim_col = 13
    processed_at_col = 14
    note_col = 15
    processed_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    ws.cell(row=1, column=timestamp_col).value = '日期時間'
    ws.cell(row=1, column=wind_level_col).value = '級數'
    ws.cell(row=1, column=max_wind_col).value = '最大風速'
    ws.cell(row=1, column=payout_ratio_col).value = '賠付比例'
    ws.cell(row=1, column=estimated_claim_col).value = '預估理賠金額'
    ws.cell(row=1, column=processed_at_col).value = '處理日期時間'
    ws.cell(row=1, column=note_col).value = '備註'
    for row_number, max_value, max_station, max_timestamp, wind_level, payout_ratio, estimated_claim, note in results:
        station_max_wind = f"{max_station}-{max_value}" if max_value is not None else ''
        ws.cell(row=row_number, column=max_wind_col).value = station_max_wind
        ws.cell(row=row_number, column=timestamp_col).value = max_timestamp
        ws.cell(row=row_number, column=wind_level_col).value = wind_level
        ws.cell(row=row_number, column=payout_ratio_col).value = payout_ratio
        ws.cell(row=row_number, column=estimated_claim_col).value = estimated_claim
        ws.cell(row=row_number, column=processed_at_col).value = processed_at
        ws.cell(row=row_number, column=note_col).value = note

    try:
        wb.save(policy_file)
    except PermissionError:
        logger.error(f"無法儲存保單觀測站檔案，請先關閉 Excel 檔案後再執行: {policy_file}")
        raise

    logger.info(f"已更新保單觀測站檔案: {policy_file}")

def setup_logging(log_dir=None):
    """
    設定logging
    """
    if log_dir is None:
        script_dir = get_app_dir()
        log_dir = os.path.join(script_dir, 'LOG')
    
    if not os.path.exists(log_dir):
        os.makedirs(log_dir)
    
    log_file = os.path.join(log_dir, f"P0019-WSGust_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log")
    
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(log_file, encoding='utf-8'),
            logging.StreamHandler()
        ]
    )
    
    return logging.getLogger(__name__)

def merge_csv_to_xlsx(config_file='config.ini', start_date=None, end_date=None):
    """
    根據config設定將CSV檔案合併成XLSX
    
    Args:
        config_file: config文件路徑
        start_date: 開始日期 (datetime)，篩選CSV文件
        end_date: 結束日期 (datetime)，篩選CSV文件
    """
    # 處理config_file路徑
    config_file = resolve_config_path(config_file)
    
    # 檢查config文件是否存在
    if not os.path.exists(config_file):
        raise FileNotFoundError(f"找不到config文件: {config_file}")
    
    # 讀取config
    config = configparser.ConfigParser()
    try:
        config.read(config_file, encoding='utf-8')
    except Exception as e:
        raise RuntimeError(f"無法讀取config文件: {e}") from e
    
    # 檢查必要的選項
    try:
        directory = get_config_value_path(config, config_file, 'codis_directory', fallback=config.get('DEFAULT', 'directory', fallback=''))
        output_directory = get_config_value_path(config, config_file, 'output_directory', fallback=directory)
        output_path = get_output_file_path(config, config_file, output_directory)
        output_file = os.path.basename(output_path)
        log_directory = os.path.join(get_app_dir(), 'LOG')
    except configparser.NoOptionError as e:
        raise ValueError(f"config文件缺少必要選項: {e}") from e
    except ValueError as e:
        raise
    
    # 設定logging
    logger = setup_logging(log_directory)

    try:
        allowed_station_codes, policy_file = load_policy_station_codes(config_file)
    except Exception as e:
        logger.error(f"無法讀取保單觀測站設定: {e}")
        logger.info("執行失敗")
        raise
    
    logger.info("="*50)
    logger.info("執行開始 - P0019-WSGust")
    logger.info("="*50)
    logger.info(f"正在讀取config文件: {config_file}")
    logger.info(f"輸入目錄: {directory}")
    logger.info(f"輸出目錄: {output_directory}")
    logger.info(f"輸出檔案: {output_file}") 
    logger.info(f"保單觀測站檔案: {policy_file}")
    logger.info(f"允許測站代號數: {len(allowed_station_codes)}")
    if log_directory:
        logger.info(f"Log目錄: {log_directory}")    
    if not directory:
        logger.error("config-codis.ini 缺少 codis_directory 參數")
        logger.info("執行失敗")
        raise ValueError("config-codis.ini 缺少 codis_directory 參數")

    ensure_directory(output_directory, logger, '輸出目錄')
    ensure_directory(directory, logger, '輸入目錄')

    if os.path.exists(output_path):
        try:
            os.remove(output_path)
            logger.info(f"已移除前次風速合併檔案: {output_path}")
        except PermissionError as error:
            raise PermissionError(f"無法移除舊的風速合併檔案，請先關閉 Excel: {output_path}") from error
    
    # 取得該目錄下所有CSV檔案
    csv_files = sorted(list(Path(directory).glob('*.csv')))
    
    # 根據檔案名的日期進行篩選（格式: 站代號-YYYY-MM-DD.csv）
    source_start_date = get_source_date_and_hour(start_date)[0] if start_date is not None else None
    source_end_date = get_source_date_and_hour(end_date)[0] if end_date is not None else None
    filtered_by_date = []
    for csv_file in csv_files:
        file_date = extract_date_from_filename(csv_file)
        if file_date is None:
            logger.info(f"Skip CSV without YYYY-MM-DD in filename: {csv_file.name}")
            continue

        station_code = extract_station_from_filename(csv_file)
        if station_code not in allowed_station_codes:
            logger.info(f"Skip CSV not listed in policy stations: {csv_file.name}")
            continue

        if (source_start_date is None or file_date >= source_start_date) and (
            source_end_date is None or file_date <= source_end_date
        ):
            filtered_by_date.append(csv_file)

    csv_files = filtered_by_date
    if start_date is not None or end_date is not None:
        logger.info(f"根據日期範圍篩選: {format_datetime_with_hour_24(start_date) if start_date else 'N/A'} 至 {format_datetime_with_hour_24(end_date) if end_date else 'N/A'}")
    
    # 過濾掉檔案名稱包含「複製」或 (1), (2), (3) 等的檔案
    filtered_csv_files = []
    for csv_file in csv_files:
        filename = csv_file.name
        skip_file = False
        skip_reason = ""
        
        # 檢查是否包含「複製」
        if '複製' in filename:
            skip_file = True
            skip_reason = "複製"
        else:
            # 檢查檔案名是否包含 (1), (2), (3), ... (9)
            for i in range(1, 10):
                if f'({i})' in filename:
                    skip_file = True
                    skip_reason = f"({i})"
                    break
        
        if skip_file:
            logger.info(f"跳過檔案（包含{skip_reason}）: {filename}")
        else:
            filtered_csv_files.append(csv_file)
    
    csv_files = filtered_csv_files
    logger.info(f"過濾後 {len(csv_files)} 個CSV檔案")
    
    if not csv_files:
        logger.warning(f"在 {directory} 目錄中找不到任何CSV檔案")
        logger.info("執行失敗")
        raise FileNotFoundError("查詢日期範圍內沒有符合條件的觀測站 CSV，已停止計算")
    
    # 存儲所有時間戳和站點數據
    all_timestamps = set()
    station_data = {}  # {station_code: {timestamp: wsgust_value}}
    
    # 解析每個CSV檔案
    for csv_file in csv_files:
        try:
            logger.info(f"正在處理: {csv_file.name}")
            
            # 從檔案名提取觀測站代碼和日期 (格式: 站代號-YYYY-MM-DD.csv)
            filename = csv_file.stem
            date_match = DATE_PATTERN.search(filename)
            if date_match:
                station_code = filename[:date_match.start()].rstrip('-_ ')
                date_str = date_match.group(1)
                if not station_code:
                    station_code = filename
            else:
                logger.warning(f"Cannot extract station and date from filename: {csv_file.name}")
                continue
            
            if station_code not in station_data:
                station_data[station_code] = {}
            
            # 讀取CSV檔案
            try:
                df = pd.read_csv(csv_file, encoding='utf-8')
            except:
                df = pd.read_csv(csv_file, encoding='big5')
            
            # 動態查找 WSGust 列（根據欄位名稱）
            time_col_idx = 0  # 時間通常在第一列
            wsgust_col_idx = find_wsgust_column_index(df.columns)
            
            if wsgust_col_idx is None:
                logger.warning(f"無法找到 WSGust 列: {csv_file.name}")
                continue
            
            # 處理數據行（跳過標題行）
            for idx, row in df.iterrows():
                try:
                    # 獲取時間（小時）- 第一列
                    hour_str = str(row.iloc[time_col_idx]).strip()
                    
                    # 獲取WSGust值 - 根據欄位名稱自動查找的列
                    wsgust = row.iloc[wsgust_col_idx]
                    
                    if pd.notna(wsgust):
                        # 標準化時間戳格式為 YYYY-MM-DD-HH
                        try:
                            # 結合檔案名中的日期和CSV中的小時
                            timestamp_key, timestamp_dt = build_timestamp_from_csv_hour(date_str, hour_str)

                            if start_date is not None and timestamp_dt < start_date:
                                continue
                            if end_date is not None and timestamp_dt > end_date:
                                continue
                            
                            all_timestamps.add(timestamp_key)
                            station_data[station_code][timestamp_key] = wsgust
                        except Exception as e:
                            logger.debug(f"無法解析時間戳: {hour_str} 配合日期 {date_str} - {e}")
                            continue
                except Exception as e:
                    logger.debug(f"處理行時出錯: {e}")
                    continue
            
            logger.info(f"完成: {csv_file.name} - 觀測站: {station_code} - WSGust 欄位索引: {wsgust_col_idx}")
        
        except Exception as e:
            logger.warning(f"無法處理 {csv_file.name} - {e}")
            continue
    
    if not all_timestamps:
        logger.warning("日期時間範圍內沒有提取到任何數據")
        logger.info("執行失敗")
        raise ValueError("查詢日期時間範圍內沒有可用風速資料，已停止計算")
    
    # 排序時間戳 (從大到小)
    sorted_timestamps = sorted(list(all_timestamps), reverse=True)
    sorted_stations = sorted(list(station_data.keys()))
    
    logger.info(f"提取到 {len(sorted_stations)} 個觀測站")
    logger.info(f"提取到 {len(sorted_timestamps)} 個時間戳記錄")
    
    # 創建EXCEL檔案
    wb = Workbook()
    ws = wb.active
    ws.title = "WSGust數據"
    
    # 行1：時間 + 觀測站代号
    ws['A1'] = '時間'
    for idx, station in enumerate(sorted_stations):
        base_col = idx + 2  # B列開始
        ws.cell(1, base_col).value = station
    
    # 填充數據行（從第2行開始）- 按時間戳顯示詳細數據
    row_idx = 2
    for timestamp in sorted_timestamps:
        # 設置時間戳（A列）
        ws.cell(row_idx, 1).value = timestamp
        
        for station_idx, station in enumerate(sorted_stations):
            wsgust = station_data[station].get(timestamp, '')
            base_col = station_idx + 2  # B列開始
            
            if wsgust != '':
                try:
                    wsgust_val = float(wsgust)
                    # 有效數值 - 顯示數字
                    ws.cell(row_idx, base_col).value = wsgust_val
                except:
                    # X值或其他無效值 - 直接顯示字符串
                    ws.cell(row_idx, base_col).value = wsgust
        
        row_idx += 1
    
    # 設置數據格式 - B欄到最後一列（所有觀測站列）都居中對齐
    center_alignment = Alignment(horizontal='center', vertical='center')
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=2, max_col=len(sorted_stations)+1):
        for cell in row:
            cell.alignment = center_alignment
    
    # 設置列寬
    ws.column_dimensions['A'].width = 16
    for idx in range(len(sorted_stations)):
        col_letter = get_column_letter(idx + 2)
        ws.column_dimensions[col_letter].width = 18
    
    # 儲存Excel檔案
    try:
        wb.save(output_path)
        logger.info(f"Excel檔案已保存: {output_path}")
    except Exception as e:
        logger.error(f"無法保存Excel檔案 - {e}")
        logger.info("執行失敗")
        raise RuntimeError(f"無法儲存新的風速合併檔案: {output_path}") from e
    
    logger.info("="*50)
    logger.info("合併完成!")
    logger.info(f"觀測站數: {len(sorted_stations)}")
    logger.info(f"時間戳數: {len(sorted_timestamps)}")
    logger.info(f"輸出檔案: {output_path}")
    logger.info("="*50)
    logger.info("執行成功")
    return output_path

if __name__ == "__main__":
    if '--self-test' in sys.argv:
        if not callable(getattr(zlib, 'decompress', None)):
            raise RuntimeError('zlib.decompress 無法使用')
        self_test_payout_rules, self_test_wind_level_rules = load_calculation_rules('config-codis.ini')
        if not self_test_payout_rules or not self_test_wind_level_rules:
            raise RuntimeError('config-codis.ini 的計算規則無法載入')
        sys.exit(0)

    datetime_range = prompt_datetime_range_gui()
    if datetime_range is None:
        sys.exit(0)

    start_date, end_date, manual_adjust = datetime_range
    try:
        precheck_logger = setup_logging()
        missing_codis_data, missing_codis_log = check_codis_station_data(
            'config-codis.ini',
            start_date,
            end_date,
            logger=precheck_logger,
        )
        if missing_codis_data:
            if not confirm_run_with_missing_codis_data(missing_codis_data, missing_codis_log):
                precheck_logger.warning('使用者因 CODIS 資料缺漏取消執行')
                sys.exit(0)
            precheck_logger.warning('使用者確認忽略 CODIS 資料缺漏並繼續執行')

        merge_csv_to_xlsx('config-codis.ini', start_date, end_date)
        if manual_adjust and not manually_adjust_wind_data_file('config-codis.ini'):
            sys.exit(0)
        update_policy_wsgust_from_merged(
            'config-codis.ini',
            start_date,
            end_date,
            missing_codis_data=missing_codis_data,
            show_progress=True,
        )
        opened_policy_file = open_policy_excel_file('config-codis.ini')
    except Exception as error:
        show_gui_message('error', '執行失敗', f'資料處理失敗：\n{error}')
        sys.exit(1)

    show_auto_close_message(
        '執行完成',
        f"日期時間範圍：\n{format_datetime_with_hour_24(start_date)} ～ {format_datetime_with_hour_24(end_date)}"
        f"\n\nExcel 資料已更新並開啟：\n{opened_policy_file}",
        seconds=5,
    )
