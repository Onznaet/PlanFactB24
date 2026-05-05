import gspread
from oauth2client.service_account import ServiceAccountCredentials
import openpyxl
import requests
import time
from datetime import datetime
import tkinter as tk
from tkinter import scrolledtext, ttk
import threading
from typing import Dict, List, Set, Optional, Any

# Настройки подключения
GOOGLE_CREDS_FILE = 'test-1-234567-76e52b034b3d.json'
SPREADSHEET_URL = 'https://docs.google.com/spreadsheets/d/yourspreadshit'
BITRIX_WEBHOOK_URL = "https://rumi.bitrix24.ru/rest/45/webhook/"
BITRIX_TASK_BASE_URL = "https://company.bitrix24.ru/workgroups/group/"
EXCEL_FILE_NAME = "bitrix_dashboard.xlsx"

# Конфигурация
CONFIG = {
    'delay_between_tasks': 30,
    'delay_between_pages': 1000,
    'batch_size': 5,
    'max_retries': 3,
    'retry_delay': 10,
    'enable_google_sync': True  # Флаг для включения/выключения синхронизации с Google
}

# Глобальное состояние
script_state = {
    'is_running': False,
    'last_status': None,
    'last_run_time': None,
    'log': [],
    'progress': 0,
    'current_group': None,
    'sync_status': None
}

def log_message(message: str):
    """Логирование сообщений с временной меткой"""
    timestamp = datetime.now().strftime("%H:%M:%S")
    full_message = f"[{timestamp}] {message}"
    script_state['log'].append(full_message)
    if len(script_state['log']) > 100:
        script_state['log'] = script_state['log'][-100:]
    print(full_message)

def load_or_create_excel():
    """Загружает или создает Excel-файл"""
    try:
        try:
            wb = openpyxl.load_workbook(EXCEL_FILE_NAME)
            log_message(f"Локальный файл {EXCEL_FILE_NAME} успешно загружен")
        except FileNotFoundError:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Дашборд"
            
            # Создаем базовую структуру, если файл новый
            ws['A1'] = "ID"
            ws['B1'] = "Название группы"
            ws['C1'] = "Фактическое время (ч)"
            ws['D1'] = "Плановое время (ч)"
            ws['E1'] = "Незапланированные задачи"
            
            wb.save(EXCEL_FILE_NAME)
            log_message(f"Создан новый локальный файл {EXCEL_FILE_NAME}")
        return wb
    except Exception as e:
        log_message(f"Ошибка работы с локальным Excel: {str(e)}")
        raise

def connect_to_google_sheets():
    """Подключение к Google Sheets API"""
    if not CONFIG['enable_google_sync']:
        raise Exception("Синхронизация с Google отключена в настройках")
    
    try:
        scope = ['https://spreadsheets.google.com/feeds',
                'https://www.googleapis.com/auth/drive']
        creds = ServiceAccountCredentials.from_json_keyfile_name(GOOGLE_CREDS_FILE, scope)
        client = gspread.authorize(creds)
        return client.open_by_url(SPREADSHEET_URL).worksheet("Дашборд")
    except Exception as e:
        log_message(f"Ошибка подключения к Google Sheets: {str(e)}")
        raise

def sync_with_google_sheets():
    """Синхронизирует локальный Excel с Google Sheets"""
    try:
        if not CONFIG['enable_google_sync']:
            log_message("Синхронизация с Google Sheets отключена в настройках")
            script_state['sync_status'] = 'disabled'
            return
        
        script_state['sync_status'] = 'in_progress'
        log_message("Начало синхронизации с Google Sheets...")
        
        # Загружаем локальный Excel
        local_wb = openpyxl.load_workbook(EXCEL_FILE_NAME, data_only=False)  # Не преобразовывать формулы в значения
        local_ws = local_wb["Дашборд"]
        
        # Подключаемся к Google Sheets
        gs = connect_to_google_sheets()
        
        # Получаем все данные из локального файла с обработкой формул
        local_data = []
        for row in local_ws.iter_rows():
            row_data = []
            for cell in row:
                if cell.data_type == 'f':  # Если ячейка содержит формулу
                    row_data.append(cell.value)  # Добавляем как есть, без апострофа
                else:
                    row_data.append(cell.value)
            local_data.append(row_data)
        
        # Очищаем Google Sheets и записываем новые данные
        gs.clear()
        
        # Разбиваем на порции для избежания превышения квоты
        batch_size = 100
        for i in range(0, len(local_data), batch_size):
            batch = local_data[i:i + batch_size]
            start_cell = f"A{i+1}"
            gs.update(start_cell, batch, raw=False)  # raw=False для интерпретации формул
            
            if i + batch_size < len(local_data):
                time.sleep(1)  # Небольшая пауза между пакетами
        
        log_message("Синхронизация с Google Sheets завершена успешно")
        script_state['sync_status'] = 'success'
        
    except Exception as e:
        log_message(f"Ошибка синхронизации с Google Sheets: {str(e)}")
        script_state['sync_status'] = 'failed'
        raise

def parse_sheet_structure(ws) -> Dict[str, Dict]:
    """Анализирует структуру листа и возвращает информацию о группах"""
    groups = {}
    current_group = None
    
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        col_a = row[0] if len(row) > 0 else None
        col_d = row[5] if len(row) > 5 else None
        
        try:
            if col_a and str(col_a).replace('.', '').isdigit():
                group_name = row[1] if len(row) > 1 else "Unknown"
                current_group = {
                    'name': group_name,
                    'id': int(float(col_a)),
                    'start_row': i,
                    'types': {},
                    'all_tags': set(),
                    'work_types_order': []
                }
                groups[group_name] = current_group
            elif current_group and col_a == "Все теги":
                current_group['all_tags_row'] = i
            elif (current_group and col_d and 
                  col_d != "Тип работ" and 
                  col_d != "Наименование проекта" and 
                  col_d != ""):
                work_type = col_d
                current_group['types'][work_type] = {
                    'row_index': i,
                    'exact_match': work_type
                }
                current_group['work_types_order'].append(work_type)
        except Exception as e:
            log_message(f"Ошибка обработки строки {i}: {str(e)}")
            continue
    
    for group in groups.values():
        group['work_types_order'].sort(key=lambda x: len(x), reverse=True)
    
    return groups

def get_all_tasks_by_group(group_id: int) -> List[Dict]:
    """Получает все задачи в группе с пагинацией"""
    all_tasks = []
    start = 0
    limit = 50
    
    while True:
        try:
            response = make_bitrix_request(
                "tasks.task.list",
                {
                    "filter": {"GROUP_ID": group_id},
                    "select": ["ID", "TIME_ESTIMATE"],
                    "start": start
                }
            )
            
            tasks = response.get('result', {}).get('tasks', [])
            all_tasks.extend([
                {
                    "id": task['id'],
                    "time_estimate": task.get('timeEstimate', 0)
                }
                for task in tasks
            ])
            
            if len(tasks) < limit:
                break
            
            start += limit
            time.sleep(CONFIG['delay_between_pages'] / 1000)
            
        except Exception as e:
            log_message(f"Ошибка при получении задач: {str(e)}")
            raise
    
    return all_tasks

def make_bitrix_request(method: str, params: Any) -> Dict:
    """Выполняет запрос к Bitrix24 API с повторными попытками"""
    url = f"{BITRIX_WEBHOOK_URL}{method}"
    retry_delay = CONFIG['retry_delay']
    
    for attempt in range(CONFIG['max_retries']):
        try:
            response = requests.post(url, json=params, timeout=30)
            response.raise_for_status()
            return response.json()
        except requests.exceptions.HTTPError as e:
            if response.status_code == 503 and attempt < CONFIG['max_retries'] - 1:
                wait_time = retry_delay * (attempt + 1)
                log_message(f"Ошибка 503, повторная попытка {attempt + 1} через {wait_time} сек...")
                time.sleep(wait_time)
                continue
            log_message(f"Ошибка запроса к Bitrix24 ({method}): {str(e)}")
            raise
        except Exception as e:
            log_message(f"Ошибка запроса к Bitrix24 ({method}): {str(e)}")
            raise

def get_tasks_data_in_batches(tasks: List[Dict]) -> List[Dict]:
    """Получает данные задач через batch-запросы"""
    result = []
    task_ids = [task['id'] for task in tasks]
    
    try:
        all_tags = get_tags_in_batches(task_ids)
    except Exception as e:
        log_message(f"Ошибка при получении тегов: {str(e)}")
        all_tags = {task_id: [] for task_id in task_ids}
    
    for i, task in enumerate(tasks, start=1):
        try:
            task_id = task['id']
            seconds = 0
            
            try:
                response = make_bitrix_request(
                    "task.elapseditem.getlist",
                    [
                        {},  # ORDER
                        {"TASK_ID": str(task_id)},  # FILTER
                        ["SECONDS"],  # SELECT
                        {}  # PARAMS
                    ]
                )
                
                time_data = response.get('result', [])
                if isinstance(time_data, list):
                    seconds = sum(int(item.get('SECONDS', 0)) for item in time_data)
                elif isinstance(time_data, dict):
                    seconds = sum(int(sec) for sec in time_data.values() if str(sec).isdigit())
                
            except Exception as e:
                log_message(f"Ошибка при получении времени для задачи {task_id}: {str(e)}")
                seconds = 0
            
            result.append({
                "id": task_id,
                "seconds": int(seconds),
                "time_estimate": int(task.get('time_estimate', 0)),
                "tags": all_tags.get(task_id, [])
            })
            
            log_message(f"Обработана задача {task_id}: время={seconds}с, теги={all_tags.get(task_id, [])}")
            
            if i % 5 == 0:
                time.sleep(CONFIG['delay_between_pages'] / 1000)
            else:
                time.sleep(CONFIG['delay_between_tasks'] / 1000)
        
        except Exception as e:
            log_message(f"Ошибка при обработке задачи: {str(e)}")
            continue
    
    return result

def get_tags_in_batches(task_ids: List[int]) -> Dict[int, List[str]]:
    """Получает теги задач через batch-запросы"""
    tags_results = {}
    batch_size = CONFIG.get('batch_size', 5)
    
    for i in range(0, len(task_ids), batch_size):
        batch_tasks = task_ids[i:i + batch_size]
        batch_commands = {
            f"task_{i + j}": f"task.item.gettags?TASK_ID={task_id}"
            for j, task_id in enumerate(batch_tasks)
        }
        
        try:
            response = make_bitrix_request(
                "batch",
                {
                    "halt": 0,
                    "cmd": batch_commands
                }
            )
            
            result = response.get('result', {}).get('result', {})
            for key, tags in result.items():
                task_index = int(key.split('_')[1])
                task_id = batch_tasks[task_index - i]
                tags_results[task_id] = tags if isinstance(tags, list) else []
                
        except Exception as e:
            log_message(f"Ошибка при получении тегов: {str(e)}")
            for task_id in batch_tasks:
                tags_results[task_id] = []
        
        time.sleep(CONFIG['delay_between_pages'] / 1000)
    
    return tags_results

def process_tasks_data(task_data: List[Dict], group: Dict) -> Dict[str, Any]:
    """Обрабатывает данные задач и возвращает результаты"""
    time_by_type = {}
    planned_time_by_type = {}
    unplanned_tasks_count_by_type = {}
    unplanned_tasks_ids_by_type = {}
    no_valid_tags_count = 0
    no_valid_tags_planned_count = 0
    no_valid_tags_unplanned_count = 0
    no_valid_tags_unplanned_ids = []
    
    for task in task_data:
        try:
            task_id = task['id']
            seconds = int(task.get('seconds', 0))
            time_estimate = int(task.get('time_estimate', 0))
            tags = task.get('tags', [])
            
            if not isinstance(tags, list):
                tags = []
            
            if tags:
                group['all_tags'].update(tags)
            
            matched_work_type = None
            if tags:
                for work_type in group['work_types_order']:
                    work_type_data = group['types'][work_type]
                    if work_type_data['exact_match'] in tags:
                        matched_work_type = work_type
                        break
                
                if not matched_work_type:
                    for work_type in group['work_types_order']:
                        work_type_data = group['types'][work_type]
                        for tag in tags:
                            if work_type_data['exact_match'] in tag:
                                matched_work_type = work_type
                                break
                        if matched_work_type:
                            break
            
            hours = seconds / 3600
            planned_hours = time_estimate / 3600
            
            if matched_work_type:
                time_by_type[matched_work_type] = time_by_type.get(matched_work_type, 0) + hours
                planned_time_by_type[matched_work_type] = planned_time_by_type.get(matched_work_type, 0) + planned_hours
                
                if time_estimate < 1:
                    unplanned_tasks_count_by_type[matched_work_type] = unplanned_tasks_count_by_type.get(matched_work_type, 0) + 1
                    if matched_work_type not in unplanned_tasks_ids_by_type:
                        unplanned_tasks_ids_by_type[matched_work_type] = []
                    url = f"{BITRIX_TASK_BASE_URL}{group['id']}/tasks/task/view/{task_id}"
                    unplanned_tasks_ids_by_type[matched_work_type].append(url)
            else:
                no_valid_tags_count += hours
                no_valid_tags_planned_count += planned_hours
                if time_estimate < 1:
                    no_valid_tags_unplanned_count += 1
                    url = f"{BITRIX_TASK_BASE_URL}{group['id']}/tasks/task/view/{task_id}"
                    no_valid_tags_unplanned_ids.append(url)
        
        except Exception as e:
            log_message(f"Ошибка при обработке задачи {task.get('id', 'unknown')}: {str(e)}")
            continue
    
    if "Без тегов" in group['types']:
        if no_valid_tags_count > 0:
            time_by_type["Без тегов"] = time_by_type.get("Без тегов", 0) + no_valid_tags_count
        if no_valid_tags_planned_count > 0:
            planned_time_by_type["Без тегов"] = planned_time_by_type.get("Без тегов", 0) + no_valid_tags_planned_count
        if no_valid_tags_unplanned_count > 0:
            unplanned_tasks_count_by_type["Без тегов"] = unplanned_tasks_count_by_type.get("Без тегов", 0) + no_valid_tags_unplanned_count
            if "Без тегов" not in unplanned_tasks_ids_by_type:
                unplanned_tasks_ids_by_type["Без тегов"] = []
            unplanned_tasks_ids_by_type["Без тегов"].extend(no_valid_tags_unplanned_ids)
    
    return {
        'time_by_type': time_by_type,
        'planned_time_by_type': planned_time_by_type,
        'unplanned_tasks_count_by_type': unplanned_tasks_count_by_type,
        'unplanned_tasks_ids_by_type': unplanned_tasks_ids_by_type,
        'all_tags': list(group['all_tags'])
    }

def write_results_to_sheet(ws, group: Dict, results: Dict[str, Any]):
    """Записывает результаты в Excel-файл"""
    try:
        for work_type, work_type_data in group['types'].items():
            row_index = work_type_data['row_index']
            
            # Фактическое время (столбец B)
            total_hours = results['time_by_type'].get(work_type, 0)
            ws.cell(row=row_index, column=2, value=round(total_hours))
            
            # Запланированное время (столбец C)
            total_planned_hours = results['planned_time_by_type'].get(work_type, 0)
            ws.cell(row=row_index, column=3, value=round(total_planned_hours))
            
            # Незапланированные задачи (столбец D)
            unplanned_count = results['unplanned_tasks_count_by_type'].get(work_type, 0)
            ws.cell(row=row_index, column=4, value=unplanned_count)
            
            # Ссылки на задачи (столбец H)
            unplanned_ids = results['unplanned_tasks_ids_by_type'].get(work_type, [])
            ws.cell(row=row_index, column=8, value=", ".join(unplanned_ids))
            
    except Exception as e:
        log_message(f"Ошибка записи в Excel: {str(e)}")
        raise

def write_tags_to_sheet(ws, group: Dict, all_tags: List[str]):
    """Записывает все теги в Excel-файл"""
    if 'all_tags_row' in group:
        try:
            ws.cell(row=group['all_tags_row'] + 1, column=1, value=", ".join(all_tags))
            log_message(f"Записано тегов: {len(all_tags)}")
        except Exception as e:
            log_message(f"Ошибка записи тегов: {str(e)}")

def update_last_export_time(ws):
    """Обновляет дату последней выгрузки"""
    try:
        now = datetime.now().strftime("%d.%m %H:%M")
        ws.cell(row=4, column=6, value=f"Последняя выгрузка: {now}")
    except Exception as e:
        log_message(f"Ошибка обновления времени выгрузки: {str(e)}")

def fetch_bitrix_data():
    """Основная функция для получения и обработки данных"""
    try:
        script_state['is_running'] = True
        script_state['last_status'] = 'running'
        script_state['log'] = []
        script_state['progress'] = 0
        script_state['current_group'] = None
        script_state['sync_status'] = None
        
        wb = load_or_create_excel()
        ws = wb["Дашборд"] if "Дашборд" in wb.sheetnames else wb.active
        
        groups = parse_sheet_structure(ws)
        total_groups = len(groups)
        
        for i, (group_name, group) in enumerate(groups.items(), 1):
            script_state['current_group'] = group_name
            script_state['progress'] = int((i / total_groups) * 100)
            
            log_message(f"Обработка группы {group_name} (ID: {group['id']})")
            
            tasks = get_all_tasks_by_group(group['id'])
            log_message(f"Найдено задач: {len(tasks)}")
            
            if tasks:
                task_data = get_tasks_data_in_batches(tasks)
                results = process_tasks_data(task_data, group)
                
                write_results_to_sheet(ws, group, results)
                write_tags_to_sheet(ws, group, results['all_tags'])
            
            log_message(f"Группа {group_name} обработана")
        
        update_last_export_time(ws)
        wb.save(EXCEL_FILE_NAME)
        log_message(f"Данные сохранены в локальный файл {EXCEL_FILE_NAME}")
        
        # Синхронизируем с Google Sheets после успешной выгрузки
        sync_with_google_sheets()
        
        script_state['last_status'] = 'success'
        script_state['last_run_time'] = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
        log_message("Выгрузка завершена успешно")
        
    except Exception as e:
        log_message(f"Ошибка при выполнении выгрузки: {str(e)}")
        script_state['last_status'] = 'fail'
    finally:
        script_state['is_running'] = False
        script_state['current_group'] = None
        script_state['progress'] = 100

class BitrixExportApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Выгрузка задач из Bitrix24")
        self.root.geometry("800x650")
        
        self.create_widgets()
        self.update_ui()
    
    def create_widgets(self):
        # Кнопка запуска
        self.run_button = tk.Button(
            self.root, 
            text="Выгрузить", 
            command=self.run_script,
            font=('Arial', 14),
            bg='#4CAF50',
            fg='white'
        )
        self.run_button.pack(pady=20)
        
        # Статус выполнения
        self.status_frame = tk.Frame(self.root)
        self.status_frame.pack(fill=tk.X, padx=20, pady=5)
        
        self.status_label = tk.Label(
            self.status_frame,
            text="Статус:",
            font=('Arial', 10)
        )
        self.status_label.pack(side=tk.LEFT)
        
        self.status_value = tk.Label(
            self.status_frame,
            text="Готово",
            font=('Arial', 10, 'bold')
        )
        self.status_value.pack(side=tk.LEFT, padx=10)
        
        # Прогресс бар
        self.progress_frame = tk.Frame(self.root)
        self.progress_frame.pack(fill=tk.X, padx=20, pady=5)
        
        self.progress_label = tk.Label(
            self.progress_frame,
            text="Прогресс:",
            font=('Arial', 10)
        )
        self.progress_label.pack(side=tk.LEFT)
        
        self.progress_bar = ttk.Progressbar(
            self.progress_frame,
            orient=tk.HORIZONTAL,
            length=300,
            mode='determinate'
        )
        self.progress_bar.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=10)
        
        self.progress_percent = tk.Label(
            self.progress_frame,
            text="0%",
            font=('Arial', 10)
        )
        self.progress_percent.pack(side=tk.LEFT)
        
        # Текущая группа
        self.current_group_label = tk.Label(
            self.root,
            text="",
            font=('Arial', 10, 'bold'),
            fg='#333333'
        )
        self.current_group_label.pack()
        
        # Время последней выгрузки
        self.last_export_label = tk.Label(
            self.root,
            text="Последняя выгрузка: —",
            font=('Arial', 10)
        )
        self.last_export_label.pack(pady=5)
        
        # Статус синхронизации
        self.sync_status_label = tk.Label(
            self.root,
            text="Синхронизация с Google: —",
            font=('Arial', 10)
        )
        self.sync_status_label.pack(pady=5)
        
        # Лог
        self.log_label = tk.Label(
            self.root,
            text="Лог выполнения:",
            font=('Arial', 10)
        )
        self.log_label.pack()
        
        self.log_text = scrolledtext.ScrolledText(
            self.root,
            width=80,
            height=20,
            font=('Consolas', 10),
            wrap=tk.WORD
        )
        self.log_text.pack(padx=20, pady=10, fill=tk.BOTH, expand=True)
        
        # Кнопка очистки лога
        self.clear_button = tk.Button(
            self.root,
            text="Очистить лог",
            command=self.clear_log,
            font=('Arial', 10)
        )
        self.clear_button.pack(pady=5)
    
    def run_script(self):
        if script_state['is_running']:
            log_message("Выгрузка уже выполняется")
            return
        
        thread = threading.Thread(target=fetch_bitrix_data)
        thread.start()
    
    def clear_log(self):
        script_state['log'] = []
        self.log_text.delete(1.0, tk.END)
    
    def update_ui(self):
        # Обновляем статус выполнения
        if script_state['is_running']:
            self.status_value.config(text="Выполняется...", fg='blue')
            self.run_button.config(state=tk.DISABLED, bg='#cccccc')
        else:
            if script_state['last_status'] == 'success':
                self.status_value.config(text="Успешно завершено", fg='green')
            elif script_state['last_status'] == 'fail':
                self.status_value.config(text="Завершено с ошибками", fg='red')
            else:
                self.status_value.config(text="Готово", fg='black')
            self.run_button.config(state=tk.NORMAL, bg='#4CAF50')
        
        # Обновляем прогресс
        self.progress_bar['value'] = script_state['progress']
        self.progress_percent.config(text=f"{script_state['progress']}%")
        
        # Обновляем текущую группу
        if script_state['current_group']:
            self.current_group_label.config(text=f"Текущая группа: {script_state['current_group']}")
        else:
            self.current_group_label.config(text="")
        
        # Обновляем время последней выгрузки
        if script_state['last_run_time']:
            self.last_export_label.config(text=f"Последняя выгрузка: {script_state['last_run_time']}")
        
        # Обновляем статус синхронизации
        if script_state['sync_status'] == 'in_progress':
            self.sync_status_label.config(text="Синхронизация с Google: в процессе...", fg='blue')
        elif script_state['sync_status'] == 'success':
            self.sync_status_label.config(text="Синхронизация с Google: успешно", fg='green')
        elif script_state['sync_status'] == 'failed':
            self.sync_status_label.config(text="Синхронизация с Google: ошибка", fg='red')
        elif script_state['sync_status'] == 'disabled':
            self.sync_status_label.config(text="Синхронизация с Google: отключена", fg='gray')
        else:
            self.sync_status_label.config(text="Синхронизация с Google: —", fg='black')
        
        # Обновляем лог
        self.log_text.delete(1.0, tk.END)
        for message in script_state['log']:
            self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        
        # Планируем следующее обновление
        self.root.after(1000, self.update_ui)

if __name__ == "__main__":
    root = tk.Tk()
    app = BitrixExportApp(root)
    root.mainloop()