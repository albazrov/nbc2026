import xlwings as xw
from datetime import datetime, timedelta

# --- ГЛОБАЛЬНЫЕ КОНСТАНТЫ ---
REGISTRATION_SHEET_NAME = "Регистрация"
DATA_SHEET_NAME = "Данные"
LOG_SHEET_NAME = "Логирование"
OUT_SHEET_NAME = "СПИСОК ДЛЯ ВСЕХ"

COLUMN_FAMILIA = "Фамилия"
COLUMN_NAME = "Имя"
COLUMN_NAME_2 = "Отчество"
COLUMN_PHONE = "Номер телефона"
COLUMN_KEY = "ключ строки"
COLUMN_CHECK = "Автопроверка дублей"
COLUMN_ACCOUNT = "Учитывать регистрацию"

FIRST_ROW_DATASHEET_FOR_RECORDS = 5
COL_INDEX_START = 13  # Столбец M
DAYS_TO_SHOW = 5
DATE_START = datetime(2026, 7, 15)


def find_column_with_strings(ws, term1, term2="", term3=""):
    """Ищет номер столбцов по совпадению подстрок в первой строке."""
    last_col = ws.range('A1').end('right').column
    if last_col == ws.book.app.range('A1').columns.count:
        return -1
    
    headers = ws.range((1, 1), (1, last_col)).value
    if not isinstance(headers, list):
        headers = [headers]
        
    for idx, val in enumerate(headers):
        val_str = str(val or "")
        if term1 in val_str and term2 in val_str and term3 in val_str:
            return idx + 1
    return -1


def clean_phone(phone_val):
    """Оставляет в строке номера телефона только цифры."""
    if phone_val is None:
        return ""
    return "".join([c for c in str(phone_val) if c.isdigit()])


def init_logging_sheet(ws_log):
    """Очищает лист логирования и ставит метку времени."""
    ws_log.clear_contents()
    ws_log.range('A1').value = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    return 2


def log_message(ws_log, message, value=None):
    """Добавляет строку лога на лист Логирование."""
    last_row = ws_log.range('A' + str(ws_log.cells.rows.count)).end('up').row + 1
    ws_log.range((last_row, 1)).value = message
    if value is not None:
        ws_log.range((last_row, 3)).value = value


def get_key_columns_dict(ws_reg):
    """Собирает индексы служебных столбцов листа Регистрация."""
    return {
        "familia": find_column_with_strings(ws_reg, COLUMN_FAMILIA),
        "name": find_column_with_strings(ws_reg, COLUMN_NAME),
        "name2": find_column_with_strings(ws_reg, COLUMN_NAME_2),
        "phone": find_column_with_strings(ws_reg, COLUMN_PHONE),
        "key": find_column_with_strings(ws_reg, COLUMN_KEY),
        "check": find_column_with_strings(ws_reg, COLUMN_CHECK),
        "account": find_column_with_strings(ws_reg, COLUMN_ACCOUNT)
    }


def map_registration_columns(ws_reg, ws_data, ws_log, log_row):
    """Динамически сопоставляет столбцы листа Данные с листом Регистрация."""
    max_cols = ws_data.range((1, ws_data.cells.columns.count)).end('left').column
    if max_cols < COL_INDEX_START:
        max_cols = COL_INDEX_START
        
    registration_columns = [None, None]
    data_headers = ws_data.range((1, COL_INDEX_START), (3, max_cols)).value
    
    for col_idx in range(max_cols - COL_INDEX_START + 1):
        if max_cols > COL_INDEX_START and isinstance(data_headers, list):
            val1 = str(data_headers[0][col_idx] or "").strip()
            val2 = str(data_headers[1][col_idx] or "").strip()
            val3 = str(data_headers[2][col_idx] or "").strip()
        else:
            val1 = str(ws_data.range((1, COL_INDEX_START)).value or "").strip()
            val2 = str(ws_data.range((2, COL_INDEX_START)).value or "").strip()
            val3 = str(ws_data.range((3, COL_INDEX_START)).value or "").strip()
        
        col_actual = COL_INDEX_START + col_idx
        if val1 != "":
            matched_col = find_column_with_strings(ws_reg, val1, val2, val3)
            ws_data.range((4, col_actual)).value = matched_col
            registration_columns.append(matched_col)
        else:
            registration_columns.append(-1)
            
    ws_log.range((log_row, 1)).value = "registrationColumns:"
    for idx, col_num in enumerate(registration_columns[2:], start=2):
        ws_log.range((log_row, idx + 1)).value = col_num
            
    return registration_columns, max_cols


def process_duplicates_and_keys(ws_reg, ws_log, key_cols):
    """Генерирует уникальные ключи строк и отмечает дубликаты в памяти."""
    last_row_reg = ws_reg.range('A' + str(ws_reg.cells.rows.count)).end('up').row
    if last_row_reg < 2:
        return last_row_reg

    # Находим максимальный заполненный столбец на листе через used_range
    max_col_reg = ws_reg.used_range.columns.count
    # Если индексы служебных колонок больше, расширяем диапазон до них
    required_max_col = max(key_cols.values())
    if max_col_reg < required_max_col:
        max_col_reg = required_max_col

    reg_data = ws_reg.range((1, 1), (last_row_reg, max_col_reg)).value

    unique_keys = set()
    check_values = [None] * last_row_reg
    key_values = [None] * last_row_reg

    idx_f = key_cols["familia"] - 1
    idx_n = key_cols["name"] - 1
    idx_o = key_cols["name2"] - 1
    idx_p = key_cols["phone"] - 1

    for i in range(last_row_reg - 1, 0, -1):
        row = reg_data[i]
        phone_cleaned = clean_phone(row[idx_p])
        f = str(row[idx_f] or "").strip()
        n = str(row[idx_n] or "").strip()
        o = str(row[idx_o] or "").strip()
        
        row_key = f"{f};{n};{o};{phone_cleaned}"
        key_values[i] = row_key
        
        if row_key not in unique_keys:
            unique_keys.add(row_key)
            check_values[i] = 1
        else:
            check_values[i] = 0
            log_message(ws_log, f"wsRegistration, строка {i+1} дубль, key = {row_key}")

    ws_reg.range((1, key_cols["key"]), (last_row_reg, key_cols["key"])).options(transpose=True).value = key_values
    ws_reg.range((1, key_cols["check"]), (last_row_reg, key_cols["check"])).options(transpose=True).value = check_values
            
    return last_row_reg


def copy_registration_to_data(ws_reg, ws_data, ws_log, key_cols, last_row_reg, reg_cols, max_cols):
    """Переносит отфильтрованных участников на лист Данные без циклов по ячейкам."""
    last_row_clear = ws_data.range('A' + str(ws_data.cells.rows.count)).end('up').row
    if last_row_clear >= FIRST_ROW_DATASHEET_FOR_RECORDS:
        ws_data.range(f"A{FIRST_ROW_DATASHEET_FOR_RECORDS}:{xw.utils.col_name(max_cols)}{last_row_clear}").clear_contents()
 
    # Также используем used_range для безопасности индексов
    max_col_reg = ws_reg.used_range.columns.count
    required_max_col = max(max(key_cols.values()), max([c for c in reg_cols if c is not None] or [0]))
    if max_col_reg < required_max_col:
        max_col_reg = required_max_col

    reg_table = ws_reg.range((1, 1), (last_row_reg, max_col_reg)).value

    idx_f = key_cols["familia"] - 1
    idx_n = key_cols["name"] - 1
    idx_o = key_cols["name2"] - 1
    idx_p = key_cols["phone"] - 1
    idx_k = key_cols["key"] - 1
    idx_a = key_cols["account"] - 1

    combined_data = []
 
    for i in range(1, last_row_reg):
        row = reg_table[i]
        if row[idx_a] == 1:
            personal_info = [
                row[idx_f] or "",
                row[idx_n] or "",
                row[idx_o] or "",
                row[idx_p] or "",
                row[idx_k] or "",
                row[idx_a]
            ]
            
            row_statuses = []
            for col_num in reg_cols[2:]:
                if col_num and col_num > 0:
                    val = row[col_num - 1]
                    row_statuses.append(1 if val else 0)
                else:
                    row_statuses.append(0)
                    
            combined_data.append((personal_info, row_statuses))
            
    combined_data.sort(key=lambda x: (str(x[0][0]).lower(), str(x[0][1]).lower(), str(x[0][2]).lower()))
    
    current_data_row = FIRST_ROW_DATASHEET_FOR_RECORDS
    if combined_data:
        data_to_paste = [x[0] for x in combined_data]
        status_matrix = [x[1] for x in combined_data]
        
        ws_data.range((current_data_row, 1)).value = data_to_paste
        ws_data.range((current_data_row, COL_INDEX_START)).value = status_matrix
 
        log_message(ws_log, "Количество строк диапазона копирования", len(data_to_paste))


def generate_schedule_for_all(wb, ws_data, max_cols):
    """Создает и заполняет финальный шахматный отчет 'СПИСОК ДЛЯ ВСЕХ'."""
    # 1. Подготовка и очистка целевого листа
    if OUT_SHEET_NAME in [s.name for s in wb.sheets]:
        ws_dest = wb.sheets[OUT_SHEET_NAME]
        ws_dest.clear()
    else:
        ws_dest = wb.sheets.add(name=OUT_SHEET_NAME, after=wb.sheets[wb.sheets.count-1])
        
    # 2. Запись статических заголовков ФИО
    ws_dest.range('A1').value = ["Фамилия", "Имя", "Отчество", "Телефон"]
    
    # 3. Генерация календарной сетки на листе
    for d in range(DAYS_TO_SHOW):
        col_date = 5 + d * 2
        current_date = DATE_START + timedelta(days=d)
        
        ws_dest.range((1, col_date)).value = current_date.strftime("%d %B")
        ws_dest.range((2, col_date)).value = "СЛУЖЕНИЕ"
        ws_dest.range((2, col_date + 1)).value = "СМЕНА"
        
        date_merge_rng = ws_dest.range((1, col_date), (1, col_date + 1))
        date_merge_rng.merge()
        date_merge_rng.api.HorizontalAlignment = -4108  
        date_merge_rng.api.VerticalAlignment = -4108    
        
    # 4. Считывание шапки листа Данные в память и построение карты колонок
    data_top = ws_data.range((1, COL_INDEX_START), (3, max_cols)).value
    col_info = {}
    
    for idx in range(max_cols - COL_INDEX_START + 1):
        p = COL_INDEX_START + idx
        if max_cols > COL_INDEX_START and isinstance(data_top, list):
            svc_name = data_top[0][idx]
            date_val = data_top[1][idx]
            shift_name = data_top[2][idx]
        else:
            svc_name = ws_data.range((1, p)).value
            date_val = ws_data.range((2, p)).value
            shift_name = ws_data.range((3, p)).value
        
        if date_val:
            date_key = date_val.strftime("%d.%m.%Y") if isinstance(date_val, datetime) else str(date_val)
            if date_key not in col_info:
                col_info[date_key] = []
            col_info[date_key].append({'col_offset': idx, 'service': svc_name, 'shift': shift_name})
            
    # 5. Заполнение расписания по участникам через обработку матрицы в памяти
    last_row_src = ws_data.range('A' + str(ws_data.cells.rows.count)).end('up').row
    out_row = 3
    
    if last_row_src >= FIRST_ROW_DATASHEET_FOR_RECORDS:
        src_matrix = ws_data.range((FIRST_ROW_DATASHEET_FOR_RECORDS, 1), (last_row_src, max_cols)).value
        if not isinstance(src_matrix, list):
            src_matrix = [src_matrix]
            
        final_output_rows = []
        
        for row in src_matrix:
            if not isinstance(row, list):
                continue
            row_vals = row[COL_INDEX_START-1:]
            if 1 not in row_vals:
                continue  # Пропускаем, если нет выбранных смен
                
            out_line = [row[0], row[1], row[2], row[3]] # Фамилия, Имя, Отчество, Телефон
            
            # Распределение служений по дням
            for d in range(DAYS_TO_SHOW):
                cur_date_key = (DATE_START + timedelta(days=d)).strftime("%d.%m.%Y")
                svc_assigned, shift_assigned = "", ""
                
                if cur_date_key in col_info:
                    for item in col_info[cur_date_key]:
                        if item['col_offset'] < len(row_vals) and row_vals[item['col_offset']] == 1:
                            svc_assigned = item['service']
                            shift_assigned = item['shift']
                            break
                            
                out_line.extend([svc_assigned, shift_assigned])
            final_output_rows.append(out_line)
            
        # 6. Сортировка выходных строк в оперативной памяти Mac и пакетная выгрузка
        if final_output_rows:
            final_output_rows.sort(key=lambda x: (str(x[0] or "").lower(), str(x[1] or "").lower(), str(x[2] or "").lower()))
            ws_dest.range((3, 1)).value = final_output_rows
            out_row += len(final_output_rows)
            
    return out_row - 3

def generate_schedule_for_all(wb, ws_data, max_cols):
    """Создает и заполняет финальный шахматный отчет 'СПИСОК ДЛЯ ВСЕХ'."""
    # 1. Подготовка и очистка целевого листа
    if OUT_SHEET_NAME in [s.name for s in wb.sheets]:
        ws_dest = wb.sheets[OUT_SHEET_NAME]
        ws_dest.clear()
    else:
        ws_dest = wb.sheets.add(name=OUT_SHEET_NAME, after=wb.sheets[wb.sheets.count-1])
        
    # 2. Запись статических заголовков ФИО
    ws_dest.range('A1').value = ["Фамилия", "Имя", "Отчество", "Телефон"]
    
    # 3. Генерация календарной сетки на листе
    for d in range(DAYS_TO_SHOW):
        col_date = 5 + d * 2
        current_date = DATE_START + timedelta(days=d)
        
        ws_dest.range((1, col_date)).value = current_date.strftime("%d %B")
        ws_dest.range((2, col_date)).value = "СЛУЖЕНИЕ"
        ws_dest.range((2, col_date + 1)).value = "СМЕНА"
        
        date_merge_rng = ws_dest.range((1, col_date), (1, col_date + 1))
        date_merge_rng.merge()
        date_merge_rng.api.HorizontalAlignment = -4108  
        date_merge_rng.api.VerticalAlignment = -4108    
        
    # 4. Считываем первые 3 строки шапки листа Данные разом в память
    data_top = ws_data.range((1, COL_INDEX_START), (3, max_cols)).value
    col_info = {}
    
    total_cols_to_process = max_cols - COL_INDEX_START + 1
    
    for idx in range(total_cols_to_process):
        p = COL_INDEX_START + idx
        
        # Извлекаем значения из двумерного массива строк (0 - Служение, 1 - Дата, 2 - Смена)
        if total_cols_to_process > 1 and isinstance(data_top, list) and isinstance(data_top[0], list):
            svc_name = data_top[0][idx]
            date_val = data_top[1][idx]
            shift_name = data_top[2][idx]
        elif isinstance(data_top, list) and not isinstance(data_top[0], list):
            # Если считалась всего одна колонка, xlwings возвращает одномерный список строк
            svc_name = data_top[0]
            date_val = data_top[1]
            shift_name = data_top[2]
        else:
            # Резервный вариант прямого чтения ячеек, если структура массива неожиданная
            svc_name = ws_data.range((1, p)).value
            date_val = ws_data.range((2, p)).value
            shift_name = ws_data.range((3, p)).value
        
        if date_val:
            date_key = date_val.strftime("%d.%m.%Y") if isinstance(date_val, datetime) else str(date_val)
            if date_key not in col_info:
                col_info[date_key] = []
            col_info[date_key].append({'col_offset': idx, 'service': svc_name, 'shift': shift_name})
            
    # 5. Заполнение расписания по участникам через обработку матрицы в памяти
    last_row_src = ws_data.range('A' + str(ws_data.cells.rows.count)).end('up').row
    out_row = 3
    
    if last_row_src >= FIRST_ROW_DATASHEET_FOR_RECORDS:
        src_matrix = ws_data.range((FIRST_ROW_DATASHEET_FOR_RECORDS, 1), (last_row_src, max_cols)).value
        if not isinstance(src_matrix, list):
            src_matrix = [src_matrix]
            
        final_output_rows = []
        
        for row in src_matrix:
            if not isinstance(row, list):
                continue
            row_vals = row[COL_INDEX_START-1:]
            if 1 not in row_vals:
                continue  # Пропускаем, если нет выбранных смен
                
            out_line = [row[0], row[1], row[2], row[3]] # Фамилия, Имя, Отчество, Телефон
            
            # Распределение служений по дням
            for d in range(DAYS_TO_SHOW):
                cur_date_key = (DATE_START + timedelta(days=d)).strftime("%d.%m.%Y")
                svc_assigned, shift_assigned = "", ""
                
                if cur_date_key in col_info:
                    for item in col_info[cur_date_key]:
                        if item['col_offset'] < len(row_vals) and row_vals[item['col_offset']] == 1:
                            svc_assigned = item['service']
                            shift_assigned = item['shift']
                            break
                            
                out_line.extend([svc_assigned, shift_assigned])
            final_output_rows.append(out_line)
            
        # 6. Сортировка выходных строк в оперативной памяти Mac и пакетная выгрузка
        if final_output_rows:
            final_output_rows.sort(key=lambda x: (str(x[0] or "").lower(), str(x[1] or "").lower(), str(x[2] or "").lower()))
            ws_dest.range((3, 1)).value = final_output_rows
            out_row += len(final_output_rows)
            
    return out_row - 3


# --- ДИСПЕТЧЕР (ГЛАВНАЯ ФУНКЦИЯ) ---

def main():
    wb = xw.Book.caller()
    
    ws_reg = wb.sheets[REGISTRATION_SHEET_NAME]
    ws_data = wb.sheets[DATA_SHEET_NAME]
    ws_log = wb.sheets[LOG_SHEET_NAME]
    
    log_row = init_logging_sheet(ws_log)
    key_cols = get_key_columns_dict(ws_reg)
    
    wb.app.screen_updating = False
    wb.app.calculation = 'manual'
    
    try:
        reg_cols, max_cols = map_registration_columns(ws_reg, ws_data, ws_log, log_row)
        last_row_reg = process_duplicates_and_keys(ws_reg, ws_log, key_cols)
        copy_registration_to_data(ws_reg, ws_data, ws_log, key_cols, last_row_reg, reg_cols, max_cols)
        total_participants = generate_schedule_for_all(wb, ws_data, max_cols)
        
        wb.app.screen_updating = True
        ws_data.activate()
        
        # Фиксация статуса успешного выполнения в лог
        log_message(ws_log, f"Успешное завершение. Сформирован лист: {OUT_SHEET_NAME}", f"Участников: {total_participants}")
        
    except Exception as e:
        wb.app.screen_updating = True
        log_message(ws_log, f"КРИТИЧЕСКАЯ ОШИБКА: {str(e)}")
        raise e
    finally:
        wb.app.calculation = 'automatic'
        wb.app.screen_updating = True


def apply_changes_only():
    """
    Вызывается по кнопке через ApplyChangesOnlyCall.
    Обрабатывает только измененные строки для экономии времени.
    """
    pass


def export_pdf_button():
    """
    Вызывается по кнопке через ExportPDF.
    Сохраняет готовый график 'СПИСОК ДЛЯ ВСЕХ' в PDF файл на macOS.
    """
    pass
