import xlwings as xw
from datetime import datetime, timedelta
import time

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
    """Ищет номер столбца (1-based) без учета регистра букв."""
    last_col = ws.range('A1').end('right').column
    if last_col == ws.book.app.range('A1').columns.count:
        return -1
    
    headers = ws.range((1, 1), (1, last_col)).value
    if not isinstance(headers, list):
        headers = [headers]
        
    for idx, val in enumerate(headers):
        val_str = str(val or "").lower().strip()
        if term1.lower() in val_str and term2.lower() in val_str and term3.lower() in val_str:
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
    """Собирает индексы служебных столбцов листа Регистрация с мягким поиском подстрок."""
    return {
        "familia": find_column_with_strings(ws_reg, COLUMN_FAMILIA),
        "name": find_column_with_strings(ws_reg, COLUMN_NAME),
        "name2": find_column_with_strings(ws_reg, COLUMN_NAME_2),
        "phone": find_column_with_strings(ws_reg, COLUMN_PHONE),
        "key": find_column_with_strings(ws_reg, COLUMN_KEY),
        "check": find_column_with_strings(ws_reg, COLUMN_CHECK),
        # МЯГКИЙ ПОИСК: ищем просто по корню слова, чтобы не спотыкаться о скобки "(=1)"
        "account": find_column_with_strings(ws_reg, "Учитывать") if find_column_with_strings(ws_reg, COLUMN_ACCOUNT) == -1 else find_column_with_strings(ws_reg, COLUMN_ACCOUNT)
    }



def map_registration_columns(ws_reg, ws_data, ws_log, log_row):
    """Динамически сопоставляет столбцы листа Данные с листом Регистрация."""
    max_cols = ws_data.range((1, ws_data.cells.columns.count)).end('left').column
    if max_cols < COL_INDEX_START:
        max_cols = COL_INDEX_START
        
    registration_columns = [None, None]
    data_headers = ws_data.range((1, COL_INDEX_START), (3, max_cols)).value
    
    for col_idx in range(max_cols - COL_INDEX_START + 1):
        if max_cols > COL_INDEX_START and isinstance(data_headers, list) and len(data_headers) > 0 and isinstance(data_headers[0], list):
            val1 = str(data_headers[0][col_idx] or "").strip()
            val2 = str(data_headers[1][col_idx] or "").strip()
            val3 = str(data_headers[2][col_idx] or "").strip()
        else:
            val1 = str(ws_data.range((1, COL_INDEX_START + col_idx)).value or "").strip()
            val2 = str(ws_data.range((2, COL_INDEX_START + col_idx)).value or "").strip()
            val3 = str(ws_data.range((3, COL_INDEX_START + col_idx)).value or "").strip()
        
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
    """Генерирует уникальные ключи строк и отмечает дубликаты в памяти без затирания шапки."""
    last_row_reg = ws_reg.range('A' + str(ws_reg.cells.rows.count)).end('up').row
    if last_row_reg < 2:
        return last_row_reg

    max_col_reg = ws_reg.used_range.columns.count
    required_max_col = max(key_cols.values())
    if max_col_reg < required_max_col:
        max_col_reg = required_max_col

    reg_data = ws_reg.range((1, 1), (last_row_reg, max_col_reg)).value

    unique_keys = set()
    
    # Создаем массивы только для строк данных (размерностью last_row_reg - 1)
    data_rows_count = last_row_reg - 1
    check_values = [None] * data_rows_count
    key_values = [None] * data_rows_count

    idx_f = key_cols["familia"] - 1
    idx_n = key_cols["name"] - 1
    idx_o = key_cols["name2"] - 1
    idx_p = key_cols["phone"] - 1

    # Обработка строк данных снизу вверх (от последней до 2-й строки Excel)
    for i in range(last_row_reg - 1, 0, -1):
        row = reg_data[i]
        phone_cleaned = clean_phone(row[idx_p])
        f = str(row[idx_f] or "").strip()
        n = str(row[idx_n] or "").strip()
        o = str(row[idx_o] or "").strip()
        
        row_key = f"{f};{n};{o};{phone_cleaned}"
        
        # Индекс для записи в массивы (i - 1), чтобы сместить данные и убрать влияние 1-й строки
        arr_idx = i - 1
        key_values[arr_idx] = row_key
        
        if row_key not in unique_keys:
            unique_keys.add(row_key)
            check_values[arr_idx] = 1
        else:
            check_values[arr_idx] = 0
            log_message(ws_log, f"wsRegistration, строка {i+1} дубль, key = {row_key}")

    # ВЫГРУЗКА: выгружаем массивы строго со 2-й строки Excel, сохраняя заголовки в DP1 и DQ1 целыми!
    ws_reg.range((2, key_cols["key"]), (last_row_reg, key_cols["key"])).options(transpose=True).value = key_values
    ws_reg.range((2, key_cols["check"]), (last_row_reg, key_cols["check"])).options(transpose=True).value = check_values
            
    return last_row_reg

def copy_registration_to_data(ws_reg, ws_data, ws_log, key_cols, last_row_reg, reg_cols, max_cols):
    """Переносит участников на лист Данные с жестким выравниванием смен по столбцу M (13)."""
    start_time = time.time()
    log_message(ws_log, f"--- СТАРТ copy_registration_to_data [{datetime.now().strftime('%H:%M:%S.%f')[:-3]}] ---")
    
    last_row_clear = ws_data.range('A' + str(ws_data.cells.rows.count)).end('up').row
    if last_row_clear >= FIRST_ROW_DATASHEET_FOR_RECORDS:
        ws_data.range(f"A{FIRST_ROW_DATASHEET_FOR_RECORDS}:{xw.utils.col_name(max_cols)}{last_row_clear}").clear_contents()
 
    # Вычисляем максимальный номер столбца на листе Регистрация по карте сопоставления
    valid_reg_cols = [c for c in reg_cols if c is not None and isinstance(c, (int, float)) and c > 0]
    required_max_col = max(max(key_cols.values()), max(valid_reg_cols) if valid_reg_cols else 1)
    
    # Считываем таблицу Регистрация
    reg_table = ws_reg.range((1, 1), (last_row_reg, required_max_col)).value

    idx_f = key_cols["familia"] - 1
    idx_n = key_cols["name"] - 1
    idx_o = key_cols["name2"] - 1
    idx_p = key_cols["phone"] - 1
    idx_k = key_cols["key"] - 1
    idx_a = key_cols["account"] - 1

    combined_items = []
    total_account_ones_in_file = 0
    total_status_cols = max_cols - COL_INDEX_START + 1
 
    for i in range(1, last_row_reg):
        row = reg_table[i]
        
        account_val = row[idx_a]
        try:
            account_int = int(float(account_val)) if account_val is not None else 0
        except (ValueError, TypeError):
            account_int = 1 if str(account_val).strip() in ["1", "1.0"] else 0

        if account_int == 1:
            total_account_ones_in_file += 1

        f_val = str(row[idx_f] or "").strip()
        if not f_val:
            continue

        # Создаем пустую сетку смен нужной фиксированной длины
        row_statuses = [0] * total_status_cols
        has_any_shift = False
        
        # Точечное поколоночное распределение отметок
        for target_col_idx in range(2, len(reg_cols)):
            col_num = reg_cols[target_col_idx]
            status_array_position = target_col_idx - 2
            
            if status_array_position < len(row_statuses) and col_num and col_num > 0:
                if col_num - 1 < len(row):
                    val = row[col_num - 1]
                    val_str = str(val or "").strip().lower()
                    
                    if val_str and val_str not in ["0", "0.0", "-", "ложь", "false", ""]:
                        row_statuses[status_array_position] = 1
                        has_any_shift = True

        if account_int == 1 or (account_val is None and has_any_shift):
            personal_info = [
                f_val,
                str(row[idx_n] or "").strip(),
                str(row[idx_o] or "").strip(),
                str(row[idx_p] or "").strip(),
                str(row[idx_k] or "").strip(),
                1
            ]
            combined_items.append((personal_info, row_statuses))
            
    log_message(ws_log, f"Всего строк со значением 1 в столбце Account на листе Регистрация: {total_account_ones_in_file}")
    
    current_data_row = FIRST_ROW_DATASHEET_FOR_RECORDS
    if combined_items:
        flat_matrix = []
        for p_info, r_stats in combined_items:
            # ИСПРАВЛЕНО: Добавляем 6 пустых элементов-отступов (для колонок G, H, I, J, K, L), 
            # чтобы массив смен лег строго начиная с 13-й колонки M (6 + 6 = 12 элементов до смен)
            padding = [""] * 6
            flat_matrix.append(p_info + padding + r_stats)
            
        # СОРТИРОВКА: Безопасно сортируем плоский список по Фамилии(0), Имени(1) и Отчеству(2)
        flat_matrix.sort(key=lambda row_line: (
            str(row_line[0] or "").lower(), 
            str(row_line[1] or "").lower(), 
            str(row_line[2] or "").lower()
        ))
            
        # Выгружаем данные на лист Данные
        ws_data.range((current_data_row, 1)).value = flat_matrix
        log_message(ws_log, "Количество строк диапазона копирования Данные", len(flat_matrix))
        
        # ПООТЧЕТНЫЙ АУДИТ ЗАРЕГИСТРИРОВАННЫХ СМЕН
        log_message(ws_log, "--- ПООТЧЕТНЫЙ АУДИТ ЗАРЕГИСТРИРОВАННЫХ СМЕН ---")
        total_ones_written = 0
        
        for line in flat_matrix:
            fio_label = f"{line[0]} {line[1]}".strip()
            # Смены теперь начинаются со 12-го индекса Python (после 6 полей анкеты и 6 полей отступа)
            for idx_status, val in enumerate(line[12:]):
                if val == 1:
                    total_ones_written += 1
                    excel_col_letter = xw.utils.col_name(COL_INDEX_START + idx_status)
                    log_message(ws_log, f"   [Смена зафиксирована] Участник: {fio_label} -> Столбец на листе Данные: {excel_col_letter}")
                    
        log_message(ws_log, f"Итоговая сумма всех проставленных единиц на листе Данные: {total_ones_written}")
        
    duration = time.time() - start_time
    log_message(ws_log, f"--- ЗАВЕРШЕНИЕ copy_registration_to_data. Длительность: {duration:.3f} сек. ---")



def generate_schedule_for_all(wb, ws_data, max_cols):
    """Создает отчет 'СПИСОК ДЛЯ ВСЕХ' с замером времени работы."""
    start_time = time.time()
    ws_log = wb.sheets[LOG_SHEET_NAME]
    log_message(ws_log, f"--- СТАРТ generate_schedule_for_all [{datetime.now().strftime('%H:%M:%S.%f')[:-3]}] ---")
    
    if OUT_SHEET_NAME in [s.name for s in wb.sheets]:
        ws_dest = wb.sheets[OUT_SHEET_NAME]
        ws_dest.clear()
    else:
        ws_dest = wb.sheets.add(name=OUT_SHEET_NAME, after=wb.sheets[wb.sheets.count-1])
        
    ws_dest.range('A1').value = ["Фамилия", "Имя", "Отчество", "Телефон"]
    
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
        
    col_info = {}
    total_cols_to_process = max_cols - COL_INDEX_START + 1
    
    headers_start = time.time()
    for idx in range(total_cols_to_process):
        p = COL_INDEX_START + idx
        svc_name = ws_data.range((1, p)).value
        date_val = ws_data.range((2, p)).value
        shift_name = ws_data.range((3, p)).value
        
        if date_val:
            if isinstance(date_val, datetime):
                day_key = str(date_val.day)
            else:
                day_key = "".join([c for c in str(date_val).split() if c.isdigit()])
            
            if day_key:
                if day_key not in col_info:
                    col_info[day_key] = []
                col_info[day_key].append({'col_offset': idx, 'service': svc_name, 'shift': shift_name})
    log_message(ws_log, f"   [Дебаг] Время поколоночного чтения шапки: {time.time() - headers_start:.3f} сек.")
            
    last_row_src = ws_data.range('A' + str(ws_data.cells.rows.count)).end('up').row
    out_row = 3
    
    if last_row_src >= FIRST_ROW_DATASHEET_FOR_RECORDS:
        src_matrix = ws_data.range((FIRST_ROW_DATASHEET_FOR_RECORDS, 1), (last_row_src, max_cols)).value
        if not isinstance(src_matrix, list):
            src_matrix = [src_matrix]
            
        final_output_rows = []
        
        for row in src_matrix:
            if not isinstance(row, list) or len(row) < COL_INDEX_START:
                continue
            row_vals = row[COL_INDEX_START-1:]
            
            # ИСПРАВЛЕНО: синтаксически корректная генерация нулевого массива в случае исключения
            try:
                row_vals_int = [1 if str(v).strip() in ["1", "1.0"] else 0 for v in row_vals]
            except Exception:
                row_vals_int = [0] * len(row_vals)

            if 1 not in row_vals_int:
                continue
                
            out_line = [
                str(row[0] or "").strip(),
                str(row[1] or "").strip(),
                str(row[2] or "").strip(),
                str(row[3] or "").strip()
            ]
            
            for d in range(DAYS_TO_SHOW):
                cur_date_obj = DATE_START + timedelta(days=d)
                cur_day_str = str(cur_date_obj.day)
                
                svc_assigned, shift_assigned = "", ""
                
                if cur_day_str in col_info:
                    for item in col_info[cur_day_str]:
                        if item['col_offset'] < len(row_vals_int) and row_vals_int[item['col_offset']] == 1:
                            svc_assigned = item['service']
                            shift_assigned = item['shift']
                            break
                            
                out_line.extend([svc_assigned, shift_assigned])
            final_output_rows.append(out_line)
            
        if final_output_rows:
            final_output_rows.sort(key=lambda x: (str(x[0]).lower(), str(x[1]).lower(), str(x[2]).lower()))
            ws_dest.range((3, 1)).value = final_output_rows
            out_row += len(final_output_rows)
            log_message(ws_log, "Количество строк диапазона выгрузки ДЛЯ ВСЕХ", len(final_output_rows))
        else:
            log_message(ws_log, "Количество строк диапазона выгрузки ДЛЯ ВСЕХ", 0)
            
    duration = time.time() - start_time
    log_message(ws_log, f"--- ЗАВЕРШЕНИЕ generate_schedule_for_all. Длительность: {duration:.3f} сек. ---")
    return out_row - 3

# --- ДИСПЕТЧЕР (ГЛАВНАЯ ФУНКЦИЯ) ---

def main():
    total_start = time.time()
    wb = xw.Book.caller()
    
    ws_reg = wb.sheets[REGISTRATION_SHEET_NAME]
    ws_data = wb.sheets[DATA_SHEET_NAME]
    ws_log = wb.sheets[LOG_SHEET_NAME]
    
    log_row = init_logging_sheet(ws_log)
    key_cols = get_key_columns_dict(ws_reg)
    
    log_message(ws_log, f"=== ИНИЦИАЛИЗАЦИЯ МАКРОСА [{datetime.now().strftime('%H:%M:%S')}] ===")
    
    wb.app.screen_updating = False
    wb.app.calculation = 'manual'
    
    try:
        t_start = time.time()
        reg_cols, max_cols = map_registration_columns(ws_reg, ws_data, ws_log, log_row)
        log_message(ws_log, f" -> Время map_registration_columns: {time.time() - t_start:.3f} сек.")
        
        t_start = time.time()
        last_row_reg = process_duplicates_and_keys(ws_reg, ws_log, key_cols)
        log_message(ws_log, f" -> Время process_duplicates_and_keys: {time.time() - t_start:.3f} сек.")
        
        copy_registration_to_data(ws_reg, ws_data, ws_log, key_cols, last_row_reg, reg_cols, max_cols)
        total_participants = generate_schedule_for_all(wb, ws_data, max_cols)
        
        wb.app.screen_updating = True
        
        last_row_dest = wb.sheets[OUT_SHEET_NAME].range('A' + str(wb.sheets[OUT_SHEET_NAME].cells.rows.count)).end('up').row
        log_message(ws_log, f"Последняя заполненная строка на листе СПИСОК ДЛЯ ВСЕХ: {last_row_dest}")
        
        ws_data.activate()
        
        total_duration = time.time() - total_start
        log_message(ws_log, f"=== УСПЕШНОЕ ЗАВЕРШЕНИЕ. Общее время выполнения: {total_duration:.3f} сек. ===", f"Итого участников: {total_participants}")
        
    except Exception as e:
        wb.app.screen_updating = True
        log_message(ws_log, f"КРИТИЧЕСКАЯ ОШИБКА В MAIN: {str(e)}")
        import traceback
        log_message(ws_log, f"Трассировка: {traceback.format_exc()}")
        raise e
    finally:
        wb.app.calculation = 'automatic'
        wb.app.screen_updating = True

def apply_changes_only():
    """
    Вызывается по кнопке через ApplyChangesOnlyCall.
    Сюда можно перенести логику частичного обновления данных.
    """
    pass


def export_pdf_button():
    """
    Вызывается по кнопке через ExportPDF.
    Сюда можно перенести логику сохранения графика в PDF.
    """
    pass
