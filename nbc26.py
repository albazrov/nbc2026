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


# --- ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ---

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


# --- ЛОГИЧЕСКИЕ БЛОКИ ДЛЯ ВЫНЕСЕНИЯ ИЗ MAIN ---

def map_registration_columns(ws_reg, ws_data, ws_log, log_row):
    """Динамически сопоставляет столбцы листа Данные с листом Регистрация."""
    max_cols = ws_data.range((1, ws_data.cells.columns.count)).end('left').column
    if max_cols < COL_INDEX_START:
        max_cols = COL_INDEX_START
        
    registration_columns = [None, None]  # Отступы для соответствия логике VBA
    
    for col in range(COL_INDEX_START, max_cols + 1):
        val1 = str(ws_data.range((1, col)).value or "").strip()
        val2 = str(ws_data.range((2, col)).value or "").strip()
        val3 = str(ws_data.range((3, col)).value or "").strip()
        
        if val1 != "":
            matched_col = find_column_with_strings(ws_reg, val1, val2, val3)
            ws_data.range((4, col)).value = matched_col
            registration_columns.append(matched_col)
        else:
            registration_columns.append(-1)
            
    # Логирование сопоставленных столбцов
    ws_log.range((log_row, 1)).value = "registrationColumns:"
    for idx, col_num in enumerate(registration_columns[2:], start=2):
        ws_log.range((log_row, idx + 1)).value = col_num
        if col_num and col_num > 0:
            ws_log.range((log_row + 1, idx + 1)).value = ws_reg.range((1, col_num)).value
            
    return registration_columns, max_cols


def process_duplicates_and_keys(ws_reg, ws_log, key_cols):
    """Генерирует уникальные ключи строк и отмечает дубликаты."""
    last_row_reg = ws_reg.range('A' + str(ws_reg.cells.rows.count)).end('up').row
    if last_row_reg < 2:
        return last_row_reg

    unique_keys = set()
    # Проход снизу вверх аналогично VBA
    for i in range(last_row_reg, 1, -1):
        phone_cleaned = clean_phone(ws_reg.range((i, key_cols["phone"])).value)
        f = str(ws_reg.range((i, key_cols["familia"])).value or "").strip()
        n = str(ws_reg.range((i, key_cols["name"])).value or "").strip()
        o = str(ws_reg.range((i, key_cols["name2"])).value or "").strip()
        
        row_key = f"{f};{n};{o};{phone_cleaned}"
        ws_reg.range((i, key_cols["key"])).value = row_key
        
        if row_key not in unique_keys:
            unique_keys.add(row_key)
            ws_reg.range((i, key_cols["check"])).value = 1
        else:
            ws_reg.range((i, key_cols["check"])).value = 0
            last_row_log = ws_log.range('A' + str(ws_log.cells.rows.count)).end('up').row + 1
            ws_log.range((last_row_log, 1)).value = f"wsRegistration, строка {i} дубль, key = {row_key}"
            
    return last_row_reg


def copy_registration_to_data(ws_reg, ws_data, ws_log, key_cols, last_row_reg, reg_cols, max_cols):
    """Переносит отфильтрованных участников и их статусы на лист Данные с сортировкой."""
    # Очистка старых записей на листе Данные
    last_row_clear = ws_data.range('A' + str(ws_data.cells.rows.count)).end('up').row
    if last_row_clear >= FIRST_ROW_DATASHEET_FOR_RECORDS:
        ws_data.range(f"A{FIRST_ROW_DATASHEET_FOR_RECORDS}:{xw.utils.col_name(max_cols)}{last_row_clear}").clear_contents()
 
    combined_data = []
 
    # Сбор данных по активным участникам (Account == 1)
    for i in range(2, last_row_reg + 1):
        if ws_reg.range((i, key_cols["account"])).value == 1:
            personal_info = [
                ws_reg.range((i, key_cols["familia"])).value or "",
                ws_reg.range((i, key_cols["name"])).value or "",
                ws_reg.range((i, key_cols["name2"])).value or "",
                ws_reg.range((i, key_cols["phone"])).value or "",
                ws_reg.range((i, key_cols["key"])).value or "",
                ws_reg.range((i, key_cols["account"])).value
            ]
            
            row_statuses = []
            for col_num in reg_cols[2:]:
                if col_num and col_num > 0 and ws_reg.range((i, col_num)).value:
                    row_statuses.append(1)
                else:
                    row_statuses.append(0)
                    
            # Объединяем анкету и статусы в один кортеж для точной сортировки
            combined_data.append((personal_info, row_statuses))
            
    # Сортировка силами Python по Фамилии (индекс 0), Имени (индекс 1), Отчеству (индекс 2)
    combined_data.sort(key=lambda x: (str(x[0][0]).lower(), str(x[0][1]).lower(), str(x[0][2]).lower()))
    
    current_data_row = FIRST_ROW_DATASHEET_FOR_RECORDS
    if combined_data:
        # Разделяем обратно на массивы после сортировки
        data_to_paste = [item[0] for item in combined_data]
        status_matrix = [item[1] for item in combined_data]
        
        # Пакетная вставка в Excel
        ws_data.range((current_data_row, 1)).value = data_to_paste
        ws_data.range((current_data_row, COL_INDEX_START)).value = status_matrix
 
        last_row_log = ws_log.range('A' + str(ws_log.cells.rows.count)).end('up').row + 1
        ws_log.range((last_row_log, 1)).value = "Количество строк диапазона копирования"
        ws_log.range((last_row_log, 3)).value = len(data_to_paste)



def generate_schedule_for_all(wb, ws_data, max_cols):
    """
    Создает и заполняет финальный шахматный отчет 'СПИСОК ДЛЯ ВСЕХ'.
    Перенесено из VBA-процедуры Sub GenerateScheduleForAll().
    """
    # 1. Подготовка и очистка целевого листа
    if OUT_SHEET_NAME in [s.name for s in wb.sheets]:
        ws_dest = wb.sheets[OUT_SHEET_NAME]
        ws_dest.clear()
    else:
        ws_dest = wb.sheets.add(name=OUT_SHEET_NAME, after=wb.sheets[wb.sheets.count-1])
        
    # 2. Запись статических заголовков ФИО
    ws_dest.range('A1').value = ["Фамилия", "Имя", "Отчество", "Телефон"]
    
    # 3. Генерация календарной сетки (даты и подписи смен)
    for d in range(DAYS_TO_SHOW):
        col_date = 5 + d * 2
        current_date = DATE_START + timedelta(days=d)
        
        # Запись объединенной даты во 1-ю строку и подзаголовков во 2-ю
        ws_dest.range((1, col_date)).value = current_date.strftime("%d %B")
        ws_dest.range((2, col_date)).value = "СЛУЖЕНИЕ"
        ws_dest.range((2, col_date + 1)).value = "СМЕНА"
        
        # Центрирование и объединение ячеек даты под 2 колонки
        date_merge_rng = ws_dest.range((1, col_date), (1, col_date + 1))
        date_merge_rng.merge()
        date_merge_rng.api.HorizontalAlignment = -4108  # xlCenter
        date_merge_rng.api.VerticalAlignment = -4108    # xlCenter
        
    # 4. Сбор карты рабочих колонок с листа Данные (Служение, Дата, Смена)
    col_info = {}
    for p in range(COL_INDEX_START, max_cols + 1):
        svc_name = ws_data.range((1, p)).value
        date_val = ws_data.range((2, p)).value
        shift_name = ws_data.range((3, p)).value
        
        if date_val:
            # Формирование строкового ключа даты для сопоставления
            date_key = date_val.strftime("%d.%m.%Y") if isinstance(date_val, datetime) else str(date_val)
            if date_key not in col_info:
                col_info[date_key] = []
            col_info[date_key].append({'col': p, 'service': svc_name, 'shift': shift_name})
            
    # 5. Заполнение расписания по участникам
    last_row_src = ws_data.range('A' + str(ws_data.cells.rows.count)).end('up').row
    out_row = 3
    
    if last_row_src >= FIRST_ROW_DATASHEET_FOR_RECORDS:
        for i in range(FIRST_ROW_DATASHEET_FOR_RECORDS, last_row_src + 1):
            # Проверяем, выбрал ли участник хотя бы одну смену (наличие единицы в строке)
            row_vals = ws_data.range((i, COL_INDEX_START), (i, max_cols)).value
            if not isinstance(row_vals, list):
                row_vals = [row_vals]
            if 1 not in row_vals:
                continue  # Пропускаем участника, если у него везде нули
                
            # Чтение базовых анкетных данных
            surname = ws_data.range((i, 1)).value
            name_ = ws_data.range((i, 2)).value
            patronymic = ws_data.range((i, 3)).value
            phone = ws_data.range((i, 4)).value
            
            # Запись анкеты на целевой лист
            ws_dest.range((out_row, 1)).value = [surname, name_, patronymic, phone]
            
            # Проход по календарным дням сетки и выставление назначений
            for d in range(DAYS_TO_SHOW):
                col_date_out = 5 + d * 2
                cur_date_key = (DATE_START + timedelta(days=d)).strftime("%d.%m.%Y")
                
                svc_assigned = ""
                shift_assigned = ""
                
                if cur_date_key in col_info:
                    for item in col_info[cur_date_key]:
                        # Если у участника стоит 1 в этой колонке на листе Данные
                        if ws_data.range((i, item['col'])).value == 1:
                            svc_assigned = item['service']
                            shift_assigned = item['shift']
                            break  # Берем первое найденное совпадение по дню
                            
                ws_dest.range((out_row, col_date_out)).value = svc_assigned
                ws_dest.range((out_row, col_date_out + 1)).value = shift_assigned
                
            out_row += 1
            
    # 6. Итоговая сортировка результатов на листе по ФИО (колонки A, B, C)
    # 6. Итоговая сортировка результатов на листе по ФИО (колонки A, B, C) через чтение-сортировку массива
    if out_row > 3:
        all_results_range = ws_dest.range(f"A3:N{out_row - 1}")
        results_data = all_results_range.value
        if isinstance(results_data, list):
         # Если строка одна, results_data будет одномерным списком, превращаем в двумерный
            if not isinstance(results_data[0], list):
                results_data = [results_data]
            # Сортируем массив по Фамилии(0), Имени(1), Отчеству(2)
            results_data.sort(key=lambda x: (str(x[0] or "").lower(), str(x[1] or "").lower(), str(x[2] or "").lower()))
            all_results_range.value = results_data

        
    return out_row - 3  # Возвращает количество обработанных участников для MsgBox

# --- ДИСПЕТЧЕР (ГЛАВНАЯ ФУНКЦИЯ) ---

def main():
    wb = xw.Book.caller()
    
    # Инициализация листов книги
    ws_reg = wb.sheets[REGISTRATION_SHEET_NAME]
    ws_data = wb.sheets[DATA_SHEET_NAME]
    ws_log = wb.sheets[LOG_SHEET_NAME]
    
    # 1. Подготовка окружения и логов
    log_row = init_logging_sheet(ws_log)
    key_cols = get_key_columns_dict(ws_reg)
    
    # Оптимизация производительности Excel
    wb.app.screen_updating = False
    wb.app.calculation = 'manual'
    
    try:
        # 2. Поиск соответствий заголовков по ключевым словам
        reg_cols, max_cols = map_registration_columns(ws_reg, ws_data, ws_log, log_row)
        
        # 3. Генерация ключей участников и отсеивание дубликатов
        last_row_reg = process_duplicates_and_keys(ws_reg, ws_log, key_cols)
        
        # 4. Копирование и агрегация данных на лист "Данные"
        copy_registration_to_data(ws_reg, ws_data, ws_log, key_cols, last_row_reg, reg_cols, max_cols)
        
        # 5. Сборка и форматирование финальной шахматки расписания
        total_participants = generate_schedule_for_all(wb, ws_data, max_cols)
        
        # Завершение процессов
        wb.app.screen_updating = True
        wb.sheets[OUT_SHEET_NAME].activate()
        wb.app.api.MsgBox(f"Лист '{OUT_SHEET_NAME}' сформирован. Участников: {total_participants}", 64, "Успех")
        
    finally:
        # Гарантированный возврат исходных настроек приложения Excel
        wb.app.calculation = 'automatic'
        wb.app.screen_updating = True


def apply_changes_only():
    """
    Заглушка для вызова из ApplyChangesOnlyCall.
    Сюда можно перенести логику частичного обновления данных.
    """
    pass


def export_pdf_button():
    """
    Заглушка для вызова из ExportPDF.
    Сюда можно перенести логику выгрузки отчета в PDF-формат.
    """
    pass
