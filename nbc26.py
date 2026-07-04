import xlwings as xw
import pandas as pd
import numpy as np
import traceback
from datetime import datetime

def get_log_sheet(wb):
    """Возвращает или создает очищенный лист для логов."""
    try:
        ws_log = wb.sheets['Логирование']
        ws_log.clear()
    except Exception:
        ws_log = wb.sheets.add('Логирование', after=wb.sheets[wb.sheets.count-1])
    return ws_log


def get_log_sheet_no_clear(wb):
    """Возвращает лист для логов БЕЗ очистки (для добавления записей)."""
    try:
        ws_log = wb.sheets['Логирование']
    except Exception:
        ws_log = wb.sheets.add('Логирование', after=wb.sheets[wb.sheets.count-1])
    return ws_log



def process_base_columns(reg_raw, log_messages):
    """Ищет базовые колонки, генерирует уникальные ключи и проверяет дубликаты."""
    phone_cols = [c for c in reg_raw.columns if 'номер телефона' in str(c).lower()]
    fam_cols = [c for c in reg_raw.columns if str(c).lower() == 'фамилия']
    name_cols = [c for c in reg_raw.columns if str(c).lower() == 'имя']
    patr_cols = [c for c in reg_raw.columns if str(c).lower() == 'отчество']
    
    key_cols = [c for c in reg_raw.columns if 'ключ строки' in str(c).lower()]
    check_cols = [c for c in reg_raw.columns if 'автопроверка дублей' in str(c).lower()]
    account_cols = [c for c in reg_raw.columns if 'учитывать регистрацию' in str(c).lower() and len(str(c)) < 120]
    
    p_col = phone_cols[0] if phone_cols else 'Телефон'
    f_col = fam_cols[0] if fam_cols else 'Фамилия'
    n_col = name_cols[0] if name_cols else 'Имя'
    pt_col = patr_cols[0] if patr_cols else 'Отчество'
    k_col = key_cols[0] if key_cols else 'Ключ строки'
    c_col = check_cols[0] if check_cols else 'Автопроверка дублей'
    a_col = account_cols[0] if account_cols else 'Учитывать регистрацию'

    reg_raw[p_col] = reg_raw[p_col].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
    reg_raw['Cleaned_Phone'] = reg_raw[p_col].str.replace(r'\D', '', regex=True)
    
    reg_raw[k_col] = (
        reg_raw[f_col].astype(str) + ';' + 
        reg_raw[n_col].astype(str) + ';' + 
        reg_raw[pt_col].fillna('').astype(str) + ';' + 
        reg_raw['Cleaned_Phone']
    )
    
    reg_raw[c_col] = (~reg_raw.duplicated(subset=[k_col], keep='first')).astype(int)
    
    cols_dict = {
        'phone': p_col, 'fam': f_col, 'name': n_col, 'patr': pt_col,
        'key': k_col, 'check': c_col, 'account': a_col
    }
    return reg_raw, cols_dict


def filter_and_sort_participants(reg_raw, cols, log_messages):
    """Фильтрует участников со статусом 1 и сортирует по ФИО."""
    reg_raw['Filter_Check'] = reg_raw[cols['account']].astype(str).str.replace('.0', '', regex=False).str.strip()
    filtered_reg = reg_raw[reg_raw['Filter_Check'] == '1'].copy()
    log_messages.append([f"Строк со статусом '1' найдено: {len(filtered_reg)}"])
    return filtered_reg.sort_values(by=[cols['fam'], cols['name'], cols['patr']], ascending=True)


def export_base_fields_to_data_sheet(ws_data, filtered_reg, cols):
    """Очищает старые строки и выгружает столбцы ФИО на лист Данные."""
    last_row_data = ws_data.range('A' + str(ws_data.cells.last_cell.row)).end('up').row
    if last_row_data >= 5:
        ws_data.range(f'A5:Z{last_row_data}').clear_contents()
        
    base_cols_to_write = [cols['fam'], cols['name'], cols['patr'], cols['phone'], cols['key'], cols['account']]
    ws_data.range('A5').options(index=False, header=False).value = filtered_reg[base_cols_to_write]


def build_mapping_matrix(reg_raw, ws_data):
    """Строит карту соответствия столбцов между листом 'Данные' и 'Регистрация'."""
    header_row_data = ws_data.range('1:1').value  # Служение
    date_row_data = ws_data.range('2:2').value    # Дата
    shift_row_data = ws_data.range('3:3').value   # Смена
    
    mapping_dict = {}     
    column_day_idx = {}   
    total_cols = len(header_row_data)
    
    for idx in range(12, total_cols):
        service_name = header_row_data[idx]
        if not service_name:
            continue
            
        raw_date = str(date_row_data[idx]).strip().lower()
        raw_shift = str(shift_row_data[idx]).strip().lower()
        raw_service = str(service_name).strip().lower()
        
        if "-" in raw_date and "июл" not in raw_date:
            try:
                raw_date = pd.to_datetime(date_row_data[idx]).strftime('%d июля').lower()
            except:
                pass
        
        day_found = None
        for d_num in range(5):
            if str(15 + d_num) in raw_date:
                day_found = d_num
                break
        column_day_idx[idx] = day_found
        
        raw_date_clean = raw_date.split('(')[0].strip()
        found_reg_col = None
        
        for col_reg in reg_raw.columns:
            col_reg_lower = str(col_reg).lower()
            if raw_service in col_reg_lower:
                if raw_date_clean in col_reg_lower or (day_found is not None and str(15 + day_found) in col_reg_lower):
                    if raw_shift in col_reg_lower:
                        found_reg_col = col_reg
                        break
        
        mapping_dict[idx] = found_reg_col
        
    return mapping_dict, column_day_idx, header_row_data, shift_row_data


def export_shift_matrix_to_data_sheet(ws_data, filtered_reg, mapping_dict, header_row_data, log_messages):
    """Генерирует и записывает матрицу нулей и единиц (0/1) в столбцы смен."""
    matrix_result = []
    for _, row in filtered_reg.iterrows():
        row_status = []
        for idx in range(12, len(header_row_data)):
            if idx not in mapping_dict:
                continue
            reg_column = mapping_dict[idx]
            if reg_column and pd.notna(row[reg_column]) and str(row[reg_column]).strip() != "":
                val_lower = str(row[reg_column]).lower()
                row_status.append(0 if "нет возможности" in val_lower or "не планирую" in val_lower else 1)
            else:
                row_status.append(0)
        matrix_result.append(row_status)
        
    if matrix_result:
        ws_data.range((5, 13)).value = matrix_result
        log_messages.append(["Матрица смен успешно заполнена."])


def apply_manual_changes(wb, ws_data, log_messages):
    """Считывает лист 'Изменения' напрямую через xlwings и вносит правки на лист 'Данные'."""
    try:
        ws_chg = wb.sheets['Изменения']
    except Exception:
        log_messages.append(["Лист 'Изменения' не найден. Пропуск ручной корректировки."])
        return

    # Находим последнюю заполненную строку на листе Изменения
    last_row_chg = ws_chg.range('A' + str(ws_chg.cells.last_cell.row)).end('up').row
    if last_row_chg < 4:
        log_messages.append(["Лист Изменения пуст или содержит только шапку."])
        return

    # Читаем шапку смен из 3-й строки (столбцы G, H, I, J)
    shift_headers = [str(ws_chg.range((3, col)).value).strip().split('.')[0] for col in range(7, 11)]
    
    # Читаем весь массив данных изменений начиная с 4 строки (Столбцы A-J)
    chg_matrix = ws_chg.range(f'A4:J{last_row_chg}').value
    if not chg_matrix:
        return
        
    # Если прочиталась одна строка, xlwings возвращает плоский список — оборачиваем в список списков
    if not isinstance(chg_matrix[0], list):
        chg_matrix = [chg_matrix]

    # Чтение текущего состояния листа "Данные"
    data_headers = ws_data.range('1:1').value  # Служение
    data_dates = ws_data.range('2:2').value    # Дата
    data_shifts = ws_data.range('3:3').value   # Смена
    
    last_row_data = ws_data.range('A' + str(ws_data.cells.last_cell.row)).end('up').row
    if last_row_data < 5:
        return
    data_fio = ws_data.range(f'A5:C{last_row_data}').value
    
    shift_alias_map = {
        'завтрак': '1', 'смена 1': '1', 'смена1': '1',
        'обед': '2', 'смена 2': '2', 'смена2': '2',
        'полдник': '3', 'смена 3': '3', 'смена3': '3',
        'ужин': '4', 'смена 4': '4', 'смена4': '4'
    }

    count_applied = 0
    log_messages.append([f"--- ДИАГНОСТИКА EXCEL: Всего строк для обработки: {len(chg_matrix)} ---"])

    for r_idx, row in enumerate(chg_matrix):
        if len(row) < 6:
            continue
            
        fam = str(row[0]).strip().lower() if row[0] else ""
        name = str(row[1]).strip().lower() if row[1] else ""
        service = str(row[4]).strip().lower() if row[4] else ""
        date_val = str(row[5]).strip().lower() if row[5] else ""
        
        if not fam or fam == 'none' or not name or name == 'none':
            continue
            
        search_key = f"{fam};{name}"
        
        # УМНЫЙ РАЗБОР ДАТЫ
        if "-" in date_val and len(date_val) >= 10:
            day_num = date_val.split()[0].split('-')[-1]
            if day_num.startswith('0'):
                day_num = day_num[1:]
        else:
            day_num = "".join([ch for ch in date_val if ch.isdigit()])
            
        if not day_num:
            continue

        log_messages.append([f"Строка таблицы №{r_idx+4}: Ищем '{search_key}', день '{day_num}', служение '{service}'"])

        # Находим строку человека на листе "Данные"
        target_row_excel = None
        for d_idx, fio_list in enumerate(data_fio):
            if isinstance(fio_list, (list, tuple)) and len(fio_list) >= 2:
                db_fam = str(fio_list[0]).strip().lower()
                db_name = str(fio_list[1]).strip().lower()
                if db_fam == fam and db_name == name:
                    target_row_excel = 5 + d_idx  
                    break
                
        if not target_row_excel:
            log_messages.append([f"  -> Участник '{search_key}' не найден на листе Данные."])
            continue

        # Обрабатываем колонки изменений по сменам (Столбцы G, H, I, J соответствуют индексам 6, 7, 8, 9)
        for c_pos, shift_col_name in enumerate(['1', '2', '3', '4']):
            matrix_col_idx = 6 + c_pos # Индекс в подмассиве row
            if matrix_col_idx < len(row):
                new_val = row[matrix_col_idx]
                
                if new_val is None or str(new_val).strip() == "" or str(new_val).lower() == 'none':
                    continue
                    
                log_messages.append([f"  -> Проверяем смену '{shift_col_name}' со значением '{new_val}'"])
                column_matched = False
                
                for col_idx in range(12, len(data_headers)):
                    s_header = str(data_headers[col_idx]).strip().lower()
                    s_date = str(data_dates[col_idx]).strip().lower()
                    s_shift = str(data_shifts[col_idx]).strip().lower()
                    
                    s_day_num = "".join([ch for ch in s_date.split()[0].split('-')[-1] if ch.isdigit()])
                    if s_day_num.startswith('0') and len(s_day_num) > 1:
                        s_day_num = s_day_num[1:]
                        
                    if service in s_header and (day_num == s_day_num or day_num in s_date):
                        mapped_shift_num = None
                        for alias, num in shift_alias_map.items():
                            if alias in s_shift:
                                mapped_shift_num = num
                                break
                        
                        if mapped_shift_num == shift_col_name:
                            ws_data.range((target_row_excel, col_idx + 1)).value = int(float(new_val))
                            count_applied += 1
                            column_matched = True
                            log_messages.append([f"    [УСПЕХ] Смена {shift_col_name} изменена в столбце №{col_idx+1}"])
                            break
                            
                if not column_matched:
                    log_messages.append([f"    [ОШИБКА] Столбец для смены '{shift_col_name}' дня '{day_num}' не найден в шапке."])

    log_messages.append([f"Применено ручных корректировок из листа Изменения: {count_applied} ячеек."])


def generate_all_participants_report(wb, filtered_reg, cols, mapping_dict, column_day_idx, header_row_data, shift_row_data, days_to_show, date_start, ws_data=None):
    """Формирует сводный лист 'СПИСОК ДЛЯ ВСЕХ' на основе актуальной матрицы 'Данные'."""
    try:
        ws_out = wb.sheets['СПИСОК ДЛЯ ВСЕХ']
        ws_out.clear()
    except Exception:
        ws_out = wb.sheets.add('СПИСОК ДЛЯ ВСЕХ', after=wb.sheets[wb.sheets.count-1])
        
    ws_out.range('A1').value = ["Фамилия", "Имя", "Отчество", "Телефон"]
    
    # paragraph imports moved into PDF generator where used

    for d in range(days_to_show):
        col_date_idx = 5 + d * 2 
        ws_out.range((1, col_date_idx)).value = f"{15 + d} Июля"
        ws_out.range((1, col_date_idx), (1, col_date_idx + 1)).merge()
        ws_out.range((1, col_date_idx)).api.HorizontalAlignment = xw.constants.HAlign.xlHAlignCenter
        ws_out.range((2, col_date_idx)).value = "СЛУЖЕНИЕ"
        ws_out.range((2, col_date_idx + 1)).value = "СМЕНА"
        
    # Читаем ФИО и МАТРИЦУ СМЕН напрямую с листа Данные (чтобы учесть ручные правки)
    last_row_data = ws_data.range('A' + str(ws_data.cells.last_cell.row)).end('up').row
    current_matrix = ws_data.range(f'M5:BZ{last_row_data}').value if last_row_data >= 5 else []
    
    final_rows = []
    daily_schedules = {d: [] for d in range(days_to_show)}
    
    for r_idx, row in filtered_reg.reset_index(drop=True).iterrows():
        f_val, n_val, p_val = str(row[cols['fam']]), str(row[cols['name']]), str(row[cols['patr']])
        ph_val = str(row[cols['phone']]).split('.')[0].strip()
        if ph_val == 'None' or ph_val == 'nan': ph_val = ""
        
        participant_schedule = [f_val, n_val, p_val if p_val != 'None' and p_val != 'nan' else '', ph_val]
        person_status_row = current_matrix[r_idx] if r_idx < len(current_matrix) else []
        
        for d in range(days_to_show):
            found_service = ""
            found_shift = ""
            
            m_idx = 0
            for idx in range(12, len(header_row_data)):
                if idx not in mapping_dict:
                    continue
                
                if column_day_idx.get(idx) == d:
                    is_active = person_status_row[m_idx] if m_idx < len(person_status_row) else 0
                    if is_active == 1:
                        found_service = str(header_row_data[idx]).strip()
                        found_shift = str(shift_row_data[idx]).strip()
                        
                        daily_schedules[d].append({
                            'Служение': found_service, 'Смена': found_shift,
                            'Фамилия': f_val, 'Имя': n_val,
                            'Отчество': p_val if p_val != 'None' and p_val != 'nan' else '', 'Телефон': ph_val
                        })
                        break
                m_idx += 1
                        
            participant_schedule.extend([found_service, found_shift])
        final_rows.append(participant_schedule)
        
    if final_rows:
        ws_out.range('A3').value = final_rows
    return daily_schedules
def generate_daily_sheets(wb, daily_schedules, days_to_show, log_messages):
    """Создает структурированные листы на каждый день с тонкими разделителями."""
    for d in range(days_to_show):
        sheet_name = f"{15 + d} июля"
        try:
            ws_day = wb.sheets[sheet_name]
            ws_day.clear()
        except Exception:
            ws_day = wb.sheets.add(sheet_name, after=wb.sheets[wb.sheets.count-1])
            
        ws_day.range('A1').value = ["Служение", "Смена", "Фамилия", "Имя", "Отчество", "Телефон"]
        try: ws_day.range('A1:F1').api.font.bold.set(True)
        except:
            try: ws_day.range('A1:F1').api.Font.Bold = True
            except: pass
        
        if daily_schedules[d]:
            df_day = pd.DataFrame(daily_schedules[d])
            df_day = df_day.sort_values(
                by=['Служение', 'Смена', 'Фамилия', 'Имя', 'Отчество'],
                ascending=[True, True, True, True, True]
            )
            
            total_people = len(df_day)
            formatted_day_rows = []
            last_service = None
            last_shift = None
            
            thin_rows_indices = []
            current_row_excel = 2
            
            def _clean(val):
                if val is None:
                    return ''
                try:
                    if pd.isna(val):
                        return ''
                except Exception:
                    pass
                s = str(val).strip()
                if s.lower() in ('none', 'nan'):
                    return ''
                return s

            for _, sub_row in df_day.iterrows():
                current_service = _clean(sub_row['Служение'])
                current_shift = _clean(sub_row['Смена'])

                if last_service is not None:
                    if current_service != last_service or current_shift != last_shift:
                        formatted_day_rows.append(["", "", "", "", "", ""])
                        thin_rows_indices.append(current_row_excel)
                        current_row_excel += 1

                formatted_day_rows.append([
                    _clean(sub_row['Служение']), _clean(sub_row['Смена']), _clean(sub_row['Фамилия']),
                    _clean(sub_row['Имя']), _clean(sub_row['Отчество']), _clean(sub_row['Телефон'])
                ])
                last_service = current_service
                last_shift = current_shift
                current_row_excel += 1
            
            ws_day.range('A2').value = formatted_day_rows
            ws_day.autofit(axis='columns')
            
            for r_idx in thin_rows_indices:
                ws_day.range(f'A{r_idx}').row_height = 7.5
            
            last_row_actual = len(formatted_day_rows) + 1
            if last_row_actual >= 2:
                try: ws_day.range(f'E2:F{last_row_actual}').font.color = (128, 128, 128)
                except: pass
            
            log_messages.append([f"Лист '{sheet_name}' успешно создан. Внесено участников: {total_people}."])
        else:
            ws_day.range('A2').value = "На этот день никто не записан."
            log_messages.append([f"Лист '{sheet_name}' пуст (0 участников)."])


def create_export_sheets(wb, daily_schedules, days_to_show, log_messages):
    """ТОЛЬКО обновляет текст на листах экспорта, сохраняя форматирование и структуру пользователя."""
    for d in range(days_to_show):
        sheet_name = f"PDF-{15 + d} июля"
        try:
            ws_export = wb.sheets[sheet_name]
        except Exception:
            continue # Пропускаем, если пользователь еще не создал лист-шаблон
            
        # Защита от полной очистки стилей: стираем исключительно ТЕКСТ в ячейках
        ws_export.range('B1:B100').clear_contents()
        ws_export.range('D1:F100').clear_contents()
        
        current_row = 1
        date_label = f"{15 + d} июля | {datetime(2026, 7, 15 + d).strftime('%A')}"
        
        df_day = pd.DataFrame(daily_schedules[d])
        df_day = df_day[df_day['Служение'].str.strip() != ""]
        
        reserved = {'СТОЛОВАЯ': 20, 'ПОРЯДОК': 12, 'БАНЯ': 3}
        for serv_clean in ['СТОЛОВАЯ', 'ПОРЯДОК', 'БАНЯ']:
            part_rows = df_day[df_day['Служение'].astype(str).str.upper() == serv_clean]
            ws_export.range(f'B{current_row}').value = serv_clean
            current_row += 1
            
            for i in range(reserved[serv_clean]):
                if i < len(part_rows):
                    row = part_rows.iloc[i]
                    ws_export.range(f'B{current_row}').value = str(row['Смена']).upper()
                    ws_export.range(f'D{current_row}').value = str(row['Фамилия'])
                    ws_export.range(f'E{current_row}').value = str(row['Имя'])
                    ws_export.range(f'F{current_row}').value = str(row['Отчество'])
                current_row += 1
        ws_export.range('A1').value = date_label



def create_schedule_pdf(wb, daily_schedules, days_to_show, log_messages):
    """Экспортирует настроенные пользователем области листов Excel в один векторный PDF."""
    pdf_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'schedule.pdf')
    try:
        if os.path.exists(pdf_path): os.remove(pdf_path)
        sheets_to_print = [f"PDF-{15 + d} июля" for d in range(days_to_show) if f"PDF-{15 + d} июля" in [s.name for s in wb.sheets]]
        
        if sheets_to_print:
            wb.sheets[sheets_to_print].select()
            wb.api.ExportAsFixedFormat(0, pdf_path)
            wb.sheets.select()  # Снимаем групповое выделение
            return pdf_path
    except Exception as e:
        log_messages.append([f"Ошибка экспорта PDF: {str(e)}"])
    return None

def export_pdf_button():
    """Вызывается по нажатию кнопки экспорта PDF."""
    wb = xw.Book.caller()
    log_messages = []
    create_schedule_pdf(wb, {}, 5, log_messages)


def setup_blank_export_sheets():
    """ОТДЕЛЬНАЯ КНОПКА: Пересоздает листы экспорта с нуля для первоначальной настройки."""
    wb = xw.Book.caller()
    days_to_show = 5
    for d in range(days_to_show):
        sheet_name = f"PDF-{15 + d} июля"
        try: wb.sheets[sheet_name].delete()
        except Exception: pass
        
        ws_export = wb.sheets.add(sheet_name, after=wb.sheets[wb.sheets.count - 1])
        ws_export.range('A:A').column_width = 6.0
        ws_export.range('B:B').column_width = 14
        ws_export.range('C:C').column_width = 3.0  # Пустой разделительный столбец C
        ws_export.range('D:F').column_width = 16
        
        # Строем пустую болванку под ручное выравнивание пользователем
        current_row = 1
        for serv, rows_count in [('СТОЛОВАЯ', 20), ('ПОРЯДОК', 12), ('БАНЯ', 3)]:
            ws_export.range(f'B{current_row}').value = serv
            current_row += 1 + rows_count


def main():
    """Вызывается по кнопке 'Применить Изменения'. НЕ трогает структуру листов."""
    wb = xw.Book.caller()
    ws_reg = wb.sheets['Регистрация']
    ws_data = wb.sheets['Данные']
    ws_log = get_log_sheet(wb)
    
    has_manual_changes = False
    try:
        ws_chg = wb.sheets['Изменения']
        if ws_chg.range('A4').value is not None: has_manual_changes = True
    except: pass
    
    log_messages = [["--- СТАРТ ОБРАБОТКИ ДАННЫХ (БЕЗ ПЕРЕСОЗДАНИЯ ЛИСТОВ) ---"]]
    
    try:
        reg_raw = ws_reg.range('A1').options(pd.DataFrame, expand='table', index=False).value
        reg_raw = reg_raw.applymap(lambda x: x.strip() if isinstance(x, str) else x)
        
        reg_raw, cols = process_base_columns(reg_raw, log_messages)
        filtered_reg = filter_and_sort_participants(reg_raw, cols, log_messages)
        mapping_dict, column_day_idx, header_row_data, shift_row_data = build_mapping_matrix(filtered_reg, ws_data)
        
        if not has_manual_changes:
            # Запись единиц автопроверки строго по фиксированным координатам исходного кода
            ws_reg.range('A2').options(index=False, header=False).value = reg_raw.drop(columns=['Cleaned_Phone'])
            export_base_fields_to_data_sheet(ws_data, filtered_reg, cols)
            export_shift_matrix_to_data_sheet(ws_data, filtered_reg, mapping_dict, header_row_data, log_messages)
        else:
            apply_manual_changes(wb, ws_data, log_messages)
            
        date_start = pd.to_datetime('2026-07-15')
        days_to_show = 5
        
        daily_schedules = generate_all_participants_report(wb, filtered_reg, cols, mapping_dict, column_day_idx, header_row_data, shift_row_data, days_to_show, date_start, ws_data=ws_data)
        
        generate_daily_sheets(wb, daily_schedules, days_to_show, log_messages)
        
        # ТОЛЬКО обновляем текст внутри ячеек, форматирование пользователя не ломается!
        create_export_sheets(wb, daily_schedules, days_to_show, log_messages)
        
        log_messages.append(["--- МАКРОС УСПЕШНО СВЕРШИЛ РАБОТУ ---"])
    except Exception as e:
        log_messages.append(["!!! ПРОИЗОШЛА ОШИБКА !!!", str(e), traceback.format_exc()])
        
    ws_log.range('A1').value = log_messages



def export_pdf_button():
    """Функция для экспорта PDF по нажатию кнопки на листе."""
    import os
    
    wb = xw.Book.caller()
    
    # Получаем существующее логирование и добавляем новые записи
    ws_log = get_log_sheet_no_clear(wb)
    
    # Читаем существующие логи
    last_row_log = ws_log.range('A' + str(ws_log.cells.last_cell.row)).end('up').row
    existing_logs = []
    if last_row_log >= 1:
        existing_logs_data = ws_log.range(f'A1:A{last_row_log}').value
        if existing_logs_data:
            existing_logs = [item if isinstance(item, list) else [item] for item in existing_logs_data]
    
    timestamp = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    new_logs = [
        [""],
        [f"--- ГЕНЕРАЦИЯ PDF ФАЙЛА ({timestamp}) ---"]
    ]
    
    try:
        # Получаем информацию о днях
        days_to_show = 5
        
        # Собираем расписание из существующих листов дней
        daily_schedules = {d: [] for d in range(days_to_show)}
        
        for d in range(days_to_show):
            sheet_name = f"{15 + d} июля"
            try:
                ws_day = wb.sheets[sheet_name]
                last_row = ws_day.range('A' + str(ws_day.cells.last_cell.row)).end('up').row
                
                if last_row >= 2:
                    data_range = ws_day.range(f'A2:F{last_row}').value
                    if data_range:
                        rows_to_process = data_range if isinstance(data_range[0], (list, tuple)) else [data_range]
                        for row in rows_to_process:
                            if len(row) >= 6 and str(row[0]).strip():
                                daily_schedules[d].append({
                                    'Служение': str(row[0]).strip(),
                                    'Смена': str(row[1]).strip(),
                                    'Фамилия': str(row[2]).strip(),
                                    'Имя': str(row[3]).strip(),
                                    'Отчество': str(row[4]).strip(),
                                    'Телефон': str(row[5]).strip()
                                })
            except: pass
        
        # Создаем PDF
        pdf_path = create_schedule_pdf(wb, daily_schedules, days_to_show, [])
        
        # Создаем отдельные листы для экспорта
        create_export_sheets(wb, daily_schedules, days_to_show, new_logs)
        
        # Получаем информацию о созданном файле
        if os.path.exists(pdf_path):
            file_size = os.path.getsize(pdf_path)
            file_size_kb = file_size / 1024
            new_logs.append([f"✓ PDF создан: {pdf_path}"])
            new_logs.append([f"  Размер файла: {file_size_kb:.2f} KB ({file_size} bytes)"])
        
        new_logs.append(["✓ PDF успешно создан!"])
        
    except Exception as e:
        new_logs.append(["!!! ОШИБКА ПРИ СОЗДАНИИ PDF !!!"])
        new_logs.append([str(e)])
        new_logs.append([traceback.format_exc()])
    
    # Объединяем старые логи с новыми
    combined_logs = existing_logs + new_logs
    ws_log.range('A1').value = combined_logs


