import pandas as pd
import os
from datetime import datetime

def filter_tenders(file_path, start_date=None, end_date=None):
    """
    Фильтрует таблицу торгов по номеру торга и дате публикации.
    
    :param file_path: Путь к исходному Excel файлу.
    :param start_date: Начальная дата фильтрации (формат 'ДД.ММ.ГГГГ' или 'ГГГГ-ММ-ДД').
    :param end_date: Конечная дата фильтрации.
    """
    # 1. Читаем файл
    print(f"Чтение файла: {file_path}...")
    df = pd.read_excel(file_path)
    
    # 2. Фильтрация по столбцу "Номер торга"
    # Приводим к строке, чтобы избежать ошибок с пустыми значениями (NaN)
    df['Номер торга_str'] = df['Номер торга'].astype(str)

    df = df[df['Цена'] != ' ']
    iskl = 'живот|мочи|медицин|масок|корм|химич|крови|выполнение|оказание|хирург|проведение|реактив|обслужива|сборка|перч.*смотров|гемодиа|операцион|микроорг|реагент'
    df = df[~df['Название'].str.lower().str.contains(iskl, regex=True)]
    
    # Условие: начинается с цифры (^\d) И длина >= 19 символов
    mask_tender = (df['Номер торга_str'].str.match(r'^\d')) & (df['Номер торга_str'].str.len() >= 19)
    df_filtered = df[mask_tender].copy()
    
    print(f"После фильтрации по номеру торга найдено строк: {len(df_filtered)}")

    # 3. Фильтрация по столбцу "Дата публикации" (если заданы даты)
    if start_date or end_date:
        # Парсим даты. dayfirst=True важен, так как формат ДД/ММ/ГГ
        # format='mixed' позволит корректно считать даты как с временем, так и без
        df_filtered['Дата_dt'] = pd.to_datetime(df_filtered['Дата публикации'], dayfirst=True, errors='coerce', format='mixed')
        
        if start_date:
            start_dt = pd.to_datetime(start_date, dayfirst=True)
            df_filtered = df_filtered[df_filtered['Дата_dt'] >= start_dt]
            
        if end_date:
            # Добавляем время 23:59:59, чтобы включить весь конечный день
            end_dt = pd.to_datetime(end_date, dayfirst=True) + pd.Timedelta(days=1, microseconds=-1)
            df_filtered = df_filtered[df_filtered['Дата_dt'] <= end_dt]
            
        print(f"После фильтрации по датам найдено строк: {len(df_filtered)}")
        
        # Удаляем временный столбец с датой
        df_filtered = df_filtered.drop(columns=['Дата_dt'])

    # Удаляем временный строковый столбец перед сохранением
    df_filtered = df_filtered.drop(columns=['Номер торга_str'])

    # 4. Формируем имя для нового файла
    dir_name, file_name = os.path.split(file_path)
    name, ext = os.path.splitext(file_name)
    try:
        new_file_name = 'C:/Users/Viktor/YandexDisk/Витя/' + f"{name}_фильтр{ext}"
        new_file_path = os.path.join(dir_name, new_file_name)
        # 5. Сохраняем результат
        df_filtered.to_excel(new_file_path, index=False)
        print(f"Готово! Отфильтрованная таблица сохранена в файл: {new_file_path}")
    except OSError:
        new_file_name = 'E:/YandexDisk/Витя/' + f"{name}_фильтр{ext}"
        new_file_path = os.path.join(dir_name, new_file_name)
        # 5. Сохраняем результат
        df_filtered.to_excel(new_file_path, index=False)
        print(f"Готово! Отфильтрованная таблица сохранена в файл: {new_file_path}")
    

    