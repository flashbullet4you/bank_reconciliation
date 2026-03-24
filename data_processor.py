"""
Модуль обработки данных для сверки банковских выписок
"""
import pandas as pd
import re
from typing import Optional, Tuple
from datetime import datetime


def load_excel_file(file_path: str) -> pd.DataFrame:
    """Загрузка Excel файла (xlsx или xls)"""
    if file_path.endswith('.xls'):
        return pd.read_excel(file_path, engine='xlrd')
    else:
        return pd.read_excel(file_path, engine='openpyxl')


def clean_counterparty_name(name: str) -> str:
    """
    Очистка названия контрагента от организационно-правовых форм
    """
    if pd.isna(name):
        return ""
    
    name = str(name).strip()
    
    # Список организационно-правовых форм для удаления
    opf_patterns = [
        r'\bИП\b',
        r'\bИндивидуальный предприниматель\b',
        r'\bООО\b',
        r'\bОбщество с ограниченной ответственностью\b',
        r'\bАО\b',
        r'\bАкционерное общество\b',
        r'\bПАО\b',
        r'\bПубличное акционерное общество\b',
        r'\bЗАО\b',
        r'\bОАО\b',
        r'\bУП\b',
        r'\bЧОУ\b',
        r'\bНОЧУ\b',
        r'\bГБОУ\b',
        r'\bМБОУ\b',
        r'\bФГБОУ\b',
        r'\bФГАОУ\b',
    ]
    
    cleaned_name = name
    for pattern in opf_patterns:
        cleaned_name = re.sub(pattern, '', cleaned_name, flags=re.IGNORECASE)
    
    # Удаляем лишние пробелы
    cleaned_name = ' '.join(cleaned_name.split())
    
    return cleaned_name.strip()


def normalize_date(date_value) -> Optional[datetime]:
    """Нормализация даты"""
    if pd.isna(date_value):
        return None
    
    if isinstance(date_value, datetime):
        return date_value
    
    if isinstance(date_value, str):
        # Пробуем различные форматы
        date_formats = [
            '%d.%m.%Y',
            '%Y-%m-%d',
            '%d/%m/%Y',
            '%m/%d/%Y',
            '%d.%m.%y',
        ]
        for fmt in date_formats:
            try:
                return datetime.strptime(date_value.strip(), fmt)
            except ValueError:
                continue
    
    return None


def parse_1c_file(file_path: str) -> pd.DataFrame:
    """
    Парсинг файла 1С
    Ожидаемые колонки: Дата, Номер, Контрагент, Сумма, Валюта
    """
    df = load_excel_file(file_path)
    
    # Приводим названия колонок к нижнему регистру и убираем пробелы
    df.columns = [str(col).strip().lower() for col in df.columns]
    
    # Проверяем наличие обязательных колонок
    required_columns = ['дата', 'контрагент', 'сумма']
    missing_columns = []
    for col in required_columns:
        if col not in df.columns:
            missing_columns.append(col)
    
    if missing_columns:
        raise ValueError(f"Отсутствуют обязательные колонки: {', '.join(missing_columns)}")
    
    # Создаем результирующий DataFrame
    result = pd.DataFrame()
    result['date'] = df['дата'].apply(normalize_date)
    result['counterparty_raw'] = df['контрагент']
    result['counterparty'] = df['контрагент'].apply(clean_counterparty_name)
    result['amount'] = pd.to_numeric(df['сумма'], errors='coerce').abs()
    result['currency'] = df.get('валюта', 'руб.')
    result['source'] = '1C'
    result['original_index'] = df.index
    
    # Добавляем номер документа если есть
    if 'номер' in df.columns:
        result['doc_number'] = df['номер']
    else:
        result['doc_number'] = None
    
    return result


def parse_planfact_file(file_path: str) -> pd.DataFrame:
    """
    Парсинг файла ПланФакт
    Ожидаемые колонки: Дата оплаты, Контрагент, Сумма, Статья
    """
    df = load_excel_file(file_path)
    
    # Приводим названия колонок к нижнему регистру и убираем пробелы
    df.columns = [str(col).strip().lower() for col in df.columns]
    
    # Проверяем наличие обязательных колонок
    required_columns = ['дата оплаты', 'контрагент']
    missing_columns = []
    for col in required_columns:
        if col not in df.columns:
            missing_columns.append(col)
    
    if missing_columns:
        raise ValueError(f"Отсутствуют обязательные колонки: {', '.join(missing_columns)}")
    
    # Создаем результирующий DataFrame
    result = pd.DataFrame()
    result['date'] = df['дата оплаты'].apply(normalize_date)
    result['counterparty_raw'] = df['контрагент']
    result['counterparty'] = df['контрагент'].apply(clean_counterparty_name)
    
    # Обработка суммы: складываем "Оплата поставщику ТУ" и "НДС (Возмещение)"
    # Ищем колонки со статьями расходов
    amount_col = None
    nds_col = None
    
    for col in df.columns:
        col_lower = str(col).lower()
        if 'оплата поставщику' in col_lower or col_lower == 'сумма':
            amount_col = col
        if 'ндс' in col_lower and ('возмещение' in col_lower or 'возм' in col_lower):
            nds_col = col
    
    # Если есть обе колонки, складываем
    if amount_col and nds_col:
        amount_values = pd.to_numeric(df[amount_col], errors='coerce')
        nds_values = pd.to_numeric(df[nds_col], errors='coerce')
        # Сумма по модулю (ПФ суммы с минусом для расхода)
        result['amount'] = (amount_values + nds_values).abs()
    elif amount_col:
        result['amount'] = pd.to_numeric(df[amount_col], errors='coerce').abs()
    else:
        result['amount'] = 0.0
    
    result['currency'] = df.get('валюта', 'RUB')
    result['source'] = 'PF'
    result['original_index'] = df.index
    
    # Добавляем дополнительные поля если есть
    if 'статья' in df.columns:
        result['article'] = df['статья']
    else:
        result['article'] = None
    
    if 'назначение платежа' in df.columns:
        result['payment_purpose'] = df['назначение платежа']
    else:
        result['payment_purpose'] = None
    
    return result


def validate_1c_columns(file_path: str) -> Tuple[bool, list]:
    """Проверка наличия обязательных колонок в файле 1С"""
    df = load_excel_file(file_path)
    df.columns = [str(col).strip().lower() for col in df.columns]
    
    required_columns = ['дата', 'контрагент', 'сумма']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    return len(missing_columns) == 0, missing_columns


def validate_planfact_columns(file_path: str) -> Tuple[bool, list]:
    """Проверка наличия обязательных колонок в файле ПланФакт"""
    df = load_excel_file(file_path)
    df.columns = [str(col).strip().lower() for col in df.columns]
    
    required_columns = ['дата оплаты', 'контрагент']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    return len(missing_columns) == 0, missing_columns
