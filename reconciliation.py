"""
Модуль сверки данных из 1С и ПланФакта
"""
import pandas as pd
from datetime import datetime, timedelta
from typing import List, Dict, Tuple
from dataclasses import dataclass
from enum import Enum


class ReconciliationStatus(Enum):
    """Статусы сверки"""
    MATCHED = "сверен"
    DATE_MISMATCH = "расхождение в дате"
    AMOUNT_MISMATCH = "расхождение в сумме"
    NOT_IN_1C = "не найден в выписке"
    NOT_IN_PF = "не найден в ПФ"
    MISSING_REQUISITE = "отсутствует реквизит"


@dataclass
class ReconciliationResult:
    """Результат сверки одной записи"""
    counterparty_1c: str
    counterparty_pf: str
    status: ReconciliationStatus
    amount_1c: float
    amount_pf: float
    amount_difference: float
    date_1c: datetime
    date_pf: datetime
    doc_number_1c: str
    payment_purpose_pf: str
    index_1c: int
    index_pf: int


def compare_amounts(amount1: float, amount2: float, tolerance: float = 0.01) -> bool:
    """Сравнение сумм с допустимой погрешностью"""
    return abs(amount1 - amount2) <= tolerance


def compare_dates(date1: datetime, date2: datetime, days_tolerance: int = 0) -> bool:
    """Сравнение дат с допустимым отклонением в днях"""
    if date1 is None or date2 is None:
        return False
    if days_tolerance == 0:
        return date1.date() == date2.date()
    else:
        return abs((date1 - date2).days) <= days_tolerance


def find_missing_requisites(df: pd.DataFrame) -> pd.DataFrame:
    """Поиск записей с отсутствующими реквизитами"""
    missing = df[
        (df['counterparty'].isna() | (df['counterparty'] == '')) |
        (df['amount'].isna() | (df['amount'] == 0)) |
        (df['date'].isna())
    ].copy()
    return missing


def reconcile(
    df_1c: pd.DataFrame,
    df_pf: pd.DataFrame,
    date_tolerance_days: int = 0
) -> List[ReconciliationResult]:
    """
    Основная функция сверки данных
    
    Параметры:
    - df_1c: DataFrame с данными из 1С
    - df_pf: DataFrame с данными из ПланФакт
    - date_tolerance_days: допустимое расхождение дат в днях
    
    Возвращает: список результатов сверки
    """
    results = []
    
    # Копируем DataFrame для работы
    df_1c_work = df_1c.copy()
    df_pf_work = df_pf.copy()
    
    # Добавляем флаги обработанных записей
    df_1c_work['processed'] = False
    df_pf_work['processed'] = False
    
    # Проверяем записи с отсутствующими реквизитами
    missing_1c = find_missing_requisites(df_1c_work)
    missing_pf = find_missing_requisites(df_pf_work)
    
    # Обработка записей 1С с отсутствующими реквизитами
    for idx, row in missing_1c.iterrows():
        results.append(ReconciliationResult(
            counterparty_1c=row.get('counterparty_raw', ''),
            counterparty_pf='',
            status=ReconciliationStatus.MISSING_REQUISITE,
            amount_1c=row.get('amount', 0),
            amount_pf=0,
            amount_difference=row.get('amount', 0),
            date_1c=row.get('date'),
            date_pf=None,
            doc_number_1c=row.get('doc_number', ''),
            payment_purpose_pf='',
            index_1c=row.get('original_index', idx),
            index_pf=-1
        ))
        df_1c_work.loc[df_1c_work['original_index'] == row['original_index'], 'processed'] = True
    
    # Обработка записей ПФ с отсутствующими реквизитами
    for idx, row in missing_pf.iterrows():
        results.append(ReconciliationResult(
            counterparty_1c='',
            counterparty_pf=row.get('counterparty_raw', ''),
            status=ReconciliationStatus.MISSING_REQUISITE,
            amount_1c=0,
            amount_pf=row.get('amount', 0),
            amount_difference=-row.get('amount', 0),
            date_1c=None,
            date_pf=row.get('date'),
            doc_number_1c='',
            payment_purpose_pf=row.get('payment_purpose', ''),
            index_1c=-1,
            index_pf=row.get('original_index', idx)
        ))
        df_pf_work.loc[df_pf_work['original_index'] == row['original_index'], 'processed'] = True
    
    # Основная сверка: перебираем записи ПланФакта
    for pf_idx, pf_row in df_pf_work.iterrows():
        if pf_row['processed']:
            continue
        
        if pd.isna(pf_row['counterparty']) or pf_row['counterparty'] == '':
            continue  # Уже обработано как missing_requisite
        
        # Ищем совпадения в 1С
        best_match = None
        best_match_score = 0
        
        for one_c_idx, one_c_row in df_1c_work.iterrows():
            if one_c_row['processed']:
                continue
            
            if pd.isna(one_c_row['counterparty']) or one_c_row['counterparty'] == '':
                continue
            
            # Сравниваем контрагентов (по очищенному названию)
            if one_c_row['counterparty'] != pf_row['counterparty']:
                continue
            
            # Считаем "очки" совпадения
            score = 0
            
            # Сумма совпадает
            amounts_match = compare_amounts(one_c_row['amount'], pf_row['amount'])
            if amounts_match:
                score += 2
            
            # Дата совпадает
            dates_match = compare_dates(
                one_c_row['date'], 
                pf_row['date'], 
                date_tolerance_days
            )
            if dates_match:
                score += 1
            
            if score > best_match_score:
                best_match_score = score
                best_match = (one_c_idx, one_c_row, amounts_match, dates_match)
        
        if best_match:
            one_c_idx, one_c_row, amounts_match, dates_match = best_match
            
            # Определяем статус
            if amounts_match and dates_match:
                status = ReconciliationStatus.MATCHED
            elif amounts_match and not dates_match:
                status = ReconciliationStatus.DATE_MISMATCH
            elif not amounts_match and dates_match:
                status = ReconciliationStatus.AMOUNT_MISMATCH
            else:
                # Оба не совпадают - выбираем приоритет
                status = ReconciliationStatus.DATE_MISMATCH
            
            # Добавляем результат
            results.append(ReconciliationResult(
                counterparty_1c=one_c_row.get('counterparty_raw', ''),
                counterparty_pf=pf_row.get('counterparty_raw', ''),
                status=status,
                amount_1c=one_c_row['amount'],
                amount_pf=pf_row['amount'],
                amount_difference=one_c_row['amount'] - pf_row['amount'],
                date_1c=one_c_row['date'],
                date_pf=pf_row['date'],
                doc_number_1c=one_c_row.get('doc_number', ''),
                payment_purpose_pf=pf_row.get('payment_purpose', ''),
                index_1c=one_c_row.get('original_index', one_c_idx),
                index_pf=pf_row.get('original_index', pf_idx)
            ))
            
            # Помечаем как обработанные
            df_1c_work.loc[df_1c_work.index == one_c_idx, 'processed'] = True
            df_pf_work.loc[df_pf_work.index == pf_idx, 'processed'] = True
        else:
            # Не найдено совпадение в 1С
            results.append(ReconciliationResult(
                counterparty_1c='',
                counterparty_pf=pf_row.get('counterparty_raw', ''),
                status=ReconciliationStatus.NOT_IN_1C,
                amount_1c=0,
                amount_pf=pf_row['amount'],
                amount_difference=-pf_row['amount'],
                date_1c=None,
                date_pf=pf_row['date'],
                doc_number_1c='',
                payment_purpose_pf=pf_row.get('payment_purpose', ''),
                index_1c=-1,
                index_pf=pf_row.get('original_index', pf_idx)
            ))
            df_pf_work.loc[df_pf_work.index == pf_idx, 'processed'] = True
    
    # Проверяем необработанные записи 1С (не найдены в ПФ)
    for one_c_idx, one_c_row in df_1c_work.iterrows():
        if one_c_row['processed']:
            continue
        
        if pd.isna(one_c_row['counterparty']) or one_c_row['counterparty'] == '':
            continue  # Уже обработано как missing_requisite
        
        results.append(ReconciliationResult(
            counterparty_1c=one_c_row.get('counterparty_raw', ''),
            counterparty_pf='',
            status=ReconciliationStatus.NOT_IN_PF,
            amount_1c=one_c_row['amount'],
            amount_pf=0,
            amount_difference=one_c_row['amount'],
            date_1c=one_c_row['date'],
            date_pf=None,
            doc_number_1c=one_c_row.get('doc_number', ''),
            payment_purpose_pf='',
            index_1c=one_c_row.get('original_index', one_c_idx),
            index_pf=-1
        ))
    
    return results


def results_to_dataframe(results: List[ReconciliationResult]) -> pd.DataFrame:
    """Преобразование результатов сверки в DataFrame"""
    data = []
    for r in results:
        data.append({
            'Контрагент 1С': r.counterparty_1c,
            'Контрагент ПФ': r.counterparty_pf,
            'Статус': r.status.value,
            'Сумма 1С': r.amount_1c,
            'Сумма ПФ': r.amount_pf,
            'Расхождение суммы': r.amount_difference,
            'Дата 1С': r.date_1c,
            'Дата ПФ': r.date_pf,
            'Документ 1С': r.doc_number_1c,
            'Назначение платежа ПФ': r.payment_purpose_pf,
        })
    
    return pd.DataFrame(data)


def filter_results(
    df: pd.DataFrame,
    date_from: datetime = None,
    date_to: datetime = None,
    date_filter_type: str = 'all',
    counterparty_filter: str = '',
    status_filter: str = 'all'
) -> pd.DataFrame:
    """
    Фильтрация результатов сверки
    
    Параметры:
    - df: DataFrame с результатами
    - date_from: начальная дата
    - date_to: конечная дата
    - date_filter_type: тип фильтрации дат ('all', '1c', 'pf')
    - counterparty_filter: фильтр по контрагенту
    - status_filter: фильтр по статусу
    """
    result_df = df.copy()
    
    # Фильтр по датам
    if date_from or date_to:
        if date_filter_type == 'all' or date_filter_type == 'all_dates':
            # Применяем к обеим датам
            if date_from:
                mask = (
                    (result_df['Дата 1С'].notna() & (result_df['Дата 1С'] >= date_from)) |
                    (result_df['Дата ПФ'].notna() & (result_df['Дата ПФ'] >= date_from))
                )
                result_df = result_df[mask]
            if date_to:
                mask = (
                    (result_df['Дата 1С'].notna() & (result_df['Дата 1С'] <= date_to)) |
                    (result_df['Дата ПФ'].notna() & (result_df['Дата ПФ'] <= date_to))
                )
                result_df = result_df[mask]
        
        elif date_filter_type == '1c':
            if date_from:
                result_df = result_df[result_df['Дата 1С'] >= date_from]
            if date_to:
                result_df = result_df[result_df['Дата 1С'] <= date_to]
        
        elif date_filter_type == 'pf':
            if date_from:
                result_df = result_df[result_df['Дата ПФ'] >= date_from]
            if date_to:
                result_df = result_df[result_df['Дата ПФ'] <= date_to]
    
    # Фильтр по контрагенту
    if counterparty_filter:
        filter_lower = counterparty_filter.lower()
        mask = (
            result_df['Контрагент 1С'].str.lower().str.contains(filter_lower, na=False) |
            result_df['Контрагент ПФ'].str.lower().str.contains(filter_lower, na=False)
        )
        result_df = result_df[mask]
    
    # Фильтр по статусу
    if status_filter and status_filter != 'all':
        result_df = result_df[result_df['Статус'] == status_filter]
    
    return result_df
