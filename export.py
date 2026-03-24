"""
Модуль экспорта результатов в Excel
"""
import pandas as pd
from datetime import datetime
from typing import List


def export_results_to_excel(
    df: pd.DataFrame,
    output_path: str,
    sheet_name: "Отчет" = "Отчет"
) -> str:
    """
    Экспорт результатов сверки в Excel файл
    
    Параметры:
    - df: DataFrame с результатами
    - output_path: путь к выходному файлу
    - sheet_name: имя листа
    
    Возвращает: путь к созданному файлу
    """
    # Создаем копию для экспорта
    export_df = df.copy()
    
    # Форматируем даты
    for col in ['Дата 1С', 'Дата ПФ']:
        if col in export_df.columns:
            export_df[col] = export_df[col].apply(
                lambda x: x.strftime('%d.%m.%Y') if pd.notna(x) and isinstance(x, datetime) else x
            )
    
    # Форматируем суммы с 2 знаками после запятой
    for col in ['Сумма 1С', 'Сумма ПФ', 'Расхождение суммы']:
        if col in export_df.columns:
            export_df[col] = export_df[col].apply(
                lambda x: f"{x:,.2f}" if pd.notna(x) else ""
            )
    
    # Создаем Excel writer с движком openpyxl
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        export_df.to_excel(writer, sheet_name=sheet_name, index=False)
        
        # Получаем workbook и worksheet для форматирования
        workbook = writer.book
        worksheet = writer.sheets[sheet_name]
        
        # Настраиваем ширину колонок
        column_widths = {
            'A': 30,  # Контрагент 1С
            'B': 30,  # Контрагент ПФ
            'C': 25,  # Статус
            'D': 15,  # Сумма 1С
            'E': 15,  # Сумма ПФ
            'F': 18,  # Расхождение суммы
            'G': 12,  # Дата 1С
            'H': 12,  # Дата ПФ
            'I': 20,  # Документ 1С
            'J': 30,  # Назначение платежа ПФ
        }
        
        for col, width in column_widths.items():
            worksheet.column_dimensions[col].width = width
        
        # Форматируем заголовок
        from openpyxl.styles import Font, Alignment, PatternFill
        
        header_font = Font(bold=True, size=11)
        header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font_color = Font(bold=True, size=11, color="FFFFFF")
        
        for cell in worksheet[1]:
            cell.font = header_font_color
            cell.alignment = header_alignment
            cell.fill = header_fill
        
        # Применяем выравнивание по левому краю для текстовых колонок
        text_alignment = Alignment(horizontal='left', vertical='center')
        center_alignment = Alignment(horizontal='center', vertical='center')
        right_alignment = Alignment(horizontal='right', vertical='center')
        
        # Применяем форматирование к строкам данных
        for row in worksheet.iter_rows(min_row=2, max_row=worksheet.max_row):
            for cell in row:
                cell.alignment = text_alignment
                
                # Центрируем статус
                if cell.column == 3:  # Колонка Статус
                    cell.alignment = center_alignment
                
                # Правое выравнивание для сумм
                if cell.column in [4, 5, 6]:  # Колонки сумм
                    cell.alignment = right_alignment
                
                # Центрируем даты
                if cell.column in [7, 8]:  # Колонки дат
                    cell.alignment = center_alignment
        
        # Добавляем автофильтр
        worksheet.auto_filter.ref = worksheet.dimensions
    
    return output_path


def create_summary_report(
    df: pd.DataFrame,
    output_path: str
) -> str:
    """
    Создание сводного отчета по результатам сверки
    
    Параметры:
    - df: DataFrame с результатами
    - output_path: путь к выходному файлу
    
    Возвращает: путь к созданному файлу
    """
    # Создаем сводную таблицу по статусам
    summary = df.groupby('Статус').agg({
        'Сумма 1С': ['count', 'sum'],
        'Сумма ПФ': 'sum',
        'Расхождение суммы': 'sum'
    }).round(2)
    
    # Экспортируем сводный отчет
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        summary.to_excel(writer, sheet_name="Сводка", index=True)
        
        workbook = writer.book
        worksheet = writer.sheets["Сводка"]
        
        # Форматируем заголовок
        from openpyxl.styles import Font, Alignment, PatternFill
        
        header_font = Font(bold=True, size=11, color="FFFFFF")
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        
        for cell in worksheet[1]:
            cell.font = header_font
            cell.fill = header_fill
    
    return output_path
