import pandas as pd
import numpy as np

def clean_marketing_data(orders_path, spend_path):
    # 1. Загрузка данных
    orders = pd.read_csv(orders_path)
    spend = pd.read_csv(spend_path)

    # Функция для обработки разных форматов дат
    def parse_dates(df, column):
        # Пытаемся автоматически распознать разные форматы (день/месяц/год, словами и т.д.)
        df[column] = pd.to_datetime(df[column], errors='coerce', dayfirst=True)
        return df

    # 2. Очистка таблицы Заказов (orders)
    orders = parse_dates(orders, 'Дата')
    
    # Приводим статус и канал к единому регистру и удаляем лишние пробелы
    orders['Статус оплаты'] = orders['Статус оплаты'].str.strip().str.capitalize()
    orders['Канал привлечения'] = orders['Канал привлечения'].str.strip().str.capitalize()
    
    # Обработка пропусков
    orders['Сумма'] = orders['Сумма'].fillna(0) # Если суммы нет, ставим 0
    orders['Канал привлечения'] = orders['Канал привлечения'].fillna('Unknown') # Если канал не указан
    orders['Статус оплаты'] = orders['Статус оплаты'].fillna('Не указан')

    # 3. Очистка таблицы Расходов (ad_spend)
    spend = parse_dates(spend, 'Дата')
    spend['Канал'] = spend['Канал'].str.strip().str.capitalize()
    
    # Заполняем пустые траты нулем (чтобы не ломать расчеты)
    spend['Потрачено'] = spend['Потрачено'].fillna(0)

    # 4. Сохранение чистых файлов
    orders.to_csv('orders_cleaned.csv', index=False)
    spend.to_csv('ad_spend_cleaned.csv', index=False)
    
    print("Очистка завершена! Файлы orders_cleaned.csv и ad_spend_cleaned.csv созданы.")

# Запуск (убедись, что файлы лежат в той же папке, что и скрипт)
clean_marketing_data('orders.csv', 'ad_spend.csv')