import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path
import warnings
import sys

warnings.filterwarnings("ignore")


def load_pickle_data():
    BASE_DIR = Path(__file__).resolve().parent.parent
    DATA_DIR = BASE_DIR / "data"
    
    required_files = {
        'Товары': ['id', 'name', 'category', 'price', 'stock_remain', 'deliverer_id'],
        'Заказы': ['id', 'дата', 'товар_id', 'количество', 'id_заказчика'],
        'Поставщики': ['deliverer_id', 'name', 'contacts', 'address'],
        'Заказчики': ['id_заказчика', 'фио', 'email', 'phone_number']
    }
    data = {}
    
    try:
        for table_name, required_cols in required_files.items():
            # Используем новый путь
            file_path = DATA_DIR / f"{table_name}.pkl"
            if not file_path.exists():
                raise FileNotFoundError(f"Файл {table_name}.pkl не найден")
            
            
            df = pd.read_pickle(file_path)
            if 'дата' in df.columns:
                df['дата'] = pd.to_datetime(df['дата'], format='%m/%d/%y')
            data[table_name] = df
            
            missing = [col for col in required_cols if col not in data[table_name].columns]
            if missing:
                raise ValueError(f"В таблице {table_name} отсутствуют колонки: {missing}")
                
        return data
    
    except Exception as e:
        print(f"Ошибка загрузки данных: {str(e)}", file=sys.stderr)
        sys.exit(1)

def generate_products_report(data, price_range=None, category=None):
    
    products = data['Товары'].copy()
    
    if price_range:
        min_p, max_p = price_range
        products = products[(products['price'] >= min_p) & (products['price'] <= max_p)]
    if category:
        products = products[products['category'] == category]
        
    return products

def generate_pivot_table(data, left_table, right_table, left_on, right_on):
    
    
    try:
        merged = pd.merge(
            data[left_table],
            data[right_table],
            left_on=left_on,
            right_on=right_on,
            how='left'
        )
        return merged 
    
    except KeyError as e:
        raise ValueError(f"Ошибка в данных: {e}")
    except KeyError as e:
        raise ValueError(f"Ошибка в данных: {e}")

def save_plot(fig, filename):
    
    BASE_DIR = Path(__file__).resolve().parent.parent
    GRAPHICS_DIR = BASE_DIR / "graphics"
    GRAPHICS_DIR.mkdir(exist_ok=True)
    
    path = GRAPHICS_DIR / filename
    fig.savefig(path, bbox_inches='tight')
    plt.close(fig)
    print(f"График сохранен: {path}")

def plot_sales_by_category(data):
    
    merged = pd.merge(data['Заказы'], data['Товары'], 
                    left_on='товар_id', right_on='id', how='left')
    
    categories_order = ['одежда', 'спорт инвентарь', 'питание']
    sales = merged.groupby('category')['количество'].sum().reindex(categories_order, fill_value=0)
    
    fig, ax = plt.subplots(figsize=(10, 6))
    sales.plot(kind='bar', ax=ax, color=['#1f77b4', '#ff7f0e', '#2ca02c'], edgecolor='black')
    
    ax.set(title='Продажи по категориям', xlabel='Категория', ylabel='Количество')
    plt.xticks(rotation=45)
    
    for idx, value in enumerate(sales):
        ax.text(idx, value + 0.5, f'{int(value)}', ha='center', va='bottom')
    
    save_plot(fig, 'sales_by_category.png')

def plot_price_distribution(data):
    
    fig, ax = plt.subplots(figsize=(10, 6))
    data['Товары'].boxplot(column='price', by='category', ax=ax, grid=False)
    ax.set(title='Распределение цен', xlabel='', ylabel='Цена')
    plt.suptitle('')
    save_plot(fig, 'price_distribution.png')

def generate_suppliers_report(data, min_stock=None):
    
    merged = pd.merge(
        data['Товары'],
        data['Поставщики'],
        on='deliverer_id',
        how='left'
    )
    
    
    report = merged.groupby('name_y').agg(
        total_products=('id', 'count'),
        total_stock=('stock_remain', 'sum'),
        avg_price=('price', 'mean')
    ).reset_index()
    
    
    if min_stock is not None:
        report = report[report['total_stock'] >= min_stock]
    
    report.columns = ['Поставщик', 'Количество товаров', 'Общий остаток', 'Средняя цена']
    return report.sort_values('Количество товаров', ascending=False)

def plot_sales_trend(data):
   
    merged = pd.merge(data['Заказы'], data['Товары'], 
                     left_on='товар_id', right_on='id', how='left')
    
    
    merged['Месяц'] = merged['дата'].dt.to_period('M')
    sales_trend = merged.groupby('Месяц')['количество'].sum().reset_index()
    sales_trend['Месяц'] = sales_trend['Месяц'].astype(str)
    
    
    fig, ax = plt.subplots(figsize=(12, 6))
    ax.plot(sales_trend['Месяц'], sales_trend['количество'], 
            marker='o', linestyle='-', color='#2ca02c')
    
    ax.set(title='Динамика продаж по месяцам', 
           xlabel='Месяц', 
           ylabel='Количество продаж')
    plt.xticks(rotation=45)
    
    
    for x, y in zip(sales_trend['Месяц'], sales_trend['количество']):
        ax.text(x, y + 0.5, f'{int(y)}', ha='center', va='bottom')
    
    save_plot(fig, 'sales_trend.png')