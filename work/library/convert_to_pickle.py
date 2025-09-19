import pandas as pd
from pathlib import Path
import os

def excel_to_pickle():
    try:
        # Определяем корневую директорию проекта
        BASE_DIR = Path(__file__).resolve().parent.parent
        DATA_DIR = BASE_DIR / "data"
        DATA_DIR.mkdir(exist_ok=True)
        
        # Путь к исходному Excel-файлу
        excel_path = BASE_DIR / "data/sport_goods_db.xlsx"
        if not excel_path.exists():
            raise FileNotFoundError(f"Файл {excel_path} не найден")
        
        excel = pd.ExcelFile(excel_path)
        for sheet in excel.sheet_names:
            if sheet.lower() not in ['описание']:
                pkl_path = DATA_DIR / f"{sheet}.pkl"
                if not pkl_path.exists():
                    df = excel.parse(sheet)
                    df.to_pickle(pkl_path)
                    print(f"Создан файл: {pkl_path}")
        
        print("Все данные готовы!")
        return True
    except Exception as e:
        print(f"Ошибка конвертации: {e}")
        return False

def ensure_data_exists():
    # Определяем корневую директорию проекта
    BASE_DIR = Path(__file__).resolve().parent.parent
    DATA_DIR = BASE_DIR / "data"
    
    required_files = ['Товары.pkl', 'Заказы.pkl', 'Поставщики.pkl', 'Заказчики.pkl']
    
    # Проверяем наличие всех файлов
    all_exist = all((DATA_DIR / file).exists() for file in required_files)
    
    if not all_exist:
        print("Обнаружены отсутствующие файлы данных. Запускаю конвертацию...")
        return excel_to_pickle()
    return True

if __name__ == "__main__":
    ensure_data_exists()