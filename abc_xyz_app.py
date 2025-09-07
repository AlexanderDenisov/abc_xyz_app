import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment

st.title("📊 ABC-XYZ анализ (с окраской ABC-XYZ)")

st.write("""
Выберите метод анализа и загрузите файлы:

1. **Продажи → ABC и XYZ**  
2. **Продажи → ABC + Спрос → XYZ**
""")

# Выбор метода
method = st.radio(
    "Выберите метод анализа:",
    ("Продажи для ABC и XYZ", "Продажи для ABC + Спрос для XYZ")
)

# ---------- Функции анализа ----------
def abc_analysis(df):
    df["Итого"] = df.iloc[:, 1:].sum(axis=1)
    total_sales = df["Итого"].sum()
    df_result = df[["Наименование товара", "Итого"]].copy()
    df_result["Доля,%"] = df_result["Итого"] / total_sales * 100
    df_result = df_result.sort_values("Итого", ascending=False)
    df_result["Накопленная доля,%"] = df_result["Доля,%"].cumsum()
    def abc_group(cum_share):
        if cum_share <= 80:
            return "A"
        elif cum_share <= 95:
            return "B"
        else:
            return "C"
    df_result["ABC"] = df_result["Накопленная доля,%"].apply(abc_group)
    df_result.reset_index(drop=True, inplace=True)
    df_result.index = df_result.index + 1
    df_result.index.name = "№"
    return df_result

def xyz_analysis(df):
    df["Среднее"] = df.iloc[:, 1:].mean(axis=1)
    df["СтандОтклон"] = df.iloc[:, 1:].std(axis=1, ddof=0)
    df["CV"] = df["СтандОтклон"] / df["Среднее"] * 100
    def xyz_group(cv):
        if cv <= 10:
            return "X"
        elif cv <= 25:
            return "Y"
        else:
            return "Z"
    df["XYZ"] = df["CV"].apply(xyz_group)
    df_result = df[["Наименование товара", "XYZ", "CV"]].copy()
    df_result.reset_index(drop=True, inplace=True)
    df_result.index = df_result.index + 1
    df_result.index.name = "№"
    return df_result

def check_minimum_months(df, required_cols):
    month_cols = [col for col in required_cols if col.startswith("Месяц")]
    filled_months = sum(df[month_cols].notnull().any())
    return filled_months >= 3, filled_months

# ---------- Функция для Excel с окраской ABC-XYZ ----------
def convert_df_to_abc_xyz_excel(df):
    wb = Workbook()
    ws = wb.active
    ws.title = "ABC_XYZ"

    headers = list(df.columns)
    ws.append(headers)

    # Заголовки
    for col in range(1, len(headers)+1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Цвета для ABC-XYZ
    abc_xyz_colors = {
        "AX": "00C000",  # зеленый
        "AY": "7CFC00",  # светло-зеленый
        "AZ": "FFFF00",  # желтый
        "BX": "7CFC00",  # светло-зеленый
        "BY": "FFFF00",  # желтый
        "BZ": "FFA500",  # оранжевый
        "CX": "FFFF00",  # желтый
        "CY": "FFA500",  # оранжевый
        "CZ": "FF0000",  # красный
    }

    # Автосортировка по значимости ABC-XYZ
    abc_xyz_order = ["AX","AY","AZ","BX","BY","BZ","CX","CY","CZ"]
    df["ABC-XYZ"] = pd.Categorical(df["ABC-XYZ"], categories=abc_xyz_order, ordered=True)
    df_sorted = df.sort_values("ABC-XYZ").reset_index(drop=True)  # сброс индекса!

    # Заполнение данных и окраска ABC-XYZ
    for r_idx, row in df_sorted.iterrows():
        ws.append(row.tolist())
        row_num = r_idx + 2  # учёт заголовка
        if "ABC-XYZ" in row and row["ABC-XYZ"] in abc_xyz_colors:
            col_idx = list(df_sorted.columns).index("ABC-XYZ") + 1
            ws.cell(row=row_num, column=col_idx).fill = PatternFill(start_color=abc_xyz_colors[row["ABC-XYZ"]], fill_type="solid")

    output = BytesIO()
    wb.save(output)
    return output.getvalue()

# ---------- Основная логика ----------
required_cols = ["Наименование товара"] + [f"Месяц {i}" for i in range(1, 13)]
result = None

if method == "Продажи для ABC и XYZ":
    uploaded_file = st.file_uploader("Загрузите Excel с продажами", type=["xlsx", "xls"], key="single")
    if uploaded_file:
        df = pd.read_excel(uploaded_file)
        st.subheader("Исходные данные")
        df_display = df.copy()
        df_display.insert(0, "№", range(1, len(df_display)+1))
        st.dataframe(df_display, width='stretch')
        if all(col in df.columns for col in required_cols):
            valid, filled_months = check_minimum_months(df, required_cols)
            if valid:
                abc_result = abc_analysis(df.copy())
                xyz_result = xyz_analysis(df.copy())
                result = pd.merge(abc_result, xyz_result, on="Наименование товара")
                result["ABC-XYZ"] = result["ABC"] + result["XYZ"]
                st.subheader("Результат ABC-XYZ анализа (по продажам)")
                result_display = result.copy()
                result_display.insert(0, "№", range(1, len(result_display)+1))
                st.dataframe(result_display, width='stretch')
            else:
                st.error(f"❌ Недостаточно данных: {filled_months} месяцев (минимум 3).")

elif method == "Продажи для ABC + Спрос для XYZ":
    sales_file = st.file_uploader("Загрузите Excel с продажами", type=["xlsx", "xls"], key="sales")
    demand_file = st.file_uploader("Загрузите Excel со спросом", type=["xlsx", "xls"], key="demand")
    if sales_file and demand_file:
        sales_df = pd.read_excel(sales_file)
        demand_df = pd.read_excel(demand_file)
        # Проверка колонок
        for df_name, df_check in [("продаж", sales_df), ("спроса", demand_df)]:
            if not all(col in df_check.columns for col in required_cols):
                st.error(f"❌ В файле {df_name} должны быть колонки 'Наименование товара' и 'Месяц 1 ... Месяц 12'")
                st.stop()
        valid_sales, filled_sales = check_minimum_months(sales_df, required_cols)
        valid_demand, filled_demand = check_minimum_months(demand_df, required_cols)
        if valid_sales and valid_demand:
            abc_result = abc_analysis(sales_df.copy())
            xyz_result = xyz_analysis(demand_df.copy())
            result = pd.merge(abc_result, xyz_result, on="Наименование товара")
            result["ABC-XYZ"] = result["ABC"] + result["XYZ"]
            st.subheader("Результат ABC-XYZ анализа (продажи + спрос)")
            result_display = result.copy()
            result_display.insert(0, "№", range(1, len(result_display)+1))
            st.dataframe(result_display, width='stretch')
        else:
            if not valid_sales:
                st.error(f"❌ В файле продаж недостаточно месяцев: {filled_sales} (минимум 3).")
            if not valid_demand:
                st.error(f"❌ В файле спроса недостаточно месяцев: {filled_demand} (минимум 3).")

# Кнопка скачивания
if result is not None:
    excel_bytes = convert_df_to_abc_xyz_excel(result)
    today_str = datetime.today().strftime("%Y-%m-%d")
    file_name = f"ABC_XYZ_result_{today_str}.xlsx"
    st.download_button(
        label="⬇ Скачать результат в Excel",
        data=excel_bytes,
        file_name=file_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
