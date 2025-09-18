import pandas as pd
from openpyxl import load_workbook
import matplotlib.pyplot as plt
import os

# crear carpeta para grupo
group_name = "ondas"
if not os.path.exists(group_name):
    os.makedirs(group_name)

# borrar espacios en blanco e hipervínculos
wb = load_workbook(group_name + '.xlsx')
for ws in wb.worksheets:
    for row in reversed(list(ws.iter_rows())):
        if all(cell.value in (None, '') for cell in row):
            ws.delete_rows(row[0].row)

for sheet in wb.worksheets:
    for row in sheet.iter_rows():
        for cell in row:
            if cell.hyperlink:
                cell.hyperlink = None

os.chdir(group_name)
folders = ["plots_cat", "plots_pie", "plots_por_año", "plots_stacked"]
for folder in folders:
    if not os.path.exists(folder):
        os.makedirs(folder)

wb.save("file_cleaned.xlsx")
wb = load_workbook('file_cleaned.xlsx')

for sheet in wb.worksheets:
    for row in sheet.iter_rows():
        for cell in row:
            next_row_coord = cell.coordinate[0] + str(int(cell.coordinate[1:]) + 1)
            if cell.value == "Detalle existencia/calidad" and sheet[next_row_coord].value is None:
                sheet.cell(row=cell.row + 1, column=cell.column).value = "Ver detalle"
wb.save("file_cleaned.xlsx")


wb = load_workbook("file_cleaned.xlsx")


# encuentra donde empiezan tablas
def find_start_tables(j):
    ws = wb[wb.sheetnames[j]]
    indexes_st = []
    for i, row in enumerate(ws.rows):  # Al usar enumerate empieza en 0
        for cell in row:
            if cell.value == "Detalle existencia/calidad":
                indexes_st.append(i)
    return indexes_st


def find_end_tables(j):
    ws = wb[wb.sheetnames[j]]
    indexes_end = []
    for i, row in enumerate(ws.rows):  # Al usar enumerate empieza en 0
        for cell in row:
            next_row_coord = cell.coordinate[0] + str(int(cell.coordinate[1:]) + 1)
            if cell.value == "Ver detalle" and ws[next_row_coord].value is None:
                indexes_end.append(i)
    return indexes_end


# crea dataframe de cada tabla y saca el nombre de cada tabla
dfs_by_sheet = []
dfs_by_sheet_names = []
for j in range(len(wb.sheetnames)):
    start_ind = find_start_tables(j)
    end_ind = find_end_tables(j)
    df_all = pd.read_excel('file_cleaned.xlsx', sheet_name=j, header=None)
    dfs = []
    dfs_names = []
    for i in range(len(start_ind)):
        # - 1, -7
        df = df_all.loc[start_ind[i]: end_ind[i]]
        df.columns = df.iloc[0]
        df = df.iloc[1:].reset_index(drop=True)
        dfs_names.append(df_all.iloc[start_ind[i] - 3, 0])
        dfs.append(df)

    dfs_by_sheet.append(dfs)
    dfs_by_sheet_names.append(dfs_names)

# elimina columnas vacias
for i in range(len(dfs_by_sheet)):
    for j in range(len(dfs_by_sheet[i])):
        dfs_by_sheet[i][j] = dfs_by_sheet[i][j].loc[:, dfs_by_sheet[i][j].columns.notna()]

# crea columna de año
for i in range(len(dfs_by_sheet)):
    for j in range(len(dfs_by_sheet[i])):
        df = dfs_by_sheet[i][j]
        for col in df.columns:
            parsed = pd.to_datetime(df[col], format='%d/%m/%y', errors='coerce')
            if parsed.notna().all():
                df[col] = pd.to_datetime(df[col], format='%d/%m/%y')
                df['Year'] = df[col].dt.year
                break
        for col in df.columns:
            series = pd.to_numeric(df[col], errors='coerce')
            if series.notna().all() and series.between(1900, 2100).all():
                df.rename(columns={col: 'Year'}, inplace=True)
                break

#print(dfs_by_sheet_names[0][1])

# frecuencia de cada categoría por año
for i, dfs in enumerate(dfs_by_sheet):
    for j, df in enumerate(dfs):
        df = df.drop_duplicates()
        if 'Year' in df.columns:
            year_counts = df['Year'].value_counts().sort_index()
            year_counts_filtered = year_counts[(year_counts.index >= 2014) & (year_counts.index <= 2023)]
            full_year_range = range(2014, 2024)
            year_counts_filtered = year_counts_filtered.reindex(full_year_range, fill_value=0)

            year_counts_filtered.plot(kind='bar')
            plt.title(dfs_by_sheet_names[i][j] + " por año")
            plt.ylabel('Número')
            plt.xlabel('Año')
            #plt.ylim(0, 35)  # se puede cambiar si no se quiere tan pequeño el eje y
            plt.savefig('plots_por_año/' + dfs_by_sheet_names[i][j] + ".png")
            plt.clf()

# frecuencia de cada categoría por año
for i, dfs in enumerate(dfs_by_sheet):
    for j, df in enumerate(dfs):
        df = df.drop_duplicates()
        if 'Categoría' in df.columns and 'Year' in df.columns:
            df = df[(df['Year'] >= 2014) & (df['Year'] <= 2023)]
            cate_count = df['Categoría'].value_counts().sort_values(ascending=False)
            cate_count.plot(kind='barh')
            plt.title("Categorías de " + dfs_by_sheet_names[i][j])
            plt.xlabel('Número')
            plt.ylabel('Categoría')
            plt.savefig('plots_cat/Categorías por ' + dfs_by_sheet_names[i][j] + ".png", bbox_inches='tight')
            plt.clf()

# frecuencia de cada categoría por año en pie
for i, dfs in enumerate(dfs_by_sheet):
    for j, df in enumerate(dfs):
        df = df.drop_duplicates()
        if 'Categoría' in df.columns and 'Year' in df.columns:
            df = df[(df['Year'] >= 2014) & (df['Year'] <= 2023)]
            cate_count = df['Categoría'].value_counts().sort_values(ascending=False)
            cate_count.name = None
            cate_count.plot(kind='pie')
            plt.title("Categorías de " + dfs_by_sheet_names[i][j])
            plt.savefig('plots_pie/Categorías por ' + dfs_by_sheet_names[i][j] + ".png", bbox_inches='tight')
            plt.clf()

# barra stacked
for i, dfs in enumerate(dfs_by_sheet):
    for j, df in enumerate(dfs):
        df = df.drop_duplicates()
        if 'Categoría' in df.columns and 'Year' in df.columns:
            df_filtered = df[(df['Year'] >= 2014) & (df['Year'] <= 2023)]
            grouped = df_filtered.groupby(['Year', 'Categoría']).size().unstack(fill_value=0)
            years_range = range(2014, 2025)
            grouped = grouped.reindex(years_range, fill_value=0)
            grouped.plot(kind='bar', stacked=True, figsize=(12, 7))

            plt.title("Número de " + dfs_by_sheet_names[i][j] + " por categoría (2014–2024)")
            plt.xlabel("Año")
            plt.ylabel("Número de elementos")
            plt.xticks(rotation=0)
            plt.legend(title="Categoría", bbox_to_anchor=(1.05, 1), loc='upper left')
            plt.tight_layout()
            plt.savefig('plots_stacked/Número de ' + dfs_by_sheet_names[i][j] + ' por categoría.png', bbox_inches='tight')
            plt.clf()
