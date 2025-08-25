# ========================================= Import des bibliothèques ==============================================
import os
import sys
import tempfile
import threading
import itertools

import tkinter as tk
import warnings
from tkinter import filedialog, ttk, messagebox, font, Menu, BooleanVar

import pandas as pd
import numpy as np
from PIL import Image, ImageTk
import openpyxl
from openpyxl import load_workbook
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

# =============================================== CONFIGURATIONS ==================================================
bdd = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))

# Ignorer uniquement les UserWarnings générés par openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# VERSION
version = "2025.10.01"

# Couleurs
color1 = '#012B65'
color2 = '#90CBFB'
color3 = '#FFC559'

# Polices
font_mini = ("Segoe UI", 9)
font_button = ("Segoe UI", 10, "bold")
font_style = ("Segoe UI", 15, "bold")
font_title = ("Segoe UI", 24, "bold")

# Entrées
ref_entry1 = date_entry1 = ref_entry2 = date_entry2 = ""
file1 = file2 = rotated_image = preset = None
use_keep_eight_digits = False
help_visible = False
headers_file1 = []
headers_file2 = []
ref_col_combo1 = ref_col_combo2 = date_col_combo1 = date_col_combo2 = None
selected_columns_file1 = []
selected_columns_file2 = []

# Définition du fichier de sauvegarde
config_file = os.path.join(os.path.dirname(sys.executable if getattr(sys, 'frozen', False) else __file__), "last_selected_files.txt")


# =============================================== Fonction Principale ===============================================
def merge_files():
    global ref_entry1, date_entry1, ref_entry2, date_entry2, checkbox_state1, checkbox_state2

    # Vérifier si les paramètres sont corrects
    if not check_the_parameters():
        print("Wrong Parameters.")
        return
    print("Right Parameters!")

    name1 = os.path.basename(file1)
    name2 = os.path.basename(file2)

    progress_dialog = show_progress_dialog()

    try:
        # Récupérer la ligne d'en-tête détectée pour chaque fichier
        header_row1 = detect_custom_header(file1, sheet_name=tab_selector1.get())
        header_row2 = detect_custom_header(file2, sheet_name=tab_selector2.get())

        # S'assurer que les colonnes fixes sont bien en début de liste et que l'ordre est respecté
        cols_file1 = [ref_entry1, date_entry1] + [col for col in selected_columns_file1 if
                                                  col not in [ref_entry1, date_entry1]]
        cols_file2 = [ref_entry2, date_entry2] + [col for col in selected_columns_file2 if
                                                  col not in [ref_entry2, date_entry2]]

        df_file1_orig = pd.read_excel(file1, sheet_name=tab_selector1.get(), header=header_row1)
        df_file2_orig = pd.read_excel(file2, sheet_name=tab_selector2.get(), header=header_row2)

        # Sélectionner uniquement les colonnes nécessaires après chargement
        df_file1_orig = df_file1_orig[cols_file1] if all(
            col in df_file1_orig.columns for col in cols_file1) else df_file1_orig
        df_file2_orig = df_file2_orig[cols_file2] if all(
            col in df_file2_orig.columns for col in cols_file2) else df_file2_orig

        print("\n=== Debug: df_file1_orig (Fichier brut 1) ===")
        print(df_file1_orig.iloc[:, :2])

        print("\n=== Debug: df_file2_orig (Fichier brut 2) ===")
        print(df_file2_orig.iloc[:, :2])

        print("\n=== Debug: Colonnes chargées pour df_file1_orig ===")
        print(df_file1_orig.columns.tolist())

        print("\n=== Debug: Colonnes chargées pour df_file2_orig ===")
        print(df_file2_orig.columns.tolist())

        print("\n=== Debug: Premières lignes du df_file1_orig ===")
        print(df_file1_orig.head())

        print("\n=== Debug: Premières lignes du df_file2_orig ===")
        print(df_file2_orig.head())

        validate_selected_columns(headers_file1, [ref_entry1, date_entry1] + selected_columns_file1, 1)
        validate_selected_columns(headers_file2, [ref_entry2, date_entry2] + selected_columns_file2, 2)
    except ValueError as e:
        print(e)
        progress_dialog.destroy()
        validate_selected_columns(headers_file1, [ref_entry1, date_entry1] + selected_columns_file1, 1)
        validate_selected_columns(headers_file2, [ref_entry2, date_entry2] + selected_columns_file2, 2)
        return

    # Création d'une copie indépendante pour éviter toute confusion
    df_file1 = df_file1_orig.copy()
    df_file2 = df_file2_orig.copy()

    # Duplication si les colonnes de référence et de comparaison sont identiques
    if ref_entry1 == date_entry1:
        df_file1['COMPARE'] = df_file1[ref_entry1]
    if ref_entry2 == date_entry2:
        df_file2['COMPARE'] = df_file2[ref_entry2]

    # Séparer les colonnes fixes et les colonnes supplémentaires
    fixed_columns = ['REFERENCE', 'COMPARE']
    additional_columns_1 = [col for col in selected_columns_file1 if col in df_file1.columns]
    additional_columns_2 = [col for col in selected_columns_file2 if col in df_file2.columns]

    # Renommer explicitement pour éviter les conflits
    df_file1.columns = fixed_columns + additional_columns_1
    df_file2.columns = fixed_columns + additional_columns_2

    # Transformer les valeurs 'REFERENCE' pour garder uniquement les huit chiffres si nécessaire
    df_file1['REFERENCE'] = keep_eight_digits(df_file1['REFERENCE'])
    df_file2['REFERENCE'] = keep_eight_digits(df_file2['REFERENCE'])

    # Marquer les doublons dans les deux fichiers
    df_file1['is_duplicate_1'] = df_file1.duplicated(subset=['REFERENCE'], keep=False)
    df_file2['is_duplicate_2'] = df_file2.duplicated(subset=['REFERENCE'], keep=False)

    # Supprimer les doublons en gardant le dernier
    df_file1 = df_file1.drop_duplicates(subset=['REFERENCE'], keep='last')
    df_file2 = df_file2.drop_duplicates(subset=['REFERENCE'], keep='last')

    # Conversion de 'COMPARE' en datetime si nécessaire
    df_file1 = apply_date_conversion(df_file1, ['COMPARE'])
    df_file2 = apply_date_conversion(df_file2, ['COMPARE'])

    # Fusionner les deux DataFrames selon les options de l'utilisateur
    if checkbox_state1.get() and checkbox_state2.get():
        df_merged = pd.merge(df_file1, df_file2, on='REFERENCE', suffixes=('_1', '_2'), how='outer')
    elif checkbox_state1.get() and not checkbox_state2.get():
        df_merged = pd.merge(df_file1, df_file2, on='REFERENCE', suffixes=('_1', '_2'), how='left')
    elif checkbox_state2.get() and not checkbox_state1.get():
        df_merged = pd.merge(df_file1, df_file2, on='REFERENCE', suffixes=('_1', '_2'), how='right')
    else:
        df_merged = pd.merge(df_file1, df_file2, on='REFERENCE', suffixes=('_1', '_2'), how='inner')

    # Ajouter une colonne pour indiquer si les valeurs sont identiques, différentes, ou manquantes
    df_merged['Result'] = np.where(
        (df_merged['REFERENCE'].isin(df_file1['REFERENCE']) & ~df_merged['REFERENCE'].isin(df_file2['REFERENCE'])),
        f'missing in {name2}',
        np.where(
            (~df_merged['REFERENCE'].isin(df_file1['REFERENCE']) & df_merged['REFERENCE'].isin(df_file2['REFERENCE'])),
            f'missing in {name1}',
            np.where(
                (df_merged['COMPARE_1'].isna() & df_merged['COMPARE_2'].isna()) | (
                            df_merged['COMPARE_1'] == df_merged['COMPARE_2']),
                'identical',
                'different'
            )
        )
    )

    df_merged['COMPARE_1'] = np.where((df_merged['Result'] == f'missing in {name1}'), 'X', df_merged['COMPARE_1'])
    df_merged['COMPARE_2'] = np.where((df_merged['Result'] == f'missing in {name2}'), 'X', df_merged['COMPARE_2'])

    # Calculer la différence de dates si nécessaire
    df_merged['COMPARE_1_datetime'] = pd.to_datetime(df_merged['COMPARE_1'], errors='coerce', format='%d.%m.%Y')
    df_merged['COMPARE_2_datetime'] = pd.to_datetime(df_merged['COMPARE_2'], errors='coerce', format='%d.%m.%Y')
    df_merged['Difference'] = (df_merged['COMPARE_2_datetime'] - df_merged['COMPARE_1_datetime']).dt.days

    # Créer une nouvelle colonne qui affiche "Yes" si au moins une des deux colonnes de duplication est True, sinon "No"
    reference_col_name = ref_entry1  # Utilise la colonne de référence comme base pour le nom
    df_merged[f'Duplicate {reference_col_name} ?'] = np.where(
        df_merged['is_duplicate_1'] | df_merged['is_duplicate_2'], 'Yes', 'No'
    )

    # Créer un DataFrame final à enregistrer, en excluant les colonnes `is_duplicate`
    df_output = df_merged[
        ['REFERENCE', 'COMPARE_1', 'COMPARE_2', 'Result', 'Difference', f'Duplicate {reference_col_name} ?']
    ].copy()

    # Renommer les colonnes principales
    df_output.rename(
        columns={
            'REFERENCE': ref_entry1,
            'COMPARE_1': f"{date_entry1} ({name1})",
            'COMPARE_2': f"{date_entry2} ({name2})"
        },
        inplace=True
    )

    # Supprimer les lignes où la colonne 'REFERENCE' contient des valeurs vides
    df_output.dropna(subset=[ref_entry1], inplace=True)

    # Fermer la boîte de dialogue de progression
    progress_dialog.destroy()

    # 🛠 Identifier la colonne de référence après renommage dans df_output
    reference_col_name = df_output.columns[0]  # La première colonne est toujours la référence

    # S'assurer que la colonne de référence est bien en string partout
    df_output[reference_col_name] = df_output[reference_col_name].astype(str)
    df_file1_orig[ref_entry1] = df_file1_orig[ref_entry1].astype(str)
    df_file2_orig[ref_entry2] = df_file2_orig[ref_entry2].astype(str)

    # Bloc sécurisé pour ajouter les colonnes supplémentaires alignées
    ref_col = df_output.columns[0]  # la colonne de référence, renommée "REFERENCE"
    df_file_glob = pd.DataFrame(index=df_output.index)  # base propre, même index que df_output

    # Nettoyage : suppression des doublons sur la colonne de référence (on garde la dernière)
    df_file1_dedup = df_file1_orig.drop_duplicates(subset=[ref_entry1], keep='last')
    df_file2_dedup = df_file2_orig.drop_duplicates(subset=[ref_entry2], keep='last')

    # Colonnes depuis file1
    for col in selected_columns_file1:
        if col in df_file1_dedup.columns:
            temp = df_output[[ref_col]].merge(
                df_file1_dedup[[ref_entry1, col]].rename(columns={ref_entry1: ref_col}),
                on=ref_col,
                how='left'
            )
            df_file_glob[f"{col} (File 1)"] = temp[col]

    # Colonnes depuis file2
    for col in selected_columns_file2:
        if col in df_file2_dedup.columns:
            temp = df_output[[ref_col]].merge(
                df_file2_dedup[[ref_entry2, col]].rename(columns={ref_entry2: ref_col}),
                on=ref_col,
                how='left'
            )
            df_file_glob[f"{col} (File 2)"] = temp[col]

    # 📌 Insertion d'une colonne de séparation
    df_separator = pd.DataFrame({"-----": [""] * max(len(df_output), len(df_file_glob))})

    # 📌 Concaténation du fichier final avec les colonnes sélectionnées
    df_final = pd.concat([df_output, df_separator, df_file_glob], axis=1)

    # Enregistrer le fichier final avec un graphique
    save_excel_with_chart(df_final)


def check_the_parameters():
    if file1 is None or file2 is None:
        print("Please select both Excel files.")
        messagebox.showinfo("Error", "Please select both Excel files.")
        return False

    if not all((ref_entry1, date_entry1, ref_entry2, date_entry2)):
        print("Please fill in all column names in the preset.")
        messagebox.showinfo("Error", "Please fill in all column names in the preset.")
        return False

    return True


def validate_selected_columns(headers, selected_columns, file_index):
    missing_columns = [col for col in selected_columns if col not in headers]
    if missing_columns:
        messagebox.showwarning("Invalid Excel file",
                               f"File {file_index}: Missing columns - {', '.join(missing_columns)}")
        raise ValueError(f"File {file_index}: Missing columns - {', '.join(missing_columns)}")


def get_active_sheet_name(filepath):
    workbook = load_workbook(filename=filepath, read_only=True, keep_links=False)
    return workbook.active.title


def read_excel_file(filepath, expected_columns, sheet_name=None):
    if sheet_name is None:
        sheet_name = get_active_sheet_name(filepath)

    # Utiliser find_valid_header pour détecter le header
    header_row = detect_custom_header(filepath)

    try:
        df = pd.read_excel(filepath, header=header_row, sheet_name=sheet_name)

        if df.empty:
            raise ValueError(f"The file '{os.path.basename(filepath)}' is empty after removing blank rows.")

        # Ignorer les lignes entièrement vides
        df.dropna(how='all', inplace=True)

        # Normaliser les colonnes
        normalized_columns = {str(col).strip().lower(): col for col in df.columns}
        missing_columns = [col for col in expected_columns if col.lower().strip() not in normalized_columns]

        if not missing_columns:
            print(f"Found expected columns at header line {header_row}.")
            return df
        else:
            raise ValueError(f"Missing columns in file '{os.path.basename(filepath)}': {', '.join(missing_columns)}.")

    except Exception as e:
        raise ValueError(f"Error processing file '{filepath}': {str(e)}")


def cleanup(df_file1, df_file2):
    global ref_entry1, date_entry1, ref_entry2, date_entry2
    # Nettoyage des noms de colonnes et des entrées de référence et de date
    ref_entry1 = selected_ref_col_file1.get()
    date_entry1 = selected_date_col_file1.get()
    ref_entry2 = selected_ref_col_file2.get()
    date_entry2 = selected_date_col_file2.get()
    df_file1.columns = [col.strip().lower() for col in df_file1.columns]
    df_file2.columns = [col.strip().lower() for col in df_file2.columns]
    print(df_file1.columns)


def rename_columns(df, original_name, new_name):
    if original_name in df.columns:
        df.rename(columns={original_name: new_name}, inplace=True)
    else:
        raise ValueError(f"Column {original_name} not found in the DataFrame")


def keep_eight_digits(series):
    series_as_str = series.astype(str)
    if not use_keep_eight_digits:
        return series_as_str

    extracted = series_as_str.str.extract('([1-9]\d{7})')[0]
    return series_as_str.where(extracted.isna(), extracted)


def save_excel_with_chart(df_output):
    sheet_name = "Result"
    save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
    if save_path:
        temp_file_name = tempfile.mktemp(suffix=".xlsx")
        format_excel(df_output, temp_file_name, sheet_name)

        workbook = openpyxl.load_workbook(temp_file_name)
        sheet = workbook[sheet_name]

        # Appeler la fonction pour ajouter les graphiques en barres
        add_bar_chart(sheet)

        workbook.save(save_path)
        print("\nFormatted Excel file with customized charts saved successfully.")

        # Supprimer le fichier temporaire
        try:
            os.remove(temp_file_name)
        except PermissionError as e:
            print(f"Erreur lors de la suppression du fichier temporaire: {e}")

        os.startfile(save_path)
        return save_path

    root.update()
    return None


def add_bar_chart(sheet):
    # Compter le nombre de lignes
    count_identical = sum(1 for cell in sheet['F'] if cell.value == "identical")
    count_different = sum(1 for cell in sheet['F'] if cell.value == "different")
    count_missing = sum(1 for cell in sheet['F'] if cell.value and 'missing' in cell.value.lower())
    count_duplicates = sum(1 for cell in sheet['H'] if cell.value == "Yes")

    # Ajouter les données directement sur la feuille de calcul
    sheet["A3"] = count_identical
    sheet["A4"] = count_different
    sheet["A5"] = count_missing
    sheet["A6"] = count_duplicates
    sheet["B3"] = "Identical"
    sheet["B4"] = "Different"
    sheet["B5"] = "Missing"
    sheet["B6"] = "Duplicates"

    # Créer un graphique en barres
    chart = BarChart()

    # Définir les données pour le graphique
    data = Reference(sheet, min_col=1, min_row=3, max_row=6)  # Colonnes A pour les valeurs
    categories = Reference(sheet, min_col=2, min_row=3, max_row=6)  # Colonnes B pour les catégories

    chart.add_data(data, titles_from_data=False)
    chart.set_categories(categories)

    # Ajouter un titre au graphique
    chart.title = "Comparison Overview"
    chart.y_axis.title = "Count"

    # Afficher les valeurs au-dessus des barres
    for serie in chart.series:
        serie.dLbls = DataLabelList()
        serie.dLbls.showVal = True
        serie.dLbls.showLegendKey = False
        serie.dLbls.showCatName = True
        serie.dLbls.showSerName = False

    # Enlever la grille du tableau
    chart.y_axis.majorGridlines = None
    chart.x_axis.majorGridlines = None

    # Définir la position du graphique en A2
    chart.anchor = 'A1'
    chart.width = 15  # Largeur du graphique (pouces)
    chart.height = 13  # Hauteur du graphique (pouces)

    # Ajouter le graphique à la feuille
    sheet.add_chart(chart)

    # Ajuster la largeur des colonnes
    sheet.column_dimensions['A'].width = 40
    sheet.column_dimensions['B'].width = 39

    # Enlever tout formatage de couleur des colonnes
    for row in sheet.iter_rows(min_col=1, max_col=2, min_row=1, max_row=sheet.max_row):
        for cell in row:
            cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            cell.font = Font(color="000000")  # Noir simple

    print("Graphique en barres ajouté en A2 et format des colonnes A et B ajusté.")


# ========================================== CLASSE SPECIALE =========================================================
class ToolTip:
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tip_window = None
        self.id = None
        self.x = self.y = 0
        widget.bind("<Enter>", self.enter)
        widget.bind("<Leave>", self.leave)
        widget.bind("<ButtonPress>", self.leave)  # Ajout pour masquer le tooltip lors d'un clic
        widget.bind("<ButtonRelease>", self.enter)  # Afficher le tooltip après avoir relâché le clic

    def enter(self, event=None):
        self.schedule()

    def leave(self, event=None):
        self.unschedule()
        self.hidetip()

    def schedule(self):
        self.unschedule()
        self.id = self.widget.after(300, self.showtip)

    def unschedule(self):
        id5 = self.id
        self.id = None
        if id5:
            self.widget.after_cancel(id5)

    def showtip(self, event=None):
        x, y, _cx, cy = self.widget.bbox("insert")
        x = x + self.widget.winfo_rootx() + 30
        y = y + cy + self.widget.winfo_rooty() + 30
        self.tip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry("+%d+%d" % (x, y))
        label = tk.Label(tw, text=self.text, justify=tk.LEFT,
                         background=color3, relief=tk.SOLID, borderwidth=1,
                         font=font_button)
        label.pack(ipadx=1)

    def hidetip(self):
        tw = self.tip_window
        self.tip_window = None
        if tw:
            tw.destroy()


# ======================================== Fonctions utilitaires =====================================================
def format_excel(df_output, excel_file, sheet_name):
    # Écrire le DataFrame dans le fichier Excel directement avec OpenPyXL pour n'ouvrir le fichier qu'une fois
    with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
        df_output.to_excel(writer, sheet_name=sheet_name, index=False, startcol=2)

    # Charger le workbook et la feuille pour les opérations suivantes
    workbook = openpyxl.load_workbook(excel_file)
    ws = workbook[sheet_name]  # On accède directement à la feuille

    # Styles de cellule
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="5B9BD5", end_color="5B9BD5", fill_type="solid")
    data_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    data_font = Font(color="000000")
    fill_identical = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    fill_different = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    fill_missing = PatternFill(start_color="A9A9A9", end_color="A9A9A9", fill_type="solid")
    fill_red_bright = PatternFill(start_color="FF6666", end_color="FF6666", fill_type="solid")
    red_font = Font(color="FF0000", bold=True)

    max_width = 27
    for column_cells in ws.columns:
        length = max(len(str(cell.value)) for cell in column_cells)
        adjusted_width = min(length, max_width)
        ws.column_dimensions[get_column_letter(column_cells[0].column)].width = (adjusted_width + 2) * 1.2
        ws.row_dimensions[1].height = 43

        for cell in column_cells:
            cell.fill = data_fill
            cell.font = data_font
            cell.alignment = Alignment(horizontal='center', vertical='center')

    result_col_idx = None
    duplicates_col_idx = 8  # A changer pcq ça marche pas
    for idx, cell in enumerate(ws[1], start=1):
        if cell.value == 'Result':
            result_col_idx = idx
        if 'Duplicate' in str(cell.value):  # Vérifie si "Duplicate" est dans le nom de la colonne
            duplicates_col_idx = idx

    if result_col_idx:
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            result_cell = row[result_col_idx - 1]
            if result_cell.value == 'identical':
                fill = fill_identical
            elif result_cell.value == 'different':
                fill = fill_different
            else:
                fill = fill_missing
            for cell in row:
                cell.fill = fill
                if cell.value == 'X':
                    cell.font = red_font

    if duplicates_col_idx:
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            duplicates_cell = row[duplicates_col_idx - 1]
            if duplicates_cell.value == 'Yes':
                duplicates_cell.fill = fill_red_bright  # Appliquer le remplissage rouge uniquement à la cellule "Yes"

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrapText=True)

    # Sauvegarder les modifications
    workbook.save(excel_file)


def apply_date_conversion(df, date_columns):
    date_formats = ["%d/%m/%Y", "%d.%m.%Y", "%Y.%m.%d", "%Y/%m/%d", "%d-%m-%Y", "%Y-%m-%d"]

    def convert_dates(value):
        if pd.isna(value) or value == '':
            return ''  # Garder la case vide si elle est vide
        for date_format in date_formats:
            try:
                return pd.to_datetime(value, format=date_format, errors='raise').strftime('%d.%m.%Y')
            except (ValueError, TypeError):
                pass
        return str(value).strip()  # Convertir en chaîne de caractères si la conversion échoue

    for col in date_columns:
        df[col] = df[col].apply(convert_dates)

    # Après la conversion, s'assurer que toutes les NaT soient remplacées par des chaînes vides
    df[date_columns] = df[date_columns].replace({pd.NaT: '', 'NaT': ''})
    return df


def add_date_difference_column(df_merge):
    df_temp = df_merge.copy()
    df_merge['COMPARE_1'] = pd.to_datetime(df_merge['COMPARE_1'], format="%d/%m/%Y", errors='coerce')
    df_merge['COMPARE_2'] = pd.to_datetime(df_merge['COMPARE_2'], format="%d/%m/%Y", errors='coerce')
    df_temp['Date_difference'] = pd.NaT
    mask = df_merge['COMPARE_1'].notna() & df_merge['COMPARE_2'].notna()
    df_temp.loc[mask, 'Date_difference'] = (df_merge.loc[mask, 'COMPARE_2'] - df_merge.loc[mask, 'COMPARE_1']).dt.days
    return df_temp


def on_enter1(event):
    if file1 is None:
        event.widget.config(bg=color1, fg=color2)  # Changer la couleur lors du hover


def on_enter2(event):
    if file2 is None:
        event.widget.config(bg=color1, fg=color2)  # Changer la couleur lors du hover


def on_enter3(event):
    if file1 is None or file2 is None:
        event.widget.config(bg=color1, fg=color2)  # Changer la couleur lors du hover


def on_leave1(event):
    if file1 is None:
        event.widget.config(bg=color2, fg=color1)  # Revenir à la couleur d'origine


def on_leave2(event):
    if file2 is None:
        event.widget.config(bg=color2, fg=color1)  # Revenir à la couleur d'origine


def on_leave3(event):
    if file1 is None or file2 is None:
        event.widget.config(bg=color2, fg=color1)  # Revenir à la couleur d'origine


def toggle_keep_eight_digits():
    """Active ou désactive le PO mode et sauvegarde l'état"""
    global use_keep_eight_digits
    use_keep_eight_digits = not use_keep_eight_digits
    update_toggle_button()
    save_selected_files()  # Sauvegarde l'état mis à jour


def update_toggle_button():
    if help_visible:
        if use_keep_eight_digits:
            btn_toggle_keep_eight_digits.config(text="PO mode :\nActive", bg=color2, fg=color1)
        else:
            btn_toggle_keep_eight_digits.config(text="PO mode :\nInactive", bg=color1, fg=color2)
    else:
        if use_keep_eight_digits:
            btn_toggle_keep_eight_digits.config(text="V", bg=color2, fg=color1)
        else:
            btn_toggle_keep_eight_digits.config(text="X", bg=color1, fg=color2)
        update_help_section()


def center_window(window, width, height):
    screen_width = window.winfo_screenwidth()
    screen_height = window.winfo_screenheight()
    x = (screen_width - width) // 2
    y = (screen_height - height) // 2
    window.geometry(f"{width}x{height}+{x}+{y}")


def update_image(image_label, image, angle, rotation, state):
    if not image_label.winfo_exists() or not state:
        return

    rotated_image2 = image.rotate(angle)  # Faire pivoter l'image
    rotated_image_tk = ImageTk.PhotoImage(rotated_image2)  # Convertir l'image en format Tkinter
    image_label.configure(image=rotated_image_tk)  # Mettre à jour l'image affichée dans le label
    image_label.image = rotated_image_tk  # Garder une référence à l'image pour éviter la suppression par le garbage collector
    root.after(20, update_image, image_label, image, angle - rotation, rotation,
               state)  # Appeler cette fonction après 200 millisecondes avec un angle augmenté


def generate_color_transition(start_hex, end_hex, steps):
    start_rgb = [int(start_hex[i1:i1 + 2], 16) for i1 in range(1, 6, 2)]
    end_rgb = [int(end_hex[i1:i1 + 2], 16) for i1 in range(1, 6, 2)]
    transition = [
        "#" + "".join(
            ["{:02x}".format(int(start_rgb[j] + ((end_rgb[j] - start_rgb[j]) * i1 / (steps - 1))))
             for j in range(3)]
        ) for i1 in range(steps)
    ]
    return transition


def change_color():
    new_color = next(colors_cycle)
    bg_label.config(bg=new_color)
    root.after(200, change_color)  # Planifier le changement de couleur


def merge_files_with_progress_dialog():
    # Démarrer un thread pour exécuter la fonction merge_files en arrière-plan
    merge_thread = threading.Thread(target=merge_files)
    merge_thread.start()


def update_button_state():
    global ref_entry1, date_entry1, ref_entry2, date_entry2

    # Vérifier si les deux fichiers sont sélectionnés
    if file1 and file2:
        btn_select_file1.config(bg=color1, fg=color2)
        btn_select_file2.config(bg=color1, fg=color2)

        # Si les deux fichiers sont sélectionnés, afficher le bouton "Set Comparisons"
        btn_preset.grid()
    else:
        # Si un des fichiers n'est pas encore sélectionné, cacher le bouton "Set Comparisons"
        btn_preset.grid_remove()

    # Vérifier si toutes les informations de comparaison sont remplies
    if file1 and file2 and ref_entry1 and date_entry1 and ref_entry2 and date_entry2:
        # Si toutes les valeurs de référence et de date sont remplies, afficher le bouton "Fusion"
        btn_merge_files.grid()
        btn_preset.config(bg=color2, fg=color1)
    else:
        # Si une des valeurs est manquante, cacher le bouton "Fusion"
        btn_merge_files.grid_remove()


def reset():
    global file1, file2, preset, use_keep_eight_digits
    file1 = file2 = preset = None
    use_keep_eight_digits = False  # Désactive PO mode

    # Vider le fichier de sauvegarde
    with open(config_file, "w", encoding="utf-8") as f:
        f.write("Vide\nVide\nOFF")  # Réinitialisation complète

    # Cacher les éléments graphiques
    if tab_frame1 is not None:
        tab_frame1.grid_remove()
    if tab_frame2 is not None:
        tab_frame2.grid_remove()

    file_label1.grid_remove()
    file_label2.grid_remove()

    btn_select_file1.config(bg=color2, fg=color1)
    btn_select_file2.config(bg=color2, fg=color1)
    update_button_state()
    update_help_section()
    update_toggle_button()  # Met à jour l'affichage du bouton PO mode


def help_step():
    global help_visible
    global use_keep_eight_digits

    if not help_visible:
        help_frame.grid_remove()

        if use_keep_eight_digits:
            btn_toggle_keep_eight_digits.config(text="PO mode :\nActive", bg=color2, fg=color1)
        else:
            btn_toggle_keep_eight_digits.config(text="PO mode :\nInactive", bg=color1, fg=color2)
    else:
        help_frame.grid(row=0, column=7, rowspan=7, sticky="nsew")

        if use_keep_eight_digits:
            btn_toggle_keep_eight_digits.config(text="V", bg=color2, fg=color1)
        else:
            btn_toggle_keep_eight_digits.config(text="X", bg=color1, fg=color2)
        update_help_section()

    help_visible = not help_visible


def save_selected_files():
    """Sauvegarde les fichiers sélectionnés et l'état du bouton PO mode dans un fichier TXT"""
    with open(config_file, "w", encoding="utf-8") as f:
        f.write(f"{file1 if file1 else 'Vide'}\n")
        f.write(f"{file2 if file2 else 'Vide'}\n")
        f.write(f"{'ON' if use_keep_eight_digits else 'OFF'}\n")  # Ajout de \n pour éviter le collage
        f.write(f"{checkbox_state1.get()}\n")
        f.write(f"{checkbox_state2.get()}\n")


def update_file_label(label, file_path, selector):
    """Met à jour l'affichage du fichier et recharge les onglets"""
    label.config(text=os.path.basename(file_path), bg=color2, fg=color1)
    label.grid()

    # Charger les onglets disponibles
    workbook = load_workbook(file_path, read_only=True)
    sheet_names = workbook.sheetnames
    active_sheet = workbook.active.title  # Onglet actif par défaut
    workbook.close()

    selector['values'] = sheet_names
    selector.set(active_sheet)  # Sélectionner l'onglet par défaut


def load_config():
    global file1, file2, use_keep_eight_digits, checkbox_state1, checkbox_state2

    # Créer le fichier s'il n'existe pas, avec les valeurs par défaut
    if not os.path.exists(config_file):
        with open(config_file, "w", encoding="utf-8") as f:
            f.write("Vide\nVide\nOFF\nTrue\nTrue\n")

    # Lire les lignes du fichier de configuration
    with open(config_file, "r", encoding="utf-8") as f:
        lines = f.readlines()

    # Récupérer les valeurs sauvegardées (ou valeurs par défaut si lignes manquantes)
    file1_saved = lines[0].strip() if len(lines) > 0 else ""
    file2_saved = lines[1].strip() if len(lines) > 1 else ""
    po_mode_saved = lines[2].strip() if len(lines) > 2 else "OFF"
    checkbox1_saved = lines[3].strip() if len(lines) > 3 else "True"
    checkbox2_saved = lines[4].strip() if len(lines) > 4 else "True"

    # Vérifier si les fichiers existent toujours
    file1 = file1_saved if os.path.exists(file1_saved) else None
    file2 = file2_saved if os.path.exists(file2_saved) else None

    # Appliquer l'état du PO mode
    use_keep_eight_digits = (po_mode_saved == "ON")
    update_toggle_button()  # Met à jour l'affichage du bouton

    # Charger l'état des checkboxes (cochées par défaut si non trouvé)
    checkbox_state1.set(checkbox1_saved == "True")
    checkbox_state2.set(checkbox2_saved == "True")

    # Si les fichiers existent encore, on met à jour l'affichage
    if file1:
        update_file_label(file_label1, file1, tab_selector1)
        tab_frame1.grid()
    if file2:
        update_file_label(file_label2, file2, tab_selector2)
        tab_frame2.grid()


# =========================================== Boutons de l'interface Graphique ======================================
def select_file1():
    global file1, headers_file1, ref_col_combo1, date_col_combo1, tab_selector1

    file1 = filedialog.askopenfilename(title="Select the 1st Excel file", filetypes=[("Excel Files", "*.xlsx; *.xlsm")])

    if file1:
        # Charger les onglets disponibles
        workbook = load_workbook(file1, read_only=True)
        sheet_names = workbook.sheetnames
        active_sheet = workbook.active.title  # Onglet actif par défaut
        workbook.close()

        # Afficher le nom du fichier
        file_label1.config(text=os.path.basename(file1), bg=color2, fg=color1)
        file_label1.grid()

        # Afficher la frame si elle est cachée
        tab_frame1.grid()

        # Mettre à jour les valeurs du combobox
        tab_selector1['values'] = sheet_names
        tab_selector1.set(active_sheet)  # Sélectionner l'onglet par défaut

        # Fonction pour charger les headers du bon onglet
        def load_headers_for_selected_tab1(event=None):
            global headers_file1, ref_entry1, date_entry1
            selected_sheet = tab_selector1.get()

            # Essayer de trouver et charger les headers du bon onglet
            try:
                header_row = detect_custom_header(file1, sheet_name=selected_sheet)
                df_file1 = pd.read_excel(file1, header=header_row, sheet_name=selected_sheet)
                headers_file1 = list(df_file1.columns)
                print(f"Headers for File 1 (Sheet: {selected_sheet}):", headers_file1)
                selected_columns_file1.clear()
            except Exception as e:
                print(f"Error loading headers for File 1 (Sheet: {selected_sheet}): {str(e)}")
                headers_file1 = []  # Vider la liste des headers si une erreur survient

            ref_entry1 = ""
            date_entry1 = ""
            update_button_state()

        # Charger les headers lors de la sélection initiale du fichier
        load_headers_for_selected_tab1()

        # Lier l'événement de changement d'onglet au combobox
        tab_selector1.bind("<<ComboboxSelected>>", load_headers_for_selected_tab1)

    update_button_state()
    update_help_section()
    save_selected_files()
    root.update()


def select_file2():
    global file2, headers_file2, ref_col_combo2, date_col_combo2, tab_selector2

    file2 = filedialog.askopenfilename(title="Select the 2nd Excel file", filetypes=[("Excel Files", "*.xlsx; *.xlsm")])

    if file2:
        # Charger les onglets disponibles
        workbook = load_workbook(file2, read_only=True)
        sheet_names = workbook.sheetnames
        active_sheet = workbook.active.title  # Onglet actif par défaut
        workbook.close()

        # Afficher le nom du fichier
        file_label2.config(text=os.path.basename(file2), bg=color2, fg=color1)
        file_label2.grid()

        # Afficher la frame si elle est cachée
        tab_frame2.grid()

        # Mettre à jour les valeurs du combobox
        tab_selector2['values'] = sheet_names
        tab_selector2.set(active_sheet)  # Sélectionner l'onglet par défaut

        # Fonction pour charger les headers du bon onglet
        def load_headers_for_selected_tab2(event=None):
            global headers_file2, ref_entry2, date_entry2
            selected_sheet = tab_selector2.get()

            # Essayer de trouver et charger les headers du bon onglet
            try:
                header_row = detect_custom_header(file2, sheet_name=selected_sheet)
                df_file2 = pd.read_excel(file2, header=header_row, sheet_name=selected_sheet)
                headers_file2 = list(df_file2.columns)
                print(f"Headers for File 2 (Sheet: {selected_sheet}):", headers_file2)
                selected_columns_file2.clear()
            except Exception as e:
                print(f"Error loading headers for File 2 (Sheet: {selected_sheet}): {str(e)}")
                headers_file2 = []  # Vider la liste des headers si une erreur survient

            ref_entry2 = ""
            date_entry2 = ""
            update_button_state()

        # Charger les headers lors de la sélection initiale du fichier
        load_headers_for_selected_tab2()

        # Lier l'événement de changement d'onglet au combobox
        tab_selector2.bind("<<ComboboxSelected>>", load_headers_for_selected_tab2)

    update_button_state()
    update_help_section()
    save_selected_files()
    root.update()


def detect_custom_header(filepath, sheet_name=None, max_scan_lines=20):
    if sheet_name is None:
        sheet_name = get_active_sheet_name(filepath)

    # Charger les premières lignes en texte brut
    raw_data = pd.read_excel(filepath, sheet_name=sheet_name, header=None, nrows=max_scan_lines, dtype=str)
    raw_data = raw_data.fillna("")  # Remplacer les NaN par des chaînes vides

    # Traiter chaque ligne pour compter les colonnes non vides
    non_empty_counts = raw_data.apply(lambda row: sum(bool(str(cell).strip()) for cell in row), axis=1)

    # Trouver l'index de la ligne avec le plus de colonnes non vides
    header_line = non_empty_counts.idxmax()
    max_non_empty = non_empty_counts.max()

    # Vérifier si au moins une colonne non vide est présente
    if max_non_empty == 0:
        raise ValueError(f"No valid header found in the first {max_scan_lines} lines of sheet '{sheet_name}'.")

    print(f"Valid header found at line {header_line + 1}.")
    return header_line


def simulate_file_selection(file_path, label, tab_selector, tab_frame, headers_list, is_file1=True):
    """Simule l'effet de la sélection d'un fichier Excel en chargeant ses données."""
    if not file_path or not os.path.exists(file_path):
        return

    # Charger les onglets disponibles
    workbook = load_workbook(file_path, read_only=True)
    sheet_names = workbook.sheetnames
    active_sheet = workbook.active.title  # Onglet actif par défaut
    workbook.close()

    # Mettre à jour l'affichage du fichier
    label.config(text=os.path.basename(file_path), bg=color2, fg=color1)
    label.grid()
    tab_frame.grid()
    tab_selector['values'] = sheet_names
    tab_selector.set(active_sheet)  # Sélectionner le premier onglet

    # Charger les headers
    try:
        header_row = detect_custom_header(file_path, sheet_name=active_sheet)
        df_file = pd.read_excel(file_path, header=header_row, sheet_name=active_sheet)
        headers_list.clear()
        headers_list.extend(df_file.columns.tolist())
        print(f"Headers for {'File 1' if is_file1 else 'File 2'} (Sheet: {active_sheet}):", headers_list)
        if is_file1:
            selected_columns_file1.clear()
        else:
            selected_columns_file2.clear()
    except Exception as e:
        print(f"Error loading headers for {'File 1' if is_file1 else 'File 2'}: {str(e)}")
        headers_list.clear()


def show_progress_dialog():
    progress_dialog = tk.Toplevel()
    progress_dialog.title("Processing")
    progress_dialog.configure(background=color2, highlightbackground=color3,
                              highlightthickness=3)  # Définir la couleur d'arrière-plan
    progress_dialog.resizable(False, False)  # Désactiver la possibilité de redimensionner
    # progress_dialog.overrideredirect(True)  # Supprimer la barre de titre
    progress_dialog.attributes("-topmost", True)  # Garder la fenêtre au premier plan
    center_window(progress_dialog, 800, 400)  # Centrer la fenêtre sur l'écran
    progress_label = tk.Label(progress_dialog, text="Please wait while processing...", bg=color2, fg=color1,
                              font=font_title)
    progress_label.pack(padx=20, pady=20)

    # Charger l'image
    path = os.path.join(bdd, 'engine.png')
    image = Image.open(path)
    image = image.resize((image.width // 3, image.height // 3))  # Redimensionner l'image
    image_tk = ImageTk.PhotoImage(image)

    # Créer un label pour afficher l'image
    image_label = tk.Label(progress_dialog, image=image_tk, bg=color2)
    image_label.pack()

    # Mettre à jour l'image affichée dans le label avec une rotation toutes les 500 millisecondes
    update_image(image_label, image, 90, 2, True)

    return progress_dialog


def open_preset_window():
    global ref_entry1, date_entry1, ref_entry2, date_entry2, ref_col_combo1, ref_col_combo2, date_col_combo1, date_col_combo2, checkbox_state1, checkbox_state2

    # Fonction pour effacer le contenu des zones de texte
    def clear_fields():
        for entry in entry_fields:
            entry.delete(0, tk.END)
        checkbox_state1.set(False)
        checkbox_state2.set(False)
        date_col_combo1.set('')
        date_col_combo2.set('')
        ref_col_combo1.set('')
        ref_col_combo2.set('')
        selected_columns_file1.clear()
        selected_columns_file2.clear()

        create_checkbox_menu_file1(frame_file1, headers_file1)
        create_checkbox_menu_file2(frame_file2, headers_file2)

    # Fonction pour sauvegarder les données dans un fichier texte
    def save_data():
        global ref_entry1, date_entry1, ref_entry2, date_entry2, checkbox_state1, checkbox_state2

        # Mise à jour des variables globales avec les valeurs actuelles des combobox et checkbox
        ref_entry1 = selected_ref_col_file1.get()
        date_entry1 = selected_date_col_file1.get()
        ref_entry2 = selected_ref_col_file2.get()
        date_entry2 = selected_date_col_file2.get()

        print("ref_entry1:", ref_entry1)
        print("date_entry1:", date_entry1)
        print("ref_entry2:", ref_entry2)
        print("date_entry2:", date_entry2)
        print("checkbox_state1:", checkbox_state1.get())
        print("checkbox_state2:", checkbox_state2.get())
        print("Additional Column 1:", selected_columns_file1)
        print("Additional Column 2:", selected_columns_file2)

        # Lire le fichier et garantir qu'il contient au moins 5 lignes
        if os.path.exists(config_file):
            with open(config_file, "r", encoding="utf-8") as f:
                lines = f.readlines()
        else:
            lines = []

        # Ajouter des lignes vides si le fichier est trop court
        while len(lines) < 5:
            lines.append("\n")

        # Mettre à jour les lignes 4 et 5 (checkbox_state1 et checkbox_state2)
        lines[3] = f"{checkbox_state1.get()}\n"
        lines[4] = f"{checkbox_state2.get()}\n"

        # Réécrire le fichier avec les nouvelles valeurs
        with open(config_file, "w", encoding="utf-8") as f:
            f.writelines(lines)

        # Fermer la fenêtre après la sauvegarde
        window.destroy()

        # Mettre à jour l'affichage des boutons
        update_button_state()

    # Créer une nouvelle fenêtre
    window = tk.Toplevel(root)
    window.configure(bg=color1, highlightbackground=color3, highlightthickness=2)  # Ajouter une bordure
    window.title("Button Details")
    window.title("Button Details")
    window.geometry("370x370")
    window.update_idletasks()
    window.update_idletasks()  # Assurer que toutes les tâches en attente sont effectuées

    # Centrer la fenêtre par rapport à la fenêtre principale root
    root_x = root.winfo_x()
    root_y = root.winfo_y()
    root_width = root.winfo_width()
    root_height = root.winfo_height()
    window_width = 370  # La largeur que tu as définie pour la fenêtre
    window_height = 370  # La hauteur que tu as définie pour la fenêtre
    x9 = root_x + (root_width - window_width) // 2
    y9 = root_y + (root_height - window_height) // 2
    window.geometry(f"{window_width}x{window_height}+{x9}+{y9}")  # Centrer la fenêtre dans la fenêtre root

    # Configurer le grid pour garantir que les boutons "Save" et "Clear" restent en bas
    window.grid_rowconfigure(8, weight=1)  # Laisse un espace vide pour pousser les boutons en bas
    window.grid_rowconfigure(9, weight=0)  # Pas de poids pour les lignes avec boutons
    window.grid_rowconfigure(10, weight=0)

    # Vérifier si les variables des colonnes de référence et de date sont vides et les initialiser à vide si nécessaire
    if not ref_entry1:
        selected_ref_col_file1.set('')
    if not date_entry1:
        selected_date_col_file1.set('')
    if not ref_entry2:
        selected_ref_col_file2.set('')
    if not date_entry2:
        selected_date_col_file2.set('')

    # Créer les widgets dans la fenêtre
    title_label = tk.Label(window, text="What to compare ?", font=font_button, bg=color1, fg='white')
    title_label.grid(row=0, column=0, columnspan=2, sticky="nsew", padx=10, pady=(10, 0))

    # Créer des cadres pour les fichiers,
    frame_file1 = tk.Frame(window, bg=color2, relief=tk.RAISED, bd=2)
    frame_file1.grid(row=2, column=0, rowspan=6, sticky="nsew", padx=10, pady=10)

    frame_file2 = tk.Frame(window, bg=color2, relief=tk.RAISED, bd=2)
    frame_file2.grid(row=2, column=1, rowspan=6, sticky="nsew", padx=10, pady=10)

    file_label = tk.Label(frame_file1, text="File 1 :", font=font_button, bg=color2)
    file_label.grid(row=2, column=0, sticky="nsew", padx=5, pady=10)

    file_label = tk.Label(frame_file2, text="File 2 :", font=font_button, bg=color2)
    file_label.grid(row=2, column=0, sticky="nsew", padx=5, pady=10)

    # Ajouter un séparateur au-dessus de "Reference column name"
    separator1 = ttk.Separator(frame_file1, orient='horizontal')
    separator1.grid(row=2, column=0, sticky="ew", padx=10, pady=(35, 0))

    separator2 = ttk.Separator(frame_file2, orient='horizontal')
    separator2.grid(row=2, column=0, sticky="ew", padx=10, pady=(35, 0))

    ref_col_label1 = tk.Label(frame_file1, text="Reference column name:", font=font_mini, bg=color2)
    ref_col_label1.grid(row=3, column=0, sticky="nsew", padx=5, pady=0)

    ref_col_label2 = tk.Label(frame_file2, text="Reference column name:", font=font_mini, bg=color2)
    ref_col_label2.grid(row=3, column=0, sticky="nsew", padx=5, pady=0)

    # Créer les widgets pour les colonnes de référence
    ref_col_combo1 = ttk.Combobox(frame_file1, textvariable=selected_ref_col_file1, values=headers_file1,
                                  font=font_mini, state="readonly")
    ref_col_combo1.grid(row=4, column=0, sticky="nsew", padx=10, pady=(2, 0))

    ref_col_combo2 = ttk.Combobox(frame_file2, textvariable=selected_ref_col_file2, values=headers_file2,
                                  font=font_mini, state="readonly")
    ref_col_combo2.grid(row=4, column=0, sticky="nsew", padx=10, pady=(2, 0))

    # Créer les cases à cocher pour la ligne 4
    checkbox1 = tk.Checkbutton(frame_file1, text="Show all references", variable=checkbox_state1, font=font_mini,
                               bg=color2)
    checkbox1.grid(row=5, column=0, sticky="nsew", padx=10, pady=(0, 10))

    checkbox2 = tk.Checkbutton(frame_file2, text="Show all references", variable=checkbox_state2, font=font_mini,
                               bg=color2)
    checkbox2.grid(row=5, column=0, sticky="nsew", padx=10, pady=(0, 10))

    # Ajouter un séparateur au-dessus de "Comparison column name"
    separator3 = ttk.Separator(frame_file1, orient='horizontal')
    separator3.grid(row=5, column=0, sticky="ew", padx=10, pady=(25, 0))

    separator4 = ttk.Separator(frame_file2, orient='horizontal')
    separator4.grid(row=5, column=0, sticky="ew", padx=10, pady=(25, 0))

    date_col_label1 = tk.Label(frame_file1, text="Comparison column name:", font=font_mini, bg=color2)
    date_col_label1.grid(row=6, column=0, sticky="nsew", padx=5, pady=0)

    date_col_label2 = tk.Label(frame_file2, text="Comparison column name:", font=font_mini, bg=color2)
    date_col_label2.grid(row=6, column=0, sticky="nsew", padx=5, pady=0)

    # Créer les widgets pour les colonnes de date
    date_col_combo1 = ttk.Combobox(frame_file1, textvariable=selected_date_col_file1, values=headers_file1,
                                   font=font_mini, state="readonly")
    date_col_combo1.grid(row=7, column=0, sticky="nsew", padx=10, pady=(4, 12))

    date_col_combo2 = ttk.Combobox(frame_file2, textvariable=selected_date_col_file2, values=headers_file2,
                                   font=font_mini, state="readonly")
    date_col_combo2.grid(row=7, column=0, sticky="nsew", padx=10, pady=(4, 12))

    # Ajouter un séparateur au-dessus de "Add columns"
    separator5 = ttk.Separator(frame_file1, orient='horizontal')
    separator5.grid(row=7, column=0, sticky="ew", padx=10, pady=(35, 0))

    separator6 = ttk.Separator(frame_file2, orient='horizontal')
    separator6.grid(row=7, column=0, sticky="ew", padx=10, pady=(35, 0))

    # Créer les listes contenant les widgets
    ref_col_entries = [ref_col_combo1, ref_col_combo2]
    date_col_entries = [date_col_combo2, date_col_combo2]

    # Créer une liste regroupant tous les champs d'entrée
    entry_fields = ref_col_entries + date_col_entries

    # Fonction pour créer un menu déroulant de checkboxes
    def create_checkbox_menu_file1(parent_frame, headers):
        checkbox_vars_file1 = []  # Crée une liste distincte pour file1

        for header in headers:
            var = BooleanVar(value=header in selected_columns_file1)  # sélectionne si déjà dans la liste
            checkbox_vars_file1.append(var)

        def update_button_appearance_file1():
            selected_file1 = [headers[i] for i, var in enumerate(checkbox_vars_file1) if var.get()]
            selected_columns_file1.clear()
            selected_columns_file1.extend(selected_file1)

            if selected_file1:
                menu_button_file1.config(text=f"Sélectionné ({len(selected_file1)})", bg="#b6f0a2")
            else:
                menu_button_file1.config(text="Add Columns", bg="SystemButtonFace")

        # Créer le menu et bouton pour file1
        menu_file1 = Menu(parent_frame, tearoff=0)
        for i, header in enumerate(headers):
            menu_file1.add_checkbutton(
                label=header,
                variable=checkbox_vars_file1[i],
                onvalue=True,
                offvalue=False,
                command=update_button_appearance_file1
            )

        def open_menu_file1(event):
            menu_file1.post(event.x_root, event.y_root)

        menu_button_file1 = tk.Menubutton(parent_frame, text="Add Columns", relief=tk.RAISED, cursor="hand2")
        menu_button_file1.bind("<Button-1>", open_menu_file1)
        menu_button_file1.grid(row=9, column=0, sticky="nsew", padx=30, pady=(12, 12))

        # Initialiser l'affichage en fonction de la sélection existante
        update_button_appearance_file1()

    def create_checkbox_menu_file2(parent_frame, headers):
        checkbox_vars_file2 = []  # Crée une liste distincte pour file2

        for header in headers:
            var = BooleanVar(value=header in selected_columns_file2)  # sélectionne si déjà dans la liste
            checkbox_vars_file2.append(var)

        def update_button_appearance_file2():
            selected_file2 = [headers[i] for i, var in enumerate(checkbox_vars_file2) if var.get()]
            selected_columns_file2.clear()
            selected_columns_file2.extend(selected_file2)

            if selected_file2:
                menu_button_file2.config(text=f"Sélectionné ({len(selected_file2)})", bg="#b6f0a2")
            else:
                menu_button_file2.config(text="Add Columns", bg="SystemButtonFace")

        # Créer le menu et bouton pour file2
        menu_file2 = Menu(parent_frame, tearoff=0)
        for i, header in enumerate(headers):
            menu_file2.add_checkbutton(
                label=header,
                variable=checkbox_vars_file2[i],
                onvalue=True,
                offvalue=False,
                command=update_button_appearance_file2
            )

        def open_menu_file2(event):
            menu_file2.post(event.x_root, event.y_root)

        menu_button_file2 = tk.Menubutton(parent_frame, text="Add Columns", relief=tk.RAISED, cursor="hand2")
        menu_button_file2.bind("<Button-1>", open_menu_file2)
        menu_button_file2.grid(row=9, column=0, sticky="nsew", padx=30, pady=(12, 12))

        # Initialiser l'affichage en fonction de la sélection existante
        update_button_appearance_file2()

    # Ajouter les menus déroulants de checkboxes pour chaque frame
    create_checkbox_menu_file1(frame_file1, headers_file1)
    create_checkbox_menu_file2(frame_file2, headers_file2)

    save_button = tk.Button(window, text="Save", bg="green", fg="white", font=font_button, command=save_data)
    save_button.grid(row=10, column=0, columnspan=2, sticky="we", padx=30, pady=0)

    # Créer les boutons "clear" et "save"
    clear_button = tk.Button(window, text="Clear", bg="red", fg="white", font=font_button, command=clear_fields)
    clear_button.grid(row=11, column=0, columnspan=2, sticky="we", padx=30, pady=(8, 20))

    # Rendre la fenêtre modale
    window.transient(root)
    window.grab_set()
    root.wait_window(window)


def update_help_section():
    for widget in help_frame.winfo_children():
        widget.destroy()

    # Ajouter un titre au-dessus des étapes
    title_label = tk.Label(help_frame, text="Step-by-Step Guide", bg=color2, fg=color1, font=("Segoe UI", 12, "bold"))
    title_label.pack(fill='x', padx=10, pady=12)

    # Modifier la police pour inclure le soulignement
    underline_font = font.Font(title_label, title_label.cget("font"))
    underline_font.configure(underline=True)
    title_label.configure(font=underline_font)

    steps = [
        ("Select File 1", lambda: select_file1(), file1 is None),
        ("Select File 2", lambda: select_file2(), file2 is None),
    ]

    previous_completed = True  # Initialement, on considère que la première étape est complétée

    for idx, (text, command, condition) in enumerate(steps):
        if previous_completed:
            if condition:
                buttons = tk.Button(help_frame, text=text, command=lambda cmd=command: [cmd(), update_help_section()],
                                    bg=color1, font=font_button, fg=color2, cursor="hand2")
                buttons.pack(fill='x', padx=10, pady=8)
                buttons.bind("<Enter>",
                             lambda event, bouttonio=buttons: bouttonio.config(bg=color2, fg=color1))  # Ajouter hover
                buttons.bind("<Leave>", lambda event, bouttonio2=buttons: bouttonio2.config(bg=color1,
                                                                                            fg=color2))  # Supprimer hover
                previous_completed = False  # Si une condition n'est pas remplie, les étapes suivantes ne seront pas affichées
            else:
                lbl = tk.Label(help_frame, text=text, bg=color2, fg=color1, font=font_button)
                lbl.pack(fill='x', padx=10, pady=8)
        else:
            break  # Si une étape n'est pas complétée, on arrête d'afficher les étapes suivantes

    # Ajouter l'auteur de l'application en bas
    footer_label = tk.Label(help_frame, text="Made by Raphaël CARABEUF", bg=color2, fg=color1, font=("Segoe UI", 7))
    footer_label.pack(side='bottom', fill='x', padx=10, pady=4)


# ================================================= Interface Graphique ============================================
root = tk.Tk()
root.title(f"Merge Excel Files - Version {version}")
root.geometry("1100x550")  # Augmentez la largeur pour inclure la section d'aide
root.configure(highlightbackground=color3, highlightthickness=2)  # Ajouter une bordure

# Définir l'icône de la fenêtre
icon_path = os.path.join(bdd, 'engine.ico')
root.iconbitmap(icon_path)

# Créer un style personnalisé pour l'OptionMenu
style = ttk.Style(root)
style.theme_use('clam')  # Vous pouvez changer de thème si vous le souhaitez
style.configure("TMenubutton", background=color1, foreground=color2, font=font_style, padding=5)
style.map('TMenubutton', background=[('active', color3)], foreground=[('active', color1)])

ref_entry1_var = tk.StringVar()
date_entry1_var = tk.StringVar()
ref_entry2_var = tk.StringVar()
date_entry2_var = tk.StringVar()
checkbox_state1 = tk.BooleanVar(value=True)
checkbox_state2 = tk.BooleanVar(value=True)

selected_ref_col_file1 = tk.StringVar()
selected_date_col_file1 = tk.StringVar()
selected_ref_col_file2 = tk.StringVar()
selected_date_col_file2 = tk.StringVar()

tab_selector1 = ttk.Combobox(root, values=[], state="readonly")
tab_selector2 = ttk.Combobox(root, values=[], state="readonly")

# Configuration de la grille
for i in range(6):
    root.grid_rowconfigure(i, weight=1)  # Toutes les lignes ont le même poids
    root.grid_columnconfigure(i, weight=1)  # Toutes les colonnes ont le même poids
    root.grid_rowconfigure(i, weight=1)

root.grid_rowconfigure(0, minsize=30, weight=0)
root.grid_columnconfigure(0, weight=0, minsize=50)  # Ajustez 'minsize' pour définir la largeur
root.grid_columnconfigure(6, weight=0, minsize=50)  # Ajustez 'minsize' pour définir la largeur
root.grid_columnconfigure(3, weight=0, minsize=80)  # Ajustez 'minsize' pour définir la largeur

# Création des widgets
bg_path = os.path.join(bdd, 'intro1.png')
bg_image = Image.open(bg_path)
bg_img = ImageTk.PhotoImage(bg_image)  # Conversion en format compatible Tkinter

# Créer une étiquette pour l'image de fond
bg_label = tk.Label(root, image=bg_img, bg=color1)
bg_label.image = bg_img  # Empêcher le garbage collection de l'image
bg_label.grid(row=0, column=0, rowspan=7, columnspan=7, sticky="nsew")  # Spanning sur toute la grille
bg_label.lower()

# Ajouter une étiquette pour afficher le nom du fichier sélectionné
file_label1 = tk.Label(root, text="", font=font_mini, bg=color1, fg=color2, padx=0, pady=0, wraplength=100)
file_label1.grid(row=3, column=1, padx=40, pady=20, sticky="nsew")
file_label1.grid_remove()  # Rendre le widget invisible au départ

file_label2 = tk.Label(root, text="", font=font_mini, bg=color1, fg=color2, padx=0, pady=2, wraplength=100)
file_label2.grid(row=3, column=5, padx=40, pady=20, sticky="nsew")
file_label2.grid_remove()  # Rendre le widget invisible au départ

# Créer un label et un combobox sur la même ligne (row=4)
tab_frame1 = tk.Frame(root, bg=color2)
tab_frame1.grid(row=4, column=1, padx=0, pady=0)
tab_label1 = tk.Label(tab_frame1, text="Tab / Onglet :", font=font_mini, bg=color2, fg=color1)
tab_label1.pack(side="left", padx=5, pady=2)
tab_selector1 = ttk.Combobox(tab_frame1, values=[], state="readonly")
tab_selector1.pack(side="left", padx=5, pady=2, ipady=2)
tab_frame1.grid_remove()

# Créer un label et un combobox sur la même ligne (row=4)
tab_frame2 = tk.Frame(root, bg=color2)
tab_frame2.grid(row=4, column=5, padx=0, pady=0)
tab_label2 = tk.Label(tab_frame2, text="Tab / Onglet :", font=font_mini, bg=color2, fg=color1)
tab_label2.pack(side="left", padx=5, pady=2)
tab_selector2 = ttk.Combobox(tab_frame2, values=[], state="readonly")
tab_selector2.pack(side="left", padx=5, pady=2, ipady=2)
tab_frame2.grid_remove()

# Bouton Reset
btn_reset = tk.Button(root, text="Reset", command=reset, bg=color1, font=font_button,
                      relief=tk.SOLID, bd=1, fg=color2, padx=0, pady=0, cursor="target")
btn_reset.grid(row=0, column=0, ipadx=0, ipady=0, sticky="nsew")

# Bouton Do Nothing (nouveau bouton en haut à droite)
btn_help = tk.Button(root, text="Guide", command=help_step, bg=color1, font=font_button,
                     relief=tk.SOLID, bd=1, fg=color2, padx=0, pady=0, cursor="target")
btn_help.grid(row=0, column=6, ipadx=0, ipady=0, sticky="nsew")

# Ajouter une étiquette pour expliquer ce que fait l'application
app_explanation = tk.Label(root, text="Select two Excel files",
                           font=font_style, bg=color1, fg=color2)
app_explanation.grid(row=0, column=1, columnspan=5, sticky="nsew")

# Bouton pour sélectionner le fichier 1
btn_select_file1 = tk.Button(root, text="Select 1st File", command=select_file1, bg=color2, font=font_style,
                             relief=tk.SOLID, bd=1, fg=color1, width=8, height=2, cursor="target", wraplength=100)
btn_select_file1.grid(row=2, column=1, padx=10, pady=(20, 0), sticky="nsew")
btn_select_file1.bind("<Enter>", lambda event: on_enter1(event))
btn_select_file1.bind("<Leave>", lambda event: on_leave1(event))

# Bouton pour sélectionner le fichier 2
btn_select_file2 = tk.Button(root, text="Select 2nd File", command=select_file2, bg=color2, font=font_style,
                             relief=tk.SOLID, bd=1, fg=color1, width=8, height=2, cursor="target", wraplength=100)
btn_select_file2.grid(row=2, column=5, padx=10, pady=(20, 0), sticky="nsew")
btn_select_file2.bind("<Enter>", lambda event: on_enter2(event))
btn_select_file2.bind("<Leave>", lambda event: on_leave2(event))

# Bouton pour lancer la fusion des données
btn_merge_files = tk.Button(root, text="Fusion", command=merge_files_with_progress_dialog, bg=color3, font=font_title,
                            relief=tk.SOLID, fg=color1, bd=1, width=8, height=1, cursor="target", wraplength=200)
btn_merge_files.grid(row=2, column=3, padx=50, pady=(20, 0), sticky="nsew")
btn_merge_files.grid_remove()  # Cacher le bouton au départ

# Ajouter le bouton dans l'interface graphique avec l'état initial correct
initial_text = "PO mode :\nActive" if use_keep_eight_digits else "PO mode :\nInactive"
initial_bg = color2 if use_keep_eight_digits else color1
initial_fg = color1 if use_keep_eight_digits else color2
btn_toggle_keep_eight_digits = tk.Button(root, text=initial_text, command=toggle_keep_eight_digits, bg=initial_bg,
                                         fg=initial_fg, font=font_button, relief=tk.SOLID, bd=1, width=1, height=1,
                                         cursor="tcross")
btn_toggle_keep_eight_digits.grid(row=0, column=1, padx=(10, 120), pady=0, sticky="nsew")
tooltip_text = "Turn on this button when your\nreference column is a 8 digits PO."
ToolTip(btn_toggle_keep_eight_digits, tooltip_text)

# Bouton pour lancer la fusion des données
btn_preset = tk.Button(root, text="Set Comparisons", command=open_preset_window, bg=color3, font=font_button,
                       relief=tk.SOLID, bd=1, fg=color1, width=10, height=2, cursor="hand2")
btn_preset.grid(row=4, column=2, columnspan=3, padx=20, pady=(20, 0), sticky="nsew")
btn_preset.grid_remove()  # Cacher le bouton au départ

help_frame = tk.Frame(root, bg=color2, bd=2, relief=tk.SOLID, width=100)  # Définir la largeur fixe
help_frame.grid(row=0, column=7, rowspan=6, sticky="nsew")

# Initialiser la section d'aide comme cachée
help_visible = False
help_frame.grid_remove()

# Changer les couleurs du fond
colors = []
colors += generate_color_transition(color1, color2, 128)  # De color1 à color2
colors += generate_color_transition(color2, color3, 128)  # De color2 à color3
colors += generate_color_transition(color3, color1, 128)  # De color3 à color1
colors_cycle = itertools.cycle(colors)
root.after(500, change_color)  # Change la couleur du fond

# Initialisation de la section d'aide
help_step()

# voilà
load_config()

# Vérifier si les fichiers existent et mettre à jour l'interface
if file1:
    simulate_file_selection(file1, file_label1, tab_selector1, tab_frame1, headers_file1, is_file1=True)
if file2:
    simulate_file_selection(file2, file_label2, tab_selector2, tab_frame2, headers_file2, is_file1=False)


# Mettre à jour les états des boutons et options de comparaison
update_button_state()

# Fin
center_window(root, 1000, 500)  # Redimensionne la fenêtre
root.mainloop()  # démarrage de la boucle principale
