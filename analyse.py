from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
from openpyxl.utils import get_column_letter
import pandas as pd
import sqlite3
import os
assert os.path.exists("modele_source.xlsx"), "❌ الملف غير موجود، تأكد من المسار!"

# Fonction sécurisée pour obtenir les données du DataFrame
def safe_get(df, row, col):
    try:
        if row < df.shape[0] and col < df.shape[1]:
            return df.iloc[row, col]
        else:
            print(f"⚠️ خارج الحدود: ({row}, {col}) غير موجود في DataFrame بأبعاد {df.shape}")
            return "N/A"
    except Exception as e:
        print(f"⚠️ خطأ غير متوقع عند الوصول إلى الخلية ({row}, {col}): {e}")
        return "N/A"


print("✅ قراءة s1000 مع skiprows")
df_source = pd.read_excel("modele_source.xlsx", sheet_name="s1000", skiprows=6)
print(df_source.head())

print("✅ قراءة S2000 E مع skiprows")
df_srco = pd.read_excel("modele_source.xlsx", sheet_name="S2000 E", skiprows=6)
print(df_srco.head())

print("✅ قراءة S3000 مع skiprows")
df_SRCR = pd.read_excel("modele_source.xlsx", sheet_name="S3000", skiprows=6)
print(df_SRCR.head())
 
 
def create_excel_file_with_new_titles(filename="static/resulttt.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "source"
 
    # ضع هنا أي محتوى تريد إضافته للورقة
    ws['A1'] = "Titre 1"
    ws['B1'] = "Titre 2"
 
 
    wb.save(filename)
    ws["A93"] = "مخاطر القرض المرجحة"
    ws["C93"] = 10000000
    ws["D93"] = 1000000
    ws["E93"] = 2000000
    ws["F93"] = 7000000
    ws["A94"] = "المخاطر العملياتية المرجحة"
    ws["C94"] = 7000000
    ws["D94"] = 1000000
    ws["E94"] = 2000000
    ws["F94"] = 4000000
    ws["A98"] = " مخاطر السوق المرجحة"
    ws["C98"] = 9000000
    ws["D98"] = 6000000
    ws["E98"] = 2000000
    ws["F98"] = 1000000


    SS= (ws["D86"].value or 0) - (ws["C86"].value or 1)
    ws["C95"] = SS / (ws["C86"].value or 1)
    ws["C96"] = (ws["C86"].value or 0) - (ws["D86"].value or 1)
    ws["C97"] = (ws["C85"].value or 0) - (ws["D85"].value or 1)
    ws["D92"] = (ws["D90"].value or 0) - (ws["D91"].value or 1)
    ws["E92"] = (ws["E90"].value or 0) - (ws["E91"].value or 1)
    ws["F92"] = (ws["F90"].value or 0) - (ws["F91"].value or 1)
    ws["D91"] = (ws["D84"].value or 0) * 2.5
    ws["E91"] = (ws["E84"].value or 0) * 2.5
    ws["F91"] = (ws["F84"].value or 0) * 2.5
    ws["D90"] = (ws["D79"].value or 0) - (ws["D89"].value or 1)
    ws["E90"] = (ws["E79"].value or 0) - (ws["E89"].value or 1)
    ws["F90"] = (ws["F79"].value or 0) - (ws["F89"].value or 1)
    ws["D89"] = (ws["D84"].value or 0) * 7
    ws["E89"] = (ws["E84"].value or 0) * 7
    ws["F89"] = (ws["F84"].value or 0) * 7
    ws["D88"] = (ws["D80"].value or 0) - (ws["D87"].value or 1)
    ws["E88"] = (ws["E80"].value or 0) - (ws["E87"].value or 1)
    ws["F88"] = (ws["F80"].value or 0) - (ws["F87"].value or 1)
    ws["D87"] = (ws["D84"].value or 0) * 9.5
    ws["E87"] = (ws["E84"].value or 0) * 9.5
    ws["F87"] = (ws["F84"].value or 0) * 9.5
    value_D80 = ws["D80"].value or 0
    value_D84 = ws["D84"].value or 0
    value_E80 = ws["E80"].value or 0
    value_E84 = ws["E84"].value or 0
    value_F80 = ws["F80"].value or 0
    value_F84 = ws["F84"].value or 0
 
# Division sécurisée pour D86 (D80 / D84)
    if value_D84 != 0:
     ws["D86"] = value_D80 / value_D84
    else:
     ws["D86"] = 0  # Valeur par défaut si division par zéro
 
# Division sécurisée pour E86 (E80 / E84)
    if value_E84 != 0:
     ws["E86"] = value_E80 / value_E84
    else:
     ws["E86"] = 0  # Valeur par défaut si division par zéro
 
# Division sécurisée pour F86 (F80 / F84)
    if value_F84 != 0:
     ws["F86"] = value_F80 / value_F84
    else:
     ws["F86"] = 0  # Valeur par défaut si division par zéro
     ws["D85"] = (ws["D79"].value or 0) / (ws["D84"].value or 1)
     ws["E85"] = (ws["E79"].value or 0) / (ws["E84"].value or 1)
     ws["F85"] = (ws["F79"].value or 0) / (ws["F84"].value or 1)
     ws["D84"] = ws["D67"].value
     ws["E84"] = ws["E67"].value
     ws["F84"] = ws["F67"].value
     ws["D82"] = ws["D56"].value
     ws["E82"] = ws["E56"].value
     ws["F82"] = ws["F56"].value
     ws["D81"] = (ws["D9"].value or 0) + (ws["D11"].value or 0)
     ws["E81"] = (ws["E9"].value or 0) + (ws["E11"].value or 0)
     ws["F81"] = (ws["F9"].value or 0) + (ws["F11"].value or 0)
     ws["D80"] = ws["D9"].value
     ws["E80"] = ws["E9"].value
     ws["F80"] = ws["F9"].value
     ws["D67"] = (ws["D66"].value or 0) * 12.5
     ws["E67"] = (ws["E66"].value or 0) * 12.5
     ws["F67"] = (ws["F66"].value or 0) * 12.5
     ws["D66"] = (ws["D65"].value or 0) * 0.15
     ws["E66"] = (ws["E65"].value or 0) * 0.15
     ws["F66"] = (ws["F65"].value or 0) * 0.15
     ws["D65"] = ((ws[f"D62"].value or 0) + (ws[f"D63"].value or 0) + (ws[f"D64"].value or 0)) / 3
     ws["E65"] = ((ws[f"E62"].value or 0) + (ws[f"E63"].value or 0) + (ws[f"E64"].value or 0)) / 3
     ws["F65"] = ((ws[f"F62"].value or 0) + (ws[f"F63"].value or 0) + (ws[f"F64"].value or 0)) / 3
     ws["D64"] = ws["C64"].value
     ws["E64"] = ws["C64"].value
     ws["F64"] = ws["C64"].value
    ws["D63"] = ws["C63"].value
    ws["E63"] = ws["C63"].value
    ws["F63"] = ws["C63"].value
    ws["D62"] = ws["C62"].value
    ws["E62"] = ws["C62"].value
    ws["F62"] = ws["C62"].value
    ws["D58"] = (ws[f"D54"].value or 0) + (ws[f"D55"].value or 0) + (ws[f"D56"].value or 0) + (ws[f"D57"].value or 0)
    ws["E58"] = (ws[f"E54"].value or 0) + (ws[f"E55"].value or 0) + (ws[f"E56"].value or 0) + (ws[f"E57"].value or 0)
 
    ws["F58"] = (ws[f"F54"].value or 0) + (ws[f"F55"].value or 0) + (ws[f"F56"].value or 0) + (ws[f"F57"].value or 0)
 
# Sauvegarder le fichier modifié
# Afficher toutes les valeurs de la colonne K (index 10 car on commence 
    ws["D56"] = ws["D50"].value
    ws["E56"] = ws["E50"].value
    ws["F56"] = ws["F50"].value
    ws["D55"] = ws["D48"].value
    ws["E55"] = ws["E48"].value
    ws["F55"] = ws["F48"].value
    ws["D54"] = ws["D20"].value
    ws["E54"] = ws["E20"].value
    ws["F54"] = ws["F20"].value
 
    ws["D52"] = ws["C52"].value
    ws["E52"] = ws["C52"].value
    ws["F52"] = ws["C52"].value
    ws["D50"] = ws["C50"].value
    ws["E50"] = ws["C50"].value
    ws["F50"] = ws["C50"].value
    ws["D48"] = sum((ws["D22"].value or 0,
                 ws["D27"].value or 0,
                 ws["D33"].value or 0,
                 ws["D38"].value or 0,
                 ws["D44"].value or 0))
 
    ws["E48"] = sum((ws["E22"].value or 0,
                 ws["E27"].value or 0,
                 ws["E33"].value or 0,
                 ws["E38"].value or 0,
                 ws["E44"].value or 0))
 
    ws["F48"] = sum((ws["F22"].value or 0,
                 ws["F27"].value or 0,
                 ws["F33"].value or 0,
                 ws["F38"].value or 0,
                 ws["F44"].value or 0))
    ws["D47"] = (ws["D44"].value or 0) - (ws["D45"].value or 0) - (ws["D42"].value or 0)
 
# Calcul pour la colonne E
    ws["E47"] = (ws["E44"].value or 0) - (ws["E45"].value or 0) - (ws["E42"].value or 0)
 
# Calcul pour la colonne F
    ws["F47"] = (ws["F44"].value or 0) - (ws["F45"].value or 0) - (ws["F42"].value or 0)
 
    ws["D42"] = ws["C42"].value
    ws["E42"] = ws["C42"].value
    ws["F42"] = ws["C42"].value
    base_value = ws["C46"].value or 0
 
# Calculs avec 20% (0.2) et stockage
    ws["D46"] = base_value + (ws["D5"].value or 0) * 0.2
    ws["E46"] = base_value + (ws["E5"].value or 0) * 0.2
    ws["F46"] = base_value + (ws["F5"].value or 0) * 0.2
 
    ws["D45"] = (ws["C44"].value or 0) + (ws["D5"].value or 0)
    ws["E45"] = (ws["C44"].value or 0) + (ws["E5"].value or 0)
    ws["F45"] = (ws["C44"].value or 0) + (ws["F5"].value or 0)
 
    ws["D44"] = (ws["D47"].value or 0) * 1.5
    ws["E44"] = (ws["E47"].value or 0) * 1.5
    ws["F44"] = (ws["F47"].value or 0) * 1.5
    ws["D43"] = (ws["D38"].value or 0) - (ws["D39"].value or 0) - (ws["D40"].value or 0)
 
# Calculs pour la colonne E
    ws["E43"] = (ws["E38"].value or 0) - (ws["E39"].value or 0) - (ws["E40"].value or 0)
 
# Calculs pour la colonne F
    ws["F43"] = (ws["F38"].value or 0) - (ws["F39"].value or 0) - (ws["F40"].value or 0)
 
# Enregistrer les modifications
    ws["D41"] = ws["C41"].value
    ws["E41"] = ws["C41"].value
    ws["F41"] = ws["C41"].value
    ws["D40"] = ws["C40"].value
    ws["E40"] = ws["C40"].value
    ws["F40"] = ws["C40"].value
    ws["D39"] = ws["C39"].value
    ws["E39"] = ws["C39"].value
    ws["F39"] = ws["C39"].value
    ws["D38"] = (ws["D43"].value or 0) * 1
    ws["E38"] = (ws["E43"].value or 0) * 1
    ws["F38"] = (ws["F43"].value or 0) * 1
 
    result_dd = (ws["D34"].value or 0) - (ws["D35"].value or 0) - (ws["D36"].value or 0)
    ws["D37"] = result_dd
 
# Calculs pour la colonne E et stockage dans E37
    result_ee = (ws["E34"].value or 0) - (ws["E35"].value or 0) - (ws["E36"].value or 0)
    ws["E37"] = result_ee
 
# Calculs pour la colonne F et stockage dans F37
    result_ff = (ws["F34"].value or 0) - (ws["F35"].value or 0) - (ws["F36"].value or 0)
    ws["F37"] = result_ff
 
    ws["D36"] = ws["C36"].value
    ws["E36"] = ws["C36"].value
    ws["F36"] = ws["C36"].value
    ws["D35"] = ws["C35"].value
    ws["E35"] = ws["C35"].value
    ws["F35"] = ws["C35"].value
    ws["D34"] = ws["C34"].value
    ws["E34"] = ws["C34"].value
    ws["F34"] = ws["C34"].value
    ws["D33"] = (ws["D37"].value or 0) * 0.5
    ws["E33"] = (ws["E37"].value or 0) * 0.5
    ws["F33"] = (ws["F37"].value or 0) * 0.5
 
    result_d = (ws["D28"].value or 0) - (ws["D29"].value or 0) - (ws["D30"].value or 0)
    ws["D31"] =  result_d * 100
 
 
# Calcul pour la colonne E et stockage dans E31
    result_e = (ws["E28"].value or 0) - (ws["E29"].value or 0) - (ws["E30"].value or 0)
    ws["E31"] = result_e * 100 
 
 
# Calcul pour la colonne F et stockage dans F31
    result_f = (ws["F28"].value or 0) - (ws["F29"].value or 0) - (ws["F30"].value or 0)
    ws["F31"] = result_f * 100 
 
 
    ws["D29"] = ws["C29"].value
    ws["E29"] = ws["C29"].value
    ws["F29"] = ws["C29"].value
    ws["D28"] = ws["C28"].value
    ws["E28"] = ws["C28"].value
    ws["F28"] = ws["C28"].value
    ws["D27"] = (ws["D31"].value or 0) * 100
    ws["E27"] = (ws["E31"].value or 0) * 100
    ws["F27"] = (ws["F31"].value or 0) * 100   
 
    ws["D23"] = ws["C23"].value
    ws["E23"] = ws["C23"].value
    ws["F23"] = ws["C23"].value
    # Assurer que les valeurs des cellules sont des nombres
    ws["D26"] = (ws["D23"].value if isinstance(ws["D23"].value, (int, float)) else 0) - \
            (ws["D24"].value if isinstance(ws["D24"].value, (int, float)) else 0) - \
            (ws["D25"].value if isinstance(ws["D25"].value, (int, float)) else 0)
 
    ws["E26"] = (ws["E23"].value if isinstance(ws["E23"].value, (int, float)) else 0) - \
            (ws["E24"].value if isinstance(ws["E24"].value, (int, float)) else 0) - \
            (ws["E25"].value if isinstance(ws["E25"].value, (int, float)) else 0)
 
    ws["F26"] = (ws["F23"].value if isinstance(ws["F23"].value, (int, float)) else 0) - \
            (ws["F24"].value if isinstance(ws["F24"].value, (int, float)) else 0) - \
            (ws["F25"].value if isinstance(ws["F25"].value, (int, float)) else 0)
 
 
 
    ws["D25"] = ws["C25"].value
    ws["E25"] = ws["C25"].value
    ws["F25"] = ws["C25"].value
 
 
    ws["D24"] = ws["C24"].value
    ws["E24"] = ws["C24"].value
    ws["F24"] = ws["C24"].value
    # Fonction pour vérifier si la valeur est valide (non None) avant l'opération
    def safe_multiply(cell, factor):
     if cell.value is not None:
        return cell.value * factor
     else:
        return 0  # Retourner 0 si la cellule est vide (None)
 
# Appliquer cette fonction à chaque cellule
    ws["D22"] = safe_multiply(ws["D27"], 0.5)
    ws["E22"] = safe_multiply(ws["E27"], 0.5)
    ws["F22"] = safe_multiply(ws["F27"], 0.5)
 
 
 
 
    d15_value = ws["D15"].value if isinstance(ws["D15"].value, (int, float)) else 0
    d19_value = ws["D19"].value if isinstance(ws["D19"].value, (int, float)) else 0
 
# Effectuer l'addition
    ws["D20"] = d15_value + d19_value
    e15_value = ws["E15"].value if isinstance(ws["E15"].value, (int, float)) else 0
    e19_value = ws["E19"].value if isinstance(ws["E19"].value, (int, float)) else 0
 
    f15_value = ws["F15"].value if isinstance(ws["F15"].value, (int, float)) else 0
    f19_value = ws["F19"].value if isinstance(ws["F19"].value, (int, float)) else 0
 
# Effectuer les additions
    ws["E20"] = e15_value + e19_value
    ws["F20"] = f15_value + f19_value
 
 
 
 
 
 
 
 
 
 
    val = ws["C19"].value
 
    ws["D19"] = val
    ws["E19"] = val
    ws["F19"] = val
    val = ws["C17"].value
 
    ws["D17"] = val
    ws["E17"] = val
    ws["F17"] = val
 
    # Vérifier si les valeurs des cellules sont des nombres, sinon les définir à 0
    c16 = ws["C16"].value if isinstance(ws["C16"].value, (int, float)) else 0
 
    d5_value = ws["D5"].value if isinstance(ws["D5"].value, (int, float)) else 0
    e5_value = ws["E5"].value if isinstance(ws["E5"].value, (int, float)) else 0
    f5_value = ws["F5"].value if isinstance(ws["F5"].value, (int, float)) else 0
 
# Effectuer les soustractions
    ws["D16"] = c16 - d5_value
    ws["E16"] = c16 - e5_value
    ws["F16"] = c16 - f5_value
 
 
    D16 = ws["D16"].value or 0
    D17 = ws["D17"].value or 0
    E16 = ws["E16"].value or 0
    E17 = ws["E17"].value or 0
    F16 = ws["F16"].value or 0
    F17 = ws["F17"].value or 0
 
    # Calculs manuels
    ws["D15"] = D16 - D17
    ws["E15"] = E16 - E17
    ws["F15"] = F16 - F17
 
 
    def safe_val(cell):
        return ws[cell].value if ws[cell].value is not None else 0
 
    # Calculs D12, E12, F12
    ws["D12"] = safe_val("D9") + safe_val("D11")
    ws["E12"] = safe_val("E9") + safe_val("E11")
    ws["F12"] = safe_val("F9") + safe_val("F11")
    def safe_val(cell):
        return ws[cell].value if ws[cell].value is not None else 0
 
    # Calculs pour D10, E10, F10
    sum_D = safe_val("D54") + safe_val("D55") + safe_val("D56")
    sum_E = safe_val("E54") + safe_val("E55") + safe_val("E56")
    sum_F = safe_val("F54") + safe_val("F55") + safe_val("F56")
 
    ws["D10"] = round(sum_D * 0.0125, 2)
    ws["E10"] = round(sum_E * 0.0125, 2)
    ws["F10"] = round(sum_F * 0.0125, 2)
    ws["D11"] = ws["D10"].value
    ws["E11"] = ws["E10"].value
    ws["F11"] = ws["F10"].value
    def safe_cell_value(cell):
        return ws[cell].value if ws[cell].value is not None else 0
 
    # Calcul des sommes
    D_total = safe_cell_value('D6') + safe_cell_value('D7') + safe_cell_value('D8')
    E_total = safe_cell_value('E6') + safe_cell_value('E7') + safe_cell_value('E8')
    F_total = safe_cell_value('F6') + safe_cell_value('F7') + safe_cell_value('F8')
 
    # Écriture dans D9, E9, F9
    ws['D9'] = D_total
    ws['E9'] = E_total
    ws['F9'] = F_total
 
    # Vérifier si les valeurs des cellules sont des nombres, sinon les définir à 0
    C8_value = ws["C8"].value if isinstance(ws["C8"].value, (int, float)) else 0
    D5_value = ws["D5"].value if isinstance(ws["D5"].value, (int, float)) else 0
    E5_value = ws["E5"].value if isinstance(ws["E5"].value, (int, float)) else 0
    F5_value = ws["F5"].value if isinstance(ws["F5"].value, (int, float)) else 0
 
# Calculer les résult ats
    result_D8 = C8_value - (D5_value * 0.2)
    result_E8 = C8_value - (E5_value * 0.2)
    result_F8 = C8_value - (F5_value * 0.2)
 
# Affecter les résultats aux cellules
    ws["D8"] = result_D8
    ws["E8"] = result_E8
    ws["F8"] = result_F8
 
 
    # Écrire les résultats dans les cellules D8, E8, F8
    ws['D8'] = result_D8
    ws['E8'] = result_E8
    ws['F8'] = result_F8
 
    # Définir les polices
    font_black = Font(color="000000", bold=False)
    font_blue = Font(color="0000FF", bold=False)
    font_bold = Font(color="000000", bold=True)
 
    # Définir les bordures et le remplissage
    border = Border(left=Side(style='thin', color='000000'),
                    right=Side(style='thin', color='000000'),
                    top=Side(style='thin', color='000000'),
                    bottom=Side(style='thin', color='000000'))
    fill_gray = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    fill_green = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
    align_rtl = Alignment(horizontal="center", vertical="center", readingOrder=2, wrapText=True)
 
    # Charger la feuille source "s1000"
    df_source = pd.read_excel("modele_source.xlsx", sheet_name="s1000")
 
    # Lire la valeur de la cellule E11 (ligne 11, colonne 5)
    val_E10 = safe_get(df_source, 9, 4)
    val_E12 = safe_get(df_source, 11, 4)
 
    # Ajouter une ligne horizontale avec cette valeur dans la ligne 6 de D à AP
    for col in range(4, 43):  # Colonnes D (4) à AP (42)
        cell = get_column_letter(col) + "6"
        ws[cell] = val_E10
        ws[cell].font = font_black
        ws[cell].border = border
        ws[cell].alignment = align_rtl
    for col in range(4, 43):  # Colonnes D (4) à AP (42)
        cell = get_column_letter(col) + "7"
        ws[cell] = val_E12
        ws[cell].font = font_black
        ws[cell].border = border
        ws[cell].alignment = align_rtl
 
    # Sauvegarder le fichier Excel
    wb.save(filename)
 
 
 
    # Titres à ajouter dans le fichier Excel
    titles = [
        "تمويل ممنوح",
        "تمويل ممنوح في قطاع صناعة",
        "تمويل ممنوح في قطاع تجارة",
        "تمويل ممنوح في قطاع البناء و العقارات",
        "تمويل ممنوح في منتوج مؤسسة البناء و الأشغال",
        "تمويل ممنوح في منتوج مؤسسة البناء و الأشغال",
        "تعثر أكبر تمويل ممنوح في قطاع صناعة الفولاذ",
        "تعثر أكبر تمويل ممنوح في قطاع  إستيراد التجهيزات والمعدات/قطع الغيار",
        "تدهور أكبر ضمان مالي يغطي التسهيلات الجارية",
        "تدهور أكبر ضمان مالي يغطي التسهيلات المصنفة",
        "ارتفاع التسهيلات المصنفة من رصيدها",
        "ارتفاع التسهيلات المصنفة من التسهيلات الجارية",
        "تعثر حسب المنطقة الجغرافية"
    ]
 
    # Lecture du fichier Excel source
    df = pd.read_excel("Classeur1.xlsx")
    df_selection = df[['RN', 'SECTEUR']].dropna(subset=['RN'])
    df_selection['RN'] = pd.to_numeric(df_selection['RN'], errors='coerce')
 
    # Définir les colonnes de départ
    start_col = 4
 
    # Ajout des titres et données associées
    for i, title in enumerate(titles):
        start = start_col + i * 3
        end = start + 2
        start_letter = get_column_letter(start)
        end_letter = get_column_letter(end)
 
        # Fusion des cellules pour les titres
        ws.merge_cells(f"{start_letter}3:{end_letter}3")
        ws[f"{start_letter}3"] = title
        ws[f"{start_letter}3"].alignment = align_rtl
        ws[f"{start_letter}3"].fill = fill_green
        ws[f"{start_letter}3"].font = font_bold
        ws[f"{start_letter}3"].border = border
 
        max_length = len(title)
        for col in range(start, end + 1):
            column_letter = get_column_letter(col)
            ws.column_dimensions[column_letter].width = max(20, max_length + 2)
 
        # Ajouter les mois 1, 3 et 6 sous chaque titre
        for j, mois in enumerate([1, 3, 6]):
            col_index = start + j
            col_letter = get_column_letter(col_index)
            ws[f"{col_letter}4"] = mois
            ws[f"{col_letter}4"].alignment = Alignment(horizontal="center")
            ws[f"{col_letter}4"].fill = fill_gray
            ws[f"{col_letter}4"].font = font_bold
            ws[f"{col_letter}4"].border = border
 
            # Remplissage des cellules avec les valeurs appropriées
            val_cell = f"{col_letter}5"
        # تحديد الفئة المستهدفة حسب العنوان
 
            if title == "تمويل ممنوح":
                if mois == 1:
                    hg = df_selection.loc[df_selection['RN'].idxmax()]
                    ws[val_cell] = hg['RN'] if pd.notna(hg['RN']) else "N/A"
                elif mois == 3:
                    ws[val_cell] = df_selection['RN'].nlargest(3).sum()
                elif mois == 6:
                    ws[val_cell] = df_selection['RN'].nlargest(6).sum()
 
            elif title == "تمويل ممنوح في قطاع صناعة":
                df_industry = df_selection[df_selection['SECTEUR'].str.contains("صناعة", na=False)]
                if mois == 1:
                    hg = df_industry.loc[df_industry['RN'].idxmax()]
                    ws[val_cell] = hg['RN'] if pd.notna(hg['RN']) else "N/A"
                elif mois == 3:
                    ws[val_cell] = df_industry['RN'].nlargest(3).sum()
                elif mois == 6:
                    ws[val_cell] = df_industry['RN'].nlargest(6).sum()
 
 
    # Lecture des données depuis le fichier modèle
 
    ws = wb.active  # Ou spécifie le nom de la feuille si nécessaire
    # Lire les valeurs de C7 et D4
    ws["A3"] = "معامل الملاءة"
    ws["A3"].alignment = align_rtl
    ws["A3"].font = font_bold
    ws["A3"].border = border
    ws["B4"] = "S1000"
    ws["B4"].font = font_blue
    ws["B4"].border = border
    ws["B78"] = "S5000"
    ws["B78"].font = font_blue
    ws["B78"].border = border
 
    df_source = pd.read_excel("modele_source.xlsx", sheet_name="s1000")
    # Utilisation de safe_get pour extraire les valeurs en toute sécurité
    val_E10 = safe_get(df_source, 9, 4)  # Ligne 10 Excel = index 9 Python
    print("Valeur de E10 :", val_E10)
    val_E12 = safe_get(df_source, 11, 4)
 
    val_E15 = safe_get(df_source,14,4)
    val_E26 = safe_get(df_source, 26, 4)
    val_E29  = safe_get(df_source, 29, 4)
    val_E33 = safe_get(df_source, 33, 4)
 
    val_E38 = safe_get(df_source, 38, 4)
 
 
    ws["A6"] = "راس مال المصرف"
 
 
    # Remplir les informations dans le fichier
    ws["A6"] = "راس مال المصرف"
    ws["B6"] = "E11"
    ws["C6"] = val_E10
 
    ws["A7"] = "الاحتياطات"
    ws["B7"] = "E13"
    ws["C7"] = val_E12
    ws["A8"] = "النتيجة الصافية"
    ws["B8"] = "E16"
    ws["C8"] =  val_E15
 
 
    ws["A9"] = "الأموال الخاصة القاعدية"
    ws["B9"] = "E28"
    ws["C9"] = val_E26
 
    ws["A10"] = "احتياطات اجبارية"
    ws["B10"] = "E31"
    ws["C10"] = val_E29
 
    ws["A11"] = "احتياات تكميلية"
    ws["B11"] = "E35"
    ws["C11"] = val_E33
 
    ws["A12"] = "الأموال الخاصة القانونية"
    ws["B12"] = "E40"
    ws["C12"] = val_E38
 
    # Fusion de cellules pour le titre "مخاطر الائتمان"
    ws.merge_cells("A13:C13")
    ws["A13"] = "مخاطر الائتمان"
    ws["A13"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A13"].font = Font(bold=True)
    ws["A13"].fill = PatternFill(start_color="FFCC99", end_color="FFCC99", fill_type="solid")
 
    # Lecture des données depuis le fichier source (feuille 'S2000 A F1')
    df_sr = pd.read_excel("modele_source.xlsx", sheet_name="S2000 A F1")
 
    # Extraire les valeurs nécessaires du DataFrame
    try:
        val_debt = df.iloc[5, 2]  # Exemple de lecture à la ligne 6, colonne 3
        val_another = df.iloc[10, 4]  # Exemple de lecture à la ligne 11, colonne 5
    except IndexError:
        print("Erreur : certaines cellules ne sont pas disponibles dans le fichier source.")
        val_debt = val_another = "Donnée manquante"
 
    # Remplir les cellules avec les valeurs extraites
    ws["A14"] = "ديون فعالة"
    ws["A14"].font = Font(color="000000", bold=False)
    ws["B14"] = "S2000 A F1"
    ws["B14"].font = Font(color="0000FF", bold=True)
    ws.column_dimensions["C"].width = 30  # أو أي قيمة تناسب عرض البيانات
 
    ws["A15"] = "ديون"
    ws["A15"].font = Font(color="000000", bold=False)
    ws["B15"] = "H42"
    ws["B15"].font = Font(color="FF5733", bold=False)
    val_H42 = safe_get(df_sr, 40, 7)
    ws["C15"] = val_H42
 
 
    ws["A16"] = "مبلغ خام"
    ws["A16"].font = font_black
    ws["B16"] = "D42"
    ws["B16"].font = font_blue
    val_D42 = safe_get(df_sr, 40, 3)
    ws["C16"] = val_D42
    ws["A17"] = "ضمان مقبول"
    ws["A17"].font = font_black
    ws["B17"] = "E42"
    ws["B17"].font = font_blue
    val_E42 = safe_get(df_sr, 40, 4)
    ws["C17"] = val_E42
    # Lecture des données depuis le fichier source (feuille 'S2000 A F1')
    df_src = pd.read_excel("modele_source.xlsx", sheet_name="S2000 A F2")
 
    # Extraire les valeurs nécessaires du DataFrame
    try:
        val_debt = df.iloc[5, 2]  # Exemple de lecture à la ligne 6, colonne 3
        val_another = df.iloc[10, 4]  # Exemple de lecture à la ligne 11, colonne 5
    except IndexError:
        print("Erreur : certaines cellules ne sont pas disponibles dans le fichier source.")
        val_debt = val_another = "Donnée manquante"
    ws["B18"] = "S2000 A F2"
    ws["B18"].font = font_blue
 
# الصف 19
    ws["B19"] = "H21"
    ws["B19"].font = font_blue
    val_H21= safe_get(df_src, 19, 7)
    ws["C19"] = val_H21
 
 
# الصف 20
    ws["B20"] = "H22"
    ws["B20"].font = font_blue
    val_H22= safe_get(df_src, 20, 7)
    ws["C20"] = val_H22
 
    df_srcc = pd.read_excel("modele_source.xlsx", sheet_name="S2000 B")
 
 
# الصف 21
    ws["A21"] = "ديون مصنفة"
    ws["A21"].font = font_black
    ws["B21"] = "S2000 B"
    ws["B21"].font = font_blue
    ws["A22"] = "ديون عقارية"
    ws["A22"].font = font_black
    ws["B22"] = "H7"
    ws["B22"].font = font_blue
    val_H7 = safe_get(df_srcc, 7, 7)
    ws["C22"] = val_H7
 
# الصف 23
    ws["B23"] = "C7"
    ws["B23"].font = font_blue
    val_C7 = safe_get(df_srcc, 7, 2)
    ws["C23"] =val_C7
 
# الصف 24
    ws["B24"] = "D7"
    ws["B24"].font = font_blue
    val_D7= safe_get(df_srcc, 7, 3)
    ws["C24"] = val_D7
 
 
# الصف 25
    ws["B25"] = "E7"
    ws["B25"].font = font_blue
    val_E7= safe_get(df_srcc, 7, 4)
    ws["C25"] = val_E7
 
# الصف 26
    ws["B26"] = "F7" 
    ws["B26"].font = font_blue 
    val_F7 = safe_get(df_srcc, 7, 5)
    ws["C26"] = val_F7
 
# الصف 27 
    ws["A27"] = "ديون عقارية"
    ws["A27"].font = font_black
    ws["B27"] = "H8"
    ws["B27"].font = font_blue
    val_H8 = safe_get(df_srcc, 8, 7)
    ws["C27"] = val_H8
 
 
# الصف 28
    ws["B28"] = "C8" 
    ws["B28"].font = font_blue
    val_C8 = safe_get(df_srcc, 8, 2)
    ws["C28"] = val_C8
 
 
# الصف 29
    ws["B29"] = "D8"
    ws["B29"].font = font_blue
    val_D8 = safe_get(df_srcc, 8, 3)
    ws["C29"] = val_D8
 
 
# الصف 30
    ws["B30"] = "E8"
    ws["B30"].font = font_blue
    val_E8 = safe_get(df_srcc, 8, 4)
    ws["C30"] = val_E8
 
 
# الصف 31
    ws["B31"] = "F8"
    ws["B31"].font = font_black
    val_F8 = safe_get(df_srcc, 8, 5)
    ws["C31"] = val_F8
    ws["C31"].font = font_black
 
 
# الصف 33
    ws["A33"] = "ديون أخرى مصنفة"
    ws["A33"].font = font_black
    ws["B33"] = "H9"
    ws["B33"].font = font_blue
    val_H9 = safe_get(df_srcc, 9, 7)
    ws["C33"] = val_H9
    ws["C33"].font = font_black
 
# الصف 34
    ws["B34"] = "C9"
    ws["B34"].font = font_blue
    val_C9 = safe_get(df_srcc, 9, 7)
    ws["C34"] = val_C9
    ws["C34"].font = font_black
 
# الصف 35
    ws["B35"] = "D9"
    ws["B35"].font = font_blue
    val_D9 = safe_get(df_srcc, 9, 3)
    ws["C35"] = val_D9
    ws["C35"].font = font_black
 
# الصف 36
    ws["B36"] = "E9"
    ws["B36"].font = font_blue
    val_E9 = safe_get(df_srcc, 9, 4)
    ws["C36"] =val_E9
    ws["C36"].font = font_black
 
# الصف 37
    ws["B37"] = "F9"
    ws["B37"].font = font_blue
    val_F9 = safe_get(df_srcc, 9, 5)
    ws["C37"] = val_F9 
    ws["C37"].font = font_black
 
# الصف 38
    ws["B38"] = "H10"
    ws["B38"].font = font_blue
    val_H10 = safe_get(df_srcc, 7, 7)
    ws["C38"] = val_H10 
    ws["C38"].font = font_black
 
# الصف 39
    ws["B39"] = "C10"
    ws["B39"].font = font_blue
    val_C10 = safe_get(df_srcc, 8, 2)
    ws["C39"] = val_C10 
    ws["C39"].font = font_black
    ws["B40"] = "D10"
    ws["B40"].font = Font(color="0000FF")
    val_D10 = safe_get(df_srcc, 8, 3)
    ws["C40"] = val_D10
    ws["C40"].font = Font(color="000000")
 
    ws["B41"] = "E10"
    ws["B41"].font = Font(color="0000FF")
    val_E10 = safe_get(df_srcc, 9, 4)
    ws["C41"] = val_E10
    ws["C41"].font = Font(color="000000")
    # Afficher toute la colonne E (par position, c’est la 5e colonne donc index 4)
     # colonne E si tu es sûr qu’elle est à la 5e position
 
    ws["B42"] = "E11"
    ws["B42"].font = Font(color="0000FF")
    val_E11 = safe_get(df_srcc, 9, 4)
    ws["C42"] = val_E11
    ws["C42"].font = Font(color="000000")
 
    ws["B43"] = "F10" 
    ws["B43"].font = Font(color="0000FF")
    val_F10 = safe_get(df_srcc, 8, 5)
    ws["C43"] = val_F10 
    ws["C43"].font = Font(color="000000")
 
    ws["B44"] = "H11"
    ws["B44"].font = Font(color="0000FF")
    val_H11= safe_get(df_srcc, 8, 7)
    ws["C44"] = val_H11
    ws["C44"].font = Font(color="000000")
 
    ws["B45"] = "C11"
    ws["B45"].font = Font(color="0000FF")
    val_C11= safe_get(df_srcc, 9, 2)
    ws["C45"] = val_C11
    ws["C45"].font = Font(color="000000")
 
    ws["B46"] = "D11"
    ws["B46"].font = Font(color="0000FF")
    val_D11= safe_get(df_srcc, 9, 3)
    ws["C46"] = val_D11
    ws["C46"].font = Font(color="000000")
 
    ws["B47"] = "F11"
    ws["B47"].font = Font(color="0000FF")
    val_F11= safe_get(df_srcc, 9, 5)
    ws["C47"] = val_F11
    ws["C47"].font = Font(color="000000")
    # Exécution d'exemples avec safe_get pour remplacer les formules par des valeurs extraites
 
# Remplacement de la formule par une valeur extraite pour la cellule C47
 
 
# Exemple pour la cellule C48
    ws["A48"] = "Créances classées" 
    ws["A48"].font = Font(bold=True, color="000000")
    ws["A48"].fill = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")
    ws["B48"] = "H12"
    ws["B48"].font = Font(color="0000FF")
    val_H12 = safe_get(df_srcc, 9, 7)  # Extrait la valeur de la cellule [12, 7]
    ws["C48"] = val_H12
 
    df_srcA = pd.read_excel("modele_source.xlsx", sheet_name="S2000 C")
 # La colonne G est l'index 6 (car indexation commence à 0)
 
    ws["A49"] = "AUTRES ACTIFS"
    ws["A49"].font = Font(bold=True, color="000000")
 
    ws["B49"] = "S2000 C"
    ws["B49"].font = Font(color="0000FF")
 
# Exemple pour la cellule C50
    ws["B50"] = "G15"
    ws["B50"].font = Font(color="0000FF")
    val_G15 = safe_get(df_srcA, 6, 6)  # Extrait la valeur de la cellule [15, 6]
    ws["C50"] = val_G15
 
 
# Exemple pour la cellule C52
    df_srcB = pd.read_excel("modele_source.xlsx", sheet_name="S2000 D")
 
 
    ws["A51"] = "ENGAGEMENT HORS BILAN"
    ws["A51"].font = Font(bold=True, color="000000")
    ws["B51"] = "S2000 D" 
    ws["B51"].font = Font(color="0000FF")
    ws["B52"] = "K34"
    ws["B52"].font = Font(color="0000FF")
    val_K34 = safe_get(df_srcB, 31, 11)  # Extrait la valeur de la cellule [34, 11]
    ws["C52"] = val_K34
 
    ws["A53"] = "RECAP"
    ws["A53"].font = Font(bold=True, color="000000")
    df_srco = pd.read_excel("modele_source.xlsx", sheet_name="S2000 E")
 
    ws["B53"] = "S2000 E"
    ws["B53"].font = Font(color="0000FF")
# Exemple pour la cellule C53
    ws["A54"] = "التزام صافي ديون فعالة"
    ws["A54"].font = Font(bold=True, color="000000")
    ws["B54"] = "F7"
    ws["B54"].font = Font(color="0000FF")
 
 
 
    val_F7 = safe_get(df_srco, 7, 5)  # Extrait la valeur de la cellule [7, 5]
    ws["C54"] = val_F7
    ws["C54"].font = Font(color="000000")
    ws["A55"] = "التزام صافي ديون مصنفة"
    ws["A55"].font = Font(bold=True, color="000000")
    ws["B55"] = "F8"
    ws["B55"].font = Font(color="0000FF")
# Exemple pour la cellule C55
    val_F8 = safe_get(df_srco, 8, 5)  # Extrait la valeur de la cellule [8, 5]
    ws["C55"] = val_F8
    ws["C55"].font = Font(color="000000")
 
# Exemple pour la cellule C56
    ws["A56"] = " التزام صافي ديون أصول أخرى "
    ws["A56"].font = Font(bold=True, color="000000")
    ws["B56"] = "F9"
    ws["B56"].font = Font(color="0000FF")
    val_F9 = safe_get(df_srco, 9, 5)  # Extrait la valeur de la cellule [9, 5]
    ws["C56"] = val_F9
    ws["C56"].font = Font(color="000000") 
# Exemple pour la cellule C57
    ws["A57"] = " التزام صافي ديون خارج الميزانية "
    ws["A57"] = " التزام صافي ديون خارج الميزانية "
    ws["B57"] = "F10"
    ws["B57"].font = Font(color="0000FF")
    val_F10 = safe_get(df_srco, 8, 5)  # Extrait la valeur de la cellule [10, 5]
    ws["C57"] = val_F10
    ws["C57"].font = Font(color="000000")

# Calcul de la somme pour la cellule C58
    vert_clair = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
    ws["A58"].fill = vert_clair
    ws["B58"].fill = vert_clair
    ws["A58"].value = " اجمالي مخاطر القرض "
    ws["A58"].font = Font(bold=True, color="000000")
    ws["B58"] = "F11"
    ws["B58"].font = Font(color="000000", bold=True)
    val_F11 = safe_get(df_srco, 9, 5)  # Extrait la valeur de la cellule [10, 5]
    ws["C58"] = val_F11
    ws["C58"].font = Font(color="000000")
    ws["C58"].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    ws.merge_cells("A60:C60")
    ws["A60"] = "المخاطر التشغيلية"
    ws["A60"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A60"].font = Font(bold=True)
    ws["A60"].fill = PatternFill(start_color="FFCC99", end_color="FFCC99", fill_type="solid")
    df_SRCR = pd.read_excel("modele_source.xlsx", sheet_name="S3000")
    ws["B61"] = "S3000"
    ws["B61"].font = Font(color="0000FF", bold=False)
    ws["A62"].value = "PNB N"
    ws["A62"].font = Font(bold=True, color="000000")
    ws["B62"] = "F8"
    ws["B62"].font = Font(color="0000FF", bold=False)
# Exemple pour la cellule C62
    val_F8 = safe_get(df_SRCR, 8, 5)  # Extrait la valeur de la cellule [8, 5] du sheet S3000
    ws["C62"] = val_F8

# Exemple pour la cellule C63
    ws["A63"].value = "PNB N-1"
    ws["A63"].font = Font(bold=True, color="000000")
    ws["B63"] = "F9"
    ws["B63"].font = Font(color="0000FF", bold=False)
    val_F9 = safe_get(df_SRCR, 9, 5)  # Extrait la valeur de la cellule [9, 5] du sheet S3000
    ws["C63"] = val_F9
    ws["C63"].font = Font(color="000000")

# Exemple pour la cellule C64
    ws["A64"].value = "PNB N-2"
    ws["A64"].font = Font(bold=True, color="000000")
    ws["B64"] = "F10"
    ws["B64"].font = Font(color="0000FF", bold=False)
    val_F10 = safe_get(df_SRCR, 10, 5)  # Extrait la valeur de la cellule [10, 5] du sheet S3000
    ws["C64"] = val_F10
    ws["C64"].font = Font(color="000000") 
# Exemple pour la cellule C65
    ws["A65"].value = "MOYENNE"
    ws["A65"].font = Font(bold=True, color="000000")
    ws["B65"] = "F11"
    ws["B65"].font = Font(color="0000FF", bold=False)
    val_F11 = safe_get(df_SRCR, 11, 5)  # Extrait la valeur de la cellule [11, 5] du sheet S3000
    ws["C65"] = val_F11


# Exemple pour la cellule C66
    ws["A66"].value = "EXIG FP"
    ws["A66"].font = Font(bold=True, color="000000")
    ws["B66"] = "F12"
    ws["B66"].font = Font(color="0000FF", bold=False)
    val_F12 = safe_get(df_SRCR, 11, 5)  # Extrait la valeur de la cellule [12, 5] du sheet S3000
    ws["C66"] = val_F12

    vert_clair = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
    ws["A67"].fill = vert_clair
    ws["B67"].fill = vert_clair
    ws["A67"].value = " صافي التعرض مخاطر تشغيلية "
    ws["A67"].font = Font(bold=True, color="000000")
    ws["B67"] = "F13"
    ws["B67"].font = Font(color="000000", bold=True)
    df_SRCM = pd.read_excel("modele_source.xlsx", sheet_name="S2000 B")
    ws.merge_cells("A69:C69")
    ws["A69"] = "مخاطر السوق"
    ws["A69"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A69"].font = Font(bold=True)
    ws["A69"].fill = PatternFill(start_color="FFCC99", end_color="FFCC99", fill_type="solid")
    ws["B70"] = "S4000 A"
    ws["B70"].font = Font(color="0000FF", bold=False)
    df_SRCK = pd.read_excel("modele_source.xlsx", sheet_name="S2000 C")
# Exemple pour la cellule C71
    val_G17 = safe_get(df_SRCK, 17, 6)  # Extrait la valeur de la cellule [17, 6]
    ws["C71"] = val_G17
    ws["C71"].font = Font(color="000000")
    df_SRCU = pd.read_excel("modele_source.xlsx", sheet_name="S2000 D")
    ws["B72"] = "S4000 B"
    ws["B72"].font = Font(color="0000FF", bold=False)

    ws["A73"].value = "مخاطر اسعار الصرف"
    ws["A73"].font = Font(bold=True, color="000000")
    ws["B73"] = "H18"
    ws["B73"].font = Font(color="0000FF", bold=False)
    ws["B74"] = "S4000 C"
    ws["B74"].font = Font(color="0000FF", bold=False)
    ws["A75"].value = "EXPOSITION RM"
    ws["A75"].font = Font(bold=True, color="000000")
    ws["B75"] = "F9"
    ws["B75"].font = Font(color="0000FF", bold=False)

    df_srcP = pd.read_excel("modele_source.xlsx", sheet_name="S5000")

    val_F6 = safe_get(df_srcP, 3, 5)
    val_F7 = safe_get(df_srcP, 4, 5)
    val_F8 = safe_get(df_srcP, 5, 5)
    val_F10 = safe_get(df_srcP, 6, 5)
    val_F11 = safe_get(df_srcP, 7, 5)
    val_F12 = safe_get(df_srcP, 9, 5)
    val_F13 = safe_get(df_srcP, 11, 5)
    val_F14 = safe_get(df_srcP, 12, 5)
    val_F15 = safe_get(df_srcP, 13, 5)
    val_F16 = safe_get(df_srcP, 14, 5)
    val_F17 = safe_get(df_srcP, 15, 5)
    val_F18 = safe_get(df_srcP, 16, 5)
    val_F19 = safe_get(df_srcP, 17, 5)

    ws.merge_cells("A77:C77")

    
    # Ajouter un titre
    ws["A77"] = "معامل الملاءة" # Remplacez par le texte que vous souhaitez afficher

    # Appliquer les styles
    ws["A77"].alignment = Alignment(horizontal="center", vertical="center") # Centrer le texte
    ws["A77"].font = Font(bold=True) # Mettre le texte en gras
    ws["A77"].fill = PatternFill(start_color="FFCC99", end_color="FFCC99", fill_type="solid")
    ws["A79"] = "الأموال الخاصة القاعدية"
    ws["B79"] = "F6"
    ws["C79"] = val_F6
    ws["A80"] = "لأموال الخاصة القانونية  "
    ws["B80"] = "F7"
    ws["C80"] = val_F7
    ws["A81"] = "مخاطر الائتمان    "
    ws["B81"] = "F8"
    ws["C81"] = val_F8
    ws["A82"] = "المخاطر التشغيلية     "
    ws["B82"] = "F9"
    ws["C82"] = val_F9
    ws["A83"] = "مخاطر السوق      "
    ws["B83"] = "F10"
    ws["C83"] = val_F10
    ws["A84"] = " اجمالي المخاطر      "
    ws["B84"] = "F11"
    ws["C84"] = val_F11
    ws["A85"] = " معامل الملاءة للاموال القاعدية       "
    ws["B85"] = "F12"
    ws["C85"] = val_F12
    ws["A86"] = " معامل الملاءة للاموال القانونية       "
    ws["B86"] = "F13"
    ws["C86"] = val_F13
    ws["A87"] = "  الأموال الخاصة القانونية الازمة      "
    ws["B87"] = "F14"
    ws["C87"] = val_F14
    ws["A88"] = "الفائض     "
    ws["B88"] = "F15"
    ws["C88"] = val_F15
    ws["A89"] = " الأموال الخاصة القاعدية الازمة      "
    ws["B89"] = "F16"
    ws["C89"] = val_F16
    ws["A90"] = "الفائض"
    ws["B90"] = "F17"
    ws["C90"] = val_F17
    ws["A91"] = " وسادة الأمان      "
    ws["B91"] = "F18"
    ws["C91"] = val_F18
    ws["A92"] = " الفائض       "
    ws["B92"] = "F19"
    ws["C92"] = val_F19

    # Application des styles supplémentaires
    for row in range(6, 13):
        for col in "ABC":
            cell = f"{col}{row}"
            ws[cell].font = font_black if col != "B" else font_blue
            ws[cell].border = border

    wb.save(filename)

    print(f"✅ تم إنشاء الملف '{filename}' بنجاح!")
    


# أولًا: أنشئ الملف
create_excel_file_with_new_titles()

# ثانيًا: عدل عليه
try:
    wb = load_workbook("static/resulttt.xlsx")
    ws = wb.active

    # قراءة القيم الأصلية من الخلايا
    c8  = ws["C8"].value  or 0
    d5  = ws["D5"].value  or 0
    e5  = ws["E5"].value  or 0
    f5  = ws["F5"].value  or 0
    c16 = ws["C16"].value or 0
    c17 = ws["C17"].value or 0
    c19 = ws["C19"].value or 0
    c23 = ws["C23"].value or 0
    c24 = ws["C24"].value or 0
    c25 = ws["C25"].value or 0

    # الحسابات الرئيسية
    ws["D8"] = c8 - (d5 * 0.2)
    ws["E8"] = c8 - (e5 * 0.2)
    ws["F8"] = c8 - (f5 * 0.2)

    ws["D9"] = sum([(ws["D6"].value or 0), (ws["D7"].value or 0), (ws["D8"].value or 0)])
    ws["E9"] = sum([(ws["E6"].value or 0), (ws["E7"].value or 0), (ws["E8"].value or 0)])
    ws["F9"] = sum([(ws["F6"].value or 0), (ws["F7"].value or 0), (ws["F8"].value or 0)])

    ws["D10"] = sum([(ws["D5"].value or 0), (ws["D6"].value or 0), (ws["D7"].value or 0)]) * 0.0125
    ws["E10"] = sum([(ws["E4"].value or 0), (ws["E5"].value or 0), (ws["E6"].value or 0)]) * 0.0125
    ws["F10"] = sum([(ws["F5"].value or 0), (ws["F6"].value or 0), (ws["F7"].value or 0)]) * 0.0125

    ws["D11"] = ws["D10"].value
    ws["E11"] = ws["E10"].value
    ws["F11"] = ws["F10"].value

    ws["D12"] = ws["D9"].value + ws["D11"].value
    ws["E12"] = ws["E9"].value + ws["E11"].value
    ws["F12"] = ws["F9"].value + ws["F11"].value

    ws["D17"] = ws["E17"] = ws["F17"] = c17

    ws["D16"] = c16 - d5
    ws["E16"] = c16 - e5
    ws["F16"] = c16 - f5

    ws["D15"] = ws["D16"].value - ws["D17"].value
    ws["E15"] = ws["E16"].value - ws["E17"].value
    ws["F15"] = ws["F16"].value - ws["F17"].value

    ws["D19"] = ws["E19"] = ws["F19"] = c19

    ws["D20"] = ws["D15"].value + ws["D19"].value
    ws["E20"] = ws["E15"].value + ws["E19"].value
    ws["F20"] = ws["F15"].value + ws["F19"].value

    ws["D23"] = ws["E23"] = ws["F23"] = c23
    ws["D24"] = ws["E24"] = ws["F24"] = c24
    ws["D25"] = ws["E25"] = ws["F25"] = c25

    ws["D26"] = c23 - c24 - c25
    ws["E26"] = c23 - c24 - c25
    ws["F26"] = c23 - c24 - c25

    ws["D22"] = ws["D26"].value * 0.5
    ws["E22"] = ws["E26"].value * 0.5
    ws["F22"] = ws["F26"].value * 0.5

    ws["D79"] = ws["D8"].value
    ws["E79"] = ws["E8"].value
    ws["F79"] = ws["F8"].value

    # R80 = R10 + R8
    ws["D80"] = (ws["D10"].value or 0) + (ws["D8"].value or 0)
    ws["E80"] = (ws["E10"].value or 0) + (ws["E8"].value or 0)
    ws["F80"] = (ws["F10"].value or 0) + (ws["F8"].value or 0)

    # D64:E64:F64 = C64
    c64 = ws["C64"].value or 0
    ws["D64"] = ws["E64"] = ws["F64"] = c64

    # D62:E62:F62 = C62
    c62 = ws["C62"].value or 0
    ws["D62"] = ws["E62"] = ws["F62"] = c62

    # MOYENNE (D65:E65:F65) = average of D62:D64
    ws["D65"] = sum([(ws["D62"].value or 0), (ws["D63"].value or 0), (ws["D64"].value or 0)]) / 3
    ws["E65"] = sum([(ws["E62"].value or 0), (ws["E63"].value or 0), (ws["E64"].value or 0)]) / 3
    ws["F65"] = sum([(ws["F62"].value or 0), (ws["F63"].value or 0), (ws["F64"].value or 0)]) / 3

    # D66:E66:F66 = D65 * 15%
    ws["D66"] = ws["D65"].value * 0.15
    ws["E66"] = ws["E65"].value * 0.15
    ws["F66"] = ws["F65"].value * 0.15

    # D67:E67:F67 = D66 * 12.5
    ws["D67"] = ws["D66"].value * 12.5
    ws["E67"] = ws["E66"].value * 12.5
    ws["F67"] = ws["F66"].value * 12.5

    # D82 = D67, E82 = E76, F82 = F67
    ws["D82"] = ws["D67"].value
    ws["E82"] = ws["E67"].value or 0  # تأكد أن E76 تحتوي قيمة
    ws["F82"] = ws["F67"].value

    # D84:E84:F84 = SUM(D81:D83)
    ws["D84"] = sum([(ws["D81"].value or 0), (ws["D82"].value or 0), (ws["D83"].value or 0)])
    ws["E84"] = sum([(ws["E81"].value or 0), (ws["E82"].value or 0), (ws["E83"].value or 0)])
    ws["F84"] = sum([(ws["F81"].value or 0), (ws["F82"].value or 0), (ws["F83"].value or 0)])

    # D85:E85:F85 = D79 / D84
    ws["D85"] = (ws["D79"].value or 0) / (ws["D84"].value or 1)
    ws["E85"] = (ws["E79"].value or 0) / (ws["E84"].value or 1)
    ws["F85"] = (ws["F79"].value or 0) / (ws["F84"].value or 1)
    
    try:
        wb.save("static/resulttt.xlsx")
        print("✅ تم تنفيذ الحسابات وتحديث D8:F26 بنجاح!")
    except PermissionError:
        print("⚠️ الملف مفتوح! سيتم الحفظ باسم بديل.")
        wb.save("static/resulttt_backup.xlsx")

except Exception as e:
    print(f"❌ خطأ أثناء تنفيذ الحسابات: {e}")