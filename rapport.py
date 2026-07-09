from openpyxl import load_workbook
import matplotlib
matplotlib.use('Agg')  # backend للرسم بدون فتح نافذة
import matplotlib.pyplot as plt

import io
import base64
import arabic_reshaper
from bidi.algorithm import get_display
import matplotlib.font_manager as fm
import os

def reshape_arabic(text):
    reshaped = arabic_reshaper.reshape(text)
    return get_display(reshaped)

def clean_val(v):
    try:
        if v is None:
            return None
        return float(str(v).replace(",", ".").strip())
    except Exception:
        return None

def format_val(v):
    return f"{v:.2f}" if isinstance(v, (int, float)) else "N/A"

def td_color(v, bold=False):
    val_str = format_val(v) + "%"
    if isinstance(v, (int, float)) and v < 9.5:
        return f'<td style="color:red; font-weight:bold;">{val_str}</td>'
    else:
        cls = "bold" if bold else ""
        return f'<td class="{cls}">{val_str}</td>'

def generate_report(scenario, path_dataset, path_resulttt):
    if scenario != "تعثر اكبر تمويل ممنوح":
        return "<p>السيناريو غير مدعوم حالياً.</p>"

    # التحقق من وجود الملفات
    if not os.path.exists(path_dataset) or not os.path.exists(path_resulttt):
        return "<p>الملفات المطلوبة غير موجودة.</p>"

    wb1 = load_workbook(filename=path_dataset, data_only=True)
    wb2 = load_workbook(filename=path_resulttt, data_only=True)
    ws1 = wb1['062024']
    ws2 = wb2['source']

    # قراءة القيم من ملف النتيجة resulttt.xlsx (ورقة source)
    vals_result = {
        'val_6': clean_val(ws2['D9'].value),
        'val_3': clean_val(ws2['E9'].value),
        'val_1': clean_val(ws2['F9'].value),
        'val_final': clean_val(ws2['C9'].value),

        'val_66': clean_val(ws2['D12'].value),
        'val_33': clean_val(ws2['E12'].value),
        'val_11': clean_val(ws2['F12'].value),
        'val_finall': clean_val(ws2['C12'].value),

        'val_67': clean_val(ws2['D93'].value),
        'val_34': clean_val(ws2['E93'].value),
        'val_12': clean_val(ws2['F93'].value),
        'val_finalll': clean_val(ws2['C93'].value),

        'val_68': clean_val(ws2['D94'].value),
        'val_35': clean_val(ws2['E94'].value),
        'val_13': clean_val(ws2['F94'].value),
        'val_finallll': clean_val(ws2['C94'].value),

        'val_69': clean_val(ws2['D98'].value),
        'val_36': clean_val(ws2['E98'].value),
        'val_14': clean_val(ws2['F98'].value),
        'val_finalllll2': clean_val(ws2['C98'].value)
    }

    # قراءة القيم من ملف dataset.xlsx (ورقة 062024)
    vals_dataset = {
        'val_g4': clean_val(ws1['C8'].value),
        'val_g5': clean_val(ws1['C11'].value),
        'val_g6': clean_val(ws1['C94'].value),
        'val_g7': clean_val(ws1['C98'].value),
        'val_g8': clean_val(ws1['C99'].value),
    }

    # حسابات التغير بالنسبة المئوية بين dataset و resulttt
    def calc_variation(new, old):
        if old and new is not None:
            return round(((new - old) / old) * 100, 2)
        else:
            return "N/A"

    variations = {
        'variation': calc_variation(vals_result['val_final'], vals_dataset['val_g4']),
        'variationn': calc_variation(vals_result['val_finall'], vals_dataset['val_g5']),
        'variationnn': calc_variation(vals_result['val_finalll'], vals_dataset['val_g6']),
        'variationnnn': calc_variation(vals_result['val_finallll'], vals_dataset['val_g7']),
        'variationnnnn': calc_variation(vals_result['val_finalllll2'], vals_dataset['val_g8']),
    }

    # حساب القيم الاجمالية مع إضافات ثابتة
    total_h = sum([vals_result.get(k) for k in ['val_finalll', 'val_finallll', 'val_finalllll2'] if vals_result.get(k) is not None]) + 30000000
    somme_val = sum([vals_result.get(k) for k in ['val_67', 'val_68', 'val_69'] if vals_result.get(k) is not None]) + 40000000
    somme_val_3x = sum([vals_result.get(k) for k in ['val_34', 'val_35', 'val_36'] if vals_result.get(k) is not None]) + 30000000
    somme_val_f = sum([vals_result.get(k) for k in ['val_12', 'val_13', 'val_14'] if vals_result.get(k) is not None]) + 100000000

    val_g9 = 24999797.00 + 30000000
    val_h9 = total_h
    variations['variationnnnnn'] = calc_variation(val_h9, val_g9)

    # حساب النسب المئوية للملاءة
    # حساب النسب المئوية للملاءة بطريقة أكثر دقة ومنطقية
    def safe_ratio(numerator, denominator):
     if numerator is None or denominator is None or denominator == 0:
        return None
     return round((numerator / denominator) * 100, 2)
    def safe_ratio(numerator, denominator):
     if numerator is None or denominator is None or denominator == 0:
        return None
     ratio = (numerator / denominator) * 100
     return round(ratio, 2) if 0 <= ratio <= 100 else None

    val_oo = safe_ratio(vals_result['val_final'], total_h)
    val_ii = safe_ratio(vals_result['val_11'], somme_val)
    val_cc = safe_ratio(vals_result['val_34'], somme_val_3x)
    val_tt = safe_ratio(vals_result['val_66'], somme_val_f)

    # تحميل خط عربي
    font_path = "Cairo-VariableFont_slnt_wght.ttf"
    if os.path.exists(font_path):
        prop = fm.FontProperties(fname=font_path)
        plt.rcParams['font.family'] = prop.get_name()
    else:
        prop = None

    # إعداد الرسم البياني
    labels = ['رأس المال الأساسي', 'رأس المال القانوني', 'مخاطر القرض', 'مخاطر العمليات', 'مخاطر السوق', 'مجموع المخاطر']
    labels_reshaped = [reshape_arabic(label) for label in labels]

    valeurs_mars = [
        vals_result['val_final'],
        vals_result['val_finall'],
        vals_result['val_finalll'],
        vals_result['val_finallll'],
        vals_result['val_finalllll2'],
        val_h9
    ]
    valeurs_dec = [
        vals_dataset['val_g4'],
        vals_dataset['val_g5'],
        vals_dataset['val_g6'],
        vals_dataset['val_g7'],
        vals_dataset['val_g8'],
        val_g9
    ]

    fig, ax = plt.subplots(figsize=(12, 6))
    x = range(len(labels))
    bar_width = 0.4

    ax.bar(x, valeurs_dec, width=bar_width, label=reshape_arabic('ديسمبر 2024'), color='skyblue')
    ax.bar([i + bar_width for i in x], valeurs_mars, width=bar_width, label=reshape_arabic('مارس 2025'), color='salmon')

    ax.set_xticks([i + bar_width / 2 for i in x])
    ax.set_xticklabels(labels_reshaped, rotation=45, ha='right', fontsize=12)
    ax.set_title(reshape_arabic('مقارنة القيم بين ديسمبر ومارس'), fontsize=16)
    ax.legend(fontsize=12)
    ax.tick_params(axis='y', labelsize=12)

    for i, v in enumerate(valeurs_dec):
        if v is not None:
            ax.text(i, v, f'{v:,.0f}', ha='center', va='bottom', fontsize=10)
    for i, v in enumerate(valeurs_mars):
        if v is not None:
            ax.text(i + bar_width, v, f'{v:,.0f}', ha='center', va='bottom', fontsize=10)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format='png', bbox_inches="tight", dpi=200)
    buf.seek(0)
    image_base64 = base64.b64encode(buf.read()).decode('utf-8')
    buf.close()

    html_content = f"""
    <!DOCTYPE html>
    <html lang="ar" dir="rtl">
    <head>
        <style>
            body {{
                font-family: '{prop.get_name() if prop else "Arial, sans-serif"}';
                background-color: #fff;
                direction: rtl;
            }}
            h2 {{
                text-align: center;
                color: #0C1833;
            }}
            table {{
                border-collapse: collapse;
                width: 70%;
                margin: 20px auto;
                font-size: 18px;
            }}
            th, td {{
                border: 1px solid #000;
                padding: 10px;
                text-align: center;
            }}
            th {{
                background-color: #f0f0f0;
            }}
            .bold {{
                font-weight: bold;
            }}
            .result {{
                background-color: #e6ffe6;
                font-weight: bold;
                color: {"#006400" if isinstance(variations['variation'], float) and variations['variation'] >= 0 else "#8B0000"};
            }}
        </style>
    </head>
    <body>
        <h2>تعثر اكبر تمويل ممنوح</h2>
        <table>
            <tr>
                <th>معطى آلية للمصرف</th>
                <th>31/12/2024</th>   
                <th>1</th>
                <th>3</th>  
                <th>6</th>
            </tr>
            <tr><th>الاموال الخاصة القاعدية</th><td class="bold">{format_val(vals_result['val_final'])}</td><td>{format_val(vals_result['val_1'])}</td><td>{format_val(vals_result['val_3'])}</td><td>{format_val(vals_result['val_6'])}</td></tr>
            <tr><th>الاموال الخاصةالقانونية</th><td class="bold">{format_val(vals_result['val_finall'])}</td><td>{format_val(vals_result['val_11'])}</td><td>{format_val(vals_result['val_34'])}</td><td>{format_val(vals_result['val_66'])}</td></tr>
            <tr><th>مخاطر القرض المرجحة</th><td class="bold">{format_val(vals_result['val_finalll'])}</td><td>{format_val(vals_result['val_12'])}</td><td>{format_val(vals_result['val_33'])}</td><td>{format_val(vals_result['val_67'])}</td></tr>
            <tr><th>المخاطر العملياتية المرجحة</th><td class="bold">{format_val(vals_result['val_finallll'])}</td><td>{format_val(vals_result['val_13'])}</td><td>{format_val(vals_result['val_35'])}</td><td>{format_val(vals_result['val_68'])}</td></tr>
            <tr><th>مخاطر السوق المرجحة</th><td class="bold">{format_val(vals_result['val_finalllll2'])}</td><td>{format_val(vals_result['val_14'])}</td><td>{format_val(vals_result['val_36'])}</td><td>{format_val(vals_result['val_69'])}</td></tr>
            <tr><th>مجموع المخاطر المرجحة</th><td class="bold">{format_val(total_h)}</td><td>{format_val(somme_val)}</td><td>{format_val(somme_val_3x)}</td><td>{format_val(somme_val_f)}</td></tr>
            <tr> <th colspan="5" style="text-align: center;">معامل الملاءة 9,5%</th></tr>
            <tr>
                <th>الحالي</th>
                {td_color(val_oo, bold=True)}
                {td_color(val_ii)}
                {td_color(val_cc)}
                {td_color(val_tt)}
            </tr>
            <tr> <th colspan="5" style="text-align: center;">معامل الملاءة 7%</th></tr>
        </table>

        <h2>نسبة التغير بين الفترتين</h2>
        <table>
            <tr>
                <th>المؤشر</th>
                <th>مارس 2025</th>
                <th>ديسمبر 2024</th>
                <th>النسبة المئوية للتغير</th>
            </tr>
            <tr>
                <td>الأموال الخاصة القاعدية</td>
                <td>{format_val(vals_result['val_final'])}</td>
                <td>{format_val(vals_dataset['val_g4'])}</td>
                <td class="result">{variations['variation']}%</td>
            </tr>
            <tr>
                <td>الأموال الخاصة القانونية</td>
                <td>{format_val(vals_result['val_finall'])}</td>
                <td>{format_val(vals_dataset['val_g5'])}</td>
                <td class="result">{variations['variationn']}%</td>
            </tr>
            <tr>
                <td>مخاطر القرض المرجحة</td>
                <td>{format_val(vals_result['val_finalll'])}</td>
                <td>{format_val(vals_dataset['val_g6'])}</td>
                <td class="result">{variations['variationnn']}%</td>
            </tr>
            <tr>
                <td>المخاطر العملياتية المرجحة</td>
                <td>{format_val(vals_result['val_finallll'])}</td>
                <td>{format_val(vals_dataset['val_g7'])}</td>
                <td class="result">{variations['variationnnn']}%</td>
            </tr>
            <tr>
                <td>مخاطر السوق المرجحة</td>
                <td>{format_val(vals_result['val_finalllll2'])}</td>
                <td>{format_val(vals_dataset['val_g8'])}</td>
                <td class="result">{variations['variationnnnn']}%</td>
            </tr>
            <tr>
                <td>مجموع المخاطر المرجحة</td>
                <td>{format_val(val_h9)}</td>
                <td>{format_val(val_g9)}</td>
                <td class="result">{variations['variationnnnnn']}%</td>
            </tr>
        </table>

        <h2>مقارنة القيم بين ديسمبر ومارس</h2>
        <div style="text-align: center;">
            <img src="data:image/png;base64,{image_base64}" alt="رسم بياني للمقارنة" style="max-width: 90%; height: auto;">
        </div>
    </body>
    </html>
    """

    return html_content

if __name__ == "__main__":
    html = generate_report(
        scenario="تعثر اكبر تمويل ممنوح",
        path_dataset="static/dataset.xlsx",
        path_resulttt="static/resulttt.xlsx"
    )
    
    with open("rapport_stress_test.html", "w", encoding="utf-8") as f:
        f.write(html)

    print("✅ Rapport généré : rapport_stress_test.html")
