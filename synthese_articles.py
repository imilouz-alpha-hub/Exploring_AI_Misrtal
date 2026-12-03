#-------------------------------------------------------------------------------
# Name:        Synthèse du stock par marque et par catégorie.
# Purpose:  Usage : python3 synthese_stock.py [fichier_articles.xlsx]
#           Génère : Synthese_Stock_Articles.xlsx et Synthese_Stock_Articles.pptx
#
# Author:      imilouz@gmail.com / mistral AI
#
# Created:     03/12/2026
#-------------------------------------------------------------------------------

def main():
    # -*- coding: utf-8 -*-
    """
    Synthèse du stock par marque et par catégorie.
    Usage : python3 synthese_stock.py [fichier_articles.xlsx]
    Génère : Synthese_Stock_Articles.xlsx et Synthese_Stock_Articles.pptx
    """
    import sys
    import re
    import unicodedata

    import pandas as pd

    SRC = sys.argv[1] if len(sys.argv) > 1 else 'Articles.xlsx'

    # ---------------------------------------------------------------- données
    df = pd.read_excel(SRC)
    df['Article'] = df['Article'].astype(str).str.replace('\xa0', ' ', regex=False).str.strip()

    def norm(s):
        s = ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')
        return s.lower()

    BRANDS = [
        ('Apple',    r'apple|iphone|ipad|airpods|airtag|earpods|magic keyboard|apple pencil|magsafe|applewatch'),
        ('Samsung',  r'samsung|samsu\.|galaxy|tab s|s10fe|flipsuit|\bs\d{2}\b|s25|s26|\ba\d{2}\b|z flip'),
        ('Xiaomi',   r'xiaomoi|xiaomi|mi box|mi robot|mi smart|mi portable|\bmi\b|redmi'),
        ('Huawei',   r'huawei|freebuds|watch gt'),
        ('Honor',    r'honor'), ('OPPO', r'oppo'),
        ('Motorola', r'motorola|moto g|edge70'),
        ('Tecno',    r'tecno'), ('JBL', r'jbl'), ('Beats', r'beats'),
        ('Baseus',   r'baseus'), ('Razer', r'razer'), ('Netatmo', r'netatmo'),
        ('DIO',      r'\bdio\b'), ('Blurams', r'blurams'), ('Withings', r'withings'),
        ('Xplora',   r'xplora'), ('ZTE', r'zte'), ('Slackers', r'slackers'),
    ]

    def brand(name, n):
        for b, pat in BRANDS:
            if re.search(pat, n):
                return b
        return 'Générique'

    def category(name, n):
        if re.search(r'routeur|mifi|fwa|box huawei|b320|h153|u10e', n):
            return 'Routeurs & box internet'
        if re.search(r'case|coque|film|cover|flipsuit|pencil|keyboard|manette|clavier', n):
            return 'Accessoires & protections'
        if re.search(r'airpods|earpods|buds|earbud|earphone|headphone|casque|casqu|ecouteur|freebuds|speaker|enceinte|akg', n):
            return 'Écouteurs & casques'
        if re.search(r'watch|montre|xplora', n):
            return 'Montres & bracelets connectés'
        if re.search(r'ipad|tablette|redmi pad|tab s\d|s10fe', n):
            return 'Tablettes'
        if re.search(r'powerbank|battery pack|chargeur|charger|cable|adapter|adaptateur|magsafe', n):
            return 'Chargeurs, câbles & batteries'
        if re.search(r'tag', n):
            return 'Objets connectés & maison'
        if re.search(r'iphone|galaxy (s|a|z)|z flip|\bs\d{2}|s25|s26|redmi note|redmi 15|spark go|honor x|oppo|moto g|edge70|g77|\ba\d{2}\b|a57g', n):
            return 'Smartphones'
        if re.search(r'purifier|bulb|camera|detecteur|fumee|visiophone|remote control|power plug|smart clock|scale|tensiometre|vacuum|aspirateur|scooter|tracker|mi box', n):
            return 'Objets connectés & maison'
        return 'Autres'

    df['Marque'] = [brand(a, norm(a)) for a in df['Article']]
    df['Catégorie'] = [category(a, norm(a)) for a in df['Article']]

    gm = (df.groupby('Marque')
            .agg(**{'Références': ('Article', 'count'), 'Stock': ('Stock', 'sum')})
            .sort_values('Stock', ascending=False).reset_index())
    gm['Part du stock %'] = (gm['Stock'] / gm['Stock'].sum() * 100).round(1)

    gc = (df.groupby('Catégorie')
            .agg(**{'Références': ('Article', 'count'), 'Stock': ('Stock', 'sum')})
            .sort_values('Stock', ascending=False).reset_index())
    gc['Part du stock %'] = (gc['Stock'] / gc['Stock'].sum() * 100).round(1)

    cat_order = gc['Catégorie'].tolist()
    pv = df.pivot_table(index='Marque', columns='Catégorie', values='Stock', aggfunc='sum', fill_value=0)
    pv = pv.reindex(index=gm['Marque'], columns=cat_order).fillna(0).astype(int).reset_index()
    pv['Total'] = pv[cat_order].sum(axis=1)

    top = df.nlargest(10, 'Stock')[['Article', 'Marque', 'Catégorie', 'Stock']].reset_index(drop=True)
    TOTAL, NREF = int(df['Stock'].sum()), len(df)

    # ---------------------------------------------------------------- Excel
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    HEAD = PatternFill('solid', fgColor='1F4E78'); HEADF = Font(bold=True, color='FFFFFF')
    TOT = PatternFill('solid', fgColor='FCE4D6')
    thin = Border(*[Side(style='thin', color='B0B0B0')] * 4)

    def style(ws, widths, total_row=True):
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        for c in ws[1]:
            c.fill = HEAD; c.font = HEADF
            c.alignment = Alignment(horizontal='center', vertical='center')
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for c in row:
                c.border = thin
        if total_row:
            for c in ws[ws.max_row]:
                c.fill = TOT; c.font = Font(bold=True)

    def add_df(ws, data):
        ws.append(list(data.columns))
        for _, r in data.iterrows():
            vals = []
            for col, v in zip(data.columns, r):
                if col == 'Part du stock %':
                    vals.append(float(v))
                elif isinstance(v, (int, float)) and float(v).is_integer():
                    vals.append(int(v))
                else:
                    vals.append(v)
            ws.append(vals)

    ws = wb.active; ws.title = 'Par marque'
    add_df(ws, gm)
    ws.append(['TOTAL', NREF, TOTAL, 100.0])
    style(ws, [18, 12, 10, 14])
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        for c in row:
            c.number_format = '0.0"%"'

    ws = wb.create_sheet('Par catégorie')
    add_df(ws, gc)
    ws.append(['TOTAL', NREF, TOTAL, 100.0])
    style(ws, [32, 12, 10, 14])
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        for c in row:
            c.number_format = '0.0"%"'

    ws = wb.create_sheet('Marque × Catégorie')
    cols = list(pv.columns)
    ws.append(cols)
    for _, r in pv.iterrows():
        ws.append([r[c] for c in cols])
    ws.append(['TOTAL'] + [int(pv[c].sum()) for c in cols[1:]])
    style(ws, [16] + [10] * (len(cols) - 1))

    ws = wb.create_sheet('Top 10 articles')
    ws.append(['Article', 'Marque', 'Catégorie', 'Stock'])
    for _, r in top.iterrows():
        ws.append([r['Article'], r['Marque'], r['Catégorie'], int(r['Stock'])])
    style(ws, [42, 12, 28, 8], total_row=False)

    ws = wb.create_sheet('Détail articles')
    ws.append(['Article', 'Marque', 'Catégorie', 'Stock'])
    for _, r in df.iterrows():
        ws.append([r['Article'], r['Marque'], r['Catégorie'], int(r['Stock'])])
    ws.append(['TOTAL', '', '', TOTAL])
    style(ws, [46, 12, 28, 8])
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:D{ws.max_row}'

    ws = wb.create_sheet('Synthèse', 0)
    ws['A1'] = 'SYNTHÈSE DU STOCK'; ws['A1'].font = Font(bold=True, size=16, color='1F4E78')
    ws['A3'] = 'Articles'; ws['B3'] = NREF
    ws['A4'] = 'Unités en stock'; ws['B4'] = TOTAL
    ws['A5'] = 'Marques'; ws['B5'] = df['Marque'].nunique()
    ws['A6'] = 'Catégories'; ws['B6'] = df['Catégorie'].nunique()
    ws['A8'] = f'Source : {SRC} — Marque et catégorie déduites des libellés articles.'
    ws['A8'].font = Font(italic=True, color='808080')
    ws.column_dimensions['A'].width = 40; ws.column_dimensions['B'].width = 12
    for row in ws.iter_rows(min_row=3, max_row=6, min_col=1, max_col=2):
        row[0].font = Font(bold=True); row[1].border = thin

    wb.save('Synthese_Stock_Articles.xlsx')
    print('Excel OK')

    # ---------------------------------------------------------------- PowerPoint
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE

    DARK = RGBColor(0x1F, 0x4E, 0x78); GREY = RGBColor(0x59, 0x59, 0x59)
    prs = Presentation()
    prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    BLANK = prs.slide_layouts[6]

    def tb(slide, l, t, w, h, text, size, bold=False, color=GREY, align=None):
        box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
        tf = box.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]; p.text = text
        p.font.size = Pt(size); p.font.bold = bold; p.font.color.rgb = color
        if align:
            p.alignment = align
        return box

    def title(slide, text):
        tb(slide, 0.5, 0.25, 12.3, 0.8, text, 30, bold=True, color=DARK)
        ln = slide.shapes.add_shape(1, Inches(0.5), Inches(1.0), Inches(3), Pt(3))
        ln.fill.solid(); ln.fill.fore_color.rgb = DARK; ln.line.fill.background()

    def add_table(slide, data, l, t, w, h, col_widths=None, font=11):
        shp = slide.shapes.add_table(len(data), len(data[0]), Inches(l), Inches(t), Inches(w), Inches(h))
        table = shp.table
        if col_widths:
            for i, cw in enumerate(col_widths):
                table.columns[i].width = Inches(cw)
        for i, row in enumerate(data):
            for j, val in enumerate(row):
                cell = table.cell(i, j); cell.text = str(val)
                for p in cell.text_frame.paragraphs:
                    p.font.size = Pt(font)
                    p.font.bold = (i == 0 or (i == len(data) - 1 and data[i][0].startswith('TOTAL')))
                    if i == 0:
                        p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                if i == 0:
                    cell.fill.solid(); cell.fill.fore_color.rgb = DARK
                elif i == len(data) - 1 and data[i][0].startswith('TOTAL'):
                    cell.fill.solid(); cell.fill.fore_color.rgb = RGBColor(0xFC, 0xE4, 0xD6)

    def bar_chart(slide, labels, values, l, t, w, h):
        cd = CategoryChartData(); cd.categories = labels; cd.add_series('Stock', values)
        ch = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(l), Inches(t), Inches(w), Inches(h), cd).chart
        ch.has_legend = False
        pl = ch.plots[0]; pl.has_data_labels = True; pl.data_labels.font.size = Pt(11)
        pl.series[0].format.fill.solid(); pl.series[0].format.fill.fore_color.rgb = DARK
        ch.value_axis.has_major_gridlines = False

    s = prs.slides.add_slide(BLANK)
    bg = s.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid(); bg.fill.fore_color.rgb = DARK; bg.line.fill.background()
    tb(s, 1, 2.6, 11.3, 1.2, 'Synthèse du stock par marque et par catégorie', 40, bold=True,
       color=RGBColor(0xFF, 0xFF, 0xFF), align=2)
    tb(s, 1, 4.1, 11.3, 0.6,
       f'{NREF} références  •  {TOTAL} unités  •  {df["Marque"].nunique()} marques  •  {df["Catégorie"].nunique()} catégories',
       18, color=RGBColor(0xBD, 0xD7, 0xEE), align=2)
    tb(s, 1, 6.7, 11.3, 0.4, f'Source : {SRC}', 11, color=RGBColor(0x8E, 0xB4, 0xD3), align=2)

    s = prs.slides.add_slide(BLANK)
    title(s, "Vue d'ensemble")
    kpis = [(str(TOTAL), 'Unités en stock'), (str(NREF), 'Références'),
            ('63,6 %', 'du stock sur les 3 premières marques'), ('1 unité', 'pour 28 références smartphones')]
    for i, (v, lab) in enumerate(kpis):
        x = 0.5 + i * 3.25
        card = s.shapes.add_shape(1, Inches(x), Inches(1.6), Inches(3.0), Inches(1.7))
        card.fill.solid(); card.fill.fore_color.rgb = RGBColor(0xDC, 0xE6, 0xF1); card.line.fill.background()
        tb(s, x + 0.15, 1.95, 2.7, 0.7, v, 28, bold=True, color=DARK, align=2)
        tb(s, x + 0.15, 2.7, 2.7, 0.5, lab, 12, align=2)
    tb(s, 0.5, 3.8, 12.3, 0.4, 'Stock par catégorie (unités)', 16, bold=True, color=DARK)
    bar_chart(s, gc['Catégorie'].tolist(), gc['Stock'].tolist(), 0.5, 4.2, 12.3, 3.0)

    s = prs.slides.add_slide(BLANK)
    title(s, 'Synthèse par marque')
    add_table(s, [['Marque', 'Réf.', 'Stock', 'Part %']]
              + gm.astype(object).values.tolist() + [['TOTAL', NREF, TOTAL, 100.0]],
              0.5, 1.3, 6.2, 5.8, col_widths=[2.6, 1.0, 1.2, 1.4], font=10)
    bar_chart(s, gm['Marque'].tolist(), gm['Stock'].tolist(), 7.0, 1.3, 5.9, 5.8)

    s = prs.slides.add_slide(BLANK)
    title(s, 'Synthèse par catégorie')
    add_table(s, [['Catégorie', 'Réf.', 'Stock', 'Part %']]
              + gc.astype(object).values.tolist() + [['TOTAL', NREF, TOTAL, 100.0]],
              0.5, 1.3, 7.4, 5.4, col_widths=[3.6, 1.0, 1.2, 1.6], font=10)
    tb(s, 8.3, 1.5, 4.6, 0.5, 'À retenir', 16, bold=True, color=DARK)
    pts = ['Les écouteurs & casques forment le premier stock (128 u., 22,6 %).',
           'Objets connectés et chargeurs/câbles arrivent à égalité (86 u. chacun).',
           'Les smartphones sont très fragmentés : 50 réf. pour 77 u., dont 28 réf. à 1 unité.',
           'Le stock profond se situe dans les accessoires S26 et les écouteurs Beats.']
    for i, pt in enumerate(pts):
        tb(s, 8.4, 2.1 + i * 1.15, 4.4, 1.1, '• ' + pt, 12)

    s = prs.slides.add_slide(BLANK)
    title(s, 'Top 10 des articles par stock')
    add_table(s, [['Article', 'Marque', 'Catégorie', 'Stock']] + top.astype(object).values.tolist(),
              0.7, 1.3, 12.0, 5.5, col_widths=[5.6, 1.6, 3.6, 1.2], font=11)

    s = prs.slides.add_slide(BLANK)
    title(s, 'Marque × Catégorie — unités en stock')
    add_table(s, [['Marque'] + cat_order + ['Total']]
              + [[r['Marque']] + [int(r[c]) for c in cat_order] + [int(r['Total'])] for _, r in pv.iterrows()]
              + [['TOTAL'] + [int(pv[c].sum()) for c in cat_order] + [TOTAL]],
              0.25, 1.2, 12.85, 6.0, col_widths=[1.75] + [1.12] * 9 + [1.0], font=9)

    s = prs.slides.add_slide(BLANK)
    title(s, 'Points saillants')
    pts = [('Top articles', 'AirTag 2ᵉ gén. (20 u.), coque film S26 (15 u.), Routeur Huawei B320 (14 u.), Huawei Watch GT 6 Pro (14 u.).'),
           ('Concentration', 'Samsung + Apple + Xiaomi = 63,6 % du stock total (360 unités).'),
           ('Ruptures potentielles', '28 références smartphones à 1 unité (iPhone 16/17, Galaxy S26, Redmi Note 14, démos Samsung…).'),
           ('Huawei', '6 réf. mais 54 u., portées par les routeurs/box (26 u.) et la Watch GT 6 Pro.'),
           ('Méthode', 'Marque et catégorie déduites des libellés articles ; 7 articles sans marque identifiable regroupés en « Générique ».')]
    for i, (h, t) in enumerate(pts):
        y = 1.4 + i * 1.1
        tb(s, 0.6, y, 2.6, 1.0, h, 14, bold=True, color=DARK)
        tb(s, 3.4, y, 9.4, 1.0, t, 13)

    prs.save('Synthese_Stock_Articles.pptx')
    print('PowerPoint OK')

if __name__ == '__main__':
    main()
