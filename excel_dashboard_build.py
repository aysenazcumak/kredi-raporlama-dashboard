import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

df = pd.read_csv("gercek_kredi_verisi.csv")

wb = Workbook()

# =========================================================
# SHEET 1: VERİ (ham veri)
# =========================================================
ws_veri = wb.active
ws_veri.title = "Veri"

kolonlar = list(df.columns)
for c, ad in enumerate(kolonlar, start=1):
    hucre = ws_veri.cell(row=1, column=c, value=ad)
    hucre.font = Font(bold=True, name="Arial", color="FFFFFF")
    hucre.fill = PatternFill("solid", fgColor="4C72B0")

for r, row in enumerate(df.itertuples(index=False), start=2):
    for c, deger in enumerate(row, start=1):
        ws_veri.cell(row=r, column=c, value=deger).font = Font(name="Arial", size=10)

son_satir = len(df) + 1  # veri satırının son satırı (1. satır başlık)
ws_veri.freeze_panes = "A2"
for c in range(1, len(kolonlar) + 1):
    ws_veri.column_dimensions[get_column_letter(c)].width = 14

# kolon harflerini isimle eşleştir (formüllerde kullanmak için)
kolon_harfi = {ad: get_column_letter(i + 1) for i, ad in enumerate(kolonlar)}

# =========================================================
# SHEET 2: DASHBOARD (özet tablolar + formüller + grafikler)
# =========================================================
ws = wb.create_sheet("Dashboard")
ws.sheet_view.showGridLines = False

baslik_font = Font(bold=True, size=16, name="Arial", color="1F1F1F")
alt_baslik_font = Font(bold=True, size=12, name="Arial", color="4C72B0")
tablo_baslik_font = Font(bold=True, name="Arial", color="FFFFFF")
tablo_baslik_fill = PatternFill("solid", fgColor="4C72B0")
normal_font = Font(name="Arial", size=10)
ince_kenarlik = Border(*[Side(style="thin", color="D9D9D9")] * 4)

ws["B2"] = "Kredi Geri Ödeme Analizi — Raporlama Dashboard"
ws["B2"].font = baslik_font
ws["B3"] = "Kaggle Playground Series S5E11 veri seti — 20.000 kayıt"
ws["B3"].font = Font(italic=True, size=10, name="Arial", color="777777")

# ---- TABLO 1: Kredi Puanı Aralığına Göre Geri Ödeme Oranı ----
ws["B5"] = "Kredi Puanı Aralığına Göre Geri Ödeme Oranı"
ws["B5"].font = alt_baslik_font

basliklar1 = ["Aralık", "Alt Sınır", "Üst Sınır", "Kişi Sayısı", "Geri Ödeme Oranı"]
for i, b in enumerate(basliklar1):
    hucre = ws.cell(row=6, column=2 + i, value=b)
    hucre.font = tablo_baslik_font
    hucre.fill = tablo_baslik_fill

araliklar = [("300-500", 300, 500), ("500-600", 500, 600),
             ("600-700", 600, 700), ("700-850", 700, 850)]

cs = kolon_harfi["credit_score"]
lp = kolon_harfi["loan_paid_back"]

for i, (etiket, alt, ust) in enumerate(araliklar):
    satir = 7 + i
    ws.cell(row=satir, column=2, value=etiket).font = normal_font
    ws.cell(row=satir, column=3, value=alt).font = normal_font
    ws.cell(row=satir, column=4, value=ust).font = normal_font
    # Kişi sayısı: COUNTIFS
    ws.cell(row=satir, column=5,
             value=f'=COUNTIFS(Veri!{cs}2:{cs}{son_satir},">="&C{satir},Veri!{cs}2:{cs}{son_satir},"<"&D{satir})').font = normal_font
    # Geri ödeme oranı: AVERAGEIFS
    ws.cell(row=satir, column=6,
             value=f'=AVERAGEIFS(Veri!{lp}2:{lp}{son_satir},Veri!{cs}2:{cs}{son_satir},">="&C{satir},Veri!{cs}2:{cs}{son_satir},"<"&D{satir})').font = normal_font
    ws.cell(row=satir, column=6).number_format = "0.0%"

for col in "BCDEF":
    for row in range(6, 11):
        ws[f"{col}{row}"].border = ince_kenarlik

# ---- TABLO 2: İstihdam Durumuna Göre Geri Ödeme Oranı ----
ws["B13"] = "İstihdam Durumuna Göre Geri Ödeme Oranı"
ws["B13"].font = alt_baslik_font

basliklar2 = ["İstihdam Durumu", "Kişi Sayısı", "Geri Ödeme Oranı"]
for i, b in enumerate(basliklar2):
    hucre = ws.cell(row=14, column=2 + i, value=b)
    hucre.font = tablo_baslik_font
    hucre.fill = tablo_baslik_fill

istihdam_durumlari = ["Retired", "Employed", "Self-employed", "Student", "Unemployed"]
es = kolon_harfi["employment_status"]

for i, durum in enumerate(istihdam_durumlari):
    satir = 15 + i
    ws.cell(row=satir, column=2, value=durum).font = normal_font
    ws.cell(row=satir, column=3,
             value=f'=COUNTIF(Veri!{es}2:{es}{son_satir},B{satir})').font = normal_font
    ws.cell(row=satir, column=4,
             value=f'=AVERAGEIFS(Veri!{lp}2:{lp}{son_satir},Veri!{es}2:{es}{son_satir},B{satir})').font = normal_font
    ws.cell(row=satir, column=4).number_format = "0.0%"

for col in "BCD":
    for row in range(14, 20):
        ws[f"{col}{row}"].border = ince_kenarlik

# ---- TABLO 3: Kredi Amacına Göre Ortalama Kredi Miktarı ve Geri Ödeme Oranı ----
ws["H5"] = "Kredi Amacına Göre Özet"
ws["H5"].font = alt_baslik_font

basliklar3 = ["Kredi Amacı", "Kişi Sayısı", "Ort. Kredi Miktarı", "Geri Ödeme Oranı"]
for i, b in enumerate(basliklar3):
    hucre = ws.cell(row=6, column=8 + i, value=b)
    hucre.font = tablo_baslik_font
    hucre.fill = tablo_baslik_fill

amaclar = ["Home", "Business", "Other", "Debt consolidation", "Car", "Vacation", "Medical", "Education"]
lpur = kolon_harfi["loan_purpose"]
la = kolon_harfi["loan_amount"]

for i, amac in enumerate(amaclar):
    satir = 7 + i
    ws.cell(row=satir, column=8, value=amac).font = normal_font
    ws.cell(row=satir, column=9,
             value=f'=COUNTIF(Veri!{lpur}2:{lpur}{son_satir},H{satir})').font = normal_font
    ws.cell(row=satir, column=10,
             value=f'=AVERAGEIFS(Veri!{la}2:{la}{son_satir},Veri!{lpur}2:{lpur}{son_satir},H{satir})').font = normal_font
    ws.cell(row=satir, column=10).number_format = "#,##0"
    ws.cell(row=satir, column=11,
             value=f'=AVERAGEIFS(Veri!{lp}2:{lp}{son_satir},Veri!{lpur}2:{lpur}{son_satir},H{satir})').font = normal_font
    ws.cell(row=satir, column=11).number_format = "0.0%"

for col in "HIJK":
    for row in range(6, 15):
        ws[f"{col}{row}"].border = ince_kenarlik

# genel toplam / genel ortalama (özet kutusu)
ws["B22"] = "Genel Özet"
ws["B22"].font = alt_baslik_font
ws["B23"] = "Toplam Kayıt Sayısı"
ws["C23"] = f"=COUNTA(Veri!A2:A{son_satir})"
ws["B24"] = "Genel Geri Ödeme Oranı"
ws["C24"] = f"=AVERAGE(Veri!{lp}2:{lp}{son_satir})"
ws["C24"].number_format = "0.0%"
ws["B25"] = "Ortalama Kredi Puanı"
ws["C25"] = f"=AVERAGE(Veri!{cs}2:{cs}{son_satir})"
ws["C25"].number_format = "0"
for r in [23, 24, 25]:
    ws[f"B{r}"].font = normal_font
    ws[f"C{r}"].font = Font(bold=True, name="Arial")

# column widths
for col, width in zip("ABCDEFGHIJK", [3, 20, 12, 12, 12, 16, 3, 18, 12, 16, 16]):
    ws.column_dimensions[col].width = width

# =========================================================
# GRAFİKLER
# =========================================================
# Grafik 1: Kredi puanı aralığına göre geri ödeme oranı (bar chart)
chart1 = BarChart()
chart1.title = "Kredi Puanı Aralığına Göre Geri Ödeme Oranı"
chart1.y_axis.title = "Geri Ödeme Oranı"
chart1.x_axis.title = "Kredi Puanı Aralığı"
veri_ref1 = Reference(ws, min_col=6, min_row=6, max_row=10)
kategori_ref1 = Reference(ws, min_col=2, min_row=7, max_row=10)
chart1.add_data(veri_ref1, titles_from_data=True)
chart1.set_categories(kategori_ref1)
chart1.width = 12
chart1.height = 7
ws.add_chart(chart1, "B28")

# Grafik 2: İstihdam durumuna göre geri ödeme oranı
chart2 = BarChart()
chart2.title = "İstihdam Durumuna Göre Geri Ödeme Oranı"
chart2.y_axis.title = "Geri Ödeme Oranı"
chart2.x_axis.title = "İstihdam Durumu"
veri_ref2 = Reference(ws, min_col=4, min_row=14, max_row=19)
kategori_ref2 = Reference(ws, min_col=2, min_row=15, max_row=19)
chart2.add_data(veri_ref2, titles_from_data=True)
chart2.set_categories(kategori_ref2)
chart2.width = 12
chart2.height = 7
ws.add_chart(chart2, "H17")

wb.save("kredi_raporlama_dashboard.xlsx")
print("Excel dashboard oluşturuldu: kredi_raporlama_dashboard.xlsx")
