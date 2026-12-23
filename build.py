"""Pale freze hattı sorun takip Excel'ini oluşturur."""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

OUT = "/Users/efeyaltirikli/Documents/IS/PALE_FREZE_SORUN_TAKIP/Pale_Freze_Sorun_Takip.xlsx"
N_KAYIT = 1000      # Sorun Kayıt satır sayısı
N_BAKIM = 500
N_TEZGAH = 60
N_LISTE = 60
N_PARCA_KOLON = 25

F = "Arial"
NAVY = "1F3864"
GREY_HDR = "7F7F7F"
AUTO_FILL = PatternFill("solid", fgColor="F2F2F2")
WHITE = PatternFill("solid", fgColor="FFFFFF")
thin = Side(style="thin", color="D9D9D9")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def fill(c): return PatternFill("solid", fgColor=c, bgColor=c)
def font(**k): return Font(name=F, **{"size": 10, **k})

def header(ws, row, col, text, color=NAVY, width=None):
    c = ws.cell(row=row, column=col, value=text)
    c.font = font(bold=True, color="FFFFFF")
    c.fill = fill(color)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
    if width:
        ws.column_dimensions[c.column_letter].width = width
    return c

def title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = font(bold=True, size=14, color=NAVY)
    ws["A2"] = sub
    ws["A2"].font = font(italic=True, color="595959")
    ws.sheet_view.showGridLines = False

def style_range(ws, r1, r2, c1, c2, auto=False, numfmt=None, wrap=False, center=False):
    for r in range(r1, r2 + 1):
        for cidx in range(c1, c2 + 1):
            c = ws.cell(row=r, column=cidx)
            c.font = font(color="404040" if auto else "000000")
            c.fill = AUTO_FILL if auto else WHITE
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=wrap,
                                    horizontal="center" if center else None)
            if numfmt:
                c.number_format = numfmt

def add_list_dv(ws, rng, name, prompt=None):
    dv = DataValidation(type="list", formula1=f"={name}", allow_blank=True)
    dv.error = "Listeden seçin. Yeni değer gerekiyorsa önce 'Listeler' sayfasına ekleyin."
    dv.errorTitle = "Listede yok"
    dv.showErrorMessage = True
    if prompt:
        dv.prompt = prompt
        dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add(rng)

def add_date_dv(ws, rng):
    dv = DataValidation(type="date", operator="greaterThan", formula1="DATE(2020,1,1)", allow_blank=True)
    dv.error = "Tarih girin (örn. 23.12.2026)."
    dv.errorTitle = "Geçersiz tarih"
    dv.showErrorMessage = True
    ws.add_data_validation(dv)
    dv.add(rng)

wb = Workbook()

# ---------------------------------------------------------------- Listeler
L = wb.active
L.title = "Listeler"
lists = {
    "Sorun Kategorisi": ["Tırlama", "Yüzey kalitesi", "Profil ret", "Thk ret", "Takım kırılması",
                          "Takım aşınması", "Çarpma/Program Error", "Parametre Hatası",
                          "Fikstür/bağlama problemi", "Malzeme problemi", "Makine arızası", "Diğer"],
    "Operasyon": ["OP70-CSM", "OP70-Drill Point", "OP80-Semi Finish", "OP80-Finish", "OP80-PSM",
                  "OP80-Fillet Finish", "OP80-Platform", "OP80-Squaler", "OP80-CC Yüzey",
                  "OP80-CV Yüzey", "OP80-Root Collar", "OP80-LE", "OP80-TE", "OP80-Tip"],
    "Parça": ["Leap-Stage-1", "Leap-Stage-2", "Leap-Stage-3/4", "Leap-Stage-5", "T700-Stage-1",
              "T700-Stage-2", "T700-Stage-3/4", "T700-Stage-5", "T700-Impeller", "CT7-Impeller",
              "PP20-Stage-1"],
    "Kişi (Bildiren / Sorumlu)": ["Sercan Güneş", "Efe Yaltırıklı", "Ömer Özer", "Bakım", "B1000 Şef"],
    "Öncelik": ["Yüksek", "Orta", "Düşük"],
    "Durum": ["Açık", "Çalışma Başladı", "Takip ediliyor", "Çözüldü"],
    "Tezgah Durumu": ["Çalışıyor", "Kısıtlı çalışıyor", "Arızalı", "Bakımda"],
    "Bakım Türü": ["Periyodik bakım", "Arıza onarımı", "Spindle", "Kalibrasyon / ölçüm", "Diğer"],
    "Kabiliyet": ["Evet", "Hayır", "Şartlı"],
}
names = ["L_Kategori", "L_Operasyon", "L_Parca", "L_Kisi", "L_Oncelik", "L_Durum",
         "L_TezgahDurum", "L_BakimTuru", "L_Kabiliyet"]
title(L, "Listeler", "Açılır listelerin kaynağı. Yeni değer = sütunun altındaki ilk boş hücreye yazın; "
      "her yerde otomatik çıkar. Araya satır eklemeyin, silmeyin; yeni değeri en alta ekleyin.")
HR = 4
for i, ((head, items), nm) in enumerate(zip(lists.items(), names), start=1):
    header(L, HR, i, head, width=26)
    style_range(L, HR + 1, HR + N_LISTE, i, i)
    for j, v in enumerate(items):
        L.cell(row=HR + 1 + j, column=i, value=v)
    col = L.cell(row=1, column=i).column_letter
    ref = (f"OFFSET(Listeler!${col}${HR+1},0,0,"
           f"MAX(1,COUNTA(Listeler!${col}${HR+1}:${col}${HR+N_LISTE})),1)")
    wb.defined_names[nm] = DefinedName(nm, attr_text=ref)
L.cell(row=3, column=8, value="Kabiliyet sabit liste; değiştirmeyin.").font = font(italic=True, color="7F7F7F", size=9)
L.freeze_panes = "A5"

# ---------------------------------------------------------------- Tezgah Durumu (tezgah ana listesi burada)
T = wb.create_sheet("Tezgah Durumu", 0)
machines = ["10371 GOMILL-10", "10380 GOMILL-11", "10383 GOMILL-12", "10384 GOMILL-13",
            "10392 GOMILL-14", "10457 GOMILL-15", "10458 GOMILL-16", "10459 GOMILL-17",
            "10460 GOMILL-18", "10504 GOMILL-19", "10505 GOMILL-20", "10506 GOMILL-21",
            "10507 GOMILL-22", "10834 GOMILL-23", "10330 GOMILL-3", "10331 GOMILL-4",
            "10325 GOMILL-5", "10297 GOMILL-6", "10324 GOMILL-7", "10326 GOMILL-8",
            "10327 GOMILL-9", "10299 MAKINO-1", "10359 MAKINO-2", "10469 MAKINO-3",
            "10470 MAKINO-4", "10548 MAKINO-5", "10549 MAKINO-6", "10550 MAKINO-7"]
# ---------------------------------------------------------------- Sorun Kayıt
S = wb.create_sheet("Sorun Kayıt", 0)
B = wb.create_sheet("Bakım Kayıt", 2)
O = wb.create_sheet("Özet", 1)

R0 = 5  # ilk veri satırı (Sorun / Tezgah / Bakım)
RS_END = R0 + N_KAYIT - 1
SK = "'Sorun Kayıt'!"
def skcol(c): return f"{SK}${c}${R0}:${c}${RS_END}"

title(S, "Pale Freze Hattı – Sorun Kayıt",
      "Beyaz hücreler girilir (çoğu açılır listeden seçilir). Gri sütunlar otomatik hesaplanır, dokunmayın. "
      "Yeni kayıt = ilk boş satır; Kayıt No kendiliğinden gelir.")
cols = [  # (başlık, genişlik, tür)  tür: in / auto / date / list:<name>
    ("Kayıt No", 8, "auto"), ("Tarih", 11, "date"), ("Bildiren", 15, "list:L_Kisi"),
    ("Tezgah", 17, "list:L_Tezgah"), ("Parça", 15, "list:L_Parca"), ("Operasyon", 17, "list:L_Operasyon"),
    ("Takım / Holder", 13, "in"), ("Sorun Kategorisi", 20, "list:L_Kategori"),
    ("Sorun Açıklaması", 34, "wrap"),
    ("Öncelik", 9, "list:L_Oncelik"), ("Sorumlu", 15, "list:L_Kisi"), ("Hedef Tarih", 11, "date"),
    ("Durum", 15, "list:L_Durum"),
    ("Kök Neden", 26, "wrap"), ("Aksiyon / Çözüm", 30, "wrap"), ("Kapanış Tarihi", 11, "date"),
    ("Açık Gün", 8, "auto"), ("Gecikme", 10, "auto"), ("Notlar", 24, "wrap"),
]
groups = [("1 · SORUN NE?", 1, 9, "2F5597"), ("2 · KİM, NE ZAMANA?", 10, 13, "C55A11"),
          ("3 · ÇÖZÜM", 14, 16, "548235"), ("OTOMATİK", 17, 18, GREY_HDR), ("", 19, 19, NAVY)]
for text, c1, c2, color in groups:
    S.merge_cells(start_row=3, start_column=c1, end_row=3, end_column=c2)
    header(S, 3, c1, text, color=color)
    for cc in range(c1, c2 + 1):
        S.cell(row=3, column=cc).fill = fill(color); S.cell(row=3, column=cc).border = BORDER
for i, (h, w, kind) in enumerate(cols, start=1):
    header(S, 4, i, h, color=GREY_HDR if kind == "auto" else NAVY, width=w)
    letter = S.cell(row=4, column=i).column_letter
    rng = f"{letter}{R0}:{letter}{RS_END}"
    style_range(S, R0, RS_END, i, i, auto=(kind == "auto"),
                numfmt="dd.mm.yyyy" if kind == "date" else None,
                wrap=(kind == "wrap"), center=kind in ("auto", "date") or i == 10)
    if kind == "date":
        add_date_dv(S, rng)
    elif kind.startswith("list:"):
        add_list_dv(S, rng, kind[5:])
S.row_dimensions[4].height = 30
for r in range(R0, RS_END + 1):
    S[f"A{r}"] = f'=IF(B{r}="","",ROW()-{R0-1})'
    S[f"A{r}"].number_format = "000"
    S[f"Q{r}"] = f'=IF(B{r}="","",IF(P{r}<>"",P{r},TODAY())-B{r})'
    S[f"Q{r}"].number_format = "0"
    S[f"R{r}"] = f'=IF(OR(L{r}="",M{r}="Çözüldü"),"",IF(TODAY()>L{r},"GECİKTİ",""))'
S["B4"].comment = Comment("Kaydı açtığınız gün. Kısayol: Ctrl + ; bugünün tarihini yazar.", "Sistem")
S["M4"].comment = Comment("Çözüldü seçince Kapanış Tarihi'ni de girin.", "Sistem")
# örnek satır
ex = dict(B=dt.date(2026, 12, 23), C="Sercan Güneş", D="10383 GOMILL-12", E="Leap-Stage-1",
          F="OP80-Semi Finish", G="TKY-örnek", H="Yüzey kalitesi",
          I="ÖRNEK KAYIT – kendi kaydınızı girince bu satırı silin (B:P ve S hücrelerini temizleyin).",
          J="Orta", K="Efe Yaltırıklı", L=dt.date(2026, 12, 26), M="Çalışma Başladı",
          N="Takım ucu aşınmış", O="Takım değiştirildi, parametre kontrolü")
for k, v in ex.items():
    S[f"{k}{R0}"] = v
data = f"A{R0}:S{RS_END}"
S.conditional_formatting.add(data, FormulaRule(formula=[f'$M{R0}="Çözüldü"'], font=Font(color="A6A6A6")))
status_colors = {"Açık": "F8CBAD", "Çalışma Başladı": "FFE699", "Takip ediliyor": "BDD7EE", "Çözüldü": "C6E0B4"}
for st, col in status_colors.items():
    S.conditional_formatting.add(f"M{R0}:M{RS_END}",
        CellIsRule(operator="equal", formula=[f'"{st}"'], fill=fill(col)))
S.conditional_formatting.add(f"L{R0}:L{RS_END}",
    FormulaRule(formula=[f'$R{R0}="GECİKTİ"'], fill=fill("FF7C80"), font=Font(bold=True, color="9C0006")))
S.conditional_formatting.add(f"R{R0}:R{RS_END}",
    CellIsRule(operator="equal", formula=['"GECİKTİ"'], font=Font(bold=True, color="C00000")))
S.conditional_formatting.add(f"J{R0}:J{RS_END}",
    CellIsRule(operator="equal", formula=['"Yüksek"'], font=Font(bold=True, color="C00000")))
S.auto_filter.ref = f"A4:S{RS_END}"
S.freeze_panes = "C5"

# ---------------------------------------------------------------- Bakım Kayıt
RB_END = R0 + N_BAKIM - 1
BK = "'Bakım Kayıt'!"
title(B, "Bakım Kayıt", "Her bakımı buraya bir satır olarak girin. Tezgah Durumu sayfası son bakımı buradan otomatik çeker.")
bcols = [("Tarih", 11, "date"), ("Tezgah", 18, "list:L_Tezgah"), ("Bakım Türü", 18, "list:L_BakimTuru"),
         ("Ne için / Yapılan İş", 40, "wrap"), ("Yapan", 15, "in"), ("Sonraki Bakım", 12, "date"),
         ("Not", 30, "wrap")]
for i, (h, w, kind) in enumerate(bcols, start=1):
    header(B, 4, i, h, width=w)
    letter = B.cell(row=4, column=i).column_letter
    rng = f"{letter}{R0}:{letter}{RB_END}"
    style_range(B, R0, RB_END, i, i, numfmt="dd.mm.yyyy" if kind == "date" else None,
                wrap=(kind == "wrap"), center=(kind == "date"))
    if kind == "date":
        add_date_dv(B, rng)
    elif kind.startswith("list:"):
        add_list_dv(B, rng, kind[5:])
for k, v in dict(A=dt.date(2026, 12, 20), B="10383 GOMILL-12", C="Periyodik bakım",
                 D="ÖRNEK – yağlama + eksen boşluk kontrolü (silin)", E="Bakım",
                 F=dt.date(2027, 3, 20)).items():
    B[f"{k}{R0}"] = v
B.auto_filter.ref = f"A4:G{RB_END}"
B.freeze_panes = "A5"
def bkcol(c): return f"{BK}${c}${R0}:${c}${RB_END}"

# ---------------------------------------------------------------- Tezgah Durumu
RT_END = R0 + N_TEZGAH - 1
title(T, "Tezgah Durumu ve Kabiliyet",
      "Tezgahın ana listesi burası (yeni tezgah = A sütununda ilk boş satır). Beyaz hücreleri girin; "
      "gri olanlar Sorun Kayıt ve Bakım Kayıt'tan otomatik gelir.")
wb.defined_names["L_Tezgah"] = DefinedName("L_Tezgah", attr_text=(
    f"OFFSET('Tezgah Durumu'!$A${R0},0,0,MAX(1,COUNTA('Tezgah Durumu'!$A${R0}:$A${RT_END})),1)"))
tcols = [("Tezgah", 18, "in"), ("Durum", 15, "list:L_TezgahDurum"), ("Şu an ne durumda (not)", 30, "wrap"),
         ("Açık Sorun", 8, "auto"), ("Son Sorun", 11, "autodate"), ("Son Bakım", 11, "autodate"),
         ("Son Bakım Ne İçin", 30, "auto"), ("Bakımdan Beri Gün", 9, "auto"),
         ("Sonraki Bakım", 11, "autodate"), ("Kesebildiği Parça", 9, "auto")]
NT = len(tcols)
T.merge_cells(start_row=3, start_column=1, end_row=3, end_column=NT)
header(T, 3, 1, "TEZGAH DURUMU")
PC1 = NT + 1
PC2 = NT + N_PARCA_KOLON
T.merge_cells(start_row=3, start_column=PC1, end_row=3, end_column=PC2)
header(T, 3, PC1, "PARÇA KABİLİYETİ  ·  Evet = kesebilir · Hayır = kesemez · Şartlı = kısıtla (nedenini nota yazın)",
       color="548235")
for i, (h, w, kind) in enumerate(tcols, start=1):
    header(T, 4, i, h, color=GREY_HDR if kind.startswith("auto") else NAVY, width=w)
    letter = T.cell(row=4, column=i).column_letter
    style_range(T, R0, RT_END, i, i, auto=kind.startswith("auto"),
                numfmt="dd.mm.yyyy" if kind == "autodate" else None,
                wrap=(kind == "wrap"), center=kind in ("auto", "autodate") and i != 7)
    if kind.startswith("list:"):
        add_list_dv(T, f"{letter}{R0}:{letter}{RT_END}", kind[5:])
for j in range(N_PARCA_KOLON):
    ci = PC1 + j
    c = header(T, 4, ci, f'=IF(Listeler!$C${HR+1+j}="","",Listeler!$C${HR+1+j})', color="548235", width=12)
    style_range(T, R0, RT_END, ci, ci, center=True)
T.row_dimensions[4].height = 42
pl1 = T.cell(row=4, column=PC1).column_letter
pl2 = T.cell(row=4, column=PC2).column_letter
add_list_dv(T, f"{pl1}{R0}:{pl2}{RT_END}", "L_Kabiliyet")
for i, m in enumerate(machines):
    T[f"A{R0+i}"] = m
for r in range(R0, RT_END + 1):
    T[f"D{r}"] = f'=IF($A{r}="","",COUNTIFS({skcol("D")},$A{r},{skcol("B")},"<>",{skcol("M")},"<>Çözüldü"))'
    T[f"E{r}"] = f'=IF($A{r}="","",IF(COUNTIF({skcol("D")},$A{r})=0,"-",_xlfn.MAXIFS({skcol("B")},{skcol("D")},$A{r})))'
    T[f"F{r}"] = f'=IF($A{r}="","",IF(COUNTIF({bkcol("B")},$A{r})=0,"-",_xlfn.MAXIFS({bkcol("A")},{bkcol("B")},$A{r})))'
    T[f"G{r}"] = (f'=IF(NOT(ISNUMBER(F{r})),"",IFERROR(LOOKUP(2,1/(({bkcol("B")}=$A{r})*({bkcol("A")}=F{r})),'
                  f'{bkcol("C")}&" – "&{bkcol("D")}),""))')
    T[f"H{r}"] = f'=IF(ISNUMBER(F{r}),TODAY()-F{r},"")'
    T[f"I{r}"] = (f'=IF(NOT(ISNUMBER(F{r})),"",IFERROR(LOOKUP(2,1/(({bkcol("B")}=$A{r})*({bkcol("A")}=F{r})),'
                  f'{bkcol("F")}),""))')
    T[f"I{r}"].number_format = "dd.mm.yyyy"
    T[f"J{r}"] = f'=IF($A{r}="","",COUNTIF({pl1}{r}:{pl2}{r},"Evet"))'
for st, col in {"Çalışıyor": "C6E0B4", "Kısıtlı çalışıyor": "FFE699", "Arızalı": "FF7C80", "Bakımda": "BDD7EE"}.items():
    T.conditional_formatting.add(f"B{R0}:B{RT_END}", CellIsRule(operator="equal", formula=[f'"{st}"'], fill=fill(col)))
for st, col in {"Evet": "C6E0B4", "Hayır": "FF7C80", "Şartlı": "FFE699"}.items():
    T.conditional_formatting.add(f"{pl1}{R0}:{pl2}{RT_END}", CellIsRule(operator="equal", formula=[f'"{st}"'], fill=fill(col)))
T.conditional_formatting.add(f"D{R0}:D{RT_END}", CellIsRule(operator="greaterThan", formula=["0"], font=Font(bold=True, color="C00000")))
T.conditional_formatting.add(f"I{R0}:I{RT_END}", FormulaRule(formula=[f'AND(ISNUMBER(I{R0}),I{R0}<TODAY())'], fill=fill("FF7C80")))
T.auto_filter.ref = f"A4:{pl2}{RT_END}"
T.freeze_panes = "B5"
# örnek
T[f"B{R0+2}"] = "Çalışıyor"
T[f"C{R0+2}"] = "ÖRNEK – yüzey kalitesi takipte (silin)"
T[f"{pl1}{R0+2}"] = "Evet"; T[T.cell(row=R0+2, column=PC1+1).coordinate] = "Şartlı"
T[T.cell(row=R0+2, column=PC1+4).coordinate] = "Hayır"

# ---------------------------------------------------------------- Özet
title(O, "Özet", "Tamamı otomatik. Sadece bakmak için; giriş yapılmaz.")
for col, w in zip("ABCDEFGHIJKLMNOPQRS", [26, 10, 9, 9, 2, 18, 9, 9, 9, 2, 18, 9, 9, 9, 2, 18, 9, 9, 9]):
    O.column_dimensions[col].width = w
kpis = [
    ("Toplam kayıt", f'=COUNT({skcol("B")})'),
    ("Açık (çözülmemiş)", f'=COUNTIFS({skcol("B")},"<>",{skcol("M")},"<>Çözüldü")'),
    ("Geciken", f'=COUNTIF({skcol("R")},"GECİKTİ")'),
    ("Bu ay açılan", f'=COUNTIFS({skcol("B")},">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1))'),
    ("Bu ay çözülen", f'=COUNTIFS({skcol("P")},">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),{skcol("M")},"Çözüldü")'),
    ("Ort. çözüm süresi (gün)", f'=IFERROR(AVERAGEIFS({skcol("Q")},{skcol("M")},"Çözüldü",{skcol("P")},"<>"),"-")'),
    ("Arızalı / bakımda tezgah",
     f"=COUNTIF('Tezgah Durumu'!$B${R0}:$B${RT_END},\"Arızalı\")+COUNTIF('Tezgah Durumu'!$B${R0}:$B${RT_END},\"Bakımda\")"),
]
header(O, 4, 1, "Gösterge"); header(O, 4, 2, "Değer")
for i, (lab, f) in enumerate(kpis):
    r = 5 + i
    c = O.cell(row=r, column=1, value=lab); c.font = font(bold=True); c.border = BORDER; c.fill = fill("EDF1F8")
    v = O.cell(row=r, column=2, value=f); v.border = BORDER
    v.font = font(bold=True, size=12, color="C00000" if lab == "Geciken" else NAVY)
    v.alignment = Alignment(horizontal="center"); v.number_format = "0.0" if "süre" in lab else "0"

def breakdown(top, col, title_txt, src_sheet, src_col, src_start, n, crit_col):
    """Liste ögesi başına Toplam / Açık / Geciken tablosu."""
    c0 = O[f"{col}{top}"].column
    O.cell(row=top, column=c0, value=title_txt).font = font(bold=True, size=11, color=NAVY)
    for k, h in enumerate([title_txt.split(" ")[0], "Toplam", "Açık", "Geciken"]):
        header(O, top + 1, c0 + k, h)
    for i in range(n):
        r = top + 2 + i
        a = O.cell(row=r, column=c0)
        a.value = f"=IF({src_sheet}!${src_col}${src_start+i}=\"\",\"\",{src_sheet}!${src_col}${src_start+i})"
        key = a.coordinate
        O.cell(row=r, column=c0 + 1, value=f'=IF({key}="","",COUNTIF({skcol(crit_col)},{key}))')
        O.cell(row=r, column=c0 + 2, value=f'=IF({key}="","",COUNTIFS({skcol(crit_col)},{key},{skcol("M")},"<>Çözüldü"))')
        O.cell(row=r, column=c0 + 3, value=f'=IF({key}="","",COUNTIFS({skcol(crit_col)},{key},{skcol("R")},"GECİKTİ"))')
        for k in range(4):
            cell = O.cell(row=r, column=c0 + k)
            cell.font = font(); cell.border = BORDER
            if k: cell.alignment = Alignment(horizontal="center")
        O.conditional_formatting.add(O.cell(row=r, column=c0 + 3).coordinate,
            CellIsRule(operator="greaterThan", formula=["0"], font=Font(bold=True, color="C00000")))
    return top + 2, top + 1 + n

k1, k2 = breakdown(14, "A", "Kategori bazında", "Listeler", "A", HR + 1, 20, "H")
breakdown(14, "F", "Sorumlu bazında", "Listeler", "D", HR + 1, 12, "K")
breakdown(14, "K", "Parça bazında", "Listeler", "C", HR + 1, 20, "E")
breakdown(14, "P", "Tezgah bazında", "'Tezgah Durumu'", "A", R0, 40, "D")
# Durum dağılımı
O["F30"] = "Durum dağılımı"; O["F30"].font = font(bold=True, size=11, color=NAVY)
header(O, 31, 6, "Durum"); header(O, 31, 7, "Adet")
for i in range(6):
    r = 32 + i
    O[f"F{r}"] = f'=IF(Listeler!$F${HR+1+i}="","",Listeler!$F${HR+1+i})'
    O[f"G{r}"] = f'=IF(F{r}="","",COUNTIF({skcol("M")},F{r}))'
    for c in ("F", "G"):
        O[f"{c}{r}"].font = font(); O[f"{c}{r}"].border = BORDER
    O[f"G{r}"].alignment = Alignment(horizontal="center")

ch = BarChart(); ch.type = "bar"; ch.style = 10
ch.title = "Sorun kategorisi – toplam / açık"
ch.add_data(Reference(O, min_col=2, max_col=3, min_row=k1 - 1, max_row=k1 + 11), titles_from_data=True)
ch.set_categories(Reference(O, min_col=1, min_row=k1, max_row=k1 + 11))
ch.y_axis.title = None; ch.height = 9; ch.width = 16
ch.roundedCorners = False; ch.legend.overlay = False; ch.legend.position = "b"
ch.x_axis.delete = False; ch.y_axis.delete = False; ch.y_axis.majorUnit = 1; ch.y_axis.number_format = "0"; ch.y_axis.majorGridlines = None
O.add_chart(ch, "A37")


# ---------------------------------------------------------------- Nasıl Kullanılır
H = wb.create_sheet("Nasıl Kullanılır")
H.sheet_view.showGridLines = False
H.column_dimensions["A"].width = 3; H.column_dimensions["B"].width = 110
lines = [
    ("Nasıl Kullanılır", "t"),
    ("", ""),
    ("Renkler", "h"),
    ("Beyaz hücre = siz girersiniz (çoğu açılır listeden seçilir).  Gri hücre = otomatik, dokunmayın.", ""),
    ("", ""),
    ("Sorun açmak (Sorun Kayıt)", "h"),
    ("1. İlk boş satıra Tarih yazın (Ctrl + ; bugünü yazar). Kayıt No kendiliğinden çıkar.", ""),
    ("2. Mavi gruptaki 'Sorun ne?' bölümünü doldurun: Bildiren, Tezgah, Parça, Operasyon, Kategori, Açıklama.", ""),
    ("3. Turuncu grup: Öncelik, Sorumlu, Hedef Tarih, Durum = 'Açık'.", ""),
    ("4. Çözülünce yeşil grup: Kök Neden, Aksiyon, Kapanış Tarihi; Durum = 'Çözüldü' (satır soluklaşır).", ""),
    ("Hedef tarih geçip çözülmediyse tarih kırmızı olur ve 'GECİKTİ' yazar.", ""),
    ("", ""),
    ("Yeni kategori / parça / operasyon / kişi eklemek (Listeler)", "h"),
    ("İlgili sütunun en altındaki ilk boş hücreye yazın. Açılır listelerde ve Özet'te hemen görünür.", ""),
    ("Araya satır eklemeyin, mevcut değerleri silmeyin (eski kayıtlar o adı kullanıyor). Yeni parça Tezgah Durumu'nda yeni kabiliyet sütunu olarak da çıkar.", ""),
    ("Yeni tezgah: Tezgah Durumu sayfasında A sütununun ilk boş satırına yazın.", ""),
    ("", ""),
    ("Tezgah durumu ve bakım", "h"),
    ("Tezgah Durumu: Durum (Çalışıyor / Kısıtlı / Arızalı / Bakımda) + kısa not; sağdaki tabloda her parça için Evet / Hayır / Şartlı.", ""),
    ("Bakım yapılınca Bakım Kayıt'a bir satır ekleyin. Son bakım, ne için yapıldığı ve sonraki bakım Tezgah Durumu'na otomatik gelir.", ""),
    ("Açık sorun sayısı ve son sorun tarihi Sorun Kayıt'tan otomatik gelir.", ""),
    ("", ""),
    ("Rapor", "h"),
    ("Özet sayfası tamamen otomatik: açık / geciken sayıları, kategori, sorumlu, parça ve tezgah bazında dağılım.", ""),
    ("Filtre: başlıklardaki ok ile (ör. Durum ≠ Çözüldü, Sorumlu = kişi) görev listesi alınır.", ""),
    ("", ""),
    ("Örnek satırlar 'ÖRNEK' yazıyor; kendi verinizi girince silin.", ""),
]
for i, (t, k) in enumerate(lines, start=1):
    c = H.cell(row=i, column=2, value=t)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    c.font = font(bold=True, size=14, color=NAVY) if k == "t" else font(bold=True, size=11, color=NAVY) if k == "h" else font()

wb._sheets = [S, O, T, B, L, H]
for ws in wb.worksheets:
    ws.sheet_properties.tabColor = {"Sorun Kayıt": "2F5597", "Özet": "C00000", "Tezgah Durumu": "548235",
                                    "Bakım Kayıt": "548235", "Listeler": "7F7F7F", "Nasıl Kullanılır": "7F7F7F"}[ws.title]
wb.active = 0
wb.save(OUT)
print("ok", OUT)
