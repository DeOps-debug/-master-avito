from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from xml.sax.saxutils import escape
import re
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / "dist"
DIST.mkdir(exist_ok=True)

font_pairs = [
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf"),
]
for regular, bold in font_pairs:
    if Path(regular).exists() and Path(bold).exists():
        pdfmetrics.registerFont(TTFont("KitSans", regular))
        pdfmetrics.registerFont(TTFont("KitBold", bold))
        break
else:
    raise RuntimeError("Не найден шрифт с поддержкой кириллицы")

styles = getSampleStyleSheet()
styles.add(ParagraphStyle(name="KitTitle", parent=styles["Title"], fontName="KitBold", fontSize=19, leading=24, textColor=colors.HexColor("#183153"), spaceAfter=12))
styles.add(ParagraphStyle(name="KitH1", parent=styles["Heading1"], fontName="KitBold", fontSize=15, leading=19, textColor=colors.HexColor("#183153"), spaceBefore=11, spaceAfter=6, keepWithNext=True))
styles.add(ParagraphStyle(name="KitH2", parent=styles["Heading2"], fontName="KitBold", fontSize=11, leading=15, textColor=colors.HexColor("#24527A"), spaceBefore=8, spaceAfter=4, keepWithNext=True))
styles.add(ParagraphStyle(name="KitBody", parent=styles["BodyText"], fontName="KitSans", fontSize=8.5, leading=12, spaceAfter=4))

def markup(s):
    s = escape(s)
    return re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)

def story_from_md(path, title):
    story = [Paragraph(escape(title), styles["KitTitle"]), Spacer(1, 4)]
    for line in path.read_text(encoding="utf-8").splitlines():
        s = line.strip()
        if not s:
            story.append(Spacer(1, 2))
        elif s.startswith("# "):
            continue
        elif s.startswith("## "):
            story.append(Paragraph(markup(s[3:]), styles["KitH1"]))
        elif s.startswith("### "):
            story.append(Paragraph(markup(s[4:]), styles["KitH2"]))
        elif s.startswith("- [ ] "):
            story.append(Paragraph("☐ " + markup(s[6:]), styles["KitBody"]))
        elif s.startswith("- "):
            story.append(Paragraph("• " + markup(s[2:]), styles["KitBody"]))
        else:
            story.append(Paragraph(markup(s), styles["KitBody"]))
    return story

def footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("KitSans", 7)
    canvas.setFillColor(colors.HexColor("#777777"))
    canvas.drawString(18*mm, 10*mm, "Мастер Авито • рабочие материалы продавца")
    canvas.drawRightString(A4[0]-18*mm, 10*mm, "Страница %s" % doc.page)
    canvas.restoreState()

def make_pdf(source, output, title):
    doc = SimpleDocTemplate(str(output), pagesize=A4, rightMargin=17*mm, leftMargin=17*mm, topMargin=16*mm, bottomMargin=17*mm, title=title, author="Мастер Авито")
    doc.build(story_from_md(source, title), onFirstPage=footer, onLaterPages=footer)

def make_xlsx(output):
    wb = Workbook()
    calc = wb.active
    calc.title = "Калькулятор"
    sales = wb.create_sheet("Продажи 100")
    guide = wb.create_sheet("Как пользоваться")
    navy, pale, green, red = "183153", "EEF4FA", "E2F0D9", "FCE4D6"
    thin = Side(style="thin", color="D5DDE5")

    def heading(ws, text, cols):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
        c = ws.cell(1, 1, text)
        c.font = Font(name="Arial", size=15, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=navy)
        ws.row_dimensions[1].height = 29

    heading(calc, "КАЛЬКУЛЯТОР ЦЕНЫ И ПРИБЫЛИ", 3)
    for col, value in enumerate(["Показатель", "Значение", "Пояснение"], 1):
        calc.cell(2, col, value)
    rows = [
        ("Закупочная стоимость, ₽", 0, "Сколько заплатили за товар"),
        ("Упаковка, ₽", 0, "Коробка, пакет, наполнитель"),
        ("Доставка за счёт продавца, ₽", 0, "Только расходы продавца"),
        ("Прочие расходы, ₽", 0, "Ремонт, расходники и т. п."),
        ("Комиссия площадки, %", 0, "Введите число от 0 до 100, например 5"),
        ("Желаемая прибыль, ₽", 1000, "Целевая сумма прибыли"),
        ("Планируемая цена продажи, ₽", 0, "Цена, которую хотите проверить"),
    ]
    for row in rows:
        calc.append(list(row))
    results = [
        (11, "ИТОГИ", ""),
        (12, "Базовые затраты без комиссии, ₽", "=SUM(B3:B6)"),
        (13, "Комиссия в долях", "=B7/100"),
        (14, "Цена безубыточности, ₽", '=IFERROR(B12/(1-B13),0)'),
        (15, "Прибыль при планируемой цене, ₽", "=B9*(1-B13)-B12"),
        (16, "Маржинальность при планируемой цене, %", "=IFERROR(B15/B9*100,0)"),
        (17, "Цена для желаемой прибыли, ₽", '=IFERROR((B12+B8)/(1-B13),0)'),
    ]
    for row, label, formula in results:
        calc.cell(row, 1, label)
        if formula:
            calc.cell(row, 2, formula)
    calc["A19"] = "Важно"
    calc["B19"] = "Упрощённая модель. Сверяйте реальные комиссии, логистику и условия сделки с текущим тарифом площадки."
    calc.merge_cells("B19:C20")
    calc["B19"].alignment = Alignment(wrap_text=True, vertical="top")
    dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="100", allow_blank=False)
    dv.error = "Введите число от 0 до 100."
    calc.add_data_validation(dv)
    dv.add(calc["B7"])
    for cell in ["B3","B4","B5","B6","B8","B9","B12","B14","B15","B17"]:
        calc[cell].number_format = '#,##0.00'
    calc["B16"].number_format = '0.00"%"'
    calc["B13"].number_format = "0.00%"

    heading(sales, "ЖУРНАЛ ПРОДАЖ — 100 ПОЗИЦИЙ", 14)
    headers = ["Дата","Категория","Товар","Закупка, ₽","Цена продажи, ₽","Комиссия, ₽","Доставка продавца, ₽","Упаковка, ₽","Прочие расходы, ₽","Все затраты, ₽","Прибыль, ₽","Маржа, %","Статус","Комментарий"]
    for col, value in enumerate(headers, 1):
        sales.cell(2, col, value)
    for r in range(3, 103):
        sales.cell(r, 10, f"=SUM(D{r},F{r}:I{r})")
        sales.cell(r, 11, f"=E{r}-J{r}")
        sales.cell(r, 12, f'=IFERROR(K{r}/E{r}*100,0)')
        sales.cell(r, 1).number_format = "dd.mm.yyyy"
        for c in range(4, 12):
            sales.cell(r, c).number_format = "#,##0.00"
        sales.cell(r, 12).number_format = '0.00"%"'
    status = DataValidation(type="list", formula1='"В продаже,Продано,Отменено,Возврат"', allow_blank=True)
    sales.add_data_validation(status)
    status.add("M3:M102")
    sales.auto_filter.ref = "A2:N102"
    sales.freeze_panes = "A3"
    sales.conditional_formatting.add("K3:K102", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=red)))
    sales.conditional_formatting.add("K3:K102", CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=PatternFill("solid", fgColor=green)))
    sales["A105"] = "ИТОГО"
    sales["E105"] = "=SUM(E3:E102)"
    sales["J105"] = "=SUM(J3:J102)"
    sales["K105"] = "=SUM(K3:K102)"
    sales["A106"] = "Количество проданных"
    sales["B106"] = '=COUNTIF(M3:M102,"Продано")'
    sales["A107"] = "Средняя прибыль на продажу, ₽"
    sales["B107"] = '=IFERROR(AVERAGEIF(M3:M102,"Продано",K3:K102),0)'
    for cell in ["E105","J105","K105","B107"]:
        sales[cell].number_format = "#,##0.00"

    heading(guide, "КАК ПОЛЬЗОВАТЬСЯ ФАЙЛОМ", 2)
    help_rows = [
        ("Калькулятор", "Заполните B3:B9. Комиссию вводите числом от 0 до 100. Результаты рассчитаются автоматически."),
        ("Безубыточность", "Цена безубыточности покрывает введённые затраты с учётом процентной комиссии, но не учитывает неуказанные расходы."),
        ("Целевая прибыль", "Цена для целевой прибыли — ориентир при заданной процентной комиссии и постоянных расходах."),
        ("Журнал продаж", "Вносите одну сделку в строку. Заполните дату, товар, закупку, цену, комиссию в рублях, доставку, упаковку, прочие расходы и статус."),
        ("Формулы", "Столбцы J:L рассчитываются автоматически. Не затирайте формулы в этих столбцах."),
        ("Важно", "Комиссии и условия площадки меняются. Перепроверяйте их перед каждой сделкой."),
    ]
    for r, (label, text) in enumerate(help_rows, 3):
        guide.cell(r, 1, label).font = Font(bold=True, color=navy)
        guide.cell(r, 2, text).alignment = Alignment(wrap_text=True, vertical="center")
        guide.row_dimensions[r].height = 38

    for ws in [calc, sales, guide]:
        ws.sheet_view.showGridLines = False
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    c.font = c.font.copy(name="Arial")
                    c.border = Border(bottom=thin)
                    c.alignment = c.alignment.copy(vertical="center")
    for c in calc[2]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=navy)
    for r in range(12, 18):
        calc.cell(r, 1).font = Font(bold=True, color=navy)
        calc.cell(r, 2).fill = PatternFill("solid", fgColor=green if r >= 14 else pale)
    for c in sales[2]:
        c.font = Font(bold=True, color="FFFFFF", size=9)
        c.fill = PatternFill("solid", fgColor=navy)
        c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    sales.row_dimensions[2].height = 42
    for col, width in {"A":32,"B":18,"C":20}.items():
        calc.column_dimensions[col].width = width
    for col, width in enumerate([13,18,26,15,17,15,20,15,17,17,15,13,15,30], 1):
        sales.column_dimensions[get_column_letter(col)].width = width
    guide.column_dimensions["A"].width = 22
    guide.column_dimensions["B"].width = 95
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(output)

def main():
    guide = ROOT / "content" / "guide.md"
    templates = ROOT / "content" / "templates.md"
    pdf1 = DIST / "01_Инструкция_продавца.pdf"
    pdf2 = DIST / "02_50_шаблонов_объявлений.pdf"
    xlsx = DIST / "03_Калькулятор_и_учёт_продаж.xlsx"
    make_pdf(guide, pdf1, "Мастер Авито — инструкция продавца")
    make_pdf(templates, pdf2, "Мастер Авито — 50 шаблонов объявлений")
    make_xlsx(xlsx)
    bundle = DIST / "Мастер_Авито_комплект.zip"
    with ZipFile(bundle, "w", ZIP_DEFLATED) as z:
        for path in [pdf1, pdf2, xlsx, guide, templates, ROOT / "README.md"]:
            z.write(path, path.name)
    print("Сборка завершена:")
    for path in [pdf1, pdf2, xlsx, bundle]:
        print(f"{path.name}: {path.stat().st_size} bytes")

if __name__ == "__main__":
    main()
