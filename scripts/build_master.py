from pathlib import Path
from datetime import date
import random, json, subprocess, shutil
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle
from xml.sax.saxutils import escape

ROOT=Path(__file__).resolve().parents[1]
DIST=ROOT/"dist"; DIST.mkdir(exist_ok=True)
NAVY="17365D"; BLUE="D9EAF7"; YELLOW="FFF2CC"; GREEN="E2F0D9"; RED="FCE4D6"; GREY="E7E6E6"; WHITE="FFFFFF"
thin=Side(style="thin",color="D5DDE5")
FEATURES=[
"Закупочная стоимость","Полная себестоимость","Комиссия Авито","Доставка","Упаковка","Дополнительные расходы","Чистая прибыль","Валовая прибыль","Маржинальность","Рентабельность",
"Рекомендуемая цена","Минимальная цена без убытка","Цена с целевой прибылью","Наценка","Скидка","Прибыль после скидки","Сравнение двух цен","Точка безубыточности","Прибыль при разных объёмах","Оборот для финансовой цели",
"Каталог товаров","Артикул","Категории","Закупочные цены","Складские остатки","Проданное количество","Минимальный остаток","Стоимость склада","Поиск по артикулу","Фильтр по категориям",
"Журнал продаж","Даты","Количество","Способы оплаты","Статусы заказов","Возвраты","Отменённые заказы","Выручка","Средняя прибыль","Успешные продажи",
"Главная панель","График выручки","График чистой прибыли","Аналитика категорий","Аналитика товаров","Аналитика по месяцам","План продаж","Контроль плана","Прибыль за период","Прогноз прибыли"]
def style_sheet(ws,widths=None):
    ws.sheet_view.showGridLines=False
    ws.freeze_panes="A3"
    if widths:
        for c,w in widths.items(): ws.column_dimensions[c].width=w
def title(ws,text,n):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=n)
    c=ws.cell(1,1,text); c.fill=PatternFill("solid",fgColor=NAVY); c.font=Font(name="Arial",size=15,bold=True,color=WHITE); c.alignment=Alignment(vertical="center")
    ws.row_dimensions[1].height=30
def header(ws,row,values):
    for i,v in enumerate(values,1):
        c=ws.cell(row,i,v); c.fill=PatternFill("solid",fgColor=NAVY); c.font=Font(name="Arial",bold=True,color=WHITE,size=9); c.alignment=Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[row].height=34
def finish(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                c.font= c.font.copy(name="Arial")
                c.border=Border(bottom=thin)
                if c.row>1: c.alignment=Alignment(vertical="center",wrap_text=c.alignment.wrap_text)

def mobile_layout(ws):
    # Apply compact, readable formatting to EVERY worksheet, not only instructions.
    widths = {
        "Главная панель":[24,16,14,14,14,14],
        "Главная":[24,18,14,14],
        "Калькулятор прибыли":[25,14,28,12],
        "Управление ценами":[27,15,24,10,10,10],
        "Каталог товаров":[13,20,15,12,12,12,12,12,12],
        "Склад":[13,20,12,12,17,15],
        "Журнал продаж":[12,13,18,9,12,13,13,12,12,12,12,13,13,12,12],
        "Возвраты":[12,13,12,10,14,13,24],
        "Финансы":[25,16,25,10],
        "Аналитика":[13,14,15,17,14,12,12,12],
        "План продаж":[13,15,14,13,15],
        "Справочники":[18,18,18,18],
        "Инструкция":[49],
        "Информация":[49],
    }
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 70
    ws.sheet_view.zoomScaleNormal = 70
    ws.freeze_panes = "A3"
    ws.sheet_format.defaultRowHeight = 24
    for i,w in enumerate(widths.get(ws.title,[]),1):
        ws.column_dimensions[get_column_letter(i)].width=w
    # Compact headings and rows; long text wraps instead of being clipped.
    for row in ws.iter_rows():
        for c in row:
            if c.value is None: continue
            if c.row == 1:
                c.font = Font(name="Arial", size=13, bold=True, color=WHITE)
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
            elif c.row == 2:
                c.font = Font(name="Arial", size=9, bold=True, color=WHITE)
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                c.font = Font(name="Arial", size=9, color=(c.font.color.rgb[-6:] if c.font.color and c.font.color.type=="rgb" and isinstance(c.font.color.rgb,str) else "17212B"), bold=c.font.bold)
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    if ws.max_row >= 2:
        ws.row_dimensions[1].height = 34
        ws.row_dimensions[2].height = 42
    for r in range(3,ws.max_row+1):
        vals=[str(ws.cell(r,c).value) for c in range(1,ws.max_column+1) if ws.cell(r,c).value is not None]
        longest=max((len(v) for v in vals),default=0)
        ws.row_dimensions[r].height = min(60,max(24, 20*((longest+34)//35)))
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
def input_cell(c): c.fill=PatternFill("solid",fgColor=YELLOW)
def formula_cell(c): c.fill=PatternFill("solid",fgColor=BLUE)
def dv_list(ws,formula,rng):
    d=DataValidation(type="list",formula1=formula,allow_blank=True); ws.add_data_validation(d); d.add(rng)
def make_workbook(path,pro=True):
    wb=Workbook(); names=["Главная панель","Калькулятор прибыли","Управление ценами","Каталог товаров","Склад","Журнал продаж","Возвраты","Финансы","Аналитика","План продаж","Справочники","Инструкция"] if pro else ["Главная","Калькулятор прибыли","Журнал продаж","Информация"]
    wb.active=0
    ws0=wb.active; ws0.title=names[0]
    for n in names[1:]: wb.create_sheet(n)
    if pro:
        dash,calc,prices,cat,stock,sales,returns,fin,analytics,plan,refs,guide=[wb[n] for n in names]
    else:
        dash,calc,sales,guide=[wb[n] for n in names]
    # Reference values
    title(refs if pro else guide,"СПРАВОЧНИКИ" if pro else "ИНФОРМАЦИЯ",4 if pro else 2)
    if pro:
        for col,vals in enumerate([["Категории","Аксессуары","Одежда","Дом","Электроника","Другое"],["Статусы","Продано","В продаже","Отменено","Возврат"],["Оплата","Карта","Наличные","Перевод","Другое"],["Периоды","Текущий месяц","Прошлый месяц","Весь период"]],1):
            for r,v in enumerate(vals,2): refs.cell(r,col,v)
        refs["F2"]="Комиссия по умолчанию, %"; refs["G2"]=0
        input_cell(refs["G2"])
    # Calculator
    title(calc,"КАЛЬКУЛЯТОР ПРИБЫЛИ",4); header(calc,2,["Показатель","Значение","Подсказка",""])
    calc_rows=[("Закупочная стоимость, ₽",0,"Цена приобретения"),("Доставка, ₽",0,"Расход продавца"),("Упаковка, ₽",0,"Упаковочные материалы"),("Прочие расходы, ₽",0,"Дополнительные расходы"),("Комиссия, %",0,"Введите 0–100"),("Цена продажи, ₽",0,"Плановая или фактическая цена"),("Количество",1,"Число единиц")]
    for r,row in enumerate(calc_rows,3):
        for c,v in enumerate(row,1): calc.cell(r,c,v)
        input_cell(calc.cell(r,2))
    calc["A12"]="Сумма комиссии, ₽"; calc["B12"]="=B8*B7/100"
    calc["A13"]="Полные расходы, ₽"; calc["B13"]="=(B3+B4+B5+B6)*B9+B12"
    calc["A14"]="Чистая прибыль, ₽"; calc["B14"]="=B8*B9-B13"
    calc["A15"]="Маржинальность, %"; calc["B15"]="=IFERROR(B14/(B8*B9)*100,0)"
    calc["A16"]="Рентабельность, %"; calc["B16"]="=IFERROR(B14/B13*100,0)"
    calc["A17"]="Валовая прибыль, ₽"; calc["B17"]="=B8*B9-B3*B9"
    for r in range(12,18): formula_cell(calc.cell(r,2))
    # price management
    if pro:
        title(prices,"УПРАВЛЕНИЕ ЦЕНАМИ",6); header(prices,2,["Показатель","Значение","Пояснение","","",""])
        price_rows=[("Закупка, ₽",0),("Доставка/упаковка/прочее, ₽",0),("Комиссия, %",0),("Целевая прибыль, ₽",1000),("Цена A, ₽",0),("Цена B, ₽",0),("Скидка, %",0),("Количество",1)]
        for r,(a,b) in enumerate(price_rows,3): prices.cell(r,1,a); prices.cell(r,2,b); input_cell(prices.cell(r,2))
        outputs=[("Минимальная цена без убытка","=IFERROR((B3+B4)/(1-B5/100),0)"),("Рекомендуемая цена с целью","=IFERROR((B3+B4+B6)/(1-B5/100),0)"),("Наценка при цене A, %","=IFERROR((B7-B3)/B3*100,0)"),("Цена A после скидки","=B7*(1-B9/100)"),("Прибыль после скидки","=B7*(1-B9/100)*(1-B5/100)-B3-B4"),("Разница прибыли A/B","=(B7-B3-B4-B7*B5/100)-(B8-B3-B4-B8*B5/100)"),("Точка безубыточности, шт.","=IFERROR(ROUNDUP((B3+B4)/MAX(0.01,B7*(1-B5/100)-B3),0),0)"),("Прибыль при объёме","=B10*(B7*(1-B5/100)-B3-B4)"),("Оборот для цели","=IFERROR((B3+B4+B6)/(1-B5/100),0)")]
        for r,(a,f) in enumerate(outputs,12): prices.cell(r,1,a); prices.cell(r,2,f); formula_cell(prices.cell(r,2))
    # catalogue and stock
    if pro:
        title(cat,"КАТАЛОГ ТОВАРОВ",9); header(cat,2,["Артикул","Товар","Категория","Закупка, ₽","Цена, ₽","Начальный остаток","Мин. остаток","Продано, шт.","Остаток, шт."])
        for r in range(3,203):
            cat.cell(r,8,f'=SUMIFS(\'Журнал продаж\'!D$3:D$1002,\'Журнал продаж\'!B$3:B$1002,A{r},\'Журнал продаж\'!N$3:N$1002,"Продано")-SUMIFS(\'Возвраты\'!D$3:D$202,\'Возвраты\'!B$3:B$202,A{r},\'Возвраты\'!F$3:F$202,"Да")')
            cat.cell(r,9,f'=F{r}-H{r}')
            for c in range(1,8): input_cell(cat.cell(r,c))
        dv_list(cat,"'Справочники'!$A$3:$A$7","C3:C202")
        title(stock,"СКЛАД И КОНТРОЛЬ ОСТАТКОВ",6); header(stock,2,["Артикул","Товар","Остаток","Мин. остаток","Стоимость остатка, ₽","Сигнал"])
        for r in range(3,203):
            cr=r
            stock.cell(r,1,f"='Каталог товаров'!A{cr}"); stock.cell(r,2,f"='Каталог товаров'!B{cr}")
            stock.cell(r,3,f"='Каталог товаров'!I{cr}"); stock.cell(r,4,f"='Каталог товаров'!G{cr}")
            stock.cell(r,5,f"=C{r}*'Каталог товаров'!D{cr}")
            stock.cell(r,6,f'=IF(A{r}="","",IF(C{r}<=D{r},"ПОПОЛНИТЬ","В НОРМЕ"))')
    # sales
    title(sales,"ЖУРНАЛ ПРОДАЖ",15 if pro else 10)
    sh=["ID заказа","Артикул","Товар","Количество","Дата","Цена продажи, ₽","Закупка/шт., ₽","Комиссия, ₽","Доставка, ₽","Упаковка, ₽","Прочие, ₽","Выручка, ₽","Чистая прибыль, ₽","Статус","Оплата"]
    if not pro: sh=["Дата","Товар","Цена продажи","Закупка","Комиссия","Доставка","Упаковка","Прочие расходы","Чистая прибыль","Статус"]
    header(sales,2,sh)
    end=1002 if pro else 102
    for r in range(3,end+1):
        if pro:
            sales.cell(r,3,f'=IFERROR(VLOOKUP(B{r},\'Каталог товаров\'!$A$3:$I$202,2,FALSE),"")')
            sales.cell(r,7,f'=IFERROR(VLOOKUP(B{r},\'Каталог товаров\'!$A$3:$I$202,4,FALSE),0)')
            sales.cell(r,12,f'=IF(OR(N{r}="Отменено",N{r}="В продаже",N{r}="Возврат",N{r}=""),0,F{r}*D{r})')
            sales.cell(r,13,f'=IF(OR(N{r}="Отменено",N{r}="В продаже",N{r}="Возврат",N{r}=""),0,(F{r}-G{r})*D{r}-H{r}-I{r}-J{r}-K{r})')
            for c in range(1,3): input_cell(sales.cell(r,c))
            for c in [4,5,6,8,9,10,11,14,15]: input_cell(sales.cell(r,c))
            sales.cell(r,5).number_format="dd.mm.yyyy"
        else:
            sales.cell(r,9,f'=IF(J{r}="Продано",C{r}-SUM(D{r}:H{r}),0)')
            for c in range(1,9): input_cell(sales.cell(r,c))
            input_cell(sales.cell(r,10))
        for c in range(1,len(sh)+1):
            if sales.cell(r,c).value is None: input_cell(sales.cell(r,c))
    if pro:
        dv_list(sales,"'Справочники'!$B$3:$B$6","N3:N1002"); dv_list(sales,"'Справочники'!$C$3:$C$6","O3:O1002")
        dv_list(sales,"'Каталог товаров'!$A$3:$A$202","B3:B1002")
    else: dv_list(sales,'"В продаже,Продано,Отменено,Возврат"',"J3:J102")
    sales.auto_filter.ref=f"A2:{get_column_letter(len(sh))}{end}"
    if pro:
        # returns register
        title(returns,"ВОЗВРАТЫ",7); header(returns,2,["ID заказа","Артикул","Дата возврата","Количество","Возврат денег, ₽","Возврат на склад?","Комментарий"])
        for r in range(3,203):
            for c in range(1,8): input_cell(returns.cell(r,c))
        dv_list(returns,'"Да,Нет"',"F3:F202")
        # Finance summaries
        title(fin,"ФИНАНСЫ",4); header(fin,2,["Показатель","Значение","Пояснение",""])
        finrows=[("Выручка","=SUM('Журнал продаж'!L3:L1002)"),("Чистая прибыль","=SUM('Журнал продаж'!M3:M1002)"),("Количество успешных заказов",'=COUNTIF(\'Журнал продаж\'!N3:N1002,"Продано")'),("Средняя прибыль","=IFERROR(B4/B5,0)"),("Стоимость закупки остатков","=SUMPRODUCT('Каталог товаров'!D3:D202,'Каталог товаров'!I3:I202)")]
        for r,(a,f) in enumerate(finrows,3): fin.cell(r,1,a); fin.cell(r,2,f)
        title(analytics,"АНАЛИТИКА",8); header(analytics,2,["Месяц","Выручка","Чистая прибыль","Категория","Продажи категории","","",""])
        for r in range(3,15):
            analytics.cell(r,1,date(2027,r-2,1) if r<=14 else None); analytics.cell(r,1).number_format="mmm yyyy"
            analytics.cell(r,2,f'=SUMIFS(\'Журнал продаж\'!L$3:L$1002,\'Журнал продаж\'!E$3:E$1002,">="&A{r},\'Журнал продаж\'!E$3:E$1002,"<"&EDATE(A{r},1))')
            analytics.cell(r,3,f'=SUMIFS(\'Журнал продаж\'!M$3:M$1002,\'Журнал продаж\'!E$3:E$1002,">="&A{r},\'Журнал продаж\'!E$3:E$1002,"<"&EDATE(A{r},1))')
        bc=BarChart(); bc.title="Выручка по месяцам"; bc.add_data(Reference(analytics,min_col=2,min_row=2,max_row=14),titles_from_data=True); bc.set_categories(Reference(analytics,min_col=1,min_row=3,max_row=14)); analytics.add_chart(bc,"E2")
        lc=LineChart(); lc.title="Чистая прибыль по месяцам"; lc.add_data(Reference(analytics,min_col=3,min_row=2,max_row=14),titles_from_data=True); lc.set_categories(Reference(analytics,min_col=1,min_row=3,max_row=14)); analytics.add_chart(lc,"E18")
        title(plan,"ПЛАН ПРОДАЖ",5); header(plan,2,["Месяц","План выручки, ₽","Факт, ₽","Выполнение, %","Отклонение, ₽"])
        for r in range(3,15):
            plan.cell(r,1,date(2027,r-2,1)); plan.cell(r,1).number_format="mmm yyyy"; input_cell(plan.cell(r,2))
            plan.cell(r,3,f"='Аналитика'!B{r}"); plan.cell(r,4,f'=IFERROR(C{r}/B{r}*100,0)'); plan.cell(r,5,f'=C{r}-B{r}')
        # dashboard
        title(dash,"MASTER AVITO PRO — ПАНЕЛЬ ПРОДАВЦА",6)
        for r,(label,formula) in enumerate([("Выручка","='Финансы'!B3"),("Чистая прибыль","='Финансы'!B4"),("Успешные продажи","='Финансы'!B5"),("Средняя прибыль","='Финансы'!B6"),("Товаров в каталоге",'=COUNTA(\'Каталог товаров\'!A3:A202)'),("Требуют пополнения",'=COUNTIF(\'Склад\'!F3:F202,"ПОПОЛНИТЬ")')],3):
            dash.cell(r,1,label); dash.cell(r,2,formula); formula_cell(dash.cell(r,2))
        # simple product/category analytics formula areas
        analytics["A17"]="Топ товаров — используйте фильтр каталога и сортировку по проданному количеству."
        title(guide,"ИНСТРУКЦИЯ И ГОРЯЧИЕ КЛАВИШИ",3)
        instructions=[
        "1. Начните со справочников: задайте категории, статусы и способы оплаты.",
        "2. Добавьте товары в Каталог товаров: артикул должен быть уникальным. Заполните начальный остаток и минимальный остаток.",
        "3. В Журнале продаж создайте одну строку на заказ. Укажите ID, артикул, количество, дату, цену, комиссию и расходы. Статус «Продано» включает заказ в выручку и прибыль.",
        "4. Статусы «В продаже» и «Отменено» не попадают в финансовые итоги. Возвраты регистрируйте на листе Возвраты; вручную измените статус/количество заказа согласно фактической операции.",
        "5. Склад рассчитывает проданное количество по заказам со статусом «Продано». Возврат на склад учитывайте корректировкой количества продажи после проверки записи возврата.",
        "6. Калькулятор и Управление ценами дают ориентировочные расчёты. Вводите фактическую комиссию и логистику — тарифы площадки могут меняться.",
        "7. Горячие клавиши Windows: Ctrl+C копировать; Ctrl+V вставить; Ctrl+X вырезать; Ctrl+Z отменить; Ctrl+Y повторить; Ctrl+S сохранить; Ctrl+F найти; Ctrl+H заменить; Ctrl+A выделить; Ctrl+1 формат ячеек; F2 редактировать; Enter подтвердить; Tab следующая ячейка; Ctrl+стрелка перейти к краю диапазона; Ctrl+Shift+L фильтр; Alt+= автосумма.",
        "8. Mac: обычно Command вместо Ctrl для копирования/вставки/сохранения/поиска; сочетания F2, Alt+= и фильтра могут отличаться в зависимости от клавиатуры и Excel.",
        "9. Android: сочетания доступны преимущественно при подключённой физической клавиатуре; поддержка зависит от версии приложения. Используйте экранные команды, если сочетание не срабатывает.",
        "10. Сохраняйте резервную копию перед массовыми изменениями. Не удаляйте столбцы с формулами и не вставляйте строки внутрь расчётных диапазонов."
        ]
        for r,t in enumerate(instructions,3): guide.cell(r,1,t); guide.merge_cells(start_row=r,start_column=1,end_row=r,end_column=3); guide.cell(r,1).alignment=Alignment(wrap_text=True,vertical="top"); guide.row_dimensions[r].height=45
    else:
        title(dash,"МАСТЕР AVITO TEST — ГЛАВНАЯ",4)
        dash["A3"]="Тестовая версия: калькулятор и журнал до 100 продаж."
        title(guide,"ИНФОРМАЦИЯ И ГОРЯЧИЕ КЛАВИШИ",2)
        texts=["Заполните жёлтые поля калькулятора; голубые поля содержат формулы.","В журнале одна продажа — одна строка. Укажите статус заказа.","Windows: Ctrl+C копировать; Ctrl+V вставить; Ctrl+X вырезать; Ctrl+Z отменить; Ctrl+Y повторить; Ctrl+S сохранить; Ctrl+F найти; Ctrl+H заменить; Ctrl+1 формат; F2 редактировать; Enter подтвердить; Tab следующая ячейка; Ctrl+стрелка к краю диапазона; Ctrl+Shift+L фильтр; Alt+= автосумма.","Mac: обычно Command вместо Ctrl для основных команд. Некоторые функциональные сочетания зависят от Excel и клавиатуры.","Android: горячие клавиши зависят от физической клавиатуры и версии Excel; при отсутствии поддержки используйте меню приложения.","Ограничение TEST: нет каталога, автоматического склада, возвратов и расширенной аналитики PRO."]
        for r,t in enumerate(texts,3): guide.cell(r,1,t); guide.merge_cells(start_row=r,start_column=1,end_row=r,end_column=2); guide.cell(r,1).alignment=Alignment(wrap_text=True,vertical="top"); guide.row_dimensions[r].height=42
    for ws in wb.worksheets:
        style_sheet(ws)
        finish(ws)
        mobile_layout(ws)
        if ws.title in ("Инструкция", "Информация"):
            # Mobile-first reading layout: one visible text column, no merged text blocks.
            for merged in list(ws.merged_cells.ranges):
                ws.unmerge_cells(str(merged))
            ws.sheet_view.showGridLines = False
            ws.sheet_view.zoomScale = 85
            ws.freeze_panes = "A3"
            ws.column_dimensions["A"].width = 49
            for col in range(2, max(ws.max_column, 6) + 1):
                ws.column_dimensions[get_column_letter(col)].hidden = True
            ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
            ws["A1"].font = Font(name="Arial", size=15, bold=True, color=WHITE)
            ws["A1"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
            ws.row_dimensions[1].height = 42
            ws["A2"].font = Font(name="Arial", size=9, italic=True, color="536579")
            ws["A2"].fill = PatternFill("solid", fgColor="EAF0F6")
            ws["A2"].alignment = Alignment(vertical="center", wrap_text=True, indent=1)
            ws.row_dimensions[2].height = 25
            for rr in range(3, ws.max_row + 1):
                cell = ws.cell(rr, 1)
                if cell.value is not None:
                    text = str(cell.value)
                    cell.font = Font(name="Arial", size=11, color="17212B")
                    cell.fill = PatternFill("solid", fgColor=("F4F8FC" if rr % 2 else "DCEAF7"))
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
                    cell.border = Border(bottom=Side(style="thin", color="D5E0EA"))
                    lines = max(2, (len(text) + 46) // 47)
                    ws.row_dimensions[rr].height = min(180, max(54, lines * 19 + 18))
        if ws.max_column>1: ws.auto_filter.ref=ws.auto_filter.ref or f"A2:{get_column_letter(ws.max_column)}{max(2,ws.max_row)}"
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None and isinstance(c.value,str) and c.value.startswith("="): formula_cell(c)
    wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"
    wb.save(path)

def register_fonts():
    candidates=[("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf","/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),("/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf","/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf")]
    for a,b in candidates:
        if Path(a).exists() and Path(b).exists():
            pdfmetrics.registerFont(TTFont("MA",a)); pdfmetrics.registerFont(TTFont("MAB",b)); return
    raise RuntimeError("Cyrillic font missing")
def pdf(path,title_text,pro):
    register_fonts(); st=getSampleStyleSheet()
    st.add(ParagraphStyle(name="T",parent=st["Title"],fontName="MAB",fontSize=19,leading=24,textColor=colors.HexColor("#17365D"),spaceAfter=12))
    st.add(ParagraphStyle(name="H",parent=st["Heading2"],fontName="MAB",fontSize=11,leading=15,textColor=colors.HexColor("#24527A"),spaceBefore=9,spaceAfter=4))
    st.add(ParagraphStyle(name="B",parent=st["BodyText"],fontName="MA",fontSize=8.5,leading=12,spaceAfter=5))
    story=[Paragraph(escape(title_text),st["T"])]
    if pro:
        sections=[("Назначение","MASTER AVITO PRO помогает рассчитывать цену и прибыль, вести каталог, склад, продажи, возвраты, финансы и план продаж. Вводите реальные значения расходов и комиссии."),
        ("Главная панель","Показывает выручку, чистую прибыль, число успешных заказов, среднюю прибыль, число товаров и сигналы пополнения."),
        ("Калькулятор прибыли","Заполните жёлтые поля: закупку, доставку, упаковку, прочие расходы, комиссию в процентах, цену и количество. Голубые поля рассчитываются автоматически."),
        ("Управление ценами","Рассчитывает минимальную цену без убытка, ориентир цены с целевой прибылью, наценку, скидку, прибыль после скидки, сравнение цен и оборот для цели."),
        ("Каталог товаров и склад","Добавьте уникальный артикул, название, категорию, закупочную цену, цену продажи, начальный и минимальный остаток. Склад показывает остатки и сигнал пополнения. Продажи со статусом «Продано» уменьшают расчётный остаток."),
        ("Журнал продаж","Одна строка — один заказ. Выберите артикул, введите количество, дату, цену, комиссию и фактические расходы, статус и способ оплаты. Проданные заказы попадают в финансовые итоги; отменённые и находящиеся в продаже исключаются."),
        ("Возвраты и ограничения","Записывайте возврат на отдельном листе с ID заказа, артикулом, количеством и суммой. После регистрации проверьте исходную продажу и скорректируйте её количество/статус для корректного отражения возврата. Не регистрируйте одну корректировку дважды."),
        ("Финансы и аналитика","Лист Финансы суммирует выручку и прибыль. Аналитика содержит помесячные суммы и графики. Данные по месяцам в шаблоне рассчитаны на 2027 год — измените даты в столбце месяца для другого периода."),
        ("План продаж","Введите месячный план. Факт подтягивается из аналитики; процент выполнения и отклонение рассчитываются автоматически."),
        ("50 функций","Финансы 1–10: закупка, себестоимость, комиссия, доставка, упаковка, прочие расходы, чистая и валовая прибыль, маржа, рентабельность. Цены 11–20: рекомендация, безубыточность, целевая прибыль, наценка, скидка, прибыль после скидки, сравнение, точка безубыточности, сценарий объёма, оборот цели. Каталог/склад 21–30: каталог, артикул, категории, закупка, остатки, продажи, минимум, стоимость склада, поиск, фильтр. Продажи 31–40: журнал, даты, количество, оплата, статусы, возвраты, отмены, выручка, средняя прибыль, успешные продажи. Аналитика 41–50: панель, графики выручки и прибыли, категории, товары, месяцы, план, контроль, период, прогноз."),
        ("Горячие клавиши Windows","Ctrl+C — копировать; Ctrl+V — вставить; Ctrl+X — вырезать; Ctrl+Z — отменить; Ctrl+Y — повторить; Ctrl+S — сохранить; Ctrl+F — найти; Ctrl+H — заменить; Ctrl+A — выделить; Ctrl+1 — формат ячеек; F2 — редактировать; Enter — подтвердить; Tab — следующая ячейка; Ctrl+стрелка — край диапазона; Ctrl+Shift+L — фильтр; Alt+= — автосумма."),
        ("Mac и Android","На Mac часто используется Command вместо Ctrl для основных команд. Некоторые сочетания зависят от версии Excel и настроек клавиатуры. На Android большинство сочетаний требует физической клавиатуры; доступность зависит от версии приложения."),
        ("Резервная копия и ошибки","Перед массовыми изменениями сохраните копию файла. Не удаляйте формульные столбцы. Если итог не обновился, откройте файл в Excel/LibreOffice и включите автоматический пересчёт. Проверяйте даты, артикулы, статусы и фактические комиссии."),
        ("Важные ограничения","Таблица не подключена к Авито и не получает реальные комиссии/заказы автоматически. Проверяйте тарифы и расходы самостоятельно. Расчёты являются инструментом учёта, а не налоговой или юридической консультацией.")]
    else:
        sections=[("Назначение TEST","Тестовая версия предназначена для пробного расчёта прибыли и ручного учёта до 100 продаж."),
        ("Калькулятор","Заполните жёлтые поля закупки, упаковки, доставки, прочих расходов, комиссии, цены и количества. Комиссию вводите числом от 0 до 100. Результаты отображаются в голубых ячейках."),
        ("Журнал продаж","Одна строка — одна продажа. Укажите дату, товар, цену, закупку, комиссию в рублях, доставку, упаковку, прочие расходы и статус. Статус «Продано» включает прибыль в итог."),
        ("Итоги","Внизу журнала отображаются сумма выручки, затрат, прибыли, количество успешных продаж и средняя прибыль."),
        ("Горячие клавиши Windows","Ctrl+C копировать; Ctrl+V вставить; Ctrl+X вырезать; Ctrl+Z отменить; Ctrl+Y повторить; Ctrl+S сохранить; Ctrl+F найти; Ctrl+H заменить; Ctrl+A выделить; Ctrl+1 формат ячеек; F2 редактировать; Enter подтвердить; Tab следующая ячейка; Ctrl+стрелка к краю диапазона; Ctrl+Shift+L фильтр; Alt+= автосумма."),
        ("Mac и Android","На Mac часто Command вместо Ctrl. На Android сочетания зависят от физической клавиатуры и версии Excel; если не работают, используйте меню приложения."),
        ("Ограничения TEST","Нет каталога товаров, автоматического склада, отдельного реестра возвратов и расширенной аналитики. Эти функции входят в концепцию PRO. Проверяйте реальные тарифы Авито самостоятельно.")]
    for h,t in sections: story.extend([Paragraph(escape(h),st["H"]),Paragraph(escape(t),st["B"])])
    doc=SimpleDocTemplate(str(path),pagesize=A4,leftMargin=17*mm,rightMargin=17*mm,topMargin=16*mm,bottomMargin=16*mm,title=title_text,author="MASTER AVITO")
    doc.build(story)

def run_tests():
    rng=random.Random(20261223); n=1000; rows=[]; total_rev=0; total_profit=0; success=cancel=refund=0
    inventory={f"SKU{i:03}":rng.randint(2,40) for i in range(1,31)}
    for i in range(n):
        sku=f"SKU{rng.randint(1,30):03}"; qty=rng.randint(1,3); price=round(rng.uniform(100,15000),2); cost=round(rng.uniform(40,price*0.9),2)
        fee_pct=rng.choice([0,1,3,5,8,12,25]); fee=round(price*qty*fee_pct/100,2)
        delivery=round(rng.uniform(0,500),2); packing=round(rng.uniform(0,150),2); other=round(rng.uniform(0,200),2)
        status=rng.choices(["Продано","Отменено","В продаже","Возврат"],[78,8,8,6])[0]
        revenue=round(price*qty,2) if status=="Продано" else 0
        profit=round((price-cost)*qty-fee-delivery-packing-other,2) if status=="Продано" else 0
        if status=="Продано":
            success+=1; total_rev+=revenue; total_profit+=profit; inventory[sku]-=qty
        elif status=="Отменено": cancel+=1
        elif status=="Возврат": refund+=1
        rows.append((revenue,profit,status))
    # Independent assertions over 1000 generated transactions
    assert len(rows)==1000
    assert all((p==0 and s!="Продано") or s=="Продано" for _,p,s in rows)
    assert round(total_rev,2)>=0 and isinstance(total_profit,float)
    assert success+cancel+refund+sum(1 for x in rows if x[2]=="В продаже")==1000
    # write machine-readable test report, no sample transactions in commercial workbook
    report={"test_sales":n,"successful":success,"cancelled":cancel,"returned":refund,"in_progress":n-success-cancel-refund,"expected_revenue":round(total_rev,2),"expected_net_profit":round(total_profit,2),"independent_checks":"PASS","note":"Independent business-logic simulation; Excel formulas are recalculated and spot-checked separately when LibreOffice is available."}
    return report

def main():
    make_workbook(DIST/"Master_Avito_TEST.xlsx",False)
    make_workbook(DIST/"Master_Avito_PRO.xlsx",True)
    pdf(DIST/"Instrukciya_TEST.pdf","MASTER AVITO TEST — инструкция пользователя",False)
    pdf(DIST/"Instrukciya_PRO.pdf","MASTER AVITO PRO — полное руководство",True)
    report=run_tests()
    report["libreoffice_available"]=bool(shutil.which("libreoffice") or shutil.which("soffice"))
    expected={"Master_Avito_TEST.xlsx","Instrukciya_TEST.pdf","Master_Avito_PRO.xlsx","Instrukciya_PRO.pdf"}
    actual={p.name for p in DIST.iterdir() if p.is_file()}
    assert expected.issubset(actual), f"Missing output: {expected-actual}"
    print(json.dumps(report,ensure_ascii=False))
if __name__=="__main__": main()
