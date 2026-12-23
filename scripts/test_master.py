from pathlib import Path
from openpyxl import load_workbook
from datetime import date
import random, subprocess, shutil, json, math, sys

ROOT=Path(__file__).resolve().parents[1]
DIST=ROOT/"dist"; QA=DIST/"qa"; QA.mkdir(exist_ok=True)
src=DIST/"Master_Avito_PRO.xlsx"
rng=random.Random(741852)
wb=load_workbook(src)
cat=wb["Каталог товаров"]; sales=wb["Журнал продаж"]
for i in range(1,31):
    r=i+2
    cat.cell(r,1,f"T{i:03}"); cat.cell(r,2,f"Тестовый товар {i}"); cat.cell(r,3,"Другое")
    cat.cell(r,4,round(rng.uniform(100,3000),2)); cat.cell(r,5,round(rng.uniform(500,5000),2))
    cat.cell(r,6,2000); cat.cell(r,7,5)
expected_rev=0.0; expected_profit=0.0; success=cancel=returned=pending=0
expected_sold={f"T{i:03}":0 for i in range(1,31)}
rows=[]
for i in range(1000):
    r=i+3; sku=f"T{rng.randint(1,30):03}"
    c_row=int(sku[1:])+2; cost=float(cat.cell(c_row,4).value)
    qty=rng.randint(1,3); price=round(rng.uniform(350,8000),2)
    fee=round(rng.uniform(0,price*qty*.18),2); delivery=round(rng.uniform(0,250),2)
    pack=round(rng.uniform(0,100),2); other=round(rng.uniform(0,80),2)
    status=rng.choices(["Продано","Отменено","Возврат","В продаже"],[75,10,5,10])[0]
    sales.cell(r,1,f"ORD{i+1:04}"); sales.cell(r,2,sku); sales.cell(r,4,qty)
    sales.cell(r,5,date(2027,rng.randint(1,12),rng.randint(1,28)))
    sales.cell(r,6,price); sales.cell(r,8,fee); sales.cell(r,9,delivery)
    sales.cell(r,10,pack); sales.cell(r,11,other); sales.cell(r,14,status); sales.cell(r,15,"Карта")
    if status=="Продано":
        rev=round(price*qty,2); prof=round((price-cost)*qty-fee-delivery-pack-other,2)
        expected_rev+=rev; expected_profit+=prof; success+=1; expected_sold[sku]+=qty
    elif status=="Отменено": cancel+=1
    elif status=="Возврат": returned+=1
    else: pending+=1
    rows.append((r,status))
qa_file=QA/"formula_check.xlsx"; wb.save(qa_file)
lo=shutil.which("libreoffice") or shutil.which("soffice")
if not lo: raise RuntimeError("LibreOffice unavailable: cannot verify cached Excel formula results")
out=QA/"recalc"; out.mkdir(exist_ok=True)
p=subprocess.run([lo,"-env:UserInstallation=file://"+str(QA/"lo_profile"),"--headless","--convert-to","xlsx","--outdir",str(out),str(qa_file)],capture_output=True,text=True,timeout=180)
recalc=out/qa_file.name
if not recalc.exists(): raise RuntimeError("LibreOffice recalculation failed: "+p.stdout+" "+p.stderr)
calc=load_workbook(recalc,data_only=True)
cs=calc["Журнал продаж"]; cf=calc["Финансы"]; cc=calc["Каталог товаров"]
errors=[]
actual_rev=0; actual_profit=0
for r,status in rows:
    rev=cs.cell(r,12).value; profit=cs.cell(r,13).value
    er=round(float(cs.cell(r,6).value)*int(cs.cell(r,4).value),2) if status=="Продано" else 0
    ec=round((float(cs.cell(r,6).value)-float(cs.cell(r,7).value))*int(cs.cell(r,4).value)-float(cs.cell(r,8).value)-float(cs.cell(r,9).value)-float(cs.cell(r,10).value)-float(cs.cell(r,11).value),2) if status=="Продано" else 0
    if rev is None or abs(float(rev)-er)>0.02: errors.append(f"row {r} revenue {rev} != {er}")
    if profit is None or abs(float(profit)-ec)>0.02: errors.append(f"row {r} profit {profit} != {ec}")
    actual_rev+=float(rev or 0); actual_profit+=float(profit or 0)
if abs(actual_rev-expected_rev)>0.05: errors.append(f"total revenue {actual_rev} != {expected_rev}")
if abs(actual_profit-expected_profit)>0.05: errors.append(f"total profit {actual_profit} != {expected_profit}")
if abs(float(cf["B3"].value or 0)-expected_rev)>0.05: errors.append("Finance revenue total mismatch")
if abs(float(cf["B4"].value or 0)-expected_profit)>0.05: errors.append("Finance profit total mismatch")
for i in range(1,31):
    r=i+2; sku=f"T{i:03}"
    actual=cc.cell(r,9).value
    expected=2000-expected_sold[sku]
    if actual is None or abs(float(actual)-expected)>0.01: errors.append(f"stock {sku}: {actual} != {expected}")
report={"test_sales":1000,"successful":success,"cancelled":cancel,"returned":returned,"in_progress":pending,
        "expected_revenue":round(expected_rev,2),"excel_revenue":round(actual_rev,2),
        "expected_net_profit":round(expected_profit,2),"excel_net_profit":round(actual_profit,2),
        "formula_rows_checked":1000,"stock_items_checked":30,"errors":len(errors),"status":"PASS" if not errors else "FAIL",
        "details":errors[:30],"recalculation":"LibreOffice"}
(DIST/"test_report.json").write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
print(json.dumps(report,ensure_ascii=False))
if errors: sys.exit(1)
