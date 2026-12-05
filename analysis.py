"""Run: python analysis.py "Global Chocolate Sales Dataset.xlsx" --out results
Dependencies: pandas openpyxl xlsxwriter matplotlib reportlab
"""
import argparse
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from matplotlib.ticker import FuncFormatter
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.utils import simpleSplit
from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, XPreformatted
from xml.sax.saxutils import escape

DAX = """Total Revenue = SUM('Cleaned_Data'[Revenue])
Revenue per Box = DIVIDE([Total Revenue], SUM('Cleaned_Data'[Boxes Shipped]))"""
CURRENCY = '"₹"#,##0.00'
DIMENSIONS = ["Country", "Sales Person", "Product", "Category"]
TITLE = "Global Chocolate Sales"
HTML = """<!doctype html><html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Global Chocolate Sales</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#f5f1ea;color:#30231c;font:15px system-ui}
header{background:#33231d;color:#fff4df;padding:30px max(20px,calc((100vw - 1120px)/2))}
h1{font-size:clamp(26px,4vw,44px);margin:0}h2{margin-top:0}p{line-height:1.5}
main{max-width:1160px;margin:auto;padding:20px}.filters,.grid,.kpis{display:grid;gap:14px}
.filters{grid-template-columns:repeat(auto-fit,minmax(165px,1fr));align-items:end}
.grid{grid-template-columns:repeat(auto-fit,minmax(min(100%,460px),1fr))}
.kpis{grid-template-columns:repeat(auto-fit,minmax(165px,1fr));margin:18px 0}
article,.filters{background:white;border:1px solid #e6dbce;border-radius:12px;padding:16px}
label{display:grid;gap:6px}select,button{width:100%;padding:8px;border:1px solid #b7a493;border-radius:6px;background:white;color:inherit}
button{cursor:pointer;background:#633b2d;color:white}strong{display:block;font-size:22px;margin-top:6px}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th,td{text-align:right;padding:7px 3px;border-bottom:1px solid #eee5dd}
th:first-child,td:first-child{text-align:left}small{display:block;margin-top:12px}
.bar{height:7px;background:#a85a3c;border-radius:4px}.chart{overflow-x:auto}svg{min-width:435px;width:100%;height:auto}
</style>
<header><h1>Global Chocolate Sales</h1><p>January–September 2023 · INR · September contains one day of data</p></header>
<main><div class="filters" id="filters"></div><div class="kpis" id="kpis" aria-live="polite"></div>
<section class="grid">
<article><h2>Monthly revenue</h2><div class="chart" id="trend"></div><p>Compare revenue across months for the selected filters. Treat September as partial when assessing growth or setting targets.</p></article>
<article><h2>Country performance</h2><div id="country"></div><p>Revenue and revenue per box show scale and sales yield. Compare product mix across markets before testing pricing changes.</p></article>
<article><h2>Sales team leaderboard</h2><div id="team"></div><p>Salespeople are ranked by revenue within the current selection. Use boxes and revenue per box to guide follow-up on territory, volume, and mix.</p></article>
<article><h2>Product mix</h2><label>Rank products by<select id="metric"><option value="0">Revenue</option><option value="1">Boxes shipped</option><option value="2">Revenue per box</option></select></label><div id="product"></div><p>Switch between revenue and boxes to find high-volume products with low revenue per box. Confirm unit costs before changing the mix.</p></article>
</section></main><script>
const rows = __DATA__;
const labels = ['Month','Country','Salesperson','Product','Category'];
const money = new Intl.NumberFormat('en-GB',{style:'currency',currency:'INR',currencyDisplay:'narrowSymbol'});
const integer = new Intl.NumberFormat('en-GB');
const esc = s => String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const months = [...new Set(rows.map(r=>r[0]))].sort();
const f = document.getElementById('filters');
labels.forEach((label,i)=>{
  const options=[...new Set(rows.map(r=>r[i]))].sort().map(v=>'<option>'+esc(v)+'</option>').join('');
  f.insertAdjacentHTML('beforeend','<label>'+label+'<select aria-label="'+label+'"><option value="">All</option>'+options+'</select></label>');
});
f.insertAdjacentHTML('beforeend','<button type="button">Reset filters</button>');
const selects=[...f.querySelectorAll('select')];
const metric=document.getElementById('metric');
const totals = selected => selected.reduce(([rev,boxes],r)=>[rev+r[5],boxes+r[6]],[0,0]);
const yieldPerBox = (r,b) => b ? r/100/b : 0;
function group(selected,i){
  const values=new Map();
  selected.forEach(r=>{const v=values.get(r[i])||[0,0];values.set(r[i],[v[0]+r[5],v[1]+r[6]]);});
  return values;
}
function table(id, values, key){
  const ranked=[...values].map(([name,[rev,boxes]])=>[name,[rev,boxes,yieldPerBox(rev,boxes)]]).sort((a,b)=>b[1][key]-a[1][key]);
  const max=ranked[0]?.[1][key]||1;
  document.getElementById(id).innerHTML=ranked.length ? '<table><thead><tr><th>Name</th><th>Revenue</th><th>Boxes</th><th>INR/box</th></tr></thead><tbody>'+
    ranked.map(([name,[rev,boxes,perBox]])=>'<tr><td>'+esc(name)+'<div class="bar" style="width:'+([rev,boxes,perBox][key]/max*100)+'%"></div></td><td>'+money.format(rev/100)+'</td><td>'+integer.format(boxes)+'</td><td>'+money.format(perBox)+'</td></tr>').join('')+'</tbody></table>' : '<p>No sales match these filters.</p>';
}
function render(){
  const selected=rows.filter(r=>selects.every((s,i)=>!s.value||s.value===r[i]));
  const [rev,boxes]=totals(selected);
  document.getElementById('kpis').innerHTML=[['Total revenue',money.format(rev/100)],['Boxes shipped',integer.format(boxes)],['Revenue per box',boxes?money.format(yieldPerBox(rev,boxes)):'—'],['Sales rows',integer.format(selected.length)]].map(([l,v])=>'<article>'+l+'<strong>'+v+'</strong></article>').join('');
  table('country',group(selected,1),0);
  table('team',group(selected,2),0);
  table('product',group(selected,3),Number(metric.value));
  const byMonth=group(selected,0);
  const data=(selects[0].value?[selects[0].value]:months).map(m=>[m,byMonth.get(m)?.[0]||0]);
  const max=Math.max(1,...data.map(p=>p[1]));
  const step=430/data.length;
  document.getElementById('trend').innerHTML='<svg viewBox="0 0 500 225" role="img" aria-label="Monthly revenue in INR millions"><text x="0" y="14" font-size="10">INR millions</text>'+[0,.5,1].map(p=>'<path d="M45 '+(185-p*145)+' H490" stroke="#ddd1c5"/><text x="0" y="'+(189-p*145)+'" font-size="10">'+(max*p/1e8).toFixed(1)+'</text>').join('')+data.map(([m,r],i)=>{
    const x=47+i*step, h=145*r/max;
    return '<rect tabindex="0" aria-label="'+m+' '+money.format(r/100)+'" x="'+x+'" y="'+(185-h)+'" width="'+Math.min(42,step-5)+'" height="'+h+'" fill="'+(m==='2023-09'?'#bd9263':'#854632')+'"><title>'+m+' '+money.format(r/100)+'</title></rect><text x="'+x+'" y="204" font-size="10">'+m.slice(2)+'</text>';
  }).join('')+'</svg>';
}
selects.forEach(s=>s.addEventListener('change',render));
metric.addEventListener('change',render);
f.querySelector('button').addEventListener('click',()=>{selects.forEach(s=>s.value='');metric.value='0';render();});
render();
</script></html>"""


def clean_data(source):
    """Keep source values separately and standardize named transaction fields."""
    raw = pd.read_excel(source, sheet_name="Data", header=3, usecols="C:I")
    data = raw.rename(columns={"Amount": "Revenue", "Boxes": "Boxes Shipped"}).copy()
    for field in DIMENSIONS:
        data[field] = data[field].astype("string").str.strip()
    data["Date"] = pd.to_datetime(data["Date"], errors="raise")
    amounts = data["Revenue"].astype(str).str.replace(r"[₹,\s]", "", regex=True)
    data["Revenue"] = pd.to_numeric(amounts, errors="raise").round(2)
    data["Revenue Paise"] = (100 * data["Revenue"]).round().astype("int64")
    data["Boxes Shipped"] = pd.to_numeric(data["Boxes Shipped"], errors="raise").astype("int64")
    data["Month"] = data["Date"].dt.strftime("%Y-%m")
    assert not data.isna().any().any()
    assert not raw.duplicated().any()
    assert not data.drop(columns=["Month", "Revenue Paise"]).duplicated().any()
    assert data["Boxes Shipped"].gt(0).all() and data["Revenue"].ge(0).all()
    assert abs(raw["Amount"].sum() - data["Revenue Paise"].sum() / 100) < 0.005
    return raw, data


def segment(data, field):
    """Aggregate exact revenue in paise, then compute the weighted ratio."""
    result = data.groupby(field).agg(
        paise=("Revenue Paise", "sum"),
        boxes=("Boxes Shipped", "sum"),
        rows=("Revenue Paise", "size"),
    )
    result["Revenue"] = result.pop("paise") / 100
    result["Revenue per Box"] = result["Revenue"] / result["boxes"]
    return result if field == "Month" else result.sort_values("Revenue", ascending=False)


def export_workbook(out, raw, data, tables, kpis, log):
    with pd.ExcelWriter(out, engine="xlsxwriter", datetime_format="yyyy-mm-dd",
                        engine_kwargs={"options": {"strings_to_formulas": False}}) as writer:
        book = writer.book
        header = book.add_format({"bold": True, "bg_color": "#603E31", "font_color": "#FFFFFF"})
        money = book.add_format({"num_format": CURRENCY})
        integer = book.add_format({"num_format": "#,##0"})
        date = book.add_format({"num_format": "yyyy-mm-dd"})
        top = book.add_format({"bg_color": "#DFEDD9", "font_color": "#235035"})
        bottom = book.add_format({"bg_color": "#F7E0D8", "font_color": "#832F22"})

        def write_table(frame, name, start=0):
            frame.to_excel(writer, sheet_name=name, index=False, startrow=start)
            sheet = writer.sheets[name]
            for idx, column in enumerate(frame):
                kind = None
                if column in {"Revenue", "Revenue per Box", "Amount"}:
                    kind = money
                    rendered = frame[column].map(lambda x: f"₹{x:,.2f}")
                elif pd.api.types.is_datetime64_any_dtype(frame[column]):
                    kind = date
                    rendered = frame[column].dt.strftime("%Y-%m-%d")
                elif pd.api.types.is_integer_dtype(frame[column]):
                    kind = integer
                    rendered = frame[column].map(lambda x: f"{x:,}")
                else:
                    rendered = frame[column].astype(str)
                width = max(len(str(column)), rendered.str.len().max()) + 5
                previous = sheet.col_info.get(idx)
                sheet.set_column(idx, idx, max(width, previous[0] if previous else 0), kind)
                sheet.write(start, idx, column, header)
                if column == "Revenue" and len(frame) > 1:
                    for rule, fmt in [("top", top), ("bottom", bottom)]:
                        sheet.conditional_format(start + 1, idx, start + len(frame), idx,
                                                 {"type": rule, "value": 1, "format": fmt})
            sheet.freeze_panes(1, 0)
            return sheet

        for name, frame in [
            ("Raw_Data", raw),
            ("Cleaned_Data", data.drop(columns="Revenue Paise")),
            ("Summary_KPIs", kpis),
            ("Cleaning_Log", pd.DataFrame(log, columns=["Check", "Rows affected", "Decision"])),
        ]:
            sheet = write_table(frame, name)
            sheet.autofilter(0, 0, len(frame), len(frame.columns) - 1)

        start = 0
        for field, table in tables.items():
            frame = table.reset_index().rename(columns={field: "Name", "boxes": "Boxes Shipped", "rows": "Sales Rows"})
            frame.insert(0, "Breakdown", field)
            sheet = write_table(frame, "Analysis_Tables", start)
            start += len(frame) + 3


def export_dashboard(out, data):
    fields = ["Month", *DIMENSIONS, "Revenue Paise", "Boxes Shipped"]
    rows = list(data[fields].itertuples(index=False, name=None))
    payload = json.dumps(rows, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")
    out.write_text(HTML.replace("__DATA__", payload), encoding="utf-8")


def export_report(out, data, tables, log, findings, recommendations):
    styles = getSampleStyleSheet()
    story = []
    def paragraph(value, style="BodyText"):
        story.append(Paragraph(escape(value), styles[style]))

    paragraph(TITLE, "Title")
    paragraph("Executive Summary", "Heading1")
    total = data["Revenue Paise"].sum() / 100
    boxes = int(data["Boxes Shipped"].sum())
    paragraph(f"INR {total:,.2f} in revenue across {boxes:,} boxes and {len(data):,} sales rows. "
              f"Weighted revenue per box was INR {total/boxes:,.2f}.")
    paragraph("Methodology", "Heading2")
    paragraph("The Data tab supplies the transaction rows. Revenue per box divides aggregate revenue by aggregate boxes. "
              "Country, product, sales team, category, and calendar month were reconciled to the source totals.")
    paragraph("Cleaning Log", "Heading2")
    for check, affected, decision in log:
        paragraph(f"{check} ({affected:,} rows): {decision}")
    paragraph("Key Findings", "Heading2")
    for finding in findings:
        paragraph(finding)
    story.append(PageBreak())
    paragraph("Charts", "Heading1")
    for field, title, note in [
        ("Month", "Monthly revenue", "August leads the series, while April is the weakest comparable month. Treat September as partial when setting targets."),
        ("Country", "Country revenue", "India leads in total revenue and the UK leads in revenue per box. Use product mix within each market to investigate the difference."),
    ]:
        values = tables[field]["Revenue"] / 1e6
        fig, ax = plt.subplots(figsize=(8, 2.6))
        if field == "Month":
            ax.bar(values.index, values, color=["#ae865b" if v == "2023-09" else "#854632" for v in values.index])
            ax.tick_params(axis="x", labelrotation=30)
            ax.set_xlabel("Month (September partial)")
            ax.set_ylabel("Revenue (INR millions)")
        else:
            values = values.sort_values()
            ax.barh(values.index, values, color="#854632")
            ax.set_xlabel("Revenue (INR millions)")
            ax.set_ylabel("Country")
        ax.bar_label(ax.containers[0], fmt="%.1f", padding=2, fontsize=7)
        ax.margins(x=.15, y=.18)
        ax.set_title(title)
        ax.spines[["top", "right"]].set_visible(False)
        fig.tight_layout()
        from io import BytesIO
        buffer = BytesIO()
        fig.savefig(buffer, format="png", dpi=170)
        plt.close(fig)
        buffer.seek(0)
        story.append(Image(buffer, width=468, height=152))
        paragraph(note)
    paragraph("Recommendations", "Heading2")
    for item in recommendations:
        paragraph(item)
    paragraph("Limitations", "Heading2")
    paragraph("The file contains one reporting year, a partial September, and no cost, discount, freight, or returns measures. "
              "Recurring seasonality and profit impacts require additional data.")
    story.append(PageBreak())
    paragraph("Appendix · Power BI DAX", "Heading1")
    paragraph("Create each measure separately after importing Cleaned_Data.")
    story.append(XPreformatted(escape(DAX), styles["Code"]))
    paragraph("Appendix · Full Python source", "Heading1")
    code_style = styles["Code"].clone("AppendixCode", fontSize=7, leading=9)
    for line in Path(__file__).read_text(encoding="utf-8").splitlines():
        for chunk in simpleSplit(line, "Courier", 7, 462) if len(line) > 108 else [line]:
            story.append(XPreformatted(escape(chunk or " "), code_style))
    document = SimpleDocTemplate(str(out), title=TITLE, leftMargin=55, rightMargin=55)
    def footer(canvas, doc):
        canvas.setFillColor(colors.HexColor("#603E31"))
        canvas.setFont("Helvetica", 9)
        canvas.drawString(55, 30, TITLE)
        canvas.drawRightString(540, 30, str(doc.page))
    document.build(story, onFirstPage=footer, onLaterPages=footer)


def main():
    parser = argparse.ArgumentParser(description=TITLE)
    parser.add_argument("source", type=Path)
    parser.add_argument("--out", type=Path, default=Path("results"))
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=True)
    raw, data = clean_data(args.source)
    tables = {field: segment(data, field) for field in ["Country", "Sales Person", "Product", "Category", "Month"]}
    total = data["Revenue Paise"].sum() / 100
    boxes = data["Boxes Shipped"].sum()
    for table in tables.values():
        assert int((table["Revenue"] * 100).round().sum()) == int(data["Revenue Paise"].sum())
        assert table["boxes"].sum() == boxes and table["rows"].sum() == len(data)
    kpis = pd.DataFrame([{"Currency": "INR", "Revenue": total, "Boxes Shipped": boxes, "Revenue per Box": total / boxes,
                          "Sales Rows": len(data), "First Date": data.Date.min(), "Last Date": data.Date.max()}])
    text_changed = raw[DIMENSIONS].ne(data[DIMENSIONS]).any(axis=1).sum()
    log = [
        ("Source selection", len(raw), "Read the seven source fields on Data. Omitted layout cells and the Sheet1 summary."),
        ("Dates, revenue and boxes", len(data), "Validated existing Excel dates and numeric fields, exported ISO-style dates and two-decimal INR."),
        ("Text normalization", int(text_changed), "Checked whitespace and preserved source label casing."),
        ("Missing, duplicate and invalid rows", 0, "No missing fields, exact duplicates, negative revenue, or nonpositive box counts."),
        ("Outliers and exclusions", 0, "Retained all positive observations, including the maximum of 2,443 boxes. No transaction rows removed."),
    ]
    country, team, product, month = (tables[k] for k in ["Country", "Sales Person", "Product", "Month"])
    def listing(values):
        return "; ".join(f"{name} INR {row['Revenue']:,.2f}" for name, row in values.iterrows())
    findings = [
        f"India leads with INR {country.loc['India','Revenue']:,.2f}. The UK leads on revenue per box at INR {country.loc['UK','Revenue per Box']:,.2f}.",
        f"Top salespeople: {listing(team.head(3))}. Bottom three, lowest first: {listing(team.tail(3).iloc[::-1])}. "
        f"The first-to-third gap is INR {team.Revenue.iloc[0]-team.Revenue.iloc[2]:,.2f}.",
        f"Top products: {listing(product.head(3))}. 85% Dark Bars shipped 51,482 boxes (volume rank 1), "
        "with INR 30,394,722.54 in revenue (rank 19 of 22) and INR 590.40 per box. 50% Dark Bites shipped 50,201 "
        "boxes (volume rank 2), with INR 32,236,341.13 (rank 15) and INR 642.15 per box.",
        f"August peaks at INR {month.loc['2023-08','Revenue']:,.2f}. September has one day and INR {month.loc['2023-09','Revenue']:,.2f}. "
        f"April is the weakest comparable month at INR {month.loc['2023-04','Revenue']:,.2f}.",
    ]
    recommendations = [
        "Audit discounts, unit costs and freight for 85% Dark Bars and 50% Dark Bites. Test a narrower discount in matched accounts and track contribution per box and volume.",
        "In India, pilot the UK product and pricing mix with a control group. Track contribution and retention alongside revenue per box.",
        "Have Dinanath coach the bottom three on account planning and cross-selling. Compare sales opportunity and assigned accounts before evaluating results, then track incremental contribution.",
    ]
    export_workbook(args.out / "chocolate_sales_cleaned.xlsx", raw, data, tables, kpis, log)
    export_dashboard(args.out / "chocolate_sales_dashboard.html", data)
    export_report(args.out / "chocolate_sales_report.pdf", data, tables, log, findings, recommendations)
    print(kpis.to_string(index=False))
    print(month.to_string(float_format=lambda value: f"{value:,.2f}"))
    print("\n".join(findings))


if __name__ == "__main__":
    main()
