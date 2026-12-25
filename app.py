import io
import zipfile
from datetime import date
from pathlib import Path

import altair as alt
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

BASE = Path(__file__).resolve().parent
CHARTS = BASE / "03_Charts"
CHARTS.mkdir(exist_ok=True)

st.set_page_config(page_title="ShopEasy Practical", layout="wide")


def read(name):
    for folder in (BASE, BASE / "Data", BASE.parent / "Data"):
        if (folder / name).exists():
            return pd.read_csv(folder / name)
    st.error(f"File not found: {name}")
    st.stop()


raw = read("shopeasy_orders.csv")
costs = read("product_costs.csv")
project = read("project_items.csv")
car = read("car_statements.csv")
mnc = read("mnc_segment_revenue.csv")
sources = read("source_register.csv")

name = st.sidebar.text_input("Name")
grid_id = st.sidebar.text_input("GRID")

# ---------- A: cleaning ----------
checks = {
    "Number of rows": len(raw),
    "Number of columns": raw.shape[1],
    "Missing Customer_Name": int(raw["Customer_Name"].isna().sum()),
    "Missing Discount": int(raw["Discount"].isna().sum()),
    "Missing Payment_Mode": int(raw["Payment_Mode"].isna().sum()),
    "Duplicate rows": int(raw.duplicated().sum()),
    # Excel filter ignores capital letters but counts extra spaces
    "City values in filter list": int(raw["City"].str.lower().nunique()),
    "Category values in filter list": int(raw["Category"].str.lower().nunique()),
}
dedup = raw.drop_duplicates()
df = dedup.copy()
for col in ["City", "Category"]:
    df[col] = df[col].str.strip().str.title()
df["Order_Date"] = pd.to_datetime(df["Order_Date"], format="%d-%m-%Y")
df["Discount"] = df["Discount"].fillna(0)
df[["Payment_Mode", "Customer_Name"]] = df[["Payment_Mode", "Customer_Name"]].fillna("Unknown")
df["Revenue"] = (df["Quantity"] * df["Unit_Price"] * (1 - df["Discount"] / 100)).round(2)
df["Order_Month"] = df["Order_Date"].dt.strftime("%Y-%m")
clean = df[df["Status"] == "Completed"].reset_index(drop=True)
if not (BASE / "01_cleaned_orders.csv").exists():
    clean.to_csv(BASE / "01_cleaned_orders.csv", index=False, date_format="%d-%m-%Y")

# ---------- B and C ----------
unit_cost = clean["Product"].map(costs.set_index("Product")["Unit_Cost"])
revenue = clean["Revenue"].sum()
orders = len(clean)
quantity = int(clean["Quantity"].sum())
total_cost = (clean["Quantity"] * unit_cost).sum()
profit = revenue - total_cost
kpis = {
    "Total Revenue": revenue, "Total Orders": orders, "Total Quantity": quantity,
    "Average Order Value": revenue / orders, "Total Cost": total_cost,
    "Profit": profit, "Profit Margin %": profit / revenue * 100,
}


def by(col):
    return clean.groupby(col)["Revenue"].sum().sort_values(ascending=False)


city, category, product = by("City"), by("Category"), by("Product")
month = clean.groupby("Order_Month")["Revenue"].sum().sort_index()
growth = month.pct_change()
insights = {
    "Highest city": city.index[0],
    "Highest city share": f"{city.iloc[0] / revenue:.1%}",
    "Lowest city": city.index[-1],
    "Lowest city share": f"{city.iloc[-1] / revenue:.1%}",
    "Best month": month.idxmax(),
    "Worst month": month.idxmin(),
    "Top category": category.index[0],
    "Top category share": f"{category.iloc[0] / revenue:.1%}",
    "Top product": product.index[0],
    "April growth vs March": f"{growth.iloc[-1]:.1%}",
}

# ---------- D1 to D4: existing PNGs are not overwritten ----------
def save_chart(file, title, draw):
    path = CHARTS / file
    if not path.exists():
        fig, ax = plt.subplots(figsize=(7, 4.5))
        draw(ax)
        ax.set_title(title)
        fig.savefig(path, dpi=120, bbox_inches="tight")
        plt.close(fig)
    return path


def d1(ax):
    ax.bar_label(ax.bar(city.index, city.values), fmt="₹%.0f")
    ax.set_xlabel("City")
    ax.set_ylabel("Revenue (₹)")


def d2(ax):
    ax.pie(category.values, labels=category.index, autopct="%1.1f%%")


def d3(ax):
    ax.plot(month.index, month.values, marker="o")
    ax.set_xlabel("Month")
    ax.set_ylabel("Revenue (₹)")


def d4(ax):
    top = product.head(5)
    ax.barh(top.index, top.values)
    ax.invert_yaxis()
    ax.set_xlabel("Revenue (₹)")
    ax.set_ylabel("Product")


charts = [
    save_chart("D1_city_revenue.png", "City-wise Revenue", d1),
    save_chart("D2_category_share.png", "Category-wise Revenue Share", d2),
    save_chart("D3_monthly_trend.png", "Monthly Revenue Trend", d3),
    save_chart("D4_top5_products.png", "Top 5 Products by Revenue", d4),
]

# ---------- F2 ----------
yearly = mnc.groupby("Year")["Revenue_Million"].sum().to_frame("Total Revenue")
yearly["YoY Growth %"] = (yearly["Total Revenue"].pct_change() * 100).round(2)
rev = mnc.pivot(index="Segment", columns="Year", values="Revenue_Million")
inc = mnc.pivot(index="Segment", columns="Year", values="Operating_Income_Million")
seg = pd.DataFrame({
    "Revenue 2025": rev[2025],
    "Operating Margin %": (inc[2025] / rev[2025] * 100).round(2),
    "Revenue 2022": rev[2022],
    "Growth %": ((rev[2025] / rev[2022] - 1) * 100).round(2),
})


def f2(ax):
    ax.bar_label(ax.bar(seg.index, seg["Growth %"]), fmt="%.1f%%")
    ax.axhline(0, color="black", linewidth=0.8)
    ax.margins(y=0.12)
    ax.set_xlabel("Segment")
    ax.set_ylabel("Growth %")


f2_chart = save_chart("F2_segment_growth.png", "Segment Growth 2022-2025", f2)

# ---------- Screen charts (interactive, no PNG) ----------
def bar(data, x, y, title, horizontal=False, fmt=",.0f"):
    label = alt.Tooltip(f"{y}:Q", format=fmt)
    if horizontal:
        base = alt.Chart(data, title=title).encode(
            y=alt.Y(f"{x}:N", sort=None), x=alt.X(f"{y}:Q"), tooltip=[x, label])
        text = base.mark_text(align="left", dx=3)
    else:
        base = alt.Chart(data, title=title).encode(
            x=alt.X(f"{x}:N", sort=None, axis=alt.Axis(labelAngle=0)),
            y=alt.Y(f"{y}:Q"), tooltip=[x, label])
        text = base.mark_text(dy=-8)
    colour = base.mark_bar().encode(color=alt.Color(f"{x}:N", legend=None))
    st.altair_chart(colour + text.encode(text=alt.Text(f"{y}:Q", format=fmt)), width="stretch")


def donut(data, names, values, title):
    data = data.assign(Share=data[values] / data[values].sum())
    base = alt.Chart(data, title=title).encode(
        theta=alt.Theta(f"{values}:Q", stack=True), color=f"{names}:N",
        order=alt.Order(f"{values}:Q", sort="descending"),
        tooltip=[names, values, alt.Tooltip("Share:Q", format=".1%")])
    arcs = base.mark_arc(innerRadius=60, outerRadius=120)
    text = base.mark_text(radius=145).encode(text=alt.Text("Share:Q", format=".1%"))
    st.altair_chart(arcs + text, width="stretch")


def line(data, x, y, title):
    chart = alt.Chart(data, title=title).mark_line(point=True).encode(
        x=alt.X(f"{x}:O", axis=alt.Axis(labelAngle=0)), y=f"{y}:Q",
        tooltip=[x, alt.Tooltip(f"{y}:Q", format=",.0f")])
    st.altair_chart(chart, width="stretch")


# ---------- Screen ----------
TYPES = ["Objective", "Stakeholder", "KPI", "Scope - Included",
         "Scope - Excluded", "Assumption", "Success Criterion"]
PARTS = ["Context", "Action", "Result"]
CLASSES = ["Public", "Internal", "Confidential", "Highly Sensitive"]
DECISIONS = ["Use", "Use with conditions", "Do not use"]
REASONS = ["Official source", "Licence or attribution",
           "Personal data / No permission", "Unverified"]


def select(options):
    return st.column_config.SelectboxColumn(options=options, required=True)


tabs = st.tabs(["A Cleaning", "B KPIs", "C Insights", "D Dashboard",
                "E Project & CAR", "F Ethics & MNC", "Download"])

with tabs[0]:
    st.subheader("A1, A2: Checks")
    log = {**checks, "Duplicates removed": len(raw) - len(dedup), "Rows remaining": len(dedup)}
    st.dataframe(pd.DataFrame(log.items(), columns=["Check", "Result"]), hide_index=True)
    st.subheader(f"A3 to A5: Cleaned data ({len(clean)} completed orders)")
    st.dataframe(clean, hide_index=True)

with tabs[1]:
    st.subheader("B1, B2: KPIs")
    st.dataframe(pd.DataFrame([(k, round(v, 2)) for k, v in kpis.items()],
                              columns=["KPI", "Value"]), hide_index=True)
    left, right = st.columns(2)
    left.write("B3: City")
    left.dataframe(city)
    right.write("B4: Category")
    right.dataframe(pd.DataFrame({"Revenue": category,
                                  "% of Total": (category / revenue * 100).round(1)}))
    left.write("B5: Product")
    left.dataframe(product)
    right.write("B6: Month")
    right.dataframe(pd.DataFrame({"Revenue": month, "MoM Growth %": (growth * 100).round(2)}))

with tabs[2]:
    st.subheader("C1, C2: Insights")
    st.table(pd.DataFrame([(k, str(v)) for k, v in insights.items()], columns=["Insight", "Value"]))

with tabs[3]:
    st.title("ShopEasy Sales Dashboard")
    cards = st.columns(4)
    cards[0].metric("Total Revenue", f"₹{revenue:,.2f}", border=True)
    cards[1].metric("Total Orders", orders, border=True)
    cards[2].metric("Average Order Value", f"₹{revenue / orders:,.2f}", border=True)
    cards[3].metric("Profit Margin %", f"{profit / revenue * 100:.2f}%", border=True)
    sales = clean.assign(Profit=clean["Revenue"] - clean["Quantity"] * unit_cost)

    def total(col, value="Revenue"):
        return sales.groupby(col)[value].sum().sort_values(ascending=False).reset_index()

    monthly = month.reset_index()
    left, right = st.columns(2)
    with left:
        bar(total("City"), "City", "Revenue", "City-wise Revenue (₹)")
    with right:
        donut(total("Category"), "Category", "Revenue", "Category-wise Revenue Share")
    with left:
        line(monthly, "Order_Month", "Revenue", "Monthly Revenue Trend (₹)")
    with right:
        bar(total("Product").head(5), "Product", "Revenue",
            "Top 5 Products by Revenue (₹)", horizontal=True)

    st.subheader("More analysis")
    left, right = st.columns(2)
    with left:
        bar(total("Category", "Profit"), "Category", "Profit", "Profit by Category (₹)")
    with right:
        bar(total("City", "Profit"), "City", "Profit", "Profit by City (₹)")
    with left:
        donut(total("Payment_Mode"), "Payment_Mode", "Revenue", "Revenue by Payment Mode")
    with right:
        bar(total("Product", "Quantity"), "Product", "Quantity",
            "Quantity Sold by Product", horizontal=True)
    with left:
        bar(sales.groupby("Order_Month").size().reset_index(name="Orders"),
            "Order_Month", "Orders", "Orders per Month")
    with right:
        status = dedup["Status"].value_counts().rename_axis("Status").reset_index(name="Orders")
        donut(status, "Status", "Orders", "Completed vs Cancelled Orders")
    stacked = alt.Chart(sales, title="City and Category Revenue (₹)").mark_bar().encode(
        x=alt.X("City:N", axis=alt.Axis(labelAngle=0)), y="sum(Revenue):Q",
        color="Category:N", tooltip=["City", "Category", "sum(Revenue):Q"])
    st.altair_chart(stacked, width="stretch")

    chosen = st.selectbox("Select city", sorted(city.index))
    st.metric("Revenue of selected city", f"₹{city[chosen]:,.2f}")

with tabs[4]:
    st.subheader("E1: Project items")
    # O=Objective S=Stakeholder K=KPI I=Included E=Excluded A=Assumption C=Success
    codes = dict(zip("OSKIEAC", TYPES))
    project["Category"] = [codes[c] for c in "SKKSACCOOAISEKEOAIKC"]
    project = st.data_editor(project, hide_index=True, width="stretch",
                             disabled=["Item_ID", "Statement"],
                             column_config={"Category": select(TYPES)})
    summary = project["Category"].value_counts().reindex(TYPES, fill_value=0)
    st.dataframe(summary)
    st.write("Total:", int(summary.sum()))

    st.subheader("E2: CAR")
    car["CAR_Part"] = car["Stmt_ID"].map(dict(zip(
        [f"C{i}" for i in range(1, 10)],
        ["Action", "Result", "Result", "Context", "Result", "Context",
         "Action", "Context", "Action"])))
    car = st.data_editor(car, hide_index=True, width="stretch",
                         disabled=["Stmt_ID", "Statement"],
                         column_config={"CAR_Part": select(PARTS)})
    fills = {"{TOP_CITY}": "Highest city", "{TOP_CITY_PCT}": "Highest city share",
             "{TOP_CAT}": "Top category", "{TOP_CAT_PCT}": "Top category share",
             "{APR_GROWTH}": "April growth vs March"}
    sentences = car["Statement"].copy()
    for mark, key in fills.items():
        sentences = sentences.str.replace(mark, str(insights[key]), regex=False)
    car_table = pd.DataFrame({
        p: pd.Series(sentences[car["CAR_Part"] == p].tolist(), dtype=object) for p in PARTS
    }).fillna("")
    st.table(car_table)

with tabs[5]:
    st.subheader("F1: Source register")
    official = ("Public", "Use", REASONS[0])
    licence = ("Public", "Use with conditions", REASONS[1])
    private = ("Confidential", "Do not use", REASONS[2])
    key = [official] * 3 + [licence] * 2 + [private] * 2 + [
        ("Internal", "Do not use", REASONS[2]),
        ("Highly Sensitive", "Do not use", REASONS[2]),
        ("Public", "Do not use", REASONS[3])]
    sources[["Classification", "Decision", "Reason_Code"]] = pd.DataFrame(key)
    sources = st.data_editor(sources, hide_index=True, width="stretch",
                             disabled=list(sources.columns[:-3]),
                             column_config={"Classification": select(CLASSES),
                                            "Decision": select(DECISIONS),
                                            "Reason_Code": select(REASONS)})

    st.subheader("F2: MNC analysis (₹ million, illustrative)")
    st.dataframe(yearly)
    st.dataframe(seg)
    st.success(f"Top segment 2025: {seg['Revenue 2025'].idxmax()}")
    st.success(f"Fastest growing segment: {seg['Growth %'].idxmax()}")
    left, right = st.columns(2)
    with left:
        bar(seg["Growth %"].reset_index(), "Segment", "Growth %",
            "Segment Growth 2022-2025 (%)", fmt=".1f")
    with right:
        line(yearly.reset_index(), "Year", "Total Revenue", "Yearly Total Revenue (₹ million)")
    trend = alt.Chart(mnc, title="Segment Revenue by Year (₹ million)").mark_line(point=True).encode(
        x="Year:O", y="Revenue_Million:Q", color="Segment:N",
        tooltip=["Year", "Segment", "Revenue_Million"])
    st.altair_chart(trend, width="stretch")
    with left:
        bar(seg["Operating Margin %"].reset_index(), "Segment", "Operating Margin %",
            "Operating Margin 2025 (%)", fmt=".1f")
    with right:
        donut(seg["Revenue 2025"].reset_index(), "Segment", "Revenue 2025", "Revenue Share 2025")

    st.subheader("F3: Citation (S01)")
    record = {
        "Company": "Illustrative Corp",
        "Document": "Annual Report",
        "Financial Year": "2025",
        "Publisher": "Illustrative Corp",
        "Source Website": "Official Investor Relations website",
        "URL": "https://investor.illustrativecorp.example/annual-report-2025",
        "Access Date": date.today().strftime("%d-%m-%Y"),
        "Data Used": "Segment revenue and operating income",
        "Usage Notes": "Copyright applies; cite the report",
    }
    st.table(pd.DataFrame(record.items(), columns=["Field", "Value"]))
    r = list(record.values())
    st.write(f"Source: {r[0]}, {r[1]} {r[2]}, published by {r[3]} on its {r[4]} "
             f"({r[5]}), accessed on {r[6]}. Data used: {r[7]}.")


# ---------- Excel file with formulas ----------
def plain(value):
    if pd.isna(value):
        return None
    return value.item() if hasattr(value, "item") else value


def put(ws, rows, row=1, col=1):
    for i, line in enumerate(rows):
        for j, value in enumerate(line):
            ws.cell(row + i, col + j, plain(value))


def table(ws, frame):
    put(ws, [list(frame.columns)] + frame.values.tolist())


def dropdown(ws, cells, source):
    dv = DataValidation(type="list", formula1=source, allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(cells)


def picture(ws, path, cell, width=480):
    img = Image(str(path))
    img.height = int(img.height * width / img.width)
    img.width = width
    ws.add_image(img, cell)


def number_format(ws, cells, fmt):
    for c in cells:
        ws[c].number_format = fmt


def build_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Raw_Data"
    table(ws, raw)

    ws = wb.create_sheet("Clean_Data")
    table(ws, clean.drop(columns=["Order_Date"]).assign(Order_Date=clean["Order_Date"])[list(clean.columns)])
    put(ws, [["Unit_Cost", "Cost"]], col=14)
    for i in range(2, len(clean) + 2):
        ws[f"B{i}"].number_format = "dd-mm-yyyy"
        ws[f"N{i}"] = f"=VLOOKUP(E{i},Costs!$A$2:$C$11,3,FALSE)"
        ws[f"O{i}"] = f"=G{i}*N{i}"
    last = len(clean) + 1

    ws = wb.create_sheet("Cleaning_Log")
    end = len(raw) + 1
    put(ws, [["Check", "Result"]])
    formulas = [
        "=COUNTA(Raw_Data!A:A)-1", "=COUNTA(Raw_Data!1:1)",
        f"=COUNTBLANK(Raw_Data!C2:C{end})", f"=COUNTBLANK(Raw_Data!I2:I{end})",
        f"=COUNTBLANK(Raw_Data!J2:J{end})",
        f"=ROWS(Raw_Data!A2:A{end})-SUMPRODUCT(1/COUNTIF(Raw_Data!A2:A{end},Raw_Data!A2:A{end}))",
        checks["City values in filter list"], checks["Category values in filter list"]]
    put(ws, list(zip(checks, formulas)), row=2)
    put(ws, [["Duplicates removed", len(raw) - len(dedup)],
             ["Rows remaining", len(dedup)]], row=10)
    ws["D1"] = f"Name: {name}   GRID: {grid_id}"

    table(wb.create_sheet("Costs"), costs)

    L = f"Clean_Data!$L$2:$L${last}"
    ws = wb.create_sheet("KPIs")
    put(ws, list(zip(kpis, [
        f"=SUM(Clean_Data!L2:L{last})", f"=COUNTA(Clean_Data!A2:A{last})",
        f"=SUM(Clean_Data!G2:G{last})", "=B1/B2",
        f"=SUM(Clean_Data!O2:O{last})", "=B1-B5", "=B6/B1*100"])))
    number_format(ws, ["B1", "B4", "B5", "B6"], '"₹"#,##0.00')
    ws["B7"].number_format = "0.00"

    ws = wb.create_sheet("Analysis")

    def sums(labels, col, letter, value_col, head):
        put(ws, [head], col=col)
        for i, label in enumerate(labels, start=2):
            ws.cell(i, col, label)
            ws.cell(i, col + 1, f"=SUMIFS({L},Clean_Data!${value_col}$2:${value_col}${last},{letter}{i})")

    sums(city.index, 1, "A", "D", ["City", "Revenue"])
    sums(category.index, 4, "D", "F", ["Category", "Revenue", "% of Total"])
    sums(product.index, 8, "H", "E", ["Product", "Revenue"])
    sums(month.index, 11, "K", "M", ["Month", "Revenue", "MoM Growth %"])
    for i in range(2, len(category) + 2):
        ws[f"F{i}"] = f"=E{i}/KPIs!$B$1"
        ws[f"F{i}"].number_format = "0.0%"
    for i in range(3, len(month) + 2):
        ws[f"M{i}"] = f"=(L{i}-L{i-1})/L{i-1}"
        ws[f"M{i}"].number_format = "0.0%"

    ws = wb.create_sheet("Insights")
    put(ws, [["Insight", "Value"]])
    pick = "=INDEX(Analysis!{a},MATCH({f}(Analysis!{b}),Analysis!{b},0))"
    put(ws, list(zip(insights, [
        pick.format(a="A2:A5", b="B2:B5", f="MAX"), "=MAX(Analysis!B2:B5)/KPIs!B1",
        pick.format(a="A2:A5", b="B2:B5", f="MIN"), "=MIN(Analysis!B2:B5)/KPIs!B1",
        pick.format(a="K2:K5", b="L2:L5", f="MAX"), pick.format(a="K2:K5", b="L2:L5", f="MIN"),
        pick.format(a="D2:D5", b="E2:E5", f="MAX"), "=MAX(Analysis!E2:E5)/KPIs!B1",
        pick.format(a="H2:H11", b="I2:I11", f="MAX"), "=Analysis!M5"])), row=2)
    number_format(ws, ["B3", "B5", "B9", "B11"], "0.0%")

    ws = wb.create_sheet("Dashboard")
    ws["B1"] = "ShopEasy Sales Dashboard"
    ws["B1"].font = Font(bold=True, size=18)
    side = Side(style="medium", color="1F4E78")
    for col, label, ref, fmt in [("B", "Total Revenue", "B1", '"₹"#,##0.00'),
                                 ("D", "Total Orders", "B2", "0"),
                                 ("F", "Average Order Value", "B4", '"₹"#,##0.00'),
                                 ("H", "Profit Margin %", "B7", "0.00")]:
        ws[f"{col}3"] = label
        ws[f"{col}4"] = f"=KPIs!{ref}"
        ws[f"{col}4"].font = Font(bold=True, size=20)
        ws[f"{col}4"].number_format = fmt
        for row in (3, 4):
            cell = ws[f"{col}{row}"]
            cell.fill = PatternFill("solid", fgColor="DDEBF7")
            cell.border = Border(left=side, right=side, top=side if row == 3 else None,
                                 bottom=side if row == 4 else None)
            cell.alignment = Alignment(horizontal="center")
    for path, cell in zip(charts, ["B6", "H6", "B24", "H24"]):
        picture(ws, path, cell, 430)
    ws["B43"] = "Select city"
    ws["C43"] = chosen
    dropdown(ws, "C43", "=Analysis!$A$2:$A$5")
    ws["B44"] = "Revenue of selected city"
    ws["C44"] = f"=SUMIFS({L},Clean_Data!$D$2:$D${last},C43)"

    ws = wb.create_sheet("Project_Items")
    table(ws, project)
    dropdown(ws, "C2:C21", '"' + ",".join(TYPES) + '"')
    put(ws, [["Category", "Count"]], col=5)
    put(ws, [[t, f"=COUNTIF($C$2:$C$21,E{i})"] for i, t in enumerate(TYPES, 2)], row=2, col=5)
    put(ws, [["Total", "=SUM(F2:F8)"]], row=9, col=5)

    ws = wb.create_sheet("CAR")
    table(ws, car)
    dropdown(ws, "C2:C10", '"Context,Action,Result"')
    formula = {
        "C2": '=SUBSTITUTE(SUBSTITUTE(B{r},"{{TOP_CITY}}",Insights!$B$2),"{{TOP_CITY_PCT}}",TEXT(Insights!$B$3,"0.0%"))',
        "C3": '=SUBSTITUTE(SUBSTITUTE(B{r},"{{TOP_CAT}}",Insights!$B$8),"{{TOP_CAT_PCT}}",TEXT(Insights!$B$9,"0.0%"))',
        "C5": '=SUBSTITUTE(B{r},"{{APR_GROWTH}}",TEXT(Insights!$B$11,"0.0%"))',
    }
    put(ws, [PARTS], col=6)
    used = {p: 2 for p in PARTS}
    for r, (sid, part) in enumerate(zip(car["Stmt_ID"], car["CAR_Part"]), start=2):
        if sid in formula:
            ws[f"D{r}"] = formula[sid].format(r=r)
        ws.cell(used[part], 6 + PARTS.index(part), f"=D{r}" if sid in formula else f"=B{r}")
        used[part] += 1

    ws = wb.create_sheet("Source_Register")
    table(ws, sources)
    for cells, options in [("H2:H11", CLASSES), ("I2:I11", DECISIONS), ("J2:J11", REASONS)]:
        dropdown(ws, cells, '"' + ",".join(options) + '"')

    ws = wb.create_sheet("MNC")
    table(ws, mnc)
    put(ws, [["Year", "Total Revenue", "YoY Growth %"]], col=6)
    for i, year in enumerate(range(2022, 2026), start=2):
        ws[f"F{i}"] = year
        ws[f"G{i}"] = f"=SUMIFS($C$2:$C$17,$A$2:$A$17,F{i})"
        if i > 2:
            ws[f"H{i}"] = f"=(G{i}-G{i-1})/G{i-1}"
            ws[f"H{i}"].number_format = "0.00%"
    put(ws, [["Segment", "Revenue 2025", "Operating Margin %"]], col=10)
    put(ws, [["Revenue 2022", "Growth %"]], col=14)
    for i, s in enumerate(["Advertising", "Cloud", "Devices", "Services"], start=2):
        ws[f"J{i}"] = s
        ws[f"K{i}"] = f"=SUMIFS($C$2:$C$17,$A$2:$A$17,2025,$B$2:$B$17,J{i})"
        ws[f"L{i}"] = f"=SUMIFS($D$2:$D$17,$A$2:$A$17,2025,$B$2:$B$17,J{i})/K{i}"
        ws[f"N{i}"] = f"=SUMIFS($C$2:$C$17,$A$2:$A$17,2022,$B$2:$B$17,J{i})"
        ws[f"O{i}"] = f"=K{i}/N{i}-1"
        number_format(ws, [f"L{i}", f"O{i}"], "0.00%")
    put(ws, [["Top segment 2025", "=INDEX(J2:J5,MATCH(MAX(K2:K5),K2:K5,0))"],
             ["Fastest growing segment", "=INDEX(J2:J5,MATCH(MAX(O2:O5),O2:O5,0))"]], row=7, col=10)
    picture(ws, f2_chart, "J10")

    ws = wb.create_sheet("Citation")
    put(ws, [["Field", "Value"]] + list(record.items()))
    ws["A12"] = "Reference"
    ws["B12"] = ('="Source: "&B2&", "&B3&" "&B4&", published by "&B5&" on its "&B6&" ("&B7&'
                 '"), accessed on "&B8&". Data used: "&B9&"."')
    ws["B12"].alignment = Alignment(wrap_text=True, vertical="top")

    for sheet in wb.worksheets:
        for letter in "ABCDEFGHIJKLMNO":
            sheet.column_dimensions[letter].width = 18
    for sheet, letter in [("Project_Items", "B"), ("CAR", "B"), ("CAR", "D"), ("CAR", "F"),
                          ("CAR", "G"), ("CAR", "H"), ("Source_Register", "B"), ("Citation", "B")]:
        wb[sheet].column_dimensions[letter].width = 75
    wb.save(BASE / "02_Analysis.xlsx")


with tabs[6]:
    st.write("Creates 02_Analysis.xlsx (13 sheets) and a ZIP for submission.")
    if st.button("Create Excel and ZIP"):
        if not grid_id.strip().isalnum() or not name.strip():
            st.error("Type your Name and GRID in the sidebar first.")
        else:
            build_excel()
            folder = f"BCS_Practical_{grid_id.strip()}"
            buffer = io.BytesIO()
            files = [BASE / "01_cleaned_orders.csv", BASE / "02_Analysis.xlsx",
                     *charts, f2_chart, *BASE.glob("*.ipynb")]
            with zipfile.ZipFile(buffer, "w") as z:
                for path in files:
                    z.write(path, f"{folder}/{path.relative_to(BASE).as_posix()}")
            st.success("02_Analysis.xlsx saved in your folder.")
            st.download_button("Download ZIP", buffer.getvalue(), f"{folder}.zip")
