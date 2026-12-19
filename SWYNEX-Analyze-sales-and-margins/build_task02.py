import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def f_num(val, dec=2):
    """Format number in standard English style (comma thousands, dot decimal)."""
    return f"{val:,.{dec}f}"


def build_task02(
    input_path="Task02_Clean_Data.xlsx",
    output_path="Task02_Final_Output.xlsx",
):
    # 1. Read the Clean_Data sheet
    xls = pd.ExcelFile(input_path)
    if "Clean_Data" not in xls.sheet_names:
        raise ValueError(f"Sheet 'Clean_Data' not found. Available sheets: {xls.sheet_names}")

    df = pd.read_excel(input_path, sheet_name="Clean_Data")

    # Drop leftover empty column if present (e.g., mirgin_pct)
    drop_cols = [c for c in df.columns if str(c).strip().lower() == "mirgin_pct"]
    if drop_cols:
        df = df.drop(columns=drop_cols)

    # 2. Standardize data types & compute net metrics (returns excluded)
    df["order_id"] = df["order_id"].astype(str).str.strip()
    df["date"] = pd.to_datetime(df["date"])
    df["region"] = df["region"].astype(str).str.strip()
    df["category"] = df["category"].astype(str).str.strip().str.title()
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df["unit_price"] = pd.to_numeric(df["unit_price"], errors="coerce")
    df["unit_cost"] = pd.to_numeric(df["unit_cost"], errors="coerce")
    df["returned"] = pd.to_numeric(df["returned"], errors="coerce").astype(int)
    df["month"] = df["date"].dt.strftime("%Y-%m")
    df = df.reset_index(drop=True)

    df["gross_rev"] = df["quantity"] * df["unit_price"]
    df["gross_cost"] = df["quantity"] * df["unit_cost"]
    df["net_sales"] = np.where(df["returned"] == 0, df["gross_rev"], 0.0)
    df["cost"] = np.where(df["returned"] == 0, df["gross_cost"], 0.0)
    df["gross_profit"] = df["net_sales"] - df["cost"]

    valid_mask = df["returned"] == 0
    ret_mask = df["returned"] == 1
    max_diff_valid = float(
        (pd.to_numeric(df.loc[valid_mask, "line_total"], errors="coerce") - df.loc[valid_mask, "net_sales"])
        .abs()
        .max()
    )
    n_ret_nonzero = int(
        (
            ret_mask
            & ((df["net_sales"].abs() > 1e-4) | (df["cost"].abs() > 1e-4) | (df["gross_profit"].abs() > 1e-4))
        ).sum()
    )

    # 3. Core aggregations
    def agg_table(col):
        g = (
            df.groupby(col, as_index=False)
            .agg(
                tx=("order_id", "count"),
                ret=("returned", "sum"),
                net_sales=("net_sales", "sum"),
                cost=("cost", "sum"),
                gross_profit=("gross_profit", "sum"),
                ret_rev=("gross_rev", lambda s: s[df.loc[s.index, "returned"] == 1].sum()),
            )
            .sort_values(col)
            .reset_index(drop=True)
        )
        g["margin_pct"] = np.where(g["net_sales"] == 0, np.nan, g["gross_profit"] / g["net_sales"])
        g["return_rate"] = g["ret"] / g["tx"]
        return g

    by_month = agg_table("month")
    by_cat = agg_table("category")
    by_reg = agg_table("region")

    tpl = (
        df.groupby(["month", "region", "category"], as_index=False)
        .agg(
            tx=("order_id", "count"),
            ret=("returned", "sum"),
            net_sales=("net_sales", "sum"),
            gross_profit=("gross_profit", "sum"),
        )
        .sort_values(["month", "region", "category"])
        .reset_index(drop=True)
    )

    rc = df.groupby(["region", "category"], as_index=False).agg(
        tx=("order_id", "count"),
        ret=("returned", "sum"),
        net_sales=("net_sales", "sum"),
        gross_profit=("gross_profit", "sum"),
    )
    rc["margin_pct"] = np.where(rc["net_sales"] == 0, np.nan, rc["gross_profit"] / rc["net_sales"])
    rc["return_rate"] = rc["ret"] / rc["tx"]

    # Totals & reconciliation
    n_total = len(df)
    n_valid = int(valid_mask.sum())
    n_ret = int(ret_mask.sum())
    gross_rev = float(df["gross_rev"].sum())
    gross_cost = float(df["gross_cost"].sum())
    gross_gp = gross_rev - gross_cost
    ret_rev = float(df.loc[ret_mask, "gross_rev"].sum())
    ret_cost = float(df.loc[ret_mask, "gross_cost"].sum())
    ret_gp = ret_rev - ret_cost
    net_sales = float(df["net_sales"].sum())
    net_cost = float(df["cost"].sum())
    net_gp = float(df["gross_profit"].sum())
    tot_margin = net_gp / net_sales if net_sales else 0.0
    tot_rr = n_ret / n_total if n_total else 0.0

    # Descriptive statistics for valid orders
    v = df[valid_mask]
    q1 = float(v["net_sales"].quantile(0.25))
    q3 = float(v["net_sales"].quantile(0.75))
    upper_fence = q3 + 1.5 * (q3 - q1)
    n_outlier = int((v["net_sales"] > upper_fence).sum())
    n_high_tier = int((v["unit_price"] == 900).sum())
    high_tier_rev = float(v.loc[v["unit_price"] == 900, "net_sales"].sum())
    n_max_price = int((v["net_sales"] == 7200).sum())

    # Metrics for automated insights
    m_jan, m_feb, m_mar, m_apr, m_may = [
        by_month.loc[by_month["month"] == m].iloc[0]
        for m in ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05"]
    ]
    mar_ns_pct = (m_mar["net_sales"] - m_feb["net_sales"]) / m_feb["net_sales"] * 100
    mar_cost_pct = (m_mar["cost"] - m_feb["cost"]) / m_feb["cost"] * 100
    mar_gp_pct = (m_mar["gross_profit"] - m_feb["gross_profit"]) / m_feb["gross_profit"] * 100
    mar_margin_pp = (m_mar["margin_pct"] - m_feb["margin_pct"]) * 100
    jan_may_ns_pct = (m_may["net_sales"] - m_jan["net_sales"]) / m_jan["net_sales"] * 100
    jan_may_gp_pct = (m_may["gross_profit"] - m_jan["gross_profit"]) / m_jan["gross_profit"] * 100

    fa_ret_cnt = int(m_feb["ret"] + m_apr["ret"])
    fa_ret_rev = float(m_feb["ret_rev"] + m_apr["ret_rev"])
    may_feb_rr_pp = (m_may["return_rate"] - m_feb["return_rate"]) * 100

    ea_ret = df[df["category"].isin(["Electronics", "Accessories"]) & ret_mask]
    ea_ret_cnt = len(ea_ret)
    ea_ret_rev = float(ea_ret["gross_rev"].sum())
    ea_ret_gp = float((ea_ret["gross_rev"] - ea_ret["gross_cost"]).sum())

    c_home = by_cat.loc[by_cat["category"] == "Home"].iloc[0]
    c_off = by_cat.loc[by_cat["category"] == "Office"].iloc[0]
    c_ele = by_cat.loc[by_cat["category"] == "Electronics"].iloc[0]
    c_acc = by_cat.loc[by_cat["category"] == "Accessories"].iloc[0]

    r_west = by_reg.loc[by_reg["region"] == "West"].iloc[0]
    r_north = by_reg.loc[by_reg["region"] == "North"].iloc[0]
    r_south = by_reg.loc[by_reg["region"] == "South"].iloc[0]
    south_gross = float(df.loc[df["region"] == "South", "gross_rev"].sum())

    rc_eh = rc[(rc["region"] == "East") & (rc["category"] == "Home")].iloc[0]
    rc_ea = rc[(rc["region"] == "East") & (rc["category"] == "Accessories")].iloc[0]
    rc_se = rc[(rc["region"] == "South") & (rc["category"] == "Electronics")].iloc[0]
    rc_sa = rc[(rc["region"] == "South") & (rc["category"] == "Accessories")].iloc[0]

    # Validation tests T01-T03
    core_cols = ["order_id", "date", "region", "category", "quantity", "unit_price", "unit_cost", "returned", "line_total"]
    n_null = int(df[core_cols].isna().sum().sum())
    n_dup = int(df["order_id"].duplicated().sum())
    all_combos = {
        (m, r, c)
        for m in sorted(df["month"].unique())
        for r in sorted(df["region"].unique())
        for c in sorted(df["category"].unique())
    }
    missing_combos = sorted(all_combos - set(zip(tpl["month"], tpl["region"], tpl["category"])))
    zero_rows = tpl[tpl["net_sales"] == 0]
    diff_rev = net_sales - float(tpl["net_sales"].sum())
    diff_gp = net_gp - float(tpl["gross_profit"].sum())

    if (df["order_id"] == "ORD-0015").any():
        idx_s = int(df.index[df["order_id"] == "ORD-0015"][0])
    else:
        idx_s = int(df.index[valid_mask][0])
    rs = df.iloc[idx_s]
    sample_info = (
        f"{rs['order_id']} (row {idx_s + 2}): NS={f_num(rs['net_sales'])}, "
        f"Cost={f_num(rs['cost'])}, GP={f_num(rs['gross_profit'])}, "
        f"Margin={f_num(rs['gross_profit'] / rs['net_sales'] * 100)}%"
    )

    if len(zero_rows) > 0:
        zr = zero_rows.iloc[0]
        zero_excel_row = int(zero_rows.index[0]) + 4
        zero_rr_txt = f_num(zr["ret"] / zr["tx"] * 100) + "%"
        zero_scen = f"zero denominator {zr['month']} | {zr['region']} | {zr['category']} (row {zero_excel_row})"
        zero_act = f"F{zero_excel_row}=N/A, G{zero_excel_row}={zero_rr_txt}"
    else:
        zero_scen = "no combination with net_sales = 0"
        zero_act = "0 zero denominators"

    t01_ok = (max_diff_valid < 0.01) and (n_valid > 0)
    t02_ok = (n_null == 0) and (n_dup == 0)
    t03_ok = (n_ret_nonzero == 0) and (abs(diff_rev) < 0.01) and (abs(diff_gp) < 0.01)

    # 4. Build new Excel workbook with live formulas
    wb = openpyxl.Workbook()
    last_row = n_total + 1
    last_tpl = len(tpl) + 3

    FILL_TITLE = PatternFill("solid", fgColor="1F4E78")
    FILL_HDR = PatternFill("solid", fgColor="2F75B5")
    FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
    FILL_NOTE = PatternFill("solid", fgColor="F2F2F2")
    FILL_PASS = PatternFill("solid", fgColor="E2EFDA")
    FILL_FAIL = PatternFill("solid", fgColor="FCE4D6")
    THIN = Side(style="thin", color="BFBFBF")
    BORDER_GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    FONT_SEC = Font(name="Calibri", size=10, bold=True, color="1F4E78")
    FONT_BODY = Font(name="Calibri", size=10, color="000000")
    FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
    FONT_PASS = Font(name="Calibri", size=10, bold=True, color="375623")
    FONT_FAIL = Font(name="Calibri", size=10, bold=True, color="C00000")

    def style_header_row(ws, row, c_start, c_end):
        for c in range(c_start, c_end + 1):
            cell = ws.cell(row, c)
            cell.fill = FILL_HDR
            cell.font = FONT_HDR
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = BORDER_GRID
        ws.row_dimensions[row].height = 20

    def apply_grid(ws, r1, c1, r2, c2):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                ws.cell(r, c).border = BORDER_GRID

    # --- Sheet 1: Clean_Data ---
    ws_c = wb.active
    ws_c.title = "Clean_Data"
    headers_c = [
        "order_id", "date", "region", "category", "quantity", "unit_price",
        "unit_cost", "returned", "line_total", "month", "cost", "gross_profit",
    ]
    ws_c.append(headers_c)
    style_header_row(ws_c, 1, 1, len(headers_c))

    for idx, row in df.iterrows():
        er = idx + 2
        ws_c.cell(er, 1, row["order_id"])
        ws_c.cell(er, 2, row["date"].to_pydatetime()).number_format = "yyyy-mm-dd"
        ws_c.cell(er, 3, row["region"])
        ws_c.cell(er, 4, row["category"])
        ws_c.cell(er, 5, int(row["quantity"]))
        ws_c.cell(er, 6, float(row["unit_price"])).number_format = "#,##0.00"
        ws_c.cell(er, 7, float(row["unit_cost"])).number_format = "#,##0.00"
        ws_c.cell(er, 8, int(row["returned"]))
        ws_c.cell(er, 9, f"=IF(H{er}=0,E{er}*F{er},0)").number_format = "#,##0.00"
        ws_c.cell(er, 10, f'=TEXT(B{er},"yyyy-mm")')
        ws_c.cell(er, 11, f"=IF(H{er}=0,E{er}*G{er},0)").number_format = "#,##0.00"
        ws_c.cell(er, 12, f"=I{er}-K{er}").number_format = "#,##0.00"

    for col_idx, width in enumerate([12, 13, 10, 14, 10, 12, 12, 10, 13, 11, 13, 14], 1):
        ws_c.column_dimensions[get_column_letter(col_idx)].width = width

    # --- Sheet 2: Template (cross-version Excel compatible, no _xlfn.LET) ---
    ws_t = wb.create_sheet("Template")
    ws_t.merge_cells("A1:G1")
    ws_t["A1"] = "SWYNEX TECHNOLOGIES | ANALYSIS TEMPLATE"
    ws_t["A1"].font = FONT_TITLE
    ws_t["A1"].fill = FILL_TITLE
    ws_t["A1"].alignment = Alignment(vertical="center")
    ws_t.row_dimensions[1].height = 26

    headers_t = ["month", "region", "category", "net_sales", "gross_profit", "margin_pct", "return_rate"]
    for ci, h in enumerate(headers_t, 1):
        ws_t.cell(3, ci, h)
    style_header_row(ws_t, 3, 1, 7)

    for idx, row in tpl.iterrows():
        er = idx + 4
        ws_t.cell(er, 1, row["month"]).number_format = "@"
        ws_t.cell(er, 2, row["region"])
        ws_t.cell(er, 3, row["category"])
        ws_t.cell(er, 4, f"=SUMIFS(Clean_Data!$I$2:$I${last_row},Clean_Data!$J$2:$J${last_row},A{er},Clean_Data!$C$2:$C${last_row},B{er},Clean_Data!$D$2:$D${last_row},C{er})").number_format = "#,##0.00"
        ws_t.cell(er, 5, f"=SUMIFS(Clean_Data!$L$2:$L${last_row},Clean_Data!$J$2:$J${last_row},A{er},Clean_Data!$C$2:$C${last_row},B{er},Clean_Data!$D$2:$D${last_row},C{er})").number_format = "#,##0.00"
        ws_t.cell(er, 6, f'=IF(D{er}=0,"N/A",E{er}/D{er})').number_format = "0.00%"
        ws_t.cell(er, 7, f"=COUNTIFS(Clean_Data!$J$2:$J${last_row},A{er},Clean_Data!$C$2:$C${last_row},B{er},Clean_Data!$D$2:$D${last_row},C{er},Clean_Data!$H$2:$H${last_row},1)/COUNTIFS(Clean_Data!$J$2:$J${last_row},A{er},Clean_Data!$C$2:$C${last_row},B{er},Clean_Data!$D$2:$D${last_row},C{er})").number_format = "0.00%"
    apply_grid(ws_t, 4, 1, last_tpl, 7)
    for col_idx, width in enumerate([12, 11, 15, 14, 14, 13, 13], 1):
        ws_t.column_dimensions[get_column_letter(col_idx)].width = width

    # --- Sheet 3: Summary ---
    ws_s = wb.create_sheet("Summary")

    def write_summary_block(title, label, crit_col, keys, r_start):
        ws_s.cell(r_start, 1, title).font = FONT_SEC
        r_hdr = r_start + 1
        for ci, h in enumerate([label, "net_sales", "cost", "gross_profit", "margin_pct", "return_rate"], 1):
            ws_s.cell(r_hdr, ci, h)
        style_header_row(ws_s, r_hdr, 1, 6)

        r_data = r_hdr + 1
        for offset, k in enumerate(keys):
            rr = r_data + offset
            ck = ws_s.cell(rr, 1, k)
            ck.number_format = "@"
            ck.font = FONT_BODY
            ws_s.cell(rr, 2, f"=SUMIFS(Clean_Data!$I$2:$I${last_row},Clean_Data!${crit_col}$2:${crit_col}${last_row},A{rr})").number_format = "#,##0.00"
            ws_s.cell(rr, 3, f"=SUMIFS(Clean_Data!$K$2:$K${last_row},Clean_Data!${crit_col}$2:${crit_col}${last_row},A{rr})").number_format = "#,##0.00"
            ws_s.cell(rr, 4, f"=SUMIFS(Clean_Data!$L$2:$L${last_row},Clean_Data!${crit_col}$2:${crit_col}${last_row},A{rr})").number_format = "#,##0.00"
            ws_s.cell(rr, 5, f'=IF(B{rr}=0,"N/A",D{rr}/B{rr})').number_format = "0.00%"
            ws_s.cell(rr, 6, f"=COUNTIFS(Clean_Data!${crit_col}$2:${crit_col}${last_row},A{rr},Clean_Data!$H$2:$H${last_row},1)/COUNTIFS(Clean_Data!${crit_col}$2:${crit_col}${last_row},A{rr})").number_format = "0.00%"

        r_end = r_data + len(keys) - 1
        r_tot = r_end + 1
        ws_s.cell(r_tot, 1, "Total")
        ws_s.cell(r_tot, 2, f"=SUM(B{r_data}:B{r_end})").number_format = "#,##0.00"
        ws_s.cell(r_tot, 3, f"=SUM(C{r_data}:C{r_end})").number_format = "#,##0.00"
        ws_s.cell(r_tot, 4, f"=SUM(D{r_data}:D{r_end})").number_format = "#,##0.00"
        ws_s.cell(r_tot, 5, f'=IF(B{r_tot}=0,"N/A",D{r_tot}/B{r_tot})').number_format = "0.00%"
        ws_s.cell(r_tot, 6, f"=COUNTIFS(Clean_Data!$H$2:$H${last_row},1)/COUNTA(Clean_Data!$A$2:$A${last_row})").number_format = "0.00%"
        for ci in range(1, 7):
            ws_s.cell(r_tot, ci).font = FONT_BOLD
        apply_grid(ws_s, r_hdr, 1, r_tot, 6)
        return r_tot + 2

    rn = 2
    rn = write_summary_block("SUMMARY BY MONTH", "month", "J", by_month["month"].tolist(), rn)
    rn = write_summary_block("SUMMARY BY CATEGORY", "category", "D", by_cat["category"].tolist(), rn)
    rn = write_summary_block("SUMMARY BY REGION", "region", "C", by_reg["region"].tolist(), rn)

    ws_s.cell(rn, 1, "RETURN RECONCILIATION & CROSS-CHECK").font = FONT_SEC
    r_hdr = rn + 1
    for ci, h in enumerate(["description", "transactions", "revenue", "cost", "gross_profit"], 1):
        ws_s.cell(r_hdr, ci, h)
    style_header_row(ws_s, r_hdr, 1, 5)
    r_all, r_ret, r_net, r_chk = r_hdr + 1, r_hdr + 2, r_hdr + 3, r_hdr + 4

    ws_s.cell(r_all, 1, "All orders (gross)")
    ws_s.cell(r_all, 2, f"=COUNTA(Clean_Data!$A$2:$A${last_row})").number_format = "#,##0"
    ws_s.cell(r_all, 3, f"=SUMPRODUCT(Clean_Data!$E$2:$E${last_row},Clean_Data!$F$2:$F${last_row})").number_format = "#,##0.00"
    ws_s.cell(r_all, 4, f"=SUMPRODUCT(Clean_Data!$E$2:$E${last_row},Clean_Data!$G$2:$G${last_row})").number_format = "#,##0.00"
    ws_s.cell(r_all, 5, f"=C{r_all}-D{r_all}").number_format = "#,##0.00"

    ws_s.cell(r_ret, 1, "Less: returns")
    ws_s.cell(r_ret, 2, f"=-COUNTIFS(Clean_Data!$H$2:$H${last_row},1)").number_format = "#,##0"
    ws_s.cell(r_ret, 3, f"=-SUMPRODUCT((Clean_Data!$H$2:$H${last_row}=1)*Clean_Data!$E$2:$E${last_row}*Clean_Data!$F$2:$F${last_row})").number_format = "#,##0.00"
    ws_s.cell(r_ret, 4, f"=-SUMPRODUCT((Clean_Data!$H$2:$H${last_row}=1)*Clean_Data!$E$2:$E${last_row}*Clean_Data!$G$2:$G${last_row})").number_format = "#,##0.00"
    ws_s.cell(r_ret, 5, f"=C{r_ret}-D{r_ret}").number_format = "#,##0.00"

    ws_s.cell(r_net, 1, "Net total (valid)")
    ws_s.cell(r_net, 2, f"=B{r_all}+B{r_ret}").number_format = "#,##0"
    ws_s.cell(r_net, 3, f"=C{r_all}+C{r_ret}").number_format = "#,##0.00"
    ws_s.cell(r_net, 4, f"=D{r_all}+D{r_ret}").number_format = "#,##0.00"
    ws_s.cell(r_net, 5, f"=C{r_net}-D{r_net}").number_format = "#,##0.00"
    for ci in range(1, 6):
        ws_s.cell(r_net, ci).font = FONT_BOLD

    ws_s.cell(r_chk, 1, "Difference vs Template")
    ws_s.cell(r_chk, 3, f"=C{r_net}-SUM(Template!$D$4:$D${last_tpl})").number_format = "#,##0.00"
    ws_s.cell(r_chk, 5, f"=E{r_net}-SUM(Template!$E$4:$E${last_tpl})").number_format = "#,##0.00"
    for ci in range(1, 6):
        ws_s.cell(r_chk, ci).font = FONT_BOLD
    apply_grid(ws_s, r_hdr, 1, r_chk, 5)

    for col_idx, width in enumerate([24, 15, 15, 15, 14, 14], 1):
        ws_s.column_dimensions[get_column_letter(col_idx)].width = width

    # --- Sheet 4: Analyst ---
    ws_a = wb.create_sheet("Analyst")
    ws_a.merge_cells("A1:F1")
    ws_a["A1"] = "SWYNEX TECHNOLOGIES | ANALYST REPORT - TASK 02"
    ws_a["A1"].font = FONT_TITLE
    ws_a["A1"].fill = FILL_TITLE
    ws_a["A1"].alignment = Alignment(vertical="center")
    ws_a.row_dimensions[1].height = 28

    ws_a.merge_cells("A2:F2")
    ws_a["A2"] = (
        f"Data Period: {df['date'].min().strftime('%Y-%m-%d')} to {df['date'].max().strftime('%Y-%m-%d')} "
        f"| Total: {n_total} orders ({n_valid} valid, {n_ret} returned)"
    )
    ws_a["A2"].font = Font(name="Calibri", size=10, italic=True, color="404040")
    ws_a["A2"].fill = FILL_SUB
    ws_a.row_dimensions[2].height = 20

    # A. Executive Summary & Core KPIs
    ws_a.cell(4, 1, "A. EXECUTIVE SUMMARY & CORE KPIs").font = FONT_SEC
    ws_a.merge_cells("C5:F5")
    ws_a.cell(5, 1, "Metric")
    ws_a.cell(5, 2, "Value")
    ws_a.cell(5, 3, "Notes")
    style_header_row(ws_a, 5, 1, 6)

    kpis = [
        ("Total Orders (Gross)", f"=COUNTA(Clean_Data!$A$2:$A${last_row})", "#,##0", False,
         f"{n_valid} valid ({f_num(n_valid/n_total*100)}%) + {n_ret} returned ({f_num(tot_rr*100)}%)"),
        ("Gross Revenue (Total)", f"=SUMPRODUCT(Clean_Data!$E$2:$E${last_row},Clean_Data!$F$2:$F${last_row})", "#,##0.00", False,
         f"Before deducting returns of {f_num(ret_rev)} ({f_num(ret_rev/gross_rev*100)}% of gross revenue)"),
        ("Net Sales (Valid)", f"=SUMIFS(Clean_Data!$I$2:$I${last_row},Clean_Data!$H$2:$H${last_row},0)", "#,##0.00", True,
         "Valid orders only (returned = 0)"),
        ("Total Cost (Valid)", f"=SUMIFS(Clean_Data!$K$2:$K${last_row},Clean_Data!$H$2:$H${last_row},0)", "#,##0.00", True,
         f"Before deducting returned cost of {f_num(ret_cost)}"),
        ("Gross Profit (Valid)", f"=SUMIFS(Clean_Data!$L$2:$L${last_row},Clean_Data!$H$2:$H${last_row},0)", "#,##0.00", True,
         f"Gross GP {f_num(gross_gp)} - lost GP from returns {f_num(ret_gp)}"),
        ("Margin % (Weighted)", '=IF(B8=0,"N/A",B10/B8)', "0.00%", True,
         "Total ratio: Gross Profit / Net Sales"),
        ("Return Rate (Total)", f"=COUNTIFS(Clean_Data!$H$2:$H${last_row},1)/COUNTA(Clean_Data!$A$2:$A${last_row})", "0.00%", True,
         f"{n_ret} / {n_total} orders"),
    ]
    for idx, (m_name, formula, num_fmt, is_bold, note) in enumerate(kpis, 6):
        ws_a.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=6)
        c1 = ws_a.cell(idx, 1, m_name)
        c2 = ws_a.cell(idx, 2, formula)
        c2.number_format = num_fmt
        c2.alignment = Alignment(horizontal="right")
        c3 = ws_a.cell(idx, 3, note)
        if is_bold:
            c1.font = FONT_BOLD
            c2.font = FONT_BOLD
            c3.font = FONT_BOLD
    apply_grid(ws_a, 5, 1, 12, 6)

    # B. Descriptive Statistics
    ws_a.cell(14, 1, f"B. DESCRIPTIVE STATISTICS FOR VALID ORDERS (n = {n_valid}, returned = 0)").font = FONT_SEC
    for ci, h in enumerate(["Metric", "Mean", "Median", "Std Dev", "Min", "Max"], 1):
        ws_a.cell(15, ci, h)
    style_header_row(ws_a, 15, 1, 6)

    for idx, (label, clean_col, s_col) in enumerate(
        [("net_sales", "I", "net_sales"), ("cost", "K", "cost"), ("gross_profit", "L", "gross_profit")], 16
    ):
        s = v[s_col]
        ws_a.cell(idx, 1, label)
        ws_a.cell(idx, 2, f"=AVERAGEIFS(Clean_Data!${clean_col}$2:${clean_col}${last_row},Clean_Data!$H$2:$H${last_row},0)")
        ws_a.cell(idx, 3, float(s.median()))
        ws_a.cell(idx, 4, float(s.std(ddof=1)))
        ws_a.cell(idx, 5, float(s.min()))
        ws_a.cell(idx, 6, float(s.max()))
        for ci in range(2, 7):
            ws_a.cell(idx, ci).number_format = "#,##0.00"
            ws_a.cell(idx, ci).alignment = Alignment(horizontal="right")
    apply_grid(ws_a, 15, 1, 18, 6)

    ws_a.merge_cells("A19:F19")
    note_cell = ws_a.cell(
        19, 1,
        f"Distribution & outlier note: Right-skewed (mean > median). "
        f"Q1 = {f_num(q1)}, Q3 = {f_num(q3)}, IQR upper fence = {f_num(upper_fence)}. "
        f"There are {n_outlier} orders ({f_num(n_outlier/n_valid*100)}%) above the upper fence - all highest-tier purchases "
        f"(unit_price = 900.00, qty 5-8, including {n_max_price} orders at max value 7,200.00). Total {n_high_tier} orders "
        f"at unit_price = 900.00 contribute {f_num(high_tier_rev)} ({f_num(high_tier_rev/net_sales*100)}% of net_sales).",
    )
    note_cell.fill = FILL_NOTE
    note_cell.font = Font(name="Calibri", size=10, italic=True, color="404040")
    note_cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws_a.row_dimensions[19].height = 46

    # C. Key Findings (5 Data-Backed Insights)
    ws_a.cell(21, 1, "C. KEY FINDINGS (5 DATA-BACKED INSIGHTS)").font = FONT_SEC
    ws_a.merge_cells("C22:F22")
    ws_a.cell(22, 1, "No.")
    ws_a.cell(22, 2, "Finding Title")
    ws_a.cell(22, 3, "Details & Supporting Figures")
    style_header_row(ws_a, 22, 1, 6)

    insights = [
        ("1", "Sharp margin drop in March",
         f"March net sales peaked ({f_num(m_mar['net_sales'])}; +{f_num(mar_ns_pct)}% vs Feb {f_num(m_feb['net_sales'])}), "
         f"but cost surged +{f_num(mar_cost_pct)}% ({f_num(m_feb['cost'])} -> {f_num(m_mar['cost'])}; "
         f"cost ratio {f_num(m_feb['cost']/m_feb['net_sales']*100)}% -> {f_num(m_mar['cost']/m_mar['net_sales']*100)}%). "
         f"Gross profit fell {f_num(mar_gp_pct)}% ({f_num(m_feb['gross_profit'])} -> {f_num(m_mar['gross_profit'])}) and margin dropped "
         f"{f_num(mar_margin_pp)} pp ({f_num(m_feb['margin_pct']*100)}% -> {f_num(m_mar['margin_pct']*100)}%). "
         f"Jan->May trend: net sales +{f_num(jan_may_ns_pct)}% and GP +{f_num(jan_may_gp_pct)}%.", 58),
        ("2", "Returns concentrated in Feb/Apr & E+A",
         f"{n_ret} returns erased {f_num(ret_rev)} in revenue ({f_num(ret_rev/gross_rev*100)}% of gross rev) and {f_num(ret_gp)} in GP "
         f"({f_num(ret_gp/gross_gp*100)}% of gross GP). Feb ({int(m_feb['ret'])} returns; {f_num(m_feb['return_rate']*100)}%) and Apr "
         f"({int(m_apr['ret'])} returns; {f_num(m_apr['return_rate']*100)}%) accounted for {fa_ret_cnt}/{n_ret} cases "
         f"({f_num(fa_ret_cnt/n_ret*100)}%) and {f_num(fa_ret_rev)} ({f_num(fa_ret_rev/ret_rev*100)}% of returned value), before improving to "
         f"{int(m_may['ret'])}/{int(m_may['tx'])} ({f_num(m_may['return_rate']*100)}%; {f_num(may_feb_rr_pp)} pp vs Feb) in May. "
         f"Electronics ({f_num(c_ele['return_rate']*100)}%) and Accessories ({f_num(c_acc['return_rate']*100)}%) drove "
         f"{ea_ret_cnt}/{n_ret} returns ({f_num(ea_ret_cnt/n_ret*100)}%), {f_num(ea_ret_rev)} in value ({f_num(ea_ret_rev/ret_rev*100)}%), "
         f"and {f_num(ea_ret_gp/ret_gp*100)}% of lost GP ({f_num(ea_ret_gp)}).", 64),
        ("3", "Home leads category profitability",
         f"Home posted the highest net sales ({f_num(c_home['net_sales'])} / {f_num(c_home['net_sales']/net_sales*100)}%), "
         f"highest gross profit ({f_num(c_home['gross_profit'])} / {f_num(c_home['gross_profit']/net_gp*100)}%), and highest margin "
         f"({f_num(c_home['margin_pct']*100)}%) with a low return rate ({f_num(c_home['return_rate']*100)}%). "
         f"Conversely, Office had the lowest return rate ({f_num(c_off['return_rate']*100)}%) but the lowest margin ({f_num(c_off['margin_pct']*100)}%).", 46),
        ("4", "Wide gap across regions",
         f"West led revenue ({f_num(r_west['net_sales'])} / {f_num(r_west['net_sales']/net_sales*100)}%; return rate {f_num(r_west['return_rate']*100)}%) "
         f"and North led margin ({f_num(r_north['margin_pct']*100)}%). South trailed on every metric: lowest revenue "
         f"({f_num(r_south['net_sales'])} / {f_num(r_south['net_sales']/net_sales*100)}%), lowest margin ({f_num(r_south['margin_pct']*100)}%), "
         f"and highest return rate ({f_num(r_south['return_rate']*100)}%; value {f_num(r_south['ret_rev'])} = {f_num(r_south['ret_rev']/ret_rev*100)}% "
         f"of total returns / {f_num(r_south['ret_rev']/south_gross*100)}% of South gross revenue).", 54),
        ("5", "Region x Category focus areas",
         f"The top profit driver was East | Home (GP {f_num(rc_eh['gross_profit'])}; margin {f_num(rc_eh['margin_pct']*100)}%; "
         f"{f_num(rc_eh['gross_profit']/net_gp*100)}% of total GP). Highest return rates occurred in East | Accessories "
         f"({int(rc_ea['ret'])}/{int(rc_ea['tx'])} = {f_num(rc_ea['return_rate']*100)}%), South | Electronics "
         f"({int(rc_se['ret'])}/{int(rc_se['tx'])} = {f_num(rc_se['return_rate']*100)}%), and South | Accessories "
         f"({int(rc_sa['ret'])}/{int(rc_sa['tx'])} = {f_num(rc_sa['return_rate']*100)}%; lowest margin at {f_num(rc_sa['margin_pct']*100)}%).", 48),
    ]
    for offset, (no, title, body, rh) in enumerate(insights):
        rr = 23 + offset
        ws_a.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=6)
        c1 = ws_a.cell(rr, 1, no)
        c1.font = FONT_BOLD
        c1.alignment = Alignment(horizontal="center", vertical="top")
        c2 = ws_a.cell(rr, 2, title)
        c2.font = FONT_BOLD
        c2.alignment = Alignment(wrap_text=True, vertical="top")
        ws_a.cell(rr, 3, body).alignment = Alignment(wrap_text=True, vertical="top")
        ws_a.row_dimensions[rr].height = rh
    apply_grid(ws_a, 22, 1, 27, 6)

    # D. Recommended Actions
    ws_a.cell(29, 1, "D. RECOMMENDED ACTIONS").font = FONT_SEC
    ws_a.merge_cells("C30:F30")
    ws_a.cell(30, 1, "No.")
    ws_a.cell(30, 2, "Focus Area")
    ws_a.cell(30, 3, "Recommended Action")
    style_header_row(ws_a, 30, 1, 6)

    recs = [
        ("1", "Audit E+A returns (South & East)",
         f"Review product QC, spec/description accuracy, and packaging for Electronics & Accessories "
         f"({f_num(ea_ret_gp/ret_gp*100)}% of lost GP from returns). Target return rates closer to Home/Office levels (~6%).", 42),
        ("2", "Investigate March cost spike",
         f"Audit supplier unit cost changes, SKU mix, or hidden discounts behind the March cost ratio jump "
         f"({f_num(m_mar['cost']/m_mar['net_sales']*100)}%) and low South | Accessories margin ({f_num(rc_sa['margin_pct']*100)}%).", 42),
        ("3", "Replicate best practices",
         f"Document the operational changes that reduced May's return rate to {f_num(m_may['return_rate']*100)}% and the "
         f"East | Home strategy (margin {f_num(rc_eh['margin_pct']*100)}%) for rollout in the South region.", 42),
    ]
    for offset, (no, title, body, rh) in enumerate(recs):
        rr = 31 + offset
        ws_a.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=6)
        ws_a.cell(rr, 1, no).font = FONT_BOLD
        ws_a.cell(rr, 1).alignment = Alignment(horizontal="center", vertical="top")
        ws_a.cell(rr, 2, title).font = FONT_BOLD
        ws_a.cell(rr, 2).alignment = Alignment(wrap_text=True, vertical="top")
        ws_a.cell(rr, 3, body).alignment = Alignment(wrap_text=True, vertical="top")
        ws_a.row_dimensions[rr].height = rh
    apply_grid(ws_a, 30, 1, 33, 6)

    # E. Validation Tests (T01-T03)
    ws_a.cell(35, 1, "E. VALIDATION TESTS (T01-T03)").font = FONT_SEC
    for ci, h in enumerate(["ID", "Test Type", "Scenario / Sample", "Expected Result", "Actual Result", "Status"], 1):
        ws_a.cell(36, ci, h)
    style_header_row(ws_a, 36, 1, 6)

    missing_txt = ", ".join(" | ".join(x) for x in missing_combos) if missing_combos else "none"
    drop_txt = f"leftover column removed ({', '.join(drop_cols)})" if drop_cols else "no leftover column"
    tests = [
        ("T01", "Normal input",
         f"{sample_info} & all {n_valid} valid orders",
         "line_total = quantity x unit_price (max diff 0.00)",
         f"Max diff across {n_valid} valid orders = {f_num(max_diff_valid)}", t01_ok),
        ("T02", "Missing / empty input",
         f"Check nulls in Clean_Data!A2:L{last_row}, duplicate order_id, and missing combinations ({missing_txt})",
         "0 nulls, 0 duplicate order_ids, no errors on empty combinations",
         f"{n_null} nulls, {n_dup} duplicates; Template {len(tpl)} active combos; {drop_txt}", t02_ok),
        ("T03", "Constraint / edge case",
         f"{n_ret} returned rows (e.g., ORD-0073); {zero_scen}; Template cross-check",
         "Returns equal 0.00; zero denominator shows N/A (not #DIV/0!); diff vs Template = 0.00",
         f"{n_ret_nonzero} non-zero returns; {zero_act}; diff rev={f_num(diff_rev)}, diff GP={f_num(diff_gp)}", t03_ok),
    ]
    for offset, (tid, kind, scen, exp, act, ok) in enumerate(tests):
        rr = 37 + offset
        ws_a.cell(rr, 1, tid).font = FONT_BOLD
        ws_a.cell(rr, 1).alignment = Alignment(horizontal="center", vertical="top")
        ws_a.cell(rr, 2, kind).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        ws_a.cell(rr, 3, scen).alignment = Alignment(wrap_text=True, vertical="top")
        ws_a.cell(rr, 4, exp).alignment = Alignment(wrap_text=True, vertical="top")
        ws_a.cell(rr, 5, act).alignment = Alignment(wrap_text=True, vertical="top")
        st = ws_a.cell(rr, 6, "PASS" if ok else "CHECK")
        st.alignment = Alignment(horizontal="center", vertical="center")
        st.fill = FILL_PASS if ok else FILL_FAIL
        st.font = FONT_PASS if ok else FONT_FAIL
        ws_a.row_dimensions[rr].height = 56
    apply_grid(ws_a, 36, 1, 39, 6)

    for col_idx, width in enumerate([22, 20, 26, 24, 24, 14], 1):
        ws_a.column_dimensions[get_column_letter(col_idx)].width = width

    wb.save(output_path)

    # Console summary
    print(f"Done -> {output_path}")
    print(f"Orders: {n_total} (valid={n_valid}, returned={n_ret}, return_rate={tot_rr*100:.2f}%)")
    print(f"Net Sales={net_sales:,.2f} | Cost={net_cost:,.2f} | GP={net_gp:,.2f} | Margin={tot_margin*100:.2f}%")
    print(f"Reconciliation diff: rev={diff_rev:.2f}, gp={diff_gp:.2f}")
    print(f"Tests: T01={'PASS' if t01_ok else 'CHECK'}, T02={'PASS' if t02_ok else 'CHECK'}, T03={'PASS' if t03_ok else 'CHECK'}")


if __name__ == "__main__":
    build_task02()
