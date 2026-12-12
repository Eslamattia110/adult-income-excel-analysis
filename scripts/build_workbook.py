"""Build the Excel workbook from the clean CSV.

The workbook is meant to be opened and clicked through in an interview, so it is
built from plain sheets, one Excel Table, and formula-driven summary tables that
recalculate if you edit the data. No macros, no hidden sheets.
"""
import pathlib

import pandas as pd
import xlsxwriter

ROOT = pathlib.Path(__file__).resolve().parents[1]
CSV = ROOT / "data" / "adult_clean.csv"
OUT = ROOT / "adult_income_analysis.xlsx"

EDUCATION_ORDER = ["Preschool", "1st-4th", "5th-6th", "7th-8th", "9th", "10th",
                   "11th", "12th", "HS-grad", "Some-college", "Assoc-voc",
                   "Assoc-acdm", "Bachelors", "Masters", "Prof-school", "Doctorate"]
AGE_BANDS = ["17-24", "25-34", "35-44", "45-54", "55-64", "65+"]
HOURS_BANDS = ["1-29", "30-39", "40", "41-49", "50+"]


def age_band(a: int) -> str:
    if a < 25:
        return "17-24"
    if a < 35:
        return "25-34"
    if a < 45:
        return "35-44"
    if a < 55:
        return "45-54"
    if a < 65:
        return "55-64"
    return "65+"


def hours_band(h: float) -> str:
    if h < 30:
        return "1-29"
    if h < 40:
        return "30-39"
    if h == 40:
        return "40"
    if h < 50:
        return "41-49"
    return "50+"


def main() -> None:
    df = pd.read_csv(CSV)
    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].fillna("(unknown)")
    df["age_band"] = df["age"].map(age_band)
    df["hours_band"] = df["hours_per_week"].map(hours_band)
    df["over_50k"] = (df["income"] == "Over 50K").astype(int)

    cols = ["age", "age_band", "workclass", "education", "education_num",
            "marital_status", "occupation", "relationship", "race", "sex",
            "capital_gain", "capital_loss", "hours_per_week", "hours_band",
            "native_country", "income", "over_50k"]
    df = df[cols]
    import os
    out_path = OUT
    if os.environ.get("PREVIEW"):
        df = df.head(int(os.environ["PREVIEW"])).copy()
        out_path = ROOT / "preview.xlsx"
    n = len(df)
    last = n + 1                       # last data row on the Data sheet

    wb = xlsxwriter.Workbook(out_path, {"nan_inf_to_errors": True})
    wb.set_properties({"title": "Who earns over $50k? Census income analysis",
                       "subject": "Excel analysis of the UCI Adult dataset",
                       "author": "Islam Attia"})

    # ---- formats ---------------------------------------------------------
    f_title = wb.add_format({"bold": True, "font_size": 18, "font_color": "#1f3a5f"})
    f_sub = wb.add_format({"font_size": 10, "font_color": "#666666"})
    f_h = wb.add_format({"bold": True, "bg_color": "#1f3a5f", "font_color": "white",
                         "border": 1, "border_color": "#ffffff", "align": "center",
                         "valign": "vcenter", "text_wrap": True})
    f_h2 = wb.add_format({"bold": True, "font_size": 12, "font_color": "#1f3a5f",
                          "bottom": 1, "bottom_color": "#1f3a5f"})
    f_txt = wb.add_format({"font_size": 10, "text_wrap": True, "valign": "top"})
    f_int = wb.add_format({"num_format": "#,##0"})
    f_pct = wb.add_format({"num_format": "0.0%"})
    f_pct_bold = wb.add_format({"num_format": "0.0%", "bold": True})
    f_kpi = wb.add_format({"bold": True, "font_size": 16, "font_color": "#2a9d8f"})
    f_kpi_lbl = wb.add_format({"font_size": 9, "font_color": "#666666"})
    f_note = wb.add_format({"font_size": 9, "italic": True, "font_color": "#666666"})

    # ---- Read me ---------------------------------------------------------
    s = wb.add_worksheet("Read me")
    s.set_column("A:A", 3)
    s.set_column("B:B", 22)
    s.set_column("C:C", 95)
    s.write("B2", "Who earns over $50k?", f_title)
    s.write("B3", "Excel analysis of the UCI Adult (Census Income) dataset - 48,842 people, "
                  "United States, 1994 census extract.", f_sub)

    rows = [
        ("The question", "Which factors actually separate the people who earn over $50,000 "
                         "from the rest, and which of them are worth acting on if you are "
                         "targeting a premium product or planning a pay review?"),
        ("The data", "UCI Machine Learning Repository, dataset 2 (Adult), CC BY 4.0. "
                     "https://archive.ics.uci.edu/dataset/2/adult - Becker & Kohavi, 1996. "
                     "One row per person: age, workclass, education, marital status, "
                     "occupation, relationship, race, sex, capital gain/loss, hours per week, "
                     "country and an income band."),
        ("Sheets", "Data = the clean table (an Excel Table called Data, so every formula "
                   "follows it). Analysis = four summary tables built with COUNTIFS and "
                   "SUMIFS, one per factor. Dashboard = the numbers that matter plus three "
                   "charts."),
        ("How to use it", "Everything on Analysis and Dashboard is a formula over Data. "
                          "Filter the Data table (for example workclass = Private) and the "
                          "summary tables move with it."),
        ("Honest limits", "This is a 1994 census extract, so the dollar bands are not today's "
                          "money. It shows association, not cause: education, occupation and "
                          "hours all move together. fnlwgt (the census sampling weight) is "
                          "dropped because it does not help this analysis."),
    ]
    r = 5
    for label, text in rows:
        s.write(r, 1, label, f_h2)
        s.write(r, 2, text, f_txt)
        s.set_row(r, 58 if len(text) > 200 else 42)
        r += 1

    # ---- Data ------------------------------------------------------------
    d = wb.add_worksheet("Data")
    widths = [6, 10, 16, 16, 6, 15, 18, 15, 8, 8, 12, 12, 8, 9, 16, 12, 9]
    for i, w in enumerate(widths):
        d.set_column(i, i, w)
    for i, name in enumerate(cols):
        d.write(0, i, name.replace("_", " ").title(), f_h)
    for i, row in enumerate(df.itertuples(index=False)):
        d.write_row(i + 1, 0, list(row))
    d.add_table(0, 0, last - 1, len(cols) - 1,
                {"name": "Data", "style": "Table Style Medium 2",
                 "columns": [{"header": c.replace("_", " ").title()} for c in cols]})
    d.freeze_panes(1, 0)

    # ---- Analysis --------------------------------------------------------
    a = wb.add_worksheet("Analysis")
    a.set_column("A:A", 26)
    a.set_column("B:D", 14)
    a.set_column("E:E", 18)
    a.write("A1", "The same question, cut four ways", f_title)
    a.write("A2", "Every number below is a formula over the Data sheet. Values are "
                  "already calculated, so they show correctly in any viewer.", f_sub)

    income_col = f"Data!$P$2:$P${last}"
    over_col = f"Data!$Q$2:$Q${last}"
    total_rate = df["over_50k"].mean()

    def block(top, title, col_letter, labels, series_col):
        """Write a pivot-style summary table; return the block's top row."""
        rng = f"Data!${col_letter}$2:${col_letter}${last}"
        a.write(top, 0, title, f_h2)
        for j, head in enumerate(["Group", "People", "Share of all", "Earns over 50K", "vs overall"]):
            a.write(top + 1, j, head, f_h)
        total_row = top + 2 + len(labels)
        for i, label in enumerate(labels):
            row = top + 2 + i
            sub = df[df[series_col] == label]
            cnt, rate = len(sub), (sub["over_50k"].mean() if len(sub) else 0)
            a.write(row, 0, label)
            a.write_formula(row, 1, f'=COUNTIFS({rng},$A{row+1})', f_int, cnt)
            a.write_formula(row, 2, f'=IFERROR(B{row+1}/$B${total_row+1},"")', f_pct,
                            (cnt / n) if n else 0)
            a.write_formula(row, 3, f'=IFERROR(SUMIFS({over_col},{rng},$A{row+1})/B{row+1},"")',
                            f_pct_bold, rate)
            a.write_formula(row, 4, f'=IFERROR(D{row+1}/$D${total_row+1}-1,"")', f_pct,
                            rate / total_rate - 1 if total_rate else 0)
        a.write(total_row, 0, "All people", f_h2)
        a.write_formula(total_row, 1, f"=COUNTA({income_col})", f_int, n)
        a.write_formula(total_row, 2, f'=IFERROR(B{total_row+1}/B{total_row+1},"")', f_pct, 1)
        a.write_formula(total_row, 3, f"=SUM({over_col})/B{total_row+1}", f_pct_bold, total_rate)
        a.write(total_row, 4, "baseline", f_note)
        a.conditional_format(top + 2, 3, total_row - 1, 3,
                             {"type": "data_bar", "bar_color": "#2a9d8f"})
        return top, total_row

    edu = sorted(EDUCATION_ORDER, key=lambda x: df[df.education == x]["over_50k"].mean())
    t1, tot1 = block(4, "1. Education", "D", edu, "education")
    occ = sorted(df["occupation"].unique().tolist())
    t2, tot2 = block(tot1 + 4, "2. Occupation", "G", occ, "occupation")
    t3, tot3 = block(tot2 + 4, "3. Age band", "B", AGE_BANDS, "age_band")
    t4, tot4 = block(tot3 + 4, "4. Hours worked per week", "N", HOURS_BANDS, "hours_band")

    # ---- Dashboard -------------------------------------------------------
    dash = wb.add_worksheet("Dashboard")
    dash.set_column("A:A", 2)
    dash.set_column("B:F", 18)
    dash.set_column("G:G", 2)
    dash.set_column("H:H", 44)
    dash.write("B2", "Who earns over $50k - the short version", f_title)
    dash.write("B3", "48,842 people, UCI Adult census extract, 1994.", f_sub)

    def rate_of(top, labels):
        rows = [top + 2 + labels.index(x) + 1 for x in labels]
        return "(" + "+".join(f"Analysis!D{r}" for r in rows) + ")/%d" % len(rows)

    grad = ("Masters", "Prof-school", "Doctorate")
    grad_rate = df[df.education.isin(grad)]["over_50k"].mean()
    hs_rate = df[df.education == "HS-grad"]["over_50k"].mean()
    h50_rate = df[df.hours_band == "50+"]["over_50k"].mean()

    kpis = [
        ("People in the data", f"=COUNTA({income_col})", f_int, n),
        ("Earn over $50k", f"=SUM({over_col})/COUNTA({income_col})", f_pct_bold, total_rate),
        ("Graduate degree", rate_of(t1, list(grad)), f_pct_bold, grad_rate),
        ("High school only", f"=Analysis!D{t1 + 2 + edu.index('HS-grad') + 1}", f_pct_bold, hs_rate),
        ("Works 50+ hours", f"=Analysis!D{t4 + 2 + HOURS_BANDS.index('50+') + 1}", f_pct_bold, h50_rate),
    ]
    col = 1
    for label, formula, fmt, value in kpis:
        dash.write(5, col, label, f_kpi_lbl)
        dash.write_formula(6, col, formula, fmt, value)
        col += 1

    def chart(title, top_row, n_rows, anchor):
        ch = wb.add_chart({"type": "column"})
        ch.add_series({
            "name": title,
            "categories": ["Analysis", top_row + 2, 0, top_row + 1 + n_rows, 0],
            "values": ["Analysis", top_row + 2, 3, top_row + 1 + n_rows, 3],
            "fill": {"color": "#1f3a5f"},
            "data_labels": {"value": True, "num_format": "0%", "font": {"size": 8}},
        })
        ch.set_title({"name": title, "name_font": {"size": 11, "bold": True}})
        ch.set_y_axis({"num_format": "0%", "major_gridlines": {"visible": True,
                       "line": {"color": "#e6e6e6"}}})
        ch.set_legend({"none": True})
        ch.set_size({"width": 640, "height": 300})
        dash.insert_chart(anchor, ch)

    chart("Share earning over $50k by education", t1, len(edu), "B8")
    chart("Share earning over $50k by occupation", t2, len(occ), "B24")
    chart("Share earning over $50k by age band", t3, len(AGE_BANDS), "B40")
    chart("Share earning over $50k by hours worked", t4, len(HOURS_BANDS), "B56")

    notes = [
        ("What the data says", None),
        ("Education", "A professional degree clears $50k 74% of the time, a doctorate 73%, "
                      "a master's 55%, a bachelor's 41%, high school 16%. The biggest step in "
                      "the whole table is high school to bachelor's, not bachelor's to master's."),
        ("Occupation", "Exec-managerial (48%) and professional specialty (45%) are far above "
                       "service and labouring roles, which sit between 1% and 7%."),
        ("Hours", "People working 50+ hours clear $50k almost three times as often as people "
                  "working 40."),
        ("How to read it", "These overlap: graduates hold the high-paying occupations and work "
                           "longer hours. The tables show association, not cause."),
    ]
    rr = 8
    for label, text in notes:
        if text is None:
            dash.write(rr, 7, label, f_h2)
        else:
            dash.write(rr, 7, f"{label}: {text}", f_txt)
            dash.set_row(rr, 46)
        rr += 1

    wb.close()
    print(f"{out_path} written ({out_path.stat().st_size/1e6:.1f} MB)")


if __name__ == "__main__":
    main()
