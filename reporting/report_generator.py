# Builds one styled Excel workbook per feature + master summary workbook
# Sheet 1: Executive Summary  (KPI cards + 3 charts)
# Sheet 2: Usage & Tokens     (token tables + 4 charts)
# Sheet 3: Cost & Performance (cost/latency tables + 4 charts)
# Sheet 4: Config & Recs      (config table + recommendations + 2 charts)

import logging
import re
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule

from ai_engine.claude_client import Recommendation

logger = logging.getLogger(__name__)

# ── Palette ───────────────────────────────────────────────────────────────────
DARK_BLUE   = "1F3864"
MID_BLUE    = "2E75B6"
LIGHT_BLUE  = "BDD7EE"
ALT_ROW     = "EEF2F8"
WHITE       = "FFFFFF"
RED         = "C00000"
AMBER_HEX   = "ED7D31"
GREEN_HEX   = "70AD47"
LIGHT_RED   = "FFCCCC"
LIGHT_AMBER = "FFE4CC"
LIGHT_GREEN = "CCFFCC"
GREY        = "F2F2F2"

def _fill(c): return PatternFill("solid", fgColor=c)
def _font(bold=False, size=10, color="000000", name="Calibri"):
    return Font(name=name, bold=bold, size=size, color=color)
def _border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)
def _center(): return Alignment(horizontal="center", vertical="center", wrap_text=True)
def _left():   return Alignment(horizontal="left",   vertical="center", wrap_text=True)

def _header_row(ws, row, values, col=1):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=col + i, value=v)
        c.fill = _fill(DARK_BLUE); c.font = _font(bold=True, color=WHITE, size=11)
        c.alignment = _center();   c.border = _border()

def _subheader(ws, row, col, text, span=1):
    c = ws.cell(row=row, column=col, value=text)
    c.fill = _fill(LIGHT_BLUE); c.font = _font(bold=True, color=DARK_BLUE, size=11)
    c.alignment = _left();      c.border = _border()
    if span > 1:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+span-1)

def _data_row(ws, row, values, col=1, alt=False):
    fill = _fill(ALT_ROW) if alt else _fill(WHITE)
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=col + i, value=v)
        c.fill = fill; c.font = _font(); c.border = _border(); c.alignment = _left()

def _kpi_block(ws, row, col, label, value, width=18):
    ws.column_dimensions[get_column_letter(col)].width = width
    lc = ws.cell(row=row,   column=col, value=label)
    lc.fill = _fill(LIGHT_BLUE); lc.font = _font(bold=True, color=DARK_BLUE, size=10)
    lc.alignment = _center();    lc.border = _border()
    vc = ws.cell(row=row+1, column=col, value=value)
    vc.fill = _fill(WHITE);      vc.font = _font(bold=True, color=DARK_BLUE, size=14)
    vc.alignment = _center();    vc.border = _border()

def _write_df(ws, df, start_row, start_col=1):
    _header_row(ws, start_row, list(df.columns), start_col)
    for i, (_, row) in enumerate(df.iterrows()):
        _data_row(ws, start_row+1+i, list(row), start_col, alt=(i%2==1))
    return start_row + 1 + len(df)

def _autofit(ws, mn=10, mx=40):
    for col in ws.columns:
        w = max((len(str(c.value)) if c.value else 0 for c in col), default=mn)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w+2, mn), mx)

def _title(ws, row, col, end_col, text, size=16):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end_col)
    c = ws.cell(row=row, column=col, value=text)
    c.font = _font(bold=True, size=size, color=DARK_BLUE)
    c.alignment = _left()
    ws.row_dimensions[row].height = 28


# ── Sheet 1: Executive Summary ────────────────────────────────────────────────
def _sheet_executive_summary(ws, kpis, models_df, partners_df):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2

    _title(ws, 2, 2, 10, f"Executive Summary — {kpis['feature_id']}")

    ws.merge_cells("B3:J3")
    ws["B3"].value = f"Suite: {kpis['product_suite']}   |   Module: {kpis['gen_ai_module']}"
    ws["B3"].font  = _font(color="666666", size=10)

    kpi_items = [
        ("Requests",     f"{kpis['total_requests']:,}"),
        ("Total Tokens", f"{kpis['total_tokens']:,}"),
        ("Total Cost",   f"${kpis['total_cost']:,.4f}"),
        ("Input Cost",   f"${kpis['total_input_cost']:,.4f}"),
        ("Output Cost",  f"${kpis['total_output_cost']:,.4f}"),
        ("Avg Latency",  f"{kpis['avg_latency_ms']:,.0f} ms"),
        ("Top Model",    kpis["top_model"]),
        ("Top Partner",  kpis["top_partner"]),
        ("Success Rate", f"{kpis['success_rate']}%"),
    ]
    for i, (label, value) in enumerate(kpi_items):
        _kpi_block(ws, 5, 2+i, label, value)
    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 30

    # Helper to write small chart data and return row range
    def _chart_data(ws, start_row, col_a, col_b, header_a, header_b, rows):
        ws.cell(row=start_row, column=col_a, value=header_a).fill = _fill(DARK_BLUE)
        ws.cell(row=start_row, column=col_a).font = _font(bold=True, color=WHITE)
        ws.cell(row=start_row, column=col_b, value=header_b).fill = _fill(DARK_BLUE)
        ws.cell(row=start_row, column=col_b).font = _font(bold=True, color=WHITE)
        for j, (a, b) in enumerate(rows):
            ws.cell(row=start_row+1+j, column=col_a, value=a)
            ws.cell(row=start_row+1+j, column=col_b, value=b)
        return start_row, start_row + len(rows)

    # Cost distribution pie
    _chart_data(ws, 9, 2, 3, "type", "cost",
                [("Input Cost", kpis["total_input_cost"]), ("Output Cost", kpis["total_output_cost"])])
    pie = PieChart(); pie.title = "Cost Distribution"; pie.style = 10; pie.width = 12; pie.height = 10
    pie.add_data(Reference(ws, min_col=3, min_row=9, max_row=11), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=2, min_row=10, max_row=11))
    ws.add_chart(pie, "B13")

    # Top 10 partners by cost bar
    if not partners_df.empty:
        top10 = partners_df.head(10)
        _chart_data(ws, 9, 6, 7, "partner", "total_cost",
                    list(zip(top10["partner_name"].tolist(), top10["total_cost"].tolist())))
        bar = BarChart(); bar.type = "bar"; bar.title = "Top 10 Partners by Cost"
        bar.y_axis.title = "Partner"; bar.x_axis.title = "Cost ($)"
        bar.style = 10; bar.width = 16; bar.height = 12
        bar.add_data(Reference(ws, min_col=7, min_row=9, max_row=9+len(top10)), titles_from_data=True)
        bar.set_categories(Reference(ws, min_col=6, min_row=10, max_row=9+len(top10)))
        ws.add_chart(bar, "H13")

    # Model usage donut
    if not models_df.empty:
        _chart_data(ws, 9, 11, 12, "model", "requests",
                    list(zip(models_df["model"].tolist(), models_df["request_count"].tolist())))
        donut = PieChart(); donut.title = "Model Usage"; donut.style = 10; donut.width = 12; donut.height = 10
        donut.add_data(Reference(ws, min_col=12, min_row=9, max_row=9+len(models_df)), titles_from_data=True)
        donut.set_categories(Reference(ws, min_col=11, min_row=10, max_row=9+len(models_df)))
        ws.add_chart(donut, "P13")


# ── Sheet 2: Usage & Tokens ───────────────────────────────────────────────────
def _sheet_usage_tokens(ws, tokens_df, token_type_df, partner_tok_df, daily_df):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    _title(ws, 2, 2, 8, "Usage & Token Analytics")

    # Token metrics table
    _subheader(ws, 4, 2, "Token Metrics", 2)
    r1 = _write_df(ws, tokens_df, 5, 2)

    # Conditional format: avg input tokens (value column)
    ws.conditional_formatting.add(f"C6:C{r1}",
        CellIsRule(operator="greaterThan", formula=["5000"], fill=_fill(LIGHT_RED),   font=_font(color=RED)))
    ws.conditional_formatting.add(f"C6:C{r1}",
        CellIsRule(operator="between", formula=["2000", "5000"], fill=_fill(LIGHT_AMBER)))
    ws.conditional_formatting.add(f"C6:C{r1}",
        CellIsRule(operator="lessThan", formula=["2000"], fill=_fill(LIGHT_GREEN), font=_font(color="375623")))

    # Token type breakdown table + pie chart
    if not token_type_df.empty:
        _subheader(ws, r1+2, 2, "Token Type Breakdown", 2)
        rt = _write_df(ws, token_type_df, r1+3, 2)
        pie = PieChart(); pie.title = "Token Type Distribution"; pie.style = 10; pie.width = 14; pie.height = 10
        pie.add_data(Reference(ws, min_col=3, min_row=r1+3, max_row=r1+3+len(token_type_df)), titles_from_data=True)
        pie.set_categories(Reference(ws, min_col=2, min_row=r1+4, max_row=r1+3+len(token_type_df)))
        ws.add_chart(pie, "E4")

    # Daily trend line chart
    if not daily_df.empty:
        dr = 4
        for i, (col, hdr) in enumerate([(9, "day"), (10, "requests"), (11, "tokens")]):
            ws.cell(row=dr, column=col, value=hdr).fill = _fill(DARK_BLUE)
            ws.cell(row=dr, column=col).font = _font(bold=True, color=WHITE)
        for i, row in daily_df.iterrows():
            ws.cell(row=dr+1+i, column=9,  value=str(row.get("day", "")))
            ws.cell(row=dr+1+i, column=10, value=row.get("request_count", 0))
            ws.cell(row=dr+1+i, column=11, value=row.get("total_tokens", 0))
        line = LineChart(); line.title = "Daily Request Trend"; line.style = 10; line.width = 18; line.height = 10
        line.add_data(Reference(ws, min_col=10, min_row=dr, max_row=dr+len(daily_df)), titles_from_data=True)
        line.set_categories(Reference(ws, min_col=9, min_row=dr+1, max_row=dr+len(daily_df)))
        ws.add_chart(line, "I15")

    # Partner token clustered bar
    if not partner_tok_df.empty:
        pr = 4
        for i, (col, hdr) in enumerate([(14, "partner"), (15, "input_tokens"), (16, "output_tokens")]):
            ws.cell(row=pr, column=col, value=hdr).fill = _fill(DARK_BLUE)
            ws.cell(row=pr, column=col).font = _font(bold=True, color=WHITE)
        for i, row in partner_tok_df.iterrows():
            ws.cell(row=pr+1+i, column=14, value=row.get("partner_name", ""))
            ws.cell(row=pr+1+i, column=15, value=row.get("total_input_tokens", 0))
            ws.cell(row=pr+1+i, column=16, value=row.get("total_output_tokens", 0))
        pbar = BarChart(); pbar.type = "col"; pbar.title = "Partner Input vs Output Tokens (Top 10)"
        pbar.style = 10; pbar.width = 20; pbar.height = 10
        pbar.add_data(Reference(ws, min_col=15, min_row=pr, max_row=pr+len(partner_tok_df)), titles_from_data=True)
        pbar.add_data(Reference(ws, min_col=16, min_row=pr, max_row=pr+len(partner_tok_df)), titles_from_data=True)
        pbar.set_categories(Reference(ws, min_col=14, min_row=pr+1, max_row=pr+len(partner_tok_df)))
        ws.add_chart(pbar, "N15")

    _autofit(ws)


# ── Sheet 3: Cost & Performance ───────────────────────────────────────────────
def _sheet_cost_performance(ws, cost_summary, cost_by_model, cost_by_partner,
                             daily_df, lat_summary, lat_by_model, models_df):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    _title(ws, 2, 2, 10, "Cost & Performance")

    _subheader(ws, 4, 2, "Cost Summary", 2)
    r1 = _write_df(ws, cost_summary, 5, 2)

    _subheader(ws, 4, 5, "Latency Summary", 2)
    _write_df(ws, lat_summary, 5, 5)

    _subheader(ws, r1+2, 2, "Cost by Model", len(cost_by_model.columns))
    r2 = _write_df(ws, cost_by_model, r1+3, 2)

    lat_col_start = 2 + len(cost_by_model.columns) + 1
    _subheader(ws, r1+2, lat_col_start, "Latency by Model", len(lat_by_model.columns))
    r3 = _write_df(ws, lat_by_model, r1+3, lat_col_start)

    # Latency conditional formatting
    lc = get_column_letter(lat_col_start + 1)
    ws.conditional_formatting.add(f"{lc}{r1+4}:{lc}{r3}",
        CellIsRule(operator="greaterThan", formula=["5000"], fill=_fill(LIGHT_RED)))
    ws.conditional_formatting.add(f"{lc}{r1+4}:{lc}{r3}",
        CellIsRule(operator="between", formula=["2000", "5000"], fill=_fill(LIGHT_AMBER)))
    ws.conditional_formatting.add(f"{lc}{r1+4}:{lc}{r3}",
        CellIsRule(operator="lessThan", formula=["2000"], fill=_fill(LIGHT_GREEN)))

    next_row = max(r2, r3) + 2

    # Cost by model bar chart
    if not cost_by_model.empty:
        cr = next_row
        ws.cell(row=cr, column=2, value="model").fill = _fill(DARK_BLUE)
        ws.cell(row=cr, column=2).font = _font(bold=True, color=WHITE)
        ws.cell(row=cr, column=3, value="total_cost").fill = _fill(DARK_BLUE)
        ws.cell(row=cr, column=3).font = _font(bold=True, color=WHITE)
        for i, row in cost_by_model.iterrows():
            ws.cell(row=cr+1+i, column=2, value=row.get("model", ""))
            ws.cell(row=cr+1+i, column=3, value=row.get("total_cost", 0))
        cb = BarChart(); cb.type = "col"; cb.title = "Cost by Model"; cb.style = 10
        cb.width = 14; cb.height = 10
        cb.add_data(Reference(ws, min_col=3, min_row=cr, max_row=cr+len(cost_by_model)), titles_from_data=True)
        cb.set_categories(Reference(ws, min_col=2, min_row=cr+1, max_row=cr+len(cost_by_model)))
        ws.add_chart(cb, "B" + str(cr+2))

    # Daily cost trend line
    if not daily_df.empty:
        dc = next_row
        ws.cell(row=dc, column=8, value="day").fill = _fill(DARK_BLUE)
        ws.cell(row=dc, column=8).font = _font(bold=True, color=WHITE)
        ws.cell(row=dc, column=9, value="total_cost").fill = _fill(DARK_BLUE)
        ws.cell(row=dc, column=9).font = _font(bold=True, color=WHITE)
        for i, row in daily_df.iterrows():
            ws.cell(row=dc+1+i, column=8, value=str(row.get("day", "")))
            ws.cell(row=dc+1+i, column=9, value=row.get("total_cost", 0))
        dl = LineChart(); dl.title = "Daily Cost Trend"; dl.style = 10; dl.width = 18; dl.height = 10
        dl.add_data(Reference(ws, min_col=9, min_row=dc, max_row=dc+len(daily_df)), titles_from_data=True)
        dl.set_categories(Reference(ws, min_col=8, min_row=dc+1, max_row=dc+len(daily_df)))
        ws.add_chart(dl, "H" + str(dc+2))

    _autofit(ws)


# ── Sheet 4: Config & Recommendations ────────────────────────────────────────
def _sheet_config_recs(ws, config_df, recs, finish_df, dup_df, prompt_df):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    _title(ws, 2, 2, 12, "Config & Recommendations")

    cur = 4

    # Config table
    if not config_df.empty:
        _subheader(ws, cur, 2, "Hyperparameter Configuration", len(config_df.columns))
        r1 = _write_df(ws, config_df, cur+1, 2)
        # Flag rows where max_tokens > 3x actual output
        for i, row in config_df.iterrows():
            if row.get("avg_max_tokens", 0) > 3 * max(row.get("avg_actual_output", 1), 1):
                for c in range(2, 2+len(config_df.columns)):
                    ws.cell(row=cur+2+i, column=c).fill = _fill(LIGHT_AMBER)
        cur = r1 + 2

    # Finish reason table
    if not finish_df.empty:
        _subheader(ws, cur, 2, "Finish Reason Distribution", len(finish_df.columns))
        r2 = _write_df(ws, finish_df, cur+1, 2)
        cur = r2 + 2

    # Duplicate requests table
    if not dup_df.empty:
        _subheader(ws, cur, 2, "Duplicate Requests (Caching Opportunities)", len(dup_df.columns))
        r3 = _write_df(ws, dup_df, cur+1, 2)
        cur = r3 + 2

    # Longest prompts table
    if not prompt_df.empty:
        _subheader(ws, cur, 2, "Longest Prompts Sample (Top 20)", len(prompt_df.columns))
        r4 = _write_df(ws, prompt_df, cur+1, 2)
        cur = r4 + 2

    # Recommendations table
    _subheader(ws, cur, 2, "Optimization Recommendations", 6)
    _header_row(ws, cur+1, ["Priority", "Category", "Feature", "Issue", "Recommendation", "Est. Savings %"], 2)

    priority_fill = {"HIGH": LIGHT_RED, "MEDIUM": LIGHT_AMBER, "LOW": LIGHT_GREEN}
    priority_font = {
        "HIGH":   _font(bold=True, color=RED),
        "MEDIUM": _font(bold=True, color="833C00"),
        "LOW":    _font(bold=True, color="375623"),
    }
    sorted_recs = sorted(recs, key=lambda r: {"HIGH": 0, "MEDIUM": 1, "LOW": 2}.get(r.priority, 3))
    for i, rec in enumerate(sorted_recs):
        row = cur + 2 + i
        _data_row(ws, row, [rec.priority, rec.category, rec.feature,
                             rec.issue, rec.recommendation, rec.estimated_savings_pct], 2, i%2==1)
        pc = ws.cell(row=row, column=2)
        pc.fill = _fill(priority_fill.get(rec.priority, WHITE))
        pc.font = priority_font.get(rec.priority, _font())
        pc.alignment = _center()

    rec_end = cur + 2 + len(sorted_recs)

    # Priority distribution pie
    if recs:
        counts = Counter(r.priority for r in recs)
        pr = rec_end + 2
        ws.cell(row=pr, column=2, value="priority").fill = _fill(DARK_BLUE)
        ws.cell(row=pr, column=2).font = _font(bold=True, color=WHITE)
        ws.cell(row=pr, column=3, value="count").fill = _fill(DARK_BLUE)
        ws.cell(row=pr, column=3).font = _font(bold=True, color=WHITE)
        for j, (pri, cnt) in enumerate(counts.items()):
            ws.cell(row=pr+1+j, column=2, value=pri)
            ws.cell(row=pr+1+j, column=3, value=cnt)
        pp = PieChart(); pp.title = "Priority Distribution"; pp.style = 10; pp.width = 12; pp.height = 10
        pp.add_data(Reference(ws, min_col=3, min_row=pr, max_row=pr+len(counts)), titles_from_data=True)
        pp.set_categories(Reference(ws, min_col=2, min_row=pr+1, max_row=pr+len(counts)))
        ws.add_chart(pp, "F" + str(pr))

        # Savings by category bar
        cat_sav = defaultdict(float)
        for r in recs: cat_sav[r.category] += r.estimated_savings_pct
        sr = rec_end + 2
        ws.cell(row=sr, column=9, value="category").fill = _fill(DARK_BLUE)
        ws.cell(row=sr, column=9).font = _font(bold=True, color=WHITE)
        ws.cell(row=sr, column=10, value="savings_pct").fill = _fill(DARK_BLUE)
        ws.cell(row=sr, column=10).font = _font(bold=True, color=WHITE)
        for j, (cat, sav) in enumerate(cat_sav.items()):
            ws.cell(row=sr+1+j, column=9, value=cat)
            ws.cell(row=sr+1+j, column=10, value=round(sav, 1))
        sb = BarChart(); sb.type = "col"; sb.title = "Est. Savings by Category (%)"
        sb.style = 10; sb.width = 14; sb.height = 10
        sb.add_data(Reference(ws, min_col=10, min_row=sr, max_row=sr+len(cat_sav)), titles_from_data=True)
        sb.set_categories(Reference(ws, min_col=9, min_row=sr+1, max_row=sr+len(cat_sav)))
        ws.add_chart(sb, "J" + str(sr+2))

    # Wrap text for issue/recommendation columns
    for row in ws.iter_rows():
        for cell in row:
            if cell.column in (5, 6):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    _autofit(ws)


# ── Main class ────────────────────────────────────────────────────────────────
class ReportGenerator:

    def __init__(self, output_dir: str = "reports"):
        self.week  = datetime.now().strftime("%Y-W%V")
        self.date  = datetime.now().strftime("%Y-%m-%d")
        self.outdir = Path(output_dir) / self.week
        self.outdir.mkdir(parents=True, exist_ok=True)

    def _safe(self, name: str) -> str:
        return re.sub(r"[^a-zA-Z0-9_\-]", "_", name)[:60]

    def build_feature_workbook(self, analyzer, feature_df: pd.DataFrame,
                                recs: list[Recommendation]) -> Path:
        kpis           = analyzer.build_summary_kpis(feature_df)
        tokens_df      = analyzer.build_tokens_df(feature_df)
        token_type_df  = analyzer.build_token_type_df(feature_df)
        models_df      = analyzer.build_models_df(feature_df)
        partners_df    = analyzer.build_partners_df(feature_df)
        lat_sum, lat_m = analyzer.build_latency_df(feature_df)
        cost_sum, cost_m, cost_p, daily = analyzer.build_cost_df(feature_df)
        config_df      = analyzer.build_config_df(feature_df)
        partner_tok    = analyzer.build_partner_tokens_df(feature_df)
        dup_df         = analyzer.build_duplicates_df(feature_df)
        finish_df      = analyzer.build_finish_reason_df(feature_df)
        prompt_df      = analyzer.build_prompt_analysis_df(feature_df)

        wb = Workbook()
        wb.remove(wb.active)

        ws1 = wb.create_sheet("Executive Summary");    ws1.tab_color = MID_BLUE
        ws2 = wb.create_sheet("Usage & Tokens");       ws2.tab_color = GREEN_HEX
        ws3 = wb.create_sheet("Cost & Performance");   ws3.tab_color = AMBER_HEX
        ws4 = wb.create_sheet("Config & Recs");        ws4.tab_color = RED

        _sheet_executive_summary(ws1, kpis, models_df, partners_df)
        _sheet_usage_tokens(ws2, tokens_df, token_type_df, partner_tok, daily)
        _sheet_cost_performance(ws3, cost_sum, cost_m, cost_p, daily, lat_sum, lat_m, models_df)
        _sheet_config_recs(ws4, config_df, recs, finish_df, dup_df, prompt_df)

        fname = self.outdir / f"{self._safe(kpis['feature_id'])}_{self.date}.xlsx"
        wb.save(fname)
        logger.info(f"Saved: {fname}")
        return fname

    def build_summary_workbook(self, analyzer, df: pd.DataFrame) -> Path:
        summary_df = analyzer.build_summary_all_features(df)

        wb = Workbook()
        ws = wb.active
        ws.title = "All Features"
        ws.sheet_view.showGridLines = False
        ws.column_dimensions["A"].width = 2

        _title(ws, 2, 2, 8, f"GenAI Analytics — All Features — {self.week}")
        r = _write_df(ws, summary_df, 4, 2)

        # Color scale on total_cost
        if not summary_df.empty:
            ci = summary_df.columns.tolist().index("total_cost")
            cc = get_column_letter(2 + ci)
            ws.conditional_formatting.add(f"{cc}5:{cc}{r}",
                ColorScaleRule(
                    start_type="min", start_color="63BE7B",
                    mid_type="percentile", mid_value=50, mid_color="FFEB84",
                    end_type="max", end_color="F8696B",
                ))

            # Top 10 features by cost horizontal bar
            top10 = summary_df.head(10)
            cr = r + 2
            ws.cell(row=cr, column=2, value="feature_id").fill = _fill(DARK_BLUE)
            ws.cell(row=cr, column=2).font = _font(bold=True, color=WHITE)
            ws.cell(row=cr, column=3, value="total_cost").fill = _fill(DARK_BLUE)
            ws.cell(row=cr, column=3).font = _font(bold=True, color=WHITE)
            for i, row in top10.iterrows():
                ws.cell(row=cr+1+i, column=2, value=row["feature_id"])
                ws.cell(row=cr+1+i, column=3, value=row["total_cost"])
            chart = BarChart(); chart.type = "bar"; chart.title = "Top 10 Features by Cost"
            chart.y_axis.title = "Feature"; chart.x_axis.title = "Cost ($)"
            chart.style = 10; chart.width = 22; chart.height = 14
            chart.add_data(Reference(ws, min_col=3, min_row=cr, max_row=cr+len(top10)), titles_from_data=True)
            chart.set_categories(Reference(ws, min_col=2, min_row=cr+1, max_row=cr+len(top10)))
            ws.add_chart(chart, "B" + str(cr+2))

        _autofit(ws)
        fname = self.outdir / f"summary_all_features_{self.date}.xlsx"
        wb.save(fname)
        logger.info(f"Summary saved: {fname}")
        return fname
