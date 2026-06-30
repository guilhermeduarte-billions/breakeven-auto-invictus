"""Aba Engenharia Reversa — cenário mínimo para receita líquida / ROI = 0."""
from __future__ import annotations

import re
import unicodedata
from pathlib import Path
from typing import Any

import yaml
import xlsxwriter

from generate_breakeven_helpers import prem_value_col_name

# Layout visível
COL_V_LABEL = 0   # A
COL_V_HOJE = 1    # B
COL_V_NEED = 2    # C
COL_V_GAP = 3     # D — seções 1/2/4: gap; seção 3: meta viável
COL_V_RATE_GAP = 4  # E — só seção 3 (taxas)
COL_V_STATUS = 5  # F — só seção 3 (taxas)

LAST_COL_SIMPLE = "D"
LAST_COL_FULL = "F"

# Motor oculto — cenários P/R/O/BE + meses (G+)
COL_ENG_PESS = 6
COL_ENG_REAL = 7
COL_ENG_OTIM = 8
COL_ENG_BE = 9
COL_INV = 10
COL_COST = 11
COL_TICKET = 12
COL_MARGIN = 13
COL_LUCRO = 14
COL_SALES = 15
COL_SQL = 16
COL_CONN = 17
COL_MQL = 18
COL_LEAD = 19
COL_CAC = 20
COL_CPL = 21
COL_RATE_SQL = 22
COL_RATE_LEAD = 23
COL_ROI = 24
LAST_DATA_COL = COL_ROI

_BENCHMARKS_PATH = (
    Path(__file__).resolve().parents[2] / "assets" / "segment_funnel_benchmarks.yaml"
)

# Linhas visíveis (1-based)
R_TITLE = 1
R_NARR = 2
R_SUM_SEC = 4
R_SUM_HDR = 5
R_SUM_FIRST = 6
R_VOL_SEC = 12
R_VOL_HDR = 13
R_VOL_FIRST = 14
R_RATE_SEC = 23
R_RATE_HDR = 24
R_RATE_FIRST = 25
R_BUD_SEC = 34
R_BUD_HDR = 35
R_BUD_FIRST = 36
R_NOTE = 40

# Motor oculto (fórmulas mensais + médias)
R_ENGINE_FIRST = 48


def _col_name(col: int) -> str:
    return xlsxwriter.utility.xl_col_to_name(col)


def _normalize_segment(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text.strip().lower())
    ascii_text = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    ascii_text = re.sub(r"[^a-z0-9]+", "_", ascii_text).strip("_")
    return ascii_text or "default"


def _load_benchmarks() -> dict[str, dict[str, Any]]:
    if not _BENCHMARKS_PATH.exists():
        return {"default": {"label": "Inside Sales (geral)"}}
    return yaml.safe_load(_BENCHMARKS_PATH.read_text(encoding="utf-8")) or {}


def resolve_segment_benchmark(segment_raw: str | None) -> tuple[str, dict[str, Any]]:
    catalog = _load_benchmarks()
    key = _normalize_segment(segment_raw or "")
    if key in catalog:
        return key, catalog[key]
    for candidate, payload in catalog.items():
        if candidate == "default":
            continue
        if candidate in key or key in candidate:
            return candidate, payload
    return "default", catalog.get("default", {})


def _scenario_avg(sheet: str, row: int, first: str, last: str) -> str:
    return f"=IFERROR(AVERAGE('{sheet}'!{first}{row}:{last}{row}),\"\")"


def _rate_refs(has_lead_quali: bool) -> dict[str, int]:
    base = {
        "impressions_row": 16,
        "clicks_row": 18,
        "impression_click_stage": 17,
        "click_lead_stage": 19,
        "lead_mql_stage": 21,
        "sales_row": 32,
        "leads_row": 20,
    }
    if has_lead_quali:
        base.update(
            {
                "connection_stage": 23,
                "mql_stage": 25,
                "mql_sql_stage": 27,
                "sql_sale_stage": 29,
                "connections_row": 22,
                "mqls_row": 24,
                "sqls_row": 26,
            }
        )
    else:
        base.update(
            {
                "mql_sql_stage": 23,
                "sql_sale_stage": 25,
                "mqls_row": 22,
                "sqls_row": 24,
            }
        )
    return base


def _month_cols(has_lead_quali: bool) -> dict[str, int]:
    if has_lead_quali:
        return {
            "investment": COL_INV,
            "cost_total": COL_COST,
            "ticket": COL_TICKET,
            "margin": COL_MARGIN,
            "profit_per_sale": COL_LUCRO,
            "sales": COL_SALES,
            "sqls": COL_SQL,
            "connections": COL_CONN,
            "mqls": COL_MQL,
            "leads": COL_LEAD,
            "cac": COL_CAC,
            "cpl": COL_CPL,
            "sql_sale_rate": COL_RATE_SQL,
            "lead_sale_rate": COL_RATE_LEAD,
            "roi": COL_ROI,
        }
    return {
        "investment": COL_INV,
        "cost_total": COL_COST,
        "ticket": COL_TICKET,
        "margin": COL_MARGIN,
        "profit_per_sale": COL_LUCRO,
        "sales": COL_SALES,
        "sqls": COL_SQL,
        "mqls": COL_MQL - 1,
        "leads": COL_LEAD - 1,
        "cac": COL_CAC - 1,
        "cpl": COL_CPL - 1,
        "sql_sale_rate": COL_RATE_SQL - 1,
        "lead_sale_rate": COL_RATE_LEAD - 1,
        "roi": COL_ROI - 1,
    }


def _breakeven_month_roi_formula(excel_row: int, mcols: dict[str, int]) -> str:
    cost = f"{_col_name(mcols['cost_total'])}{excel_row}"
    ticket = f"{_col_name(mcols['ticket'])}{excel_row}"
    margin = f"{_col_name(mcols['margin'])}{excel_row}"
    lucro = f"{_col_name(mcols['profit_per_sale'])}{excel_row}"
    exact_sales = f"IF({lucro}=0,\"\",{cost}/{lucro})"
    mc = f"({exact_sales}*{ticket}*{margin})"
    return f"IF({cost}=0,\"\",(({mc}-{cost})/{cost}))"


def _breakeven_roi_avg_formula(mcols: dict[str, int], first_row: int, last_row: int) -> str:
    col = _col_name(mcols["roi"])
    return f"IFERROR(AVERAGE({col}{first_row}:{col}{last_row}),\"\")"


def _be_monthly_avg(col: int, first_row: int, last_row: int) -> str:
    return f"IFERROR(AVERAGE({_col_name(col)}{first_row}:{_col_name(col)}{last_row}),\"\")"


def _month_detail_formulas(
    scen_col: str,
    mediana_col: str,
    prem_margin: str,
    has_lead_quali: bool,
) -> dict[str, str]:
    refs = _rate_refs(has_lead_quali)
    lucro = f"'Realista'!{scen_col}7*{prem_margin}"
    sales = f"IF({lucro}=0,\"\",ROUNDUP('Realista'!{scen_col}5/({lucro}),0))"
    sqls = (
        f"IF('Realista'!${mediana_col}${refs['sql_sale_stage']}=0,\"\","
        f"ROUNDUP({sales}/'Realista'!${mediana_col}${refs['sql_sale_stage']},0))"
    )
    mqls = (
        f"IF('Realista'!${mediana_col}${refs['mql_sql_stage']}=0,\"\","
        f"ROUNDUP({sqls}/'Realista'!${mediana_col}${refs['mql_sql_stage']},0))"
    )
    if has_lead_quali:
        connections = (
            f"IF('Realista'!${mediana_col}${refs['connection_stage']}=0,\"\","
            f"ROUNDUP({mqls}/'Realista'!${mediana_col}${refs['connection_stage']},0))"
        )
        leads = (
            f"IF('Realista'!${mediana_col}${refs['lead_mql_stage']}=0,\"\","
            f"ROUNDUP({connections}/'Realista'!${mediana_col}${refs['lead_mql_stage']},0))"
        )
    else:
        connections = None
        leads = (
            f"IF('Realista'!${mediana_col}${refs['lead_mql_stage']}=0,\"\","
            f"ROUNDUP({mqls}/'Realista'!${mediana_col}${refs['lead_mql_stage']},0))"
        )
    out = {
        "investment": f"'Realista'!{scen_col}4",
        "cost_total": f"'Realista'!{scen_col}5",
        "ticket": f"'Realista'!{scen_col}7",
        "margin": prem_margin,
        "profit_per_sale": lucro,
        "sales": sales,
        "sqls": sqls,
        "mqls": mqls,
        "leads": leads,
        "cac": f"IF({sales}=0,\"\",'Realista'!{scen_col}5/{sales})",
        "cpl": f"IF({leads}=0,\"\",'Realista'!{scen_col}5/{leads})",
        "sql_sale_rate": f"IF({sqls}=0,\"\",{sales}/{sqls})",
        "lead_sale_rate": f"IF({leads}=0,\"\",{sales}/{leads})",
    }
    if connections is not None:
        out["connections"] = connections
    return out


def build_narrative_summary(*, segment_label: str) -> str:
    return (
        "Engenharia reversa: partindo do ROI = 0, quantas vendas e quais volumes/taxas o funil "
        "precisa entregar — e quais alavancas você controla para fechar o gap.\n"
        f"Segmento de referência: {segment_label}."
    )


def _segment_rate_cap(segment_payload: dict[str, Any], bench_key: str, default: float) -> float:
    bounds = segment_payload.get(bench_key)
    hi = float(bounds[1]) if bounds and len(bounds) > 1 else default
    return min(hi, 1.0)


def _cps_improvement_factor(segment_payload: dict[str, Any]) -> float:
    pct = float(segment_payload.get("cps_improvement_max_pct") or 0.15)
    return max(0.01, 1.0 - pct)


def _bench_rate_caps(segment_payload: dict[str, Any]) -> dict[str, float]:
    return {
        "sql_sale": _segment_rate_cap(segment_payload, "sql_sale", 0.35),
        "mql_sql": _segment_rate_cap(segment_payload, "mql_sql", 0.55),
        "lead_mql": _segment_rate_cap(segment_payload, "lead_mql", 0.45),
        "click_lead": _segment_rate_cap(segment_payload, "click_lead", 0.08),
        "impression_click": _segment_rate_cap(segment_payload, "impression_click", 0.07),
    }


def _realista_vol_avg(sheet: str, row: int, first: str, last: str) -> str:
    return f"IFERROR(AVERAGE('{sheet}'!{first}{row}:{last}{row}),\"\")"


def _funnel_chain(be_s: str, rates: dict[str, str], *, has_lead_quali: bool) -> dict[str, str]:
    r_sql, r_mql, r_lead, r_click, r_imp = (
        rates["sql"],
        rates["mql"],
        rates["lead"],
        rates["click"],
        rates["imp"],
    )
    r_conn = rates.get("conn", "0")
    sql_n = f"IF(OR({be_s}=0,{r_sql}=0),\"\",ROUNDUP({be_s}/MIN({r_sql},1),0))"
    mql_n = f"IF(OR({sql_n}=0,{r_mql}=0),\"\",ROUNDUP({sql_n}/MIN({r_mql},1),0))"
    if has_lead_quali:
        conn_n = f"IF(OR({mql_n}=0,{r_conn}=0),\"\",ROUNDUP({mql_n}/MIN({r_conn},1),0))"
        lead_n = f"IF(OR({conn_n}=0,{r_lead}=0),\"\",ROUNDUP({conn_n}/MIN({r_lead},1),0))"
    else:
        conn_n = ""
        lead_n = f"IF(OR({mql_n}=0,{r_lead}=0),\"\",ROUNDUP({mql_n}/MIN({r_lead},1),0))"
    click_n = f"IF(OR({lead_n}=0,{r_click}=0),\"\",ROUNDUP({lead_n}/MIN({r_click},1),0))"
    imp_n = f"IF(OR({click_n}=0,{r_imp}=0),\"\",ROUNDUP({click_n}/MIN({r_imp},1),0))"
    out = {"sales": be_s, "sqls": sql_n, "mqls": mql_n, "leads": lead_n, "clicks": click_n, "impressions": imp_n}
    if has_lead_quali:
        out["connections"] = conn_n
    return out


def _build_funnel_budget_formulas(
    *,
    refs: dict[str, int],
    realista: str,
    med: str,
    fp: str,
    lp: str,
    be_col: str,
    sales_row: int,
    media_avg_expr: str,
    segment_payload: dict[str, Any],
    has_lead_quali: bool,
) -> dict[str, str]:
    """Volumes BE, impressões entregáveis vs necessárias, veredito."""
    be_s = f"{be_col}{sales_row}"
    rt = realista
    r_real: dict[str, str] = {
        "sql": f"'{rt}'!{med}{refs['sql_sale_stage']}",
        "mql": f"'{rt}'!{med}{refs['mql_sql_stage']}",
        "lead": f"'{rt}'!{med}{refs['lead_mql_stage']}",
        "click": f"'{rt}'!{med}{refs['click_lead_stage']}",
        "imp": f"'{rt}'!{med}{refs['impression_click_stage']}",
    }
    if has_lead_quali:
        r_real["conn"] = f"'{rt}'!{med}{refs['connection_stage']}"

    caps = _bench_rate_caps(segment_payload)
    r_cap = {k: str(v) for k, v in {
        "sql": caps["sql_sale"],
        "mql": caps["mql_sql"],
        "lead": caps["lead_mql"],
        "click": caps["click_lead"],
        "imp": caps["impression_click"],
    }.items()}
    if has_lead_quali:
        r_cap["conn"] = "1"

    chain = _funnel_chain(be_s, r_real, has_lead_quali=has_lead_quali)
    chain_cap = _funnel_chain(be_s, r_cap, has_lead_quali=has_lead_quali)
    imp_need = chain["impressions"]
    imp_need_cap = chain_cap["impressions"]

    def vol_cur(row_key: str) -> str:
        return _realista_vol_avg(rt, refs[row_key], fp, lp)

    cps_med = f"'{rt}'!{med}34"
    imp_factor = _cps_improvement_factor(segment_payload)
    cps_opt = f"IF({cps_med}=0,\"\",{cps_med}*{imp_factor})"
    imp_aff = f"IF(OR({media_avg_expr}=0,{cps_med}=0),\"\",ROUND({media_avg_expr}/{cps_med},0))"
    imp_aff_opt = f"IF(OR({media_avg_expr}=0,{cps_opt}=0),\"\",ROUND({media_avg_expr}/{cps_opt},0))"

    verdict = (
        f"IF({imp_need}=\"\",\"\","
        f"IF({imp_aff}>={imp_need},\"Fecha com mídia e CPS actuais\","
        f"IF({imp_aff_opt}>={imp_need},\"Fecha se CPS melhorar ~{int((1-imp_factor)*100)}%\","
        f"IF({imp_aff_opt}>={imp_need_cap},\"Fecha com CPS otimista + taxas no teto do segmento\","
        f"\"Não fecha só com volume — melhorar conversão ou aumentar mídia\"))))"
    )
    return {
        **chain,
        "imp_cur": imp_aff,
        "imp_need": imp_need,
        "verdict": verdict,
        "media": media_avg_expr,
        "cps": cps_med,
        "vol_today": {
            "sales": vol_cur("sales_row"),
            "sqls": vol_cur("sqls_row"),
            "mqls": vol_cur("mqls_row"),
            "leads": vol_cur("leads_row"),
            "clicks": vol_cur("clicks_row"),
            "impressions": vol_cur("impressions_row"),
            **({"connections": vol_cur("connections_row")} if has_lead_quali else {}),
        },
    }


_INVIAVEL_RATE = "Inviável (>100%)"
_INVIAVEL_TICKET = "Inviável (>+10%)"


def _capped_rate_meta(raw_expr: str, cap: float, cur_cell: str) -> tuple[str, str, str]:
    """To be (necessária), meta viável e status. Taxa de conversão não pode exceder 100%."""
    cap_s = str(cap)
    need = (
        f"IF({raw_expr}=\"\",\"\","
        f"IF({raw_expr}>1,\"{_INVIAVEL_RATE}\","
        f"{raw_expr}))"
    )
    meta = (
        f"IF({raw_expr}=\"\",\"\","
        f"IF({raw_expr}>1,\"{_INVIAVEL_RATE}\","
        f"MIN({raw_expr},1,{cap_s})))"
    )
    viab = (
        f"IF({raw_expr}=\"\",\"\","
        f"IF({raw_expr}>1,\"Não — impossível nesta etapa\","
        f"IF({raw_expr}>{cap_s},\"Acima do benchmark\","
        f"IF({raw_expr}<={cur_cell},\"OK hoje\",\"Pode fechar\"))))"
    )
    return need, meta, viab


def _rate_gap_formula(row: int) -> str:
    """Gap numérico só quando meta viável é taxa; senão em branco."""
    meta = _col_name(COL_V_GAP)
    hoje = _col_name(COL_V_HOJE)
    return f"=IF(ISNUMBER({meta}{row}),{meta}{row}-{hoje}{row},\"\")"


def _build_lever_rows(
    *,
    refs: dict[str, int],
    realista: str,
    med: str,
    fp: str,
    lp: str,
    be_col: str,
    real_col: str,
    sales_row: int,
    cost_row: int,
    prem_margin: str,
    segment_payload: dict[str, Any],
    has_lead_quali: bool,
    extra_stage_label: str,
    formula_percent: Any,
    formula_currency: Any,
) -> list[tuple[str, str, str, str, str, Any]]:
    be_sales = f"{be_col}{sales_row}"
    rt = realista

    def vol(row_key: str) -> str:
        return _realista_vol_avg(rt, refs[row_key], fp, lp)

    def cur_rate(stage_key: str) -> str:
        return f"'{rt}'!{med}{refs[stage_key]}"

    sql_r = vol("sqls_row")
    mql_r = vol("mqls_row")
    lead_r = vol("leads_row")
    click_r = vol("clicks_row")
    imp_r = vol("impressions_row")
    cur_sql, cur_mql, cur_lead = cur_rate("sql_sale_stage"), cur_rate("mql_sql_stage"), cur_rate("lead_mql_stage")
    cur_click, cur_imp = cur_rate("click_lead_stage"), cur_rate("impression_click_stage")

    cap_sql = _segment_rate_cap(segment_payload, "sql_sale", 0.35)
    cap_mql = _segment_rate_cap(segment_payload, "mql_sql", 0.55)
    cap_lead = _segment_rate_cap(segment_payload, "lead_mql", 0.45)
    cap_click = _segment_rate_cap(segment_payload, "click_lead", 0.08)
    cap_imp = _segment_rate_cap(segment_payload, "impression_click", 0.07)

    raw_sql = f"IF({sql_r}=0,\"\",{be_sales}/{sql_r})"
    raw_mql = f"IF({mql_r}=0,\"\",IF({cur_sql}=0,\"\",{be_sales}/({cur_sql}*{mql_r})))"
    raw_lead = f"IF({lead_r}=0,\"\",IF(OR({cur_sql}=0,{cur_mql}=0),\"\",{be_sales}/({cur_sql}*{cur_mql}*{lead_r})))"
    raw_click = (
        f"IF({click_r}=0,\"\",IF(OR({cur_sql}=0,{cur_mql}=0,{cur_lead}=0),"
        f"\"\",{be_sales}/({cur_sql}*{cur_mql}*{cur_lead}*{click_r})))"
    )
    raw_imp = (
        f"IF({imp_r}=0,\"\",IF(OR({cur_sql}=0,{cur_mql}=0,{cur_lead}=0,{cur_click}=0),"
        f"\"\",{be_sales}/({cur_sql}*{cur_mql}*{cur_lead}*{cur_click}*{imp_r})))"
    )

    n_sql, m_sql, v_sql = _capped_rate_meta(raw_sql, cap_sql, cur_sql)
    n_mql, m_mql, v_mql = _capped_rate_meta(raw_mql, cap_mql, cur_mql)
    n_lead, m_lead, v_lead = _capped_rate_meta(raw_lead, cap_lead, cur_lead)
    n_click, m_click, v_click = _capped_rate_meta(raw_click, cap_click, cur_click)
    n_imp, m_imp, v_imp = _capped_rate_meta(raw_imp, cap_imp, cur_imp)

    def row(name: str, cur: str, need: str, meta: str, viab: str, fmt: Any) -> tuple[str, str, str, str, str, Any]:
        return (name, f"={cur}", f"={need}", f"={meta}", f"={viab}", fmt)

    cur_ticket = f"IFERROR(AVERAGE('{rt}'!{fp}7:{lp}7),\"\")"
    ticket_min = (
        f"IF(OR({real_col}{sales_row}=0,{prem_margin}=0),"
        f"\"\",{be_col}{cost_row}/({real_col}{sales_row}*{prem_margin}))"
    )
    ticket_cap = f"{cur_ticket}*1.1"
    n_ticket = (
        f"IF({cur_ticket}=0,\"\","
        f"IF({ticket_min}>{ticket_cap},\"{_INVIAVEL_TICKET}\",{ticket_min}))"
    )
    meta_ticket = (
        f"IF({cur_ticket}=0,\"\","
        f"IF({ticket_min}>{ticket_cap},\"{_INVIAVEL_TICKET}\","
        f"MIN({ticket_min},{ticket_cap})))"
    )
    viab_ticket = (
        f"IF({cur_ticket}=0,\"\","
        f"IF({ticket_min}>{ticket_cap},\"Não — impossível nesta alavanca\","
        f"IF({ticket_min}<={cur_ticket},\"OK hoje\",\"Pode fechar\")))"
    )

    rows: list[tuple[str, str, str, str, str, Any]] = [
        row("SQLs → Vendas", cur_sql, n_sql, m_sql, v_sql, formula_percent),
        row("MQLs → SQLs", cur_mql, n_mql, m_mql, v_mql, formula_percent),
        row("Leads → MQLs", cur_lead, n_lead, m_lead, v_lead, formula_percent),
        row("Cliques → Leads", cur_click, n_click, m_click, v_click, formula_percent),
        row("Impressões → Cliques", cur_imp, n_imp, m_imp, v_imp, formula_percent),
        row("Ticket médio", cur_ticket, n_ticket, meta_ticket, viab_ticket, formula_currency),
    ]
    if has_lead_quali:
        conn_r = vol("connections_row")
        cur_conn = cur_rate("connection_stage")
        raw_conn = f"IF({conn_r}=0,\"\",IF(OR({cur_sql}=0,{cur_mql}=0),\"\",{be_sales}/({cur_sql}*{cur_mql}*{conn_r})))"
        n_c, m_c, v_c = _capped_rate_meta(raw_conn, 1.0, cur_conn)
        rows.insert(2, row(f"Leads → {extra_stage_label}", cur_conn, n_c, m_c, v_c, formula_percent))
    return rows


def _build_row_specs(
    refs: dict[str, int],
    has_lead_quali: bool,
    extra_stage_label: str,
    formula_currency: Any,
    formula_percent: Any,
    formula_int: Any,
    formula_roi: Any,
) -> list[dict[str, Any]]:
    specs: list[dict[str, Any]] = [
        {"label": "Investimento médio/mês", "scen_row": 4, "key": "investment", "fmt": formula_currency},
        {"label": "Custo total médio/mês", "scen_row": 5, "key": "cost_total", "fmt": formula_currency},
        {"label": "Ticket médio", "scen_row": 7, "key": "ticket", "fmt": formula_currency},
        {"label": "Margem", "scen_row": "margin", "key": "margin", "fmt": formula_percent},
        {"label": "Lucro por venda", "scen_row": "lucro", "key": "profit_per_sale", "fmt": formula_currency},
        {"label": "Leads/mês", "scen_row": refs["leads_row"], "key": "leads", "fmt": formula_int},
        {"label": "MQLs/mês", "scen_row": refs["mqls_row"], "key": "mqls", "fmt": formula_int},
    ]
    if has_lead_quali:
        specs.append(
            {
                "label": f"{extra_stage_label}/mês",
                "scen_row": refs["connections_row"],
                "key": "connections",
                "fmt": formula_int,
            }
        )
    specs.extend(
        [
            {"label": "SQLs/mês", "scen_row": refs["sqls_row"], "key": "sqls", "fmt": formula_int},
            {"label": "Vendas/mês", "scen_row": refs["sales_row"], "key": "sales", "fmt": formula_int},
            {"label": "Receita líquida / MC média", "scen_row": 9, "key": "mc_avg", "fmt": formula_currency},
            {"label": "ROI futuro", "scen_row": 10, "key": "roi", "fmt": formula_roi},
        ]
    )
    return specs


def _spec_index(specs: list[dict[str, Any]], key: str) -> int:
    for i, spec in enumerate(specs):
        if spec["key"] == key:
            return i
    raise KeyError(key)


def _excel_col_idx(name: str) -> int:
    idx = 0
    for ch in name.upper():
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def _scen_col_for_month(first_col_name: str, month_idx: int) -> str:
    return _col_name(_excel_col_idx(first_col_name) + month_idx)


def _write_visible_section(
    ws,
    header,
    section,
    last_col: str,
    *,
    sec_row: int,
    hdr_row: int,
    title: str,
    label_hdr: str = "Métrica",
    real_hdr: str = "Hoje (Realista)",
    need_hdr: str = "Precisa (BE)",
    status_hdr: str = "Gap / status",
) -> None:
    ws.merge_range(f"A{sec_row}:{last_col}{sec_row}", title, section)
    r = hdr_row - 1
    ws.write(r, COL_V_LABEL, label_hdr, header)
    ws.write(r, COL_V_HOJE, real_hdr, header)
    ws.write(r, COL_V_NEED, need_hdr, header)
    ws.write(r, COL_V_GAP, status_hdr, header)


def _write_rate_section_headers(ws, header, section, last_col: str, *, sec_row: int, hdr_row: int, title: str) -> None:
    ws.merge_range(f"A{sec_row}:{last_col}{sec_row}", title, section)
    r = hdr_row - 1
    ws.write(r, COL_V_LABEL, "Etapa / alavanca", header)
    ws.write(r, COL_V_HOJE, "Hoje", header)
    ws.write(r, COL_V_NEED, "Necessária (BE)", header)
    ws.write(r, COL_V_GAP, "Meta viável", header)
    ws.write(r, COL_V_RATE_GAP, "Gap", header)
    ws.write(r, COL_V_STATUS, "Fecha solo?", header)


def _gap_formula(row: int, need_col: int = COL_V_NEED, hoje_col: int = COL_V_HOJE) -> str:
    return f"={_col_name(need_col)}{row}-{_col_name(hoje_col)}{row}"


def write_engenharia_reversa_worksheet(
    workbook: xlsxwriter.Workbook,
    *,
    formats: dict[str, Any],
    scenario_sheet_order: tuple[str, ...],
    scen_proj_first_name: str,
    scen_proj_last_name: str,
    scen_mediana_col_name: str,
    month_headers: list[str],
    has_lead_quali: bool,
    extra_stage_label: str,
    config_data: dict[str, Any],
    realista_financial: list[dict[str, Any]],
    margin: float,
    max_conversion_rate: float,
) -> None:
    if "Inside Sales" not in (config_data.get("project_model") or ""):
        return
    if "Pessimista" not in scenario_sheet_order or "Realista" not in scenario_sheet_order:
        return

    ws = workbook.add_worksheet("Engenharia Reversa")
    ws.set_tab_color("#6B21A8")
    ws.hide_gridlines(2)

    label = formats["label"]
    header = formats["header"]
    section = formats["section"]
    formula_currency = formats["formula_currency"]
    formula_percent = formats["formula_percent"]
    formula_int = formats.get("formula_int", formats["formula_number"])

    formula_roi = workbook.add_format(
        {
            "font_name": "Arial",
            "bg_color": "#D9EAD3",
            "font_color": "#1F2933",
            "border": 1,
            "border_color": "#A9D18E",
            "num_format": "0.00",
        }
    )
    status_fmt = workbook.add_format(
        {
            "font_name": "Arial",
            "text_wrap": True,
            "valign": "vcenter",
            "bg_color": "#FFFFFF",
            "border": 1,
            "border_color": "#D9E2EC",
        }
    )
    narrative_fmt = workbook.add_format(
        {
            "font_name": "Arial",
            "font_color": "#1F2933",
            "text_wrap": True,
            "valign": "top",
            "bg_color": "#FFFFFF",
        }
    )
    last_col_name = LAST_COL_FULL
    ws.set_column("A:A", 28)
    ws.set_column("B:C", 15)
    ws.set_column("D:D", 18)
    ws.set_column("E:E", 14)
    ws.set_column("F:F", 22)
    ws.set_column(f"G:{_col_name(LAST_DATA_COL)}", 12, None, {"hidden": True})

    prem_val = prem_value_col_name()
    prem_margin = f"'Premissas'!${prem_val}$7"
    pessimista = scenario_sheet_order[0]
    realista = "Realista"
    otimista = scenario_sheet_order[-1]
    refs = _rate_refs(has_lead_quali)
    mcols = _month_cols(has_lead_quali)

    segment_raw = (
        config_data.get("client_segment")
        or config_data.get("segment")
        or (config_data.get("strategy_review") or {}).get("segment")
    )
    segment_key, segment_payload = resolve_segment_benchmark(
        str(segment_raw) if segment_raw else None
    )

    ticket_ref = float(config_data.get("projection_ticket") or config_data.get("ticket_monthly") or 0)
    lucro = ticket_ref * margin if ticket_ref and margin else 1
    plan = realista_financial or []
    avg_cost = sum(r.get("cost_total", 0) for r in plan) / len(plan) if plan else 0
    be_sales = avg_cost / lucro if lucro else 0

    row_specs = _build_row_specs(
        refs, has_lead_quali, extra_stage_label, formula_currency, formula_percent, formula_int, formula_roi
    )
    be_col = _col_name(COL_ENG_BE)
    real_col = _col_name(COL_ENG_REAL)

    sales_row = R_ENGINE_FIRST + _spec_index(row_specs, "sales")
    cost_row = R_ENGINE_FIRST + _spec_index(row_specs, "cost_total")
    roi_row = R_ENGINE_FIRST + _spec_index(row_specs, "roi")
    lucro_row = R_ENGINE_FIRST + _spec_index(row_specs, "profit_per_sale")
    last_m_row = R_ENGINE_FIRST + min(len(month_headers), len(row_specs)) - 1
    media_avg_expr = _be_monthly_avg(mcols["investment"], R_ENGINE_FIRST, last_m_row)

    # ── Motor oculto (fórmulas mensais) ────────────────────────────────────
    month_keys = [
        "investment", "cost_total", "ticket", "margin", "profit_per_sale",
        "sales", "sqls", "mqls", "leads", "cac", "cpl", "sql_sale_rate", "lead_sale_rate",
    ]
    if has_lead_quali:
        month_keys.insert(7, "connections")

    for m_idx, spec in enumerate(row_specs):
        excel_row = R_ENGINE_FIRST + m_idx
        r = excel_row - 1
        ws.write(r, COL_V_LABEL, spec["label"], label)
        scen_row = spec["scen_row"]
        sum_fmt = spec["fmt"]
        mcol = mcols[spec["key"]] if spec["key"] in mcols else mcols["investment"]

        if scen_row == "margin":
            for c in (COL_ENG_PESS, COL_ENG_REAL, COL_ENG_OTIM, COL_ENG_BE):
                ws.write_formula(r, c, f"={prem_margin}", sum_fmt, margin)
        elif scen_row == "lucro":
            for c, sh in ((COL_ENG_PESS, pessimista), (COL_ENG_REAL, realista), (COL_ENG_OTIM, otimista)):
                ws.write_formula(r, c, f"='{sh}'!{scen_mediana_col_name}7*{prem_margin}", sum_fmt, lucro)
            ws.write_formula(
                r, COL_ENG_BE,
                f"=IF({be_col}{sales_row}=0,\"\",{be_col}{cost_row}/{be_col}{sales_row})",
                sum_fmt, lucro,
            )
        elif scen_row == 9:
            for c, sh in ((COL_ENG_PESS, pessimista), (COL_ENG_REAL, realista), (COL_ENG_OTIM, otimista)):
                ws.write_formula(r, c, _scenario_avg(sh, 9, scen_proj_first_name, scen_proj_last_name), sum_fmt, 0)
            ws.write_formula(r, COL_ENG_BE, f"={_be_monthly_avg(mcols['cost_total'], R_ENGINE_FIRST, last_m_row)}", sum_fmt, avg_cost)
        elif scen_row == 10:
            roi_f = (
                f"=IFERROR(AVERAGE('{realista}'!{scen_proj_first_name}10:{scen_proj_last_name}10)/"
                f"AVERAGE('{realista}'!{scen_proj_first_name}5:{scen_proj_last_name}5),\"\")"
            )
            ws.write_formula(r, COL_ENG_PESS, roi_f.replace(realista, pessimista), sum_fmt, 0)
            ws.write_formula(r, COL_ENG_REAL, roi_f, sum_fmt, 0)
            ws.write_formula(r, COL_ENG_OTIM, roi_f.replace(realista, otimista), sum_fmt, 0)
            ws.write_formula(r, COL_ENG_BE, f"={_breakeven_roi_avg_formula(mcols, R_ENGINE_FIRST, last_m_row)}", sum_fmt, 0)
        else:
            for c, sh in ((COL_ENG_PESS, pessimista), (COL_ENG_REAL, realista), (COL_ENG_OTIM, otimista)):
                ws.write_formula(r, c, _scenario_avg(sh, int(scen_row), scen_proj_first_name, scen_proj_last_name), sum_fmt, 0)
            ws.write_formula(r, COL_ENG_BE, f"={_be_monthly_avg(mcol, R_ENGINE_FIRST, last_m_row)}", sum_fmt, 0)

        if m_idx < len(month_headers):
            scen_col = _scen_col_for_month(scen_proj_first_name, m_idx)
            mf = _month_detail_formulas(scen_col, scen_mediana_col_name, prem_margin, has_lead_quali)
            for key in month_keys:
                col = mcols[key]
                val = mf[key]
                if key == "margin":
                    ws.write_formula(r, col, f"={prem_margin}", formula_percent, margin)
                elif key in ("sales", "sqls", "mqls", "leads", "connections"):
                    ws.write_formula(r, col, f"={val}", formula_int, 0)
                elif "rate" in key:
                    ws.write_formula(r, col, f"={val}", formula_percent, 0)
                else:
                    ws.write_formula(r, col, f"={val}", formula_currency, 0)
            ws.write_formula(r, mcols["roi"], f"={_breakeven_month_roi_formula(excel_row, mcols)}", formula_roi, 0)
        ws.set_row(r, None, None, {"hidden": True})

    funnel = _build_funnel_budget_formulas(
        refs=refs,
        realista=realista,
        med=scen_mediana_col_name,
        fp=scen_proj_first_name,
        lp=scen_proj_last_name,
        be_col=be_col,
        sales_row=sales_row,
        media_avg_expr=media_avg_expr,
        segment_payload=segment_payload,
        has_lead_quali=has_lead_quali,
    )

    # ── Título ─────────────────────────────────────────────────────────────
    ws.merge_range(f"A{R_TITLE}:{last_col_name}{R_TITLE}", "Engenharia Reversa — o que falta para ROI = 0", section)
    ws.merge_range(f"A{R_NARR}:{last_col_name}{R_NARR}", build_narrative_summary(segment_label=segment_payload.get("label", segment_key)), narrative_fmt)
    ws.set_row(R_NARR - 1, 54)

    # ── 1. Resumo ──────────────────────────────────────────────────────────
    _write_visible_section(ws, header, section, LAST_COL_SIMPLE, sec_row=R_SUM_SEC, hdr_row=R_SUM_HDR, title="1. Resumo")
    summary_rows = [
        ("Custo total / mês", f"={real_col}{cost_row}", f"={be_col}{cost_row}", formula_currency),
        ("Vendas / mês", f"={real_col}{sales_row}", f"={be_col}{sales_row}", formula_int),
        ("ROI futuro", f"={real_col}{roi_row}", f"={be_col}{roi_row}", formula_roi),
        ("Lucro por venda", f"={real_col}{lucro_row}", f"={be_col}{lucro_row}", formula_currency),
    ]
    for i, (title, cur, need, fmt) in enumerate(summary_rows):
        r = R_SUM_FIRST + i - 1
        ws.write(r, COL_V_LABEL, title, label)
        ws.write_formula(r, COL_V_HOJE, cur, fmt, 0)
        ws.write_formula(r, COL_V_NEED, need, fmt, 0)
        ws.write_formula(r, COL_V_GAP, _gap_formula(r + 1), fmt, 0)

    r_ver = R_SUM_FIRST + len(summary_rows) - 1
    ws.write(r_ver, COL_V_LABEL, "Conclusão", label)
    ws.merge_range(f"B{r_ver + 1}:D{r_ver + 1}", f"={funnel['verdict']}", status_fmt)

    # ── 2. Volumes do funil (fundo → topo) ─────────────────────────────────
    _write_visible_section(
        ws, header, section, LAST_COL_SIMPLE,
        sec_row=R_VOL_SEC, hdr_row=R_VOL_HDR,
        title="2. Volumes do funil — quanto precisa entregar (ROI = 0)",
        label_hdr="Etapa",
    )
    vol_rows: list[tuple[str, str, str]] = [
        ("Vendas / mês", funnel["vol_today"]["sales"], funnel["sales"]),
        ("SQLs / mês", funnel["vol_today"]["sqls"], funnel["sqls"]),
        ("MQLs / mês", funnel["vol_today"]["mqls"], funnel["mqls"]),
    ]
    if has_lead_quali:
        vol_rows.append(
            (f"{extra_stage_label} / mês", funnel["vol_today"]["connections"], funnel["connections"])
        )
    vol_rows.extend(
        [
            ("Leads / mês", funnel["vol_today"]["leads"], funnel["leads"]),
            ("Cliques / mês", funnel["vol_today"]["clicks"], funnel["clicks"]),
            ("Impressões / mês (funil)", funnel["vol_today"]["impressions"], funnel["impressions"]),
        ]
    )
    for i, (title, cur, need) in enumerate(vol_rows):
        r = R_VOL_FIRST + i - 1
        ws.write(r, COL_V_LABEL, title, label)
        ws.write_formula(r, COL_V_HOJE, f"={cur}", formula_int, 0)
        ws.write_formula(r, COL_V_NEED, f"={need}", formula_int, 0)
        ws.write_formula(r, COL_V_GAP, _gap_formula(r + 1), formula_int, 0)

    # ── 3. Taxas e alavancas ───────────────────────────────────────────────
    _write_rate_section_headers(
        ws, header, section, LAST_COL_FULL,
        sec_row=R_RATE_SEC, hdr_row=R_RATE_HDR,
        title="3. Taxas e alavancas — o que precisa melhorar (fundo → topo)",
    )

    lever_rows = _build_lever_rows(
        refs=refs,
        realista=realista,
        med=scen_mediana_col_name,
        fp=scen_proj_first_name,
        lp=scen_proj_last_name,
        be_col=be_col,
        real_col=real_col,
        sales_row=sales_row,
        cost_row=cost_row,
        prem_margin=prem_margin,
        segment_payload=segment_payload,
        has_lead_quali=has_lead_quali,
        extra_stage_label=extra_stage_label,
        formula_percent=formula_percent,
        formula_currency=formula_currency,
    )
    for i, (name, cur_f, need_f, meta_f, viab_f, fmt) in enumerate(lever_rows):
        r = R_RATE_FIRST + i - 1
        ws.write(r, COL_V_LABEL, name, label)
        ws.write_formula(r, COL_V_HOJE, cur_f, fmt, 0)
        ws.write_formula(r, COL_V_NEED, need_f, fmt, 0)
        ws.write_formula(r, COL_V_GAP, meta_f, fmt, 0)
        ws.write_formula(r, COL_V_RATE_GAP, _rate_gap_formula(r + 1), fmt, 0)
        ws.write_formula(r, COL_V_STATUS, viab_f, status_fmt, "")

    # ── 4. Orçamento de mídia ──────────────────────────────────────────────
    _write_visible_section(
        ws, header, section, LAST_COL_SIMPLE,
        sec_row=R_BUD_SEC, hdr_row=R_BUD_HDR,
        title="4. Orçamento de mídia (impressões entregáveis vs necessárias)",
        label_hdr="Item",
        need_hdr="Precisa (funil)",
        status_hdr="Gap / veredito",
    )
    bud_rows = [
        ("Mídia / mês", f"={funnel['media']}", "", formula_currency),
        ("CPS mediano (Realista)", f"={funnel['cps']}", "", formula_currency),
        ("Impressões entregáveis (mídia ÷ CPS)", f"={funnel['imp_cur']}", f"={funnel['imp_need']}", formula_int),
    ]
    for i, (title, cur, need, fmt) in enumerate(bud_rows):
        r = R_BUD_FIRST + i - 1
        ws.write(r, COL_V_LABEL, title, label)
        ws.write_formula(r, COL_V_HOJE, cur, fmt, 0)
        if need:
            ws.write_formula(r, COL_V_NEED, need, fmt, 0)
            if i == len(bud_rows) - 1:
                ws.write_formula(r, COL_V_GAP, _gap_formula(r + 1), fmt, 0)
            else:
                ws.write(r, COL_V_GAP, "—", status_fmt)
        else:
            ws.write(r, COL_V_GAP, "Base do teto de impressões", status_fmt)

    note = (
        "Volumes e taxas «Necessária» partem das vendas de breakeven (motor oculto, linha 48+). "
        "Taxa de conversão não pode passar de 100% — se o To be exige mais, aparece «Inviável (>100%)».\n"
        "Meta viável = MIN(necessária, 100%, benchmark). Ticket: teto +10% vs hoje.\n"
        "Impressões entregáveis = mídia ÷ CPS (orçamento finito). Benchmarks: FPS · HubSpot · WordStream · RD Station."
    )
    ws.merge_range(f"A{R_NOTE}:{last_col_name}{R_NOTE + 1}", note, narrative_fmt)
    ws.set_row(R_NOTE - 1, 40)
