"""Recria o gráfico do Resumo via Sheets API — conversão XLSX→Sheets quebra charts do xlsxwriter."""
from __future__ import annotations

from googleapiclient.discovery import build

from google_credentials import load_credentials

RESUMO_SHEET_TITLE = "Resumo Executivo"
PREMISSAS_SHEET_TITLE = "Premissas"
BREAKEVEN_SHEET_TITLE = "Breakeven 7M"
# Índices 0-based (Sheets API) — espelham linhas Excel do gerador.
PREM_MONTH_HEADER_ROW = 12  # Excel 13 — cabeçalhos Jul/26… na curva Premissas col G+
PREM_VALUE_COL = 6  # G
BE_RESULT_ACC_ROW = 27  # Excel 28 — resultado líquido acumulado
BE_PROJ_START_COL = 4  # E
CHART_ANCHOR_ROW = 21  # B22
CHART_ANCHOR_COL = 1
# Paridade xlsxwriter: insert_chart(..., x_scale=1.15, y_scale=1.2) sobre base 480×288 px.
# Largura cabe em B:G; H:J ficam livres para Leitura estratégica + Status.
CHART_WIDTH_PX = 552
CHART_HEIGHT_PX = 346
TEAL = {"red": 0, "green": 168 / 255, "blue": 150 / 255}
# Limpa lixo das tentativas anteriores (linhas 40–41 do Resumo).
RESUMO_CLEAR_ROW_START = 39
RESUMO_CLEAR_ROW_END = 41
RESUMO_CLEAR_COL_END = 60


def _source_range(sheet_id: int, row: int, col_start: int, col_end: int) -> dict:
    return {
        "sheetId": sheet_id,
        "startRowIndex": row,
        "endRowIndex": row + 1,
        "startColumnIndex": col_start,
        "endColumnIndex": col_end,
    }


def _sheet_ids(meta: dict) -> dict[str, int]:
    out: dict[str, int] = {}
    for sheet in meta.get("sheets", []):
        title = sheet.get("properties", {}).get("title")
        if title:
            out[title] = sheet["properties"]["sheetId"]
    return out


def repair_resumo_chart(spreadsheet_id: str, projection_months: int) -> None:
    sheets = build("sheets", "v4", credentials=load_credentials())
    meta = (
        sheets.spreadsheets()
        .get(spreadsheetId=spreadsheet_id, fields="sheets(properties,charts)")
        .execute()
    )
    ids = _sheet_ids(meta)
    for required in (RESUMO_SHEET_TITLE, PREMISSAS_SHEET_TITLE, BREAKEVEN_SHEET_TITLE):
        if required not in ids:
            raise ValueError(f"Aba {required!r} não encontrada em {spreadsheet_id}")

    resumo_sheet_id = ids[RESUMO_SHEET_TITLE]
    prem_sheet_id = ids[PREMISSAS_SHEET_TITLE]
    be_sheet_id = ids[BREAKEVEN_SHEET_TITLE]

    delete_requests: list[dict] = []
    for sheet in meta.get("sheets", []):
        if sheet.get("properties", {}).get("title") != RESUMO_SHEET_TITLE:
            continue
        for chart in sheet.get("charts", []):
            delete_requests.append(
                {"deleteEmbeddedObject": {"objectId": chart["chartId"]}}
            )
        break

    col_end = PREM_VALUE_COL + projection_months
    be_col_end = BE_PROJ_START_COL + projection_months

    clear_rows = {
        "updateCells": {
            "range": {
                "sheetId": resumo_sheet_id,
                "startRowIndex": RESUMO_CLEAR_ROW_START,
                "endRowIndex": RESUMO_CLEAR_ROW_END,
                "startColumnIndex": 1,
                "endColumnIndex": RESUMO_CLEAR_COL_END,
            },
            "fields": "userEnteredValue",
        }
    }

    add_chart = {
        "addChart": {
            "chart": {
                "spec": {
                    "title": "Recuperação do déficit acumulado",
                    "basicChart": {
                        "chartType": "LINE",
                        "legendPosition": "NO_LEGEND",
                        "axis": [
                            {"position": "BOTTOM_AXIS", "title": "Mês"},
                            {
                                "position": "LEFT_AXIS",
                                "title": "Resultado acumulado",
                            },
                        ],
                        "domains": [
                            {
                                "domain": {
                                    "sourceRange": {
                                        "sources": [
                                            _source_range(
                                                prem_sheet_id,
                                                PREM_MONTH_HEADER_ROW,
                                                PREM_VALUE_COL,
                                                col_end,
                                            )
                                        ]
                                    }
                                }
                            }
                        ],
                        "series": [
                            {
                                "series": {
                                    "sourceRange": {
                                        "sources": [
                                            _source_range(
                                                be_sheet_id,
                                                BE_RESULT_ACC_ROW,
                                                BE_PROJ_START_COL,
                                                be_col_end,
                                            )
                                        ]
                                    }
                                },
                                "targetAxis": "LEFT_AXIS",
                                "color": TEAL,
                                "lineStyle": {"width": 3, "type": "SOLID"},
                                "pointStyle": {"size": 6, "shape": "CIRCLE"},
                            }
                        ],
                        "headerCount": 0,
                    },
                },
                "position": {
                    "overlayPosition": {
                        "anchorCell": {
                            "sheetId": resumo_sheet_id,
                            "rowIndex": CHART_ANCHOR_ROW,
                            "columnIndex": CHART_ANCHOR_COL,
                        },
                        "widthPixels": CHART_WIDTH_PX,
                        "heightPixels": CHART_HEIGHT_PX,
                    }
                },
            }
        }
    }

    sheets.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": delete_requests + [clear_rows, add_chart]},
    ).execute()
