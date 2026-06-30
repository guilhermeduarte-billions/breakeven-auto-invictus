#!/usr/bin/env python3
"""Lê uma linha da Strategy Review pelo nome do projeto."""
from __future__ import annotations

import argparse
import json
import unicodedata
from io import BytesIO
from pathlib import Path

import openpyxl
from googleapiclient.discovery import build

from google_credentials import load_credentials
from strategy_review_config import SHEET_ID, SHEET_TAB


def norm(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value or ""))
    text = "".join(c for c in text if not unicodedata.combining(c))
    return " ".join(text.strip().lower().split())


def cell_payload(cell) -> dict:
    return {
        "coordinate": cell.coordinate,
        "value": cell.value,
        "hyperlink": cell.hyperlink.target if cell.hyperlink else None,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Lê colunas da Strategy Review para um projeto.")
    parser.add_argument("project")
    args = parser.parse_args()

    drive = build("drive", "v3", credentials=load_credentials())
    xlsx = drive.files().export(
        fileId=SHEET_ID,
        mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ).execute()
    wb = openpyxl.load_workbook(BytesIO(xlsx), read_only=False, data_only=False)
    ws = wb[SHEET_TAB] if SHEET_TAB in wb.sheetnames else wb.active

    needle = norm(args.project)
    for row in range(2, ws.max_row + 1):
        project_cell = ws[f"B{row}"]
        if needle in norm(project_cell.value) or norm(project_cell.value) in needle:
            # Layout Strategy Review (conferido 2026-06-24):
            # B=Projeto · H=LT · I=Fee · J=Mídia · K=Margem · L=MRR ·
            # M=Break-even antigo · N=GrowthPack · O=Retrospectiva · P=Sazonal.
            payload = {
                "row": row,
                "project": cell_payload(project_cell),
                "lt_h": cell_payload(ws[f"H{row}"]),
                "fee_i": cell_payload(ws[f"I{row}"]),
                "media_j": cell_payload(ws[f"J{row}"]),
                "margin_k": cell_payload(ws[f"K{row}"]),
                "mrr_l": cell_payload(ws[f"L{row}"]),
                "tm_recurrence_l": cell_payload(ws[f"L{row}"]),
                "old_breakeven_m": cell_payload(ws[f"M{row}"]),
                "growthpack_n": cell_payload(ws[f"N{row}"]),
                "retrospectiva_o": cell_payload(ws[f"O{row}"]),
                "seasonal_context_p": cell_payload(ws[f"P{row}"]),
            }
            print(json.dumps(payload, ensure_ascii=False, indent=2))
            return

    raise SystemExit(f"Projeto não encontrado: {args.project}")


if __name__ == "__main__":
    main()
