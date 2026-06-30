#!/usr/bin/env python3
"""Sobe um XLSX para o Google Drive convertendo em Google Sheets."""
from __future__ import annotations

import argparse
import json
from pathlib import Path

from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload

from breakeven_naming import breakeven_name_from_config
from google_credentials import load_credentials
from repair_resumo_chart import repair_resumo_chart

GOOGLE_SHEET_MIME = "application/vnd.google-apps.spreadsheet"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def main() -> None:
    parser = argparse.ArgumentParser(description="Upload XLSX convertido para Google Sheets.")
    parser.add_argument("xlsx", type=Path)
    parser.add_argument("--name", help="Título no Drive; omita se usar --config")
    parser.add_argument(
        "--config",
        type=Path,
        help="Config JSON — deriva o nome padrão [Colli & CO] - [Cliente] - Breakeven … - AI Auto",
    )
    parser.add_argument("--share-anyone", action="store_true")
    parser.add_argument(
        "--replace-id",
        help="ID de planilha existente no Drive — substitui o conteúdo (mesmo link)",
    )
    parser.add_argument(
        "--skip-chart-repair",
        action="store_true",
        help="Não recria o gráfico do Resumo via Sheets API após upload",
    )
    args = parser.parse_args()

    config = None
    if args.config:
        config = json.loads(args.config.read_text(encoding="utf-8"))
    if args.name:
        sheet_name = args.name
    elif config:
        sheet_name = breakeven_name_from_config(config)
    else:
        parser.error("Informe --name ou --config para definir o título da planilha.")

    drive = build("drive", "v3", credentials=load_credentials())
    media = MediaFileUpload(str(args.xlsx), mimetype=XLSX_MIME, resumable=False)
    if args.replace_id:
        updated = drive.files().update(
            fileId=args.replace_id,
            media_body=media,
            body={"name": sheet_name},
            fields="id,name,webViewLink",
        ).execute()
        created = updated
    else:
        created = drive.files().create(
            body={"name": sheet_name, "mimeType": GOOGLE_SHEET_MIME},
            media_body=media,
            fields="id,name,webViewLink",
        ).execute()

    if args.share_anyone:
        drive.permissions().create(
            fileId=created["id"],
            body={"type": "anyone", "role": "reader"},
            fields="id",
        ).execute()

    if not args.skip_chart_repair and config:
        months = int(config.get("projection_month_count") or 0)
        if months > 0:
            repair_resumo_chart(created["id"], months)

    print(json.dumps(created, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
