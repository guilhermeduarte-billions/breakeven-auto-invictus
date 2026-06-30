#!/usr/bin/env python3
"""Breakeven Inside Sales — lote Nayara Ventura (HS≤21, ref 2026-06-30)."""
from __future__ import annotations

import json
import re
import subprocess
import sys
from io import BytesIO
from pathlib import Path
from typing import Any

import openpyxl
from googleapiclient.discovery import build

PROJECT = Path(__file__).resolve().parents[2]
INTEGRATIONS = Path(__file__).resolve().parent
sys.path.insert(0, str(INTEGRATIONS))

from build_growthpack_inside_sales_config import (  # noqa: E402
    GP_PROFILES,
    read_funnel_months,
    read_investment_months,
    resolve_growthpack_sheet_name,
)
from growthpack_sheets_reader import (  # noqa: E402
    extract_spreadsheet_id,
    find_acompanhamento_mensal_sheet,
    load_google_credentials,
    open_growthpack_worksheet,
)
from google_credentials import load_credentials  # noqa: E402
from strategy_review_config import SHEET_ID, SHEET_TAB  # noqa: E402
from strategy_review_fields import apply_sr_fields_to_manifest, parse_lt_months  # noqa: E402

REF = "2026-06-30"
GENERATE = PROJECT / "vendor/autobreakeven/breakeven-projetos/scripts/generate_breakeven.py"
VALIDATE = PROJECT / "vendor/autobreakeven/breakeven-projetos/scripts/validate_config.py"
BUILD = INTEGRATIONS / "build_growthpack_inside_sales_config.py"
UPLOAD = INTEGRATIONS / "upload_xlsx_to_google_sheet.py"

BATCH = [
    {
        "sr_row": 6,
        "ticker": "stud",
        "label": "Studio Henrique Hoffman",
        "gp_id": "1FgtbLRtcRlgIAASDUWwM3f7mfCIZfxGzMfFs6ufc2qQ",
        "folder": "projects/sr06-stud-studio-henrique-hoffman",
        "profile": "gp50_conn",
        "replace_id": "1zJqTqFxSQ9hfuM7e2qF9S_U1uLPm5rI_1WhC91zWcxA",
    },
    {
        "sr_row": 13,
        "ticker": "giga",
        "label": "Gigaclima",
        "gp_id": "1sqtITY3exIqNweSEXQxR_rrJY8C-yGX-Gku4LczTokQ",
        "folder": "projects/sr13-giga-gigaclima",
        "profile": "gp50",
        "replace_id": "1n5FBWLOFHDbsVba7RppYjCLNEVwcAVukTZXGhAt6PIc",
    },
    {
        "sr_row": 14,
        "ticker": "gtxq",
        "label": "Getex Química",
        "gp_id": "1sxd562Cj2bCKiE-dCPmBjbLK7zp1SN_OOYvVbnCOfDk",
        "folder": "projects/sr14-gtxq-getex-quimica",
        "profile": "getex",
        "replace_id": "1nlJaM6NWqx8tdHBj45kq2a2PCA6R-KXYQVtYoUNdVXg",
    },
    {
        "sr_row": 15,
        "ticker": "nuve",
        "label": "Nuveto",
        "gp_id": "12Z9WNmOkHHulA5QgKRiSLP2njOYMTqulXNUGgXq3CD8",
        "folder": "projects/sr15-nuve-nuveto",
        "profile": "gp_acomp",
        "replace_id": "1GEjIskP--7SZgWuUfAW4jcepPC6LdBFO-Kn4eFF_WzA",
    },
    {
        "sr_row": 20,
        "ticker": "ayac",
        "label": "Aya Cleaning",
        "gp_id": "18pRCET-y0Fsa842qg2c2-NjFx9y0NnDdZD9scFjm_bw",
        "folder": "projects/sr20-ayac-aya-cleaning",
        "profile": "gp_acomp",
        "replace_id": "1UvPD8PlEuU5c5QNJiGJmQwNrvggxvNs3t7_wUUH18Fs",
    },
    {
        "sr_row": 26,
        "ticker": "dest1",
        "label": "Destra",
        "gp_id": "1ou9JXRWFAUHisOgDmI6rE_2k6YUKaPu5YI3tpoGgV7A",
        "folder": "projects/sr26-dest1-destra",
        "profile": "destra",
        "replace_id": "1SsMPLUA5dmZ2T1XgHcrFDMbZZb8caDJJ2hmLpG4rByM",
    },
    {
        "sr_row": 28,
        "ticker": "rpre",
        "label": "RPS Revestimentos",
        "gp_id": "1-zUeKC7reIrvoRZE6VAYx9uZtufhAZ0MugRm0dDZTPQ",
        "folder": "projects/sr28-rpre-rps-revestimentos",
        "profile": "gp50_conn",
        "replace_id": "1xoul3-drYznuvXOBQCF5Mrnf5JeB-TwUJ_aktWfVYVw",
    },
    {
        "sr_row": 31,
        "ticker": "mtcl",
        "label": "Couselo",
        "gp_id": "1BHDF3ful68PONS_heQlwPlUKDW8q8uITw7Q34joiKC8",
        "folder": "projects/sr31-mtcl-couselo",
        "profile": "gp50_conn",
        "replace_id": "1FmZieGY3vwgk0rrW7iOe5Yv0cjwAMqObiIokalVSr2w",
    },
    {
        "sr_row": 32,
        "ticker": "eeaa",
        "label": "Emaster Elevadores",
        "gp_id": "14N3AllH3nW4o_N70e9a9yRYz_1SAs6roXfZGb7rO8no",
        "folder": "projects/sr32-eeaa-emaster-elevadores",
        "profile": "eeaa",
        "replace_id": "1tn-8gx2P5VsIy8-ny-rHUSXmze8Gv_Czn0CMjNNY8io",
    },
]


def format_margin(v: float | None) -> float | None:
    if v is None:
        return None
    if 0 < v <= 1:
        return round(v * 100, 2)
    return round(v, 2)


def parse_num(raw: object) -> float | None:
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    text = str(raw).strip()
    if not text or text in {"-", "—"}:
        return None
    text = text.replace("R$", "").replace(".", "").replace(",", ".").strip()
    text = re.sub(r"[^\d.\-]", "", text)
    try:
        return float(text)
    except ValueError:
        return None


def read_sr_full_row(row: int) -> dict[str, Any]:
    drive = build("drive", "v3", credentials=load_credentials())
    xlsx = drive.files().export(
        fileId=SHEET_ID,
        mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ).execute()
    wb = openpyxl.load_workbook(BytesIO(xlsx), read_only=True, data_only=True)
    ws = wb[SHEET_TAB] if SHEET_TAB in wb.sheetnames else wb.active
    payload = {
        "row": row,
        "name": ws.cell(row, 2).value,
        "fee": parse_num(ws.cell(row, 9).value),
        "media_planned": parse_num(ws.cell(row, 10).value),
        "margin_pct": format_margin(parse_num(ws.cell(row, 11).value)),
        "lt_months": parse_lt_months(ws.cell(row, 8).value),
        "seasonal_context": str(ws.cell(row, 16).value or "").strip(),
    }
    wb.close()
    return payload


def write_sr_breakeven_link(row: int, url: str) -> None:
    sheets = build("sheets", "v4", credentials=load_credentials())
    sheets.spreadsheets().values().update(
        spreadsheetId=SHEET_ID,
        range=f"'{SHEET_TAB}'!Q{row}",
        valueInputOption="USER_ENTERED",
        body={"values": [[url]]},
    ).execute()


def ensure_project_folder(item: dict, sr: dict[str, Any]) -> Path:
    project_dir = PROJECT / item["folder"]
    source_dir = project_dir / "source"
    spreadsheet_dir = project_dir / "spreadsheet"
    source_dir.mkdir(parents=True, exist_ok=True)
    spreadsheet_dir.mkdir(parents=True, exist_ok=True)

    manifest: dict[str, Any] = {
        "order": item["sr_row"],
        "name": sr["name"] or item["label"],
        "fee": sr["fee"],
        "media_planned": sr["media_planned"],
        "margin_pct": sr["margin_pct"],
        "growthpack_updated_link": (
            f"https://docs.google.com/spreadsheets/d/{item['gp_id']}/edit"
        ),
        "ticker": item["ticker"],
        "sr_row": item["sr_row"],
    }
    if sr.get("lt_months"):
        manifest["lt_months"] = sr["lt_months"]
    apply_sr_fields_to_manifest(manifest, item["sr_row"])
    (source_dir / "manifest-entry.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    if sr.get("seasonal_context"):
        (source_dir / "seasonal-context.txt").write_text(
            sr["seasonal_context"] + "\n",
            encoding="utf-8",
        )
    return project_dir


def resolve_profile_sheet(project_dir: Path, profile_name: str) -> dict[str, Any]:
    profile = dict(GP_PROFILES[profile_name])
    manifest_path = project_dir / "source" / "manifest-entry.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    spreadsheet_id = extract_spreadsheet_id(manifest.get("growthpack_updated_link"))
    if spreadsheet_id and profile.get("sheet") in {None, "auto", "6.0 Acompanhamento Mensal"}:
        creds = load_google_credentials()
        profile["sheet"] = find_acompanhamento_mensal_sheet(creds, spreadsheet_id)
    return profile


def detect_profile(project_dir: Path) -> tuple[str, int, int]:
    best: tuple[str, int, int] | None = None
    errors: list[str] = []
    for name in GP_PROFILES:
        try:
            profile = resolve_profile_sheet(project_dir, name)
            sheet_name = profile["sheet"]
            ws, _ = open_growthpack_worksheet(project_dir, sheet_name, source="online")
            funnel = read_funnel_months(ws, profile)
            invest = read_investment_months(ws, profile)
            if funnel and invest:
                score = len(funnel) * 100 + len(invest)
                if best is None or score > best[1]:
                    best = (name, score, len(funnel))
        except Exception as exc:
            errors.append(f"{name}: {exc}")
    if not best:
        raise RuntimeError("Nenhum perfil GP funcionou.\n" + "\n".join(errors[:8]))
    return best[0], best[1], best[2]


def run(cmd: list[str]) -> subprocess.CompletedProcess[str]:
    print("$", " ".join(cmd))
    return subprocess.run(cmd, check=True, cwd=PROJECT, capture_output=True, text=True)


def process_one(item: dict) -> dict[str, Any]:
    sr = read_sr_full_row(item["sr_row"])
    project_dir = ensure_project_folder(item, sr)
    print(f"\n{'=' * 60}\nSR {item['sr_row']} · {item['ticker']} · {item['label']}\n{'=' * 60}")

    if not sr.get("fee") or sr.get("margin_pct") is None:
        raise RuntimeError(
            f"SR incompleta (fee/margem): fee={sr.get('fee')} margin={sr.get('margin_pct')}"
        )
    if not sr.get("media_planned"):
        # Mídia R$0 na SR — usa último investimento do GP após detect_profile
        pass

    if item.get("profile"):
        profile = item["profile"]
        months = 0
        print(f"Perfil fixo: {profile}")
    else:
        profile, score, months = detect_profile(project_dir)
        print(f"Perfil detectado: {profile} (score={score}, meses funil={months})")

    if not sr.get("media_planned"):
        manifest_path = project_dir / "source" / "manifest-entry.json"
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        profile_cfg = resolve_profile_sheet(project_dir, profile)
        sheet_name = profile_cfg["sheet"]
        if sheet_name == "auto":
            sheet_name = resolve_growthpack_sheet_name(project_dir, profile_cfg)
        ws, _ = open_growthpack_worksheet(project_dir, sheet_name, source="online")
        invest = read_investment_months(ws, profile_cfg)
        if invest:
            last_media = invest[-1].get("media") or invest[-1].get("investment")
            if last_media and float(last_media) > 0:
                sr["media_planned"] = float(last_media)
                manifest["media_planned"] = sr["media_planned"]
                manifest["media_source"] = "GP último mês (SR col J = R$0)"
                manifest_path.write_text(
                    json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
                    encoding="utf-8",
                )
                print(f"Mídia inferida do GP: R$ {sr['media_planned']:,.2f}")
        if not sr.get("media_planned"):
            raise RuntimeError("Mídia ausente na SR e no GP")

    build_cmd = [
        sys.executable,
        str(BUILD),
        "--project-folder",
        str(project_dir.relative_to(PROJECT)),
        "--profile",
        profile,
        "--reference-date",
        REF,
        "--gp-source",
        "online",
    ]
    seasonal_file = project_dir / "source" / "seasonal-context.txt"
    if seasonal_file.exists() and seasonal_file.read_text(encoding="utf-8").strip():
        build_cmd.extend(["--seasonal-context-file", str(seasonal_file)])
    run(build_cmd)

    config_path = project_dir / "config.json"
    xlsx = project_dir / "spreadsheet" / "breakeven.xlsx"
    run(
        [
            sys.executable,
            str(GENERATE),
            "--config",
            str(config_path),
            "--output",
            str(xlsx),
            "--reference-date",
            REF,
        ]
    )

    upload_cmd = [
        sys.executable,
        str(UPLOAD),
        str(xlsx),
        "--config",
        str(config_path),
        "--share-anyone",
    ]
    if item.get("replace_id"):
        upload_cmd.extend(["--replace-id", item["replace_id"]])
    upload = run(upload_cmd)
    payload = json.loads(upload.stdout.strip())
    url = payload.get("webViewLink", "")
    print("Upload:", url)

    write_sr_breakeven_link(item["sr_row"], url)
    print(f"SR col Q{item['sr_row']} atualizada")

    status_path = project_dir / "status.md"
    status_path.write_text(
        "\n".join(
            [
                f"# {item['label']} — Breakeven Inside Sales",
                "",
                f"**Gerado:** {REF}",
                f"**SR row:** {item['sr_row']} · ticker `{item['ticker']}`",
                f"**Perfil GP:** `{profile}`",
                f"**Planilha:** {url}",
                "",
                "## Insumos (Strategy Review)",
                "",
                f"| Campo | Valor |",
                f"|-------|-------|",
                f"| Fee | R$ {sr['fee']:,.2f} |" if sr.get("fee") else "",
                f"| Mídia Flow | R$ {sr['media_planned']:,.2f} |" if sr.get("media_planned") else "",
                f"| Margem | {sr['margin_pct']}% |" if sr.get("margin_pct") else "",
                f"| LT | {sr.get('lt_months') or '—'} meses |",
                f"| MRR | — (via manifest) |",
                "",
            ]
        )
        + "\n",
        encoding="utf-8",
    )

    return {
        **item,
        "profile": profile,
        "funnel_months": months,
        "breakeven_url": url,
        "status": "ok",
    }


def main() -> None:
    import argparse

    parser = argparse.ArgumentParser()
    parser.add_argument("--rows", default="", help="SR rows comma-separated")
    parser.add_argument("--tickers", default="", help="tickers comma-separated")
    args = parser.parse_args()
    selected_rows = {int(x.strip()) for x in args.rows.split(",") if x.strip()} if args.rows else None
    selected_tickers = {x.strip().lower() for x in args.tickers.split(",") if x.strip()} if args.tickers else None

    results: list[dict[str, Any]] = []
    for item in BATCH:
        if selected_rows and item["sr_row"] not in selected_rows:
            continue
        if selected_tickers and item["ticker"] not in selected_tickers:
            continue
        try:
            results.append(process_one(item))
        except Exception as exc:
            print(f"ERRO SR {item['sr_row']} ({item['ticker']}): {exc}")
            results.append({**item, "status": "error", "error": str(exc)})

    out = PROJECT / "_context" / "batch_nayara_2026-06-30.json"
    out.write_text(json.dumps(results, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("\nDone. Results:", out)
    ok = sum(1 for r in results if r.get("status") == "ok")
    print(f"OK: {ok}/{len(results)}")


if __name__ == "__main__":
    main()
