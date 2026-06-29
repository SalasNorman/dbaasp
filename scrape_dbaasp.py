#!/usr/bin/env python3
"""Scrape DBAASP peptides — set LIMIT to 10 (test) or 145 (full)."""

import json
import os
import time
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.styles import Font

LIMIT = 10
BASE = "https://dbaasp.org"
DELAY = 0.2

OUT = Path(os.path.expanduser("~/Documents/dbaasp"))
OUT.mkdir(parents=True, exist_ok=True)
IMG_DIR = OUT / "images"
IMG_DIR.mkdir(parents=True, exist_ok=True)

CHECKPOINT = OUT / "checkpoint.json"
XLSX_PATH = OUT / "dbaasp_results.xlsx"
HTML_PATH = OUT / "report.html"

HEADERS = [
    "ID", "Sequence",
    "E_coli_25922(\u00b5g/ml)", "S_aureus_25923(\u00b5g/ml)", "RBC (\u00b5g/ml)",
    "Net Charge", "Length", "Secondary Structure",
]

SEARCH_PARAMS = {
    "complexity.value": "Monomer",
    "synthesisType.value": "Ribosomal",
    "nTerminus.value": "without_n_terminus",
    "cTerminus.value": "without_c_terminus",
    "unusualAminoAcid.value": "without_modification",
    "intraChainBond.value": "without_bond",
    "threeDStructure.value": "md_model",
    "targetGroup.value": ["Gram+", "Gram-"],
    "targetSpecies.value": [
        "Escherichia coli ATCC 25922",
        "Staphylococcus aureus ATCC 25923",
    ],
    "hemolyticAndCytotoxicActivitie.value": "on",
    "sequenceLength.value": "1-50",
}


def fetch(url, params=None, retries=3):
    for attempt in range(retries):
        try:
            r = requests.get(url, params=params, timeout=30)
            r.raise_for_status()
            return r
        except requests.RequestException as e:
            if attempt == retries - 1:
                raise
            time.sleep(DELAY * (2 ** attempt))
    return None


def get_search_results():
    all_peptides = []
    offset = 0
    page_size = 200
    while True:
        params = {**SEARCH_PARAMS, "limit": page_size, "offset": offset}
        resp = fetch(f"{BASE}/peptides", params=params)
        data = resp.json()
        items = data.get("data", [])
        all_peptides.extend(items)
        total = data.get("totalCount", 0)
        offset += page_size
        if offset >= total or not items:
            break
    return all_peptides, total


def load_checkpoint():
    if CHECKPOINT.exists():
        return set(json.loads(CHECKPOINT.read_text()).get("done", []))
    return set()


def save_checkpoint(done_ids):
    CHECKPOINT.write_text(json.dumps({"done": sorted(done_ids)}))


def get_mic(activities, species_name):
    for ta in activities:
        sp = ta.get("targetSpecies", {}).get("name", "")
        med = ta.get("medium", {}) or {}
        grp = ta.get("activityMeasureGroup", {}) or {}
        if sp == species_name and med.get("name") == "MHB" and grp.get("name") == "MIC":
            raw = (ta.get("concentration") or "").strip()
            unit = ta.get("unit", {}) or {}
            if unit.get("name") == "\u00b5g/ml":
                return (raw, False)
    for ta in activities:
        sp = ta.get("targetSpecies", {}).get("name", "")
        med = ta.get("medium", {}) or {}
        grp = ta.get("activityMeasureGroup", {}) or {}
        if sp == species_name and med.get("name") == "MHB" and grp.get("name") == "MIC":
            raw = (ta.get("concentration") or "").strip()
            unit = ta.get("unit", {}) or {}
            unit_name = unit.get("name", "")
            if unit_name:
                return (f"{raw} {unit_name}", True)
            if raw:
                return (raw, True)
    return ("", False)


def get_rbc(hem_activities):
    for ha in hem_activities or []:
        cell = ha.get("targetCell", {}).get("name", "")
        lysis = ha.get("activityMeasureForLysisValue", "")
        if cell == "Human erythrocytes" and lysis == "50% Hemolysis":
            raw = (ha.get("concentration") or "").strip()
            unit = ha.get("unit", {}) or {}
            if unit.get("name") == "\u00b5g/ml":
                return (raw, False)
    for ha in hem_activities or []:
        cell = ha.get("targetCell", {}).get("name", "")
        lysis = ha.get("activityMeasureForLysisValue", "")
        if cell == "Human erythrocytes" and lysis == "50% Hemolysis":
            raw = (ha.get("concentration") or "").strip()
            unit = ha.get("unit", {}) or {}
            unit_name = unit.get("name", "")
            if unit_name:
                return (f"{raw} {unit_name}", True)
            if raw:
                return (raw, True)
    return ("", False)


def get_net_charge(detail):
    for prop in detail.get("physicoChemicalProperties", []):
        if prop.get("name") == "Net Charge":
            return prop.get("value", "")
    return ""


def main():
    print(f"Searching peptides (limit={LIMIT})...")
    all_peptides, total = get_search_results()
    total = min(total, LIMIT)
    peptides = all_peptides[:total]
    print(f"Found {len(peptides)} peptides to process")

    done_ids = load_checkpoint()
    if done_ids:
        print(f"Resuming ({len(done_ids)} already done)")

    wb = Workbook()
    ws = wb.active
    ws.title = "Peptides"
    ws.append(HEADERS)
    for i, w in enumerate([10, 40, 18, 18, 14, 10, 10, 14], start=1):
        ws.column_dimensions[chr(64 + i)].width = w

    rows_html = []

    try:
        from tqdm import tqdm
        pbar = tqdm(total=len(peptides), initial=len(done_ids),
                    unit="peptide", desc="Fetching")
    except ImportError:
        pbar = None
        print("Tip: pip install tqdm for a progress bar")

    for idx, p in enumerate(peptides, start=2):
        pid = p["id"]
        seq = p.get("sequence", "") or ""
        length = p.get("sequenceLength", len(seq))

        if pid in done_ids:
            if pbar:
                pbar.update(1)
            continue

        try:
            time.sleep(DELAY)
            det = fetch(f"{BASE}/peptides/{pid}").json()
        except Exception as e:
            print(f"\n[SKIP] Failed detail for {pid}: {e}")
            ws.cell(row=idx, column=1, value=pid)
            ws.cell(row=idx, column=2, value=seq)
            rows_html.append((pid, seq, "", False, "", False, "", False, "", length, ""))
            if pbar:
                pbar.update(1)
            continue

        ecoli_val, ecoli_red = get_mic(
            det.get("targetActivities", []), "Escherichia coli ATCC 25922"
        )
        saureus_val, saureus_red = get_mic(
            det.get("targetActivities", []), "Staphylococcus aureus ATCC 25923"
        )
        rbc_val, rbc_red = get_rbc(
            det.get("hemoliticCytotoxicActivities", [])
        )
        net_charge = get_net_charge(det)

        img_rel = ""
        try:
            time.sleep(DELAY)
            url_resp = fetch(f"{BASE}/peptides/{pid}/mds-models/secondary-structure")
            img_url = url_resp.text.strip().strip('"')
            if img_url:
                time.sleep(DELAY)
                img_resp = fetch(img_url)
                (IMG_DIR / f"{pid}.png").write_bytes(img_resp.content)
                img_rel = f"images/{pid}.png"
        except Exception as e:
            print(f"\n[WARN] Image failed for {pid}: {e}")

        ws.cell(row=idx, column=1, value=pid)
        ws.cell(row=idx, column=2, value=seq)

        for col, val, is_red in [(3, ecoli_val, ecoli_red),
                                  (4, saureus_val, saureus_red),
                                  (5, rbc_val, rbc_red)]:
            cell = ws.cell(row=idx, column=col)
            cell.value = val if val else None
            if is_red:
                cell.font = Font(color="FF0000")

        ws.cell(row=idx, column=6, value=net_charge if net_charge else None)
        ws.cell(row=idx, column=7, value=length)
        ws.cell(row=idx, column=8).value = (
            f'=HYPERLINK("{img_rel}", "View")' if img_rel else "N/A"
        )

        rows_html.append((pid, seq,
                          ecoli_val, ecoli_red,
                          saureus_val, saureus_red,
                          rbc_val, rbc_red,
                          net_charge, length, img_rel))

        done_ids.add(pid)
        save_checkpoint(done_ids)
        if pbar:
            pbar.update(1)

    if pbar:
        pbar.close()

    wb.save(XLSX_PATH)
    print(f"Saved: {XLSX_PATH}")

    with open(HTML_PATH, "w") as f:
        f.write("<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'>")
        f.write("<title>DBAASP Peptide Report</title><style>")
        f.write("body{font-family:sans-serif;margin:20px}")
        f.write("table{border-collapse:collapse;width:100%}")
        f.write("th,td{border:1px solid #ccc;padding:8px;text-align:left}")
        f.write("th{background:#f5f5f5}")
        f.write("img{max-width:500px;height:auto;cursor:pointer}")
        f.write("</style></head><body>")
        f.write(f"<h1>DBAASP Peptide Report</h1><p>{len(rows_html)} peptides</p>")
        f.write("<table><thead><tr>")
        f.write("<th>ID</th><th>Sequence</th>")
        f.write("<th>E_coli_25922(\u00b5g/ml)</th><th>S_aureus_25923(\u00b5g/ml)</th>")
        f.write("<th>RBC (\u00b5g/ml)</th><th>Net Charge</th><th>Length</th><th>Secondary Structure</th>")
        f.write("</tr></thead><tbody>")
        for r in rows_html:
            pid, seq, ev, er, sv, sr, rv, rr, nc, length, img = r
            f.write(f"<tr><td>{pid}</td><td>{seq}</td>")
            f.write(f"<td{' style=color:red' if er else ''}>{ev}</td>")
            f.write(f"<td{' style=color:red' if sr else ''}>{sv}</td>")
            f.write(f"<td{' style=color:red' if rr else ''}>{rv}</td>")
            f.write(f"<td>{nc}</td><td>{length}</td>")
            if img:
                f.write(f"<td><a href='{img}' target='_blank'>"
                        f"<img src='{img}' alt='{pid} structure'></a></td>")
            else:
                f.write("<td>N/A</td>")
            f.write("</tr>")
        f.write("</tbody></table></body></html>")
    print(f"Saved: {HTML_PATH}")
    print(f"Images in: {IMG_DIR}")


if __name__ == "__main__":
    main()
