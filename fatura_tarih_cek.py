#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
#     "rich>=13.7.0",
#     "tqdm>=4.66.0",
# ]
# ///
"""UBL-TR fatura XML/ZIP arşivlerinden IssueDate/IssueTime ve xades:SigningTime çıkarıp
VUK m. 231/5 kapsamındaki 7 günlük düzenleme süresi kontrolünü yapan standalone CLI aracı.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from rich.console import Console
from rich.panel import Panel
from rich.table import Table
from tqdm import tqdm

try:
    TR_TZ: dt.tzinfo = ZoneInfo("Europe/Istanbul")
except ZoneInfoNotFoundError:
    TR_TZ = dt.timezone(dt.timedelta(hours=3))

UBL_NS = {
    "cbc": "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2",
    "cac": "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2",
}

NOTE_GIDEN_LATE = "Geç Düzenleme (>7 Gün) - İnceleme Riski"
NOTE_GELEN_LATE = "Geç Düzenlenmiş (>7 Gün) - Bilgi (Satıcı Kaynaklı)"
NOTE_ON_TIME = "Süresinde (≤7 Gün)"
NOTE_SIGN_BEFORE_ISSUE = "İmza Tarihi Fatura Tarihinden Önce"
NOTE_NO_SIGNING_TIME = "SigningTime Bulunamadı"
NOTE_NO_ISSUE_DATE = "Fatura Tarihi Bulunamadı"

_HDR_FILL = PatternFill("solid", fgColor="1F4E78")
_HDR_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_REG_FONT = Font(name="Calibri", size=10)
_GIDEN_LATE_FILL = PatternFill("solid", fgColor="FFC7CE")
_GIDEN_LATE_FONT = Font(name="Calibri", size=10, bold=True, color="9C0006")
_GELEN_LATE_FILL = PatternFill("solid", fgColor="FFEB9C")
_GELEN_LATE_FONT = Font(name="Calibri", size=10, bold=True, color="9C6500")
_THIN = Side(border_style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

XLSX_HEADERS = [
    "Fatura No",
    "Fatura Üzeri Tarih",
    "Fiilen Kesildiği Tarih",
    "Fark (Gün)",
    "Durum / Risk Notu",
]


@dataclass(frozen=True, slots=True)
class DateAuditRecord:
    yon: str
    fatura_no: str
    fatura_tarih_str: str
    fiili_tarih_str: str
    fark_gun: int | None
    durum_notu: str
    kaynak: str = ""

    @property
    def is_late(self) -> bool:
        return self.fark_gun is not None and self.fark_gun > 7


def _local_tag(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _is_ignored_path(name: str) -> bool:
    parts = PurePosixPath(name.replace("\\", "/")).parts
    if any(p == "__MACOSX" for p in parts):
        return True
    return bool(parts and parts[-1].startswith("._"))


def parse_issue_datetime(issue_date: str, issue_time: str = "") -> dt.datetime | None:
    date_s = (issue_date or "").strip()
    if not date_s:
        return None
    try:
        parsed_date = dt.date.fromisoformat(date_s[:10])
    except ValueError:
        return None

    hh, mm, ss = 0, 0, 0
    time_s = (issue_time or "").strip()
    if time_s:
        m = re.match(r"^(\d{2}):(\d{2})(?::(\d{2}))?", time_s)
        if m:
            hh = min(int(m.group(1)), 23)
            mm = min(int(m.group(2)), 59)
            ss = min(int(m.group(3) or 0), 59)

    return dt.datetime(parsed_date.year, parsed_date.month, parsed_date.day, hh, mm, ss)


def parse_signing_datetime(signing_time: str, use_utc: bool = False) -> dt.datetime | None:
    raw = (signing_time or "").strip()
    if not raw:
        return None
    # .NET / XAdES sistemleri bazen 7 haneli mikrosaniye üretir (.1234567+03:00)
    normalized = re.sub(r"\.(\d{6})\d+", r".\1", raw)
    if normalized.endswith(("Z", "z")):
        normalized = normalized[:-1] + "+00:00"
    try:
        parsed = dt.datetime.fromisoformat(normalized)
    except ValueError:
        return None

    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=dt.UTC)

    target_tz = dt.UTC if use_utc else TR_TZ
    return parsed.astimezone(target_tz)


def extract_signing_time_text(root: ET.Element) -> str:
    for el in root.iter():
        if _local_tag(el.tag) == "SignedSignatureProperties":
            for child in el.iter():
                if _local_tag(child.tag) == "SigningTime" and child.text and child.text.strip():
                    return child.text.strip()
    for el in root.iter():
        if _local_tag(el.tag) == "SigningTime" and el.text and el.text.strip():
            return el.text.strip()
    return ""


def evaluate_invoice_dates(
    fatura_no: str,
    issue_date: str,
    issue_time: str,
    signing_time: str,
    yon: str = "giden",
    use_utc: bool = False,
    kaynak: str = "",
) -> DateAuditRecord:
    norm_yon = "gelen" if yon.lower() == "gelen" else "giden"
    issue_dt = parse_issue_datetime(issue_date, issue_time)
    signing_dt = parse_signing_datetime(signing_time, use_utc=use_utc)

    fatura_str = issue_dt.strftime("%Y-%m-%d %H:%M:%S") if issue_dt else "-"
    fiili_str = signing_dt.strftime("%Y-%m-%d %H:%M:%S") if signing_dt else "-"

    if issue_dt is None:
        return DateAuditRecord(norm_yon, fatura_no, fatura_str, fiili_str, None, NOTE_NO_ISSUE_DATE, kaynak)
    if signing_dt is None:
        return DateAuditRecord(norm_yon, fatura_no, fatura_str, fiili_str, None, NOTE_NO_SIGNING_TIME, kaynak)

    fark_gun = (signing_dt.date() - issue_dt.date()).days
    if fark_gun > 7:
        not_str = NOTE_GELEN_LATE if norm_yon == "gelen" else NOTE_GIDEN_LATE
    elif fark_gun < 0:
        not_str = NOTE_SIGN_BEFORE_ISSUE
    else:
        not_str = NOTE_ON_TIME

    return DateAuditRecord(norm_yon, fatura_no, fatura_str, fiili_str, fark_gun, not_str, kaynak)


def parse_invoice_date_record(
    xml_bytes: bytes,
    yon: str = "giden",
    use_utc: bool = False,
    kaynak: str = "",
) -> DateAuditRecord | None:
    """Kök elementi Invoice olan XML'i ayrıştırır; zarf/yanıt XML'leri için None döner."""
    root = ET.fromstring(xml_bytes)
    if _local_tag(root.tag) != "Invoice":
        return None

    fatura_no = (root.findtext("cbc:ID", "", UBL_NS) or "").strip() or "-"
    issue_date = (root.findtext("cbc:IssueDate", "", UBL_NS) or "").strip()
    issue_time = (root.findtext("cbc:IssueTime", "", UBL_NS) or "").strip()
    signing_time = extract_signing_time_text(root)
    return evaluate_invoice_dates(
        fatura_no=fatura_no,
        issue_date=issue_date,
        issue_time=issue_time,
        signing_time=signing_time,
        yon=yon,
        use_utc=use_utc,
        kaynak=kaynak,
    )


def _iter_zip_xmls(
    zf: zipfile.ZipFile,
    prefix: str,
    errors: list[str],
    depth: int = 0,
) -> Iterator[tuple[str, bytes]]:
    if depth > 16:
        errors.append(f"ZIP iç içe derinlik sınırı aşıldı: {prefix}")
        return
    for info in zf.infolist():
        if info.is_dir() or _is_ignored_path(info.filename):
            continue
        full_label = f"{prefix}::{info.filename}"
        low = info.filename.lower()
        if low.endswith(".xml"):
            try:
                yield full_label, zf.read(info.filename)
            except Exception as exc:
                errors.append(f"ZIP içi XML okunamadı ({full_label}): {exc}")
        elif low.endswith(".zip"):
            try:
                inner_bytes = zf.read(info.filename)
                with zipfile.ZipFile(io.BytesIO(inner_bytes), "r") as inner_zf:
                    yield from _iter_zip_xmls(inner_zf, full_label, errors, depth + 1)
            except Exception as exc:
                errors.append(f"İç ZIP açılamadı ({full_label}): {exc}")


def _collect_single_file(file_path: Path, errors: list[str]) -> list[tuple[str, bytes]]:
    if _is_ignored_path(file_path.name):
        return []
    low = file_path.name.lower()
    if low.endswith(".xml"):
        return [(str(file_path), file_path.read_bytes())]
    if low.endswith(".zip"):
        try:
            with zipfile.ZipFile(file_path, "r") as zf:
                return list(_iter_zip_xmls(zf, str(file_path), errors))
        except Exception as exc:
            errors.append(f"ZIP açılamadı ({file_path}): {exc}")
            return []
    errors.append(f"Desteklenmeyen dosya türü atlandı: {file_path}")
    return []


def collect_xml_sources(inputs: list[Path], errors: list[str]) -> list[tuple[str, bytes]]:
    sources: list[tuple[str, bytes]] = []
    for raw_path in inputs:
        p = raw_path.resolve()
        if not p.exists():
            errors.append(f"Yol bulunamadı: {raw_path}")
            continue
        if p.is_file():
            sources.extend(_collect_single_file(p, errors))
            continue
        for child in sorted(p.rglob("*")):
            if not child.is_file() or _is_ignored_path(str(child.relative_to(p))):
                continue
            if child.name.lower().endswith((".xml", ".zip")):
                sources.extend(_collect_single_file(child, errors))
    return sources


def scan_inputs(
    inputs: list[Path],
    yon: str = "giden",
    use_utc: bool = False,
    show_progress: bool = True,
) -> tuple[list[DateAuditRecord], int, list[str]]:
    errors: list[str] = []
    sources = collect_xml_sources(inputs, errors)
    records: list[DateAuditRecord] = []
    skipped_non_invoice = 0

    iterator = tqdm(sources, desc="XML taranıyor", unit="dosya", disable=not show_progress)
    for label, xml_bytes in iterator:
        try:
            rec = parse_invoice_date_record(xml_bytes, yon=yon, use_utc=use_utc, kaynak=label)
        except Exception as exc:
            errors.append(f"Bozuk XML atlandı ({label}): {exc}")
            continue
        if rec is None:
            skipped_non_invoice += 1
        else:
            records.append(rec)

    records.sort(key=lambda r: (r.fatura_tarih_str, r.fatura_no))
    return records, skipped_non_invoice, errors


def write_xlsx(records: list[DateAuditRecord], out_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Fatura Tarih Kontrol (7 Gün)"
    ws.append(XLSX_HEADERS)

    for rec in records:
        ws.append(
            [
                rec.fatura_no,
                rec.fatura_tarih_str,
                rec.fiili_tarih_str,
                rec.fark_gun if rec.fark_gun is not None else "-",
                rec.durum_notu,
            ]
        )

    for r_idx, row in enumerate(ws.iter_rows(), start=1):
        rec_obj = records[r_idx - 2] if r_idx >= 2 else None
        for c_idx, cell in enumerate(row, start=1):
            cell.border = _BORDER
            if r_idx == 1:
                cell.fill = _HDR_FILL
                cell.font = _HDR_FONT
                cell.alignment = Alignment(horizontal="center", vertical="center")
                continue

            if rec_obj is not None and rec_obj.is_late:
                if rec_obj.yon == "gelen":
                    cell.fill = _GELEN_LATE_FILL
                    cell.font = _GELEN_LATE_FONT
                else:
                    cell.fill = _GIDEN_LATE_FILL
                    cell.font = _GIDEN_LATE_FONT
            else:
                cell.font = _REG_FONT

            if c_idx == 4:
                cell.alignment = Alignment(horizontal="right" if isinstance(cell.value, int) else "center")
            elif c_idx in (2, 3):
                cell.alignment = Alignment(horizontal="center")

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max((len(str(cell.value or "")) for cell in col), default=10)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 60)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{max(1, ws.max_row)}"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def print_terminal_report(
    console: Console,
    records: list[DateAuditRecord],
    yon: str,
    use_utc: bool,
    out_path: Path,
    skipped_non_invoice: int,
    errors: list[str],
) -> None:
    tz_label = "UTC" if use_utc else "Europe/Istanbul (UTC+3)"
    late_records = [r for r in records if r.is_late]
    yon_title = "Giden" if yon == "giden" else "Gelen"

    summary = (
        f"[bold]Yön:[/bold] {yon_title}  |  [bold]Saat Dilimi:[/bold] {tz_label}\n"
        f"[bold]İşlenen Invoice:[/bold] {len(records)}  |  "
        f"[bold]7 Günü Aşan:[/bold] {len(late_records)}  |  "
        f"[bold]Atlanan Zarf/Diğer XML:[/bold] {skipped_non_invoice}\n"
        f"[bold]Excel Raporu:[/bold] {out_path}"
    )
    console.print(Panel(summary, title="VUK m. 231/5 — Fatura Düzenleme Süresi Kontrolü", border_style="cyan"))

    if late_records:
        if yon == "giden":
            tbl = Table(
                title=f"ALARM: 7 Günü Aşan Giden Faturalar ({len(late_records)} Adet)",
                border_style="red",
                header_style="bold white on red",
            )
            row_style = "bold red"
        else:
            tbl = Table(
                title=f"BİLGİ / UYARI: 7 Günü Aşan Gelen Faturalar ({len(late_records)} Adet)",
                border_style="yellow",
                header_style="bold black on yellow",
            )
            row_style = "bold yellow"

        tbl.add_column("Fatura No", style=row_style)
        tbl.add_column("Fatura Üzeri Tarih", justify="center", style=row_style)
        tbl.add_column("Fiilen Kesildiği Tarih", justify="center", style=row_style)
        tbl.add_column("Fark (Gün)", justify="right", style=row_style)
        tbl.add_column("Durum / Risk Notu", style=row_style)

        for rec in late_records:
            tbl.add_row(
                rec.fatura_no,
                rec.fatura_tarih_str,
                rec.fiili_tarih_str,
                str(rec.fark_gun),
                rec.durum_notu,
            )
        console.print(tbl)
    else:
        console.print("[bold green]✓ 7 günlük düzenleme süresini aşan fatura tespit edilmedi.[/bold green]")

    for err in errors:
        console.print(f"[yellow]• {err}[/yellow]")


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="fatura-tarih",
        description=(
            "UBL-TR Invoice XML/ZIP dosyalarından Fatura Tarihi ile SigningTime farkını (VUK m. 231/5 7 gün) denetler."
        ),
    )
    parser.add_argument(
        "inputs",
        nargs="*",
        type=Path,
        default=[Path(".")],
        help="Taranacak klasör, .xml veya .zip yolları (varsayılan: mevcut klasör).",
    )
    parser.add_argument(
        "--yon",
        type=str.lower,
        choices=["giden", "gelen"],
        default="giden",
        help="Fatura yönü (varsayılan: giden).",
    )
    parser.add_argument(
        "--utc",
        action="store_true",
        help="SigningTime değerini Europe/Istanbul (UTC+3) yerine UTC olarak gösterir.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("fatura_tarih_kontrol.xlsx"),
        help="Çıktı XLSX dosya yolu (varsayılan: fatura_tarih_kontrol.xlsx).",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    console = Console()
    records, skipped_non_invoice, errors = scan_inputs(
        inputs=args.inputs,
        yon=args.yon,
        use_utc=args.utc,
        show_progress=sys.stdout.isatty(),
    )
    out_path = args.output.resolve()
    write_xlsx(records, out_path)
    print_terminal_report(
        console=console,
        records=records,
        yon=args.yon,
        use_utc=args.utc,
        out_path=out_path,
        skipped_non_invoice=skipped_non_invoice,
        errors=errors,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
