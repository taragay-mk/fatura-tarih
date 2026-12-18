from __future__ import annotations

import io
import zipfile
from pathlib import Path

import openpyxl

from fatura_tarih_cek import (
    NOTE_GELEN_LATE,
    NOTE_GIDEN_LATE,
    NOTE_NO_SIGNING_TIME,
    NOTE_ON_TIME,
    main,
    parse_invoice_date_record,
    scan_inputs,
    write_xlsx,
)


def _make_ubl_invoice(
    invoice_id: str = "ABC2026000000001",
    issue_date: str = "2026-11-01",
    issue_time: str = "10:15:30",
    signing_time: str | None = "2026-11-05T12:00:00Z",
) -> bytes:
    sig_xml = ""
    if signing_time is not None:
        sig_xml = f"""
        <ext:UBLExtensions>
          <ext:UBLExtension>
            <ext:ExtensionContent>
              <ds:Signature xmlns:ds="http://www.w3.org/2000/09/xmldsig#">
                <ds:Object>
                  <xades:QualifyingProperties xmlns:xades="http://uri.etsi.org/01903/v1.3.2#">
                    <xades:SignedProperties>
                      <xades:SignedSignatureProperties>
                        <xades:SigningTime>{signing_time}</xades:SigningTime>
                      </xades:SignedSignatureProperties>
                    </xades:SignedProperties>
                  </xades:QualifyingProperties>
                </ds:Object>
              </ds:Signature>
            </ext:ExtensionContent>
          </ext:UBLExtension>
        </ext:UBLExtensions>"""

    time_xml = f"<cbc:IssueTime>{issue_time}</cbc:IssueTime>" if issue_time else ""
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
         xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
         xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2"
         xmlns:ext="urn:oasis:names:specification:ubl:schema:xsd:CommonExtensionComponents-2">
  {sig_xml}
  <cbc:ID>{invoice_id}</cbc:ID>
  <cbc:IssueDate>{issue_date}</cbc:IssueDate>
  {time_xml}
</Invoice>""".encode()


def _make_envelope_xml() -> bytes:
    return b"""<?xml version="1.0" encoding="UTF-8"?>
<sh:StandardBusinessDocument xmlns:sh="http://www.unece.org/cefact/namespaces/StandardBusinessDocumentHeader">
  <sh:StandardBusinessDocumentHeader/>
</sh:StandardBusinessDocument>"""


def test_istanbul_vs_utc_boundary() -> None:
    # IssueDate 2026-11-01, SigningTime 2026-11-08T22:00:00Z
    # Europe/Istanbul (UTC+3) -> 2026-11-09 01:00:00 => fark 8 gün (>7, geç)
    # UTC -> 2026-11-08 22:00:00 => fark 7 gün (<=7, süresinde)
    xml_bytes = _make_ubl_invoice(
        invoice_id="TR2026000000010",
        issue_date="2026-11-01",
        issue_time="09:00:00",
        signing_time="2026-11-08T22:00:00Z",
    )

    rec_tr = parse_invoice_date_record(xml_bytes, yon="giden", use_utc=False)
    assert rec_tr is not None
    assert rec_tr.fatura_tarih_str == "2026-11-01 09:00:00"
    assert rec_tr.fiili_tarih_str == "2026-11-09 01:00:00"
    assert rec_tr.fark_gun == 8
    assert rec_tr.is_late is True
    assert rec_tr.durum_notu == NOTE_GIDEN_LATE

    rec_utc = parse_invoice_date_record(xml_bytes, yon="giden", use_utc=True)
    assert rec_utc is not None
    assert rec_utc.fiili_tarih_str == "2026-11-08 22:00:00"
    assert rec_utc.fark_gun == 7
    assert rec_utc.is_late is False
    assert rec_utc.durum_notu == NOTE_ON_TIME

    # Timezone-naive local integrator SigningTime should stay on 2026-11-08 in TR_TZ
    naive_xml = _make_ubl_invoice(
        invoice_id="TR2026000000011",
        issue_date="2026-11-01",
        issue_time="09:00:00",
        signing_time="2026-11-08T23:30:00",
    )
    rec_naive = parse_invoice_date_record(naive_xml, yon="giden", use_utc=False)
    assert rec_naive is not None
    assert rec_naive.fiili_tarih_str == "2026-11-08 23:30:00"
    assert rec_naive.fark_gun == 7
    assert rec_naive.is_late is False


def test_gelen_late_note_and_missing_signing_time() -> None:
    late_xml = _make_ubl_invoice(
        invoice_id="SAT2026000000005",
        issue_date="2026-11-01",
        issue_time="",
        signing_time="2026-11-12T10:00:00.1234567+03:00",
    )
    rec = parse_invoice_date_record(late_xml, yon="gelen", use_utc=False)
    assert rec is not None
    assert rec.fatura_tarih_str == "2026-11-01 00:00:00"
    assert rec.fiili_tarih_str == "2026-11-12 10:00:00"
    assert rec.fark_gun == 11
    assert rec.is_late is True
    assert rec.durum_notu == NOTE_GELEN_LATE

    no_sig_xml = _make_ubl_invoice(signing_time=None)
    rec_no_sig = parse_invoice_date_record(no_sig_xml, yon="giden")
    assert rec_no_sig is not None
    assert rec_no_sig.fark_gun is None
    assert rec_no_sig.is_late is False
    assert rec_no_sig.durum_notu == NOTE_NO_SIGNING_TIME


def test_recursive_scan_skips_macosx_and_envelopes(tmp_path: Path) -> None:
    sub = tmp_path / "alt"
    sub.mkdir()
    macosx_dir = tmp_path / "__MACOSX"
    macosx_dir.mkdir()

    (sub / "plain.xml").write_bytes(_make_ubl_invoice(invoice_id="INV1"))
    (sub / "zarf.xml").write_bytes(_make_envelope_xml())
    (macosx_dir / "._plain.xml").write_bytes(_make_ubl_invoice(invoice_id="BAD_MAC"))

    inner_buf = io.BytesIO()
    with zipfile.ZipFile(inner_buf, "w") as inner_zf:
        inner_zf.writestr(
            "nested_inv.xml",
            _make_ubl_invoice(invoice_id="INV2", signing_time="2026-11-15T12:00:00+03:00"),
        )
        inner_zf.writestr("__MACOSX/._nested_inv.xml", _make_ubl_invoice(invoice_id="BAD_MAC2"))

    with zipfile.ZipFile(tmp_path / "arsiv.zip", "w") as outer_zf:
        outer_zf.writestr("direct.xml", _make_ubl_invoice(invoice_id="INV3"))
        outer_zf.writestr("app_resp.xml", b"<ApplicationResponse/>")
        outer_zf.writestr("inner.zip", inner_buf.getvalue())

    records, skipped, errors = scan_inputs([tmp_path], yon="giden", show_progress=False)
    assert errors == []
    assert skipped == 2  # zarf.xml + app_resp.xml
    assert sorted(r.fatura_no for r in records) == ["INV1", "INV2", "INV3"]


def test_xlsx_styling_for_giden_and_gelen(tmp_path: Path) -> None:
    rec_giden_late = parse_invoice_date_record(
        _make_ubl_invoice("G1", "2026-11-01", "10:00:00", "2026-11-10T10:00:00+03:00"),
        yon="giden",
    )
    rec_giden_ok = parse_invoice_date_record(
        _make_ubl_invoice("G2", "2026-11-01", "10:00:00", "2026-11-05T10:00:00+03:00"),
        yon="giden",
    )
    assert rec_giden_late is not None and rec_giden_ok is not None

    giden_xlsx = tmp_path / "giden.xlsx"
    write_xlsx([rec_giden_late, rec_giden_ok], giden_xlsx)
    wb = openpyxl.load_workbook(giden_xlsx)
    ws = wb.active
    assert [c.value for c in ws[1]] == [
        "Fatura No",
        "Fatura Üzeri Tarih",
        "Fiilen Kesildiği Tarih",
        "Fark (Gün)",
        "Durum / Risk Notu",
    ]
    assert ws["A2"].value == "G1"
    assert ws["D2"].value == 9
    assert ws["E2"].value == NOTE_GIDEN_LATE
    assert ws["A2"].font.bold is True
    assert ws["A2"].font.color.rgb.endswith("9C0006")
    assert ws["A2"].fill.fgColor.rgb.endswith("FFC7CE")
    assert ws["A3"].font.bold is False

    rec_gelen_late = parse_invoice_date_record(
        _make_ubl_invoice("L1", "2026-11-01", "10:00:00", "2026-11-12T10:00:00+03:00"),
        yon="gelen",
    )
    assert rec_gelen_late is not None
    gelen_xlsx = tmp_path / "gelen.xlsx"
    write_xlsx([rec_gelen_late], gelen_xlsx)
    ws_g = openpyxl.load_workbook(gelen_xlsx).active
    assert ws_g["E2"].value == NOTE_GELEN_LATE
    assert ws_g["A2"].font.bold is True
    assert ws_g["A2"].font.color.rgb.endswith("9C6500")
    assert ws_g["A2"].fill.fgColor.rgb.endswith("FFEB9C")


def test_cli_main_end_to_end(tmp_path: Path) -> None:
    xml_path = tmp_path / "tekil.xml"
    xml_path.write_bytes(_make_ubl_invoice("CLI001", "2026-11-01", "08:00:00", "2026-11-15T12:00:00Z"))
    out_xlsx = tmp_path / "rapor.xlsx"
    rc = main([str(xml_path), "--yon", "giden", "-o", str(out_xlsx)])
    assert rc == 0
    assert out_xlsx.is_file()
