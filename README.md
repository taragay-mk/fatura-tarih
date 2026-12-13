# fatura-tarih (`fatura_tarih_cek.py`)

UBL-TR `Invoice` XML, `.zip` ve iç içe `.zip` arşivlerinden `cbc:IssueDate` + `cbc:IssueTime` ile `xades:SigningTime` bilgilerini çıkararak VUK m. 231/5 kapsamındaki **7 günlük fatura düzenleme süresi** kontrolünü yapan standalone `uv` (PEP 723) CLI aracı.

## Kullanım

```bash
./fatura_tarih_cek.py --yon giden ./faturalar
./fatura_tarih_cek.py --yon gelen --utc arsiv.zip -o rapor.xlsx
```

## Kurallar (VUK m. 231/5)

- **Fatura Üzeri Tarih**: `cbc:IssueDate` + `cbc:IssueTime` (`yyyy-mm-dd hh:mm:ss`)
- **Fiilen Kesildiği Tarih**: `xades:SigningTime` (varsayılan `Europe/Istanbul` UTC+3, `--utc` ile UTC)
- **Fark (Gün)**: `signing_dt.date() - issue_dt.date()`
- **Fark > 7 gün**:
  - **Giden**: `"Geç Düzenleme (>7 Gün) - İnceleme Riski"` (Kırmızı vurgu + kırmızı `rich` alarm tablosu)
  - **Gelen**: `"Geç Düzenlenmiş (>7 Gün) - Bilgi (Satıcı Kaynaklı)"` (Sarı vurgu + sarı `rich` bilgi tablosu)
