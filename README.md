# Inbound — Report PO Line vs Arrival

Generator workbook **Inbound** dari ekspor `PURCHASE ORDER LINES VS ARRIVAL`.
Semua berjalan **di browser** — berkas tidak pernah dikirim ke server mana pun.

Hasil akhir satu berkas `.xlsx` berisi **2 sheet**:

| Sheet | Isi |
| --- | --- |
| `Worksheet` | data PO asli + kolom bantuan (`Bulan`, `Planned receipt + 7 hari`, `GAP`, `Remarks`) |
| `PIVOT` | **pivot table native** (Bulan × Remarks → Sum PO / Sum Arrival) + kolom `%Inbound` & `%OTIF` berupa **rumus hidup**. Kalau satu berkas berisi >1 principal, `PRINCIPAL NAME` otomatis jadi row field kedua (sub-baris per bulan) |

Berkas asli di disk **tidak diubah** — yang diunduh adalah salinan hasil proses.

---

## Tech Stack

| Layer | Teknologi | Versi | Peran |
| --- | --- | --- | --- |
| UI | HTML + CSS + vanilla JS | ES5-compatible | satu halaman, tanpa framework, tanpa build step |
| Excel engine (client) | **ExcelJS** | 4.4 (`exceljs.min.js`, 947 KB) | baca `.xlsx`, mutasi sheet, `writeBuffer()` |
| OOXML patcher | **JSZip** | 3.10.2 (`jszip.min.js`, 98 KB) | buka/tulis ulang paket `.xlsx` sebagai ZIP |
| Pivot writer | **`pivot-core.js`** (custom) | — | inject `pivotCacheDefinition`, `pivotCacheRecords`, `pivotTable`, sheet `PIVOT` |
| Hosting | GitHub Pages (static) | — | `.nojekyll` + workflow `pages.yml` |
| Runtime | Browser modern (Chrome/Edge/Firefox) | — | tidak butuh Node/Python |

> Tidak ada backend, tidak ada database, tidak ada dependency server.
> Tidak butuh Microsoft Excel / WPS untuk **membuat** berkas — hanya untuk membukanya.

---

## Struktur File

```
sl-otif-main/
├─ docs/                      # sumber situs (GitHub Pages)
│  ├─ index.html              # UI + runtime flow (upload → proses → unduh)
│  ├─ inbound-core.js         # parse + transformasi Worksheet + rekap (SUMIFS)
│  ├─ pivot-core.js           # inject pivot table native ke paket OOXML
│  ├─ exceljs.min.js          # ExcelJS 4.4 (vendored)
│  ├─ jszip.min.js            # JSZip 3.10.2 (vendored)
│  └─ .nojekyll
├─ web/                       # mirror identik docs/ (target deploy workflow)
├─ .github/workflows/pages.yml
├─ .gitignore                 # mengecualikan *.xlsx (data nyata)
└─ README.md
```

`docs/` dan `web/` **byte-identik** untuk semua aset. `docs/` dipakai untuk
menjalankan lokal (`file://` atau static server), `web/` dipakai workflow Pages.

---

## Cara Kerja

### 1. Transformasi sheet `Worksheet`

Generator bekerja **in-place** di workbook (ExcelJS memuat → mutasi → simpan),
jadi warna, border, lebar kolom, tinggi baris, merge, dan freeze pane terbawa.

| Aksi | Detail |
| --- | --- |
| Sisip kolom `Bulan` | di kolom **G**; kolom asli G..T bergeser ke H..U |
| `Bulan` | diambil dari `PO DATE` (`2026-11` → `November`), bilingual ID/EN |
| `Planned receipt + 7 hari` | `=IF(P{r}="","",P{r}+7)` |
| `GAP` | `=IF(S{r}=0,-1,V{r}-S{r})` — belum datang = `-1` |
| `Remarks` | `=IF(W{r}>=0,"On Time","Late")` |

Setiap sel ditulis sebagai **rumus hidup + nilai cache** (`<f>…</f><v>…</v>`),
jadi angka langsung tampil tanpa recalc, tapi tetap bisa ditelusuri.

### 2. Sheet `PIVOT` — pivot table native

ExcelJS **tidak bisa** menulis pivot table. Karena itu setelah `writeBuffer()`,
`pivot-core.js` mem-patch paket OOXML lewat JSZip dan menambahkan 7 part:

```
xl/worksheets/sheetPivot.xml
xl/worksheets/_rels/sheetPivot.xml.rels
xl/pivotTables/pivotTable1.xml
xl/pivotTables/_rels/pivotTable1.xml.rels
xl/pivotCache/pivotCacheDefinition1.xml
xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels
xl/pivotCache/pivotCacheRecords1.xml
```

plus entri di `xl/workbook.xml` (`<pivotCaches>`), `xl/_rels/workbook.xml.rels`,
dan `[Content_Types].xml`.

**Sumber pivot = sheet `Worksheet` di file output itu sendiri:**

```xml
<cacheSource type="worksheet">
  <worksheetSource ref="A5:X770" sheet="Worksheet"/>
</cacheSource>
```

Layout pivot bergantung pada jumlah principal di berkas sumber:

| Mode | Baris pivot | Data mulai | `%Inbound` | `%OTIF` |
| --- | --- | --- | --- | --- |
| **1 principal** | `A3:G9` — rows = `Bulan` | kolom `B` | `H` | `I` |
| **>1 principal** (mis. `GABUNGAN.xlsx`) | `A3:H11` — rows = `Bulan` → `PRINCIPAL NAME` (sub-baris) | kolom `C` | `I` | `J` |

Rincian:

- `rowFields` = 1 field (`Bulan`) untuk berkas per-principal, atau 2 field
  (`Bulan`, `PRINCIPAL NAME`) saat berkas gabungan. `rowItems` memakai `r="1"`
  untuk sub-baris principal — bentuk yang sama dengan pivot 2 level buatan WPS.
- Setiap bulan tetap punya baris subtotal; principal muncul sebagai sub-baris di
  bawahnya, berurutan alfabetis.
- `location ref` dihitung dinamis: kolom data terakhir = `dataAnchor + 2 × Remarks`
  (`dataAnchor = 2` single, `3` multi), baris terakhir = baris Grand Total.
- Kolom `%` sengaja **di luar** range pivot (`location`) supaya tidak tertimpa
  saat refresh. Rumusnya menunjuk sel pivot: `=Total Arrival/Total PO` dan
  `=On Time Arrival/Total PO`.

Nama file output otomatis `Inbound gabungan bln <Bln>26.xlsx` kalau berkas
berisi lebih dari satu principal.

**Kenapa tampil tanpa refresh manual:** WPS tidak menghormati
`refreshOnLoad="1"` (Excel menghormati). Karena itu agregat dihitung di JS dan
**nilai cache ditulis langsung ke sel** `PIVOT`. Field list dan refresh tetap
berfungsi karena cache-nya valid.

### 3. Konsistensi cache (yang bikin WPS menerima pivot)

| Aspek | Nilai yang ditulis |
| --- | --- |
| `sharedItems count` | selalu **sama** dengan jumlah child (0 mismatch) |
| `refreshOnLoad` / `itemPrintTitles` | `1` |
| `numFmtId` data field | `3` (builtin `#,##0`) |
| `location ref` | dihitung dari jumlah bulan, bukan hardcode |
| urutan `pivotField items` | kronologis (Oktober → November → Desember) |
| baris `Grand Total` (SUMMARY lama) | `SUMIFS` **tanpa** kriteria bulan |

### 4. Sheet `SUMMARY` dihapus

Rekap lama (formula `SUMIFS`) isinya identik dengan `PIVOT`, jadi dihapus dari
paket agar tidak duplikat. Penghapusan dilakukan **hanya setelah** injeksi pivot
berhasil — kalau gagal, `SUMMARY` tetap ada sebagai fallback.

Yang dibersihkan bersamaan:

- `<sheet name="SUMMARY" …/>` di `xl/workbook.xml`
- `<Relationship …/>` di `xl/_rels/workbook.xml.rels`
- `xl/worksheets/sheet2.xml` + `.rels` dari zip
- `<Override PartName="/xl/worksheets/sheet2.xml" …/>` di `[Content_Types].xml`
- entri `SUMMARY` di `docProps/app.xml` (`TitlesOfParts` + `HeadingPairs`)

---

## Menjalankan Lokal

Tidak perlu install apa pun.

```powershell
# opsi 1 — static server (disarankan, hindari batasan file://)
python -m http.server 8123 --bind 127.0.0.1 --directory docs
# buka http://127.0.0.1:8123/index.html
```

```powershell
# opsi 2 — buka langsung
start docs\index.html
```

Alur: **drag** berkas `.xlsx` → **Proses** → **Unduh .xlsx**.
Bisa banyak berkas sekaligus (satu berkas = satu workbook); tombol **Unduh semua**
mengunduh berurutan.

Pilih `Nama bulan`: `Indonesia — November` / `English — November`.

---

## Deploy

### GitHub Pages

Workflow `.github/workflows/pages.yml` otomatis deploy folder **`web/`** saat
push ke `main`.

```bash
git add .
git commit -m "Inbound: ExcelJS + native pivot injection"
git push origin main
```

Aktifkan **Settings → Pages → Source: GitHub Actions** (sekali saja).

### Hosting statis lain

Upload isi folder `web/` (atau `docs/`) ke Netlify / Vercel / Cloudflare Pages.
Tidak ada build step, tidak ada environment variable.

---

## Kompatibilitas

| Fitur | Excel | WPS | LibreOffice |
| --- | --- | --- | --- |
| Sheet `Worksheet` + rumus | ✅ | ✅ | ✅ |
| Pivot native + field list | ✅ | ✅ | ⚠️ terbatas |
| Refresh pivot | ✅ | ✅ | ⚠️ |
| `%Inbound` / `%OTIF` (rumus) | ✅ | ✅ | ✅ |
| Angka tampil tanpa refresh manual | ✅ | ✅ | ✅ |

Catatan operasional:

- **Jangan hapus baris sumber** (`Worksheet` 6..770) kalau masih ingin pivot bisa
  di-refresh — range `A5:X770` jadi kosong dan refresh gagal di engine mana pun.
  Untuk menyembunyikan data mentah: **Hide sheet**, jangan hapus baris.
- Rename/hapus sheet `Worksheet` mematikan pivot secara permanen.
- Insert/delete **kolom** menggeser `A5:X770` dan merusak rujukan kolom bantuan.
- Mengubah **isi sel** aman — cukup refresh.

---

## Batasan

- Hanya mendukung `.xlsx` / `.xlsm`. `.xls` (BIFF) tidak didukung ExcelJS.
- Header diasumsikan di baris 5 (`A5:X…`) mengikuti format ekspor
  `PURCHASE ORDER LINES VS ARRIVAL`.
- Pivot menampilkan **2 data field** (Sum PO VALUE, Sum Arrival VALUE) dan
  2 kategori Remarks (`Late`, `On Time`). Menambah dimensi butuh perubahan di
  `pivot-core.js`.
- Semua pemrosesan di memori browser; berkas sangat besar (>50 MB) bisa lambat.

---

## Lisensi

MIT
