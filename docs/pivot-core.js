/* Pivot core — injects a native PivotTable into the ExcelJS output, sourced
   from the OUTPUT workbook's own "Worksheet" sheet (not the input file).

   ExcelJS cannot write pivot tables, so after writeBuffer() we patch the
   OOXML package: add pivotCacheDefinition + pivotCacheRecords + pivotTable
   parts, a PIVOT sheet, and the workbook/rels/content-type entries.

   Cache is built with consistent sharedItems (count == children), which is
   what makes WPS accept the field list and allow RefreshTable(). */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(root);
  else root.PIVOT = factory(root);
})(typeof self !== "undefined" ? self : this, function (root) {
  "use strict";

  var NCOLS = 24;
  var F_BULAN = 6, F_REMARKS = 23, F_POVAL = 14, F_ARRVAL = 20;
  var F_PNAME = 2;   /* kolom C = PRINCIPAL NAME */
  var MONTHS = ["Januari","Februari","Maret","April","Mei","Juni",
                "Juli","Agustus","September","Oktober","November","Desember"];
  var MONTHS_EN = ["January","February","March","April","May","June",
                   "July","August","September","October","November","December"];

  /* ------------------------------------------------------------ helpers */

  function esc(s) {
    return String(s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;")
      .replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function norm(v) {
    return String(v == null ? "" : v).replace(/\s+/g, " ").trim().toLowerCase();
  }

  function cellVal(cell) {
    if (!cell) return null;
    var v = cell.value;
    if (v == null) return null;
    if (typeof v === "object" && !(v instanceof Date)) {
      if (v.richText) return v.richText.map(function (t) { return t.text; }).join("");
      if (v.text != null) return v.text;
      if (v.result != null) return v.result;
      if (v.error) return null;
      if (v.formula != null && v.result == null) return null;
    }
    return v;
  }

  function isNum(v) { return typeof v === "number" && isFinite(v); }

  function isDate(v) { return v instanceof Date && !isNaN(v.getTime()); }

  function dateKey(d) {
    function p(n) { return (n < 10 ? "0" : "") + n; }
    return d.getUTCFullYear() + "-" + p(d.getUTCMonth() + 1) + "-" + p(d.getUTCDate()) +
           "T" + p(d.getUTCHours()) + ":" + p(d.getUTCMinutes()) + ":" + p(d.getUTCSeconds());
  }

  function colLetter(n) {
    var s = "";
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; }
    return s;
  }

  function getZip(opts) {
    if (opts && opts.JSZip) return opts.JSZip;
    if (typeof JSZip !== "undefined") return JSZip;
    if (root && root.JSZip) return root.JSZip;
    if (typeof require === "function") {
      try { return require("jszip"); } catch (e) {}
    }
    return null;
  }

  /* ------------------------------------------------------------ locate */

  function pickSheet(wb) {
    var found = null;
    wb.worksheets.forEach(function (s) { if (norm(s.name) === "worksheet") found = s; });
    if (found) return found;
    for (var i = wb.worksheets.length - 1; i >= 0; i--) {
      if (wb.worksheets[i].rowCount > 6) return wb.worksheets[i];
    }
    return wb.worksheets[0];
  }

  function locate(wb) {
    var ws = pickSheet(wb);
    var hr = 5, r, c;
    for (r = 1; r <= Math.min(ws.rowCount, 25); r++) {
      var seen = {};
      for (c = 1; c <= Math.min(ws.columnCount, 40); c++) {
        seen[norm(cellVal(ws.getRow(r).getCell(c)))] = 1;
      }
      if (seen["po number"] && seen["no"]) { hr = r; break; }
    }

    var poCol = 5;
    for (c = 1; c <= Math.min(ws.columnCount, 40); c++) {
      if (norm(cellVal(ws.getRow(hr).getCell(c))) === "po number") { poCol = c; break; }
    }

    var first = hr + 1, last = hr;
    for (r = hr + 1; r <= ws.rowCount; r++) {
      var v = cellVal(ws.getRow(r).getCell(poCol));
      if (v != null && String(v).trim() !== "") last = r;
    }
    while (first <= last) {
      var fv = cellVal(ws.getRow(first).getCell(poCol));
      if (fv != null && String(fv).trim() !== "") break;
      first++;
    }
    return { ws: ws, hr: hr, first: first, last: last, name: ws.name };
  }

  /* ------------------------------------------------------------ cache */

  function buildCache(ws, hr, first, last) {
    var headers = [], c;
    for (c = 1; c <= NCOLS; c++) {
      var h = cellVal(ws.getRow(hr).getCell(c));
      headers.push(h == null ? "" : String(h));
    }

    var rows = [];
    for (var r = first; r <= last; r++) {
      var row = [];
      for (c = 1; c <= NCOLS; c++) row.push(cellVal(ws.getRow(r).getCell(c)));
      rows.push(row);
    }

    /* Principal kosong tetap ikut jadi dimensi supaya total per bulan utuh
       (kalau dibuang, subtotal bulan tidak akan sama dengan jumlah baris). */
    for (var pr = 0; pr < rows.length; pr++) {
      var pvp = rows[pr][F_PNAME];
      if (pvp == null || String(pvp).trim() === "") rows[pr][F_PNAME] = "(blank)";
      else rows[pr][F_PNAME] = String(pvp).trim();
    }

    var kinds = [], shared = [];
    for (c = 0; c < NCOLS; c++) {
      var present = [];
      for (var i = 0; i < rows.length; i++) {
        var v = rows[i][c];
        if (v != null && v !== "") present.push(v);
      }
      var kind;
      if (present.length && present.every(isDate)) kind = "date";
      else if (present.length && present.every(isNum)) kind = "num";
      else kind = "str";
      kinds.push(kind);

      var idx = {}, list = [];
      for (var j = 0; j < present.length; j++) {
        var pv = present[j];
        var key = kind === "date" ? dateKey(pv) : (kind === "num" ? Number(pv) : String(pv));
        var kk = String(key);
        if (!(kk in idx)) { idx[kk] = list.length; list.push(key); }
      }
      shared.push(list);
    }

    function keyOf(c, v) {
      if (kinds[c] === "date") return dateKey(v);
      if (kinds[c] === "num") return Number(v);
      return String(v);
    }

    var maps = shared.map(function (list) {
      var m = {};
      for (var i = 0; i < list.length; i++) m[String(list[i])] = i;
      return m;
    });

    return { headers: headers, rows: rows, kinds: kinds, shared: shared, maps: maps, keyOf: keyOf };
  }

  function cacheFieldsXml(cache) {
    var out = [];
    for (var c = 0; c < NCOLS; c++) {
      var name = esc(String(cache.headers[c]).replace(/\r\n/g, "\n").replace(/\n/g, "_x000a_"));
      var items = cache.shared[c];
      var kind = cache.kinds[c];

      if (kind === "num") {
        var ns = items.map(Number);
        var mn = ns.length ? Math.min.apply(null, ns) : 0;
        var mx = ns.length ? Math.max.apply(null, ns) : 0;
        var ints = ns.every(function (n) { return Math.floor(n) === n; });
        var body = ns.map(function (n) {
          return n === Math.floor(n) ? '<n v="' + n + '"/>' : '<n v="' + n + '"/>';
        }).join("");
        out.push('<cacheField name="' + name + '" numFmtId="0"><sharedItems containsSemiMixedTypes="0"' +
                 ' containsString="0" containsNumber="1"' + (ints ? ' containsInteger="1"' : "") +
                 ' minValue="' + mn + '" maxValue="' + mx + '" count="' + items.length + '">' +
                 body + '</sharedItems></cacheField>');
      } else if (kind === "date") {
        var dbody = items.map(function (k) { return '<d v="' + esc(k) + '"/>'; }).join("");
        out.push('<cacheField name="' + name + '" numFmtId="0"><sharedItems count="' + items.length + '">' +
                 dbody + '</sharedItems></cacheField>');
      } else {
        var sbody = items.map(function (k) { return '<s v="' + esc(k) + '"/>'; }).join("");
        out.push('<cacheField name="' + name + '" numFmtId="0"><sharedItems containsSemiMixedTypes="0"' +
                 ' containsString="1" count="' + items.length + '">' + sbody + '</sharedItems></cacheField>');
      }
    }
    return out.join("");
  }

  function cacheRecordsXml(cache) {
    var out = [];
    for (var r = 0; r < cache.rows.length; r++) {
      var row = cache.rows[r], cells = [];
      for (var c = 0; c < NCOLS; c++) {
        var v = row[c];
        if (v == null || v === "") { cells.push("<m/>"); continue; }
        var idx = cache.maps[c][String(cache.keyOf(c, v))];
        cells.push('<x v="' + (idx == null ? 0 : idx) + '"/>');
      }
      out.push("<r>" + cells.join("") + "</r>");
    }
    return out.join("");
  }

  /* ------------------------------------------------------------ layout */

  /* display order: chronological months, then Late / On Time */
  function monthOrder(cache) {
    var list = cache.shared[F_BULAN];
    var pos = list.map(function (v) {
      var i = MONTHS.indexOf(v);
      if (i < 0) i = MONTHS_EN.indexOf(v);
      return { v: v, i: i < 0 ? 999 : i, at: list.indexOf(v) };
    });
    pos.sort(function (a, b) { return a.i === b.i ? a.at - b.at : a.i - b.i; });
    return pos.map(function (x) { return x.at; });
  }

  function remarkOrder(cache) {
    var list = cache.shared[F_REMARKS];
    var late = list.indexOf("Late"), on = list.indexOf("On Time"), rest = [];
    for (var i = 0; i < list.length; i++) if (i !== late && i !== on) rest.push(i);
    var out = [];
    if (late >= 0) out.push(late);
    if (on >= 0) out.push(on);
    return out.concat(rest);
  }

  /* ------------------------------------------------------------ package */

  async function build(wb, buffer, opts) {
    opts = opts || {};
    var Zip = getZip(opts);
    if (!Zip) throw new Error("JSZip tidak tersedia.");

    var loc = locate(wb);
    if (loc.last < loc.first) throw new Error("Tidak ada baris data untuk pivot.");

    var cache = buildCache(loc.ws, loc.hr, loc.first, loc.last);
    var nM = cache.shared[F_BULAN].length;
    var nC = cache.shared[F_REMARKS].length;
    var nD = 2;
    if (!nM || !nC) throw new Error("Kolom Bulan/Remarks kosong.");

    var mOrder = monthOrder(cache);
    var rOrder = remarkOrder(cache);

    var mNames = mOrder.map(function (k) { return cache.shared[F_BULAN][k]; });
    var rNames = rOrder.map(function (k) { return cache.shared[F_REMARKS][k]; });

    /* ---- principal sebagai dimensi baris kedua -------------------------
       Kalau satu file berisi beberapa principal (mis. GABUNGAN.xlsx), pivot
       wajib memisahkannya. Kalau cuma satu principal, layout tetap seperti
       semula supaya file per-principal tidak berubah bentuk. */
    var pVals = cache.shared[F_PNAME].map(String);
    var pOrderVals = pVals.slice().sort(function (a, b) {
      return a.localeCompare(b, "id", { sensitivity: "base" });
    });
    var pItems = pOrderVals.map(function (v) { return pVals.indexOf(v); });
    var pPos = {};
    pOrderVals.forEach(function (v, i) { pPos[v] = i; });
    var nP = pOrderVals.length;
    var multiP = nP > 1;

    /* principal apa saja yang muncul di tiap bulan (urutan display) */
    var monthPrins = {};
    cache.rows.forEach(function (row) {
      var mv = row[F_BULAN], pv = row[F_PNAME];
      if (mv == null || mv === "") return;
      var pk = (pv == null) ? "" : String(pv);
      if (!pk) return;
      var mk = String(mv);
      var arr = monthPrins[mk] || (monthPrins[mk] = []);
      if (arr.indexOf(pk) < 0) arr.push(pk);
    });
    Object.keys(monthPrins).forEach(function (mk) {
      monthPrins[mk].sort(function (a, b) { return pPos[a] - pPos[b]; });
    });

    var nPrinRows = 0;
    if (multiP) {
      Object.keys(monthPrins).forEach(function (mk) { nPrinRows += monthPrins[mk].length; });
    }

    /* pivotFields */
    var pf = [];
    for (var c = 0; c < NCOLS; c++) {
      if (c === F_BULAN) {
        var mi = mOrder.map(function (k) { return '<item x="' + k + '"/>'; }).join("");
        pf.push('<pivotField axis="axisRow" compact="0" showAll="0"><items count="' + (nM + 1) + '">' +
                mi + '<item t="default"/></items></pivotField>');
      } else if (c === F_PNAME && multiP) {
        /* principal jadi row field kedua; urutan item = urutan cacheIndex
           sesuai urutan tampil (pItems), sama seperti yang WPS tulis sendiri. */
        var pi = pItems.map(function (k) { return '<item x="' + k + '"/>'; }).join("");
        pf.push('<pivotField axis="axisRow" compact="0" showAll="0"><items count="' + (nP + 1) + '">' +
                pi + '<item t="default"/></items></pivotField>');
      } else if (c === F_REMARKS) {
        var ri = rOrder.map(function (k) { return '<item x="' + k + '"/>'; }).join("");
        pf.push('<pivotField axis="axisCol" compact="0" showAll="0"><items count="' + (nC + 1) + '">' +
                ri + '<item t="default"/></items></pivotField>');
      } else if (c === F_POVAL || c === F_ARRVAL) {
        pf.push('<pivotField dataField="1" numFmtId="3" compact="0" showAll="0"/>');
      } else {
        pf.push('<pivotField compact="0" showAll="0"/>');
      }
    }

    /* ---- layout baris: bulan (subtotal) lalu sub-baris principal ---- */
    var ZERO = { latePO: 0, lateArr: 0, onPO: 0, onArr: 0 };
    var layout = [];
    var rCursor = 6;
    mNames.forEach(function (mname) {
      layout.push({ kind: "month", month: mname, row: rCursor++ });
      if (multiP) {
        (monthPrins[mname] || []).forEach(function (p) {
          layout.push({ kind: "prin", month: mname, prin: p, row: rCursor++ });
        });
      }
    });
    var gtRow = rCursor;

    /* rowItems: posisi item di dalam pivotField.items */
    var rowItems = [];
    mNames.forEach(function (mname, mi) {
      rowItems.push(mi === 0 ? "<i><x/></i>" : '<i><x v="' + mi + '"/></i>');
      if (multiP) {
        (monthPrins[mname] || []).forEach(function (p) {
          /* r="1" = ulangi level bulan, lalu set item principal.
             Bentuk ini yang dipakai WPS sendiri untuk pivot 2 level. */
          rowItems.push('<i r="1"><x v="' + pPos[p] + '"/></i>');
        });
      }
    });
    rowItems.push('<i t="grand"><x/></i>');

    /* colItems */
    var colItems = [];
    for (var d = 0; d < nD; d++) {
      for (var cc2 = 0; cc2 < nC; cc2++) {
        if (d === 0 && cc2 === 0) colItems.push("<i><x/><x/></i>");
        else if (d === 0) colItems.push('<i r="1"><x v="' + cc2 + '"/></i>');
        else if (cc2 === 0) colItems.push('<i i="1"><x v="' + d + '"/><x/></i>');
        else colItems.push('<i r="1" i="1"><x v="' + d + '"/></i>');
      }
    }
    for (var d2 = 0; d2 < nD; d2++) {
      colItems.push(d2 ? '<i t="grand"><x v="' + d2 + '"/></i>' : '<i t="grand"><x/></i>');
    }

    /* ---- kolom sheet PIVOT (1-based) -----------------------------------
       single principal : A = Bulan, data mulai B
       multi  principal : A = Bulan, B = PRINCIPAL NAME, data mulai C
       WPS menambah satu kolom label saat rowFields = 2, jadi blok % wajib
       ikut digeser — kalau tidak, refresh pivot menimpa %Inbound. */
    var dataAnchor = 2 + (multiP ? 1 : 0);
    var totPoCol = dataAnchor + nD * nC;
    var totArrCol = totPoCol + 1;
    var pctCol1 = totArrCol + 1, pctCol2 = pctCol1 + 1;
    var onIdxCol = rNames.indexOf("On Time");
    var onArrCol = onIdxCol >= 0 ? (dataAnchor + nC + onIdxCol) : (totArrCol - 1);

    /* location = A3 : kolom data terakhir (bukan kolom %), baris terakhir =
       baris Grand Total dari `layout` supaya cocok saat ada sub-baris. */
    var ref = "A3:" + colLetter(totArrCol) + gtRow;

    /* ---- agregat: dipakai untuk mengisi sel pivot secara langsung ----
       WPS tidak menjalankan refreshOnLoad seperti Excel, jadi kalau sel
       tidak ditulis, sheet PIVOT tampil kosong sampai di-refresh manual.
       agg  = per bulan (subtotal), aggP = per bulan per principal. */
    var agg = {}, aggP = {};
    function bump(box, rv, po, av) {
      if (String(rv) === "Late") { box.latePO += po; box.lateArr += av; }
      else { box.onPO += po; box.onArr += av; }
    }
    cache.rows.forEach(function (row) {
      var mv = row[F_BULAN], rv = row[F_REMARKS], pv = row[F_PNAME];
      if (mv == null || mv === "") return;
      var mk = String(mv);
      var po = Number(row[F_POVAL]) || 0;
      var av = Number(row[F_ARRVAL]) || 0;
      var a = agg[mk] || (agg[mk] = { latePO: 0, lateArr: 0, onPO: 0, onArr: 0 });
      bump(a, rv, po, av);
      if (multiP) {
        var pm = aggP[mk] || (aggP[mk] = {});
        var pk = String(pv == null ? "" : pv);
        var b = pm[pk] || (pm[pk] = { latePO: 0, lateArr: 0, onPO: 0, onArr: 0 });
        bump(b, rv, po, av);
      }
    });

    /* NUMSTYLE / PCTSTYLE diisi setelah styles.xml dipatch */
    var NUMSTYLE = 0, PCTSTYLE = 0;

    function cellTxt(col, row, text) {
      return '<c r="' + colLetter(col) + row + '" t="inlineStr"><is><t>' +
             esc(text) + '</t></is></c>';
    }

    function cellNum(col, row, val) {
      var n = Number(val);
      if (!isFinite(n)) n = 0;
      return '<c r="' + colLetter(col) + row + '" s="' + NUMSTYLE + '"><v>' + n + '</v></c>';
    }

    /* sel persen ditulis sebagai RUMUS hidup (bukan angka mati) supaya
       sumbernya bisa ditelusuri: %Inbound = Total Arrival / Total PO,
       %OTIF = Arrival On Time / Total PO. Nilai cache tetap ikut ditulis
       agar langsung tampil tanpa perlu recalc. */
    function cellPctF(col, row, formula, cached) {
      var n = Number(cached);
      if (!isFinite(n)) n = 0;
      return '<c r="' + colLetter(col) + row + '" s="' + PCTSTYLE + '">' +
             '<f>' + formula + '</f><v>' + n + '</v></c>';
    }

    function buildPivotSheetData() {
      var rows = [];

      /* header: caption "Values" / "Remarks" mengikuti posisi data */
      rows.push('<row r="3">' +
        cellTxt(dataAnchor, 3, "Values") +
        cellTxt(dataAnchor + 1, 3, "Remarks") + '</row>');

      rows.push('<row r="4">' +
        cellTxt(dataAnchor, 4, "Sum of PO VALUE") +
        cellTxt(dataAnchor + nC, 4, "Sum of ARRIVAL VALUE") +
        cellTxt(totPoCol, 4, "Total Sum of PO VALUE") +
        cellTxt(totArrCol, 4, "Total Sum of ARRIVAL VALUE") + '</row>');

      var r5 = cellTxt(1, 5, "Bulan");
      if (multiP) r5 += cellTxt(2, 5, "PRINCIPAL NAME");
      for (var d0 = 0; d0 < nD; d0++) {
        for (var c0 = 0; c0 < nC; c0++) {
          r5 += cellTxt(dataAnchor + d0 * nC + c0, 5, rNames[c0] || "");
        }
      }
      r5 += cellTxt(pctCol1, 5, "%Inbound");
      r5 += cellTxt(pctCol2, 5, "%OTIF");
      rows.push('<row r="5">' + r5 + '</row>');

      /* satu baris = satu entri layout (bulan subtotal / principal) */
      function writeStat(r, label, prinLabel, a) {
        var xml = cellTxt(1, r, label);
        if (multiP) xml += cellTxt(2, r, prinLabel || "");
        for (var d = 0; d < nD; d++) {
          for (var c = 0; c < nC; c++) {
            var late = (rNames[c] === "Late");
            var v = d === 0 ? (late ? a.latePO : a.onPO)
                            : (late ? a.lateArr : a.onArr);
            xml += cellNum(dataAnchor + d * nC + c, r, v);
          }
        }
        var totPO = a.latePO + a.onPO, totArr = a.lateArr + a.onArr;
        xml += cellNum(totPoCol, r, totPO);
        xml += cellNum(totArrCol, r, totArr);
        xml += cellPctF(pctCol1, r,
          colLetter(totArrCol) + r + "/" + colLetter(totPoCol) + r,
          totPO ? totArr / totPO : 0);
        xml += cellPctF(pctCol2, r,
          colLetter(onArrCol) + r + "/" + colLetter(totPoCol) + r,
          totPO ? a.onArr / totPO : 0);
        rows.push('<row r="' + r + '">' + xml + '</row>');
      }

      var g = { latePO: 0, lateArr: 0, onPO: 0, onArr: 0 };
      layout.forEach(function (it) {
        if (it.kind === "month") {
          var a = agg[it.month] || ZERO;
          writeStat(it.row, it.month, "", a);
          g.latePO += a.latePO; g.lateArr += a.lateArr;
          g.onPO += a.onPO; g.onArr += a.onArr;
        } else {
          var pm = (aggP[it.month] || {})[it.prin] || ZERO;
          writeStat(it.row, "", it.prin, pm);
        }
      });

      var gt = g.latePO + g.onPO, gta = g.lateArr + g.onArr;
      var gx = cellTxt(1, gtRow, "Grand Total");
      for (var dg = 0; dg < nD; dg++) {
        for (var cg = 0; cg < nC; cg++) {
          var lateG = (rNames[cg] === "Late");
          var vg = dg === 0 ? (lateG ? g.latePO : g.onPO)
                            : (lateG ? g.lateArr : g.onArr);
          gx += cellNum(dataAnchor + dg * nC + cg, gtRow, vg);
        }
      }
      gx += cellNum(totPoCol, gtRow, gt);
      gx += cellNum(totArrCol, gtRow, gta);
      gx += cellPctF(pctCol1, gtRow,
        colLetter(totArrCol) + gtRow + "/" + colLetter(totPoCol) + gtRow,
        gt ? gta / gt : 0);
      gx += cellPctF(pctCol2, gtRow,
        colLetter(onArrCol) + gtRow + "/" + colLetter(totPoCol) + gtRow,
        gt ? g.onArr / gt : 0);
      rows.push('<row r="' + gtRow + '">' + gx + '</row>');

      return '<sheetData>' + rows.join("") + '</sheetData>';
    }

    var cacheDef =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
      ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"' +
      ' refreshedBy="Generator" createdVersion="4" refreshedVersion="4" minRefreshableVersion="3"' +
      ' recordCount="' + cache.rows.length + '" upgradeOnRefresh="1">' +
      '<cacheSource type="worksheet"><worksheetSource ref="A' + loc.hr + ':X' + loc.last +
      '" sheet="' + esc(loc.name) + '"/></cacheSource>' +
      '<cacheFields count="' + NCOLS + '">' + cacheFieldsXml(cache) + "</cacheFields>" +
      "</pivotCacheDefinition>";

    var cacheRecords =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
      ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" count="' +
      cache.rows.length + '">' + cacheRecordsXml(cache) + "</pivotCacheRecords>";

    var pivotTable =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
      ' name="PivotTable1" cacheId="0" dataCaption="Values" applyNumberFormats="1"' +
      ' applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0"' +
      ' applyAlignmentFormats="0" applyWidthHeightFormats="1" createdVersion="4"' +
      ' updatedVersion="4" minRefreshableVersion="3" refreshOnLoad="1" itemPrintTitles="1"' +
      ' compact="0" compactData="0" outline="1" outlineData="1" multipleFieldFilters="0">' +
      '<location ref="' + ref + '" firstHeaderRow="1" firstDataRow="3" firstDataCol="1"/>' +
      '<pivotFields count="' + NCOLS + '">' + pf.join("") + "</pivotFields>" +
      '<rowFields count="' + (multiP ? 2 : 1) + '"><field x="' + F_BULAN + '"/>' +
      (multiP ? '<field x="' + F_PNAME + '"/>' : '') + '</rowFields>' +
      '<rowItems count="' + rowItems.length + '">' + rowItems.join("") + "</rowItems>" +
      '<colFields count="2"><field x="-2"/><field x="' + F_REMARKS + '"/></colFields>' +
      '<colItems count="' + colItems.length + '">' + colItems.join("") + "</colItems>" +
      '<dataFields count="2">' +
      '<dataField name="Sum of PO VALUE" fld="' + F_POVAL + '" numFmtId="3" baseField="0" baseItem="0"/>' +
      '<dataField name="Sum of ARRIVAL VALUE" fld="' + F_ARRVAL + '" numFmtId="3" baseField="0" baseItem="0"/>' +
      "</dataFields>" +
      '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1"' +
      ' showLastColumn="1"/></pivotTableDefinition>';

    /* lebar kolom: angka 12 digit wajib muat, kalau tidak WPS menampilkan
       notasi ilmiah (1,50659E+11) */
    var colsXml = '<cols>';
    colsXml += '<col min="1" max="1" width="24" customWidth="1"/>';
    for (var cw = 2; cw <= pctCol2; cw++) {
      colsXml += '<col min="' + cw + '" max="' + cw + '" width="26" customWidth="1"/>';
    }
    colsXml += '</cols>';

    /* pivotSheet dibangun setelah styles.xml dipatch (butuh indeks xf nyata) */

    /* tambah cellXfs baru di styles.xml: #,##0 untuk nominal, 0.00% untuk rasio */
    function addXfStyle(xml, numFmtId) {
      var mCnt = xml.match(/<cellXfs count="(\d+)"/);
      if (!mCnt) return { xml: xml, idx: 0 };
      var idx = parseInt(mCnt[1], 10);
      var xf = '<xf numFmtId="' + numFmtId + '" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>';
      xml = xml.replace("</cellXfs>", xf + "</cellXfs>");
      xml = xml.replace(/<cellXfs count="\d+"/, '<cellXfs count="' + (idx + 1) + '"');
      return { xml: xml, idx: idx };
    }

    function buildSheetXml() {
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<dimension ref="A3:' + colLetter(pctCol2) + gtRow + '"/>' +
        '<sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="15"/>' + colsXml +
        buildPivotSheetData() + '</worksheet>';
    }

    var cacheRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords"' +
      ' Target="pivotCacheRecords1.xml"/></Relationships>';

    var ptRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition"' +
      ' Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>';

    var sheetRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"' +
      ' Target="../pivotTables/pivotTable1.xml"/></Relationships>';

    var zip = await Zip.loadAsync(buffer);
    var wbFile = zip.file("xl/workbook.xml");
    var relsFile = zip.file("xl/_rels/workbook.xml.rels");
    var ctFile = zip.file("[Content_Types].xml");
    if (!wbFile || !relsFile || !ctFile) throw new Error("Struktur workbook tidak lengkap.");

    var wbxml = await wbFile.async("string");
    var wbrels = await relsFile.async("string");
    var ctypes = await ctFile.async("string");

    /* styles.xml: tambah 2 xf supaya sel PIVOT bisa tampil #,##0 dan 0.00%
       tanpa bergantung pada lebar kolom (WPS memakai notasi ilmiah kalau
       kolom sempit dan format General). */
    var stylesFile = zip.file("xl/styles.xml");
    var styles = stylesFile ? await stylesFile.async("string") : null;
    if (styles) {
      var nst = addXfStyle(styles, 3);            /* builtin #,##0 */
      styles = nst.xml; NUMSTYLE = nst.idx;
      var pst = addXfStyle(styles, 10);           /* builtin 0.00% */
      styles = pst.xml; PCTSTYLE = pst.idx;
    }

    /* sheet PIVOT dibangun sekarang karena butuh NUMSTYLE/PCTSTYLE nyata */
    var pivotSheet = buildSheetXml();

    var used = [], m;
    var re = /Id="rId(\d+)"/g;
    while ((m = re.exec(wbrels))) used.push(+m[1]);
    var nextId = used.length ? Math.max.apply(null, used) + 1 : 1;
    var sheetRid = "rId" + nextId;
    var cacheRid = "rId" + (nextId + 1);

    var sids = [], re2 = /sheetId="(\d+)"/g;
    while ((m = re2.exec(wbxml))) sids.push(+m[1]);
    var sheetId = sids.length ? Math.max.apply(null, sids) + 1 : 1;

    var sheetPath = "xl/worksheets/sheetPivot.xml";

    wbxml = wbxml.replace("</sheets>",
      '<sheet name="PIVOT" sheetId="' + sheetId + '" r:id="' + sheetRid + '"/></sheets>');

    if (wbxml.indexOf("<pivotCaches>") < 0) {
      var pc = '<pivotCaches><pivotCache cacheId="0" r:id="' + cacheRid + '"/></pivotCaches>';
      if (/<calcPr[^>]*\/>/.test(wbxml)) {
        wbxml = wbxml.replace(/<calcPr([^>]*)\/>/, "<calcPr$1/>" + pc);
      }
      if (wbxml.indexOf("<pivotCaches>") < 0) {
        wbxml = wbxml.replace("</workbook>", pc + "</workbook>");
      }
    }

    wbrels = wbrels.replace("</Relationships>",
      '<Relationship Id="' + sheetRid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"' +
      ' Target="worksheets/sheetPivot.xml"/>' +
      '<Relationship Id="' + cacheRid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition"' +
      ' Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>');

    [
      ["/xl/worksheets/sheetPivot.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"],
      ["/xl/pivotTables/pivotTable1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"],
      ["/xl/pivotCache/pivotCacheDefinition1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"],
      ["/xl/pivotCache/pivotCacheRecords1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"]
    ].forEach(function (p) {
      if (ctypes.indexOf(p[0]) < 0) {
        ctypes = ctypes.replace("</Types>", '<Override PartName="' + p[0] + '" ContentType="' + p[1] + '"/></Types>');
      }
    });

    /* ---- hapus sheet SUMMARY ----
       Isinya identik dengan sheet PIVOT (Bulan x Remarks -> Sum PO / Sum
       Arrival + %Inbound / %OTIF), jadi tinggal satu rekap. Dilakukan di
       level paket OOXML karena ExcelJS sudah tidak dipakai setelah
       writeBuffer(). Kalau injeksi pivot gagal, fungsi ini tidak pernah
       sampai sini, jadi SUMMARY tetap ada sebagai fallback. */
    var sumTag = (wbxml.match(/<sheet\b[^>]*name="SUMMARY"[^>]*\/>/i) || [])[0];
    if (sumTag) {
      var sumRidM = sumTag.match(/r:id="([^"]+)"/);
      wbxml = wbxml.replace(sumTag, "");

      if (sumRidM) {
        var sumRid = sumRidM[1];
        var relTags = wbrels.match(/<Relationship\b[^>]*\/>/g) || [];
        for (var rt = 0; rt < relTags.length; rt++) {
          if (relTags[rt].indexOf('Id="' + sumRid + '"') < 0) continue;
          var tgM = relTags[rt].match(/Target="([^"]+)"/);
          wbrels = wbrels.replace(relTags[rt], "");

          if (tgM) {
            var target = tgM[1].replace(/^\.\//, "");
            var partPath = target.charAt(0) === "/" ? target.slice(1) : "xl/" + target;
            var relsPath = partPath.replace(/([^/]+)$/, "_rels/$1.rels");

            try { if (zip.file(partPath)) zip.remove(partPath); } catch (e) {}
            try { if (zip.file(relsPath)) zip.remove(relsPath); } catch (e) {}

            var escPath = partPath.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
            ctypes = ctypes.replace(
              new RegExp('<Override\\s+PartName="/' + escPath + '"[^>]*/>', "i"), "");
          }
          break;
        }
      }
    }

    /* docProps/app.xml masih mendaftar sheet lama (SUMMARY) di TitlesOfParts.
       Tulis ulang daftarnya dari workbook.xml yang sudah final supaya
       properti file tidak menyebut sheet yang sudah dihapus. */
    var appFile = zip.file("docProps/app.xml");
    if (appFile) {
      var appxml = await appFile.async("string");
      var sheetNames = [], sn, sre = /<sheet\b[^>]*\bname="([^"]*)"/g;
      while ((sn = sre.exec(wbxml))) sheetNames.push(sn[1]);
      if (sheetNames.length) {
        var parts = sheetNames.map(function (n) {
          return "<vt:lpstr>" + esc(n) + "</vt:lpstr>";
        }).join("");
        appxml = appxml.replace(/<TitlesOfParts>[\s\S]*?<\/TitlesOfParts>/,
          '<TitlesOfParts><vt:vector size="' + sheetNames.length + '" baseType="lpstr">' +
          parts + "</vt:vector></TitlesOfParts>");
        appxml = appxml.replace(/(<vt:variant><vt:i4>)\d+(<\/vt:i4><\/vt:variant>)/,
          "$1" + sheetNames.length + "$2");
        zip.file("docProps/app.xml", appxml);
      }
    }

    zip.file("xl/workbook.xml", wbxml);
    zip.file("xl/_rels/workbook.xml.rels", wbrels);
    zip.file("[Content_Types].xml", ctypes);
    if (styles) zip.file("xl/styles.xml", styles);
    zip.file(sheetPath, pivotSheet);
    zip.file("xl/worksheets/_rels/sheetPivot.xml.rels", sheetRels);
    zip.file("xl/pivotTables/pivotTable1.xml", pivotTable);
    zip.file("xl/pivotTables/_rels/pivotTable1.xml.rels", ptRels);
    zip.file("xl/pivotCache/pivotCacheDefinition1.xml", cacheDef);
    zip.file("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", cacheRels);
    zip.file("xl/pivotCache/pivotCacheRecords1.xml", cacheRecords);

    var out = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    return out;
  }

  return { build: build };
});
