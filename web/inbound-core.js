/* Inbound core — browser-side generator (ExcelJS).
   Reads "Report PO Line vs Arrival", inserts the Bulan column at G
   (source columns G..T shift to H..U), appends V/W/X with live formulas,
   and writes a SUMMARY sheet mirroring the pivot layout.
   Everything runs in the browser; no server, no Excel needed. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.INBOUND = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var MONTH_ID = ["Januari","Februari","Maret","April","Mei","Juni",
                  "Juli","Agustus","September","Oktober","November","Desember"];
  var MONTH_EN = ["January","February","March","April","May","June",
                  "July","August","September","October","November","December"];
  var MONTH_SHORT = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];

  var NUMACC = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)';
  var DATEFMT = "yyyy-mm-dd";
  var HEAD_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" }, bgColor: { argb: "FFFFF2CC" } };
  var THIN = { style: "thin", color: { argb: "FF000000" } };
  var THIN_GREY = { style: "thin", color: { argb: "FFBFBFBF" } };
  var BOX = { left: THIN, right: THIN, top: THIN, bottom: THIN };
  var BOX_GREY = { left: THIN_GREY, right: THIN_GREY, top: THIN_GREY, bottom: THIN_GREY };
  var CENTER = { horizontal: "center", vertical: "middle", wrapText: true };

  var SHORT = { PE3: "muncul mekar", PF5: "heonz", PG1: "industri jamu", P71: "ultra sakti" };

  /* ------------------------------------------------------------ helpers */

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
    }
    return v;
  }

  function parseDate(v) {
    if (v == null || v === "") return null;
    if (v instanceof Date) {
      return isNaN(v.getTime()) ? null
        : new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()));
    }
    if (typeof v === "number") {
      var ms = Math.round((v - 25569) * 86400000);
      var d = new Date(ms);
      return isNaN(d.getTime()) ? null
        : new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
    }
    var s = String(v).trim();
    var m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
    if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    m = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/);
    if (m) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
    return null;
  }

  function num(v) {
    if (v == null || v === "") return 0;
    if (typeof v === "number") return v;
    var n = parseFloat(String(v).replace(/[^\d.\-]/g, ""));
    return isNaN(n) ? 0 : n;
  }

  function addDays(d, n) {
    return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate() + n));
  }

  function dayDiff(a, b) {
    return Math.round((Date.UTC(a.getUTCFullYear(), a.getUTCMonth(), a.getUTCDate()) -
                       Date.UTC(b.getUTCFullYear(), b.getUTCMonth(), b.getUTCDate())) / 86400000);
  }

  function colLetter(n) {
    var s = "";
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; }
    return s;
  }

  function shiftRange(range, from, by) {
    var m = range.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
    if (!m) return range;
    var c1 = lettersToCol(m[1]), c2 = lettersToCol(m[3]);
    if (c1 >= from) c1 += by;
    if (c2 >= from) c2 += by;
    return colLetter(c1) + m[2] + ":" + colLetter(c2) + m[4];
  }

  function lettersToCol(s) {
    var n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
    return n;
  }

  function clone(o) { return o == null ? o : JSON.parse(JSON.stringify(o)); }

  function pickSheet(wb) {
    var found = null;
    wb.worksheets.forEach(function (s) { if (norm(s.name) === "worksheet") found = s; });
    if (found) return found;
    for (var i = wb.worksheets.length - 1; i >= 0; i--) {
      if (wb.worksheets[i].rowCount > 6) return wb.worksheets[i];
    }
    return wb.worksheets[0];
  }

  /* ------------------------------------------------------------ parse */

  function parse(wb) {
    var ws = pickSheet(wb);
    var hrow = 5, r, c;

    for (r = 1; r <= Math.min(ws.rowCount, 25); r++) {
      var vals = [];
      for (c = 1; c <= Math.min(ws.columnCount, 40); c++) vals.push(norm(cellVal(ws.getRow(r).getCell(c))));
      if (vals.indexOf("po number") >= 0 && vals.indexOf("no") >= 0) { hrow = r; break; }
    }

    var heads = {};
    for (c = 1; c <= Math.min(ws.columnCount, 40); c++) {
      heads[c] = norm(cellVal(ws.getRow(hrow).getCell(c)));
    }

    var poCol = 5, valueCols = {};
    for (c in heads) {
      if (heads[c] === "po number") poCol = +c;
      if (heads[c] === "po value") valueCols.po = +c;
      if (heads[c] === "arrival value") valueCols.arr = +c;
      if (heads[c] === "planned receipt date") valueCols.plan = +c;
      if (heads[c] === "arrival date") valueCols.arrDate = +c;
      if (heads[c] === "po date") valueCols.poDate = +c;
      if (heads[c] === "principal name") valueCols.pname = +c;
      if (heads[c] === "principal code") valueCols.pcode = +c;
    }

    var first = hrow + 1, last = hrow;
    for (r = hrow + 1; r <= ws.rowCount; r++) {
      if (cellVal(ws.getRow(r).getCell(poCol)) != null &&
          String(cellVal(ws.getRow(r).getCell(poCol))).trim() !== "") last = r;
    }
    while (first <= last && (cellVal(ws.getRow(first).getCell(poCol)) == null ||
           String(cellVal(ws.getRow(first).getCell(poCol))).trim() === "")) first++;

    return { ws: ws, hrow: hrow, first: first, last: last, cols: valueCols };
  }

  /* ------------------------------------------------------------ build */

  function build(wb, lang) {
    lang = lang === "en" ? "en" : "id";
    var months = lang === "en" ? MONTH_EN : MONTH_ID;
    var p = parse(wb), ws = p.ws, hr = p.hrow, first = p.first, last = p.last;
    if (last < first) throw new Error("Tidak ada baris data PO di file ini.");

    var merges = [];
    try { merges = (ws.model && ws.model.merges ? ws.model.merges.slice() : []); } catch (e) { merges = []; }

    var rows = [];

    /* 1. sisip kolom Bulan di G */
    ws.spliceColumns(7, 0, []);
    merges.forEach(function (range) { try { ws.mergeCells(shiftRange(range, 7, 1)); } catch (e) {} });
    ws.getColumn(7).width = 13.71;

    var headStyle = null;
    try { headStyle = clone(ws.getRow(hr).getCell(6).style); } catch (e) { headStyle = null; }

    var gh = ws.getRow(hr).getCell(7);
    gh.value = "Bulan";
    gh.style = headStyle || { font: { name: "Calibri", size: 11, bold: true }, fill: clone(HEAD_FILL), border: clone(BOX), alignment: clone(CENTER) };
    if (!gh.style.font) gh.style.font = { name: "Calibri", size: 11, bold: true };

    /* 2. Bulan dari tanggal PO (setelah sisip, PO DATE = J) */
    var poDateCol = (p.cols.poDate || 9) >= 7 ? (p.cols.poDate || 9) + 1 : (p.cols.poDate || 9);
    var planCol = (p.cols.plan || 15) >= 7 ? (p.cols.plan || 15) + 1 : (p.cols.plan || 15);
    var arrDateCol = (p.cols.arrDate || 18) >= 7 ? (p.cols.arrDate || 18) + 1 : (p.cols.arrDate || 18);
    var poValCol = (p.cols.po || 14) >= 7 ? (p.cols.po || 14) + 1 : (p.cols.po || 14);
    var arrValCol = (p.cols.arr || 20) >= 7 ? (p.cols.arr || 20) + 1 : (p.cols.arr || 20);

    var r;
    for (r = first; r <= last; r++) {
      var d = parseDate(cellVal(ws.getRow(r).getCell(poDateCol)));
      var g = ws.getRow(r).getCell(7);
      g.value = d ? months[d.getUTCMonth()] : "";
      g.numFmt = "General";
      rows.push({
        row: r,
        month: d ? months[d.getUTCMonth()] : "",
        prin: String(cellVal(ws.getRow(r).getCell(3)) || "").trim(),
        plan: parseDate(cellVal(ws.getRow(r).getCell(planCol))),
        arr: parseDate(cellVal(ws.getRow(r).getCell(arrDateCol))),
        po: num(cellVal(ws.getRow(r).getCell(poValCol))),
        arrVal: num(cellVal(ws.getRow(r).getCell(arrValCol)))
      });
    }

    /* 3. kolom V/W/X */
    var extra = [
      { col: 22, head: "Planned receipt + 7 hari", fmt: DATEFMT, wrap: true },
      { col: 23, head: "GAP", fmt: NUMACC, wrap: false },
      { col: 24, head: "Remarks", fmt: "General", wrap: false }
    ];
    extra.forEach(function (x) {
      var h = ws.getRow(hr).getCell(x.col);
      h.value = x.head;
      h.font = { name: "Calibri", size: 11, bold: false };
      h.fill = { type: "pattern", pattern: "none" };
      h.border = clone(BOX_GREY);
      h.alignment = { horizontal: "center", vertical: "middle", wrapText: x.wrap };
      h.numFmt = x.fmt;
      ws.getColumn(x.col).width = 11.14;
    });

    rows.forEach(function (x) {
      var R = x.row;
      var gap = (!x.plan || !x.arr) ? -1 : dayDiff(addDays(x.plan, 7), x.arr);
      var onTime = gap >= 0;

      var v = ws.getRow(R).getCell(22);
      v.value = x.plan
        ? { formula: "P" + R + "+7", result: addDays(x.plan, 7) }
        : { formula: 'IF(P' + R + '="","",P' + R + '+7)', result: null };
      v.numFmt = DATEFMT;

      var w = ws.getRow(R).getCell(23);
      w.value = { formula: "IF(S" + R + "=0,-1,V" + R + "-S" + R + ")", result: gap };
      w.numFmt = "General";

      var z = ws.getRow(R).getCell(24);
      z.value = { formula: 'IF(W' + R + '>=0,"On Time","Late")', result: onTime ? "On Time" : "Late" };
      z.numFmt = "General";
    });

    try { ws.rowCount = last; } catch (e) {}

    /* 4. ringkasan gaya pivot
       agg  = per bulan (subtotal), aggP = per bulan per principal supaya
       rekap di UI bisa menampilkan sub-baris seperti pivot native. */
    var monthsOrder = [], agg = {}, aggP = {};
    function addStat(box, onTime, po, av) {
      if (onTime) { box.onPO += po; box.onArr += av; }
      else { box.latePO += po; box.lateArr += av; }
    }
    rows.forEach(function (x) {
      if (!x.month) return;
      if (!agg[x.month]) { agg[x.month] = { latePO: 0, lateArr: 0, onPO: 0, onArr: 0 }; monthsOrder.push(x.month); }
      var onTime = !!(x.arr && x.plan && dayDiff(addDays(x.plan, 7), x.arr) >= 0);
      addStat(agg[x.month], onTime, x.po, x.arrVal);

      var pk = String(x.prin || "").trim();
      if (!pk) return;
      var pm = aggP[x.month] || (aggP[x.month] = {});
      var b = pm[pk] || (pm[pk] = { latePO: 0, lateArr: 0, onPO: 0, onArr: 0 });
      addStat(b, onTime, x.po, x.arrVal);
    });
    if (!monthsOrder.length) {
      rows.forEach(function (x) {
        if (!agg["-"]) { agg["-"] = { latePO: 0, lateArr: 0, onPO: 0, onArr: 0 }; monthsOrder.push("-"); }
      });
    }

    var cats = [];
    if (monthsOrder.some(function (m) { return agg[m].latePO || agg[m].lateArr; })) cats.push("Late");
    if (monthsOrder.some(function (m) { return agg[m].onPO || agg[m].onArr; })) cats.push("On Time");
    if (!cats.length) cats.push("On Time");

    var g = { latePO: 0, lateArr: 0, onPO: 0, onArr: 0 };
    monthsOrder.forEach(function (m) {
      g.latePO += agg[m].latePO; g.lateArr += agg[m].lateArr;
      g.onPO += agg[m].onPO; g.onArr += agg[m].onArr;
    });

    buildSummary(wb, ws.name, hr, first, last, monthsOrder, cats, agg, g,
                 rows, poValCol, arrValCol);

    try { wb.calcProperties.fullCalcOnLoad = true; } catch (e) {}

    /* daftar principal unik, urut sesuai kemunculan — dipakai untuk
       menandai file gabungan (lebih dari satu principal). */
    var principalList = [];
    rows.forEach(function (x) {
      var pv = String(x.prin || "").trim();
      if (pv && principalList.indexOf(pv) < 0) principalList.push(pv);
    });

    var totalPO = g.latePO + g.onPO, totalArr = g.lateArr + g.onArr;
    return {
      months: monthsOrder,
      nlines: rows.length,
      totalPO: totalPO,
      totalArr: totalArr,
      inbound: totalPO ? totalArr / totalPO : 0,
      otif: totalPO ? g.onArr / totalPO : 0,
      cats: cats,
      agg: agg,
      aggP: aggP,
      grand: g,
      principals: principalList,
      principal: principalOf(ws, hr, first),
      code: codeOf(ws, hr, first)
    };
  }

  function principalOf(ws, hr, first) {
    for (var r = first; r <= Math.min(first + 3, ws.rowCount); r++) {
      var v = cellVal(ws.getRow(r).getCell(3));
      if (v != null && String(v).trim()) return String(v).trim();
    }
    return "";
  }

  function codeOf(ws, hr, first) {
    for (var r = first; r <= Math.min(first + 3, ws.rowCount); r++) {
      var v = cellVal(ws.getRow(r).getCell(2));
      if (v != null && String(v).trim()) return String(v).trim().toUpperCase();
    }
    return "";
  }

  /* ------------------------------------------------------------ summary */

  function buildSummary(wb, wsName, hr, first, last, order, cats, agg, grand, rows, poCol, arrCol) {
    var old = null;
    wb.worksheets.forEach(function (s) { if (norm(s.name) === "summary") old = s; });
    if (old) wb.removeWorksheet(old.id);

    var sm = wb.addWorksheet("SUMMARY");
    try {
      var sheets = wb._sheets;
      var idx = sheets.indexOf(sm);
      if (idx > 0) { sheets.splice(idx, 1); sheets.unshift(sm); }
    } catch (e) {}

    var ncat = cats.length;
    var startCol = 2;
    var poFieldCol = startCol;
    var arrFieldCol = startCol + ncat;
    var totPoCol = arrFieldCol + ncat;
    var totArrCol = totPoCol + 1;
    var pctInCol = totArrCol + 1;
    var pctOtCol = pctInCol + 1;

    var q = "'" + String(wsName).replace(/'/g, "''") + "'!";
    function rng(col) {
      var L = colLetter(col);
      return q + "$" + L + "$" + (hr + 1) + ":$" + L + "$" + last;
    }
    var periodRange = rng(7), remRange = rng(24);

    function sumifs(valCol, cat, monthRef) {
      return "SUMIFS(" + rng(valCol) + "," + periodRange + "," + monthRef +
             "," + remRange + ',"' + cat + '")';
    }

    /* grand total: jangan pakai kriteria bulan — "Grand Total" bukan nama bulan,
       SUMIFS akan mengembalikan 0 di Excel maupun WPS. */
    function sumifsAll(valCol, cat) {
      return "SUMIFS(" + rng(valCol) + "," + remRange + ',"' + cat + '")';
    }

    /* header blok */
    var c;
    sm.getCell(3, 2).value = "Values";
    sm.getCell(3, 3).value = "Remarks";
    sm.getCell(4, poFieldCol).value = "Sum of PO VALUE";
    sm.getCell(4, arrFieldCol).value = "Sum of ARRIVAL VALUE";
    sm.getCell(4, totPoCol).value = "Total Sum of PO VALUE";
    sm.getCell(4, totArrCol).value = "Total Sum of ARRIVAL VALUE";
    sm.getCell(5, 1).value = "Bulan";
    for (var i = 0; i < ncat; i++) {
      sm.getCell(5, poFieldCol + i).value = cats[i];
      sm.getCell(5, arrFieldCol + i).value = cats[i];
    }
    sm.getCell(5, pctInCol).value = "%Inbound";
    sm.getCell(5, pctOtCol).value = "% OTIF";

    for (var rr = 3; rr <= 5; rr++) {
      for (c = 1; c <= pctOtCol; c++) {
        var cell = sm.getCell(rr, c);
        cell.border = clone(BOX_GREY);
        cell.alignment = { horizontal: "center", vertical: "middle" };
      }
    }
    [1, 2, 3, 4, 5].forEach(function (c2) { sm.getColumn(c2).width = [11.9, 23.3, 23.1, 28.9, 28.9][c2 - 1] || 20; });
    for (var cc = 6; cc <= pctOtCol; cc++) sm.getColumn(cc).width = 20;

    /* baris data */
    var r = 6;
    order.forEach(function (m) {
      var d = agg[m];
      sm.getCell(r, 1).value = m;
      var vals = [];
      cats.forEach(function (cat) {
        if (cat === "Late") vals.push({ po: d.latePO, arr: d.lateArr });
        else vals.push({ po: d.onPO, arr: d.onArr });
      });
      cats.forEach(function (cat, k) {
        var cp = sm.getCell(r, poFieldCol + k);
        cp.value = { formula: sumifs(poCol, cat, "$A" + r), result: vals[k].po };
        var ca = sm.getCell(r, arrFieldCol + k);
        ca.value = { formula: sumifs(arrCol, cat, "$A" + r), result: vals[k].arr };
      });
      var tp = vals.reduce(function (s, x) { return s + x.po; }, 0);
      var ta = vals.reduce(function (s, x) { return s + x.arr; }, 0);
      sm.getCell(r, totPoCol).value = { formula: colLetter(poFieldCol) + r + "+" + colLetter(poFieldCol + 1) + r, result: tp };
      sm.getCell(r, totArrCol).value = { formula: colLetter(arrFieldCol) + r + "+" + colLetter(arrFieldCol + 1) + r, result: ta };
      sm.getCell(r, pctInCol).value = { formula: colLetter(totArrCol) + r + "/" + colLetter(totPoCol) + r, result: tp ? ta / tp : 0 };
      var onIdx = cats.indexOf("On Time");
      var onCol = onIdx >= 0 ? arrFieldCol + onIdx : arrFieldCol + ncat - 1;
      sm.getCell(r, pctOtCol).value = { formula: colLetter(onCol) + r + "/" + colLetter(totPoCol) + r, result: tp ? vals[cats.indexOf("On Time") >= 0 ? onIdx : ncat - 1].arr / tp : 0 };
      r++;
    });

    /* grand total */
    sm.getCell(r, 1).value = "Grand Total";
    cats.forEach(function (cat, k) {
      var f = cat === "Late" ? { po: grand.latePO, arr: grand.lateArr } : { po: grand.onPO, arr: grand.onArr };
      var cp = sm.getCell(r, poFieldCol + k);
      cp.value = { formula: sumifsAll(poCol, cat), result: f.po };
      var ca = sm.getCell(r, arrFieldCol + k);
      ca.value = { formula: sumifsAll(arrCol, cat), result: f.arr };
    });
    var gtp = grand.latePO + grand.onPO, gta = grand.lateArr + grand.onArr;
    sm.getCell(r, totPoCol).value = { formula: colLetter(poFieldCol) + r + "+" + colLetter(poFieldCol + 1) + r, result: gtp };
    sm.getCell(r, totArrCol).value = { formula: colLetter(arrFieldCol) + r + "+" + colLetter(arrFieldCol + 1) + r, result: gta };
    sm.getCell(r, pctInCol).value = { formula: colLetter(totArrCol) + r + "/" + colLetter(totPoCol) + r, result: gtp ? gta / gtp : 0 };
    var onGrandCol = cats.indexOf("On Time") >= 0 ? arrFieldCol + cats.indexOf("On Time") : arrFieldCol + ncat - 1;
    sm.getCell(r, pctOtCol).value = { formula: colLetter(onGrandCol) + r + "/" + colLetter(totPoCol) + r, result: gtp ? grand.onArr / gtp : 0 };

    var lastSum = r;
    for (var x = 6; x <= lastSum; x++) {
      for (var y = 1; y <= pctOtCol; y++) {
        var cc2 = sm.getCell(x, y);
        cc2.border = clone(BOX_GREY);
        if (y === pctInCol || y === pctOtCol) {
          cc2.numFmt = "0%";
          cc2.alignment = { horizontal: "center" };
        } else if (y === 1) {
          cc2.alignment = { horizontal: "left" };
        } else {
          cc2.numFmt = NUMACC;
        }
      }
    }
    return sm;
  }

  /* ------------------------------------------------------------ naming */

  function cleanPrincipal(name) {
    return String(name || "").toLowerCase()
      .replace(/\bpt\.?\b/g, " ").replace(/\btbk\b/g, " ")
      .replace(/[^a-z0-9 ]+/g, " ").replace(/\s+/g, " ").trim();
  }

  function outName(fileName, stats) {
    var list = stats.principals || [];
    var multi = list.length > 1;
    var short = multi
      ? "gabungan"
      : (SHORT[String(stats.code || "").toUpperCase()] ||
         cleanPrincipal(stats.principal) || "principal");
    var month = stats.months && stats.months.length ? stats.months[0] : "Bln";
    var shortMonth = MONTH_SHORT[MONTH_ID.indexOf(month)] ||
                     MONTH_SHORT[MONTH_EN.indexOf(month)] || "Bln";
    return "Inbound " + short + " bln " + shortMonth + "26.xlsx";
  }

  return { build: build, outName: outName, MONTH_ID: MONTH_ID, MONTH_EN: MONTH_EN };
});
