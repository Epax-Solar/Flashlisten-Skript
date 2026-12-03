/*
  AIKO-Flashliste, ein Baustein für Shop-Skripte.
  In das Code-Feld einfügen, ohne <script>-Tags.
  Die Oberfläche entsteht nur, wenn die Seite #epax-flashliste enthält
  oder "flashlisten" im Pfad steht. Fotos und Excel bleiben im Browser.
*/
(function () {
  "use strict";

  function seiteAktiv() {
    if (document.getElementById("epax-flashliste")) return true;
    var pfad = ((location.pathname || "") + (location.hash || "")).toLowerCase();
    return pfad.indexOf("flashlisten") !== -1;
  }

  if (!seiteAktiv()) return;
  if (window.__epaxFlashlisteGestartet) return;
  window.__epaxFlashlisteGestartet = true;

  // Eingebaute ODS-Vorlage, 4015 Bytes, ohne Netz. Die Originaldatei bleibt unangetastet.
  var VORLAGE_ODS = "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";

  var CDN = {
    xlsx: "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",
    zxing: "https://cdn.jsdelivr.net/npm/@zxing/library@0.21.3/umd/index.min.js",
    tesseract: "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js"
  };
  var TESSDATA = {
    workerPath: "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/worker.min.js",
    corePath: "https://cdn.jsdelivr.net/npm/tesseract.js-core@5.1.1",
    langPath: "https://cdn.jsdelivr.net/npm/@tesseract.js-data/eng@1.0.0/4.0.0_best_int"
  };

  var SERIAL_RE = /^(?:(?:[A-Z]\d{7}|\d{8})[A-Z]\d{10}|[AK]\d{14})$/;
  var libsPromise = null;
  var workerPromise = null;
  var barcodeReader = null;

  function esc(value) {
    return String(value == null ? "" : value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function normalizeSerial(value) {
    return String(value == null ? "" : value).toUpperCase().replace(/[ \t\r\n\u00a0]/g, "");
  }

  function alnum(value) {
    return normalizeSerial(value).replace(/[^A-Z0-9]/g, "");
  }

  function isSerial(value) {
    return SERIAL_RE.test(value);
  }

  function looksLikeAttempt(value) {
    if (isSerial(value)) return true;
    if (value.indexOf("MM") >= 0 || value.indexOf("KG") >= 0 || value.indexOf("PCS") >= 0 || value.indexOf("EAN") >= 0) {
      return false;
    }
    var letters = 0;
    var digits = 0;
    for (var i = 0; i < value.length; i++) {
      var ch = value.charAt(i);
      if (ch >= "A" && ch <= "Z") letters += 1;
      else if (ch >= "0" && ch <= "9") digits += 1;
    }
    return value.length >= 14 && value.length <= 24 && letters >= 1 && letters <= 4 && digits >= 10;
  }

  function serialFromTexts(texts) {
    var parts = [];
    for (var i = 0; i < texts.length; i++) {
      var part = alnum(texts[i]);
      if (part) parts.push(part);
    }
    var raw = parts.join("");
    if (isSerial(raw)) return { serial: raw, raw: raw };
    for (var j = 0; j < parts.length; j++) {
      if (isSerial(parts[j])) return { serial: parts[j], raw: raw || parts[j] };
    }
    return { serial: null, raw: raw };
  }

  function median(nums) {
    if (!nums.length) return 0;
    var sorted = nums.slice().sort(function (a, b) { return a - b; });
    var mid = Math.floor(sorted.length / 2);
    if (sorted.length % 2) return sorted[mid];
    return (sorted[mid - 1] + sorted[mid]) / 2;
  }

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var existing = document.querySelector('script[data-epax-src="' + src + '"]');
      if (existing) {
        if (existing.getAttribute("data-epax-ready") === "1") resolve();
        else existing.addEventListener("load", function () { resolve(); }, { once: true });
        return;
      }
      var script = document.createElement("script");
      script.src = src;
      script.async = true;
      script.setAttribute("data-epax-src", src);
      script.onload = function () {
        script.setAttribute("data-epax-ready", "1");
        resolve();
      };
      script.onerror = function () {
        reject(new Error("Bibliothek nicht geladen: " + src));
      };
      document.head.appendChild(script);
    });
  }

  function libs() {
    if (!libsPromise) {
      libsPromise = Promise.all([
        loadScript(CDN.xlsx),
        loadScript(CDN.zxing),
        loadScript(CDN.tesseract)
      ]).then(function () {
        if (!window.XLSX || !window.ZXing || !window.Tesseract) {
          throw new Error("Eine Bibliothek hat sich nicht gemeldet. Die Seite blockiert vermutlich das CDN.");
        }
      });
    }
    return libsPromise;
  }

  function ocrWorker() {
    if (!workerPromise) {
      workerPromise = libs().then(function () {
        return window.Tesseract.createWorker("eng", 1, {
          workerPath: TESSDATA.workerPath,
          corePath: TESSDATA.corePath,
          langPath: TESSDATA.langPath
        });
      }).then(function (worker) {
        return worker.setParameters({
          tessedit_char_whitelist: "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789",
          tessedit_pageseg_mode: "11"
        }).then(function () { return worker; });
      });
    }
    return workerPromise;
  }

  function mount() {
    var host = document.getElementById("epax-flashliste");
    if (!host) {
      host = document.createElement("div");
      host.id = "epax-flashliste";
      var ziel = document.querySelector("#main") || document.body;
      ziel.insertBefore(host, ziel.firstChild);
    }
    if (!document.getElementById("epax-flashliste-style")) {
      var style = document.createElement("style");
      style.id = "epax-flashliste-style";
      style.textContent = [
        "#epax-flashliste{box-sizing:border-box;max-width:920px;margin:24px auto;padding:22px 22px 28px;",
        "background:#fff;color:#1c2430;border:1px solid #d5dbe3;border-radius:16px;",
        "font:16px/1.45 'Segoe UI',sans-serif;}",
        "#epax-flashliste *{box-sizing:border-box;}",
        "#epax-flashliste h1{font-size:28px;margin:0 0 8px;}",
        "#epax-flashliste h2{font-size:18px;margin:22px 0 8px;}",
        "#epax-flashliste p{margin:0 0 12px;}",
        "#epax-flashliste .hinweis{color:#526070;font-size:14px;}",
        "#epax-flashliste label{display:flex;flex-direction:column;gap:6px;font-weight:650;margin:12px 0;}",
        "#epax-flashliste input[type=file],#epax-flashliste input[type=text]{font:inherit;font-weight:400;padding:8px 10px;border:1px solid #c5ced8;border-radius:10px;background:#fff;color:#1c2430;}",
        "#epax-flashliste .paar{display:grid;grid-template-columns:1fr 1fr;gap:12px;}",
        "#epax-flashliste button{font:inherit;font-weight:700;background:#f57c00;color:#fff;border:0;border-radius:12px;padding:12px 18px;cursor:pointer;}",
        "#epax-flashliste button:disabled{opacity:.55;cursor:wait;}",
        "#epax-flashliste .fehler{background:#fde8e8;color:#8d1d1d;padding:10px 12px;border-radius:10px;}",
        "#epax-flashliste .status{color:#0b4f8a;font-weight:650;}",
        "#epax-flashliste ul{margin:0 0 8px;padding-left:18px;}",
        "#epax-flashliste li{margin:4px 0;}",
        "#epax-flashliste .leer{color:#526070;}",
        "#epax-flashliste .epax-aktionen{display:flex;gap:12px;flex-wrap:wrap;margin-top:8px;}",
        "#epax-flashliste #epax-download{order:1;}",
        "#epax-flashliste #epax-log{order:2;margin-left:auto;}",
        "#epax-flashliste p:has(> #epax-logik){display:flex;justify-content:flex-end;}",
        "#epax-flashliste #epax-logik{background:#fff;color:#1c2430;border:1px solid rgba(28,36,48,0.22);font-size:0.6em;padding:7.2px 10.8px;border-radius:7.2px;}",
        "@media(max-width:640px){#epax-flashliste .paar{grid-template-columns:1fr;}}"
      ].join("");
      document.head.appendChild(style);
    }
    host.innerHTML = [
      "<h1>Flashliste aus Packlisten</h1>",
      "<p>Fotos der Packlisten und die Excel-Dateien des Lieferanten hochladen, und unten Lieferschein- und Rechnungsnummer eintragen.</p>",
      "<p><button type=\"button\" id=\"epax-logik\" aria-expanded=\"false\" aria-controls=\"epax-logiktext\">Logik</button></p>",
      "<div id=\"epax-logiktext\" hidden><p class=\"hinweis\">Grün gewinnt. Ein schwarzer Strich nimmt ein Modul nur heraus, wenn er den ganzen Barcode-Kasten durchzieht. Ein leichter Treffer bleibt. Ein Kreuz über das Serienraster nimmt nur die Kästen heraus, durch die ein Arm läuft. Der Haken im Farbcode-Feld zählt nicht. Ein blaues X zählt nicht. Lieferschein und CMR werden übersprungen. Beginnt eine gelesene Serie mit 7 und fehlt sie in der Excel, wird dieselbe Nummer mit Z gesucht. Nur ein exakter Treffer ersetzt sie, die Liste zeigt beide Formen. Ein voller Strich wird nicht umgeschrieben. Liegen mehrere Lieferanten-Dateien vor, wird jede Serie in allen gesucht. Der erste exakte Treffer gilt, in der Reihenfolge der Auswahl.</p></div>",
      "<form id=\"epax-flash-form\">",
      "<label>Packlisten-Fotos<input id=\"epax-fotos\" type=\"file\" accept=\"image/jpeg,image/png,image/webp\" multiple required></label>",
      "<p class=\"hinweis\">Mehrere Fotos auf einmal. Lieferschein und CMR dürfen dabei liegen, sie werden nur lokal übersprungen.</p>",
      "<label>Lieferanten-Excel<input id=\"epax-excel\" type=\"file\" accept=\".xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel\" multiple required></label>",
      "<p class=\"hinweis\">Mehrere Dateien auf einmal. Jede Serie wird in allen Dateien gesucht, der erste exakte Treffer gilt.</p>",
      "<div class=\"paar\">",
      "<label>LS-Nr.<input id=\"epax-ls\" type=\"text\" autocomplete=\"off\"></label>",
      "<label>RE-Nr.<input id=\"epax-re\" type=\"text\" autocomplete=\"off\"></label>",
      "</div>",
      "<button type=\"submit\" id=\"epax-start\">Auswerten</button>",
      "</form>",
      "<p id=\"epax-status\" class=\"status\" hidden></p>",
      "<div id=\"epax-fehler\" class=\"fehler\" hidden></div>",
      "<div id=\"epax-ergebnis\"></div>"
    ].join("");
    document.getElementById("epax-flash-form").addEventListener("submit", function (event) {
      event.preventDefault();
      auswerten();
    });
    document.getElementById("epax-logik").addEventListener("click", function () {
      var text = document.getElementById("epax-logiktext");
      text.hidden = !text.hidden;
      this.setAttribute("aria-expanded", text.hidden ? "false" : "true");
    });
  }

  function status(text) {
    var el = document.getElementById("epax-status");
    el.hidden = !text;
    el.textContent = text || "";
  }

  function fehler(text) {
    var el = document.getElementById("epax-fehler");
    el.hidden = !text;
    el.textContent = text || "";
  }

  function loadImage(file) {
    return new Promise(function (resolve, reject) {
      var url = URL.createObjectURL(file);
      var img = new Image();
      img.onload = function () {
        URL.revokeObjectURL(url);
        resolve(img);
      };
      img.onerror = function () {
        URL.revokeObjectURL(url);
        reject(new Error("Bild konnte nicht gelesen werden: " + file.name));
      };
      img.src = url;
    });
  }

  function canvasFromImage(img, scale) {
    var canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(img.naturalWidth * scale));
    canvas.height = Math.max(1, Math.round(img.naturalHeight * scale));
    var ctx = canvas.getContext("2d", { willReadFrequently: true });
    ctx.imageSmoothingEnabled = scale !== 1;
    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
    return canvas;
  }

  function scaleCanvas(source, scale) {
    var canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(source.width * scale));
    canvas.height = Math.max(1, Math.round(source.height * scale));
    var ctx = canvas.getContext("2d", { willReadFrequently: true });
    ctx.imageSmoothingEnabled = true;
    ctx.drawImage(source, 0, 0, canvas.width, canvas.height);
    return canvas;
  }

  function rotateCanvas(source, direction) {
    var canvas = document.createElement("canvas");
    canvas.width = source.height;
    canvas.height = source.width;
    var ctx = canvas.getContext("2d", { willReadFrequently: true });
    ctx.translate(canvas.width / 2, canvas.height / 2);
    ctx.rotate(direction * Math.PI / 2);
    ctx.drawImage(source, -source.width / 2, -source.height / 2);
    return canvas;
  }

  function tokensFromOcr(data, width, height, scale, keepNarrowSerials) {
    var words = (data && data.words) ? data.words : [];
    var boxes = [];
    for (var i = 0; i < words.length; i++) {
      var word = words[i];
      var box = word.bbox || {};
      var x0 = (box.x0 || 0) / scale;
      var y0 = (box.y0 || 0) / scale;
      var x1 = (box.x1 || 0) / scale;
      var y1 = (box.y1 || 0) / scale;
      if (x1 <= x0 || y1 <= y0) continue;
      boxes.push({ x0: x0, y0: y0, x1: x1, y1: y1, text: word.text || "" });
    }
    boxes.sort(function (a, b) {
      var dy = ((a.y0 + a.y1) / 2) - ((b.y0 + b.y1) / 2);
      if (Math.abs(dy) > 14) return dy;
      return a.x0 - b.x0;
    });
    var lines = [];
    for (var b = 0; b < boxes.length; b++) {
      var item = boxes[b];
      var cy = (item.y0 + item.y1) / 2;
      var line = lines.length ? lines[lines.length - 1] : null;
      var lineCy = line ? (line[0].y0 + line[0].y1) / 2 : 0;
      if (line && Math.abs(cy - lineCy) <= 16) line.push(item);
      else lines.push([item]);
    }
    var found = [];
    function pushToken(x0, y0, x1, y1, text) {
      var raw = alnum(text);
      if (!looksLikeAttempt(raw)) return;
      if (y0 < height * (keepNarrowSerials ? 0.16 : 0.32)) return;
      if (x1 - x0 < width * 0.08 && !(keepNarrowSerials && isSerial(raw))) return;
      if (y1 - y0 > 100) return;
      var parsed = serialFromTexts([text]);
      found.push({
        x0: x0, y0: y0, x1: x1, y1: y1,
        serial: parsed.serial,
        raw: parsed.raw || raw
      });
    }
    for (var L = 0; L < lines.length; L++) {
      var row = lines[L].slice().sort(function (a, c) { return a.x0 - c.x0; });
      for (var w = 0; w < row.length; w++) {
        pushToken(row[w].x0, row[w].y0, row[w].x1, row[w].y1, row[w].text);
        var accText = alnum(row[w].text);
        var accX1 = row[w].x1;
        var accY0 = row[w].y0;
        var accY1 = row[w].y1;
        for (var n = w + 1; n < row.length; n++) {
          if (row[n].x0 - accX1 > 30) break;
          accText += alnum(row[n].text);
          accX1 = row[n].x1;
          accY0 = Math.min(accY0, row[n].y0);
          accY1 = Math.max(accY1, row[n].y1);
          if (isSerial(accText)) pushToken(row[w].x0, accY0, accX1, accY1, accText);
        }
      }
    }
    var unique = [];
    for (var f = 0; f < found.length; f++) {
      var token = found[f];
      var replaced = false;
      for (var u = 0; u < unique.length; u++) {
        var other = unique[u];
        var sameY = Math.abs((token.y0 + token.y1) / 2 - (other.y0 + other.y1) / 2) < 18;
        var sameX = Math.abs((token.x0 + token.x1) / 2 - (other.x0 + other.x1) / 2) < 40;
        if (sameY && sameX) {
          if (token.serial && !other.serial) unique[u] = token;
          replaced = true;
          break;
        }
      }
      if (!replaced) unique.push(token);
    }
    return unique;
  }

  function countValid(list) {
    var n = 0;
    for (var i = 0; i < list.length; i++) if (list[i].serial) n += 1;
    return n;
  }

  async function readCandidates(worker, canvas) {
    var first = await worker.recognize(canvas);
    var found = tokensFromOcr(first.data, canvas.width, canvas.height, 1);
    if (found.length >= 8 && countValid(found) >= 4) return found;
    if (canvas.width < 2400) {
      var bigger = scaleCanvas(canvas, 1.5);
      var second = await worker.recognize(bigger);
      var found2 = tokensFromOcr(second.data, canvas.width, canvas.height, 1.5);
      if (found2.length > found.length) found = found2;
    }
    if (found.length >= 8 && countValid(found) >= 4) return found;
    // Dichte Tabelle, nur wenn die lückige Erkennung keine Packliste ergibt.
    await worker.setParameters({ tessedit_pageseg_mode: "6" });
    try {
      var block = scaleCanvas(canvas, 2);
      var third = await worker.recognize(block);
      var found3 = tokensFromOcr(third.data, canvas.width, canvas.height, 2, true);
      if (countValid(found3) > countValid(found)) found = found3;
    } finally {
      await worker.setParameters({ tessedit_pageseg_mode: "11" });
    }
    return found;
  }

  function clusterRows(items, tolerance) {
    var rows = [];
    var ordered = items.slice().sort(function (a, b) { return a.y0 - b.y0; });
    for (var i = 0; i < ordered.length; i++) {
      var item = ordered[i];
      var cy = (item.y0 + item.y1) / 2;
      if (rows.length && Math.abs(cy - rows[rows.length - 1][0]._cy) <= tolerance) {
        item._cy = cy;
        rows[rows.length - 1].push(item);
        var sum = 0;
        var row = rows[rows.length - 1];
        for (var k = 0; k < row.length; k++) sum += (row[k].y0 + row[k].y1) / 2;
        row[0]._cy = sum / row.length;
      } else {
        item._cy = cy;
        rows.push([item]);
      }
    }
    return rows;
  }

  function assignGrid(candidates, width, height) {
    if (!candidates.length) return [];
    var ordered = candidates.slice().sort(function (a, b) { return a.x0 - b.x0; });
    var columns = [[ordered[0]]];
    for (var i = 1; i < ordered.length; i++) {
      var item = ordered[i];
      var prev = columns[columns.length - 1][columns[columns.length - 1].length - 1];
      if (item.x0 - prev.x0 > width * 0.08) columns.push([item]);
      else columns[columns.length - 1].push(item);
    }
    var kept = columns.filter(function (col) { return col.length >= 2; });
    if (kept.length) columns = kept;
    if (columns.length > 3) {
      columns = columns.slice().sort(function (a, b) { return b.length - a.length; }).slice(0, 3);
      columns.sort(function (a, b) {
        return Math.min.apply(null, a.map(function (it) { return it.x0; })) -
          Math.min.apply(null, b.map(function (it) { return it.x0; }));
      });
    }
    var colStats = columns.map(function (col, index) {
      return {
        index: index,
        x0: median(col.map(function (it) { return it.x0; })),
        x1: median(col.map(function (it) { return it.x1; })),
        h: median(col.map(function (it) { return it.y1 - it.y0; }))
      };
    });
    var ys = candidates.map(function (it) { return (it.y0 + it.y1) / 2; }).sort(function (a, b) { return a - b; });
    var gaps = [];
    for (var g = 1; g < ys.length; g++) if (ys[g] - ys[g - 1] > 20) gaps.push(ys[g] - ys[g - 1]);
    var pitch = gaps.length ? median(gaps) : height * 0.04;
    var tolerance = Math.max(12, pitch * 0.45);
    var rows = clusterRows(candidates, tolerance);
    var grid = [];
    for (var r = 0; r < rows.length; r++) {
      var present = {};
      var row = rows[r];
      for (var c = 0; c < row.length; c++) {
        var cell = row[c];
        var colIndex = 0;
        var best = Infinity;
        for (var s = 0; s < colStats.length; s++) {
          var dist = Math.abs(cell.x0 - colStats[s].x0);
          if (dist < best) { best = dist; colIndex = s; }
        }
        cell.col = colIndex;
        cell.row = r;
        if (present[colIndex] && present[colIndex].serial && !cell.serial) continue;
        present[colIndex] = cell;
      }
      for (var col = 0; col < colStats.length; col++) {
        if (present[col]) {
          grid.push(present[col]);
          continue;
        }
        var y0s = row.map(function (it) { return it.y0; });
        var y1s = row.map(function (it) { return it.y1; });
        grid.push({
          x0: colStats[col].x0,
          y0: median(y0s),
          x1: colStats[col].x1,
          y1: median(y1s),
          serial: null,
          raw: "",
          col: col,
          row: r,
          synthetic: true
        });
      }
    }
    return grid;
  }

  function textHasInk(image, item) {
    var x0 = Math.max(0, Math.floor(item.x0));
    var y0 = Math.max(0, Math.floor(item.y0));
    var x1 = Math.min(image.width, Math.ceil(item.x1));
    var y1 = Math.min(image.height, Math.ceil(item.y1));
    if (x1 <= x0 || y1 <= y0) return false;
    var ctx = image.getContext("2d", { willReadFrequently: true });
    var data = ctx.getImageData(x0, y0, x1 - x0, y1 - y0);
    var hist = new Uint32Array(256);
    var n = data.data.length / 4;
    for (var i = 0; i < data.data.length; i += 4) {
      var gray = (0.114 * data.data[i + 2] + 0.587 * data.data[i + 1] + 0.299 * data.data[i]) | 0;
      hist[gray] += 1;
    }
    var target = n * 0.75;
    var acc = 0;
    var paper = 255;
    for (var g = 0; g < 256; g++) {
      acc += hist[g];
      if (acc >= target) { paper = g; break; }
    }
    var dark = 0;
    var limit = paper * 0.72;
    for (var p = 0; p < data.data.length; p += 4) {
      var gy = 0.114 * data.data[p + 2] + 0.587 * data.data[p + 1] + 0.299 * data.data[p];
      if (gy < limit) dark += 1;
    }
    return dark / n > 0.06;
  }

  function paperLevel(image) {
    var ctx = image.getContext("2d", { willReadFrequently: true });
    var data = ctx.getImageData(0, 0, image.width, image.height);
    var hist = new Uint32Array(256);
    var n = 0;
    for (var i = 0; i < data.data.length; i += 16) {
      var gray = (0.114 * data.data[i + 2] + 0.587 * data.data[i + 1] + 0.299 * data.data[i]) | 0;
      hist[gray] += 1;
      n += 1;
    }
    var target = n * 0.75;
    var acc = 0;
    for (var g = 0; g < 256; g++) {
      acc += hist[g];
      if (acc >= target) return g;
    }
    return 255;
  }

  function hsvOpenCv(r, g, b) {
    var max = Math.max(r, g, b);
    var min = Math.min(r, g, b);
    var d = max - min;
    var h = 0;
    if (d !== 0) {
      if (max === r) h = ((g - b) / d) % 6;
      else if (max === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h *= 60;
      if (h < 0) h += 360;
    }
    var s = max === 0 ? 0 : d / max;
    return [h / 2, s * 255, max];
  }

  function marks(image, item, pitch, paper) {
    var band = Math.max(22, Math.round(pitch * 0.62));
    var y1 = Math.max(0, Math.floor(item.y0) - 2);
    var y0 = Math.max(0, y1 - band);
    var x0 = Math.max(0, Math.floor(item.x0));
    var x1 = Math.min(image.width, Math.ceil(item.x1));
    if (y1 - y0 < 8 || x1 - x0 < 20 || y0 >= image.height) {
      return { green: false, full: false, light: false, greenFraction: 0, strokeFraction: 0 };
    }
    var ctx = image.getContext("2d", { willReadFrequently: true });
    var crop = ctx.getImageData(x0, y0, x1 - x0, y1 - y0);
    var width = crop.width;
    var height = crop.height;
    var greenCount = 0;
    var dark = new Uint8Array(width * height);
    var darkLevel = Math.min(72, Math.max(58, paper * 0.45));
    for (var y = 0; y < height; y++) {
      for (var x = 0; x < width; x++) {
        var i = (y * width + x) * 4;
        var r = crop.data[i];
        var g = crop.data[i + 1];
        var b = crop.data[i + 2];
        var hsv = hsvOpenCv(r, g, b);
        var isGreen = hsv[0] >= 35 && hsv[0] <= 95 && hsv[1] >= 40 && hsv[2] >= 40;
        if (isGreen) greenCount += 1;
        var gray = 0.114 * b + 0.587 * g + 0.299 * r;
        if (!isGreen && gray < darkLevel) dark[y * width + x] = 1;
      }
    }
    var greenFraction = greenCount / (width * height);
    var margin = Math.max(2, Math.floor(width * 0.03));
    var left = 0;
    var right = width;
    if (width > margin * 2 + 10) { left = margin; right = width - margin; }
    var innerW = right - left;
    if (innerW < 10) {
      return { green: greenFraction >= 0.12, full: false, light: false, greenFraction: greenFraction, strokeFraction: 0 };
    }
    var runs = [];
    for (var row = 0; row < height; row++) {
      var longest = 0;
      var run = 0;
      for (var col = left; col < right; col++) {
        if (dark[row * width + col]) {
          run += 1;
          if (run > longest) longest = run;
        } else run = 0;
      }
      runs.push(longest / innerW);
    }
    var edge = Math.min(2, Math.max(0, Math.floor(height / 10)));
    var interior = runs.slice(edge, height - edge);
    if (interior.length < 4) interior = runs;
    var strokeFraction = 0;
    for (var t = 0; t < interior.length; t++) if (interior[t] > strokeFraction) strokeFraction = interior[t];
    var isGreenMark = greenFraction >= 0.12;
    var full = strokeFraction >= 0.92;
    var light = !full && strokeFraction >= 0.55;
    return { green: isGreenMark, full: full, light: light, greenFraction: greenFraction, strokeFraction: strokeFraction };
  }

  function decodeCanvas(canvas) {
    if (!barcodeReader) {
      var hints = new Map();
      hints.set(window.ZXing.DecodeHintType.POSSIBLE_FORMATS, [window.ZXing.BarcodeFormat.CODE_128]);
      hints.set(window.ZXing.DecodeHintType.TRY_HARDER, true);
      barcodeReader = new window.ZXing.MultiFormatReader();
      barcodeReader._epaxHints = hints;
    }
    try {
      var source = new window.ZXing.HTMLCanvasElementLuminanceSource(canvas);
      var bitmap = new window.ZXing.BinaryBitmap(new window.ZXing.HybridBinarizer(source));
      barcodeReader.setHints(barcodeReader._epaxHints);
      var result = barcodeReader.decode(bitmap);
      var serial = normalizeSerial(result.getText ? result.getText() : result.text);
      if (isSerial(serial)) return serial;
    } catch (e) {
      return null;
    } finally {
      try { barcodeReader.reset(); } catch (ignore) {}
    }
    return null;
  }

  function tryBarcode(image, item, pitch) {
    var band = Math.max(22, Math.round(pitch * 0.62));
    var y1 = Math.max(0, Math.floor(item.y0) - 2);
    var y0 = Math.max(0, y1 - band);
    var x0 = Math.max(0, Math.floor(item.x0));
    var x1 = Math.min(image.width, Math.ceil(item.x1));
    if (y1 - y0 < 8 || x1 - x0 < 20) return null;
    var crop = document.createElement("canvas");
    crop.width = x1 - x0;
    crop.height = y1 - y0;
    var cctx = crop.getContext("2d");
    cctx.drawImage(image, x0, y0, crop.width, crop.height, 0, 0, crop.width, crop.height);
    var up = document.createElement("canvas");
    up.width = crop.width * 4;
    up.height = crop.height * 4;
    var uctx = up.getContext("2d", { willReadFrequently: true });
    uctx.imageSmoothingEnabled = false;
    uctx.drawImage(crop, 0, 0, up.width, up.height);
    var hit = decodeCanvas(up);
    if (hit) return hit;
    var pixels = uctx.getImageData(0, 0, up.width, up.height);
    for (var i = 0; i < pixels.data.length; i += 4) {
      pixels.data[i] = 255 - pixels.data[i];
      pixels.data[i + 1] = 255 - pixels.data[i + 1];
      pixels.data[i + 2] = 255 - pixels.data[i + 2];
    }
    uctx.putImageData(pixels, 0, 0);
    return decodeCanvas(up);
  }

  async function reread(worker, image, item) {
    var pad = 3;
    var x0 = Math.max(0, Math.floor(item.x0) - pad);
    var y0 = Math.max(0, Math.floor(item.y0) - pad);
    var x1 = Math.min(image.width, Math.ceil(item.x1) + pad);
    var y1 = Math.min(image.height, Math.ceil(item.y1) + pad);
    var w = x1 - x0;
    var h = y1 - y0;
    if (w < 8 || h < 8) return { serial: null, raw: "" };
    var crop = document.createElement("canvas");
    crop.width = w * 3 + 32;
    crop.height = h * 3 + 32;
    var ctx = crop.getContext("2d");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, crop.width, crop.height);
    ctx.imageSmoothingEnabled = true;
    ctx.drawImage(image, x0, y0, w, h, 16, 16, w * 3, h * 3);
    var res = await worker.recognize(crop);
    var texts = ((res.data && res.data.words) || []).map(function (word) { return word.text || ""; });
    return serialFromTexts(texts);
  }

  async function probeTrailing(worker, image, grid, pitch) {
    var left = grid.filter(function (item) { return item.col === 0 && !item.synthetic; });
    if (left.length < 4 || pitch < 30) return [];
    var height = median(left.map(function (item) { return item.y1 - item.y0; }));
    var last = left.slice().sort(function (a, b) { return a.y0 - b.y0; })[left.length - 1];
    var probe = {
      x0: median(left.map(function (item) { return item.x0; })),
      x1: median(left.map(function (item) { return item.x1; })),
      y0: last.y0 + pitch,
      y1: last.y0 + pitch + height,
      serial: null,
      raw: "",
      col: 0,
      row: Math.max.apply(null, grid.map(function (item) { return item.row; })) + 1,
      synthetic: true
    };
    if (probe.y1 >= image.height - 2 || probe.y0 <= last.y1) return [];
    var again = await reread(worker, image, probe);
    if (!again.serial) return [];
    var prefixes = {};
    for (var i = 0; i < grid.length; i++) {
      if (!grid[i].serial) continue;
      var key = grid[i].serial.slice(0, 12);
      prefixes[key] = (prefixes[key] || 0) + 1;
    }
    var known = Object.keys(prefixes);
    if (known.length && (prefixes[again.serial.slice(0, 12)] || 0) < 2) return [];
    probe.serial = again.serial;
    probe.raw = again.raw;
    return [probe];
  }

  function moduleSlot(image, item, pitch) {
    var band = Math.max(22, Math.round(pitch * 0.62));
    var y1 = Math.min(image.height, Math.ceil(item.y1));
    var y0 = Math.max(0, Math.floor(item.y0) - band);
    var x0 = Math.max(0, Math.floor(item.x0));
    var x1 = Math.min(image.width, Math.ceil(item.x1));
    return { x0: x0, y0: y0, x1: x1, y1: y1 };
  }

  function blurGray(src, width, height, sigma) {
    var radius = Math.ceil(sigma * 3);
    var kernel = [];
    var weight = 0;
    var i;
    for (i = -radius; i <= radius; i++) {
      var w = Math.exp(-(i * i) / (2 * sigma * sigma));
      kernel.push(w);
      weight += w;
    }
    for (i = 0; i < kernel.length; i++) kernel[i] /= weight;
    var tmp = new Float32Array(width * height);
    var out = new Float32Array(width * height);
    var y, x, k, xx, yy, acc;
    for (y = 0; y < height; y++) {
      for (x = 0; x < width; x++) {
        acc = 0;
        for (k = -radius; k <= radius; k++) {
          xx = x + k;
          if (xx < 0) xx = 0;
          else if (xx >= width) xx = width - 1;
          acc += src[y * width + xx] * kernel[k + radius];
        }
        tmp[y * width + x] = acc;
      }
    }
    for (y = 0; y < height; y++) {
      for (x = 0; x < width; x++) {
        acc = 0;
        for (k = -radius; k <= radius; k++) {
          yy = y + k;
          if (yy < 0) yy = 0;
          else if (yy >= height) yy = height - 1;
          acc += tmp[yy * width + x] * kernel[k + radius];
        }
        out[y * width + x] = acc;
      }
    }
    return out;
  }

  function longestDiagonal(xs, ys, angles, minLen, gridW, gridH) {
    var best = null;
    var offset = 8000;
    for (var a = 0; a < angles.length; a++) {
      var angle = angles[a];
      var theta = angle * Math.PI / 180;
      var co = Math.cos(theta);
      var si = Math.sin(theta);
      var bins = new Int32Array(offset * 2);
      var rhos = new Float32Array(xs.length);
      var i;
      for (i = 0; i < xs.length; i++) {
        var rho = xs[i] * co + ys[i] * si;
        rhos[i] = rho;
        var bin = Math.round(rho / 2) + offset;
        if (bin >= 0 && bin < bins.length) bins[bin] += 1;
      }
      var top = [];
      for (i = 0; i < bins.length; i++) if (bins[i] >= 40) top.push(i);
      top.sort(function (p, q) { return bins[q] - bins[p]; });
      if (top.length > 3) top.length = 3;
      var tx = -si;
      var ty = co;
      for (var t = 0; t < top.length; t++) {
        var rho0 = (top[t] - offset) * 2;
        var selX = [];
        var selY = [];
        var selP = [];
        for (i = 0; i < xs.length; i++) {
          if (Math.abs(rhos[i] - rho0) <= 9) {
            selX.push(xs[i]);
            selY.push(ys[i]);
            selP.push(xs[i] * tx + ys[i] * ty);
          }
        }
        var order = [];
        for (i = 0; i < selP.length; i++) order.push(i);
        order.sort(function (p, q) { return selP[p] - selP[q]; });
        var start = 0;
        for (var k = 1; k <= order.length; k++) {
          var split = k === order.length || selP[order[k]] - selP[order[k - 1]] > 26;
          if (!split) continue;
          var i0 = order[start];
          var i1 = order[k - 1];
          var length = selP[i1] - selP[i0];
          var run = {
            length: length,
            x0: selX[i0],
            y0: selY[i0],
            x1: selX[i1],
            y1: selY[i1],
            t0: selP[i0],
            t1: selP[i1]
          };
          var wide = Math.abs(run.x1 - run.x0) >= gridW * 0.20 && Math.abs(run.y1 - run.y0) >= gridH * 0.16;
          if (length >= minLen && wide && (!best || length > best.length)) best = run;
          start = k;
        }
      }
    }
    return best;
  }

  function pointOnArm(run, fraction) {
    return {
      x: run.x0 + fraction * (run.x1 - run.x0),
      y: run.y0 + fraction * (run.y1 - run.y0)
    };
  }

  function armsMeet(a, b) {
    var best = 1e9;
    var i, j;
    for (i = 0; i <= 16; i++) {
      var p = pointOnArm(a, i / 16);
      for (j = 0; j <= 16; j++) {
        var q = pointOnArm(b, j / 16);
        var dx = p.x - q.x;
        var dy = p.y - q.y;
        var dist = Math.sqrt(dx * dx + dy * dy);
        if (dist < best) best = dist;
      }
    }
    return best <= 42;
  }

  function armThroughSlot(slot, run) {
    var span = run.t1 - run.t0;
    if (!(span > 1)) return false;
    var steps = Math.max(2, Math.floor(run.length / 3));
    var lengthIn = 0;
    var prev = null;
    var half = 11;
    for (var s = 0; s <= steps; s++) {
      var t = run.t0 + span * (s / steps);
      var p = pointOnArm(run, (t - run.t0) / span);
      var inside = p.x >= slot.x0 - half && p.x <= slot.x1 + half && p.y >= slot.y0 - half && p.y <= slot.y1 + half;
      if (inside) {
        lengthIn += prev == null ? 3 : t - prev;
        prev = t;
      } else {
        prev = null;
      }
    }
    var need = Math.max(12, 0.30 * Math.min(slot.x1 - slot.x0, slot.y1 - slot.y0));
    return lengthIn >= need;
  }

  function sheetCross(image, slots, paper) {
    var hits = [];
    var i;
    for (i = 0; i < slots.length; i++) hits.push(false);
    if (slots.length < 4) return hits;
    var gx0 = slots[0].x0;
    var gy0 = slots[0].y0;
    var gx1 = slots[0].x1;
    var gy1 = slots[0].y1;
    for (i = 1; i < slots.length; i++) {
      gx0 = Math.min(gx0, slots[i].x0);
      gy0 = Math.min(gy0, slots[i].y0);
      gx1 = Math.max(gx1, slots[i].x1);
      gy1 = Math.max(gy1, slots[i].y1);
    }
    gx0 = Math.max(0, gx0 - 6);
    gy0 = Math.max(0, gy0 - Math.round(image.height * 0.10));
    gx1 = Math.min(image.width, gx1 + 6);
    gy1 = Math.min(image.height, gy1 + 8);
    var cw = gx1 - gx0;
    var ch = gy1 - gy0;
    if (cw < 40 || ch < 40) return hits;
    var ctx = image.getContext("2d", { willReadFrequently: true });
    var crop = ctx.getImageData(gx0, gy0, cw, ch);
    var gray = new Float32Array(cw * ch);
    var skip = new Uint8Array(cw * ch);
    var darkLevel = Math.min(72, Math.max(58, paper * 0.45));
    for (var p = 0; p < cw * ch; p++) {
      var o = p * 4;
      var r = crop.data[o];
      var g = crop.data[o + 1];
      var b = crop.data[o + 2];
      gray[p] = 0.114 * b + 0.587 * g + 0.299 * r;
      var hsv = hsvOpenCv(r, g, b);
      var green = hsv[0] >= 35 && hsv[0] <= 95 && hsv[1] >= 40 && hsv[2] >= 40;
      var blue = hsv[0] >= 100 && hsv[0] <= 135 && hsv[1] >= 40 && hsv[2] >= 40;
      if (green || blue) skip[p] = 1;
    }
    var blurred = blurGray(gray, cw, ch, 1.6);
    var xs = [];
    var ys = [];
    for (p = 0; p < cw * ch; p++) {
      if (!skip[p] && blurred[p] < darkLevel) {
        xs.push((p % cw) + gx0);
        ys.push(Math.floor(p / cw) + gy0);
      }
    }
    if (xs.length > 5000) {
      var step = Math.ceil(xs.length / 5000);
      var sx = [];
      var sy = [];
      for (i = 0; i < xs.length; i += step) {
        sx.push(xs[i]);
        sy.push(ys[i]);
      }
      xs = sx;
      ys = sy;
    }
    if (xs.length < 80) return hits;
    var minLen = 0.28 * Math.min(cw, ch);
    var rising = [];
    var falling = [];
    for (i = 30; i <= 66; i += 2) rising.push(i);
    for (i = 112; i <= 154; i += 2) falling.push(i);
    var pos = longestDiagonal(xs, ys, rising, minLen, cw, ch);
    var neg = longestDiagonal(xs, ys, falling, minLen, cw, ch);
    if (!pos || !neg || !armsMeet(pos, neg)) return hits;
    for (i = 0; i < slots.length; i++) {
      hits[i] = armThroughSlot(slots[i], pos) || armThroughSlot(slots[i], neg);
    }
    return hits;
  }

  function imageGray(image) {
    var ctx = image.getContext("2d", { willReadFrequently: true });
    var data = ctx.getImageData(0, 0, image.width, image.height);
    var gray = new Uint8Array(image.width * image.height);
    var p = 0;
    for (var i = 0; i < data.data.length; i += 4) {
      gray[p] = (0.299 * data.data[i] + 0.587 * data.data[i + 1] + 0.114 * data.data[i + 2]) | 0;
      p += 1;
    }
    return gray;
  }

  function percentileOf(values, fraction) {
    if (!values.length) return 0;
    var sorted = values.slice().sort(function (a, b) { return a - b; });
    var index = Math.round((sorted.length - 1) * fraction);
    if (index < 0) index = 0;
    if (index >= sorted.length) index = sorted.length - 1;
    return sorted[index];
  }

  function rowEdgeEnergy(gray, width, height, x0, x1) {
    var energy = new Float32Array(height);
    var span = Math.max(1, x1 - x0 - 4);
    var y, x, row, v;
    for (y = 0; y < height; y++) {
      var hits = 0;
      row = y * width;
      for (x = x0 + 2; x < x1 - 2; x++) {
        v = gray[row + x];
        if (v + 14 < gray[row + x - 2] || v + 14 < gray[row + x + 2]) hits += 1;
      }
      energy[y] = hits / span;
    }
    var smooth = new Float32Array(height);
    for (y = 0; y < height; y++) {
      var acc = 0;
      var count = 0;
      for (var k = -2; k <= 2; k++) {
        var yy = y + k;
        if (yy < 0 || yy >= height) continue;
        acc += energy[yy];
        count += 1;
      }
      smooth[y] = acc / count;
    }
    return smooth;
  }

  function energyBands(smooth) {
    var thr = Math.max(0.15, percentileOf(Array.prototype.slice.call(smooth), 0.82) * 0.85);
    var raw = [];
    var start = -1;
    var y;
    for (y = 0; y < smooth.length; y++) {
      if (smooth[y] >= thr) {
        if (start < 0) start = y;
      } else if (start >= 0) {
        if (y - start >= 8 && y - start <= 58) raw.push([start, y]);
        start = -1;
      }
    }
    var merged = [];
    for (var i = 0; i < raw.length; i++) {
      var band = raw[i];
      var last = merged[merged.length - 1];
      if (last && band[0] - last[1] <= 6) last[1] = band[1];
      else merged.push([band[0], band[1]]);
    }
    return merged;
  }

  function regularBands(bands) {
    var best = [];
    var run = [];
    for (var i = 0; i < bands.length; i++) {
      if (run.length) {
        var gap = bands[i][0] - run[run.length - 1][0];
        if (gap < 40 || gap > 78) {
          if (run.length > best.length) best = run;
          run = [];
        }
      }
      run.push(bands[i]);
    }
    if (run.length > best.length) best = run;
    return best;
  }

  function trinaRaster(image) {
    var width = image.width;
    var height = image.height;
    if (width < 200 || height < 200) return null;
    var gray = imageGray(image);
    var best = [];
    var bestSpan = null;
    var third;
    for (third = 0; third < 3; third++) {
      var x0 = Math.floor(width * third / 3);
      var x1 = Math.floor(width * (third + 1) / 3);
      var run = regularBands(energyBands(rowEdgeEnergy(gray, width, height, x0, x1)));
      if (run.length > best.length) {
        best = run;
        bestSpan = [x0, x1];
      }
    }
    if (best.length < 8) return null;
    var starts = best.map(function (band) { return band[0]; });
    var gaps = [];
    for (var g = 1; g < starts.length; g++) gaps.push(starts[g] - starts[g - 1]);
    var pitch = median(gaps);
    if (pitch < 40 || pitch > 78) return null;
    var rows = [];
    for (var b = 0; b < best.length; b++) {
      var votes = [best[b][0]];
      var ends = [best[b][1]];
      for (third = 0; third < 3; third++) {
        var tx0 = Math.floor(width * third / 3);
        var tx1 = Math.floor(width * (third + 1) / 3);
        if (tx0 === bestSpan[0] && tx1 === bestSpan[1]) continue;
        var others = energyBands(rowEdgeEnergy(gray, width, height, tx0, tx1));
        for (var o = 0; o < others.length; o++) {
          if (Math.abs(others[o][0] - best[b][0]) <= pitch * 0.38) {
            votes.push(others[o][0]);
            ends.push(others[o][1]);
          }
        }
      }
      var y0 = Math.round(median(votes));
      var bandHeight = median(votes.map(function (vote, index) { return ends[index] - vote; }));
      rows.push([y0, y0 + Math.max(14, Math.round(bandHeight))]);
    }
    var colSum = new Float32Array(width);
    var colRows = 0;
    for (var r = 0; r < rows.length; r++) {
      for (var y = rows[r][0]; y < rows[r][1] && y < height; y++) {
        colRows += 1;
        var row = y * width;
        for (var x = 2; x < width - 2; x++) {
          var v = gray[row + x];
          if (v + 14 < gray[row + x - 2] || v + 14 < gray[row + x + 2]) colSum[x] += 1;
        }
      }
    }
    if (colRows < 20) return null;
    var colEnergy = new Float32Array(width);
    for (x = 0; x < width; x++) colEnergy[x] = colSum[x] / colRows;
    var smoothCol = new Float32Array(width);
    for (x = 0; x < width; x++) {
      var acc = 0;
      var count = 0;
      for (var k = -8; k <= 8; k++) {
        var xx = x + k;
        if (xx < 0 || xx >= width) continue;
        acc += colEnergy[xx];
        count += 1;
      }
      smoothCol[x] = acc / count;
    }
    var level = Math.max(0.12, percentileOf(Array.prototype.slice.call(smoothCol), 0.70) * 0.55);
    var runs = [];
    var runStart = -1;
    for (x = 0; x < width; x++) {
      if (smoothCol[x] >= level) {
        if (runStart < 0) runStart = x;
      } else if (runStart >= 0) {
        if (x - runStart >= width * 0.09) runs.push([runStart, x]);
        runStart = -1;
      }
    }
    if (runStart >= 0 && width - runStart >= width * 0.09) runs.push([runStart, width - 1]);
    if (runs.length > 3) {
      runs = runs.slice().sort(function (a, b) { return (b[1] - b[0]) - (a[1] - a[0]); }).slice(0, 3);
      runs.sort(function (a, b) { return a[0] - b[0]; });
    }
    if (runs.length < 3) return null;
    var paper = percentileOf(Array.prototype.slice.call(gray).filter(function (_, index) { return index % 17 === 0; }), 0.75);
    return { pitch: pitch, rows: rows, cols: runs, gray: gray, width: width, height: height, paper: paper };
  }

  function tightColumns(raster) {
    var tight = [];
    for (var c = 0; c < raster.cols.length; c++) {
      var x0 = raster.cols[c][0];
      var x1 = raster.cols[c][1];
      var spans = [];
      var limit = Math.min(5, raster.rows.length);
      for (var r = 0; r < limit; r++) {
        var y0 = raster.rows[r][0];
        var y1 = Math.min(raster.height, raster.rows[r][1] + 6);
        var left = -1;
        var right = -1;
        for (var x = x0; x < x1; x++) {
          var darkCount = 0;
          var seen = 0;
          for (var y = y0; y < y1; y++) {
            seen += 1;
            if (raster.gray[y * raster.width + x] < 110) darkCount += 1;
          }
          if (seen && darkCount / seen > 0.2) {
            if (left < 0) left = x;
            right = x;
          }
        }
        if (left >= 0 && right - left > 20) spans.push([left, right]);
      }
      if (spans.length) {
        tight.push([
          Math.round(median(spans.map(function (span) { return span[0]; }))) + 2,
          Math.round(median(spans.map(function (span) { return span[1]; }))) - 2
        ]);
      } else {
        tight.push([x0 + 6, x1 - 6]);
      }
    }
    return tight;
  }

  function rasterCells(raster, columns) {
    var centers = raster.rows.map(function (row) { return (row[0] + row[1]) / 2; });
    var cells = [];
    for (var r = 0; r < centers.length; r++) {
      var top = r === 0 ? Math.round(centers[r] - raster.pitch * 0.45) : Math.round((centers[r - 1] + centers[r]) / 2) + 1;
      var bot = r + 1 === centers.length ? Math.round(centers[r] + raster.pitch * 0.5) : Math.round((centers[r] + centers[r + 1]) / 2) - 1;
      for (var c = 0; c < columns.length; c++) {
        cells.push({
          x0: columns[c][0],
          y0: Math.max(0, top),
          x1: columns[c][1],
          y1: Math.min(raster.height, bot),
          row: r,
          col: c,
          by0: raster.rows[r][0],
          by1: raster.rows[r][1]
        });
      }
    }
    return cells;
  }

  function solidStroke(raster, cell, darkLevel) {
    var x0 = Math.max(0, cell.x0);
    var x1 = Math.min(raster.width, cell.x1);
    var y0 = Math.max(0, cell.y0);
    var y1 = Math.min(raster.height, cell.y1);
    if (y1 - y0 < 8 || x1 - x0 < 20) return { full: false, light: false, fraction: 0 };
    var fracs = [];
    for (var y = y0; y < y1; y++) {
      var longest = 0;
      var run = 0;
      var segs = 0;
      var row = y * raster.width;
      for (var x = x0; x < x1; x++) {
        if (raster.gray[row + x] < darkLevel) {
          run += 1;
          if (run === 1) segs += 1;
          if (run > longest) longest = run;
        } else {
          run = 0;
        }
      }
      fracs.push(segs <= 4 ? longest / (x1 - x0) : 0);
    }
    var supported = 0;
    var lightRows = 0;
    var peak = 0;
    for (var i = 0; i < fracs.length; i++) {
      if (fracs[i] > peak) peak = fracs[i];
      var prev = i > 0 ? fracs[i - 1] : 0;
      var next = i + 1 < fracs.length ? fracs[i + 1] : 0;
      var thick = prev >= 0.35 || next >= 0.35;
      if (fracs[i] >= 0.92 && (prev >= 0.6 || next >= 0.6)) supported += 1;
      if (fracs[i] >= 0.55 && thick) lightRows += 1;
    }
    var full = supported >= 2;
    return { full: full, light: !full && lightRows >= 2, fraction: peak };
  }

  function trinaArms(raster, cells, darkLevel) {
    var x0 = cells[0].x0;
    var y0 = cells[0].y0;
    var x1 = cells[0].x1;
    var y1 = cells[0].y1;
    var i;
    for (i = 1; i < cells.length; i++) {
      x0 = Math.min(x0, cells[i].x0);
      y0 = Math.min(y0, cells[i].y0);
      x1 = Math.max(x1, cells[i].x1);
      y1 = Math.max(y1, cells[i].y1);
    }
    x0 = Math.max(0, x0);
    y0 = Math.max(0, y0);
    x1 = Math.min(raster.width, x1);
    y1 = Math.min(raster.height, y1);
    var cw = x1 - x0;
    var ch = y1 - y0;
    if (cw < 40 || ch < 40) return [null, null];
    var crop = new Float32Array(cw * ch);
    for (var y = 0; y < ch; y++) {
      for (var x = 0; x < cw; x++) crop[y * cw + x] = raster.gray[(y + y0) * raster.width + (x + x0)];
    }
    var blurred = blurGray(crop, cw, ch, 2);
    var xs = [];
    var ys = [];
    for (i = 0; i < crop.length; i++) {
      if (blurred[i] < darkLevel) {
        xs.push((i % cw) + x0);
        ys.push(Math.floor(i / cw) + y0);
      }
    }
    if (xs.length < 80) return [null, null];
    var step = Math.max(1, Math.floor(xs.length / 5000));
    var sx = [];
    var sy = [];
    for (i = 0; i < xs.length; i += step) {
      sx.push(xs[i]);
      sy.push(ys[i]);
    }
    var minLen = 0.70 * Math.min(cw, ch);

    function longest(angles) {
      var best = null;
      for (var a = 0; a < angles.length; a++) {
        var theta = angles[a] * Math.PI / 180;
        var co = Math.cos(theta);
        var si = Math.sin(theta);
        var bins = new Int32Array(8000);
        var rhos = new Float32Array(sx.length);
        for (i = 0; i < sx.length; i++) {
          var rho = sx[i] * co + sy[i] * si;
          rhos[i] = rho;
          var bin = Math.round(rho / 3) + 4000;
          if (bin >= 0 && bin < bins.length) bins[bin] += 1;
        }
        var top = [];
        for (i = 0; i < bins.length; i++) if (bins[i] >= 20) top.push(i);
        top.sort(function (p, q) { return bins[q] - bins[p]; });
        if (top.length > 4) top.length = 4;
        var tx = -si;
        var ty = co;
        for (var t = 0; t < top.length; t++) {
          var rho0 = (top[t] - 4000) * 3;
          var selX = [];
          var selY = [];
          var selT = [];
          for (i = 0; i < sx.length; i++) {
            if (Math.abs(rhos[i] - rho0) <= 12) {
              selX.push(sx[i]);
              selY.push(sy[i]);
              selT.push(sx[i] * tx + sy[i] * ty);
            }
          }
          if (selT.length < 20) continue;
          var order = [];
          for (i = 0; i < selT.length; i++) order.push(i);
          order.sort(function (p, q) { return selT[p] - selT[q]; });
          var from = 0;
          for (var k = 1; k <= order.length; k++) {
            var split = k === order.length || selT[order[k]] - selT[order[k - 1]] > 55;
            if (!split) continue;
            var i0 = order[from];
            var i1 = order[k - 1];
            var length = selT[i1] - selT[i0];
            var wide = Math.abs(selX[i1] - selX[i0]) > cw * 0.25 && Math.abs(selY[i1] - selY[i0]) > ch * 0.22;
            if (length >= minLen && wide && (!best || length > best.length)) {
              best = { length: length, x0: selX[i0], y0: selY[i0], x1: selX[i1], y1: selY[i1] };
            }
            from = k;
          }
        }
      }
      return best;
    }

    var rising = [];
    var falling = [];
    for (i = 28; i <= 68; i += 2) rising.push(i);
    for (i = 110; i <= 154; i += 2) falling.push(i);
    return [longest(rising), longest(falling)];
  }

  function armsMeetWide(a, b) {
    var best = 1e9;
    var i, j;
    for (i = 0; i <= 20; i++) {
      var p = pointOnArm(a, i / 20);
      for (j = 0; j <= 20; j++) {
        var q = pointOnArm(b, j / 20);
        var dx = p.x - q.x;
        var dy = p.y - q.y;
        var dist = Math.sqrt(dx * dx + dy * dy);
        if (dist < best) best = dist;
      }
    }
    return best <= 90;
  }

  function armCrossesCell(cell, line) {
    var span = Math.sqrt(Math.pow(line.x1 - line.x0, 2) + Math.pow(line.y1 - line.y0, 2));
    if (!(span > 1)) return false;
    var steps = Math.max(2, Math.floor(span / 3));
    var got = 0;
    var prev = null;
    var half = 8;
    for (var s = 0; s <= steps; s++) {
      var t = s / steps;
      var x = line.x0 + t * (line.x1 - line.x0);
      var y = line.y0 + t * (line.y1 - line.y0);
      var inside = x >= cell.x0 - half && x <= cell.x1 + half && y >= cell.y0 - half && y <= cell.y1 + half;
      if (inside) {
        got += prev == null ? 3 : span / steps;
        prev = t;
      } else {
        prev = null;
      }
    }
    var need = Math.max(18, 0.30 * Math.min(cell.x1 - cell.x0, cell.y1 - cell.y0));
    return got >= need;
  }

  function cellGreenFraction(image, cell) {
    var x0 = Math.max(0, Math.floor(cell.x0));
    var y0 = Math.max(0, Math.floor(cell.y0));
    var x1 = Math.min(image.width, Math.ceil(cell.x1));
    var y1 = Math.min(image.height, Math.ceil(cell.y1));
    if (x1 - x0 < 8 || y1 - y0 < 8) return 0;
    var ctx = image.getContext("2d", { willReadFrequently: true });
    var crop = ctx.getImageData(x0, y0, x1 - x0, y1 - y0);
    var green = 0;
    var step = 4;
    var seen = 0;
    for (var i = 0; i < crop.data.length; i += 4 * step) {
      var hsv = hsvOpenCv(crop.data[i], crop.data[i + 1], crop.data[i + 2]);
      if (hsv[0] >= 35 && hsv[0] <= 95 && hsv[1] >= 40 && hsv[2] >= 40) green += 1;
      seen += 1;
    }
    return seen ? green / seen : 0;
  }

  async function finishTrina(worker, image, candidates, filename, raster) {
    var darkLevel = Math.min(72, Math.max(58, raster.paper * 0.45));
    var wide = rasterCells(raster, raster.cols);
    var narrow = rasterCells(raster, tightColumns(raster));
    var arms = trinaArms(raster, wide, darkLevel);
    var hasCross = !!(arms[0] && arms[1] && armsMeetWide(arms[0], arms[1]));
    var crossed = [];
    var i;
    for (i = 0; i < wide.length; i++) {
      crossed.push(hasCross && (armCrossesCell(wide[i], arms[0]) || armCrossesCell(wide[i], arms[1])));
    }
    await worker.setParameters({ tessedit_pageseg_mode: "7" });
    var cells = [];
    var druck = [];
    try {
      for (i = 0; i < narrow.length; i++) {
        var cell = narrow[i];
        var slot = wide[i];
        var mark = solidStroke(raster, cell, darkLevel);
        var greenFraction = cellGreenFraction(image, slot);
        var green = greenFraction >= 0.12;
        var hit = !!crossed[i];
        var serial = null;
        var raw = "";
        var source = "keine";
        var bestDist = 1e9;
        for (var n = 0; n < candidates.length; n++) {
          var item = candidates[n];
          if (!item.serial) continue;
          var cx = (item.x0 + item.x1) / 2;
          var cy = (item.y0 + item.y1) / 2;
          if (cx < slot.x0 || cx > slot.x1 || cy < slot.y0 || cy > slot.y1) continue;
          var dist = Math.abs(cx - (slot.x0 + slot.x1) / 2) + Math.abs(cy - (slot.y0 + slot.y1) / 2);
          if (dist < bestDist) {
            bestDist = dist;
            serial = item.serial;
            raw = item.raw || item.serial;
            source = "druck";
          }
        }
        if (!serial && !mark.full && !hit) {
          var nextTop = cell.row + 1 < raster.rows.length ? raster.rows[cell.row + 1][0] - 1 : cell.y1 + Math.round(raster.pitch * 0.2);
          var textBottom = Math.min(nextTop, cell.y1 + Math.round(raster.pitch * 0.16));
          var textTop = Math.max(cell.y0, textBottom - Math.round(raster.pitch * 0.50));
          var again = await reread(worker, image, {
            x0: cell.x0 + 4,
            x1: cell.x1 - 4,
            y0: textTop,
            y1: textBottom
          });
          raw = again.raw || "";
          if (again.serial) {
            serial = again.serial;
            source = "druck";
          }
        }
        var druckSerial = serial;
        var barcode = tryBarcode(image, {
          x0: cell.x0,
          x1: cell.x1,
          y0: cell.by1,
          y1: cell.by1 + 8
        }, raster.pitch);
        if (barcode) {
          serial = barcode;
          raw = barcode;
          source = "barcode";
        }
        druck.push({ position: cell.row * 3 + cell.col + 1, serial: druckSerial, raw: raw });
        cells.push({
          position: cell.row * 3 + cell.col + 1,
          row: cell.row,
          col: cell.col,
          serial: serial,
          raw: raw,
          source: source,
          druck: druckSerial,
          green: green,
          fullStroke: mark.full,
          lightTouch: mark.light,
          cross: hit,
          excluded: (mark.full || hit) && !green,
          greenFraction: greenFraction,
          strokeFraction: mark.fraction
        });
      }
    } finally {
      await worker.setParameters({
        tessedit_pageseg_mode: "11",
        tessedit_char_whitelist: "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
      });
    }
    return { filename: filename, kind: "packlist", note: cells.length + " Felder", cells: cells, druck: druck };
  }

  async function finishPage(worker, image, candidates, filename) {
    var valid = countValid(candidates);
    if (candidates.length < 8 || valid < 4) {
      return {
        filename: filename,
        kind: "ignored",
        note: "Kein Packlistenblatt. Lieferschein und CMR werden nicht gelesen.",
        cells: [],
        druck: []
      };
    }
    var grid = assignGrid(candidates, image.width, image.height);
    var centers = [];
    var byRow = {};
    for (var i = 0; i < grid.length; i++) {
      var key = grid[i].row;
      if (!byRow[key]) byRow[key] = [];
      byRow[key].push(grid[i]);
    }
    Object.keys(byRow).sort(function (a, b) { return Number(a) - Number(b); }).forEach(function (row) {
      centers.push(median(byRow[row].map(function (item) { return (item.y0 + item.y1) / 2; })));
    });
    var rowGaps = [];
    for (var g = 1; g < centers.length; g++) if (centers[g] - centers[g - 1] > 20) rowGaps.push(centers[g] - centers[g - 1]);
    var pitch = rowGaps.length ? median(rowGaps) : 60;
    var serialRows = grid.filter(function (item) { return item.serial; }).map(function (item) { return item.row; });
    if (serialRows.length) {
      var first = Math.min.apply(null, serialRows);
      var last = Math.max.apply(null, serialRows);
      grid = grid.filter(function (item) { return item.row >= first && item.row <= last; });
      for (var s = 0; s < grid.length; s++) grid[s].row -= first;
    }
    var extra = await probeTrailing(worker, image, grid, pitch);
    grid = grid.concat(extra);
    var paper = paperLevel(image);
    var seen = {};
    var cells = [];
    var slots = [];
    var druck = [];
    var ordered = grid.slice().sort(function (a, b) { return a.row - b.row || a.col - b.col; });
    for (var n = 0; n < ordered.length; n++) {
      var item = ordered[n];
      var slot = item.row + ":" + item.col;
      if (seen[slot]) continue;
      if (item.synthetic && !item.serial && !textHasInk(image, item)) continue;
      seen[slot] = true;
      var serial = item.serial || null;
      var raw = item.raw || "";
      var source = serial ? "druck" : "";
      if (!serial) {
        var again = await reread(worker, image, item);
        raw = again.raw || raw;
        if (again.serial) {
          serial = again.serial;
          source = "druck";
        }
      }
      var druckSerial = serial;
      druck.push({
        position: item.row * 3 + item.col + 1,
        serial: serial,
        raw: raw
      });
      var barcode = tryBarcode(image, item, pitch);
      if (barcode) {
        serial = barcode;
        raw = barcode;
        source = "barcode";
      }
      var mark = marks(image, item, pitch, paper);
      slots.push(moduleSlot(image, item, pitch));
      cells.push({
        position: item.row * 3 + item.col + 1,
        row: item.row,
        col: item.col,
        serial: serial,
        raw: raw,
        source: source || "keine",
        druck: druckSerial,
        green: mark.green,
        fullStroke: mark.full,
        lightTouch: mark.light,
        cross: false,
        excluded: mark.full && !mark.green,
        greenFraction: mark.greenFraction,
        strokeFraction: mark.strokeFraction
      });
    }
    var crossed = sheetCross(image, slots, paper);
    for (var c = 0; c < cells.length; c++) {
      cells[c].cross = !!crossed[c];
      if (cells[c].cross && !cells[c].green) cells[c].excluded = true;
    }
    cells.sort(function (a, b) { return a.row - b.row || a.col - b.col; });
    return { filename: filename, kind: "packlist", note: cells.length + " Felder", cells: cells, druck: druck };
  }

  function sweepBarcodes(image) {
    var w = image.width;
    var h = image.height;
    var ctx = image.getContext("2d", { willReadFrequently: true });
    var data = ctx.getImageData(0, 0, w, h).data;
    var xStart = Math.floor(w * 0.05);
    var xEnd = Math.floor(w * 0.96);
    var flips = [];
    var y, x, n, prev, dark, gray, i;
    for (y = 0; y < h; y++) {
      n = 0;
      prev = 0;
      for (x = xStart; x < xEnd; x += 2) {
        i = (y * w + x) * 4;
        gray = data[i] * 0.299 + data[i + 1] * 0.587 + data[i + 2] * 0.114;
        dark = gray < 125 ? 1 : 0;
        if (x !== xStart && dark !== prev) n += 1;
        prev = dark;
      }
      flips.push(n);
    }
    var sorted = flips.slice().sort(function (a, b) { return a - b; });
    var typical = sorted[Math.floor(sorted.length * 0.6)] || 0;
    var limit = Math.max(typical * 1.7, 22);
    var bands = [];
    var start = -1;
    for (y = 0; y < h; y++) {
      if (flips[y] >= limit) {
        if (start < 0) start = y;
      } else if (start >= 0) {
        if (y - start >= 8 && y - start <= 46) bands.push([start, y]);
        start = -1;
      }
    }
    var merged = [];
    for (i = 0; i < bands.length; i++) {
      var band = bands[i];
      var last = merged[merged.length - 1];
      if (last && band[0] - last[1] <= 6) last[1] = band[1];
      else merged.push([band[0], band[1]]);
    }
    var span = xEnd - xStart;
    var found = [];
    for (i = 0; i < merged.length; i++) {
      var top = merged[i][0];
      var bottom = merged[i][1];
      var height = bottom - top;
      var pitch = Math.max(36, Math.round(height / 0.62));
      for (var col = 0; col < 3; col++) {
        var xa = xStart + Math.floor(span * col / 3);
        var xb = xStart + Math.floor(span * (col + 1) / 3);
        var inset = Math.floor((xb - xa) * 0.12);
        var item = { x0: xa + inset, x1: xb - 4, y0: bottom, y1: bottom + 10 };
        var serial = tryBarcode(image, item, pitch);
        if (!serial) continue;
        var cy = (top + bottom) / 2;
        var cx = (item.x0 + item.x1) / 2;
        var duplicate = false;
        for (var u = 0; u < found.length; u++) {
          var other = found[u];
          if (other.serial === serial && Math.abs((other.y0 + other.y1) / 2 - cy) < 24 && Math.abs((other.x0 + other.x1) / 2 - cx) < 40) {
            duplicate = true;
            break;
          }
        }
        if (duplicate) continue;
        found.push({
          x0: item.x0,
          y0: bottom,
          x1: item.x1,
          y1: bottom + Math.max(12, Math.round(height * 0.7)),
          serial: serial,
          raw: serial
        });
      }
    }
    return found;
  }

  async function analyzeFile(worker, file) {
    var img = await loadImage(file);
    var image = canvasFromImage(img, 1);
    var candidates = await readCandidates(worker, image);
    if (image.width > image.height && (candidates.length < 8 || countValid(candidates) < 4)) {
      var best = candidates;
      var bestImage = image;
      var turns = [rotateCanvas(image, 1), rotateCanvas(image, -1)];
      for (var t = 0; t < turns.length; t++) {
        var found = await readCandidates(worker, turns[t]);
        if (found.length > best.length) {
          best = found;
          bestImage = turns[t];
        }
      }
      image = bestImage;
      candidates = best;
    }
    if (candidates.length < 8 || countValid(candidates) < 4) {
      var swept = sweepBarcodes(image);
      if (swept.length >= 8 && countValid(swept) >= 4 && countValid(swept) > countValid(candidates)) {
        candidates = swept;
      }
    }
    var raster = trinaRaster(image);
    var trinaSerials = 0;
    for (var k = 0; k < candidates.length; k++) {
      if (candidates[k].serial && /^[AK]\d{14}$/.test(candidates[k].serial)) trinaSerials += 1;
    }
    var otherValid = countValid(candidates) - trinaSerials;
    if (raster && (trinaSerials >= 1 || otherValid < 4)) {
      return finishTrina(worker, image, candidates, file.name, raster);
    }
    return finishPage(worker, image, candidates, file.name);
  }

  function cellToText(cell) {
    if (!cell) return "";
    if (cell.t === "s" || cell.t === "str") {
      return String(cell.v == null ? "" : cell.v).replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim();
    }
    if (cell.t === "n" && typeof cell.v === "number" && isFinite(cell.v)) {
      if (Math.abs(cell.v - Math.round(cell.v)) < 1e-8) return String(Math.round(cell.v));
      return cell.v.toFixed(8).replace(/0+$/, "").replace(/\.$/, "");
    }
    if (cell.w) return String(cell.w).trim();
    return cell.v == null ? "" : String(cell.v).trim();
  }

  function serialFromCell(cell) {
    if (!cell) return "";
    if (cell.t === "n" && typeof cell.v === "number" && isFinite(cell.v) && Math.abs(cell.v - Math.round(cell.v)) < 1e-8) {
      return normalizeSerial(String(Math.round(cell.v)));
    }
    return normalizeSerial(cellToText(cell));
  }

  function findSerialHeader(sheet, range) {
    var lastRow = Math.min(range.e.r, 20);
    var lastCol = Math.min(range.e.c, 14);
    for (var r = 0; r <= lastRow; r++) {
      for (var c = 0; c <= lastCol; c++) {
        var label = cellToText(sheet[window.XLSX.utils.encode_cell({ r: r, c: c })])
          .replace(/\s+/g, " ")
          .trim()
          .toLowerCase();
        if (label === "seriennummer" || label === "s/n") return { row: r, col: c };
      }
    }
    return null;
  }

  function loadSupplier(buffer) {
    var book = window.XLSX.read(buffer, { type: "array", cellDates: false });
    var name = book.SheetNames.indexOf("Sheet1") >= 0 ? "Sheet1" : book.SheetNames[0];
    var sheet = book.Sheets[name];
    if (!sheet || !sheet["!ref"]) throw new Error("Die Excel-Datei hat kein Blatt.");
    var range = window.XLSX.utils.decode_range(sheet["!ref"]);
    var header = findSerialHeader(sheet, range);
    var col = header ? header.col : 2;
    var start = header ? header.row + 1 : 4;
    var modules = {};
    var duplicates = [];
    var rowCount = 0;
    for (var r = start; r <= range.e.r; r++) {
      var serial = serialFromCell(sheet[window.XLSX.utils.encode_cell({ r: r, c: col })]);
      if (!serial) continue;
      if (header && !isSerial(serial)) continue;
      rowCount += 1;
      var values = [];
      for (var c = 0; c < 11; c++) {
        values.push(cellToText(sheet[window.XLSX.utils.encode_cell({ r: r, c: c })]));
      }
      if (modules[serial]) duplicates.push(serial);
      else modules[serial] = { serial: serial, values: values, excelRow: r + 1 };
    }
    var seen = {};
    var uniqueDup = [];
    duplicates.forEach(function (serial) {
      if (!seen[serial]) { seen[serial] = true; uniqueDup.push(serial); }
    });
    uniqueDup.sort();
    return {
      sheetName: name,
      modules: modules,
      duplicateSerials: uniqueDup,
      rowCount: rowCount,
      dataStart: start + 1,
      serialColumn: col
    };
  }

  function combineSuppliers(loaded) {
    var files = loaded.map(function (item) {
      return {
        name: item.name,
        sheetName: item.supplier.sheetName,
        rowCount: item.supplier.rowCount,
        unique: Object.keys(item.supplier.modules).length,
        dataStart: item.supplier.dataStart
      };
    });
    if (loaded.length === 1) {
      loaded[0].supplier.files = files;
      loaded[0].supplier.laterFiles = [];
      return loaded[0].supplier;
    }
    var modules = {};
    var duplicates = [];
    var later = [];
    var rowCount = 0;
    loaded.forEach(function (item) {
      var supplier = item.supplier;
      rowCount += supplier.rowCount;
      supplier.duplicateSerials.forEach(function (serial) {
        duplicates.push(serial + " (" + item.name + ")");
      });
      Object.keys(supplier.modules).forEach(function (serial) {
        if (modules[serial]) later.push({ serial: serial, file: item.name });
        else modules[serial] = supplier.modules[serial];
      });
    });
    var seen = {};
    var uniqueDup = [];
    duplicates.forEach(function (serial) {
      if (!seen[serial]) { seen[serial] = true; uniqueDup.push(serial); }
    });
    uniqueDup.sort();
    later.sort(function (a, b) {
      if (a.serial < b.serial) return -1;
      if (a.serial > b.serial) return 1;
      if (a.file < b.file) return -1;
      if (a.file > b.file) return 1;
      return 0;
    });
    return {
      sheetName: files.map(function (file) { return file.sheetName; }).join(", "),
      modules: modules,
      duplicateSerials: uniqueDup,
      laterFiles: later,
      rowCount: rowCount,
      dataStart: files[0].dataStart,
      serialColumn: loaded[0].supplier.serialColumn,
      files: files
    };
  }

  function readZipEntry(buffer, wanted) {
    var bytes = new Uint8Array(buffer);
    var view = new DataView(buffer);
    var eocd = -1;
    var start = Math.max(0, bytes.length - 22 - 65536);
    for (var i = bytes.length - 22; i >= start; i--) {
      if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) throw new Error("Die Vorlage ist kein gültiges ODS.");
    var count = view.getUint16(eocd + 10, true);
    var cdOff = view.getUint32(eocd + 16, true);
    var p = cdOff;
    for (var n = 0; n < count; n++) {
      if (view.getUint32(p, true) !== 0x02014b50) break;
      var method = view.getUint16(p + 10, true);
      var compSize = view.getUint32(p + 20, true);
      var nameLen = view.getUint16(p + 28, true);
      var extraLen = view.getUint16(p + 30, true);
      var commentLen = view.getUint16(p + 32, true);
      var localOff = view.getUint32(p + 42, true);
      var fname = new TextDecoder().decode(bytes.subarray(p + 46, p + 46 + nameLen));
      if (fname === wanted) {
        var localName = view.getUint16(localOff + 26, true);
        var localExtra = view.getUint16(localOff + 28, true);
        var dataStart = localOff + 30 + localName + localExtra;
        var comp = bytes.subarray(dataStart, dataStart + compSize);
        if (method === 0) return Promise.resolve(new TextDecoder().decode(comp));
        if (method !== 8) throw new Error("Die Vorlage lässt sich nicht entpacken.");
        var stream = new Blob([comp]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
        return new Response(stream).arrayBuffer().then(function (out) {
          return new TextDecoder().decode(out);
        });
      }
      p += 46 + nameLen + extraLen + commentLen;
    }
    throw new Error("In der Vorlage fehlt content.xml.");
  }

  function odsKopf(xml) {
    var doc = new DOMParser().parseFromString(xml, "application/xml");
    if (doc.getElementsByTagName("parsererror").length) throw new Error("Die Vorlage enthält kein lesbares XML.");
    var NS = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
    var TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    var rows = doc.getElementsByTagNameNS(NS, "table-row");
    var header = [];
    var excelRow = 0;
    for (var i = 0; i < rows.length && excelRow < 5; i++) {
      var row = rows[i];
      var rep = parseInt(row.getAttributeNS(NS, "number-rows-repeated") || "1", 10);
      if (!isFinite(rep) || rep < 1) rep = 1;
      var line = [];
      for (var z = 0; z < 11; z++) line.push("");
      var col = 0;
      var cells = row.children;
      for (var c = 0; c < cells.length && col < 11; c++) {
        var cell = cells[c];
        if (cell.localName !== "table-cell" && cell.localName !== "covered-table-cell") continue;
        var span = parseInt(cell.getAttributeNS(NS, "number-columns-repeated") || "1", 10);
        if (!isFinite(span) || span < 1) span = 1;
        var text = "";
        if (cell.localName === "table-cell") {
          var paras = cell.getElementsByTagNameNS(TEXT, "p");
          var parts = [];
          for (var k = 0; k < paras.length; k++) parts.push(paras[k].textContent || "");
          text = parts.join("\n");
        }
        for (var s = 0; s < span && col < 11; s++) {
          line[col] = s === 0 ? text : "";
          col += 1;
        }
      }
      var take = Math.min(rep, 5 - excelRow);
      for (var t = 0; t < take; t++) header.push(line.slice());
      excelRow += take;
      if (rep > 1000) break;
    }
    var blob = header.map(function (row) { return row.join("\n"); }).join("\n");
    if (blob.indexOf("Flash-Report") < 0 || blob.indexOf("LS-Nr.") < 0 || blob.indexOf("RE-Nr.") < 0) {
      throw new Error("Die Vorlage hat nicht den erwarteten Aufbau.");
    }
    return header;
  }

  function vorlagePuffer() {
    var binary = atob(VORLAGE_ODS);
    var bytes = new Uint8Array(binary.length);
    for (var i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return bytes.buffer;
  }

  function mitNummer(text, label, nummer) {
    var basis = String(text || "");
    if (basis.indexOf(label) < 0) basis = label;
    var cleaned = String(nummer || "").replace(/\s+/g, " ").trim();
    basis = basis.replace(/\s+$/, "");
    return cleaned ? basis + " " + cleaned : basis;
  }

  function buildReview(pages, supplier) {
    var recognized = [];
    var excluded = [];
    var notFound = [];
    var unreadable = [];
    var ignored = [];
    var occurrences = {};
    var used = {};
    var kreuz = [];
    pages.forEach(function (page) {
      if (page.kind !== "packlist") {
        ignored.push({ filename: page.filename, note: page.note });
        return;
      }
      page.cells.forEach(function (cell) {
        if (cell.cross) {
          kreuz.push({
            filename: page.filename,
            position: cell.position,
            green: !!cell.green,
            serial: cell.serial || ""
          });
        }
        if (!cell.serial) {
          unreadable.push(cell);
          if (cell.excluded) {
            excluded.push({
              filename: page.filename,
              position: cell.position,
              serial: "",
              raw: cell.raw,
              cross: !!cell.cross,
              note: cell.cross ? "Kreuzarm, Serie nicht sicher gelesen" : "Schwarzer Vollstrich, Serie nicht sicher gelesen"
            });
          }
          return;
        }
        var gelesen = cell.serial;
        var place = page.filename + ", Platz " + cell.position;
        if (!occurrences[gelesen]) occurrences[gelesen] = [];
        occurrences[gelesen].push(place);
        var inExcel = !!supplier.modules[gelesen];
        if (cell.excluded) {
          excluded.push({
            filename: page.filename,
            position: cell.position,
            serial: gelesen,
            raw: cell.raw,
            druck: cell.druck,
            cross: !!cell.cross,
            note: cell.cross ? "Kreuzarm durch diesen Kasten" : "Schwarzer Strich über die ganze Barcodefläche"
          });
          if (!inExcel) {
            notFound.push({ filename: page.filename, position: cell.position, serial: gelesen, excluded: true, cross: !!cell.cross });
          }
          return;
        }
        var treffer = gelesen;
        var ersetzt = "";
        if (!inExcel && gelesen.charAt(0) === "7") {
          var kandidat = "Z" + gelesen.slice(1);
          if (supplier.modules[kandidat]) {
            treffer = kandidat;
            ersetzt = kandidat;
            inExcel = true;
            if (!occurrences[treffer]) occurrences[treffer] = [];
            occurrences[treffer].push(place);
          }
        }
        if (!inExcel) {
          notFound.push({ filename: page.filename, position: cell.position, serial: gelesen, excluded: false, green: cell.green });
          return;
        }
        if (used[treffer]) return;
        used[treffer] = true;
        var values = supplier.modules[treffer].values.slice();
        values[0] = String(recognized.length + 1);
        values[2] = treffer;
        recognized.push({
          filename: page.filename,
          position: cell.position,
          serial: treffer,
          gelesen: ersetzt ? gelesen : "",
          ersetzt: ersetzt,
          green: cell.green,
          lightTouch: cell.lightTouch,
          source: cell.source,
          druck: cell.druck,
          strokeFraction: cell.strokeFraction,
          values: values
        });
      });
    });
    var photoDuplicates = [];
    Object.keys(occurrences).sort().forEach(function (serial) {
      if (occurrences[serial].length > 1) {
        photoDuplicates.push({ serial: serial, places: occurrences[serial] });
      }
    });
    return {
      recognized: recognized,
      excluded: excluded,
      notFound: notFound,
      unreadable: unreadable,
      ignored: ignored,
      photoDuplicates: photoDuplicates,
      kreuz: kreuz,
      excelDuplicates: supplier.duplicateSerials,
      laterFiles: supplier.laterFiles || [],
      supplierRows: supplier.rowCount,
      supplierUnique: Object.keys(supplier.modules).length,
      supplierSheet: supplier.sheetName,
      supplierFiles: supplier.files || [],
      dataStart: supplier.dataStart || 5,
      templateRows: recognized.map(function (row) { return row.values; })
    };
  }

  function baueXlsx(kopf, daten) {
    var rows = kopf.map(function (row) { return row.slice(); });
    daten.forEach(function (row) {
      var line = row.slice(0, 11);
      while (line.length < 11) line.push("");
      rows.push(line);
    });
    var ws = {};
    for (var r = 0; r < rows.length; r++) {
      for (var c = 0; c < 11; c++) {
        var value = rows[r][c] == null ? "" : String(rows[r][c]);
        ws[window.XLSX.utils.encode_cell({ r: r, c: c })] = { t: "s", v: value };
      }
    }
    ws["!ref"] = window.XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: Math.max(rows.length - 1, 0), c: 10 }
    });
    ws["!cols"] = [14, 18, 26, 16, 14, 14, 14, 18, 18, 18, 14].map(function (wch) { return { wch: wch }; });
    var wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Tabelle1");
    return { rows: rows, bytes: window.XLSX.write(wb, { bookType: "xlsx", type: "array" }) };
  }

  function zeile(cell, extra) {
    var ser = cell.serial || cell.raw || "ohne Serie";
    if (cell.ersetzt && cell.gelesen) ser = cell.gelesen + ", ersetzt durch " + cell.ersetzt;
    return cell.filename + ", Platz " + cell.position + ": " + ser + (extra ? " (" + extra + ")" : "");
  }

  function renderReview(review, xlsxBytes) {
    var box = document.getElementById("epax-ergebnis");
    function block(titel, lines) {
      var html = "<h2>" + esc(titel) + " (" + lines.length + ")</h2>";
      if (!lines.length) return html + "<p class=\"leer\">keine</p>";
      return html + "<ul>" + lines.map(function (line) { return "<li>" + esc(line) + "</li>"; }).join("") + "</ul>";
    }
    var erkannt = review.recognized.map(function (row) {
      var extra = row.source === "barcode" ? "Barcode" : "Klarschrift";
      if (row.druck && row.druck !== row.serial) extra += ", Klarschrift wich ab";
      if (row.green) extra += ", grün";
      if (row.lightTouch) extra += ", leichter Treffer";
      return zeile(row, extra);
    });
    var ausgeschlossen = review.excluded.map(function (row) {
      var extra = row.note;
      if (row.druck && row.serial && row.druck !== row.serial) extra += ", Klarschrift wich ab";
      return zeile(row, extra);
    });
    var nicht = review.notFound.map(function (row) {
      var extra = "fehlt in der Excel";
      if (row.excluded && row.cross) extra = "auch vom Kreuz getroffen";
      else if (row.excluded) extra = "auch voll gestrichen";
      else if (row.green) extra = "grün, fehlt in der Excel";
      return zeile(row, extra);
    });
    var unsicher = review.unreadable.map(function (row) {
      return row.filename + ", Platz " + row.position + ": " + (row.raw || "nicht lesbar");
    });
    var html = [
      block("Erkannt", erkannt),
      block("Ausgeschlossen", ausgeschlossen),
      block("Nicht gefunden", nicht),
      block("Unsicher", unsicher)
    ];
    if (review.kreuz && review.kreuz.length) {
      var gruppen = {};
      review.kreuz.forEach(function (row) {
        if (!gruppen[row.filename]) gruppen[row.filename] = [];
        gruppen[row.filename].push("Platz " + row.position + (row.green ? " (grün)" : ""));
      });
      var kreuzZeilen = Object.keys(gruppen).map(function (file) {
        return file + ": Kreuz trifft " + gruppen[file].join(", ");
      });
      html.push(block("Kreuz", kreuzZeilen));
    }
    if (review.ignored.length) {
      html.push(block("Übersprungen", review.ignored.map(function (page) {
        return page.filename + ": " + page.note;
      })));
    }
    if (review.photoDuplicates.length || review.excelDuplicates.length || (review.laterFiles && review.laterFiles.length)) {
      var doppelt = review.photoDuplicates.map(function (row) {
        return row.serial + " auf " + row.places.join("; ");
      }).concat(review.excelDuplicates.map(function (serial) {
        return serial + " mehrfach in der Excel, erste Zeile gilt";
      })).concat((review.laterFiles || []).map(function (row) {
        return row.serial + " auch in " + row.file + ", erste Datei gilt";
      }));
      html.push(block("Doppelt", doppelt));
    }
    if (review.supplierFiles && review.supplierFiles.length > 1) {
      html.push("<p class=\"hinweis\">" + review.supplierFiles.length + " Lieferanten-Dateien, " +
        review.supplierUnique + " verschiedene Serien. Pro Serie gilt der erste exakte Treffer.</p>");
      html.push("<ul>" + review.supplierFiles.map(function (file) {
        return "<li>" + esc(file.name) + ": Blatt " + esc(file.sheetName) + ", " +
          file.unique + " Serien, " + file.rowCount + " Zeilen ab Zeile " + file.dataStart + "</li>";
      }).join("") + "</ul>");
    } else {
      html.push("<p class=\"hinweis\">Excel-Blatt " + esc(review.supplierSheet) + ": " +
        review.supplierUnique + " verschiedene Serien, " + review.supplierRows + " Zeilen ab Zeile " +
        review.dataStart + ".</p>");
    }
    html.push("<p>Fertig. Die Excel liegt nur als Download bereit.</p>");
    box.innerHTML = [
      "<p class=\"epax-aktionen\">",
      "<button type=\"button\" id=\"epax-log\" aria-expanded=\"false\" aria-controls=\"epax-logbuch\">Log</button>",
      "<button type=\"button\" id=\"epax-download\">Herunterladen</button>",
      "</p>",
      "<div id=\"epax-logbuch\" hidden>",
      html.join(""),
      "</div>"
    ].join("");
    document.getElementById("epax-log").addEventListener("click", function () {
      var log = document.getElementById("epax-logbuch");
      log.hidden = !log.hidden;
      this.setAttribute("aria-expanded", log.hidden ? "false" : "true");
    });
    document.getElementById("epax-download").addEventListener("click", function () {
      var blob = new Blob([xlsxBytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      var link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = "Flashliste.xlsx";
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(function () { URL.revokeObjectURL(link.href); }, 2000);
    });
  }

  async function auswerten() {
    var button = document.getElementById("epax-start");
    var fotos = document.getElementById("epax-fotos").files;
    var excels = document.getElementById("epax-excel").files;
    var ls = document.getElementById("epax-ls").value;
    var re = document.getElementById("epax-re").value;
    fehler("");
    document.getElementById("epax-ergebnis").innerHTML = "";
    window.__flashlisteLetztes = null;
    if (!fotos.length) { fehler("Bitte mindestens ein Packlisten-Foto wählen."); return; }
    if (!excels.length) { fehler("Bitte die Lieferanten-Excel wählen."); return; }
    button.disabled = true;
    try {
      status("Bibliotheken werden geladen …");
      await libs();
      status("Texterkennung wird vorbereitet …");
      var worker = await ocrWorker();
      var pages = [];
      for (var i = 0; i < fotos.length; i++) {
        status("Foto " + (i + 1) + " von " + fotos.length + " wird gelesen …");
        pages.push(await analyzeFile(worker, fotos[i]));
      }
      status("Excel und Vorlage werden gelesen …");
      var loaded = [];
      for (var e = 0; e < excels.length; e++) {
        loaded.push({ name: excels[e].name, supplier: loadSupplier(await excels[e].arrayBuffer()) });
      }
      var supplier = combineSuppliers(loaded);
      var kopf = odsKopf(await readZipEntry(vorlagePuffer(), "content.xml"));
      if (kopf.length < 5) throw new Error("Die Vorlage hat nicht den erwarteten Aufbau.");
      kopf[2][6] = mitNummer(kopf[2][6], "LS-Nr.", ls);
      kopf[2][7] = mitNummer(kopf[2][7], "RE-Nr.", re);
      var review = buildReview(pages, supplier);
      var xlsx = baueXlsx(kopf, review.templateRows);
      window.__flashlisteLetztes = {
        erkannt: review.recognized.map(function (row) { return row.serial; }),
        ersetzt: review.recognized.filter(function (row) { return row.ersetzt; }).map(function (row) {
          return { gelesen: row.gelesen, ersetzt: row.ersetzt };
        }),
        ausgeschlossen: review.excluded.map(function (row) { return row.serial || row.raw; }),
        nichtGefunden: review.notFound.map(function (row) { return row.serial; }),
        unsicher: review.unreadable.map(function (row) { return row.raw || ""; }),
        druck: pages.reduce(function (all, page) { return all.concat(page.druck || []); }, []),
        zellen: pages.reduce(function (all, page) {
          return all.concat((page.cells || []).map(function (cell) {
            return {
              datei: page.filename,
              position: cell.position,
              serial: cell.serial,
              raw: cell.raw,
              quelle: cell.source,
              gruen: cell.green,
              voll: cell.fullStroke,
              leicht: cell.lightTouch,
              ausgeschlossen: cell.excluded,
              kreuz: !!cell.cross,
              strich: Math.round(cell.strokeFraction * 100) / 100,
              gruenAnteil: Math.round(cell.greenFraction * 100) / 100
            };
          }));
        }, []),
        zeilen: xlsx.rows,
        seiten: pages.map(function (page) { return { datei: page.filename, art: page.kind, notiz: page.note }; })
      };
      renderReview(review, xlsx.bytes);
      status("");
    } catch (error) {
      window.__flashlisteLetztes = { fehler: error && error.message ? error.message : String(error) };
      fehler(error && error.message ? error.message : "Die Auswertung ist fehlgeschlagen.");
      status("");
    } finally {
      button.disabled = false;
    }
  }

  window.__epaxFlashlisteAbgleich = buildReview;
  window.__epaxFlashlisteExcel = loadSupplier;
  window.__epaxFlashlisteExcelListe = combineSuppliers;
  window.__epaxFlashlisteSeite = async function (file) {
    await libs();
    var worker = await ocrWorker();
    return analyzeFile(worker, file);
  };

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", mount);
  } else {
    mount();
  }
})();
