/* v7.626 MkXlsx — вивантаження таблиць у .xlsx (SheetJS CE з репозиторію, xlsx.full.min.js).
 * SheetJS CE пише числа, формат чисел і ширину колонок, але не пише жирний шрифт і закріплення.
 * Тому після XLSX.write книгу відкриваємо як zip (XLSX.CFB) і дописуємо в XML:
 *   • styles.xml — шрифт <b/> і стиль клітинки з ним; клітинки першого рядка отримують цей стиль;
 *   • sheetN.xml — <pane ySplit="1" state="frozen"/> (закріплений перший рядок).
 * API: MkXlsx.download(sheets, fileName), sheets = [{name, header:[...], rows:[[...]], money:[індекси колонок]}].
 * Суми — числа з форматом 0.00 (не текст). Порожні/нечислові значення в колонці суми лишаються як є. */
(function(root){
  var MONEY_FMT = '0.00';

  function safeName(n, used){
    var s = String(n == null ? '' : n).replace(/[\[\]:*?\/\\]/g, ' ').replace(/\s+/g, ' ').trim() || 'Аркуш';
    s = s.slice(0, 31);
    var base = s, k = 2;
    while (used[s.toLowerCase()]){ var suf = ' (' + (k++) + ')'; s = base.slice(0, 31 - suf.length) + suf; }
    used[s.toLowerCase()] = 1;
    return s;
  }
  function toNum(v){
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (v == null || v === '') return null;
    var t = String(v).replace(/[\s ]/g, '').replace(',', '.');
    return /^-?\d+(\.\d+)?$/.test(t) ? Number(t) : null;
  }
  function textLen(v, isMoney){
    if (v == null) return 0;
    if (isMoney && typeof v === 'number') return v.toFixed(2).length + Math.floor(Math.abs(v)).toString().length / 3;
    return String(v).split('\n').reduce(function(m, l){ return Math.max(m, l.length); }, 0);
  }

  function buildSheet(X, sh){
    var header = sh.header || [], rows = sh.rows || [], money = {};
    (sh.money || []).forEach(function(i){ money[i] = 1; });
    var aoa = [header.slice()];
    rows.forEach(function(r){
      aoa.push(header.map(function(_, c){
        var v = r[c];
        if (money[c]){ var n = toNum(v); return n == null ? (v == null ? '' : v) : n; }
        return v == null ? '' : v;
      }));
    });
    var ws = X.utils.aoa_to_sheet(aoa);
    // формат 0.00 на числах у колонках сум
    for (var R = 1; R < aoa.length; R++) for (var c in money){
      var a = X.utils.encode_cell({r:R, c:Number(c)}), cell = ws[a];
      if (cell && cell.t === 'n') cell.z = MONEY_FMT;
    }
    // автоширина
    ws['!cols'] = header.map(function(h, c){
      var w = textLen(h, false);
      for (var R = 1; R < aoa.length; R++) w = Math.max(w, textLen(aoa[R][c], !!money[c]));
      return {wch: Math.min(Math.max(w + 2, 6), 80)};
    });
    return ws;
  }

  var enc = function(s){ return new TextEncoder().encode(s); };
  var dec = function(u){ return new TextDecoder('utf-8').decode(u); };

  // styles.xml: + шрифт жирний, + xf з ним. Повертає індекс нового xf.
  function patchStyles(xml){
    var fontsM = xml.match(/<fonts[^>]*count="(\d+)"[^>]*>/);
    if (!fontsM) return {xml:xml, xf:-1};
    var fontIdx = Number(fontsM[1]);
    xml = xml.replace(/<fonts([^>]*)count="\d+"([^>]*)>/, '<fonts$1count="' + (fontIdx + 1) + '"$2>')
             .replace('</fonts>', '<font><b/><sz val="12"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>');
    var xfsM = xml.match(/<cellXfs[^>]*count="(\d+)"[^>]*>/);
    if (!xfsM) return {xml:xml, xf:-1};
    var xfIdx = Number(xfsM[1]);
    xml = xml.replace(/<cellXfs([^>]*)count="\d+"([^>]*)>/, '<cellXfs$1count="' + (xfIdx + 1) + '"$2>')
             .replace('</cellXfs>', '<xf numFmtId="0" fontId="' + fontIdx + '" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>');
    return {xml:xml, xf:xfIdx};
  }
  // sheetN.xml: закріпити перший рядок, жирна шапка (рядок 1)
  function patchSheet(xml, xf){
    var pane = '<sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
             + '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView>';
    if (/<sheetViews>[\s\S]*?<\/sheetViews>/.test(xml)) xml = xml.replace(/<sheetViews>[\s\S]*?<\/sheetViews>/, '<sheetViews>' + pane + '</sheetViews>');
    else xml = xml.replace(/(<dimension[^>]*\/>)/, '$1<sheetViews>' + pane + '</sheetViews>');
    if (xf >= 0) xml = xml.replace(/<row r="1"([^>]*)>([\s\S]*?)<\/row>/, function(_, attrs, cells){
      return '<row r="1"' + attrs + '>' + cells.replace(/<c r="([A-Z]+1)"( s="\d+")?/g, '<c r="$1" s="' + xf + '"') + '</row>';
    });
    return xml;
  }

  function bytes(sheets){
    var X = root.XLSX;
    if (!X) throw new Error('Бібліотека XLSX не завантажена');
    var wb = X.utils.book_new(), used = {};
    sheets.forEach(function(sh){ X.utils.book_append_sheet(wb, buildSheet(X, sh), safeName(sh.name, used)); });
    var out = X.write(wb, {type:'array', bookType:'xlsx', compression:true});
    try {
      var CFB = X.CFB, z = CFB.read(new Uint8Array(out), {type:'array'});
      var xf = -1, paths = z.FullPaths || [];
      paths.forEach(function(p, i){   // CFB.find на щойно записаній книзі шлях не знаходить — шукаємо самі
        if (!/(^|\/)xl\/styles\.xml$/.test(p)) return;
        var e = z.FileIndex[i], ps = patchStyles(dec(e.content)); e.content = enc(ps.xml); xf = ps.xf;
      });
      if (xf < 0) throw new Error('styles.xml не знайдено');
      paths.forEach(function(p, i){
        if (!/xl\/worksheets\/sheet\d+\.xml$/.test(p)) return;
        var e = z.FileIndex[i]; e.content = enc(patchSheet(dec(e.content), xf));
      });
      return CFB.write(z, {type:'array', fileType:'zip'});
    } catch(e){
      if (root.console) console.warn('[MkXlsx] стилі не дописано:', e);
      return out;   // без жирної шапки/закріплення, але дані цілі
    }
  }

  function download(sheets, fileName){
    var data = bytes(sheets);
    var blob = new Blob([data], {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    var url = URL.createObjectURL(blob), a = document.createElement('a');
    a.href = url; a.download = fileName; document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(function(){ URL.revokeObjectURL(url); }, 1500);
  }

  // Назва файлу без заборонених символів
  function fileSafe(s){ return String(s == null ? '' : s).replace(/[\\\/:*?"<>|]+/g, ' ').replace(/\s+/g, '_').replace(/_+/g, '_').replace(/^_|_$/g, ''); }

  root.MkXlsx = {bytes:bytes, download:download, fileSafe:fileSafe, _patchStyles:patchStyles, _patchSheet:patchSheet};
})(typeof window !== 'undefined' ? window : globalThis);
