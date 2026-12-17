/* ===== Xuất danh sách đánh giá thực hành (điền vào file mẫu mau-danh-gia.xlsx) ===== */
var MAU_DG_URL = 'mau-danh-gia.xlsx';   // đặt cùng thư mục với index.html
var MAU_DG_ROW = 14;                    // dòng học viên đầu tiên trong mẫu
var MAU_DG_ROWS = 8;                    // số dòng kẻ sẵn trong mẫu

/** Gom đợt: cùng giai đoạn + cùng tuần đánh giá. Đợt mở khi có ít nhất 1 HV đã đến ngày "Lên lịch đánh giá". */
function dotDanhGia(list) {
  var g = {};
  list.forEach(function (x) {
    if (x.StoppedDate) return;
    var by = {};
    x.Milestones.forEach(function (m) { by[m.Code] = m; });
    ['GD1', 'GD2'].forEach(function (gd) {
      var sch = by[gd + '_SCH'], ev = by[gd + '_EVAL'];
      if (!sch || !ev || ev.Done) return;
      var d = new Date(ev.Date + 'T00:00:00Z');
      d.setUTCDate(d.getUTCDate() - (d.getUTCDay() + 6) % 7);   // thứ Hai của tuần
      var mon = d.toISOString().slice(0, 10), k = mon + '|' + gd;
      var o = g[k] = g[k] || { key: k, gd: gd, mon: mon, open: false, items: [], from: ev.Date, to: ev.Date };
      o.items.push(x);
      if (sch.Days <= 0) o.open = true;
      if (ev.Date < o.from) o.from = ev.Date;
      if (ev.Date > o.to) o.to = ev.Date;
    });
  });
  return Object.keys(g).sort().map(function (k) { return g[k]; }).filter(function (o) { return o.open; });
}

function xuatDanhGia(list) {
  var dots = dotDanhGia(list);
  if (!dots.length) return toast('Chưa có đợt nào đến lịch đánh giá.', 'err');
  var m = modal('Xuất danh sách đánh giá (bản 3)', '<label>Đợt đánh giá</label><select id="dd">' + dots.map(function (o, i) {
    return '<option value="' + i + '">Giai đoạn ' + o.gd.slice(2) + ' · ĐG ' + fmtD(o.from) + (o.to !== o.from ? ' – ' + fmtD(o.to) : '') + ' · ' + o.items.length + ' HV</option>';
  }).join('') + '</select><div class="mf"><button class="btn" id="c">Hủy</button><button class="btn primary" id="k">Xuất Excel</button></div>');
  m.$('#c').onclick = m.close;
  m.$('#k').onclick = function () {
    var o = dots[+m.$('#dd').value];
    ghiMauDanhGia(o).then(function () { m.close(); toast('Đã xuất ' + o.items.length + ' học viên.', 'ok'); })
      .catch(function (e) { toast(e.message, 'err'); });
  };
}

/* Sửa trực tiếp XML của file mẫu (giữ nguyên định dạng gốc, không dựng lại file) */
function napJSZip() {
  if (window.JSZip) return Promise.resolve();
  return new Promise(function (res, rej) {
    var t = document.createElement('script');
    t.src = 'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js';
    t.onload = res; t.onerror = function () { rej(new Error('Không tải được thư viện JSZip.')); };
    document.head.appendChild(t);
  });
}

function xmlText(v) {
  return String(v == null ? '' : v).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function dienSheet(xml, list) {
  var rows = {}, last = MAU_DG_ROW + Math.max(list.length, MAU_DG_ROWS) - 1;
  var data = /<sheetData>([\s\S]*)<\/sheetData>/.exec(xml)[1];
  (data.match(/<row\b[^>]*?(\/>|>[\s\S]*?<\/row>)/g) || []).forEach(function (r) { rows[/ r="(\d+)"/.exec(r)[1]] = r; });
  var cellRe = /<c\b[^>]*?(\/>|>[\s\S]*?<\/c>)/g;
  var base = rows[MAU_DG_ROW + 1], style = {};
  base.match(cellRe).forEach(function (c) { style[/ r="([A-Z]+)/.exec(c)[1]] = (/ s="(\d+)"/.exec(c) || [0, 0])[1]; });
  var mauCells = {};
  for (var n = MAU_DG_ROW; n <= last; n++) {
    var trongMau = n < MAU_DG_ROW + MAU_DG_ROWS, cu = rows[n] ? rows[n].match(cellRe) || [] : [];
    mauCells = {};
    cu.forEach(function (c) { mauCells[/ r="([A-Z]+)/.exec(c)[1]] = c; });
    var x = list[n - MAU_DG_ROW], val = {};
    if (x) {
      var words = String(x.FullName).trim().split(/\s+/), ten = words.pop();
      val = { B: x.Code, C: words.join(' '), D: ten, E: x.Title, F: x.Place };
    }
    var cells = ['A', 'B', 'C', 'D', 'E', 'F', 'G'].map(function (col) {
      var s = (trongMau && mauCells[col] && / s="(\d+)"/.exec(mauCells[col]) || [0, style[col]])[1];
      var head = '<c r="' + col + n + '" s="' + s + '"';
      if (col === 'A') return head + '><f>ROW()-13</f><v>' + (n - 13) + '</v></c>';
      return val[col] ? head + ' t="inlineStr"><is><t>' + xmlText(val[col]) + '</t></is></c>' : head + '/>';
    }).join('');
    var rest = cu.filter(function (c) { return !/ r="[A-G]\d/.test(c); }).join('');
    var tag = trongMau ? /<row\b[^>]*?>/.exec(rows[n])[0].replace(/\/>$/, '>')
      : /<row\b[^>]*?>/.exec(base)[0].replace(/ r="\d+"/, ' r="' + n + '"');
    rows[n] = tag.replace(/ spans="[^"]*"/, '') + cells + rest + '</row>';
  }
  var body = Object.keys(rows).sort(function (a, b) { return a - b; }).map(function (k) { return rows[k]; }).join('');
  return xml.replace(/<sheetData>[\s\S]*<\/sheetData>/, function () { return '<sheetData>' + body + '</sheetData>'; });
}

function ghiMauDanhGia(o) {
  var list = o.items.slice().sort(function (a, b) {
    return String(a.Place).localeCompare(String(b.Place), 'vi') || String(a.Code).localeCompare(String(b.Code));
  });
  var zip;
  var doc = function (p) { return zip.file(p).async('string'); };
  var sua = function (p, fn) { return doc(p).then(function (s) { zip.file(p, fn(s)); }); };
  return napJSZip().then(function () { return fetch(MAU_DG_URL, { cache: 'no-store' }); }).then(function (r) {
    if (!r.ok) throw new Error('Không tìm thấy file mẫu ' + MAU_DG_URL + '.');
    return r.arrayBuffer();
  }).then(function (buf) { return JSZip.loadAsync(buf); }).then(function (z) {
    zip = z;
    return Promise.all([doc('xl/workbook.xml'), doc('xl/_rels/workbook.xml.rels')]);
  }).then(function (a) {
    var wb = a[0], rels = a[1];
    var target = function (name) {
      var tag = (wb.match(/<sheet [^>]*\/>/g) || []).filter(function (t) { return t.indexOf('name="' + name + '"') >= 0; })[0];
      if (!tag) return null;
      var id = /r:id="([^"]+)"/.exec(tag)[1];
      var rel = rels.match(/<Relationship [^>]*\/>/g).filter(function (t) { return t.indexOf('Id="' + id + '"') >= 0; })[0];
      return { tag: tag, rel: rel, path: 'xl/' + /Target="(?:\/xl\/)?([^"]+)"/.exec(rel)[1], index: wb.match(/<sheet [^>]*\/>/g).indexOf(tag) };
    };
    var ds = target('ĐG1'), rac = target('Kangatang');
    if (!ds) throw new Error('File mẫu thiếu sheet ĐG1.');
    var idx = ds.index;
    if (rac) {                                   // bỏ sheet rác ẩn
      wb = wb.replace(rac.tag, '')
        .replace(new RegExp('<definedName [^>]*localSheetId="' + rac.index + '"[^>]*>[^<]*</definedName>', 'g'), '')
        .replace(/localSheetId="(\d+)"/g, function (m, i) { return 'localSheetId="' + (+i > rac.index ? i - 1 : i) + '"'; })
        .replace(/ (firstSheet|activeTab)="\d+"/g, '');
      rels = rels.replace(rac.rel, '');
      zip.remove(rac.path);
      if (rac.index < idx) idx--;
    }
    var lastRow = MAU_DG_ROW + Math.max(list.length, MAU_DG_ROWS) - 1;
    wb = wb.replace(/<definedName [^>]*>#REF!<\/definedName>/g, '')
      .replace(/(<definedName name="_xlnm\.Print_Area"[^>]*>[^<]*\$G\$)\d+/, '$1' + lastRow);
    rels = rels.replace(/<Relationship [^>]*Target="[^"]*calcChain\.xml"[^>]*\/>/, '');
    zip.remove('xl/calcChain.xml');
    zip.file('xl/workbook.xml', wb);
    zip.file('xl/_rels/workbook.xml.rels', rels);
    return sua('[Content_Types].xml', function (s) {
      s = s.replace(/<Override [^>]*calcChain\.xml"[^>]*\/>/, '');
      return rac ? s.replace(new RegExp('<Override [^>]*PartName="/' + rac.path + '"[^>]*/>'), '') : s;
    }).then(function () { return sua(ds.path, function (s) { return dienSheet(s, list); }); });
  }).then(function () {
    return zip.generateAsync({ type: 'blob', mimeType: XLSX_MIME, compression: 'DEFLATE' });
  }).then(function (blob) {
    saveBlob('DS_danh_gia_' + o.gd + '_tuan_' + o.mon + '.xlsx', blob);
  });
}
