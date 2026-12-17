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
  var m = modal('Xuất danh sách đánh giá', '<label>Đợt đánh giá</label><select id="dd">' + dots.map(function (o, i) {
    return '<option value="' + i + '">Giai đoạn ' + o.gd.slice(2) + ' · ĐG ' + fmtD(o.from) + (o.to !== o.from ? ' – ' + fmtD(o.to) : '') + ' · ' + o.items.length + ' HV</option>';
  }).join('') + '</select><div class="mf"><button class="btn" id="c">Hủy</button><button class="btn primary" id="k">Xuất Excel</button></div>');
  m.$('#c').onclick = m.close;
  m.$('#k').onclick = function () {
    var o = dots[+m.$('#dd').value];
    ghiMauDanhGia(o).then(function () { m.close(); toast('Đã xuất ' + o.items.length + ' học viên.', 'ok'); })
      .catch(function (e) { toast(e.message, 'err'); });
  };
}

function ghiMauDanhGia(o) {
  if (!window.ExcelJS) return Promise.reject(new Error('Không tải được thư viện ExcelJS.'));
  var wb = new ExcelJS.Workbook();
  return fetch(MAU_DG_URL, { cache: 'no-store' }).then(function (r) {
    if (!r.ok) throw new Error('Không tìm thấy file mẫu ' + MAU_DG_URL + '.');
    return r.arrayBuffer();
  }).then(function (buf) { return wb.xlsx.load(buf); }).then(function () {
    var thua = wb.getWorksheet('Kangatang');          // sheet rác ẩn trong file mẫu
    if (thua) wb.removeWorksheet(thua.id);
    var ws = wb.getWorksheet('ĐG1');
    if (!ws) throw new Error('File mẫu thiếu sheet ĐG1.');
    ws.conditionalFormattings = [];                  // ExcelJS ghi thiếu rule "trùng giá trị" của mẫu → Excel báo lỗi
    var list = o.items.slice().sort(function (a, b) {
      return String(a.Place).localeCompare(String(b.Place), 'vi') || String(a.Code).localeCompare(String(b.Code));
    });
    var base = ws.getRow(MAU_DG_ROW + 1);
    list.forEach(function (x, i) {
      var n = MAU_DG_ROW + i, row = ws.getRow(n);
      if (i >= MAU_DG_ROWS) {                         // quá số dòng mẫu: chép định dạng
        row.height = base.height;
        for (var c = 1; c <= 7; c++) row.getCell(c).style = JSON.parse(JSON.stringify(base.getCell(c).style));
      }
      var words = String(x.FullName).trim().split(/\s+/), ten = words.pop();
      row.getCell(1).value = { formula: 'ROW()-13', result: i + 1 };
      [x.Code, words.join(' '), ten, x.Title, x.Place].forEach(function (v, j) {
        var cell = row.getCell(j + 2);
        cell.value = v || '';
        cell.alignment = Object.assign({}, cell.alignment, { shrinkToFit: true });
      });
    });
    ws.pageSetup.printArea = 'A$1:G$' + (MAU_DG_ROW + Math.max(list.length, MAU_DG_ROWS) - 1);
    return wb.xlsx.writeBuffer();
  }).then(function (out) {
    saveBlob('DS_danh_gia_' + o.gd + '_tuan_' + o.mon + '.xlsx', new Blob([out], { type: XLSX_MIME }));
  });
}
