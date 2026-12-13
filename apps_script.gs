/**
 * UNF-MAP · Backend nhập số đo độ dốc
 * Cài đặt:
 *  1. Tạo Google Sheet mới → Tiện ích mở rộng → Apps Script → dán file này.
 *  2. Cài đặt dự án → Thuộc tính tập lệnh → thêm PASSWORD = <mật khẩu chung>.
 *  3. Chạy hàm setup() một lần (cấp quyền) → tạo 4 sheet + công thức.
 *  4. Nhập tuyen.csv (xuất từ tool, ⚙) vào sheet "tuyen" (Tệp → Nhập → thay thế dữ liệu từ A1).
 *  5. Triển khai → Ứng dụng web: Thực thi bằng "Tôi", Quyền truy cập "Bất kỳ ai" → chép URL /exec vào tool.
 */
const LUOT_HDR = ['id_luot', 'thoi_gian', 'id_duong', 'goc_do', 'chieu', 'do_doc_co_dau', 'vi_tri', 'nguoi_do', 'ghi_chu', 'da_xoa'];

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function auth_(pw) { const p = PropertiesService.getScriptProperties().getProperty('PASSWORD'); return !!p && pw === p; }
function sh_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }

function doGet(e) {
  if (!auth_(e.parameter.pw)) return out_({ok: false, err: 'auth'});
  const luot = sh_('luot_do').getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    id_luot: r[0], thoi_gian: r[1], id_duong: r[2], goc_do: r[3], chieu: r[4],
    vi_tri: r[6], nguoi_do: r[7], ghi_chu: r[8], da_xoa: r[9] === true || r[9] === 'TRUE'
  }));
  const loai = {};
  sh_('tuyen').getDataRange().getValues().slice(1).forEach(r => { if (r[0]) loai[r[0]] = r[8] || ''; });
  const c = sh_('cau_hinh');
  return out_({ok: true, luot, loai, min: c.getRange('B1').getValue(), max: c.getRange('B2').getValue()});
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (!auth_(d.pw)) return out_({ok: false, err: 'auth'});
    const s = sh_('luot_do'), ids = s.getRange(1, 1, Math.max(s.getLastRow(), 1), 1).getValues().map(r => r[0]);
    (d.add || []).forEach(l => {
      if (ids.indexOf(l.id_luot) >= 0) return;               // chống ghi trùng khi gửi lại
      const row = s.getLastRow() + 1;
      s.getRange(row, 1, 1, 10).setValues([[l.id_luot, l.thoi_gian, l.id_duong, Number(l.goc_do), l.chieu, '', l.vi_tri || '', l.nguoi_do || '', l.ghi_chu || '', '']]);
      s.getRange(row, 6).setFormula('=IF(E' + row + '="len",D' + row + ',-D' + row + ')');
      ids.push(l.id_luot);
    });
    (d.del || []).forEach(id => { const i = ids.indexOf(id); if (i > 0) s.getRange(i + 1, 10).setValue(true); });
    const t = sh_('tuyen'), tid = t.getRange(1, 1, t.getLastRow(), 1).getValues().map(r => r[0]);
    Object.keys(d.type || {}).forEach(k => { const i = tid.indexOf(k); if (i > 0) t.getRange(i + 1, 9).setValue(d.type[k]); });
    return out_({ok: true});
  } catch (err) { return out_({ok: false, err: String(err)}); }
  finally { lock.releaseLock(); }
}

/** Chạy một lần để tạo cấu trúc sheet. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const mk = (n, hdr) => { const s = ss.getSheetByName(n) || ss.insertSheet(n); if (!s.getLastRow()) s.getRange(1, 1, 1, hdr.length).setValues([hdr]); s.setFrozenRows(1); return s; };
  mk('tuyen', ['id_duong', 'ma_duong', 'ten_duong', 'do_dai_m', 'lng_dau', 'lat_dau', 'lng_cuoi', 'lat_cuoi', 'loai_tuyen']);
  mk('luot_do', LUOT_HDR);
  const c = ss.getSheetByName('cau_hinh') || ss.insertSheet('cau_hinh');
  c.getRange('A1:B2').setValues([['so_lan_toi_thieu', 3], ['do_lech_toi_da', 2]]);
  const t = mk('tong_hop', ['id_duong', 'so_lan_do', 'do_doc_do', 'do_lech', 'trang_thai', 'loai_tuyen']);
  const F = 'FILTER(luot_do!$F$2:$F,luot_do!$C$2:$C=$A2,luot_do!$J$2:$J<>TRUE)';
  const rows = [];
  for (let i = 2; i <= 53; i++) {
    const f = F.replace(/\$A2/g, '$A' + i);
    rows.push([
      '=IF(tuyen!A' + i + '="","",tuyen!A' + i + ')',
      '=IFERROR(ROWS(' + f + '),0)',
      '=IFERROR(ROUND(MEDIAN(' + f + '),1),"")',
      '=IFERROR(MAX(' + f + ')-MIN(' + f + '),"")',
      '=IF(B' + i + '=0,"chua_do",IF(B' + i + '<cau_hinh!$B$1,"thieu",IF(D' + i + '>cau_hinh!$B$2,"lech_lon","dat")))',
      '=tuyen!I' + i
    ]);
  }
  t.getRange(2, 1, rows.length, 6).setFormulas(rows);
}
