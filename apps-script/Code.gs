/**
 * HỆ THỐNG TỰ ĐỘNG CONTENT FACEBOOK — gắn vào Google Sheet điều phối content.
 *
 * 3 chức năng:
 *   1. claudeVietNoiDung(): dòng "2. Cần Claude viết" -> Claude viết Caption + Kịch bản
 *      -> chuyển sang "4. Chờ duyệt" (người duyệt vẫn kiểm tra trước khi đăng).
 *   2. dangBaiDaDuyet(): dòng "5. Approved" + kênh có FB/Facebook + đến ngày đăng
 *      -> đăng lên Fanpage (kèm ảnh/video từ link Drive nếu có)
 *      -> ghi link bài, chuyển "6. Đã đăng".
 *   3. traLoiBinhLuan(): đọc bình luận mới trên các bài của CHÍNH Fanpage,
 *      khớp từ khóa trong sheet "Kịch bản trả lời" -> trả lời công khai và/hoặc nhắn tin riêng.
 *
 * Chỉ thao tác trên Fanpage của mình qua Graph API chính thức. Không comment vào bài của người khác.
 */

const GRAPH = 'https://graph.facebook.com/v23.0';

const STATUS = {
  CAN_CLAUDE: '2.',
  CHO_DUYET: '4. Chờ duyệt',
  DA_DUYET: '5.',
  DA_DANG: '6. Đã đăng',
  LOI: '⚠️ Lỗi đăng',
};

// Tên cột trong hàng tiêu đề (script tự tìm vị trí cột theo tên).
const COL = {
  ngay: 'Ngày',               // cột B — hàng tiêu đề để trống nên dùng vị trí mặc định
  nhom: 'Nhóm chủ đề',
  chuDe: 'Chủ đề / Ý tưởng gốc',
  kenh: 'Kênh đăng tải',
  trangThai: 'Trạng thái xử lý',
  caption: 'Nội dung Facebook (Caption)',
  visual: 'Kịch bản 60s - Phân cảnh (Visual)',
  voice: 'Kịch bản 60s - Lời thoại (Voiceover)',
  drive: 'Link Google Drive tư liệu',
  linkBai: 'Link bài đã đăng',
  ghiChu: 'Người phụ trách & Ghi chú',
};

const SHEET_KICH_BAN = 'Kịch bản trả lời';
const SHEET_LOG = 'Log trả lời';

const MAX_BAI_MOI_LAN = 1;        // số bài đăng tối đa mỗi lần chạy
const MAX_TRA_LOI_MOI_LAN = 20;   // số bình luận trả lời tối đa mỗi lần chạy
const SO_BAI_QUET = 15;           // quét bình luận trên N bài gần nhất

// ===================== MENU =====================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🤖 Tự động FB')
    .addItem('1. Cài đặt (Page ID, Token, API key)', 'caiDat')
    .addItem('2. Tạo sheet "Kịch bản trả lời"', 'taoSheetKichBan')
    .addSeparator()
    .addItem('Claude viết các dòng "2. Cần Claude viết"', 'claudeVietNoiDung')
    .addItem('Đăng ngay các bài đã duyệt', 'dangBaiDaDuyet')
    .addItem('Trả lời bình luận ngay', 'traLoiBinhLuan')
    .addSeparator()
    .addItem('Bật chạy tự động (đăng mỗi giờ, trả lời mỗi 15 phút)', 'batTuDong')
    .addItem('Tắt chạy tự động', 'tatTuDong')
    .addItem('Kiểm tra kết nối Fanpage', 'kiemTraKetNoi')
    .addToUi();
}

function caiDat() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const hoi = (key, label) => {
    const cur = props.getProperty(key);
    const r = ui.prompt(label, cur ? '(Đã có giá trị — để trống nếu giữ nguyên)' : '', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return false;
    const v = r.getResponseText().trim();
    if (v) props.setProperty(key, v);
    return true;
  };
  if (!hoi('FB_PAGE_ID', 'Facebook Page ID')) return;
  if (!hoi('FB_PAGE_TOKEN', 'Page Access Token (dài hạn)')) return;
  hoi('ANTHROPIC_API_KEY', 'Anthropic API key (cho Claude viết bài — có thể bỏ qua)');
  ui.alert('Đã lưu cài đặt. Bấm "Kiểm tra kết nối Fanpage" để thử.');
}

function batTuDong() {
  tatTuDong();
  ScriptApp.newTrigger('dangBaiDaDuyet').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('traLoiBinhLuan').timeBased().everyMinutes(15).create();
  SpreadsheetApp.getUi().alert('Đã bật: đăng bài mỗi giờ, trả lời bình luận mỗi 15 phút.');
}

function tatTuDong() {
  ScriptApp.getProjectTriggers()
    .filter(t => ['dangBaiDaDuyet', 'traLoiBinhLuan'].includes(t.getHandlerFunction()))
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function kiemTraKetNoi() {
  const { pageId } = cauHinh_();
  const res = graph_('get', `/${pageId}`, { fields: 'name,fan_count' });
  SpreadsheetApp.getUi().alert(`Kết nối OK: ${res.name} (${res.fan_count || 0} lượt thích)`);
}

// ===================== ĐỌC SHEET =====================

function sheetChinh_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

/** Tìm hàng tiêu đề (hàng chứa "Trạng thái xử lý") và map tên cột -> chỉ số (0-based). */
function bangDuLieu_() {
  const sh = sheetChinh_();
  const values = sh.getDataRange().getValues();
  const hdrIdx = values.findIndex(r => r.some(c => String(c).trim() === COL.trangThai));
  if (hdrIdx < 0) throw new Error(`Không tìm thấy hàng tiêu đề có cột "${COL.trangThai}"`);
  const hdr = values[hdrIdx].map(c => String(c).trim());
  const c = {};
  for (const [k, name] of Object.entries(COL)) c[k] = hdr.indexOf(name);
  if (c.ngay < 0) c.ngay = 1; // cột B chứa ngày nhưng tiêu đề để trống
  for (const k of ['trangThai', 'caption', 'kenh', 'linkBai']) {
    if (c[k] < 0) throw new Error(`Không tìm thấy cột "${COL[k]}"`);
  }
  return { sh, values, hdrIdx, c };
}

function ghiO_(sh, rowIdx0, colIdx0, value) {
  sh.getRange(rowIdx0 + 1, colIdx0 + 1).setValue(value);
}

function ghiChu_(sh, rowIdx0, c, text) {
  if (c.ghiChu < 0) return;
  const cell = sh.getRange(rowIdx0 + 1, c.ghiChu + 1);
  const cu = String(cell.getValue() || '');
  cell.setValue(cu ? `${cu}\n${text}` : text);
}

function cauHinh_() {
  const p = PropertiesService.getScriptProperties();
  const pageId = p.getProperty('FB_PAGE_ID');
  const token = p.getProperty('FB_PAGE_TOKEN');
  if (!pageId || !token) throw new Error('Chưa cài đặt Page ID / Token. Vào menu "🤖 Tự động FB" → "1. Cài đặt".');
  return { pageId, token, anthropicKey: p.getProperty('ANTHROPIC_API_KEY') };
}

// ===================== 1. CLAUDE VIẾT NỘI DUNG =====================

function claudeVietNoiDung() {
  const { anthropicKey } = cauHinh_();
  if (!anthropicKey) throw new Error('Chưa có ANTHROPIC_API_KEY trong Cài đặt.');
  const { sh, values, hdrIdx, c } = bangDuLieu_();
  let dem = 0;
  for (let i = hdrIdx + 1; i < values.length; i++) {
    const r = values[i];
    if (!String(r[c.trangThai]).startsWith(STATUS.CAN_CLAUDE)) continue;
    const chuDe = String(r[c.chuDe] || '').trim();
    if (!chuDe) continue;

    const out = goiClaude_(anthropicKey, {
      nhom: r[c.nhom], chuDe, kenh: r[c.kenh], nhap: r[c.caption],
    });
    ghiO_(sh, i, c.caption, out.caption);
    if (c.visual >= 0) ghiO_(sh, i, c.visual, out.visual);
    if (c.voice >= 0) ghiO_(sh, i, c.voice, out.voiceover);
    ghiO_(sh, i, c.trangThai, STATUS.CHO_DUYET);
    ghiChu_(sh, i, c, `Claude viết lúc ${new Date().toLocaleString('vi-VN')} — chờ duyệt`);
    dem++;
  }
  toast_(`Claude đã viết ${dem} bài, chuyển sang "Chờ duyệt".`);
}

function goiClaude_(apiKey, d) {
  const prompt =
`Bạn là copywriter cho dịch vụ ỦY THÁC XUẤT NHẬP KHẨU chính ngạch tại Việt Nam.
Viết nội dung cho chủ đề sau, chính xác về nghiệp vụ hải quan, không bịa số liệu/văn bản pháp luật không chắc chắn.

Nhóm chủ đề: ${d.nhom}
Chủ đề: ${d.chuDe}
Kênh: ${d.kenh}
${d.nhap ? 'Bản nháp hiện có (có thể dùng lại ý):\n' + d.nhap : ''}

Trả về DUY NHẤT một JSON hợp lệ, không markdown, dạng:
{"caption": "caption Facebook 80-150 từ, có tiêu đề in hoa + emoji, kết bằng 👉 lời kêu gọi",
 "visual": "[0-15s] ...\\n[15-40s] ...\\n[40-60s] ...",
 "voiceover": "[Hook] ...\\n[Body] ...\\n[CTA] ..."}`;

  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': apiKey, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({
      model: 'claude-sonnet-5-5',
      max_tokens: 2000,
      messages: [{ role: 'user', content: prompt }],
    }),
    muteHttpExceptions: true,
  });
  const body = JSON.parse(res.getContentText());
  if (res.getResponseCode() !== 200) throw new Error('Claude API lỗi: ' + res.getContentText());
  const text = body.content.filter(b => b.type === 'text').map(b => b.text).join('');
  const json = text.slice(text.indexOf('{'), text.lastIndexOf('}') + 1);
  return JSON.parse(json);
}

// ===================== 2. ĐĂNG BÀI LÊN FANPAGE =====================

function dangBaiDaDuyet() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const { pageId } = cauHinh_();
    const { sh, values, hdrIdx, c } = bangDuLieu_();
    const homNay = new Date();
    let dem = 0;

    for (let i = hdrIdx + 1; i < values.length && dem < MAX_BAI_MOI_LAN; i++) {
      const r = values[i];
      if (!String(r[c.trangThai]).startsWith(STATUS.DA_DUYET)) continue;
      if (!/fb|facebook/i.test(String(r[c.kenh]))) continue;
      if (String(r[c.linkBai] || '').trim()) continue; // đã có link -> đã đăng
      const ngay = r[c.ngay] instanceof Date ? r[c.ngay] : (r[c.ngay] ? new Date(r[c.ngay]) : null);
      if (ngay && !isNaN(ngay) && ngay > homNay) continue; // chưa tới ngày
      const caption = String(r[c.caption] || '').trim();
      if (!caption) continue;

      try {
        const link = dangMotBai_(pageId, caption, c.drive >= 0 ? String(r[c.drive] || '') : '');
        ghiO_(sh, i, c.linkBai, link);
        ghiO_(sh, i, c.trangThai, STATUS.DA_DANG);
        ghiChu_(sh, i, c, `Tự động đăng ${new Date().toLocaleString('vi-VN')}`);
      } catch (e) {
        ghiO_(sh, i, c.trangThai, STATUS.LOI);
        ghiChu_(sh, i, c, `Lỗi đăng: ${e.message}`);
      }
      dem++;
    }
    toast_(`Đã xử lý ${dem} bài.`);
  } finally {
    lock.releaseLock();
  }
}

/** Đăng 1 bài; nếu có link Drive tới ảnh/video thì đăng kèm. Trả về link bài viết. */
function dangMotBai_(pageId, caption, driveLink) {
  const fileId = (driveLink.match(/[-\w]{25,}/) || [])[0];
  let res;
  if (fileId) {
    const file = DriveApp.getFileById(fileId);
    const mime = file.getMimeType();
    if (mime.startsWith('image/')) {
      res = graph_('post', `/${pageId}/photos`, { caption, source: file.getBlob() });
    } else if (mime.startsWith('video/')) {
      res = graph_('post', `/${pageId}/videos`, { description: caption, source: file.getBlob() }, true);
    }
    // Thư mục hoặc loại file khác: bỏ qua media, chỉ đăng chữ.
  }
  if (!res) res = graph_('post', `/${pageId}/feed`, { message: caption });

  const postId = res.post_id || res.id;
  return `https://www.facebook.com/${postId}`;
}

// ===================== 3. TRẢ LỜI BÌNH LUẬN TRÊN FANPAGE =====================

function taoSheetKichBan() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_KICH_BAN);
  if (!sh) {
    sh = ss.insertSheet(SHEET_KICH_BAN);
    sh.getRange(1, 1, 1, 4).setValues([[
      'Từ khóa (cách nhau dấu phẩy)', 'Trả lời công khai dưới bình luận', 'Nhắn tin riêng (Messenger)', 'Bật (TRUE/FALSE)',
    ]]).setFontWeight('bold');
    sh.getRange(2, 1, 4, 4).setValues([
      ['excel, file, tính chi phí', 'Dạ em đã gửi file Excel tính chi phí vào tin nhắn cho anh/chị rồi ạ, anh/chị kiểm tra inbox giúp em nhé! 📩',
        'Chào anh/chị, em gửi file Excel tính chi phí nhập khẩu chính ngạch: [DÁN LINK]. Cần tư vấn thêm anh/chị nhắn em nhé!', true],
      ['biểu thuế, mã hs, hs code', 'Dạ em gửi tài liệu tra cứu mã HS mới nhất qua tin nhắn rồi ạ 📩',
        'Em gửi anh/chị tài liệu tra cứu mã HS & biểu thuế mới nhất: [DÁN LINK]', true],
      ['giá, phí, báo giá, bao nhiêu', 'Dạ chi phí phụ thuộc mặt hàng và tuyến vận chuyển, em đã inbox để tư vấn chi tiết cho anh/chị ạ!',
        'Chào anh/chị, anh/chị cho em xin: tên hàng, số lượng/khối lượng, nơi lấy hàng và nơi giao để em báo giá ủy thác chính xác nhé!', true],
      ['c/o, form e', 'Dạ anh/chị gửi bản nháp C/O qua tin nhắn để chuyên viên bên em kiểm tra miễn phí nhé!', '', true],
    ]);
    sh.setColumnWidths(1, 3, 320);
  }
  if (!ss.getSheetByName(SHEET_LOG)) {
    ss.insertSheet(SHEET_LOG).appendRow(['Thời gian', 'Comment ID', 'Người bình luận', 'Nội dung', 'Từ khóa', 'Kết quả']);
  }
  ss.setActiveSheet(sh);
}

function traLoiBinhLuan() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const { pageId } = cauHinh_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const shKB = ss.getSheetByName(SHEET_KICH_BAN);
    const shLog = ss.getSheetByName(SHEET_LOG);
    if (!shKB || !shLog) throw new Error('Chưa có sheet kịch bản. Chạy menu "2. Tạo sheet Kịch bản trả lời".');

    const kichBan = shKB.getDataRange().getValues().slice(1)
      .filter(r => r[0] && String(r[3]).toUpperCase() !== 'FALSE')
      .map(r => ({
        tuKhoa: String(r[0]).split(',').map(s => s.trim().toLowerCase()).filter(Boolean),
        congKhai: String(r[1] || '').trim(),
        rieng: String(r[2] || '').trim(),
      }));
    const daXuLy = new Set(shLog.getDataRange().getValues().slice(1).map(r => String(r[1])));

    const posts = graph_('get', `/${pageId}/posts`, {
      limit: SO_BAI_QUET,
      fields: 'id,comments.limit(100).filter(stream).order(reverse_chronological){id,message,from,created_time}',
    }).data || [];

    let dem = 0;
    for (const p of posts) {
      for (const cm of (p.comments && p.comments.data) || []) {
        if (dem >= MAX_TRA_LOI_MOI_LAN) break;
        if (daXuLy.has(cm.id)) continue;
        if (cm.from && cm.from.id === pageId) continue; // bình luận của chính Page
        const msg = String(cm.message || '').toLowerCase();
        const kb = kichBan.find(k => k.tuKhoa.some(t => msg.includes(t)));
        const nguoi = (cm.from && cm.from.name) || '';
        if (!kb) {
          shLog.appendRow([new Date(), cm.id, nguoi, cm.message, '', 'Không khớp từ khóa']);
          daXuLy.add(cm.id);
          continue;
        }
        const ketQua = [];
        try {
          if (kb.congKhai) { graph_('post', `/${cm.id}/comments`, { message: kb.congKhai }); ketQua.push('Đã trả lời'); }
        } catch (e) { ketQua.push('Lỗi trả lời: ' + e.message); }
        try {
          if (kb.rieng) {
            graph_('post', `/${pageId}/messages`, {
              recipient: JSON.stringify({ comment_id: cm.id }),
              message: JSON.stringify({ text: kb.rieng }),
            });
            ketQua.push('Đã nhắn riêng');
          }
        } catch (e) { ketQua.push('Lỗi nhắn riêng: ' + e.message); }
        shLog.appendRow([new Date(), cm.id, nguoi, cm.message, kb.tuKhoa.join(', '), ketQua.join(' | ')]);
        daXuLy.add(cm.id);
        dem++;
        Utilities.sleep(1500); // giãn cách cho tự nhiên, tránh giới hạn tốc độ
      }
    }
    toast_(`Đã trả lời ${dem} bình luận.`);
  } finally {
    lock.releaseLock();
  }
}

// ===================== TIỆN ÍCH =====================

function graph_(method, path, params, isVideo) {
  const { token } = cauHinh_();
  const base = isVideo ? 'https://graph-video.facebook.com/v23.0' : GRAPH;
  let res;
  if (method === 'get') {
    const qs = Object.entries(Object.assign({}, params, { access_token: token }))
      .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`).join('&');
    res = UrlFetchApp.fetch(`${base}${path}?${qs}`, { muteHttpExceptions: true });
  } else {
    res = UrlFetchApp.fetch(`${base}${path}`, {
      method: 'post',
      payload: Object.assign({}, params, { access_token: token }),
      muteHttpExceptions: true,
    });
  }
  const body = JSON.parse(res.getContentText() || '{}');
  if (body.error) throw new Error(`${body.error.message} (code ${body.error.code})`);
  return body;
}

function toast_(msg) {
  try { SpreadsheetApp.getActiveSpreadsheet().toast(msg, '🤖 Tự động FB', 5); } catch (e) { /* chạy bằng trigger */ }
  console.log(msg);
}
