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
  SAU_CLAUDE: '3. Chờ quay/ảnh',   // theo SOP tab Huong_Dan_Phoi_Hop
  DA_DUYET: '5.',
  DA_DANG: '6. Đã đăng',
  LOI: '4. Chờ duyệt',           // đăng lỗi -> trả về Leader kiểm tra lại
};

// Tên cột trong hàng tiêu đề (script tự tìm vị trí cột theo tên).
const COL = {
  ngay: 'Ngày đăng dự kiến',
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

const SHEET_CHINH = 'Quan_Ly_Content_Tong';
const SHEET_PROMPT = 'Mau_Prompt_Claude';
const SHEET_KICH_BAN = 'Kich_Ban_Tra_Loi';
const SHEET_LOG = 'Log_Tra_Loi';
const GIO_VANG = [[11, 30], [19, 30]];   // khung giờ vàng đăng bài theo SOP

const MAX_BAI_MOI_LAN = 1;        // số bài đăng tối đa mỗi khung giờ
const MAX_TRA_LOI_MOI_LAN = 20;   // số bình luận trả lời tối đa mỗi lần chạy
const SO_BAI_QUET = 15;           // quét bình luận trên N bài gần nhất

// ===================== MENU =====================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🤖 Tự động FB')
    .addItem('1. Cài đặt (Page ID, Token, API key)', 'caiDat')
    .addItem('2. Tạo tab Kich_Ban_Tra_Loi (nếu chưa có)', 'taoSheetKichBan')
    .addSeparator()
    .addItem('Claude viết các dòng "2. Cần Claude viết"', 'claudeVietNoiDung')
    .addItem('Đăng ngay các bài đã duyệt', 'dangBaiDaDuyet')
    .addItem('Trả lời bình luận ngay', 'traLoiBinhLuan')
    .addSeparator()
    .addItem('Bật chạy tự động (đăng 11h30 & 19h30, trả lời mỗi 15 phút)', 'batTuDong')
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
  if (!hoi('ANTHROPIC_API_KEY', 'Anthropic API key (cho Claude viết bài — có thể bỏ qua)')) return;
  hoi('EMAIL_THONG_BAO', 'Email nhận link bài sau khi đăng (nhiều email cách nhau dấu phẩy). Để trống = gửi về email chủ sheet');
  ui.alert('Đã lưu cài đặt. Bấm "Kiểm tra kết nối Fanpage" để thử.');
}

function batTuDong() {
  tatTuDong();
  for (const [h, m] of GIO_VANG) {
    ScriptApp.newTrigger('dangBaiDaDuyet').timeBased().atHour(h).nearMinute(m).everyDays(1)
      .inTimezone('Asia/Ho_Chi_Minh').create();
  }
  ScriptApp.newTrigger('traLoiBinhLuan').timeBased().everyMinutes(15).create();
  SpreadsheetApp.getUi().alert('Đã bật: đăng bài lúc ~11h30 và ~19h30 hằng ngày, trả lời bình luận mỗi 15 phút.');
}

function tatTuDong() {
  ScriptApp.getProjectTriggers()
    .filter(t => ['dangBaiDaDuyet', 'traLoiBinhLuan'].includes(t.getHandlerFunction()))
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function kiemTraKetNoi() {
  const ui = SpreadsheetApp.getUi();
  const { pageId } = cauHinh_();
  const me = graph_('get', '/me', { fields: 'id,name' });
  if (String(me.id) !== String(pageId)) {
    let goiY = '';
    try {
      const ds = graph_('get', '/me/accounts', { fields: 'id,name' }).data || [];
      if (ds.length) goiY = '\n\nCác Fanpage token này quản lý:\n' + ds.map(p => `- ${p.name}: ID ${p.id}`).join('\n');
    } catch (e) { /* bỏ qua */ }
    ui.alert('❌ SAI LOẠI TOKEN',
      `Token đang nhập là của "${me.name}" (ID ${me.id}), không phải của Fanpage có ID ${pageId}.\n\n` +
      'Cần nhập PAGE TOKEN: trong Graph API Explorer gọi "me/accounts", lấy "access_token" và "id" của đúng Fanpage.' + goiY,
      ui.ButtonSet.OK);
    return;
  }
  ui.alert(`✅ Kết nối OK: đúng Page token của Fanpage "${me.name}" (ID ${me.id}).`);
}

// ===================== ĐỌC SHEET =====================

function sheetChinh_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_CHINH) || ss.getSheets()[0];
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
  for (const k of ['ngay', 'trangThai', 'caption', 'kenh', 'linkBai']) {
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
  const mauPrompt = docMauPrompt_();
  let dem = 0;
  for (let i = hdrIdx + 1; i < values.length; i++) {
    const r = values[i];
    if (!String(r[c.trangThai]).startsWith(STATUS.CAN_CLAUDE)) continue;
    const chuDe = String(r[c.chuDe] || '').trim();
    if (!chuDe) continue;

    const out = goiClaude_(anthropicKey, mauPrompt, {
      nhom: r[c.nhom], chuDe, kenh: r[c.kenh], nhap: r[c.caption],
    });
    ghiO_(sh, i, c.caption, out.caption);
    if (c.visual >= 0) ghiO_(sh, i, c.visual, out.visual);
    if (c.voice >= 0) ghiO_(sh, i, c.voice, out.voiceover);
    ghiO_(sh, i, c.trangThai, STATUS.SAU_CLAUDE);
    ghiChu_(sh, i, c, `Claude viết lúc ${new Date().toLocaleString('vi-VN')}, cần hiệu đính`);
    dem++;
  }
  toast_(`Claude đã viết ${dem} bài, chuyển sang "${STATUS.SAU_CLAUDE}".`);
}

/** Lấy Prompt 2 (có biến {{Chủ_đề...}}) từ tab Mau_Prompt_Claude để đội Content tự sửa prompt trong sheet. */
function docMauPrompt_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PROMPT);
  if (!sh) return '';
  for (const row of sh.getDataRange().getValues()) {
    for (const cell of row) {
      if (/\{\{Chủ_đề/.test(String(cell))) return String(cell);
    }
  }
  return '';
}

function goiClaude_(apiKey, mauPrompt, d) {
  const yeuCau = mauPrompt
    ? mauPrompt.replace(/\{\{Chủ_đề[^}]*\}\}/g, d.chuDe).replace(/\{\{Nhóm[^}]*\}\}/g, d.nhom)
    : `Bạn là copywriter cho dịch vụ ỦY THÁC XUẤT NHẬP KHẨU chính ngạch tại Việt Nam.
Viết 01 bài Facebook và 01 kịch bản video 60s cho chủ đề "${d.chuDe}" (nhóm "${d.nhom}").`;
  const prompt =
`${yeuCau}

Kênh đăng: ${d.kenh}
${d.nhap ? 'Bản nháp hiện có (có thể dùng lại ý):\n' + d.nhap + '\n' : ''}
Chính xác về nghiệp vụ hải quan. Không bịa số hiệu văn bản pháp luật nếu không chắc chắn.

ĐỊNH DẠNG TRẢ VỀ: DUY NHẤT một JSON hợp lệ, không markdown, gồm 3 khóa:
{"caption": "toàn bộ PHẦN 1 (caption Facebook kèm hashtag)",
 "visual": "phần [VISUAL] của kịch bản, mỗi phân cảnh một dòng",
 "voiceover": "phần [VOICEOVER], dạng [Hook] ... [Body] ... [CTA] ..."}`;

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
        guiEmail_(`✅ Đã đăng: ${tieuDe_(caption)}`,
          `Bài số ${r[0]} đã đăng lên Fanpage lúc ${new Date().toLocaleString('vi-VN')}.\n\nLink bài: ${link}\n\nChủ đề: ${r[c.chuDe]}\n\nSheet: ${SpreadsheetApp.getActiveSpreadsheet().getUrl()}`);
      } catch (e) {
        ghiO_(sh, i, c.trangThai, STATUS.LOI);
        ghiChu_(sh, i, c, `LỖI ĐĂNG TỰ ĐỘNG ${new Date().toLocaleString('vi-VN')}: ${e.message}`);
        guiEmail_(`⚠️ Đăng lỗi: ${tieuDe_(caption)}`,
          `Bài số ${r[0]} đăng không thành công, đã trả về "4. Chờ duyệt".\n\nLỗi: ${e.message}\n\nSheet: ${SpreadsheetApp.getActiveSpreadsheet().getUrl()}`);
      }
      dem++;
    }
    toast_(`Đã xử lý ${dem} bài.`);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Đăng 1 bài. Cột J có thể là link 1 file hoặc link folder Drive (theo SOP đội Media dán link folder):
 *   - có video  -> đăng video (lấy video đầu tiên)
 *   - có ảnh    -> đăng 1 ảnh, hoặc album nhiều ảnh (tối đa 10)
 *   - không có  -> đăng bài chữ
 * Trả về link bài viết.
 */
function dangMotBai_(pageId, caption, driveLink) {
  const { anh, video } = layMedia_(driveLink);
  let postId;
  if (video) {
    const res = graph_('post', `/${pageId}/videos`, { description: caption, source: video.getBlob() }, true);
    postId = res.id;
  } else if (anh.length === 1) {
    const res = graph_('post', `/${pageId}/photos`, { caption, source: anh[0].getBlob() });
    postId = res.post_id || res.id;
  } else if (anh.length > 1) {
    const media = anh.slice(0, 10).map(f => {
      const r = graph_('post', `/${pageId}/photos`, { source: f.getBlob(), published: 'false' });
      return { media_fbid: r.id };
    });
    const payload = { message: caption };
    media.forEach((m, k) => { payload[`attached_media[${k}]`] = JSON.stringify(m); });
    postId = graph_('post', `/${pageId}/feed`, payload).id;
  } else {
    postId = graph_('post', `/${pageId}/feed`, { message: caption }).id;
  }
  return `https://www.facebook.com/${postId}`;
}

function layMedia_(driveLink) {
  const out = { anh: [], video: null };
  const id = (String(driveLink).match(/[-\w]{25,}/) || [])[0];
  if (!id) return out;
  let files = [];
  const laFolder = /\/folders\//.test(driveLink) ||
    DriveApp.getFileById(id).getMimeType() === MimeType.FOLDER;
  if (laFolder) {
    const it = DriveApp.getFolderById(id).getFiles();
    while (it.hasNext()) files.push(it.next());
    files.sort((x, y) => x.getName().localeCompare(y.getName())); // ảnh đặt tên 01, 02... để giữ thứ tự
  } else {
    files = [DriveApp.getFileById(id)];
  }
  for (const f of files) {
    const mime = f.getMimeType();
    if (mime.startsWith('video/') && !out.video) out.video = f;
    else if (mime.startsWith('image/')) out.anh.push(f);
  }
  return out;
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
    if (!shKB || !shLog) throw new Error('Chưa có tab Kich_Ban_Tra_Loi / Log_Tra_Loi. Chạy menu "2. Tạo tab Kich_Ban_Tra_Loi".');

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

/** Gửi email thông báo; email lỗi không làm hỏng việc đăng bài. */
function guiEmail_(tieuDe, noiDung) {
  try {
    const den = PropertiesService.getScriptProperties().getProperty('EMAIL_THONG_BAO') ||
      Session.getEffectiveUser().getEmail();
    if (den) MailApp.sendEmail(den, tieuDe, noiDung);
  } catch (e) {
    console.log('Không gửi được email: ' + e.message);
  }
}

function tieuDe_(caption) {
  const dong = String(caption).split('\n')[0].trim();
  return dong.length > 70 ? dong.slice(0, 70) + '…' : dong;
}

function toast_(msg) {
  try { SpreadsheetApp.getActiveSpreadsheet().toast(msg, '🤖 Tự động FB', 5); } catch (e) { /* chạy bằng trigger */ }
  console.log(msg);
}
