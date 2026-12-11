const SPREADSHEET_ID = "1rIIM3yJUJZu7HEDSnj5Yk1zeJ910CLkx6nADT4CCxow";

function getSS() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

function khoiTaoCauTrucSheet() {
  const ss = getSS();
  const setup = (name, headers, sample) => {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(headers);
      if (sample) sh.appendRow(sample);
    }
  };
  setup("BieuPhi", ["NhomHang","TyLe_BHKV","TyLe_BHRV","TyLe_BVMH","TyLe_BH11","TyLe_BHMR","PhiMin"], ["Điện Thoại",3.5,5,4.5,5.5,4,150000]);
  setup("PVI", ["TenGoi","NhomHang","GiaTu","GiaDen","TyLePct","PhiMin"], ["PVI Rơi vỡ cơ bản","ALL",0,15000000,4.2,180000]);
  setup("BH_Tho", ["TenGoi","NhomHang","GiaTu","GiaDen","TyLePct","PhiMin"], ["Gói Thợ Lắp đặt & BH 12T","ALL",0,10000000,3.0,150000]);
  setup("BangGiaLoi", ["Hang","MaLoi","TenLoi","GiaBan","ChuKy"], ["Karofi","KRF-123","Bộ 3 lõi thô 1-2-3",290000,"6 tháng"]);
  setup("SanPham", ["TenSP","NhomHang","GiaNiemYet","GiaKM"], ["iPhone 15 128GB","Điện Thoại",22990000,19690000]);
  setup("LichSuTuVan", ["ThoiGian","ChiTietDon","TongTienMat","TongPhaiTra","ChenhLech"], null);
}

function traJson(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ===== SO SÁNH GIÁ 4 WEBSITE (thời gian thực, không lưu cache) =====
// Chỉ gọi đúng 4 website cố định bên dưới, từ khóa được mã hóa.
const GIA_RE = /(\d{1,3}(?:\.\d{3})+)\s*(?:₫|đ)/g;

function soGia(t) { return parseInt(String(t).replace(/\./g, ""), 10); }
function lamSach(t) { return String(t).replace(/<[^>]+>/g, " ").replace(/&amp;/g, "&").replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/\s+/g, " ").trim(); }
function tuyetDoi(link, host) {
  link = String(link).replace(/&amp;/g, "&");
  if (link.indexOf("/") === 0 && link.indexOf("//") !== 0) link = host + link;
  return link.indexOf(host) === 0 ? link : "";
}

// Ảnh sản phẩm: bỏ icon, svg, huy hiệu, khung quà; ưu tiên ảnh có alt trùng từ đầu tên
function layAnh(b, ten) {
  const imgs = b.match(/<img\b[^>]*>/gi) || [];
  const tot = [];
  imgs.forEach((t) => {
    const sm = /\b(?:data-src|src)="(https?:[^"]+)"/i.exec(t);
    if (!sm) return;
    const src = sm[1].replace(/&amp;/g, "&");
    if (/\.svg|icon|advertises|artboard|sticker|logo|khungqua|voucher|promotion|badge/i.test(src)) return;
    const alt = (/alt="([^"]*)"/i.exec(t) || [, ""])[1].toLowerCase();
    tot.push({ src: src, uuTien: ten && alt && alt.indexOf(String(ten).toLowerCase().split(" ")[0]) >= 0 });
  });
  const u = tot.filter((x) => x.uuTien)[0] || tot[0];
  return u ? u.src : "";
}
function chiTiet(b, ten) {
  const q = /Quà\s*(\d{1,3}(?:\.\d{3})+)/i.exec(b);
  return {
    anh: layAnh(b, ten),
    qua: q ? soGia(q[1]) : 0,
    traGop0: /Trả\s*(?:góp|chậm)\s*0\s*%/i.test(b),
    hetHang: /hết hàng|ngừng kinh doanh|tạm hết/i.test(b)
  };
}

// Điện Máy Chợ Lớn và mẫu chung (<li> có <h3> + <a href> + giá); giá gạch nằm sau class chứa "old"
function phanTichSanPham(html, host, max) {
  const out = [], seen = {};
  const re = /<li\b[^>]*>([\s\S]*?)<\/li>/gi;
  let m;
  while ((m = re.exec(html)) && out.length < max) {
    const b = m[1];
    const h3 = /<h3\b[^>]*>([\s\S]*?)<\/h3>/i.exec(b);
    const a = /<a\b[^>]*href="([^"]+)"/i.exec(b);
    if (!h3 || !a) continue;
    const link = tuyetDoi(a[1], host);
    const ten = lamSach(h3[1]);
    const gia = /(\d{1,3}(?:\.\d{3})+)\s*(?:₫|đ)/.exec(b);
    if (!link || seen[link] || !ten || !gia) continue;
    const price = soGia(gia[1]);
    const o = /(?:price-old|old-price|price-origin|<del|<strike|<s>)[\s\S]{0,300}?(\d{1,3}(?:\.\d{3})+)\s*(?:₫|đ)/i.exec(b);
    let old = o ? soGia(o[1]) : 0;
    if (old <= price) old = 0;
    seen[link] = true;
    out.push(Object.assign({ ten: ten, gia: price, giaGoc: old, link: link }, chiTiet(b, ten)));
  }
  return out;
}

// Viettel Store: thẻ <a ... data-name data-price> và <div class="price-old">
function phanTichViettel(html, host, max) {
  const out = [], seen = {};
  const parts = html.split('product-info-container');
  for (let i = 1; i < parts.length && out.length < max; i++) {
    const b = parts[i];
    const a = /<a\b[^>]*href="([^"]+)"[^>]*data-name="([^"]*)"[^>]*data-price="([\d.]+(?:[eE][+-]?\d+)?)"/i.exec(b);
    if (!a) continue;
    const link = tuyetDoi(a[1], host);
    const gia = Math.round(parseFloat(a[3]));
    if (!link || seen[link] || !gia) continue;
    const o = /class="price-old"[^>]*>\s*(\d{1,3}(?:\.\d{3})+)/i.exec(b);
    let old = o ? soGia(o[1]) : 0;
    if (old <= gia) old = 0;
    seen[link] = true;
    out.push(Object.assign({ ten: lamSach(a[2]), gia: gia, giaGoc: old, link: link }, chiTiet(b, lamSach(a[2]))));
  }
  return out;
}

// FPT Shop: <a href><div><p>[giá gạch + -%]</p><p>giá bán</p>...</div><h3>tên</h3></a>
function phanTichFpt(html, host, max) {
  const out = [], seen = {};
  const re = /<a\b[^>]*href="([^"]+)"[^>]*>((?:(?!<\/a>)[\s\S]){0,1500}?)<h3\b[^>]*>([\s\S]*?)<\/h3>\s*<\/a>/gi;
  let m;
  while ((m = re.exec(html)) && out.length < max) {
    const link = tuyetDoi(m[1], host);
    if (!link || seen[link]) continue;
    const gias = [];
    let p;
    const pr = new RegExp(GIA_RE.source, "g");
    while ((p = pr.exec(m[2]))) gias.push(soGia(p[1]));
    if (!gias.length) continue;
    const giamPhanTram = /-\s*\d+\s*%/.test(m[2]);
    const gia = giamPhanTram && gias.length > 1 ? gias[1] : gias[0];
    const old = giamPhanTram && gias.length > 1 && gias[0] > gia ? gias[0] : 0;
    seen[link] = true;
    const truoc = html.slice(Math.max(0, m.index - 3500), m.index);
    const ten = lamSach(m[3]);
    out.push(Object.assign({ ten: ten, gia: gia, giaGoc: old, link: link }, chiTiet(m[2], ten), { anh: layAnh(truoc, ten) || layAnh(m[2], ten) }));
  }
  return out;
}

const SO_SANH_SITES = [
  { ma: "dmx", ten: "Điện Máy Xanh", host: "https://www.dienmayxanh.com", parse: phanTichSanPham, url: (q) => "https://www.dienmayxanh.com/tim-kiem?key=" + encodeURIComponent(q) },
  { ma: "dmcl", ten: "Điện Máy Chợ Lớn", host: "https://dienmaycholon.com", parse: phanTichSanPham, url: (q) => "https://dienmaycholon.com/search?q=" + encodeURIComponent(q) },
  { ma: "fpt", ten: "FPT Shop", host: "https://fptshop.com.vn", parse: phanTichFpt, url: (q) => "https://fptshop.com.vn/tim-kiem?s=" + encodeURIComponent(q) },
  { ma: "vt", ten: "Viettel Store", host: "https://viettelstore.vn", parse: phanTichViettel, url: (q) => "https://viettelstore.vn/ket-qua-tim-kiem.html?keyword=" + encodeURIComponent(q) }
];

function docSite(st, urlTim, opt, res) {
  try {
    const r = res || UrlFetchApp.fetch(urlTim, opt);
    const code = r.getResponseCode();
    if (code !== 200) return { ma: st.ma, ten: st.ten, urlTim: urlTim, ok: false, loi: "Website trả về mã " + code, items: [] };
    const items = st.parse(r.getContentText(), st.host, 20);
    return { ma: st.ma, ten: st.ten, urlTim: urlTim, ok: true, loi: items.length ? "" : "Không đọc được sản phẩm nào (không có kết quả hoặc website đổi giao diện)", items: items };
  } catch (err) {
    return { ma: st.ma, ten: st.ten, urlTim: urlTim, ok: false, loi: String(err.message || err), items: [] };
  }
}

function timGiaDoiThu(q, dsSite) {
  q = String(q || "").replace(/\s+/g, " ").trim().slice(0, 80);
  if (q.length < 2) return { error: "Từ khóa quá ngắn" };
  const ma = String(dsSite || "").split(",").map((x) => x.trim()).filter((x) => x);
  const sites = ma.length ? SO_SANH_SITES.filter((st) => ma.indexOf(st.ma) >= 0) : SO_SANH_SITES;
  if (!sites.length) return { error: "Không có website hợp lệ" };
  const opt = {
    muteHttpExceptions: true, followRedirects: true,
    headers: { "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36", "Accept-Language": "vi-VN,vi;q=0.9" }
  };
  const reqs = sites.map((st) => Object.assign({ url: st.url(q) }, opt));
  let resps;
  try { resps = UrlFetchApp.fetchAll(reqs); } catch (err) { resps = null; }
  const ketQua = sites.map((st, i) => {
    let kq = docSite(st, reqs[i].url, opt, resps ? resps[i] : null);
    // Không có kết quả: thử lại 1 lần với từ khóa bỏ bớt từ cuối
    const tu = q.split(" ");
    if (kq.ok && !kq.items.length && tu.length > 2) {
      const q2 = tu.slice(0, -1).join(" ");
      const kq2 = docSite(st, st.url(q2), opt, null);
      if (kq2.items.length) { kq2.qDung = q2; kq = kq2; }
    }
    return kq;
  });
  return { q: q, luc: new Date().toISOString(), sites: ketQua };
}

// Chỉ đọc đúng các tab cố định, không nhận tên tab từ đường link
function doGet(e) {
  if (e && e.parameter && e.parameter.q) return traJson(timGiaDoiThu(e.parameter.q, e.parameter.sites));
  const ss = getSS();
  const read = (name) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    const d = sh.getDataRange().getValues();
    const h = d[0];
    return d.slice(1).map(r => { let o = {}; h.forEach((k, i) => { if (k) o[k] = r[i]; }); return o; });
  };
  return traJson({
    bieuPhi: read("BieuPhi"),
    pvi: read("PVI"),
    bhTho: read("BH_Tho"),
    bangGiaLoi: read("BangGiaLoi"),
    sanPham: read("SanPham")
  });
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d.chiTietDon) throw new Error("Thiếu chi tiết đơn");
    // Chặn nội dung bị Sheet hiểu thành công thức
    const sach = (v) => { const s = String(v || "").slice(0, 5000); return /^[=+\-@]/.test(s) ? "'" + s : s; };
    const ss = getSS();
    const sh = ss.getSheetByName("LichSuTuVan") || ss.insertSheet("LichSuTuVan");
    sh.appendRow([new Date(), sach(d.chiTietDon), sach(d.tongTienMat), sach(d.tongPhaiTra), sach(d.chenhLech)]);
    return traJson({ status: "ok" });
  } catch (err) {
    return traJson({ status: "error", message: String(err.message || err) });
  }
}
