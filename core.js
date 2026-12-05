/* Các hàm thuần (không phụ thuộc Word/DOM) – dùng được cả trong trình duyệt lẫn Node để kiểm thử. */
(function (root) {
  'use strict';

  var PT_PER_CM = 72 / 2.54;

  /** "1-3, 5, 8-" -> [1,2,3,5,8,...total]. Rỗng hoặc "all" -> tất cả trang. */
  function parsePageRanges(input, total) {
    var s = String(input || '').trim().toLowerCase();
    var out = [], seen = {}, i;
    if (!s || s === 'all' || s === 'tất cả' || s === 'tat ca') {
      for (i = 1; i <= total; i++) out.push(i);
      return out;
    }
    var parts = s.split(/[,;\s]+/);
    for (var k = 0; k < parts.length; k++) {
      var part = parts[k];
      if (!part) continue;
      var a, b, m = part.match(/^(\d*)-(\d*)$/);
      if (m) {
        if (!m[1] && !m[2]) throw new Error('Khoảng trang không hợp lệ: "' + part + '"');
        a = m[1] ? parseInt(m[1], 10) : 1;
        b = m[2] ? parseInt(m[2], 10) : total;
      } else if (/^\d+$/.test(part)) {
        a = b = parseInt(part, 10);
      } else {
        throw new Error('Khoảng trang không hợp lệ: "' + part + '"');
      }
      if (a < 1 || b > total || a > b) {
        throw new Error('Trang "' + part + '" nằm ngoài phạm vi 1–' + total);
      }
      for (i = a; i <= b; i++) if (!seen[i]) { seen[i] = true; out.push(i); }
    }
    return out;
  }

  /**
   * Tìm hộp bao (bounding box) của vùng "có nội dung" (không phải nền trắng).
   * data: Uint8ClampedArray RGBA. Trả về {x,y,w,h} hoặc null nếu trang trắng hoàn toàn.
   * opt.threshold: kênh màu < threshold coi là có mực (mặc định 245).
   * opt.noise: số điểm ảnh "có mực" tối thiểu trên 1 hàng/cột mới tính (bỏ nhiễu, mặc định 1).
   */
  function computeBBox(data, w, h, opt) {
    opt = opt || {};
    var thr = opt.threshold != null ? opt.threshold : 245;
    var noise = Math.max(1, opt.noise || 1);
    function ink(i) {
      return data[i + 3] > 16 && (data[i] < thr || data[i + 1] < thr || data[i + 2] < thr);
    }
    function rowHas(y, x0, x1) {
      var c = 0, base = y * w;
      for (var x = x0; x < x1; x++) if (ink((base + x) * 4) && ++c >= noise) return true;
      return false;
    }
    function colHas(x, y0, y1) {
      var c = 0;
      for (var y = y0; y < y1; y++) if (ink((y * w + x) * 4) && ++c >= noise) return true;
      return false;
    }
    var top = -1, y, x;
    for (y = 0; y < h; y++) if (rowHas(y, 0, w)) { top = y; break; }
    if (top < 0) return null;
    var bottom = top;
    for (y = h - 1; y >= top; y--) if (rowHas(y, 0, w)) { bottom = y; break; }
    var left = -1, right = -1;
    for (x = 0; x < w; x++) if (colHas(x, top, bottom + 1)) { left = x; break; }
    if (left < 0) return null;
    right = left;
    for (x = w - 1; x >= left; x--) if (colHas(x, top, bottom + 1)) { right = x; break; }
    return { x: left, y: top, w: right - left + 1, h: bottom - top + 1 };
  }

  function attrs(tag) {
    var o = {}, re = /w:(\w+)="([^"]*)"/g, m;
    while ((m = re.exec(tag))) o[m[1]] = m[2];
    return o;
  }

  /**
   * Đọc khổ giấy + căn lề từ OOXML của tài liệu (lấy sectPr cuối cùng).
   * Trả về điểm (pt): {pageW,pageH,left,right,top,bottom,gutter,textW,textH} hoặc null.
   */
  function parsePageSetup(ooxml) {
    if (!ooxml) return null;
    var sects = ooxml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/g);
    if (!sects || !sects.length) return null;
    var s = sects[sects.length - 1];
    var sz = s.match(/<w:pgSz\b[^>]*>/);
    var mar = s.match(/<w:pgMar\b[^>]*>/);
    if (!sz || !mar) return null;
    var a = attrs(sz[0]), b = attrs(mar[0]);
    function pt(v) { return (parseInt(v, 10) || 0) / 20; }
    var r = {
      pageW: pt(a.w), pageH: pt(a.h),
      left: pt(b.left), right: pt(b.right), top: pt(b.top), bottom: pt(b.bottom),
      gutter: pt(b.gutter)
    };
    if (!r.pageW || !r.pageH) return null;
    r.textW = r.pageW - r.left - r.right - r.gutter;
    r.textH = r.pageH - r.top - r.bottom;
    if (r.textW <= 0 || r.textH <= 0) return null;
    return r;
  }

  /**
   * Tính kích thước ảnh trong Word (pt).
   * mode "fit": phóng/thu để vừa chiều rộng vùng chữ (nhưng không vượt chiều cao).
   * mode "original": giữ kích thước thật trong PDF, chỉ thu nhỏ nếu vượt vùng chữ.
   */
  function fitSize(imgW, imgH, areaW, areaH, mode) {
    var s = Math.min(areaW / imgW, areaH / imgH);
    if (mode === 'original') s = Math.min(1, s);
    return { w: imgW * s, h: imgH * s, scale: s };
  }

  var api = {
    PT_PER_CM: PT_PER_CM,
    parsePageRanges: parsePageRanges,
    computeBBox: computeBBox,
    parsePageSetup: parsePageSetup,
    fitSize: fitSize
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Core = api;
})(typeof window !== 'undefined' ? window : this);
