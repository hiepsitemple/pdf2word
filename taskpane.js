/* global Office, Word, pdfjsLib, Core */
(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };
  var pdfDoc = null;
  var cancelled = false;
  var busy = false;
  var MAX_SIDE_PX = 7000; // giới hạn kích thước canvas để tránh hết bộ nhớ

  Office.onReady(function (info) {
    if (info.host && info.host !== Office.HostType.Word) {
      setStatus('Add-in này chỉ chạy trong Word.', 'err');
    }
    init();
  });

  function init() {
    if (typeof pdfjsLib === 'undefined') {
      setStatus('Không tải được thư viện pdf.js (cần Internet để tải từ cdnjs.cloudflare.com).', 'err');
      return;
    }
    pdfjsLib.GlobalWorkerOptions.workerSrc =
      'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

    $('file').addEventListener('change', function (e) { if (e.target.files[0]) loadFile(e.target.files[0]); });
    var drop = $('drop');
    ['dragenter', 'dragover'].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); });
    });
    drop.addEventListener('drop', function (e) {
      var f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (f) loadFile(f);
    });

    $('manual').addEventListener('change', function () {
      $('manualBox').hidden = !$('manual').checked;
      $('areaBox').style.opacity = $('manual').checked ? 0.5 : 1;
    });
    $('btnReadArea').addEventListener('click', function () { refreshArea(true); });
    $('btnPreview').addEventListener('click', onPreview);
    $('btnInsert').addEventListener('click', onInsert);
    $('btnCancel').addEventListener('click', function () { cancelled = true; setStatus('Đang dừng…'); });

    refreshArea(false);
  }

  /* ---------- Tiện ích giao diện ---------- */
  function setStatus(msg, kind) {
    var el = $('status');
    el.textContent = msg || '';
    el.className = 'status' + (kind ? ' ' + kind : '');
  }
  function setProgress(done, total) {
    $('progressWrap').hidden = false;
    $('progressBar').style.width = Math.round((done / total) * 100) + '%';
  }
  function setBusy(b) {
    busy = b;
    $('btnInsert').disabled = b || !pdfDoc;
    $('btnPreview').disabled = b || !pdfDoc;
    $('btnCancel').hidden = !b;
    if (!b) $('progressWrap').hidden = true;
  }
  function cm(pt) { return (pt / Core.PT_PER_CM).toFixed(1); }

  /* ---------- Nạp PDF ---------- */
  async function loadFile(file) {
    try {
      setStatus('Đang đọc PDF…');
      var buf = await file.arrayBuffer();
      if (pdfDoc) { try { pdfDoc.destroy(); } catch (e) { /* ignore */ } }
      pdfDoc = await pdfjsLib.getDocument({ data: buf }).promise;
      $('fileLabel').textContent = file.name + ' — ' + pdfDoc.numPages + ' trang';
      $('drop').classList.add('has');
      $('btnInsert').disabled = false;
      $('btnPreview').disabled = false;
      setStatus('Sẵn sàng. Đặt con trỏ trong Word tại nơi cần chèn rồi bấm "Chèn vào Word".', 'ok');
    } catch (err) {
      pdfDoc = null;
      $('btnInsert').disabled = true;
      $('btnPreview').disabled = true;
      var msg = (err && err.name === 'PasswordException')
        ? 'PDF đang được bảo vệ bằng mật khẩu. Hãy mở khóa trước khi nhập.'
        : 'Không đọc được file PDF: ' + (err && err.message ? err.message : err);
      setStatus(msg, 'err');
    }
  }

  /* ---------- Vùng chữ của Word ---------- */
  async function readWordArea() {
    return Word.run(async function (ctx) {
      var o = ctx.document.body.getOoxml();
      await ctx.sync();
      return Core.parsePageSetup(o.value);
    });
  }

  // Trả về {w,h} theo pt
  async function getArea() {
    if ($('manual').checked) {
      var w = parseFloat($('areaW').value), h = parseFloat($('areaH').value);
      if (!(w > 0 && h > 0)) throw new Error('Vùng chữ nhập thủ công không hợp lệ.');
      return { w: w * Core.PT_PER_CM, h: h * Core.PT_PER_CM };
    }
    var ps = await readWordArea();
    if (!ps) throw new Error('Không đọc được căn lề của Word. Hãy tick "Nhập vùng chữ thủ công".');
    $('areaInfo').textContent = cm(ps.textW) + ' × ' + cm(ps.textH) + ' cm';
    return { w: ps.textW, h: ps.textH };
  }

  async function refreshArea(showError) {
    try {
      var a = await getArea();
      $('areaInfo').textContent = cm(a.w) + ' × ' + cm(a.h) + ' cm';
    } catch (e) {
      $('areaInfo').textContent = 'không đọc được';
      if (showError) setStatus(e.message, 'err');
    }
  }

  /* ---------- Render + cắt một trang ---------- */
  function readOptions() {
    function num(id, def) { var v = parseFloat($(id).value); return isFinite(v) ? v : def; }
    return {
      dpi: parseInt($('dpi').value, 10) || 200,
      format: $('format').value === 'jpeg' ? 'jpeg' : 'png',
      autocrop: $('autocrop').checked,
      padMm: Math.max(0, num('pad', 1)),
      noise: Math.max(1, Math.round(num('noise', 2))),
      cut: {
        top: Math.max(0, num('cutTop', 0)), bottom: Math.max(0, num('cutBottom', 0)),
        left: Math.max(0, num('cutLeft', 0)), right: Math.max(0, num('cutRight', 0))
      }
    };
  }

  // Trả về {canvas, wPt, hPt} (kích thước thật của phần đã cắt, tính bằng pt) hoặc null nếu trang trắng
  async function renderPage(pageNum, opt) {
    var page = await pdfDoc.getPage(pageNum);
    var vp1 = page.getViewport({ scale: 1 });
    var scale = opt.dpi / 72;
    var longest = Math.max(vp1.width, vp1.height) * scale;
    if (longest > MAX_SIDE_PX) scale *= MAX_SIDE_PX / longest;
    var vp = page.getViewport({ scale: scale });
    var pxPerMm = scale * 72 / 25.4;

    var full = document.createElement('canvas');
    full.width = Math.ceil(vp.width);
    full.height = Math.ceil(vp.height);
    var fctx = full.getContext('2d', { willReadFrequently: true });
    fctx.fillStyle = '#ffffff';
    fctx.fillRect(0, 0, full.width, full.height);
    await page.render({ canvasContext: fctx, viewport: vp }).promise;
    page.cleanup();

    // 1) cắt cố định
    var x0 = Math.round(opt.cut.left * pxPerMm);
    var y0 = Math.round(opt.cut.top * pxPerMm);
    var x1 = full.width - Math.round(opt.cut.right * pxPerMm);
    var y1 = full.height - Math.round(opt.cut.bottom * pxPerMm);
    if (x1 - x0 < 10 || y1 - y0 < 10) throw new Error('Vùng cắt cố định lớn hơn cả trang.');
    var box = { x: x0, y: y0, w: x1 - x0, h: y1 - y0 };

    // 2) tự động cắt lề trắng
    if (opt.autocrop) {
      var img = fctx.getImageData(box.x, box.y, box.w, box.h);
      var bb = Core.computeBBox(img.data, box.w, box.h, { threshold: 245, noise: opt.noise });
      if (!bb) return null; // trang trắng
      var pad = Math.round(opt.padMm * pxPerMm);
      var nx = Math.max(0, bb.x - pad), ny = Math.max(0, bb.y - pad);
      var nr = Math.min(box.w, bb.x + bb.w + pad), nb = Math.min(box.h, bb.y + bb.h + pad);
      box = { x: box.x + nx, y: box.y + ny, w: nr - nx, h: nb - ny };
    }

    var out = document.createElement('canvas');
    out.width = box.w; out.height = box.h;
    var octx = out.getContext('2d');
    octx.fillStyle = '#ffffff';
    octx.fillRect(0, 0, out.width, out.height);
    octx.drawImage(full, box.x, box.y, box.w, box.h, 0, 0, box.w, box.h);
    full.width = full.height = 0; // giải phóng bộ nhớ

    return { canvas: out, wPt: box.w / scale, hPt: box.h / scale };
  }

  function canvasToBase64(canvas, format) {
    var url = format === 'jpeg' ? canvas.toDataURL('image/jpeg', 0.92) : canvas.toDataURL('image/png');
    return url.substring(url.indexOf(',') + 1);
  }

  /* ---------- Xem thử ---------- */
  async function onPreview() {
    if (!pdfDoc || busy) return;
    try {
      setBusy(true);
      var pages = Core.parsePageRanges($('pages').value, pdfDoc.numPages);
      if (!pages.length) throw new Error('Chưa chọn trang nào.');
      var r = await renderPage(pages[0], readOptions());
      if (!r) { setStatus('Trang ' + pages[0] + ' trắng hoàn toàn.', 'err'); return; }
      var c = $('preview');
      c.hidden = false;
      c.width = r.canvas.width; c.height = r.canvas.height;
      c.getContext('2d').drawImage(r.canvas, 0, 0);
      setStatus('Xem thử trang ' + pages[0] + ' (sau khi cắt lề): ' +
        (r.wPt / Core.PT_PER_CM).toFixed(1) + ' × ' + (r.hPt / Core.PT_PER_CM).toFixed(1) + ' cm trong PDF.', 'ok');
    } catch (e) {
      setStatus(e.message || String(e), 'err');
    } finally {
      setBusy(false);
    }
  }

  /* ---------- Chèn vào Word ---------- */
  async function onInsert() {
    if (!pdfDoc || busy) return;
    cancelled = false;
    setBusy(true);
    var inserted = 0, blank = 0;
    try {
      var pages = Core.parsePageRanges($('pages').value, pdfDoc.numPages);
      if (!pages.length) throw new Error('Chưa chọn trang nào.');
      var area = await getArea();
      var opt = readOptions();
      var mode = $('fitMode').value;
      var newPage = $('newPage').checked;
      var gap = $('gap').checked ? 6 : 0;
      // chừa 1 dòng cho đoạn chứa ngắt trang / sai số bố cục
      var maxH = Math.max(50, area.h - 24);

      await Word.run(async function (ctx) {
        var anchor = ctx.document.getSelection();
        var first = true;
        for (var k = 0; k < pages.length; k++) {
          if (cancelled) break;
          setProgress(k, pages.length);
          setStatus('Đang xử lý trang ' + pages[k] + ' (' + (k + 1) + '/' + pages.length + ')…');

          var r = await renderPage(pages[k], opt);
          if (!r) { blank++; continue; }
          var size = Core.fitSize(r.wPt, r.hPt, area.w, maxH, mode);
          var b64 = canvasToBase64(r.canvas, opt.format);
          r.canvas.width = r.canvas.height = 0;

          var p = anchor.insertParagraph('', 'After');
          p.styleBuiltIn = Word.Style.normal;
          p.alignment = Word.Alignment.centered;
          p.leftIndent = 0; p.rightIndent = 0; p.firstLineIndent = 0;
          p.spaceBefore = 0; p.spaceAfter = gap;
          if (newPage && !first) p.insertBreak(Word.BreakType.page, 'Before');
          var pic = p.insertInlinePictureFromBase64(b64, 'Start');
          pic.lockAspectRatio = false;
          pic.width = size.w;
          pic.height = size.h;
          await ctx.sync();

          anchor = p;
          first = false;
          inserted++;
        }
        setProgress(pages.length, pages.length);
      });

      var msg = (cancelled ? 'Đã dừng. ' : 'Hoàn tất. ') + 'Đã chèn ' + inserted + ' ảnh.';
      if (blank) msg += ' Bỏ qua ' + blank + ' trang trắng.';
      setStatus(msg, 'ok');
    } catch (e) {
      var m = e && e.message ? e.message : String(e);
      if (inserted) m += '\n(Đã chèn được ' + inserted + ' ảnh trước khi lỗi.)';
      setStatus(m, 'err');
    } finally {
      setBusy(false);
    }
  }
})();
