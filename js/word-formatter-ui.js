(function (root) {
  'use strict';

  const PRESETS = {
    nd30_giaoduc: {
      margin_top_cm: 2.0,
      margin_bottom_cm: 2.0,
      margin_left_cm: 3.0,
      margin_right_cm: 1.5,
      body_font_size_pt: 13.0,
      line_spacing: 1.3,
      first_line_indent_cm: 1.0,
      page_number_location: 'header',
      page_number_align: 'center',
      roman_format: 'lowerRoman'
    },
    luan_van_bgddt: {
      margin_top_cm: 2.5,
      margin_bottom_cm: 2.5,
      margin_left_cm: 3.5,
      margin_right_cm: 2.0,
      body_font_size_pt: 13.0,
      line_spacing: 1.3,
      first_line_indent_cm: 1.27,
      page_number_location: 'footer',
      page_number_align: 'center',
      roman_format: 'lowerRoman'
    }
  };

  let worker = null;
  let workerReady = false;
  let workerLoading = false;
  let reqSeq = 0;
  const pending = new Map();

  let selectedFile = null;
  let lastDownloadUrl = null;
  let lastDownloadName = '';
  let initializedUI = false;

  function $(id) {
    return document.getElementById(id);
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function setStatus(phase, message, progress) {
    const bar = $('wfStatusBanner');
    const text = $('wfStatusText');
    const fill = $('wfProgressFill');
    const wrap = $('wfProgressWrap');
    if (!bar || !text) return;

    bar.className = 'wf-status-banner ' + phase;
    text.textContent = message;

    if (wrap && fill) {
      if (phase === 'loading') {
        wrap.classList.remove('hidden');
        fill.style.width = Math.max(5, Math.min(100, progress || 0)) + '%';
      } else {
        wrap.classList.add('hidden');
      }
    }
  }

  function updateActionButtons() {
    const inspectBtn = $('wfInspectBtn');
    const formatBtn = $('wfFormatBtn');
    const disabled = !selectedFile || !workerReady;
    if (inspectBtn) inspectBtn.disabled = disabled;
    if (formatBtn) formatBtn.disabled = disabled;
  }

  function sendWorkerRequest(payload, transferables) {
    return new Promise(function (resolve, reject) {
      if (!worker) {
        reject(new Error('Chưa khởi tạo trình chạy Pyodide.'));
        return;
      }
      const id = ++reqSeq;
      pending.set(id, { resolve: resolve, reject: reject });
      payload.id = id;
      worker.postMessage(payload, transferables || []);
    });
  }

  function ensureWorkerStarted() {
    if (window.location.protocol === 'file:') {
      setStatus(
        'warn',
        'Trình duyệt chặn Web Worker khi mở trực tiếp bằng file://. Để dùng Chuẩn hóa Word trên máy, hãy nhấp đúp run_web_local.bat — hoặc dùng trực tiếp khi đã đẩy lên GitHub Pages (https://).',
        0
      );
      return;
    }

    if (worker || workerLoading) return;
    workerLoading = true;
    setStatus('loading', 'Đang khởi động trình xử lý Python (Pyodide) trong trình duyệt...', 8);

    try {
      worker = new Worker('js/word-worker.js');
      worker.onmessage = function (event) {
        const msg = event.data || {};
        if (msg.type === 'status') {
          setStatus(msg.phase, msg.message, msg.progress);
          if (msg.phase === 'ready') {
            workerReady = true;
            workerLoading = false;
            updateActionButtons();
          } else if (msg.phase === 'error') {
            workerReady = false;
            workerLoading = false;
            updateActionButtons();
          }
          return;
        }

        const entry = pending.get(msg.id);
        if (!entry) return;
        pending.delete(msg.id);
        if (msg.ok) entry.resolve(msg);
        else entry.reject(new Error(msg.error || 'Lỗi không xác định khi xử lý file Word.'));
      };

      worker.onerror = function (err) {
        workerLoading = false;
        workerReady = false;
        setStatus('error', 'Lỗi khởi chạy Web Worker: ' + (err.message || 'Kiểm tra kết nối mạng lần đầu để tải Pyodide.'), 0);
        updateActionButtons();
      };

      sendWorkerRequest({ action: 'init' }).catch(function () {});
    } catch (err) {
      workerLoading = false;
      setStatus('error', 'Không thể tạo Web Worker: ' + err.message, 0);
    }
  }

  function applyPreset(presetKey) {
    const p = PRESETS[presetKey] || PRESETS.nd30_giaoduc;
    $('wfMarginTop').value = p.margin_top_cm;
    $('wfMarginBottom').value = p.margin_bottom_cm;
    $('wfMarginLeft').value = p.margin_left_cm;
    $('wfMarginRight').value = p.margin_right_cm;
    $('wfFontSize').value = p.body_font_size_pt;
    $('wfLineSpacing').value = p.line_spacing;
    $('wfFirstIndent').value = p.first_line_indent_cm;
    $('wfPageLocation').value = p.page_number_location;
    $('wfRomanFormat').value = p.roman_format;
  }

  function readConfigFromUI() {
    return {
      preset: $('wfPresetSelect').value,
      margin_top_cm: parseFloat($('wfMarginTop').value) || 2.0,
      margin_bottom_cm: parseFloat($('wfMarginBottom').value) || 2.0,
      margin_left_cm: parseFloat($('wfMarginLeft').value) || 3.0,
      margin_right_cm: parseFloat($('wfMarginRight').value) || 1.5,
      body_font_size_pt: parseFloat($('wfFontSize').value) || 13.0,
      line_spacing: parseFloat($('wfLineSpacing').value) || 1.3,
      first_line_indent_cm: parseFloat($('wfFirstIndent').value) || 1.0,
      page_number_location: $('wfPageLocation').value,
      roman_format: $('wfRomanFormat').value,
      justify_body: $('wfOptJustify').checked,
      remove_empty_paragraphs: $('wfOptEmpty').checked,
      center_and_fit_images: $('wfOptImages').checked,
      auto_assign_headings: $('wfOptHeadings').checked,
      insert_auto_toc: $('wfOptToc').checked,
      setup_sections_and_page_numbers: $('wfOptSections').checked,
      optimize_tables: $('wfOptTables').checked,
      table_repeat_header: $('wfOptTableRepeat').checked,
      preserve_cover_layout: $('wfOptPreserveCover').checked
    };
  }

  function handleFileSelected(file) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setStatus('warn', 'Vui lòng chọn file Word định dạng .docx (không hỗ trợ file .doc cũ).', 0);
      return;
    }
    selectedFile = file;
    const sizeKb = (file.size / 1024).toFixed(1);
    $('wfSelectedFileInfo').innerHTML =
      '<strong>📄 ' + escapeHtml(file.name) + '</strong> <span>(' + sizeKb + ' KB)</span>';
    $('wfSelectedFileInfo').classList.remove('hidden');
    $('wfResultBox').classList.add('hidden');
    updateActionButtons();
  }

  function triggerDownload(url, filename) {
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  }

  async function runAction(action) {
    if (!selectedFile || !workerReady) return;
    const inspectBtn = $('wfInspectBtn');
    const formatBtn = $('wfFormatBtn');
    inspectBtn.disabled = true;
    formatBtn.disabled = true;

    const actionLabel = action === 'inspect' ? 'Đang kiểm tra lỗi định dạng...' : 'Đang chuẩn hóa file Word (.docx)...';
    setStatus('loading', actionLabel, 65);

    try {
      const arrayBuf = await selectedFile.arrayBuffer();
      const copyBuf = arrayBuf.slice(0);
      const res = await sendWorkerRequest(
        {
          action: action,
          fileName: selectedFile.name,
          fileBytes: copyBuf,
          config: readConfigFromUI()
        },
        [copyBuf]
      );

      setStatus('ready', action === 'inspect' ? 'Đã kiểm tra xong file Word!' : 'Chuẩn hóa thành công! File đã sẵn sàng tải về.', 100);
      renderResult(action, res);
    } catch (err) {
      setStatus('error', 'Có lỗi khi xử lý file: ' + err.message, 0);
    } finally {
      updateActionButtons();
    }
  }

  function renderResult(action, res) {
    const box = $('wfResultBox');
    const titleEl = $('wfResultTitle');
    const textEl = $('wfResultText');
    const downloadArea = $('wfDownloadArea');
    box.classList.remove('hidden');

    if (action === 'inspect') {
      titleEl.textContent = '📋 Kết quả kiểm tra định dạng';
      textEl.textContent = res.data.summaryText;
      downloadArea.classList.add('hidden');
      return;
    }

    titleEl.textContent = '✅ Chuẩn hóa hoàn tất!';
    textEl.textContent = res.data.summaryText;

    if (lastDownloadUrl) {
      URL.revokeObjectURL(lastDownloadUrl);
    }
    const blob = new Blob([res.fileBytes], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });
    lastDownloadUrl = URL.createObjectURL(blob);
    lastDownloadName = res.outputName || 'ket_qua_chuan_hoa.docx';

    downloadArea.classList.remove('hidden');
    $('wfDownloadBtn').textContent = '⬇️ Tải về ' + lastDownloadName;

    // Auto download immediately
    triggerDownload(lastDownloadUrl, lastDownloadName);
  }

  function initUI() {
    if (initializedUI) return;
    initializedUI = true;

    const dropzone = $('wfDropzone');
    const fileInput = $('wfFileInput');

    if (!dropzone || !fileInput) return;

    dropzone.addEventListener('click', function () {
      fileInput.click();
    });

    fileInput.addEventListener('change', function () {
      if (fileInput.files && fileInput.files[0]) {
        handleFileSelected(fileInput.files[0]);
      }
    });

    dropzone.addEventListener('dragover', function (e) {
      e.preventDefault();
      dropzone.classList.add('dragover');
    });

    dropzone.addEventListener('dragleave', function () {
      dropzone.classList.remove('dragover');
    });

    dropzone.addEventListener('drop', function (e) {
      e.preventDefault();
      dropzone.classList.remove('dragover');
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleFileSelected(e.dataTransfer.files[0]);
      }
    });

    $('wfPresetSelect').addEventListener('change', function () {
      applyPreset($('wfPresetSelect').value);
    });

    $('wfInspectBtn').addEventListener('click', function () {
      runAction('inspect');
    });

    $('wfFormatBtn').addEventListener('click', function () {
      runAction('format');
    });

    $('wfDownloadBtn').addEventListener('click', function () {
      if (lastDownloadUrl) {
        triggerDownload(lastDownloadUrl, lastDownloadName);
      }
    });

    applyPreset('nd30_giaoduc');
  }

  root.OfficeHelperWordFormatter = {
    onTabActivated: function () {
      initUI();
      ensureWorkerStarted();
    }
  };
})(typeof window !== 'undefined' ? window : globalThis);
