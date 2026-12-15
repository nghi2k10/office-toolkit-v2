/* Web Worker running Pyodide + python-docx + word_formatter.py directly in the browser */

let pyodide = null;
let initPromise = null;

function postStatus(phase, message, progress) {
  self.postMessage({ type: 'status', phase: phase, message: message, progress: progress });
}

async function ensureInitialized() {
  if (pyodide) return pyodide;
  if (initPromise) return initPromise;

  initPromise = (async () => {
    try {
      postStatus('loading', 'Đang tải môi trường Python (Pyodide) lần đầu...', 15);
      importScripts('https://cdn.jsdelivr.net/pyodide/v0.26.4/full/pyodide.js');

      pyodide = await loadPyodide({
        indexURL: 'https://cdn.jsdelivr.net/pyodide/v0.26.4/full/'
      });

      postStatus('loading', 'Đang tải thư viện xử lý XML (lxml & micropip)...', 45);
      await pyodide.loadPackage(['lxml', 'micropip']);

      postStatus('loading', 'Đang cài đặt thư viện python-docx trong trình duyệt...', 70);
      await pyodide.runPythonAsync(`
import micropip
await micropip.install("python-docx")
`);

      postStatus('loading', 'Đang nạp bộ chuẩn hóa Word (word_formatter.py)...', 90);
      const resp = await fetch('../py/word_formatter.py');
      if (!resp.ok) {
        throw new Error('Không thể tải file py/word_formatter.py (HTTP ' + resp.status + ')');
      }
      const pyCode = await resp.text();
      pyodide.FS.writeFile('/word_formatter.py', pyCode);

      await pyodide.runPythonAsync(`
import sys, json
if '/' not in sys.path:
    sys.path.insert(0, '/')
import word_formatter as wf

def _build_config(cfg_dict):
    preset = cfg_dict.get("preset", "nd30_giaoduc")
    cfg = wf.get_preset_config(preset)
    float_fields = [
        "margin_top_cm", "margin_bottom_cm", "margin_left_cm", "margin_right_cm",
        "body_font_size_pt", "line_spacing", "first_line_indent_cm", "page_number_size_pt"
    ]
    bool_fields = [
        "justify_body", "remove_empty_paragraphs", "center_and_fit_images",
        "auto_assign_headings", "insert_auto_toc", "preserve_cover_layout",
        "setup_sections_and_page_numbers", "optimize_tables",
        "table_repeat_header", "table_header_bold"
    ]
    str_fields = ["roman_format", "page_number_location", "page_number_align"]

    for k in float_fields:
        if k in cfg_dict and cfg_dict[k] is not None:
            setattr(cfg, k, float(cfg_dict[k]))
    for k in bool_fields:
        if k in cfg_dict and cfg_dict[k] is not None:
            setattr(cfg, k, bool(cfg_dict[k]))
    for k in str_fields:
        if k in cfg_dict and cfg_dict[k]:
            setattr(cfg, k, str(cfg_dict[k]))
    return cfg

def _run_inspect(cfg_json, original_name):
    cfg = _build_config(json.loads(cfg_json))
    report = wf.inspect_document("/tmp/input.docx", cfg=cfg)
    report.file_path = original_name
    return json.dumps({
        "summaryText": report.summary_text(),
        "totalParagraphs": report.total_paragraphs,
        "totalTables": report.total_tables,
        "totalImages": report.total_images,
        "totalSections": report.total_sections,
        "detectedHeadings": report.detected_headings,
        "issues": report.issues
    }, ensure_ascii=False)

def _run_format(cfg_json, original_name, output_name):
    cfg = _build_config(json.loads(cfg_json))
    res = wf.format_document("/tmp/input.docx", "/tmp/output.docx", cfg=cfg)
    res.input_path = original_name
    res.output_path = output_name
    return json.dumps({
        "summaryText": res.summary_text(),
        "emptyParagraphsRemoved": res.empty_paragraphs_removed,
        "headingsAssigned": res.headings_assigned,
        "imagesCentered": res.images_centered,
        "imagesResized": res.images_resized,
        "tablesOptimized": res.tables_optimized,
        "sectionsCreated": res.sections_created,
        "tocInserted": res.toc_inserted,
        "notes": res.notes
    }, ensure_ascii=False)
`);

      postStatus('ready', 'Môi trường Python đã sẵn sàng (chạy 100% trên trình duyệt của bạn)!', 100);
      return pyodide;
    } catch (err) {
      initPromise = null;
      pyodide = null;
      postStatus('error', 'Không thể khởi tạo Pyodide: ' + (err && err.message ? err.message : String(err)), 0);
      throw err;
    }
  })();

  return initPromise;
}

self.onmessage = async function (event) {
  const msg = event.data || {};
  const id = msg.id;

  try {
    if (msg.action === 'init') {
      await ensureInitialized();
      self.postMessage({ id: id, ok: true });
      return;
    }

    const py = await ensureInitialized();

    try { py.FS.mkdir('/tmp'); } catch (_) {}

    if (msg.action === 'inspect') {
      py.FS.writeFile('/tmp/input.docx', new Uint8Array(msg.fileBytes));
      py.globals.set('_cfg_json', JSON.stringify(msg.config || {}));
      py.globals.set('_orig_name', msg.fileName || 'document.docx');
      const outJson = await py.runPythonAsync('_run_inspect(_cfg_json, _orig_name)');
      try { py.FS.unlink('/tmp/input.docx'); } catch (_) {}
      self.postMessage({ id: id, ok: true, data: JSON.parse(outJson) });
      return;
    }

    if (msg.action === 'format') {
      const origName = msg.fileName || 'document.docx';
      const outName = origName.replace(/\.docx$/i, '') + '_chuan_hoa.docx';
      py.FS.writeFile('/tmp/input.docx', new Uint8Array(msg.fileBytes));
      py.globals.set('_cfg_json', JSON.stringify(msg.config || {}));
      py.globals.set('_orig_name', origName);
      py.globals.set('_out_name', outName);

      const outJson = await py.runPythonAsync('_run_format(_cfg_json, _orig_name, _out_name)');
      const outBytes = py.FS.readFile('/tmp/output.docx');

      try { py.FS.unlink('/tmp/input.docx'); } catch (_) {}
      try { py.FS.unlink('/tmp/output.docx'); } catch (_) {}

      const copyBuf = outBytes.slice().buffer;
      self.postMessage(
        { id: id, ok: true, data: JSON.parse(outJson), outputName: outName, fileBytes: copyBuf },
        [copyBuf]
      );
      return;
    }

    self.postMessage({ id: id, ok: false, error: 'Unknown action: ' + msg.action });
  } catch (err) {
    self.postMessage({
      id: id,
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
};
