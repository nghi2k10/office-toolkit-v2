(function (root) {
  'use strict';

  function buildExcelFormula(formulaDef, values, options) {
    if (!formulaDef || typeof formulaDef.build !== 'function') {
      return '';
    }
    const opts = options || {};
    const sep = opts.separator === ';' ? ';' : ',';
    const wrapIfError = Boolean(opts.wrapIfError);
    const fallback = opts.fallback !== undefined && opts.fallback !== '' ? opts.fallback : '""';

    const cleanValues = {};
    const params = formulaDef.params || [];
    for (let i = 0; i < params.length; i++) {
      const p = params[i];
      const raw = values && values[p.key] !== undefined ? String(values[p.key]).trim() : '';
      cleanValues[p.key] = raw !== '' ? raw : (p.defaultValue || '');
    }

    let core = formulaDef.build(cleanValues, sep);
    if (wrapIfError && formulaDef.id !== 'iferror') {
      core = 'IFERROR(' + core + sep + ' ' + fallback + ')';
    }
    return '=' + core;
  }

  const api = {
    buildExcelFormula: buildExcelFormula
  };

  root.OfficeHelperFormula = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
