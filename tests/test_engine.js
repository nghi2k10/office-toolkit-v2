const test = require('node:test');
const assert = require('node:assert/strict');

const wordGuides = require('../data/word-guides.js');
const excelGuides = require('../data/excel-guides.js');
const pptGuides = require('../data/powerpoint-guides.js');
const { EXCEL_FORMULAS, EXCEL_ERRORS } = require('../data/excel-formulas.js');
const searchApi = require('../js/search-engine.js');
const formulaApi = require('../js/formula-builder.js');

const allGuides = [...wordGuides, ...excelGuides, ...pptGuides];

test('Data integrity: guides have unique IDs, required fields, and valid relatedIds', () => {
  assert.ok(wordGuides.length >= 20, 'Should have at least 20 Word guides');
  assert.ok(excelGuides.length >= 20, 'Should have at least 20 Excel guides');
  assert.ok(pptGuides.length >= 16, 'Should have at least 16 PowerPoint guides');

  const ids = new Set();
  for (const g of allGuides) {
    assert.ok(g.id && typeof g.id === 'string', 'Missing id');
    assert.ok(!ids.has(g.id), `Duplicate guide id: ${g.id}`);
    ids.add(g.id);

    assert.ok(['word', 'excel', 'powerpoint'].includes(g.app), `Invalid app for ${g.id}`);
    assert.ok(g.category && g.title && g.symptoms && g.cause, `Missing core text fields in ${g.id}`);
    assert.ok(Array.isArray(g.steps) && g.steps.length >= 2, `Guide ${g.id} must have at least 2 steps`);
    assert.ok(Array.isArray(g.keywords) && g.keywords.length >= 3, `Guide ${g.id} must have keywords`);
  }

  for (const g of allGuides) {
    for (const rid of g.relatedIds || []) {
      assert.ok(ids.has(rid), `Guide ${g.id} references unknown relatedId: ${rid}`);
    }
  }

  for (const err of EXCEL_ERRORS) {
    assert.ok(ids.has(err.guideId), `Excel error ${err.code} references unknown guideId: ${err.guideId}`);
  }
});

test('Vietnamese normalization removes accents and preserves special characters', () => {
  assert.equal(searchApi.normalizeText('Đánh số trang từ trang 3'), 'danh so trang tu trang 3');
  assert.equal(searchApi.normalizeText('Lỗi #N/A trong VLOOKUP!'), 'loi #n/a trong vlookup!');
  assert.equal(searchApi.normalizeText('Xóa ^p^p thừa'), 'xoa ^p^p thua');
});

test('Search accuracy for realistic Vietnamese queries (with and without accents)', () => {
  const cases = [
    { query: 'danh so trang tu trang 3', expectedId: 'word-page-number-from-page' },
    { query: 'đánh số trang bỏ trang bìa', expectedId: 'word-page-number-from-page' },
    { query: '#N/A', expectedId: 'excel-error-na' },
    { query: 'vlookup khong ra ket qua', expectedId: 'excel-error-na' },
    { query: 'xoa trang trang word', expectedId: 'word-remove-blank-page' },
    { query: 'in excel bi tran trang', expectedId: 'excel-print-fit-page' },
    { query: 'co dinh dong tieu de', expectedId: 'excel-freeze-panes' },
    { query: 'nhung font powerpoint', expectedId: 'ppt-embed-fonts' },
    { query: 'doi font hang loat ppt', expectedId: 'ppt-replace-fonts' },
    { query: 'so dien thoai mat so 0', expectedId: 'excel-hash-and-leading-zero' },
    { query: 'chu bi gian khi can deu', expectedId: 'word-justify-stretch' },
    { query: 'muc luc tu dong', expectedId: 'word-auto-toc' }
  ];

  for (const tc of cases) {
    const results = searchApi.searchGuides(allGuides, tc.query);
    assert.ok(results.length > 0, `Expected results for query: "${tc.query}"`);
    const top3Ids = results.slice(0, 3).map((r) => r.guide.id);
    assert.ok(
      top3Ids.includes(tc.expectedId),
      `Query "${tc.query}" expected "${tc.expectedId}" in top 3, got: [${top3Ids.join(', ')}]`
    );
  }
});

test('App and category filtering work accurately', () => {
  const onlyPpt = searchApi.searchGuides(allGuides, '', { app: 'powerpoint' });
  assert.equal(onlyPpt.length, pptGuides.length);
  assert.ok(onlyPpt.every((r) => r.guide.app === 'powerpoint'));

  const onlyWordToc = searchApi.searchGuides(allGuides, '', {
    app: 'word',
    category: 'Đánh số trang & Mục lục'
  });
  assert.ok(onlyWordToc.length >= 3);
  assert.ok(onlyWordToc.every((r) => r.guide.category === 'Đánh số trang & Mục lục'));
});

test('Excel Formula Builder supports comma/semicolon separators and IFERROR wrapping', () => {
  const vlookup = EXCEL_FORMULAS.find((f) => f.id === 'vlookup');
  assert.ok(vlookup);

  const fComma = formulaApi.buildExcelFormula(
    vlookup,
    { lookup_value: 'A2', table_array: '$D$2:$F$50', col_index: '3', range_lookup: '0' },
    { separator: ',', wrapIfError: false }
  );
  assert.equal(fComma, '=VLOOKUP(A2, $D$2:$F$50, 3, 0)');

  const fSemiWrapped = formulaApi.buildExcelFormula(
    vlookup,
    { lookup_value: 'A2', table_array: '$D$2:$F$50', col_index: '3', range_lookup: '0' },
    { separator: ';', wrapIfError: true, fallback: '"Không có"' }
  );
  assert.equal(fSemiWrapped, '=IFERROR(VLOOKUP(A2; $D$2:$F$50; 3; 0); "Không có")');

  // Verify every formula definition builds cleanly with default values
  for (const f of EXCEL_FORMULAS) {
    const built = formulaApi.buildExcelFormula(f, {}, { separator: ',' });
    assert.ok(built.startsWith('='), `Formula ${f.id} should start with =`);
    assert.ok(built.includes('(') && built.endsWith(')'), `Formula ${f.id} has invalid syntax: ${built}`);
  }
});
