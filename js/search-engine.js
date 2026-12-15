(function (root) {
  'use strict';

  const SYNONYM_GROUPS = [
    ['danh so trang', 'so trang', 'page number', 'bo trang bia', 'trang bia', 'la ma', 'section break'],
    ['muc luc', 'toc', 'table of contents', 'heading', 'cap nhat muc luc'],
    ['trang trang', 'trang trong', 'trang thua', 'blank page', 'nhay trang', 'ngat trang', 'page break'],
    ['chu bi gian', 'khoang trang lon', 'can deu', 'justify', 'shift enter', 'gian chu'],
    ['loi font', 'font tieng viet', 'unikey', 'vni', 'tcvn3', 'unicode', 'nhay font', 'mat dau'],
    ['hinh anh', 'chen anh', 'anh bi nhay', 'co dinh anh', 'wrap text', 'di chuyen anh'],
    ['lap tieu de', 'tieu de bang', 'repeat header', 'print titles', 'bang sang trang'],
    ['bang tran le', 'tran le', 'autofit', 'cat ngang dong', 'bang bi cat'],
    ['xoay ngang', 'landscape', 'xoay giay', 'mot trang ngang'],
    ['gach chan do', 'gach chan xanh', 'chinh ta', 'spell check'],
    ['duong ke ngang', 'gach ngang', 'border', 'khung vien', 'khung bia'],
    ['danh muc hinh', 'danh muc bang', 'caption', 'chu thich'],
    ['gop file', 'noi file', 'merge', 'so sanh', 'compare'],
    ['dau cham', 'tab stops', 'mau don', 'so yeu ly lich'],
    ['copy tu web', 'xoa dinh dang', 'nen xam', 'paste khong dinh dang', 'keep text only'],
    ['xoa dong trong', 'dong trong', 'enter thua', 'khoang trang thua', 'blanks', 'blank rows'],
    ['tron thu', 'mail merge', 'giay moi', 'in hang loat'],
    ['xuat pdf', 'luu pdf', 'chuyen sang pdf', 'pdf', 'handouts'],
    ['#n/a', 'na', 'vlookup', 'xlookup', 'do tim', 'tham chieu', 'index match'],
    ['#ref!', '#value!', '#name?', '#div/0!', '#spill!', '#num!', 'loi cong thuc', 'sua loi'],
    ['#####', 'mat so 0', 'so dien thoai', 'sdt', 'cccd', 'cmnd', 'e+11', 'scientific'],
    ['co dinh dong', 'co dinh cot', 'freeze panes', 'dong bang', 'giu tieu de'],
    ['in excel', 'in tran trang', 'in vua 1 trang', 'fit all columns', 'tran trang'],
    ['tach ho ten', 'tach cot', 'tach chuoi', 'flash fill', 'text to columns'],
    ['trung lap', 'xoa trung', 'remove duplicates', 'duplicate'],
    ['loc du lieu', 'filter', 'subtotal', 'tinh tong khi loc'],
    ['dropdown', 'drop down', 'danh sach chon', 'data validation', 'xo xuong'],
    ['ngay thang', 'dd/mm/yyyy', 'mm/dd/yyyy', 'loi ngay', 'date'],
    ['khong nhay', 'khong tu tinh', 'hien cong thuc', 'manual calculation', 'show formulas'],
    ['pivottable', 'pivot', 'tong hop bao cao', 'thong ke'],
    ['to mau tu dong', 'conditional formatting', 'to mau dieu kien', 'highlight'],
    ['khoa cong thuc', 'khoa o', 'protect sheet', 'bao ve sheet'],
    ['paste values', 'dan gia tri', 'chi lay gia tri', 'khong lay cong thuc'],
    ['chuyen doc thanh ngang', 'transpose', 'xoay bang', 'hang thanh cot'],
    ['sap xep', 'sort', 'lech hang'],
    ['dau cham', 'dau phay', 'hang nghin', 'thap phan'],
    ['file nang', 'giam dung luong', 'mo cham', 'lag', 'compress', 'nen anh'],
    ['doi font', 'replace fonts', 'nhung font', 'embed fonts', 'loi font may khac'],
    ['slide master', 'chen logo', 'chan trang', 'footer'],
    ['16:9', '4:3', 'kich thuoc slide', 'slide doc', 'vien den'],
    ['can chinh', 'thang hang', 'cach deu', 'align', 'distribute'],
    ['xoa nen', 'tach nen', 'cat anh', 'hinh tron', 'crop'],
    ['morph', 'chuyen canh', 'hieu ung muot', 'transition'],
    ['chen video', 'chen nhac', 'audio', 'phat xuyen suot', 'video khong chay'],
    ['presenter view', 'ghi chu', 'notes', 'may chieu', 'trinh chieu'],
    ['xuat video', 'mp4', 'tao video'],
    ['lop phu', 'overlay', 'lam mo nen', 'chu kho doc'],
    ['selection pane', 'vat the bi che', 'layer', 'khong click duoc'],
    ['format painter', 'animation painter', 'sao chep dinh dang', 'copy hieu ung'],
    ['tu dong chay', 'loop', 'tu chuyen trang', 'rehearse'],
    ['khoi phuc', 'chua kip luu', 'quen luu', 'mat dien', 'autorecover']
  ];

  const APP_HINTS = {
    word: ['word', 'docx', 'van ban', 'luan van', 'do an'],
    excel: ['excel', 'xlsx', 'bang tinh', 'sheet', 'o tinh', 'cong thuc', 'ham'],
    powerpoint: ['powerpoint', 'ppt', 'pptx', 'slide', 'thuyet trinh', 'trinh chieu']
  };

  function normalizeText(str) {
    if (!str) return '';
    return String(str)
      .toLowerCase()
      .replace(/đ/g, 'd')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-z0-9#\/!?\^:+.\-\s]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  const STOP_WORDS = new Set([
    'bi', 'va', 'la', 'cua', 'cho', 'trong', 'khi', 'cac', 'de', 'voi',
    'tren', 'duoi', 'mot', 'co', 'tu', 'den', 'ra', 'vao', 'o', 'tai',
    'nhu', 'the', 'nao', 'cach', 'lam', 'sao', 'giup', 'muon', 'can', 'hay'
  ]);

  function tokenize(normalized) {
    if (!normalized) return [];
    const raw = normalized.split(' ').filter(function (t) {
      return t.length > 0;
    });
    const meaningful = raw.filter(function (t) {
      return !STOP_WORDS.has(t);
    });
    return meaningful.length > 0 ? meaningful : raw;
  }

  function expandQueryTerms(normalizedQuery) {
    const expanded = new Set();
    if (!normalizedQuery) return [];

    for (let i = 0; i < SYNONYM_GROUPS.length; i++) {
      const group = SYNONYM_GROUPS[i];
      let matched = false;
      for (let j = 0; j < group.length; j++) {
        const phrase = group[j];
        if (normalizedQuery.includes(phrase) || (phrase.length >= 4 && phrase.includes(normalizedQuery) && normalizedQuery.length >= 3)) {
          matched = true;
          break;
        }
      }
      if (matched) {
        for (let j = 0; j < group.length; j++) {
          expanded.add(group[j]);
        }
      }
    }
    return Array.from(expanded);
  }

  function detectMentionedApps(normalizedQuery) {
    const apps = new Set();
    const keys = Object.keys(APP_HINTS);
    for (let i = 0; i < keys.length; i++) {
      const app = keys[i];
      const hints = APP_HINTS[app];
      for (let j = 0; j < hints.length; j++) {
        if (normalizedQuery.includes(hints[j])) {
          apps.add(app);
          break;
        }
      }
    }
    return apps;
  }

  function buildSearchIndex(guide) {
    const titleNorm = normalizeText(guide.title);
    const symptomsNorm = normalizeText(guide.symptoms);
    const categoryNorm = normalizeText(guide.category);
    const keywordsNorm = (guide.keywords || []).map(normalizeText);
    const keywordsJoined = keywordsNorm.join(' ');
    const stepsText = (guide.steps || [])
      .map(function (s) {
        return (s.title || '') + ' ' + (s.detail || '') + ' ' + (s.menuPath ? s.menuPath.join(' ') : '');
      })
      .join(' ');
    const bodyNorm = normalizeText((guide.cause || '') + ' ' + stepsText + ' ' + (guide.tips || []).join(' '));

    return {
      titleNorm: titleNorm,
      symptomsNorm: symptomsNorm,
      categoryNorm: categoryNorm,
      keywordsNorm: keywordsNorm,
      keywordsJoined: keywordsJoined,
      bodyNorm: bodyNorm
    };
  }

  function scoreGuide(guide, normalizedQuery, tokens, synonyms, mentionedApps) {
    const idx = guide._searchIndex || (guide._searchIndex = buildSearchIndex(guide));
    let score = 0;

    // Exact full query match
    if (idx.titleNorm.includes(normalizedQuery)) score += 60;
    if (idx.keywordsJoined.includes(normalizedQuery)) score += 50;
    if (idx.symptomsNorm.includes(normalizedQuery)) score += 40;
    if (idx.categoryNorm.includes(normalizedQuery)) score += 25;
    if (idx.bodyNorm.includes(normalizedQuery)) score += 18;

    // Exact keyword match for error codes or short terms
    for (let i = 0; i < idx.keywordsNorm.length; i++) {
      const kw = idx.keywordsNorm[i];
      if (kw === normalizedQuery) {
        score += 70;
      } else if (normalizedQuery.includes(kw) && kw.length >= 3) {
        score += 32;
      }
    }

    // Token-by-token scoring
    let matchedTokenCount = 0;
    for (let i = 0; i < tokens.length; i++) {
      const token = tokens[i];
      if (token.length < 2 && token !== '#') continue;
      let tokenHit = false;

      if (idx.titleNorm.includes(token)) {
        score += 14;
        tokenHit = true;
      }
      if (idx.keywordsJoined.includes(token)) {
        score += 12;
        tokenHit = true;
      }
      if (idx.symptomsNorm.includes(token)) {
        score += 8;
        tokenHit = true;
      }
      if (idx.bodyNorm.includes(token)) {
        score += 4;
        tokenHit = true;
      }
      if (tokenHit) matchedTokenCount++;
    }

    // Bonus when all query tokens match
    if (tokens.length > 1 && matchedTokenCount === tokens.length) {
      score += 24;
    }

    // Synonym expansion scoring
    for (let i = 0; i < synonyms.length; i++) {
      const syn = synonyms[i];
      if (idx.titleNorm.includes(syn)) score += 16;
      else if (idx.keywordsJoined.includes(syn)) score += 14;
      else if (idx.symptomsNorm.includes(syn)) score += 9;
    }

    // Gentle boost if user explicitly mentioned an app name (e.g. "loi font ppt")
    if (mentionedApps.size > 0 && score > 0) {
      if (mentionedApps.has(guide.app)) {
        score += 22;
      } else {
        score = Math.max(1, score - 12);
      }
    }

    return score;
  }

  function searchGuides(guides, query, options) {
    const opts = options || {};
    const appFilter = opts.app || 'all';
    const categoryFilter = opts.category || 'all';

    let filtered = guides.filter(function (g) {
      if (appFilter !== 'all' && g.app !== appFilter) return false;
      if (categoryFilter !== 'all' && g.category !== categoryFilter) return false;
      return true;
    });

    const normalizedQuery = normalizeText(query);
    if (!normalizedQuery) {
      return filtered.map(function (g) {
        return { guide: g, score: 0 };
      });
    }

    const tokens = tokenize(normalizedQuery);
    const synonyms = expandQueryTerms(normalizedQuery);
    const mentionedApps = detectMentionedApps(normalizedQuery);

    const scored = [];
    for (let i = 0; i < filtered.length; i++) {
      const g = filtered[i];
      const s = scoreGuide(g, normalizedQuery, tokens, synonyms, mentionedApps);
      if (s > 0) {
        scored.push({ guide: g, score: s });
      }
    }

    scored.sort(function (a, b) {
      return b.score - a.score;
    });

    // Filter out very weak incidental body-only matches when strong matches exist
    if (scored.length > 0) {
      const topScore = scored[0].score;
      const minThreshold = topScore >= 50 ? Math.max(12, Math.floor(topScore * 0.16)) : 1;
      return scored.filter(function (item) {
        return item.score >= minThreshold;
      });
    }

    return scored;
  }

  const api = {
    normalizeText: normalizeText,
    expandQueryTerms: expandQueryTerms,
    searchGuides: searchGuides
  };

  root.OfficeHelperSearch = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
