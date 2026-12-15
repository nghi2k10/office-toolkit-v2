(function () {
  'use strict';

  const data = window.OfficeHelperData || {};
  const searchApi = window.OfficeHelperSearch;
  const formulaApi = window.OfficeHelperFormula;

  const ALL_GUIDES = []
    .concat(data.word || [])
    .concat(data.excel || [])
    .concat(data.powerpoint || []);

  const FORMULAS = data.formulas || [];
  const EXCEL_ERRORS = data.excelErrors || [];

  const APP_LABELS = {
    word: 'Word',
    excel: 'Excel',
    powerpoint: 'PowerPoint'
  };

  // Word guides that word_formatter.py can automate directly in-browser
  const AUTO_FIXABLE_WORD_GUIDES = new Set([
    'word-page-number-from-page',
    'word-auto-toc',
    'word-remove-blank-page',
    'word-vietnamese-font-error',
    'word-image-wrap-text',
    'word-repeat-table-header',
    'word-table-overflow',
    'word-find-replace-empty-lines'
  ]);

  // Application State
  const state = {
    tab: 'all', // 'all' | 'word' | 'excel' | 'powerpoint' | 'formulas'
    category: 'all',
    query: '',
    selectedFormulaId: FORMULAS.length ? FORMULAS[0].id : '',
    formulaValues: {},
    separator: localStorage.getItem('oh_excel_sep') === ';' ? ';' : ',',
    wrapIfError: false,
    fallback: '""',
    activeGuideId: null,
    checkedSteps: new Set()
  };

  // DOM References
  const el = {
    searchInput: document.getElementById('searchInput'),
    clearSearchBtn: document.getElementById('clearSearchBtn'),
    totalCountBadge: document.getElementById('totalCountBadge'),
    helpOpenBtn: document.getElementById('helpOpenBtn'),
    helpModal: document.getElementById('helpModal'),
    closeHelpModalBtn: document.getElementById('closeHelpModalBtn'),
    themeToggleBtn: document.getElementById('themeToggleBtn'),
    themeIcon: document.getElementById('themeIcon'),
    guidesView: document.getElementById('guidesView'),
    formulasView: document.getElementById('formulasView'),
    wordFormatterView: document.getElementById('wordFormatterView'),
    modalAutoFixBox: document.getElementById('modalAutoFixBox'),
    modalAutoFixBtn: document.getElementById('modalAutoFixBtn'),
    categoryFilters: document.getElementById('categoryFilters'),
    resultMeta: document.getElementById('resultMeta'),
    guideGrid: document.getElementById('guideGrid'),
    emptyState: document.getElementById('emptyState'),
    emptyQueryText: document.getElementById('emptyQueryText'),
    resetFilterBtn: document.getElementById('resetFilterBtn'),
    formulaList: document.getElementById('formulaList'),
    selectedFormulaName: document.getElementById('selectedFormulaName'),
    selectedFormulaVersion: document.getElementById('selectedFormulaVersion'),
    selectedFormulaSummary: document.getElementById('selectedFormulaSummary'),
    formulaParamsForm: document.getElementById('formulaParamsForm'),
    formulaOutput: document.getElementById('formulaOutput'),
    copyFormulaBtn: document.getElementById('copyFormulaBtn'),
    wrapIfErrorCheck: document.getElementById('wrapIfErrorCheck'),
    fallbackWrap: document.getElementById('fallbackWrap'),
    fallbackInput: document.getElementById('fallbackInput'),
    excelErrorGrid: document.getElementById('excelErrorGrid'),
    guideModal: document.getElementById('guideModal'),
    closeModalBtn: document.getElementById('closeModalBtn'),
    modalBadges: document.getElementById('modalBadges'),
    modalTitle: document.getElementById('modalTitle'),
    modalSymptoms: document.getElementById('modalSymptoms'),
    modalCauseText: document.getElementById('modalCauseText'),
    stepProgressText: document.getElementById('stepProgressText'),
    modalStepsList: document.getElementById('modalStepsList'),
    modalTipsBox: document.getElementById('modalTipsBox'),
    modalTipsList: document.getElementById('modalTipsList'),
    modalRelatedBox: document.getElementById('modalRelatedBox'),
    modalRelatedList: document.getElementById('modalRelatedList'),
    toast: document.getElementById('toast')
  };

  let toastTimer = null;

  function showToast(msg) {
    el.toast.textContent = msg;
    el.toast.classList.remove('hidden');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () {
      el.toast.classList.add('hidden');
    }, 2200);
  }

  function copyToClipboard(text, successMsg) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(function () {
        showToast(successMsg || 'Đã sao chép!');
      }).catch(function () {
        fallbackCopy(text, successMsg);
      });
    } else {
      fallbackCopy(text, successMsg);
    }
  }

  function fallbackCopy(text, successMsg) {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    try {
      document.execCommand('copy');
      showToast(successMsg || 'Đã sao chép!');
    } catch (e) {
      showToast('Không thể sao chép tự động, hãy bôi đen và nhấn Ctrl + C');
    }
    document.body.removeChild(ta);
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  // Theme
  function initTheme() {
    const saved = localStorage.getItem('oh_theme') || 'light';
    applyTheme(saved);
  }

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    el.themeIcon.textContent = theme === 'dark' ? '☀️' : '🌙';
    localStorage.setItem('oh_theme', theme);
  }

  // Counts
  function updateCounts() {
    const wordCount = (data.word || []).length;
    const excelCount = (data.excel || []).length;
    const pptCount = (data.powerpoint || []).length;
    const total = ALL_GUIDES.length;

    el.totalCountBadge.textContent = total + ' hướng dẫn';
    document.getElementById('count-all').textContent = total;
    document.getElementById('count-word').textContent = wordCount;
    document.getElementById('count-excel').textContent = excelCount;
    document.getElementById('count-powerpoint').textContent = pptCount;
  }

  // Category Pills
  function renderCategoryPills() {
    const appScope = state.tab === 'all' ? ALL_GUIDES : ALL_GUIDES.filter(function (g) {
      return g.app === state.tab;
    });

    const catSet = new Set();
    appScope.forEach(function (g) { catSet.add(g.category); });
    const categories = ['all'].concat(Array.from(catSet));

    if (!categories.includes(state.category)) {
      state.category = 'all';
    }

    el.categoryFilters.innerHTML = categories.map(function (cat) {
      const label = cat === 'all' ? 'Tất cả danh mục' : cat;
      const activeClass = state.category === cat ? ' active' : '';
      return '<button type="button" class="cat-pill' + activeClass + '" data-cat="' + escapeHtml(cat) + '">' + escapeHtml(label) + '</button>';
    }).join('');
  }

  // Guides Grid
  function renderGuides() {
    const results = searchApi.searchGuides(ALL_GUIDES, state.query, {
      app: state.tab === 'formulas' ? 'all' : state.tab,
      category: state.category
    });

    if (state.query.trim()) {
      el.resultMeta.textContent = 'Tìm thấy ' + results.length + ' hướng dẫn phù hợp';
    } else {
      el.resultMeta.textContent = 'Đang hiển thị ' + results.length + ' hướng dẫn';
    }

    if (results.length === 0) {
      el.guideGrid.innerHTML = '';
      el.emptyQueryText.textContent = state.query;
      el.emptyState.classList.remove('hidden');
      return;
    }

    el.emptyState.classList.add('hidden');
    el.guideGrid.innerHTML = results.map(function (item) {
      const g = item.guide;
      const shortcutHtml = g.shortcut
        ? '<span class="shortcut-inline">⌨ ' + escapeHtml(g.shortcut) + '</span>'
        : '<span>' + g.steps.length + ' bước thao tác</span>';

      return (
        '<button type="button" class="guide-card" data-guide-id="' + escapeHtml(g.id) + '">' +
          '<div class="card-top">' +
            '<div class="card-badges">' +
              '<span class="app-badge ' + g.app + '">' + APP_LABELS[g.app] + '</span>' +
              '<span class="cat-badge">' + escapeHtml(g.category) + '</span>' +
            '</div>' +
          '</div>' +
          '<h3 class="card-title">' + escapeHtml(g.title) + '</h3>' +
          '<p class="card-symptoms">' + escapeHtml(g.symptoms) + '</p>' +
          '<div class="card-footer">' +
            shortcutHtml +
            '<span class="open-link">Xem cách xử lý →</span>' +
          '</div>' +
        '</button>'
      );
    }).join('');
  }

  // Modal Guide Detail
  function openGuideModal(guideId) {
    const guide = ALL_GUIDES.find(function (g) { return g.id === guideId; });
    if (!guide) return;

    state.activeGuideId = guide.id;
    state.checkedSteps = new Set();

    const badges = [
      '<span class="app-badge ' + guide.app + '">' + APP_LABELS[guide.app] + '</span>',
      '<span class="cat-badge">' + escapeHtml(guide.category) + '</span>',
      '<span class="version-badge">Mức độ: ' + escapeHtml(guide.difficulty) + '</span>'
    ];
    if (guide.shortcut) {
      badges.push('<span class="kbd-badge">⌨ ' + escapeHtml(guide.shortcut) + '</span>');
    }
    el.modalBadges.innerHTML = badges.join('');

    el.modalTitle.textContent = guide.title;
    el.modalSymptoms.textContent = guide.symptoms;
    el.modalCauseText.textContent = ' ' + guide.cause;

    if (el.modalAutoFixBox) {
      el.modalAutoFixBox.classList.toggle('hidden', !AUTO_FIXABLE_WORD_GUIDES.has(guide.id));
    }

    renderModalSteps(guide);

    // Tips
    if (guide.tips && guide.tips.length) {
      el.modalTipsBox.classList.remove('hidden');
      el.modalTipsList.innerHTML = guide.tips.map(function (t) {
        return '<li>' + escapeHtml(t) + '</li>';
      }).join('');
    } else {
      el.modalTipsBox.classList.add('hidden');
    }

    // Related
    const related = (guide.relatedIds || [])
      .map(function (rid) { return ALL_GUIDES.find(function (x) { return x.id === rid; }); })
      .filter(Boolean);

    if (related.length) {
      el.modalRelatedBox.classList.remove('hidden');
      el.modalRelatedList.innerHTML = related.map(function (rg) {
        return '<button type="button" class="related-pill" data-related-id="' + escapeHtml(rg.id) + '">' +
          '<span class="app-badge ' + rg.app + '">' + APP_LABELS[rg.app] + '</span> ' + escapeHtml(rg.title) +
        '</button>';
      }).join('');
    } else {
      el.modalRelatedBox.classList.add('hidden');
    }

    el.guideModal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
  }

  function renderModalSteps(guide) {
    el.stepProgressText.textContent = state.checkedSteps.size + ' / ' + guide.steps.length + ' bước';

    el.modalStepsList.innerHTML = guide.steps.map(function (step, index) {
      const isDone = state.checkedSteps.has(index);
      const menuHtml = step.menuPath && step.menuPath.length
        ? '<div class="menu-path">' + step.menuPath.map(function (crumb) {
            return '<span class="menu-crumb">' + escapeHtml(crumb) + '</span>';
          }).join('<span class="menu-arrow">→</span>') + '</div>'
        : '';

      const kbdHtml = step.shortcut
        ? '<span class="kbd-badge">⌨ ' + escapeHtml(step.shortcut) + '</span>'
        : '';

      const copyHtml = step.copyText
        ? '<button type="button" class="copy-snippet-btn" data-copy="' + escapeHtml(step.copyText) + '">📋 Copy: ' + escapeHtml(step.copyText) + '</button>'
        : '';

      const metaHtml = (menuHtml || kbdHtml || copyHtml)
        ? '<div class="step-meta">' + menuHtml + kbdHtml + copyHtml + '</div>'
        : '';

      return (
        '<li class="step-item' + (isDone ? ' done' : '') + '">' +
          '<input type="checkbox" class="step-check" data-step-idx="' + index + '"' + (isDone ? ' checked' : '') + ' aria-label="Đánh dấu hoàn thành bước ' + (index + 1) + '" />' +
          '<div class="step-content">' +
            '<div class="step-title">Bước ' + (index + 1) + ': ' + escapeHtml(step.title) + '</div>' +
            '<div class="step-detail">' + escapeHtml(step.detail) + '</div>' +
            metaHtml +
          '</div>' +
        '</li>'
      );
    }).join('');
  }

  function closeGuideModal() {
    el.guideModal.classList.add('hidden');
    document.body.style.overflow = '';
    state.activeGuideId = null;
  }

  function openHelpModal() {
    if (!el.helpModal) return;
    el.helpModal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
  }

  function closeHelpModal() {
    if (!el.helpModal) return;
    el.helpModal.classList.add('hidden');
    if (el.guideModal.classList.contains('hidden')) {
      document.body.style.overflow = '';
    }
  }

  // Formula Builder View
  function renderFormulaSidebar() {
    const groups = {};
    FORMULAS.forEach(function (f) {
      if (!groups[f.group]) groups[f.group] = [];
      groups[f.group].push(f);
    });

    el.formulaList.innerHTML = Object.keys(groups).map(function (groupName) {
      const itemsHtml = groups[groupName].map(function (f) {
        const active = f.id === state.selectedFormulaId ? ' active' : '';
        return '<button type="button" class="formula-item-btn' + active + '" data-formula-id="' + escapeHtml(f.id) + '">' + escapeHtml(f.name) + '</button>';
      }).join('');
      return '<div class="formula-group-title">' + escapeHtml(groupName) + '</div>' + itemsHtml;
    }).join('');
  }

  function renderFormulaWorkspace() {
    const f = FORMULAS.find(function (item) { return item.id === state.selectedFormulaId; });
    if (!f) return;

    el.selectedFormulaName.textContent = f.name;
    el.selectedFormulaVersion.textContent = f.version;
    el.selectedFormulaSummary.textContent = f.summary;

    // Ensure default values exist
    if (!state.formulaValues[f.id]) {
      const defaults = {};
      f.params.forEach(function (p) { defaults[p.key] = p.defaultValue || ''; });
      state.formulaValues[f.id] = defaults;
    }

    const currentVals = state.formulaValues[f.id];

    el.formulaParamsForm.innerHTML = f.params.map(function (p) {
      const val = currentVals[p.key] !== undefined ? currentVals[p.key] : (p.defaultValue || '');
      let inputHtml = '';
      if (p.type === 'select') {
        inputHtml = '<select data-param-key="' + escapeHtml(p.key) + '">' +
          p.options.map(function (opt) {
            const sel = opt.value === val ? ' selected' : '';
            return '<option value="' + escapeHtml(opt.value) + '"' + sel + '>' + escapeHtml(opt.label) + '</option>';
          }).join('') +
        '</select>';
      } else {
        inputHtml = '<input type="text" data-param-key="' + escapeHtml(p.key) + '" value="' + escapeHtml(val) + '" placeholder="' + escapeHtml(p.placeholder || '') + '" />';
      }

      return (
        '<div class="param-field">' +
          '<label>' + escapeHtml(p.label) + '</label>' +
          inputHtml +
          (p.hint ? '<span class="param-hint">' + escapeHtml(p.hint) + '</span>' : '') +
        '</div>'
      );
    }).join('');

    updateFormulaOutput();
  }

  function updateFormulaOutput() {
    const f = FORMULAS.find(function (item) { return item.id === state.selectedFormulaId; });
    if (!f) return;
    const output = formulaApi.buildExcelFormula(f, state.formulaValues[f.id], {
      separator: state.separator,
      wrapIfError: state.wrapIfError,
      fallback: state.fallback
    });
    el.formulaOutput.textContent = output;
  }

  function renderExcelErrors() {
    el.excelErrorGrid.innerHTML = EXCEL_ERRORS.map(function (err) {
      return (
        '<div class="error-card">' +
          '<div class="error-code">' + escapeHtml(err.code) + '</div>' +
          '<div class="error-meaning">' + escapeHtml(err.meaning) + '</div>' +
          '<p class="error-desc"><strong>Nguyên nhân:</strong> ' + escapeHtml(err.causes) + '</p>' +
          '<p class="error-desc"><strong>Sửa nhanh:</strong> ' + escapeHtml(err.quickFix) + '</p>' +
          '<button type="button" class="error-fix-btn" data-open-guide="' + escapeHtml(err.guideId) + '">Xem hướng dẫn sửa chi tiết →</button>' +
        '</div>'
      );
    }).join('');
  }

  function switchTab(newTab) {
    state.tab = newTab;
    state.category = 'all';

    document.querySelectorAll('.tab-btn').forEach(function (btn) {
      const isActive = btn.getAttribute('data-tab') === newTab;
      btn.classList.toggle('active', isActive);
      btn.setAttribute('aria-selected', isActive ? 'true' : 'false');
    });

    if (newTab === 'formulas') {
      el.guidesView.classList.add('hidden');
      el.wordFormatterView.classList.add('hidden');
      el.formulasView.classList.remove('hidden');
    } else if (newTab === 'word-formatter') {
      el.guidesView.classList.add('hidden');
      el.formulasView.classList.add('hidden');
      el.wordFormatterView.classList.remove('hidden');
      if (window.OfficeHelperWordFormatter) {
        window.OfficeHelperWordFormatter.onTabActivated();
      }
    } else {
      el.formulasView.classList.add('hidden');
      el.wordFormatterView.classList.add('hidden');
      el.guidesView.classList.remove('hidden');
      renderCategoryPills();
      renderGuides();
    }
  }

  // Event Bindings
  function bindEvents() {
    // Theme toggle
    el.themeToggleBtn.addEventListener('click', function () {
      const current = document.documentElement.getAttribute('data-theme');
      applyTheme(current === 'dark' ? 'light' : 'dark');
    });

    // Help modal
    if (el.helpOpenBtn) {
      el.helpOpenBtn.addEventListener('click', openHelpModal);
    }
    if (el.closeHelpModalBtn) {
      el.closeHelpModalBtn.addEventListener('click', closeHelpModal);
    }
    if (el.helpModal) {
      el.helpModal.addEventListener('click', function (e) {
        if (e.target === el.helpModal) closeHelpModal();
      });
    }

    // Search input
    el.searchInput.addEventListener('input', function () {
      state.query = el.searchInput.value;
      el.clearSearchBtn.classList.toggle('hidden', state.query.length === 0);
      if (state.tab === 'formulas' || state.tab === 'word-formatter') {
        switchTab('all');
      } else {
        renderGuides();
      }
    });

    el.clearSearchBtn.addEventListener('click', function () {
      el.searchInput.value = '';
      state.query = '';
      el.clearSearchBtn.classList.add('hidden');
      renderGuides();
      el.searchInput.focus();
    });

    // Quick suggestion chips
    document.querySelectorAll('.chip').forEach(function (chip) {
      chip.addEventListener('click', function () {
        const q = chip.getAttribute('data-query');
        el.searchInput.value = q;
        state.query = q;
        el.clearSearchBtn.classList.remove('hidden');
        if (state.tab === 'formulas' || state.tab === 'word-formatter') {
          switchTab('all');
        } else {
          renderGuides();
        }
      });
    });

    // App tabs
    document.querySelectorAll('.tab-btn').forEach(function (btn) {
      btn.addEventListener('click', function () {
        switchTab(btn.getAttribute('data-tab'));
      });
    });

    // Category pills
    el.categoryFilters.addEventListener('click', function (e) {
      const pill = e.target.closest('.cat-pill');
      if (!pill) return;
      state.category = pill.getAttribute('data-cat');
      renderCategoryPills();
      renderGuides();
    });

    // Guide card click
    el.guideGrid.addEventListener('click', function (e) {
      const card = e.target.closest('.guide-card');
      if (!card) return;
      openGuideModal(card.getAttribute('data-guide-id'));
    });

    // Reset empty state
    el.resetFilterBtn.addEventListener('click', function () {
      el.searchInput.value = '';
      state.query = '';
      state.category = 'all';
      el.clearSearchBtn.classList.add('hidden');
      switchTab('all');
    });

    // Modal interactions
    el.closeModalBtn.addEventListener('click', closeGuideModal);
    if (el.modalAutoFixBtn) {
      el.modalAutoFixBtn.addEventListener('click', function () {
        closeGuideModal();
        switchTab('word-formatter');
      });
    }
    el.guideModal.addEventListener('click', function (e) {
      if (e.target === el.guideModal) closeGuideModal();
    });

    el.modalStepsList.addEventListener('change', function (e) {
      if (!e.target.classList.contains('step-check')) return;
      const idx = Number(e.target.getAttribute('data-step-idx'));
      if (e.target.checked) state.checkedSteps.add(idx);
      else state.checkedSteps.delete(idx);

      const guide = ALL_GUIDES.find(function (g) { return g.id === state.activeGuideId; });
      if (guide) renderModalSteps(guide);
    });

    el.modalStepsList.addEventListener('click', function (e) {
      const btn = e.target.closest('.copy-snippet-btn');
      if (!btn) return;
      copyToClipboard(btn.getAttribute('data-copy'), 'Đã sao chép vào Clipboard!');
    });

    el.modalRelatedList.addEventListener('click', function (e) {
      const btn = e.target.closest('.related-pill');
      if (!btn) return;
      openGuideModal(btn.getAttribute('data-related-id'));
    });

    // Formula Builder events
    el.formulaList.addEventListener('click', function (e) {
      const btn = e.target.closest('.formula-item-btn');
      if (!btn) return;
      state.selectedFormulaId = btn.getAttribute('data-formula-id');
      renderFormulaSidebar();
      renderFormulaWorkspace();
    });

    el.formulaParamsForm.addEventListener('input', function (e) {
      const key = e.target.getAttribute('data-param-key');
      if (!key) return;
      state.formulaValues[state.selectedFormulaId][key] = e.target.value;
      updateFormulaOutput();
    });

    el.formulaParamsForm.addEventListener('change', function (e) {
      const key = e.target.getAttribute('data-param-key');
      if (!key) return;
      state.formulaValues[state.selectedFormulaId][key] = e.target.value;
      updateFormulaOutput();
    });

    document.querySelectorAll('.seg-btn').forEach(function (btn) {
      const sep = btn.getAttribute('data-sep');
      btn.classList.toggle('active', sep === state.separator);
      btn.addEventListener('click', function () {
        state.separator = sep;
        localStorage.setItem('oh_excel_sep', sep);
        document.querySelectorAll('.seg-btn').forEach(function (b) {
          b.classList.toggle('active', b.getAttribute('data-sep') === sep);
        });
        updateFormulaOutput();
      });
    });

    el.wrapIfErrorCheck.addEventListener('change', function () {
      state.wrapIfError = el.wrapIfErrorCheck.checked;
      el.fallbackWrap.classList.toggle('hidden', !state.wrapIfError);
      updateFormulaOutput();
    });

    el.fallbackInput.addEventListener('input', function () {
      state.fallback = el.fallbackInput.value;
      updateFormulaOutput();
    });

    el.copyFormulaBtn.addEventListener('click', function () {
      copyToClipboard(el.formulaOutput.textContent, 'Đã sao chép công thức Excel!');
    });

    el.excelErrorGrid.addEventListener('click', function (e) {
      const btn = e.target.closest('.error-fix-btn');
      if (!btn) return;
      openGuideModal(btn.getAttribute('data-open-guide'));
    });

    // Global keyboard shortcuts
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') {
        if (el.helpModal && !el.helpModal.classList.contains('hidden')) {
          closeHelpModal();
        } else if (!el.guideModal.classList.contains('hidden')) {
          closeGuideModal();
        }
      } else if (e.key === '/' && document.activeElement !== el.searchInput &&
                 document.activeElement.tagName !== 'INPUT' &&
                 document.activeElement.tagName !== 'TEXTAREA') {
        e.preventDefault();
        el.searchInput.focus();
      }
    });
  }

  // Initialize
  function init() {
    initTheme();
    updateCounts();
    renderCategoryPills();
    renderGuides();
    renderFormulaSidebar();
    renderFormulaWorkspace();
    renderExcelErrors();
    bindEvents();
  }

  init();
})();
