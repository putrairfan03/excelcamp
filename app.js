/**
 * ExcelCamp Application Controller
 * Manages workspace state, localStorage persistence, Formula Lab,
 * Shortcut Dojo, Master Cheat Sheet modal, and Speed Drill exam mode.
 */

(function () {
  'use strict';

  const STORAGE_KEY = 'excelcamp_progress_v1';
  const TRACKS = window.ExcelCurriculum.TRACKS;
  const CHEAT_SHEET = window.ExcelCurriculum.CHEAT_SHEET;
  const COLS = ['A', 'B', 'C', 'D', 'E', 'F'];
  const GRID_ROWS = 10;

  // ---------- Persistent State ----------
  const defaultState = {
    xp: 0,
    streak: 0,
    completed: {}, // { lessonId: true }
    trackIdx: 0,
    lessonIdx: 0
  };

  let state = loadState();
  let selectedCell = null;
  let activeGridData = [];
  let spillMap = {}; // { 'R-C': value }
  let targetSolved = false;
  let targetError = false;
  let sequenceProgress = [];
  let livePressed = new Set();

  // Drill state
  let drillActive = false;
  let drillQuestions = [];
  let drillIndex = 0;
  let drillScore = 0;
  let drillTimer = null;
  let drillSeconds = 0;

  // Cheat sheet filter state
  let cheatLevel = 'All';
  let cheatCat = 'All';

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return Object.assign({}, defaultState);
      const parsed = JSON.parse(raw);
      return {
        xp: Number(parsed.xp) || 0,
        streak: Number(parsed.streak) || 0,
        completed: parsed.completed && typeof parsed.completed === 'object' ? parsed.completed : {},
        trackIdx: Math.min(TRACKS.length - 1, Math.max(0, Number(parsed.trackIdx) || 0)),
        lessonIdx: Math.max(0, Number(parsed.lessonIdx) || 0)
      };
    } catch {
      return Object.assign({}, defaultState);
    }
  }

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch {
      // Ignore storage quota errors
    }
  }

  function getAllLessons() {
    return TRACKS.flatMap((t, ti) => t.lessons.map((l, li) => ({ track: t, lesson: l, ti, li })));
  }

  function getCurrentTrack() {
    return TRACKS[state.trackIdx] || TRACKS[0];
  }

  function getCurrentLesson() {
    const t = getCurrentTrack();
    if (state.lessonIdx >= t.lessons.length) state.lessonIdx = 0;
    return t.lessons[state.lessonIdx];
  }

  // ---------- DOM Cache ----------
  const el = {
    xpDisplay: document.getElementById('xp-display'),
    xpFloatAnchor: document.getElementById('xp-float-anchor'),
    streakDisplay: document.getElementById('streak-display'),
    masteryBar: document.getElementById('mastery-bar'),
    masteryLabel: document.getElementById('mastery-label'),
    masteryBarMobile: document.getElementById('mastery-bar-mobile'),
    masteryLabelMobile: document.getElementById('mastery-label-mobile'),
    trackNav: document.getElementById('track-nav'),

    lessonTrackLabel: document.getElementById('lesson-track-label'),
    lessonLevelBadge: document.getElementById('lesson-level-badge'),
    lessonXpBadge: document.getElementById('lesson-xp-badge'),
    lessonDoneBadge: document.getElementById('lesson-done-badge'),
    lessonTitle: document.getElementById('lesson-title'),
    lessonPills: document.getElementById('lesson-pills'),
    lessonExplanation: document.getElementById('lesson-explanation'),
    lessonCategoryTag: document.getElementById('lesson-category-tag'),
    lessonSyntax: document.getElementById('lesson-syntax'),
    lessonTask: document.getElementById('lesson-task'),
    lessonCounter: document.getElementById('lesson-counter'),

    toggleHintBtn: document.getElementById('toggle-hint-btn'),
    toggleSolutionBtn: document.getElementById('toggle-solution-btn'),
    hintPanel: document.getElementById('hint-panel'),
    lessonHintText: document.getElementById('lesson-hint-text'),
    solutionPanel: document.getElementById('solution-panel'),
    lessonSolutionText: document.getElementById('lesson-solution-text'),
    applySolutionBtn: document.getElementById('apply-solution-btn'),

    prevLessonBtn: document.getElementById('prev-lesson-btn'),
    nextLessonBtn: document.getElementById('next-lesson-btn'),

    simModeDot: document.getElementById('sim-mode-dot'),
    simModeLabel: document.getElementById('sim-mode-label'),
    simTargetPill: document.getElementById('sim-target-pill'),
    resetProgressBtn: document.getElementById('reset-progress-btn'),

    modeFormula: document.getElementById('mode-formula'),
    activeCellBox: document.getElementById('active-cell-box'),
    formulaInput: document.getElementById('formula-input'),
    runFormulaBtn: document.getElementById('run-formula-btn'),
    excelTable: document.getElementById('excel-table'),
    formulaFeedback: document.getElementById('formula-feedback'),

    modeShortcut: document.getElementById('mode-shortcut'),
    dojoPreviewState: document.getElementById('dojo-preview-state'),
    dojoReplayBtn: document.getElementById('dojo-replay-btn'),
    dojoSheetPreview: document.getElementById('dojo-sheet-preview'),
    dojoZone: document.getElementById('dojo-zone'),
    dojoStatusLabel: document.getElementById('dojo-status-label'),
    dojoPromptType: document.getElementById('dojo-prompt-type'),
    dojoTargetKeys: document.getElementById('dojo-target-keys'),
    dojoLiveKeys: document.getElementById('dojo-live-keys'),
    dojoFallbackBtn: document.getElementById('dojo-fallback-btn'),
    dojoFallbackLabel: document.getElementById('dojo-fallback-label'),
    dojoRestrictedNote: document.getElementById('dojo-restricted-note'),
    shortcutFeedback: document.getElementById('shortcut-feedback'),

    // Modals
    openCheatBtn: document.getElementById('open-cheatsheet-btn'),
    closeCheatBtn: document.getElementById('close-cheatsheet-btn'),
    cheatModal: document.getElementById('cheatsheet-modal'),
    cheatSearch: document.getElementById('cheat-search'),
    cheatLevelFilters: document.getElementById('cheat-level-filters'),
    cheatCatFilters: document.getElementById('cheat-cat-filters'),
    cheatGrid: document.getElementById('cheat-grid'),

    openDrillBtn: document.getElementById('open-drill-btn'),
    closeDrillBtn: document.getElementById('close-drill-btn'),
    drillModal: document.getElementById('drill-modal'),
    drillBody: document.getElementById('drill-body')
  };

  // ---------- Helpers ----------
  function badgeClass(level) {
    switch (level) {
      case 'Basic': return 'badge-basic';
      case 'Intermediate': return 'badge-intermediate';
      case 'Advanced': return 'badge-advanced';
      case 'Master': return 'badge-master';
      default: return 'badge-basic';
    }
  }

  function cellCoordToRC(coord) {
    const m = /^([A-F])(\d+)$/i.exec(coord);
    if (!m) return { r: 0, c: 0 };
    return {
      r: parseInt(m[2], 10) - 1,
      c: COLS.indexOf(m[1].toUpperCase())
    };
  }

  function rcToCoord(r, c) {
    return `${COLS[c]}${r + 1}`;
  }

  function cloneGrid(grid) {
    const out = [];
    for (let r = 0; r < GRID_ROWS; r++) {
      const row = [];
      for (let c = 0; c < COLS.length; c++) {
        row.push(grid && grid[r] && grid[r][c] !== undefined ? grid[r][c] : '');
      }
      out.push(row);
    }
    return out;
  }

  function showXpFloat(amount) {
    const span = document.createElement('span');
    span.className = 'animate-xp inline-block font-mono-code font-extrabold text-sm text-emerald-400 whitespace-nowrap drop-shadow';
    span.textContent = `+${amount} XP`;
    el.xpFloatAnchor.innerHTML = '';
    el.xpFloatAnchor.appendChild(span);
    setTimeout(() => span.remove(), 1150);
  }

  function awardLesson(lesson) {
    const alreadyDone = !!state.completed[lesson.id];
    if (!alreadyDone) {
      state.completed[lesson.id] = true;
      state.xp += lesson.xp;
      state.streak += 1;
      saveState();
      showXpFloat(lesson.xp);
      renderHeaderStats();
      renderTrackNav();
      renderLessonPills();
      el.lessonDoneBadge.classList.remove('hidden');
      return true;
    }
    return false;
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  // ---------- Render Header & Tracks ----------
  function renderHeaderStats() {
    const total = getAllLessons().length;
    const done = Object.keys(state.completed).length;
    const pct = total ? Math.round((done / total) * 100) : 0;

    el.xpDisplay.textContent = state.xp.toLocaleString();
    el.streakDisplay.textContent = state.streak;
    el.masteryLabel.textContent = `${done} / ${total} (${pct}%)`;
    el.masteryBar.style.width = `${pct}%`;
    el.masteryLabelMobile.textContent = `${pct}%`;
    el.masteryBarMobile.style.width = `${pct}%`;
  }

  function renderTrackNav() {
    el.trackNav.innerHTML = '';
    TRACKS.forEach((track, idx) => {
      const doneCount = track.lessons.filter(l => state.completed[l.id]).length;
      const totalCount = track.lessons.length;
      const isActive = idx === state.trackIdx;

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `shrink-0 px-3.5 py-2 rounded-xl border text-left transition cursor-pointer flex items-center gap-2.5 ${
        isActive
          ? 'track-btn-active'
          : 'bg-navy-800/80 hover:bg-navy-700 text-slate-200 border-slate-600/30'
      }`;
      btn.innerHTML = `
        <span class="text-base leading-none">${track.icon}</span>
        <div class="leading-tight">
          <div class="text-[10px] font-bold uppercase tracking-wider ${isActive ? 'text-emerald-100' : 'text-slate-400'}">Track ${track.number}</div>
          <div class="text-xs font-bold whitespace-nowrap">${escapeHtml(track.shortTitle)} <span class="font-mono-code font-medium opacity-80">${doneCount}/${totalCount}</span></div>
        </div>
      `;
      btn.addEventListener('click', () => {
        state.trackIdx = idx;
        state.lessonIdx = 0;
        saveState();
        renderAll();
      });
      el.trackNav.appendChild(btn);
    });
  }

  function renderLessonPills() {
    const track = getCurrentTrack();
    el.lessonPills.innerHTML = '';
    track.lessons.forEach((lesson, idx) => {
      const done = !!state.completed[lesson.id];
      const active = idx === state.lessonIdx;
      const pill = document.createElement('button');
      pill.type = 'button';
      pill.title = lesson.title;
      pill.className = `w-7 h-7 rounded-lg text-[11px] font-mono-code font-bold border transition shrink-0 cursor-pointer flex items-center justify-center ${
        active
          ? 'bg-navy-900 text-white border-navy-900 shadow-sm scale-105'
          : done
            ? 'bg-emerald-100 text-excel-700 border-emerald-300 hover:bg-emerald-200'
            : 'bg-white text-slate-500 border-slate-200 hover:bg-slate-100'
      }`;
      pill.textContent = done && !active ? '✓' : String(idx + 1);
      pill.addEventListener('click', () => {
        state.lessonIdx = idx;
        saveState();
        renderAll();
      });
      el.lessonPills.appendChild(pill);
    });
  }

  // ---------- Render Active Lesson ----------
  function renderAll() {
    renderHeaderStats();
    renderTrackNav();

    const track = getCurrentTrack();
    const lesson = getCurrentLesson();

    // Left panel
    el.lessonTrackLabel.textContent = `Track ${track.number}: ${track.shortTitle}`;
    el.lessonLevelBadge.textContent = lesson.level;
    el.lessonLevelBadge.className = `text-[10.5px] font-bold uppercase tracking-wider px-2.5 py-0.5 rounded-full ${badgeClass(lesson.level)}`;
    el.lessonXpBadge.textContent = `+${lesson.xp} XP`;
    el.lessonDoneBadge.classList.toggle('hidden', !state.completed[lesson.id]);
    el.lessonTitle.textContent = lesson.title;
    el.lessonExplanation.textContent = lesson.explanation;
    el.lessonCategoryTag.textContent = lesson.category;
    el.lessonSyntax.textContent = lesson.syntax;
    el.lessonTask.textContent = lesson.task;
    el.lessonHintText.textContent = lesson.hint;

    // Reset collapsible hint/solution
    el.hintPanel.classList.add('hidden');
    el.solutionPanel.classList.add('hidden');

    renderLessonPills();

    // Navigation buttons
    el.lessonCounter.textContent = `${state.lessonIdx + 1} / ${track.lessons.length}`;
    el.prevLessonBtn.disabled = state.trackIdx === 0 && state.lessonIdx === 0;
    const isLastOverall = state.trackIdx === TRACKS.length - 1 && state.lessonIdx === track.lessons.length - 1;
    el.nextLessonBtn.querySelector('span').textContent = isLastOverall ? 'Finish 🎉' : 'Next Lesson';

    // Mode switch
    if (track.mode === 'formula') {
      el.simModeLabel.textContent = 'Mode A: Formula Lab';
      el.simModeDot.className = 'w-2.5 h-2.5 rounded-full bg-excel-500';
      el.simTargetPill.textContent = `Target: ${lesson.targetCell}`;
      el.simTargetPill.className = 'text-[11px] font-mono-code font-semibold px-2.5 py-0.5 rounded-full bg-amber-100 text-amber-800 border border-amber-300';
      el.modeFormula.classList.remove('hidden');
      el.modeShortcut.classList.add('hidden');

      el.lessonSolutionText.textContent = lesson.solution;
      el.applySolutionBtn.classList.remove('hidden');

      setupFormulaLab(lesson);
    } else {
      el.simModeLabel.textContent = 'Mode B: Shortcut Dojo';
      el.simModeDot.className = 'w-2.5 h-2.5 rounded-full bg-blue-500';
      el.simTargetPill.textContent = lesson.sequence ? 'Sequence' : 'Combo';
      el.simTargetPill.className = 'text-[11px] font-mono-code font-semibold px-2.5 py-0.5 rounded-full bg-blue-100 text-blue-800 border border-blue-300';
      el.modeFormula.classList.add('hidden');
      el.modeShortcut.classList.remove('hidden');

      el.lessonSolutionText.textContent = lesson.displayKeys.join(lesson.sequence ? ' → ' : ' + ');
      el.applySolutionBtn.classList.add('hidden');

      setupShortcutDojo(lesson);
    }
  }

  // ---------- MODE A: Formula Lab ----------
  function setupFormulaLab(lesson) {
    activeGridData = cloneGrid(lesson.grid);
    spillMap = {};
    targetSolved = false;
    targetError = false;
    selectedCell = lesson.targetCell;
    el.activeCellBox.textContent = selectedCell;
    el.formulaInput.value = '';

    setFormulaFeedback('neutral', 'Ready.', `Type your formula in the <code class="font-mono-code bg-slate-200 px-1 rounded text-[11.5px]">fx</code> bar for cell <strong>${lesson.targetCell}</strong> and click <strong>Run Formula</strong>.`);
    renderGrid(lesson);
  }

  function renderGrid(lesson) {
    const targetRC = cellCoordToRC(lesson.targetCell);
    let html = '<thead><tr><th class="corner-header"></th>';
    COLS.forEach(c => { html += `<th>${c}</th>`; });
    html += '</tr></thead><tbody>';

    for (let r = 0; r < GRID_ROWS; r++) {
      html += `<tr><td class="row-header">${r + 1}</td>`;
      for (let c = 0; c < COLS.length; c++) {
        const coord = rcToCoord(r, c);
        const spillKey = `${r}-${c}`;
        const hasSpill = Object.prototype.hasOwnProperty.call(spillMap, spillKey);
        let val = hasSpill ? spillMap[spillKey] : activeGridData[r][c];
        const isTarget = r === targetRC.r && c === targetRC.c;
        const isSelected = selectedCell === coord;
        const isHeaderRow = r === 0 && activeGridData[0].some(v => v !== '');
        const isNum = typeof val === 'number' || (/^\-?\$?[\d,]+(\.\d+)?%?$/.test(String(val)) && String(val).trim() !== '');

        const classes = [];
        if (isHeaderRow) classes.push('cell-header-row');
        if (isNum && !isHeaderRow) classes.push('cell-num');
        if (isTarget && targetError) classes.push('cell-error');
        else if (isTarget && targetSolved) classes.push('cell-target-solved');
        else if (isTarget) classes.push('cell-target');
        else if (hasSpill) classes.push('cell-spill');
        if (isSelected) classes.push('cell-selected');

        const displayText = val === '' ? (isTarget ? '?' : '') : window.ExcelEngine.formatOutput(val);
        html += `<td data-coord="${coord}" data-r="${r}" data-c="${c}" class="${classes.join(' ')}" title="${coord}: ${escapeHtml(String(val))}">${escapeHtml(displayText)}</td>`;
      }
      html += '</tr>';
    }
    html += '</tbody>';
    el.excelTable.innerHTML = html;

    el.excelTable.querySelectorAll('td[data-coord]').forEach(td => {
      td.addEventListener('click', () => {
        const coord = td.getAttribute('data-coord');
        // If user is mid-formula after an operator/paren/comma, insert the reference
        const val = el.formulaInput.value;
        const isFormulaEditing = document.activeElement === el.formulaInput || (val.startsWith('=') && /[=(,:+\-*/&<>]$/.test(val.trim()));
        if (isFormulaEditing && coord !== selectedCell) {
          const start = el.formulaInput.selectionStart ?? val.length;
          const end = el.formulaInput.selectionEnd ?? val.length;
          el.formulaInput.value = val.slice(0, start) + coord + val.slice(end);
          el.formulaInput.focus();
          el.formulaInput.setSelectionRange(start + coord.length, start + coord.length);
          return;
        }
        selectedCell = coord;
        el.activeCellBox.textContent = coord;
        renderGrid(lesson);
      });
    });
  }

  function setFormulaFeedback(type, title, bodyHtml) {
    const styles = {
      neutral: 'border-slate-200 bg-slate-50 text-slate-600',
      success: 'border-emerald-300 bg-emerald-50 text-emerald-900 animate-pop',
      error: 'border-rose-300 bg-rose-50 text-rose-900 animate-shake',
      warn: 'border-amber-300 bg-amber-50 text-amber-900'
    };
    const icons = { neutral: '📊', success: '✅', error: '❌', warn: '⚠️' };
    el.formulaFeedback.className = `mx-3 sm:mx-4 mb-3 sm:mb-4 rounded-xl border p-3 text-[12.5px] flex items-start gap-2.5 ${styles[type] || styles.neutral}`;
    el.formulaFeedback.innerHTML = `<span class="text-base leading-none mt-0.5">${icons[type] || '📊'}</span><div><strong class="font-bold">${escapeHtml(title)}</strong> ${bodyHtml}</div>`;
  }

  function compareResults(userRes, expectedRes) {
    if (userRes.isArray && expectedRes.isArray) {
      if (userRes.arrayRows.length !== expectedRes.arrayRows.length) return false;
      for (let r = 0; r < userRes.arrayRows.length; r++) {
        const ur = userRes.arrayRows[r];
        const er = expectedRes.arrayRows[r];
        if (ur.length !== er.length) return false;
        for (let c = 0; c < ur.length; c++) {
          if (!window.ExcelEngine.valuesEqual(ur[c], er[c])) return false;
        }
      }
      return true;
    }
    if (userRes.isArray || expectedRes.isArray) return false;
    return window.ExcelEngine.valuesEqual(userRes.value, expectedRes.value);
  }

  function handleRunFormula() {
    const lesson = getCurrentLesson();
    const formula = el.formulaInput.value.trim();
    const targetRC = cellCoordToRC(lesson.targetCell);

    // Always evaluate against the clean original lesson grid
    const baseGrid = cloneGrid(lesson.grid);
    const userRes = window.ExcelEngine.evaluate(formula, baseGrid);

    spillMap = {};
    targetSolved = false;
    targetError = false;

    if (userRes.error) {
      targetError = true;
      activeGridData[targetRC.r][targetRC.c] = '#ERROR!';
      renderGrid(lesson);
      setFormulaFeedback('error', 'Syntax Error:', escapeHtml(userRes.error));
      return;
    }

    // Populate target cell & any spilled dynamic array values
    if (userRes.isArray) {
      userRes.arrayRows.forEach((rowArr, dr) => {
        rowArr.forEach((cellVal, dc) => {
          const rr = targetRC.r + dr;
          const cc = targetRC.c + dc;
          if (rr < GRID_ROWS && cc < COLS.length) {
            if (dr === 0 && dc === 0) activeGridData[rr][cc] = cellVal;
            else spillMap[`${rr}-${cc}`] = cellVal;
          }
        });
      });
    } else {
      activeGridData[targetRC.r][targetRC.c] = userRes.value;
    }

    const expectedRes = window.ExcelEngine.evaluate(lesson.solution, baseGrid);
    const matchesOutput = compareResults(userRes, expectedRes);

    // Check required function/token inclusion so learners actually use the target concept
    const upperFormula = formula.toUpperCase();
    const missingToken = (lesson.mustInclude || []).find(tok => !upperFormula.includes(tok.toUpperCase()));

    if (matchesOutput && !missingToken) {
      targetSolved = true;
      renderGrid(lesson);
      const isNew = awardLesson(lesson);
      setFormulaFeedback(
        'success',
        'Spot on!',
        `Cell <strong>${lesson.targetCell}</strong> evaluated to <code class="font-mono-code font-bold bg-emerald-100 px-1.5 py-0.5 rounded">${escapeHtml(userRes.display)}</code>. ${isNew ? `You earned <strong>+${lesson.xp} XP</strong>!` : 'Great practice!'}`
      );
    } else if (matchesOutput && missingToken) {
      targetError = false;
      renderGrid(lesson);
      setFormulaFeedback(
        'warn',
        'Right answer, different approach:',
        `Your output matches (<code class="font-mono-code font-bold">${escapeHtml(userRes.display)}</code>), but this lesson specifically practices using <code class="font-mono-code font-bold bg-amber-100 px-1.5 py-0.5 rounded">${escapeHtml(missingToken)}</code>.`
      );
    } else {
      targetError = true;
      renderGrid(lesson);
      const tip = userRes.isExcelError
        ? `Excel returned <strong>${escapeHtml(userRes.display)}</strong>. Double-check your range references and arguments.`
        : `Got <code class="font-mono-code font-bold">${escapeHtml(userRes.display)}</code>, expected <code class="font-mono-code font-bold">${escapeHtml(expectedRes.display)}</code>. Click <strong>Hint</strong> if you need a nudge!`;
      setFormulaFeedback('error', 'Not quite yet.', tip);
    }
  }

  // ---------- MODE B: Shortcut Dojo Live Excel Preview ----------
  const MINI_PREVIEW_DATA = [
    ['Product', 'Region', 'Revenue', 'Margin'],
    ['Laptop Pro', 'North', 18400, 0.24],
    ['Desk Monitor', 'South', 7200, 0.185],
    ['Mech Keyboard', 'East', 3150, 0.31],
    ['USB-C Dock', 'West', 4800, 0.22]
  ];

  function renderShortcutPreview(lesson, applied) {
    const id = lesson.id;
    let ribbonHtml = '';
    let activeBox = 'B2';
    let fxText = '';
    let colHeaders = ['A', 'B', 'C', 'D'];
    let colWidths = ['', '', '', ''];
    let selectedCols = [];
    let selectedRows = [];
    let activeCell = 'B2';
    let selectedRange = []; // ['r-c']
    let refHighlight = [];
    let filterArrows = false;
    let isTable = false;
    let boldHeader = false;
    let showTabs = false;
    let activeTab = 0;
    let popupHtml = '';
    let noteCell = null;
    let updatedCells = [];
    let rows = MINI_PREVIEW_DATA.map(r => r.slice());
    let resultBadgeText = '';

    // Configure before vs after state per shortcut lesson
    switch (id) {
      case 't5-ctrl-arrow':
        activeCell = applied ? 'C5' : 'C2';
        activeBox = activeCell;
        fxText = applied ? '4800' : '18400';
        resultBadgeText = applied ? 'Jumped from C2 → C5 (edge of data!)' : '';
        break;
      case 't5-ctrl-home':
        activeCell = applied ? 'A1' : 'D5';
        activeBox = activeCell;
        fxText = applied ? 'Product' : '0.22';
        resultBadgeText = applied ? 'Snapped straight back to A1!' : '';
        break;
      case 't5-ctrl-end':
        activeCell = applied ? 'D5' : 'A1';
        activeBox = activeCell;
        fxText = applied ? '0.22' : 'Product';
        resultBadgeText = applied ? 'Jumped to last used cell D5!' : '';
        break;
      case 't5-ctrl-pgdn':
        showTabs = true;
        activeTab = applied ? 1 : 0;
        activeCell = 'A1';
        activeBox = 'A1';
        if (applied) {
          rows = [
            ['Quarter', 'Region', 'Q2 Target', 'Growth'],
            ['Q2', 'North', 22500, '22%'],
            ['Q2', 'South', 9400, '30%'],
            ['Q2', 'East', 4200, '33%'],
            ['Q2', 'West', 6100, '27%']
          ];
          resultBadgeText = 'Switched worksheet tab: Q1 Sales → Q2 Sales!';
        }
        break;
      case 't5-ctrl-shift-arrow':
        activeCell = 'C2';
        activeBox = 'C2';
        selectedRange = applied ? ['1-2', '2-2', '3-2', '4-2'] : [];
        resultBadgeText = applied ? 'Highlighted entire column range C2:C5!' : '';
        break;
      case 't5-ctrl-a':
        activeCell = 'B2';
        activeBox = 'B2';
        if (applied) {
          for (let r = 0; r < 5; r++) for (let c = 0; c < 4; c++) selectedRange.push(`${r}-${c}`);
          resultBadgeText = 'Selected entire active data table (A1:D5)!';
        }
        break;
      case 't5-ctrl-space':
        activeCell = 'C3';
        activeBox = 'C3';
        if (applied) {
          selectedCols = [2];
          for (let r = 0; r < 5; r++) selectedRange.push(`${r}-2`);
          resultBadgeText = 'Selected entire Column C!';
        }
        break;
      case 't5-shift-space':
        activeCell = 'B3';
        activeBox = 'B3';
        if (applied) {
          selectedRows = [2];
          for (let c = 0; c < 4; c++) selectedRange.push(`2-${c}`);
          resultBadgeText = 'Selected entire Row 3!';
        }
        break;
      case 't5-f2':
        activeCell = 'D2';
        activeBox = 'D2';
        rows[1][3] = applied ? '=C2*0.24|' : '4416';
        fxText = applied ? '=C2*0.24 (Editing inline...)' : '=C2*0.24';
        if (applied) {
          refHighlight = ['1-2'];
          updatedCells = ['1-3'];
          resultBadgeText = 'Edit mode active! Referenced cell C2 highlighted in blue.';
        }
        break;
      case 't5-ctrl-d':
        rows = [
          ['Item', 'Qty', 'Price', 'Total'],
          ['Keyboard', 4, 80, '=B2*C2 (320)'],
          ['Mouse', 10, 45, applied ? '=B3*C3 (450)' : ''],
          ['Monitor', 3, 240, applied ? '=B4*C4 (720)' : ''],
          ['Cable', 12, 15, applied ? '=B5*C5 (180)' : '']
        ];
        activeCell = 'D2';
        activeBox = 'D2:D5';
        fxText = '=B2*C2';
        selectedRange = ['1-3', '2-3', '3-3', '4-3'];
        if (applied) {
          updatedCells = ['2-3', '3-3', '4-3'];
          resultBadgeText = 'Formula filled down from D2 into D3:D5!';
        }
        break;
      case 't5-ctrl-r':
        rows = [
          ['Metric', 'Jan', 'Feb', 'Mar'],
          ['Bonus %', '10%', applied ? '10%' : '', applied ? '10%' : ''],
          ['Target', 5000, 5200, 5400],
          ['Sales', 4800, 5350, 5900],
          ['Status', 'OK', 'OK', 'OK']
        ];
        activeCell = 'B2';
        activeBox = 'B2:D2';
        selectedRange = ['1-1', '1-2', '1-3'];
        if (applied) {
          updatedCells = ['1-2', '1-3'];
          resultBadgeText = 'Copied value right across B2:D2!';
        }
        break;
      case 't5-ctrl-enter':
        rows = [
          ['Ticket', 'Owner', 'Region', 'Status'],
          ['T-101', 'Maya', 'North', applied ? 'Reviewed' : ''],
          ['T-102', 'Liam', 'South', applied ? 'Reviewed' : ''],
          ['T-103', 'Noah', 'East', applied ? 'Reviewed' : ''],
          ['T-104', 'Emma', 'West', applied ? 'Reviewed' : '']
        ];
        activeBox = 'D2:D5';
        activeCell = 'D2';
        fxText = 'Reviewed';
        selectedRange = ['1-3', '2-3', '3-3', '4-3'];
        if (applied) {
          updatedCells = ['1-3', '2-3', '3-3', '4-3'];
          resultBadgeText = 'Populated all 4 selected cells simultaneously!';
        }
        break;
      case 't5-f4':
        activeCell = 'C2';
        activeBox = 'C2';
        fxText = applied ? '=B2*$D$1  (LOCKED!)' : '=B2*D1';
        rows = [
          ['Item', 'Sales', 'Tax', '0.10'],
          ['Laptop', 1000, applied ? '100' : '100', ''],
          ['Phone', 800, applied ? '80' : '80', ''],
          ['Tablet', 500, applied ? '50' : '50', ''],
          ['Watch', 300, applied ? '30' : '30', '']
        ];
        if (applied) {
          refHighlight = ['0-3'];
          updatedCells = ['1-2'];
          resultBadgeText = 'Locked reference: D1 → $D$1!';
        }
        break;
      case 't6-ctrl-b':
        boldHeader = applied;
        selectedRange = ['0-0', '0-1', '0-2', '0-3'];
        activeCell = 'A1';
        activeBox = 'A1:D1';
        if (applied) {
          updatedCells = ['0-0', '0-1', '0-2', '0-3'];
          resultBadgeText = 'Header row toggled to Bold!';
        }
        break;
      case 't6-currency':
        activeCell = 'C2';
        activeBox = 'C2:C5';
        selectedRange = ['1-2', '2-2', '3-2', '4-2'];
        if (applied) {
          rows[1][2] = '$18,400.00';
          rows[2][2] = '$7,200.00';
          rows[3][2] = '$3,150.00';
          rows[4][2] = '$4,800.00';
          updatedCells = ['1-2', '2-2', '3-2', '4-2'];
          resultBadgeText = 'Formatted Revenue column as Currency ($)!';
        }
        break;
      case 't6-percent':
        activeCell = 'D2';
        activeBox = 'D2:D5';
        selectedRange = ['1-3', '2-3', '3-3', '4-3'];
        if (applied) {
          rows[1][3] = '24%';
          rows[2][3] = '19%';
          rows[3][3] = '31%';
          rows[4][3] = '22%';
          updatedCells = ['1-3', '2-3', '3-3', '4-3'];
          resultBadgeText = 'Formatted Margin column as Percentage (%)!';
        }
        break;
      case 't6-date':
        rows = [
          ['Invoice', 'Serial / Date', 'Amount', 'Status'],
          ['#401', applied ? '2026-01-01' : 46023, 1200, 'Paid'],
          ['#402', applied ? '2026-02-01' : 46054, 1850, 'Paid'],
          ['#403', applied ? '2026-03-01' : 46082, 940, 'Pending'],
          ['#404', applied ? '2026-04-01' : 46113, 2100, 'Paid']
        ];
        activeCell = 'B2';
        activeBox = 'B2:B5';
        selectedRange = ['1-1', '2-1', '3-1', '4-1'];
        if (applied) {
          updatedCells = ['1-1', '2-1', '3-1', '4-1'];
          resultBadgeText = 'Converted Excel serial numbers into readable Dates!';
        }
        break;
      case 't6-ctrl-1':
        activeCell = 'C2';
        activeBox = 'C2';
        if (applied) {
          popupHtml = `
            <div class="mini-popup p-2.5 w-52" style="top: 46px; right: 14px;">
              <div class="font-bold text-navy-900 border-b border-slate-200 pb-1 mb-1.5 flex justify-between">
                <span>Format Cells</span><span class="text-slate-400">×</span>
              </div>
              <div class="grid grid-cols-2 gap-1 text-[10px]">
                <span class="px-1.5 py-0.5 rounded bg-emerald-100 text-excel-700 font-bold">Number</span>
                <span class="px-1.5 py-0.5 rounded bg-slate-100">Alignment</span>
                <span class="px-1.5 py-0.5 rounded bg-slate-100">Font</span>
                <span class="px-1.5 py-0.5 rounded bg-slate-100">Border</span>
              </div>
            </div>`;
          resultBadgeText = 'Opened Format Cells dialog!';
        }
        break;
      case 't6-autosum':
        rows = [
          ['Product', 'Region', 'Revenue', 'Status'],
          ['Laptop Pro', 'North', 18400, 'Active'],
          ['Desk Monitor', 'South', 7200, 'Active'],
          ['Keyboard', 'East', 3150, 'Active'],
          ['TOTAL', '', applied ? 28750 : '', '']
        ];
        activeCell = 'C5';
        activeBox = 'C5';
        fxText = applied ? '=SUM(C2:C4)' : '';
        if (applied) {
          updatedCells = ['4-2'];
          resultBadgeText = 'AutoSum inserted =SUM(C2:C4) → 28750!';
        }
        break;
      case 't6-filter':
        filterArrows = applied;
        activeCell = 'A1';
        activeBox = 'A1';
        if (applied) {
          resultBadgeText = 'AutoFilter dropdown arrows added to headers!';
        }
        break;
      case 't6-table':
        isTable = applied;
        filterArrows = applied;
        activeCell = 'A1';
        activeBox = 'A1';
        if (applied) {
          resultBadgeText = 'Converted plain range into a structured Excel Table!';
        }
        break;
      case 't6-hyperlink':
        rows = [
          ['Resource', 'Link', 'Owner', 'Type'],
          ['Docs', applied ? 'https://excelcamp.io' : 'excelcamp.io', 'Maya', 'Web'],
          ['Q1 Deck', 'deck-q1.pdf', 'Liam', 'File'],
          ['Support', 'help@excel.io', 'Noah', 'Email'],
          ['KPIs', 'Sheet2!A1', 'Emma', 'Sheet']
        ];
        activeCell = 'B2';
        activeBox = 'B2';
        if (applied) {
          updatedCells = ['1-1'];
          resultBadgeText = 'Turned cell B2 into a clickable Hyperlink!';
        }
        break;
      case 't6-autofit':
        colWidths = applied ? ['34%', '18%', '24%', '24%'] : ['14%', '18%', '14%', '24%'];
        rows = [
          ['Product Name', 'Region', 'Revenue', 'Margin'],
          [applied ? 'Standing Desk Pro' : 'Stand…', 'North', applied ? '$18,400' : '###', '24%'],
          [applied ? 'Ergonomic Chair' : 'Ergon…', 'South', applied ? '$7,200' : '###', '19%'],
          [applied ? 'Monitor Arm Dual' : 'Monit…', 'East', applied ? '$3,150' : '###', '31%'],
          [applied ? 'USB-C Dock Hub' : 'USB-C…', 'West', applied ? '$4,800' : '###', '22%']
        ];
        activeCell = 'A1';
        activeBox = 'A:C';
        if (applied) {
          updatedCells = ['1-0', '2-0', '3-0', '4-0', '1-2', '2-2', '3-2', '4-2'];
          resultBadgeText = 'Columns auto-fitted! No more truncated text or ###.';
        }
        break;
      case 't6-today': {
        const todayIso = new Date().toISOString().slice(0, 10);
        rows = [
          ['Task', 'Logged Date', 'Owner', 'Status'],
          ['Audit Q4', applied ? todayIso : '', 'Maya', 'Done'],
          ['Forecast', '2026-12-20', 'Liam', 'Done'],
          ['Budget', '2026-12-18', 'Noah', 'Review'],
          ['Payroll', '2026-12-15', 'Emma', 'Done']
        ];
        activeCell = 'B2';
        activeBox = 'B2';
        fxText = applied ? todayIso : '';
        if (applied) {
          updatedCells = ['1-1'];
          resultBadgeText = `Stamped static today's date (${todayIso})!`;
        }
        break;
      }
      case 't6-flash-fill':
        rows = [
          ['Full Name', 'First Name', 'Dept', 'City'],
          ['Sophia Martinez', 'Sophia', 'Product', 'NYC'],
          ['Lucas Grant', applied ? 'Lucas' : '', 'Finance', 'LA'],
          ['Mia Wong', applied ? 'Mia' : '', 'Design', 'Austin'],
          ['Noah Cruz', applied ? 'Noah' : '', 'Sales', 'Miami']
        ];
        activeCell = 'B3';
        activeBox = 'B3';
        if (applied) {
          updatedCells = ['2-1', '3-1', '4-1'];
          resultBadgeText = 'Flash Fill detected the pattern and filled B3:B5!';
        }
        break;
      case 't6-ribbon':
        ribbonHtml = `
          <div class="mini-excel-ribbon ${applied ? 'ribbon-collapsed' : ''}">
            <span class="font-bold text-excel-600">Home</span>
            <span>Insert</span>
            <span>Formulas</span>
            <span>Data</span>
            <span>Review</span>
            <span class="ml-auto text-[9.5px] text-slate-400">Ribbon Bar</span>
          </div>`;
        activeCell = 'A1';
        activeBox = 'A1';
        if (applied) {
          resultBadgeText = 'Ribbon collapsed for extra spreadsheet space!';
        }
        break;
      case 't6-note':
        activeCell = 'B2';
        activeBox = 'B2';
        if (applied) {
          noteCell = '1-1';
          popupHtml = `
            <div class="mini-popup p-2 w-44 bg-amber-50 border-amber-300 text-amber-950" style="top: 40px; left: 42%;">
              <div class="font-bold text-[10px] text-amber-700 mb-0.5">Note • Maya</div>
              <div class="text-[10.5px]">Confirm Q4 region code before export.</div>
            </div>`;
          resultBadgeText = 'Inserted sticky-note annotation on cell B2!';
        }
        break;
      case 't6-alt-down':
        filterArrows = true;
        activeCell = 'B1';
        activeBox = 'B1';
        if (applied) {
          popupHtml = `
            <div class="mini-popup p-2 w-36" style="top: 68px; left: 26%;">
              <div class="text-[9.5px] font-bold uppercase text-slate-400 mb-1">Filter: Region</div>
              <div class="flex flex-col gap-0.5 text-[10.5px]">
                <label class="flex items-center gap-1.5"><input type="checkbox" checked readonly /> North</label>
                <label class="flex items-center gap-1.5"><input type="checkbox" checked readonly /> South</label>
                <label class="flex items-center gap-1.5"><input type="checkbox" checked readonly /> East</label>
                <label class="flex items-center gap-1.5"><input type="checkbox" checked readonly /> West</label>
              </div>
            </div>`;
          resultBadgeText = 'Opened Filter dropdown menu on Region!';
        }
        break;
    }

    // Build table HTML
    let tableHtml = `<table class="mini-excel-grid"><thead><tr><th class="corner"></th>`;
    colHeaders.forEach((h, ci) => {
      const styleW = colWidths[ci] ? `style="width:${colWidths[ci]}"` : '';
      const selCls = selectedCols.includes(ci) ? 'mini-col-selected' : '';
      tableHtml += `<th ${styleW} class="${selCls}">${h}</th>`;
    });
    tableHtml += `</tr></thead><tbody>`;

    rows.forEach((rArr, ri) => {
      const stripeCls = isTable && ri > 0 && ri % 2 === 1 ? 'mini-table-stripe' : '';
      tableHtml += `<tr class="${stripeCls}">`;
      const rHdrCls = selectedRows.includes(ri) ? 'mini-row-selected' : '';
      tableHtml += `<td class="row-hdr ${rHdrCls}">${ri + 1}</td>`;

      rArr.forEach((val, ci) => {
        const coord = `${colHeaders[ci]}${ri + 1}`;
        const key = `${ri}-${ci}`;
        const classes = [];
        if (ri === 0) {
          if (isTable) classes.push('mini-table-hdr');
          else if (boldHeader) classes.push('mini-hdr-bold');
          else classes.push('mini-hdr-plain');
        }
        if (selectedRange.includes(key)) classes.push('mini-selected-range');
        if (refHighlight.includes(key)) classes.push('mini-ref-highlight');
        if (updatedCells.includes(key)) classes.push('mini-cell-updated');
        if (coord === activeCell) classes.push('mini-active');
        if (id === 't6-hyperlink' && applied && ri === 1 && ci === 1) classes.push('mini-link');
        if (typeof val === 'number' || /^\$[\d,.]+$/.test(String(val)) || /^\d+%$/.test(String(val))) classes.push('mini-num');

        const arrowHtml = filterArrows && ri === 0 ? '<span class="mini-filter-arrow">▾</span>' : '';
        const noteHtml = noteCell === key ? '<span class="mini-note-corner"></span>' : '';
        tableHtml += `<td class="${classes.join(' ')}">${escapeHtml(String(val))}${arrowHtml}${noteHtml}</td>`;
      });
      tableHtml += `</tr>`;
    });
    tableHtml += `</tbody></table>`;

    const tabsHtml = showTabs ? `
      <div class="mini-excel-tabs">
        <span class="mini-tab ${activeTab === 0 ? 'mini-tab-active' : ''}">Q1 Sales</span>
        <span class="mini-tab ${activeTab === 1 ? 'mini-tab-active' : ''}">Q2 Sales</span>
        <span class="mini-tab">Summary</span>
      </div>` : '';

    el.dojoSheetPreview.innerHTML = `
      ${ribbonHtml}
      <div class="mini-excel-bar">
        <span class="px-1.5 py-0.5 rounded bg-white border border-slate-300 font-bold text-navy-900 min-w-[44px] text-center">${escapeHtml(activeBox)}</span>
        <span class="text-excel-600 font-bold italic">fx</span>
        <span class="text-slate-600 truncate flex-1">${escapeHtml(fxText || (resultBadgeText || 'Watch this sheet react when you press the shortcut'))}</span>
      </div>
      <div class="relative">
        ${tableHtml}
        ${popupHtml}
      </div>
      ${tabsHtml}
    `;

    // Update badge & reset button
    if (applied) {
      el.dojoPreviewState.textContent = 'After Shortcut ✓';
      el.dojoPreviewState.className = 'text-[10px] font-bold uppercase tracking-wider px-2 py-0.5 rounded-full bg-emerald-100 text-excel-700 border border-emerald-300';
      el.dojoReplayBtn.classList.remove('hidden');
    } else {
      el.dojoPreviewState.textContent = 'Before Shortcut';
      el.dojoPreviewState.className = 'text-[10px] font-bold uppercase tracking-wider px-2 py-0.5 rounded-full bg-amber-100 text-amber-800 border border-amber-200';
      el.dojoReplayBtn.classList.add('hidden');
    }
  }

  // ---------- MODE B: Shortcut Dojo ----------
  function setupShortcutDojo(lesson) {
    sequenceProgress = [];
    livePressed.clear();

    renderShortcutPreview(lesson, false);

    el.dojoPromptType.textContent = lesson.sequence
      ? 'Press Keys in Sequence (One After Another)'
      : 'Hold & Press This Combination';

    el.dojoTargetKeys.innerHTML = '';
    lesson.displayKeys.forEach((label, idx) => {
      if (idx > 0) {
        const sep = document.createElement('span');
        sep.className = 'text-slate-400 font-bold text-lg select-none';
        sep.textContent = lesson.sequence ? '→' : '+';
        el.dojoTargetKeys.appendChild(sep);
      }
      const cap = document.createElement('span');
      cap.className = 'keycap';
      cap.setAttribute('data-idx', String(idx));
      cap.textContent = label;
      el.dojoTargetKeys.appendChild(cap);
    });

    el.dojoLiveKeys.innerHTML = '<span class="text-xs text-slate-400 italic">Click here or press any key...</span>';
    el.dojoFallbackLabel.textContent = `Trigger "${lesson.displayKeys.join(lesson.sequence ? ' → ' : ' + ')}" (Safe Fallback)`;
    el.dojoRestrictedNote.classList.toggle('hidden', !lesson.restricted);
    el.dojoStatusLabel.textContent = 'Listening for keyboard input';

    setShortcutFeedback('neutral', 'Dojo Ready.', 'Physically press the keys shown above to see the live Excel output change.');
    el.dojoZone.focus();
  }

  function setShortcutFeedback(type, title, bodyHtml) {
    const styles = {
      neutral: 'border-slate-200 bg-white text-slate-600',
      success: 'border-emerald-300 bg-emerald-50 text-emerald-900 animate-pop',
      warn: 'border-amber-300 bg-amber-50 text-amber-900'
    };
    const icons = { neutral: '⌨️', success: '🎉', warn: '👉' };
    el.shortcutFeedback.className = `rounded-xl border p-2.5 text-[12.5px] flex items-start gap-2.5 ${styles[type] || styles.neutral}`;
    el.shortcutFeedback.innerHTML = `<span class="text-base leading-none mt-0.5">${icons[type] || '⌨️'}</span><div><strong class="font-bold">${escapeHtml(title)}</strong> ${bodyHtml}</div>`;
  }

  function completeShortcutLesson(lesson, usedFallback) {
    renderShortcutPreview(lesson, true);
    el.dojoTargetKeys.querySelectorAll('.keycap').forEach(cap => cap.classList.add('keycap-matched'));
    el.dojoStatusLabel.textContent = 'Shortcut Mastered!';
    const isNew = awardLesson(lesson);
    const viaText = usedFallback ? ' via safe fallback' : '';
    setShortcutFeedback(
      'success',
      'Nailed it!',
      `You executed <kbd class="inline-kbd">${escapeHtml(lesson.displayKeys.join(lesson.sequence ? ' → ' : ' + '))}</kbd>${viaText} — watch the live Excel preview above! ${isNew ? `<strong>+${lesson.xp} XP</strong> earned!` : ''}`
    );
  }

  function normalizeEventKey(e) {
    if (e.key === 'Control') return 'Ctrl';
    if (e.key === 'Shift') return 'Shift';
    if (e.key === 'Alt') return 'Alt';
    if (e.key === 'Meta') return 'Meta';
    if (e.key === ' ') return ' ';
    // Normalize shifted number keys for Excel formatting shortcuts
    if (e.code === 'Digit4' && e.shiftKey) return '$';
    if (e.code === 'Digit5' && e.shiftKey) return '%';
    if (e.code === 'Digit3' && e.shiftKey) return '#';
    if (e.key.length === 1) return e.key.toLowerCase();
    return e.key;
  }

  function prettyKeyLabel(k) {
    if (k === ' ') return 'Space';
    if (k === 'ArrowDown') return '↓';
    if (k === 'ArrowUp') return '↑';
    if (k === 'ArrowLeft') return '←';
    if (k === 'ArrowRight') return '→';
    if (k === 'PageDown') return 'PgDn';
    if (k === 'PageUp') return 'PgUp';
    return k.length === 1 ? k.toUpperCase() : k;
  }

  function renderLiveKeycaps(keys) {
    if (!keys.length) {
      el.dojoLiveKeys.innerHTML = '<span class="text-xs text-slate-400 italic">Waiting for next keypress...</span>';
      return;
    }
    el.dojoLiveKeys.innerHTML = keys.map(k => `<span class="keycap keycap-sm keycap-pressed">${escapeHtml(prettyKeyLabel(k))}</span>`).join('<span class="text-slate-400 font-bold text-xs">+</span>');
  }

  function handleKeyEventForTarget(e, targetLesson, onSuccess) {
    const k = normalizeEventKey(e);
    const activeSet = [];
    if (e.ctrlKey) activeSet.push('Ctrl');
    if (e.shiftKey) activeSet.push('Shift');
    if (e.altKey) activeSet.push('Alt');
    if (!['Ctrl', 'Shift', 'Alt', 'Meta'].includes(k)) activeSet.push(k);

    // Handle sequential KeyTip (e.g., Alt -> H -> O -> I)
    if (targetLesson.sequence) {
      const expectedNext = targetLesson.sequence[sequenceProgress.length];
      if (k.toLowerCase() === expectedNext.toLowerCase()) {
        e.preventDefault();
        sequenceProgress.push(k);
        return { matched: sequenceProgress.length === targetLesson.sequence.length, activeSet, seqLen: sequenceProgress.length };
      }
      if (k !== 'Ctrl' && k !== 'Shift' && k !== 'Meta') {
        sequenceProgress = [];
      }
      return { matched: false, activeSet, seqLen: sequenceProgress.length };
    }

    // Handle simultaneous combo
    const required = targetLesson.keys.map(x => x.toLowerCase());
    const currentLower = activeSet.map(x => x.toLowerCase());

    // Prevent browser defaults for common Excel keys
    if (e.ctrlKey || e.altKey || ['F1', 'F2', 'F4', 'ArrowDown', 'ArrowUp', 'Home', 'End', 'PageDown', 'PageUp'].includes(k)) {
      if (required.includes(k.toLowerCase()) || (e.ctrlKey && e.shiftKey)) {
        e.preventDefault();
      }
    }

    const exactMatch = required.length === currentLower.length && required.every(req => currentLower.includes(req));
    return { matched: exactMatch, activeSet, required };
  }

  window.addEventListener('keydown', (e) => {
    // Do not intercept typing inside text inputs unless inside Speed Drill shortcut step
    const tag = (e.target && e.target.tagName) || '';
    if (tag === 'INPUT' || tag === 'TEXTAREA') return;

    // Speed Drill Shortcut capture
    if (drillActive && !el.drillModal.classList.contains('hidden')) {
      const q = drillQuestions[drillIndex];
      if (q && q.type === 'shortcut') {
        const res = handleKeyEventForTarget(e, q.item);
        const liveEl = document.getElementById('drill-live-keys');
        if (liveEl) {
          liveEl.innerHTML = res.activeSet.map(k => `<span class="keycap keycap-sm keycap-pressed">${escapeHtml(prettyKeyLabel(k))}</span>`).join('<span class="text-slate-400 text-xs font-bold">+</span>');
        }
        if (res.matched) {
          e.preventDefault();
          drillHandleCorrect();
        }
      }
      return;
    }

    // Normal Shortcut Dojo mode
    const track = getCurrentTrack();
    if (track.mode !== 'shortcut' || !el.cheatModal.classList.contains('hidden')) return;

    const lesson = getCurrentLesson();
    const res = handleKeyEventForTarget(e, lesson);
    renderLiveKeycaps(res.activeSet);

    // Light up matching target keycaps
    const caps = el.dojoTargetKeys.querySelectorAll('.keycap');
    if (lesson.sequence) {
      caps.forEach((cap, idx) => {
        cap.classList.toggle('keycap-pressed', idx < res.seqLen);
      });
      if (res.seqLen > 0 && !res.matched) {
        setShortcutFeedback('warn', 'Keep going!', `Step ${res.seqLen}/${lesson.sequence.length} matched. Next key: <kbd class="inline-kbd">${escapeHtml(lesson.displayKeys[res.seqLen])}</kbd>`);
      }
    } else {
      const activeLower = res.activeSet.map(x => x.toLowerCase());
      caps.forEach((cap, idx) => {
        const reqKey = lesson.keys[idx].toLowerCase();
        cap.classList.toggle('keycap-pressed', activeLower.includes(reqKey));
      });
    }

    if (res.matched) {
      e.preventDefault();
      completeShortcutLesson(lesson, false);
    }
  });

  window.addEventListener('keyup', () => {
    const track = getCurrentTrack();
    if (track.mode !== 'shortcut') return;
    const lesson = getCurrentLesson();
    if (!lesson.sequence) {
      el.dojoTargetKeys.querySelectorAll('.keycap').forEach(cap => cap.classList.remove('keycap-pressed'));
    }
  });

  // ---------- Master Cheat Sheet Modal ----------
  function renderCheatSheetFilters() {
    const levels = ['All', 'Basic', 'Intermediate', 'Advanced', 'Master'];
    el.cheatLevelFilters.innerHTML = levels.map(lv => `
      <button type="button" data-level="${lv}" class="px-2.5 py-1 rounded-lg text-[11px] font-bold border transition cursor-pointer ${
        cheatLevel === lv
          ? 'bg-navy-900 text-white border-navy-900'
          : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-100'
      }">${lv}</button>
    `).join('');

    el.cheatLevelFilters.querySelectorAll('button').forEach(btn => {
      btn.addEventListener('click', () => {
        cheatLevel = btn.getAttribute('data-level');
        renderCheatSheetFilters();
        renderCheatSheetCards();
      });
    });

    const cats = ['All', ...Array.from(new Set(CHEAT_SHEET.map(i => i.category)))];
    el.cheatCatFilters.innerHTML = cats.map(c => `
      <button type="button" data-cat="${escapeHtml(c)}" class="px-2.5 py-1 rounded-full text-[11px] font-semibold border transition cursor-pointer ${
        cheatCat === c
          ? 'bg-excel-500 text-white border-excel-500'
          : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-100'
      }">${escapeHtml(c)}</button>
    `).join('');

    el.cheatCatFilters.querySelectorAll('button').forEach(btn => {
      btn.addEventListener('click', () => {
        cheatCat = btn.getAttribute('data-cat');
        renderCheatSheetFilters();
        renderCheatSheetCards();
      });
    });
  }

  function renderCheatSheetCards() {
    const q = el.cheatSearch.value.trim().toLowerCase();
    const filtered = CHEAT_SHEET.filter(item => {
      if (cheatLevel !== 'All' && item.level !== cheatLevel) return false;
      if (cheatCat !== 'All' && item.category !== cheatCat) return false;
      if (q) {
        const hay = `${item.name} ${item.syntax} ${item.desc} ${item.category} ${item.type}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    if (!filtered.length) {
      el.cheatGrid.innerHTML = '<div class="col-span-full text-center py-10 text-slate-400 text-sm">No matching formulas or shortcuts found. Try another keyword.</div>';
      return;
    }

    el.cheatGrid.innerHTML = filtered.map(item => `
      <div class="bg-white rounded-xl border border-slate-200 p-3.5 shadow-sm hover:border-excel-500/60 hover:shadow-md transition flex flex-col gap-2">
        <div class="flex items-start justify-between gap-2">
          <span class="font-bold text-navy-900 text-sm leading-tight">${escapeHtml(item.name)}</span>
          <span class="text-[9.5px] font-bold uppercase tracking-wider px-2 py-0.5 rounded-full shrink-0 ${badgeClass(item.level)}">${item.level}</span>
        </div>
        <code class="font-mono-code text-[11.5px] font-semibold bg-navy-900 text-emerald-300 px-2.5 py-1.5 rounded-lg block overflow-x-auto">${escapeHtml(item.syntax)}</code>
        <p class="text-[12px] text-slate-600 leading-snug flex-1">${escapeHtml(item.desc)}</p>
        <div class="flex items-center justify-between pt-1 border-t border-slate-100">
          <span class="text-[10.5px] font-semibold text-slate-400">${escapeHtml(item.category)}</span>
          <span class="text-[10px] font-bold uppercase tracking-wider ${item.type === 'Shortcut' ? 'text-blue-600' : 'text-excel-600'}">${item.type}</span>
        </div>
      </div>
    `).join('');
  }

  // ---------- Speed Drill (Exam Mode) ----------
  function startSpeedDrill() {
    const formulaPool = TRACKS.filter(t => t.mode === 'formula').flatMap(t => t.lessons);
    const shortcutPool = TRACKS.filter(t => t.mode === 'shortcut').flatMap(t => t.lessons);

    const pickRandom = (arr, count) => {
      const copy = arr.slice();
      for (let i = copy.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [copy[i], copy[j]] = [copy[j], copy[i]];
      }
      return copy.slice(0, count);
    };

    const chosenFormulas = pickRandom(formulaPool, 3).map(item => ({ type: 'formula', item }));
    const chosenShortcuts = pickRandom(shortcutPool, 2).map(item => ({ type: 'shortcut', item }));
    drillQuestions = [
      chosenFormulas[0],
      chosenShortcuts[0],
      chosenFormulas[1],
      chosenShortcuts[1],
      chosenFormulas[2]
    ];
    drillIndex = 0;
    drillScore = 0;
    drillSeconds = 0;
    drillActive = true;
    sequenceProgress = [];

    clearInterval(drillTimer);
    drillTimer = setInterval(() => {
      drillSeconds++;
      const t = document.getElementById('drill-timer');
      if (t) t.textContent = `${drillSeconds}s`;
    }, 1000);

    renderDrillQuestion();
    el.drillModal.classList.remove('hidden');
  }

  function renderDrillQuestion() {
    if (drillIndex >= drillQuestions.length) {
      clearInterval(drillTimer);
      drillActive = false;
      const bonusXp = drillScore * 20;
      state.xp += bonusXp;
      saveState();
      renderHeaderStats();
      el.drillBody.innerHTML = `
        <div class="text-center py-6 flex flex-col items-center gap-4">
          <div class="w-16 h-16 rounded-2xl bg-emerald-100 text-excel-600 flex items-center justify-center text-3xl">🏆</div>
          <div>
            <h3 class="text-2xl font-extrabold text-navy-900">Drill Complete!</h3>
            <p class="text-sm text-slate-600 mt-1">You scored <strong>${drillScore} / ${drillQuestions.length}</strong> in <strong>${drillSeconds}s</strong></p>
          </div>
          <div class="px-4 py-2 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 font-mono-code font-bold text-sm">
            +${bonusXp} Bonus XP Awarded!
          </div>
          <button id="drill-restart-btn" type="button" class="px-5 py-2.5 rounded-xl bg-excel-500 hover:bg-excel-400 text-white text-sm font-bold cursor-pointer transition">Run Another Drill</button>
        </div>
      `;
      document.getElementById('drill-restart-btn').addEventListener('click', startSpeedDrill);
      return;
    }

    const q = drillQuestions[drillIndex];
    const item = q.item;
    sequenceProgress = [];

    const header = `
      <div class="flex items-center justify-between text-xs font-semibold text-slate-500">
        <span>Question ${drillIndex + 1} of ${drillQuestions.length}</span>
        <div class="flex items-center gap-3">
          <span class="px-2 py-0.5 rounded-full text-[10.5px] font-bold uppercase ${badgeClass(item.level)}">${item.level}</span>
          <span class="font-mono-code text-navy-900">⏱ <span id="drill-timer">${drillSeconds}s</span></span>
        </div>
      </div>
      <div class="h-1.5 bg-slate-200 rounded-full overflow-hidden">
        <div class="h-full bg-excel-500 transition-all" style="width:${(drillIndex / drillQuestions.length) * 100}%"></div>
      </div>
    `;

    if (q.type === 'formula') {
      el.drillBody.innerHTML = `
        ${header}
        <div class="rounded-xl bg-slate-50 border border-slate-200 p-4">
          <span class="text-[10.5px] font-bold uppercase tracking-wider text-excel-600">Formula Challenge</span>
          <h3 class="text-base font-bold text-navy-900 mt-1">${escapeHtml(item.title)}</h3>
          <p class="text-[13px] text-slate-700 mt-1.5">${escapeHtml(item.task)}</p>
          <p class="text-[11.5px] text-slate-500 mt-2">Expected pattern: <code class="font-mono-code bg-slate-200 px-1 rounded">${escapeHtml(item.syntax)}</code></p>
        </div>
        <div class="flex gap-2">
          <input id="drill-formula-input" type="text" placeholder="Type formula starting with =" class="flex-1 h-10 px-3 rounded-xl border border-slate-300 focus:border-excel-500 outline-none font-mono-code text-sm" />
          <button id="drill-submit-btn" type="button" class="px-4 h-10 rounded-xl bg-excel-500 hover:bg-excel-400 text-white text-xs font-bold cursor-pointer">Check</button>
        </div>
        <div id="drill-feedback" class="text-xs min-h-[20px]"></div>
        <div class="flex justify-end">
          <button id="drill-skip-btn" type="button" class="text-xs font-semibold text-slate-400 hover:text-navy-900 cursor-pointer">Skip →</button>
        </div>
      `;
      const input = document.getElementById('drill-formula-input');
      input.focus();
      const check = () => {
        const val = input.value.trim();
        const baseGrid = cloneGrid(item.grid);
        const uRes = window.ExcelEngine.evaluate(val, baseGrid);
        const eRes = window.ExcelEngine.evaluate(item.solution, baseGrid);
        const fb = document.getElementById('drill-feedback');
        if (!uRes.error && compareResults(uRes, eRes)) {
          drillHandleCorrect();
        } else {
          fb.innerHTML = `<span class="text-rose-600 font-semibold">Not quite!</span> Hint: <code class="font-mono-code">${escapeHtml(item.hint)}</code>`;
        }
      };
      document.getElementById('drill-submit-btn').addEventListener('click', check);
      input.addEventListener('keydown', (ev) => { if (ev.key === 'Enter') check(); });
      document.getElementById('drill-skip-btn').addEventListener('click', () => { drillIndex++; renderDrillQuestion(); });
    } else {
      el.drillBody.innerHTML = `
        ${header}
        <div class="rounded-xl bg-slate-50 border border-slate-200 p-4 text-center flex flex-col items-center gap-3">
          <span class="text-[10.5px] font-bold uppercase tracking-wider text-blue-600">Shortcut Challenge</span>
          <h3 class="text-base font-bold text-navy-900">${escapeHtml(item.title)}</h3>
          <p class="text-[13px] text-slate-700">${escapeHtml(item.task)}</p>
          <div class="flex items-center justify-center gap-2 py-2 flex-wrap">
            ${item.displayKeys.map((k, i) => `${i > 0 ? `<span class="text-slate-400 font-bold">${item.sequence ? '→' : '+'}</span>` : ''}<span class="keycap">${escapeHtml(k)}</span>`).join('')}
          </div>
          <div id="drill-live-keys" class="flex items-center justify-center gap-1.5 min-h-[30px] text-xs text-slate-400 italic">Press the keys on your keyboard...</div>
          <button id="drill-fallback-btn" type="button" class="px-4 py-2 rounded-xl bg-navy-900 hover:bg-navy-700 text-white text-xs font-semibold cursor-pointer">Simulate Shortcut (Safe Fallback)</button>
        </div>
        <div class="flex justify-end">
          <button id="drill-skip-btn" type="button" class="text-xs font-semibold text-slate-400 hover:text-navy-900 cursor-pointer">Skip →</button>
        </div>
      `;
      document.getElementById('drill-fallback-btn').addEventListener('click', drillHandleCorrect);
      document.getElementById('drill-skip-btn').addEventListener('click', () => { drillIndex++; renderDrillQuestion(); });
    }
  }

  function drillHandleCorrect() {
    drillScore++;
    drillIndex++;
    renderDrillQuestion();
  }

  // ---------- Event Bindings ----------
  el.runFormulaBtn.addEventListener('click', handleRunFormula);
  el.formulaInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      handleRunFormula();
    }
  });

  el.toggleHintBtn.addEventListener('click', () => {
    el.hintPanel.classList.toggle('hidden');
  });

  el.toggleSolutionBtn.addEventListener('click', () => {
    el.solutionPanel.classList.toggle('hidden');
  });

  el.applySolutionBtn.addEventListener('click', () => {
    const lesson = getCurrentLesson();
    if (lesson.solution) {
      el.formulaInput.value = lesson.solution;
      el.formulaInput.focus();
    }
  });

  el.dojoFallbackBtn.addEventListener('click', () => {
    const lesson = getCurrentLesson();
    completeShortcutLesson(lesson, true);
  });

  el.dojoReplayBtn.addEventListener('click', () => {
    const lesson = getCurrentLesson();
    setupShortcutDojo(lesson);
  });

  el.prevLessonBtn.addEventListener('click', () => {
    if (state.lessonIdx > 0) {
      state.lessonIdx--;
    } else if (state.trackIdx > 0) {
      state.trackIdx--;
      state.lessonIdx = TRACKS[state.trackIdx].lessons.length - 1;
    }
    saveState();
    renderAll();
  });

  el.nextLessonBtn.addEventListener('click', () => {
    const track = getCurrentTrack();
    if (state.lessonIdx < track.lessons.length - 1) {
      state.lessonIdx++;
    } else if (state.trackIdx < TRACKS.length - 1) {
      state.trackIdx++;
      state.lessonIdx = 0;
    }
    saveState();
    renderAll();
  });

  el.resetProgressBtn.addEventListener('click', () => {
    if (confirm('Reset all your saved ExcelCamp XP, streak, and completed lessons?')) {
      state = { xp: 0, streak: 0, completed: {}, trackIdx: 0, lessonIdx: 0 };
      saveState();
      renderAll();
    }
  });

  // Cheat Sheet modal controls
  el.openCheatBtn.addEventListener('click', () => {
    renderCheatSheetFilters();
    renderCheatSheetCards();
    el.cheatModal.classList.remove('hidden');
    el.cheatSearch.focus();
  });
  el.closeCheatBtn.addEventListener('click', () => el.cheatModal.classList.add('hidden'));
  el.cheatModal.addEventListener('click', (e) => {
    if (e.target === el.cheatModal) el.cheatModal.classList.add('hidden');
  });
  el.cheatSearch.addEventListener('input', renderCheatSheetCards);

  // Speed Drill modal controls
  el.openDrillBtn.addEventListener('click', startSpeedDrill);
  el.closeDrillBtn.addEventListener('click', () => {
    drillActive = false;
    clearInterval(drillTimer);
    el.drillModal.classList.add('hidden');
  });
  el.drillModal.addEventListener('click', (e) => {
    if (e.target === el.drillModal) {
      drillActive = false;
      clearInterval(drillTimer);
      el.drillModal.classList.add('hidden');
    }
  });

  // Close modals on Escape
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      el.cheatModal.classList.add('hidden');
      if (!el.drillModal.classList.contains('hidden')) {
        drillActive = false;
        clearInterval(drillTimer);
        el.drillModal.classList.add('hidden');
      }
    }
  });

  // Boot
  renderAll();
})();
