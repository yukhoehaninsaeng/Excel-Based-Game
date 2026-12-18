(() => {
  'use strict';

  // =========================================================================
  // 1. CUSTOMIZABLE EXCEL SPREADSHEET ENGINE (PASTE, FORMAT, PERSISTENCE)
  // =========================================================================
  const STORAGE_KEY = 'excel_arcade_workbook_v1';

  function getDefaultWorkbook() {
    return {
      docTitle: '2026_4분기_매출실적_분석_최종.xlsx',
      userName: '김대리',
      activeSheetIndex: 0,
      sheets: [
        {
          name: '매출요약',
          cols: 16,
          rows: 36,
          colWidths: { 1: 138, 6: 195 },
          cells: {
            'B2': { v: '2026년 사업부별 분기 매출 실적 보고서 (단위: 백만원)', cls: 'cell-title' },
            'B3': { v: '작성부서: 재무기획팀', f: '작성부서: 재무기획팀' },
            'E3': { v: '기준일: 2026-12-17' },
            'G3': { v: '상태: 최종검토' },

            'B5': { v: '사업부', cls: 'cell-hdr' },
            'C5': { v: '1분기', cls: 'cell-hdr' },
            'D5': { v: '2분기', cls: 'cell-hdr' },
            'E5': { v: '3분기', cls: 'cell-hdr' },
            'F5': { v: '4분기(잠정)', cls: 'cell-hdr' },
            'G5': { v: '연간 합계', cls: 'cell-hdr' },
            'H5': { v: '연간 목표', cls: 'cell-hdr' },
            'I5': { v: '달성률', cls: 'cell-hdr' },
            'J5': { v: '전년 대비', cls: 'cell-hdr' },

            'B6': { v: '클라우드사업부' },
            'C6': { v: '1,240', cls: 'cell-num' },
            'D6': { v: '1,385', cls: 'cell-num' },
            'E6': { v: '1,490', cls: 'cell-num' },
            'F6': { v: '1,620', cls: 'cell-num' },
            'G6': { v: '5,735', f: '=SUM(C6:F6)', cls: 'cell-num' },
            'H6': { v: '5,500', cls: 'cell-num' },
            'I6': { v: '104.3%', f: '=G6/H6', cls: 'cell-good' },
            'J6': { v: '+14.2%', cls: 'cell-good' },

            'B7': { v: '엔터프라이즈솔루션' },
            'C7': { v: '980', cls: 'cell-num' },
            'D7': { v: '1,020', cls: 'cell-num' },
            'E7': { v: '1,115', cls: 'cell-num' },
            'F7': { v: '1,245', cls: 'cell-num' },
            'G7': { v: '4,360', f: '=SUM(C7:F7)', cls: 'cell-num' },
            'H7': { v: '4,400', cls: 'cell-num' },
            'I7': { v: '99.1%', f: '=G7/H7', cls: 'cell-warn' },
            'J7': { v: '+6.8%', cls: 'cell-good' },

            'B8': { v: 'AI 데이터 플랫폼' },
            'C8': { v: '640', cls: 'cell-num' },
            'D8': { v: '790', cls: 'cell-num' },
            'E8': { v: '910', cls: 'cell-num' },
            'F8': { v: '1,180', cls: 'cell-num' },
            'G8': { v: '3,520', f: '=SUM(C8:F8)', cls: 'cell-num' },
            'H8': { v: '3,200', cls: 'cell-num' },
            'I8': { v: '110.0%', f: '=G8/H8', cls: 'cell-good' },
            'J8': { v: '+28.5%', cls: 'cell-good' },

            'B9': { v: '글로벌 커머스' },
            'C9': { v: '510', cls: 'cell-num' },
            'D9': { v: '545', cls: 'cell-num' },
            'E9': { v: '590', cls: 'cell-num' },
            'F9': { v: '672', cls: 'cell-num' },
            'G9': { v: '2,317', f: '=SUM(C9:F9)', cls: 'cell-num' },
            'H9': { v: '2,400', cls: 'cell-num' },
            'I9': { v: '96.5%', f: '=G9/H9', cls: 'cell-warn' },
            'J9': { v: '+3.1%', cls: 'cell-good' },

            'B10': { v: '보안/컨설팅' },
            'C10': { v: '280', cls: 'cell-num' },
            'D10': { v: '295', cls: 'cell-num' },
            'E10': { v: '310', cls: 'cell-num' },
            'F10': { v: '325', cls: 'cell-num' },
            'G10': { v: '1,210', f: '=SUM(C10:F10)', cls: 'cell-num' },
            'H10': { v: '1,200', cls: 'cell-num' },
            'I10': { v: '100.8%', f: '=G10/H10', cls: 'cell-good' },
            'J10': { v: '+5.4%', cls: 'cell-good' },

            'B11': { v: '합계', cls: 'cell-total' },
            'C11': { v: '3,650', f: '=SUM(C6:C10)', cls: 'cell-total' },
            'D11': { v: '4,035', f: '=SUM(D6:D10)', cls: 'cell-total' },
            'E11': { v: '4,415', f: '=SUM(E6:E10)', cls: 'cell-total' },
            'F11': { v: '5,042', f: '=SUM(F6:F10)', cls: 'cell-total' },
            'G11': { v: '17,142', f: '=SUM(G6:G10)', cls: 'cell-total' },
            'H11': { v: '16,700', f: '=SUM(H6:H10)', cls: 'cell-total' },
            'I11': { v: '102.6%', f: '=G11/H11', cls: 'cell-total' },
            'J11': { v: '+12.4%', cls: 'cell-total' },

            'G14': { v: '주요 특이사항 메모', cls: 'cell-hdr' },
            'H14': { v: '담당자', cls: 'cell-hdr' },
            'I14': { v: '반영여부', cls: 'cell-hdr' },
            'G15': { v: '4분기 AI 신규 고객사 12곳 계약' },
            'H15': { v: '김대리' },
            'I15': { v: '완료', cls: 'cell-good' },
            'G16': { v: '클라우드 인프라 비용 절감 반영' },
            'H16': { v: '박과장' },
            'I16': { v: '완료', cls: 'cell-good' },
            'G17': { v: '환율 변동분 정산 (USD/KRW)' },
            'H17': { v: '이차장' },
            'I17': { v: '검토중', cls: 'cell-warn' },
            'G18': { v: '2027년 1분기 예산안 초안 연계' },
            'H18': { v: '최팀장' },
            'I18': { v: '진행중', cls: 'cell-warn' },
          }
        },
        {
          name: '부서별실적',
          cols: 16,
          rows: 36,
          colWidths: { 1: 138 },
          cells: {
            'B2': { v: '부서별 KPI 및 영업이익률 상세 현황', cls: 'cell-title' },
            'B4': { v: '부서명', cls: 'cell-hdr' },
            'C4': { v: '인원(명)', cls: 'cell-hdr' },
            'D4': { v: '1인당 매출', cls: 'cell-hdr' },
            'E4': { v: '영업이익률', cls: 'cell-hdr' },
            'F4': { v: 'KPI 등급', cls: 'cell-hdr' },
            'B5': { v: '클라우드개발1팀' }, 'C5': { v: '24', cls: 'cell-num' }, 'D5': { v: '239.0', cls: 'cell-num' }, 'E5': { v: '22.4%', cls: 'cell-good' }, 'F5': { v: 'S', cls: 'cell-good' },
            'B6': { v: 'AI모델링팀' }, 'C6': { v: '18', cls: 'cell-num' }, 'D6': { v: '195.6', cls: 'cell-num' }, 'E6': { v: '26.1%', cls: 'cell-good' }, 'F6': { v: 'S', cls: 'cell-good' },
            'B7': { v: '엔터프라이즈영업' }, 'C7': { v: '31', cls: 'cell-num' }, 'D7': { v: '140.6', cls: 'cell-num' }, 'E7': { v: '14.8%', cls: 'cell-num' }, 'F7': { v: 'A', cls: 'cell-num' },
            'B8': { v: '보안관제센터' }, 'C8': { v: '15', cls: 'cell-num' }, 'D8': { v: '80.7', cls: 'cell-num' }, 'E8': { v: '18.2%', cls: 'cell-good' }, 'F8': { v: 'A', cls: 'cell-num' },
          }
        },
        {
          name: '내 업무시트',
          cols: 16,
          rows: 36,
          colWidths: {},
          cells: {
            'A1': { v: '여기에 실제 엑셀에서 복사(Ctrl+C)한 표를 붙여넣기(Ctrl+V) 하세요!', s: { color: '#185c37', bold: true } },
          }
        }
      ]
    };
  }

  function loadWorkbook() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.sheets) && parsed.sheets.length > 0) {
          return parsed;
        }
      }
    } catch (_) {}
    return getDefaultWorkbook();
  }

  let workbook = loadWorkbook();
  let saveTimer = null;

  const gridContainer = document.getElementById('gridContainer');
  const sheetTabsEl = document.getElementById('sheetTabs');
  const nameBox = document.getElementById('nameBox');
  const formulaInput = document.getElementById('formulaInput');
  const docTitleEl = document.getElementById('docTitle');
  const docSavedTag = document.getElementById('docSavedTag');
  const userBadgeEl = document.getElementById('userBadge');
  const statusStats = document.getElementById('statusStats');

  // Selection state (0-based col, 1-based row)
  let selAnchor = { c: 1, r: 2 };
  let selFocus = { c: 1, r: 2 };
  let isDraggingSelection = false;

  function getActiveSheet() {
    if (workbook.activeSheetIndex >= workbook.sheets.length) workbook.activeSheetIndex = 0;
    return workbook.sheets[workbook.activeSheetIndex];
  }

  function saveWorkbook() {
    clearTimeout(saveTimer);
    if (docSavedTag) docSavedTag.textContent = '- 저장 중...';
    saveTimer = setTimeout(() => {
      try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(workbook));
        if (docSavedTag) docSavedTag.textContent = '- 저장됨';
      } catch (_) {}
    }, 220);
  }

  function colIndexToLetter(idx) {
    let n = idx;
    let res = '';
    while (n >= 0) {
      res = String.fromCharCode((n % 26) + 65) + res;
      n = Math.floor(n / 26) - 1;
    }
    return res;
  }

  function makeAddr(c, r) {
    return `${colIndexToLetter(c)}${r}`;
  }

  function getSelectionBounds() {
    return {
      c1: Math.min(selAnchor.c, selFocus.c),
      c2: Math.max(selAnchor.c, selFocus.c),
      r1: Math.min(selAnchor.r, selFocus.r),
      r2: Math.max(selAnchor.r, selFocus.r),
    };
  }

  function applyCellStyleToTd(td, cellObj) {
    td.removeAttribute('style');
    td.className = cellObj && cellObj.cls ? cellObj.cls : '';
    const s = cellObj && cellObj.s;
    if (!s) return;
    if (s.bg) td.style.backgroundColor = s.bg;
    if (s.color) td.style.color = s.color;
    if (s.bold) td.style.fontWeight = '700';
    if (s.italic) td.style.fontStyle = 'italic';
    if (s.underline) td.style.textDecoration = 'underline';
    if (s.align) td.style.textAlign = s.align;
    if (s.fontSize) td.style.fontSize = `${s.fontSize}px`;
    if (s.fontFamily) td.style.fontFamily = s.fontFamily;
    if (s.border) td.style.border = s.border;
  }

  function renderSheetTabs() {
    sheetTabsEl.innerHTML = '';
    workbook.sheets.forEach((sheet, idx) => {
      const btn = document.createElement('button');
      btn.className = 'sheet-tab' + (idx === workbook.activeSheetIndex ? ' active' : '');
      btn.textContent = sheet.name;
      btn.title = '클릭하여 이동 · 더블클릭하여 시트 이름 변경';

      btn.addEventListener('click', () => {
        if (workbook.activeSheetIndex === idx) return;
        workbook.activeSheetIndex = idx;
        selAnchor = { c: 0, r: 1 };
        selFocus = { c: 0, r: 1 };
        renderSheetTabs();
        renderGrid();
        saveWorkbook();
      });

      btn.addEventListener('dblclick', () => {
        const nextName = prompt('새 시트 이름을 입력하세요:', sheet.name);
        if (nextName && nextName.trim()) {
          sheet.name = nextName.trim().slice(0, 20);
          renderSheetTabs();
          saveWorkbook();
        }
      });

      sheetTabsEl.appendChild(btn);
    });

    const addBtn = document.createElement('button');
    addBtn.className = 'sheet-tab add-sheet';
    addBtn.title = '새 시트 추가';
    addBtn.textContent = '＋';
    addBtn.addEventListener('click', () => {
      const newNum = workbook.sheets.length + 1;
      workbook.sheets.push({
        name: `Sheet${newNum}`,
        cols: 16,
        rows: 36,
        colWidths: {},
        cells: {}
      });
      workbook.activeSheetIndex = workbook.sheets.length - 1;
      selAnchor = { c: 0, r: 1 };
      selFocus = { c: 0, r: 1 };
      renderSheetTabs();
      renderGrid();
      saveWorkbook();
    });
    sheetTabsEl.appendChild(addBtn);
  }

  function renderGrid() {
    const sheet = getActiveSheet();
    const sheetData = sheet.cells;
    const cols = sheet.cols || 16;
    const rows = sheet.rows || 36;
    const colWidths = sheet.colWidths || (sheet.colWidths = {});

    const table = document.createElement('table');
    table.className = 'excel-table';

    // Header row
    const thead = document.createElement('thead');
    const hRow = document.createElement('tr');
    const corner = document.createElement('th');
    corner.className = 'corner-header';
    corner.title = '전체 선택';
    corner.addEventListener('click', () => {
      selAnchor = { c: 0, r: 1 };
      selFocus = { c: cols - 1, r: rows };
      updateSelectionVisuals();
    });
    hRow.appendChild(corner);

    for (let c = 0; c < cols; c++) {
      const th = document.createElement('th');
      th.className = 'col-header';
      th.dataset.colIdx = String(c);
      th.textContent = colIndexToLetter(c);
      if (colWidths[c]) th.style.width = `${colWidths[c]}px`;

      const resizer = document.createElement('span');
      resizer.className = 'col-resizer';
      resizer.addEventListener('mousedown', (e) => {
        e.stopPropagation();
        e.preventDefault();
        const startX = e.clientX;
        const startW = th.getBoundingClientRect().width;
        const onMove = (ev) => {
          const newW = Math.max(44, Math.min(480, Math.round(startW + (ev.clientX - startX))));
          th.style.width = `${newW}px`;
          colWidths[c] = newW;
        };
        const onUp = () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          saveWorkbook();
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      });
      th.appendChild(resizer);
      hRow.appendChild(th);
    }
    thead.appendChild(hRow);
    table.appendChild(thead);

    // Body rows
    const tbody = document.createElement('tbody');
    for (let r = 1; r <= rows; r++) {
      const tr = document.createElement('tr');
      const rTh = document.createElement('th');
      rTh.className = 'row-header';
      rTh.dataset.row = String(r);
      rTh.textContent = String(r);
      tr.appendChild(rTh);

      for (let c = 0; c < cols; c++) {
        const addr = makeAddr(c, r);
        const td = document.createElement('td');
        td.dataset.addr = addr;
        td.dataset.c = String(c);
        td.dataset.r = String(r);
        td.contentEditable = 'true';
        td.spellcheck = false;

        const cellObj = sheetData[addr];
        if (cellObj) {
          td.textContent = cellObj.v ?? '';
          applyCellStyleToTd(td, cellObj);
        }

        td.addEventListener('mousedown', (e) => {
          if (e.button !== 0) return;
          if (e.shiftKey) {
            selFocus = { c, r };
          } else {
            selAnchor = { c, r };
            selFocus = { c, r };
            isDraggingSelection = true;
          }
          updateSelectionVisuals();
        });

        td.addEventListener('mouseenter', () => {
          if (isDraggingSelection) {
            selFocus = { c, r };
            updateSelectionVisuals();
          }
        });

        td.addEventListener('focus', () => {
          if (!isDraggingSelection) {
            selAnchor = { c, r };
            selFocus = { c, r };
            updateSelectionVisuals();
          }
        });

        td.addEventListener('input', () => {
          if (!sheetData[addr]) sheetData[addr] = { v: '' };
          sheetData[addr].v = td.textContent;
          sheetData[addr].f = td.textContent;
          formulaInput.value = td.textContent;
          updateStatusBarStats();
          saveWorkbook();
        });

        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);

    gridContainer.innerHTML = '';
    gridContainer.appendChild(table);
    updateSelectionVisuals();
  }

  window.addEventListener('mouseup', () => {
    isDraggingSelection = false;
  });

  function updateSelectionVisuals() {
    gridContainer.querySelectorAll('.selected-cell, .in-selection, .active-hdr').forEach(el => {
      el.classList.remove('selected-cell', 'in-selection', 'active-hdr');
    });

    const { c1, c2, r1, r2 } = getSelectionBounds();
    const anchorAddr = makeAddr(selAnchor.c, selAnchor.r);
    const isMulti = c1 !== c2 || r1 !== r2;

    for (let r = r1; r <= r2; r++) {
      const rHdr = gridContainer.querySelector(`th.row-header[data-row="${r}"]`);
      if (rHdr) rHdr.classList.add('active-hdr');
      for (let c = c1; c <= c2; c++) {
        const td = gridContainer.querySelector(`td[data-c="${c}"][data-r="${r}"]`);
        if (td) {
          if (c === selAnchor.c && r === selAnchor.r) td.classList.add('selected-cell');
          if (isMulti) td.classList.add('in-selection');
        }
      }
    }
    for (let c = c1; c <= c2; c++) {
      const cHdr = gridContainer.querySelector(`th.col-header[data-col-idx="${c}"]`);
      if (cHdr) cHdr.classList.add('active-hdr');
    }

    nameBox.value = isMulti ? `${makeAddr(c1, r1)}:${makeAddr(c2, r2)}` : anchorAddr;
    const sheetData = getActiveSheet().cells;
    const cellObj = sheetData[anchorAddr];
    formulaInput.value = cellObj ? (cellObj.f || cellObj.v || '') : '';
    updateStatusBarStats();
  }

  function updateStatusBarStats() {
    const sheetData = getActiveSheet().cells;
    const { c1, c2, r1, r2 } = getSelectionBounds();
    let count = 0;
    let sum = 0;
    let numCount = 0;

    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const obj = sheetData[makeAddr(c, r)];
        const val = obj && obj.v ? String(obj.v).trim() : '';
        if (val !== '') {
          count += 1;
          const cleaned = val.replace(/[,₩$%\s]/g, '');
          const n = Number(cleaned);
          if (!Number.isNaN(n) && cleaned !== '') {
            sum += n;
            numCount += 1;
          }
        }
      }
    }

    if (numCount > 0) {
      const avg = sum / numCount;
      statusStats.innerHTML = `평균: ${avg.toLocaleString(undefined, { maximumFractionDigits: 1 })} &nbsp;&nbsp; 개수: ${count} &nbsp;&nbsp; 합계: ${sum.toLocaleString(undefined, { maximumFractionDigits: 1 })}`;
    } else if (count > 0) {
      statusStats.textContent = `개수: ${count}`;
    } else {
      statusStats.textContent = '준비';
    }
  }

  // Formula bar edit
  formulaInput.addEventListener('input', () => {
    const addr = makeAddr(selAnchor.c, selAnchor.r);
    const sheetData = getActiveSheet().cells;
    if (!sheetData[addr]) sheetData[addr] = { v: '' };
    sheetData[addr].v = formulaInput.value;
    sheetData[addr].f = formulaInput.value;
    const td = gridContainer.querySelector(`td[data-addr="${addr}"]`);
    if (td) td.textContent = formulaInput.value;
    updateStatusBarStats();
    saveWorkbook();
  });

  // Editable Title & User Badge
  docTitleEl.textContent = workbook.docTitle;
  document.title = `${workbook.docTitle} - Excel`;
  userBadgeEl.textContent = workbook.userName;

  docTitleEl.addEventListener('input', () => {
    workbook.docTitle = docTitleEl.textContent.trim() || '통합 문서1.xlsx';
    document.title = `${workbook.docTitle} - Excel`;
    saveWorkbook();
  });
  docTitleEl.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); docTitleEl.blur(); }
  });

  userBadgeEl.addEventListener('input', () => {
    workbook.userName = userBadgeEl.textContent.trim() || '사용자';
    saveWorkbook();
  });
  userBadgeEl.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); userBadgeEl.blur(); }
  });

  // =========================================================================
  // 1B. EXCEL HTML & TSV CLIPBOARD PASTE + FORMATTING TOOLS
  // =========================================================================
  function parseCssDeclarations(cssText) {
    const map = {};
    if (!cssText) return map;
    cssText.split(';').forEach(decl => {
      const idx = decl.indexOf(':');
      if (idx === -1) return;
      const prop = decl.slice(0, idx).trim().toLowerCase();
      const val = decl.slice(idx + 1).trim();
      if (prop && val) map[prop] = val;
    });
    return map;
  }

  function parseHtmlStyleRules(doc) {
    const classRules = {};
    doc.querySelectorAll('style').forEach(styleEl => {
      const text = styleEl.textContent || '';
      const regex = /\.([a-zA-Z0-9_-]+)\s*\{([^}]*)\}/g;
      let m;
      while ((m = regex.exec(text)) !== null) {
        classRules[m[1]] = { ...(classRules[m[1]] || {}), ...parseCssDeclarations(m[2]) };
      }
    });
    return classRules;
  }

  function parseHtmlTable(html) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(html, 'text/html');
    const table = doc.querySelector('table');
    if (!table) return null;

    const classRules = parseHtmlStyleRules(doc);
    const matrix = [];
    const trList = table.querySelectorAll('tr');

    trList.forEach((tr, rIdx) => {
      if (!matrix[rIdx]) matrix[rIdx] = [];
      let cIdx = 0;

      tr.querySelectorAll('td, th').forEach(cell => {
        while (matrix[rIdx][cIdx] !== undefined) cIdx += 1;

        const colspan = Math.max(1, parseInt(cell.getAttribute('colspan') || '1', 10));
        const rowspan = Math.max(1, parseInt(cell.getAttribute('rowspan') || '1', 10));

        // Gather CSS from class rules + inline style
        let decls = {};
        if (cell.className && typeof cell.className === 'string') {
          cell.className.split(/\s+/).forEach(cls => {
            if (classRules[cls]) decls = { ...decls, ...classRules[cls] };
          });
        }
        decls = { ...decls, ...parseCssDeclarations(cell.getAttribute('style')) };

        const s = {};
        const bg = decls['background-color'] || decls['background'];
        if (bg && !/transparent|none|rgba\(\s*0,\s*0,\s*0,\s*0\s*\)/i.test(bg)) {
          const colorMatch = bg.match(/(#[0-9a-fA-F]{3,8}|rgba?\([^)]+\)|[a-zA-Z]+)/);
          if (colorMatch && colorMatch[1].toLowerCase() !== 'window') s.bg = colorMatch[1];
        }
        if (decls['color'] && decls['color'].toLowerCase() !== 'windowtext') {
          s.color = decls['color'];
        }
        const fw = decls['font-weight'];
        if (cell.tagName === 'TH' || cell.querySelector('b, strong') || (fw && (fw === 'bold' || parseInt(fw, 10) >= 600))) {
          s.bold = true;
        }
        if (cell.querySelector('i, em') || decls['font-style'] === 'italic') {
          s.italic = true;
        }
        if (cell.querySelector('u') || (decls['text-decoration'] && decls['text-decoration'].includes('underline'))) {
          s.underline = true;
        }
        const align = decls['text-align'] || cell.getAttribute('align');
        if (align && ['left', 'center', 'right'].includes(align.toLowerCase())) {
          s.align = align.toLowerCase();
        }

        const text = (cell.innerText || cell.textContent || '').replace(/\r?\n+/g, ' ').trim();
        const entry = { v: text, s: Object.keys(s).length ? s : undefined };

        for (let dr = 0; dr < rowspan; dr++) {
          if (!matrix[rIdx + dr]) matrix[rIdx + dr] = [];
          for (let dc = 0; dc < colspan; dc++) {
            matrix[rIdx + dr][cIdx + dc] = (dr === 0 && dc === 0) ? entry : { v: '', s: entry.s ? { bg: entry.s.bg } : undefined };
          }
        }
        cIdx += colspan;
      });
    });

    return matrix.length ? matrix : null;
  }

  function parsePlainTSV(text) {
    const clean = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    const lines = clean.split('\n');
    if (lines.length > 1 && lines[lines.length - 1] === '') lines.pop();
    return lines.map(line => line.split('\t').map(v => ({ v: v.trim() })));
  }

  function pasteMatrixAtSelection(matrix) {
    if (!matrix || !matrix.length) return;
    const sheet = getActiveSheet();
    const startC = Math.min(selAnchor.c, selFocus.c);
    const startR = Math.min(selAnchor.r, selFocus.r);

    let maxColsNeeded = sheet.cols || 16;
    let maxRowsNeeded = sheet.rows || 36;
    let maxW = 0;

    matrix.forEach((row, rOffset) => {
      if (!row) return;
      maxW = Math.max(maxW, row.length);
      const targetR = startR + rOffset;
      if (targetR > maxRowsNeeded) maxRowsNeeded = targetR + 4;

      row.forEach((item, cOffset) => {
        if (!item) return;
        const targetC = startC + cOffset;
        if (targetC + 1 > maxColsNeeded) maxColsNeeded = targetC + 3;

        const addr = makeAddr(targetC, targetR);
        sheet.cells[addr] = {
          v: item.v,
          f: item.v,
          s: item.s ? { ...item.s } : undefined
        };
      });
    });

    sheet.cols = Math.min(40, maxColsNeeded);
    sheet.rows = Math.min(120, maxRowsNeeded);

    selAnchor = { c: startC, r: startR };
    selFocus = { c: startC + Math.max(0, maxW - 1), r: startR + Math.max(0, matrix.length - 1) };
    renderGrid();
    saveWorkbook();
  }

  // Handle Ctrl+V paste on the spreadsheet
  gridContainer.addEventListener('paste', (e) => {
    const cd = e.clipboardData || window.clipboardData;
    if (!cd) return;

    const html = cd.getData('text/html');
    const plain = cd.getData('text/plain');

    let matrix = null;
    if (html && /<table/i.test(html)) {
      matrix = parseHtmlTable(html);
    }
    if (!matrix && plain && (plain.includes('\t') || plain.includes('\n'))) {
      matrix = parsePlainTSV(plain);
    }

    if (matrix) {
      e.preventDefault();
      pasteMatrixAtSelection(matrix);
    }
  });

  // Handle Ctrl+C copy of selected range
  gridContainer.addEventListener('copy', (e) => {
    const { c1, c2, r1, r2 } = getSelectionBounds();
    if (c1 === c2 && r1 === r2 && window.getSelection().toString()) return;
    e.preventDefault();
    const sheetData = getActiveSheet().cells;
    const rows = [];
    for (let r = r1; r <= r2; r++) {
      const cols = [];
      for (let c = c1; c <= c2; c++) {
        const obj = sheetData[makeAddr(c, r)];
        cols.push(obj && obj.v ? obj.v : '');
      }
      rows.push(cols.join('\t'));
    }
    e.clipboardData.setData('text/plain', rows.join('\n'));
  });

  // Apply formatting to all selected cells
  function updateSelectedStyle(updater) {
    const sheetData = getActiveSheet().cells;
    const { c1, c2, r1, r2 } = getSelectionBounds();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const addr = makeAddr(c, r);
        if (!sheetData[addr]) sheetData[addr] = { v: '' };
        if (!sheetData[addr].s) sheetData[addr].s = {};
        updater(sheetData[addr].s, sheetData[addr]);
        const td = gridContainer.querySelector(`td[data-addr="${addr}"]`);
        if (td) applyCellStyleToTd(td, sheetData[addr]);
      }
    }
    saveWorkbook();
  }

  function clearSelectedCells() {
    const sheetData = getActiveSheet().cells;
    const { c1, c2, r1, r2 } = getSelectionBounds();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const addr = makeAddr(c, r);
        delete sheetData[addr];
        const td = gridContainer.querySelector(`td[data-addr="${addr}"]`);
        if (td) {
          td.textContent = '';
          td.removeAttribute('style');
          td.className = '';
        }
      }
    }
    updateSelectionVisuals();
    saveWorkbook();
  }

  // Ribbon button bindings
  document.getElementById('pasteBtn').addEventListener('click', async () => {
    try {
      if (navigator.clipboard && navigator.clipboard.read) {
        const items = await navigator.clipboard.read();
        for (const item of items) {
          if (item.types.includes('text/html')) {
            const blob = await item.getType('text/html');
            const html = await blob.text();
            const m = parseHtmlTable(html);
            if (m) { pasteMatrixAtSelection(m); return; }
          }
          if (item.types.includes('text/plain')) {
            const blob = await item.getType('text/plain');
            const txt = await blob.text();
            if (txt) { pasteMatrixAtSelection(parsePlainTSV(txt)); return; }
          }
        }
      } else if (navigator.clipboard && navigator.clipboard.readText) {
        const txt = await navigator.clipboard.readText();
        if (txt) pasteMatrixAtSelection(parsePlainTSV(txt));
      }
    } catch (_) {
      alert('셀을 클릭한 뒤 Ctrl+V 를 눌러 엑셀 표를 붙여넣어 주세요!');
    }
  });

  document.getElementById('copyBtn').addEventListener('click', async () => {
    const { c1, c2, r1, r2 } = getSelectionBounds();
    const sheetData = getActiveSheet().cells;
    const rows = [];
    for (let r = r1; r <= r2; r++) {
      const cols = [];
      for (let c = c1; c <= c2; c++) {
        const obj = sheetData[makeAddr(c, r)];
        cols.push(obj && obj.v ? obj.v : '');
      }
      rows.push(cols.join('\t'));
    }
    try {
      await navigator.clipboard.writeText(rows.join('\n'));
    } catch (_) {}
  });

  document.getElementById('clearSelBtn').addEventListener('click', clearSelectedCells);

  document.getElementById('clearSheetBtn').addEventListener('click', () => {
    const sheet = getActiveSheet();
    sheet.cells = {};
    sheet.colWidths = {};
    renderGrid();
    saveWorkbook();
  });

  document.getElementById('resetSampleBtn').addEventListener('click', () => {
    workbook = getDefaultWorkbook();
    docTitleEl.textContent = workbook.docTitle;
    document.title = `${workbook.docTitle} - Excel`;
    userBadgeEl.textContent = workbook.userName;
    selAnchor = { c: 1, r: 2 };
    selFocus = { c: 1, r: 2 };
    renderSheetTabs();
    renderGrid();
    saveWorkbook();
  });

  document.getElementById('boldBtn').addEventListener('click', () => {
    const first = getActiveSheet().cells[makeAddr(selAnchor.c, selAnchor.r)];
    const nextVal = !(first && first.s && first.s.bold);
    updateSelectedStyle(s => { s.bold = nextVal; });
  });

  document.getElementById('italicBtn').addEventListener('click', () => {
    const first = getActiveSheet().cells[makeAddr(selAnchor.c, selAnchor.r)];
    const nextVal = !(first && first.s && first.s.italic);
    updateSelectedStyle(s => { s.italic = nextVal; });
  });

  document.getElementById('underlineBtn').addEventListener('click', () => {
    const first = getActiveSheet().cells[makeAddr(selAnchor.c, selAnchor.r)];
    const nextVal = !(first && first.s && first.s.underline);
    updateSelectedStyle(s => { s.underline = nextVal; });
  });

  document.getElementById('bgColorPicker').addEventListener('input', (e) => {
    const val = e.target.value;
    updateSelectedStyle(s => { s.bg = val; });
  });

  document.getElementById('textColorPicker').addEventListener('input', (e) => {
    const val = e.target.value;
    updateSelectedStyle(s => { s.color = val; });
  });

  document.getElementById('fontFamilySelect').addEventListener('change', (e) => {
    const val = e.target.value;
    updateSelectedStyle(s => { s.fontFamily = val; });
  });

  document.getElementById('fontSizeSelect').addEventListener('change', (e) => {
    const val = Number(e.target.value);
    updateSelectedStyle(s => { s.fontSize = val; });
  });

  document.getElementById('alignLeftBtn').addEventListener('click', () => updateSelectedStyle(s => { s.align = 'left'; }));
  document.getElementById('alignCenterBtn').addEventListener('click', () => updateSelectedStyle(s => { s.align = 'center'; }));
  document.getElementById('alignRightBtn').addEventListener('click', () => updateSelectedStyle(s => { s.align = 'right'; }));

  document.getElementById('autoFitBtn').addEventListener('click', () => {
    const sheet = getActiveSheet();
    const cols = sheet.cols || 16;
    const rows = sheet.rows || 36;
    sheet.colWidths = sheet.colWidths || {};
    for (let c = 0; c < cols; c++) {
      let maxLen = 0;
      for (let r = 1; r <= rows; r++) {
        const obj = sheet.cells[makeAddr(c, r)];
        if (obj && obj.v) {
          // Count wide Korean characters as ~1.7x
          let len = 0;
          for (const ch of String(obj.v)) {
            len += ch.charCodeAt(0) > 127 ? 1.7 : 1;
          }
          if (len > maxLen) maxLen = len;
        }
      }
      if (maxLen > 0) {
        sheet.colWidths[c] = Math.max(70, Math.min(280, Math.round(maxLen * 7.5 + 20)));
      }
    }
    renderGrid();
    saveWorkbook();
  });

  document.getElementById('addRowBtn').addEventListener('click', () => {
    const sheet = getActiveSheet();
    sheet.rows = Math.min(120, (sheet.rows || 36) + 10);
    renderGrid();
    saveWorkbook();
  });

  document.getElementById('addColBtn').addEventListener('click', () => {
    const sheet = getActiveSheet();
    sheet.cols = Math.min(40, (sheet.cols || 16) + 4);
    renderGrid();
    saveWorkbook();
  });

  // =========================================================================
  // 2. FAKE EXCEL CHART (BOSS KEY DISGUISE MODE)
  // =========================================================================
  function drawFakeExcelChart() {
    const c = document.getElementById('fakeChartCanvas');
    const ctx = c.getContext('2d');
    const W = c.width;
    const H = c.height;

    ctx.clearRect(0, 0, W, H);
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, W, H);

    const pad = { top: 18, right: 20, bottom: 32, left: 46 };
    const chartW = W - pad.left - pad.right;
    const chartH = H - pad.top - pad.bottom;

    // Horizontal grid lines & Y axis labels
    const maxVal = 6000;
    const steps = 5;
    ctx.font = '10px "Malgun Gothic", sans-serif';
    ctx.textAlign = 'right';
    ctx.textBaseline = 'middle';

    for (let i = 0; i <= steps; i++) {
      const y = pad.top + (chartH / steps) * i;
      const val = Math.round(maxVal - (maxVal / steps) * i);
      ctx.strokeStyle = '#e5e5e5';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(pad.left, y);
      ctx.lineTo(W - pad.right, y);
      ctx.stroke();

      ctx.fillStyle = '#666';
      ctx.fillText(val.toLocaleString(), pad.left - 6, y);
    }

    const labels = ['1분기', '2분기', '3분기', '4분기(잠정)'];
    const actuals = [3650, 4035, 4415, 5042];
    const targets = [3600, 3950, 4350, 4800];

    const slotW = chartW / labels.length;
    const barW = 34;

    // Bars
    actuals.forEach((val, idx) => {
      const cx = pad.left + slotW * idx + slotW / 2;
      const bh = (val / maxVal) * chartH;
      const by = pad.top + chartH - bh;

      ctx.fillStyle = '#4472c4';
      ctx.fillRect(cx - barW / 2, by, barW, bh);

      // Value label on top
      ctx.fillStyle = '#333';
      ctx.textAlign = 'center';
      ctx.font = '10px "Malgun Gothic", sans-serif';
      ctx.fillText(val.toLocaleString(), cx, by - 7);

      // X axis label
      ctx.fillStyle = '#555';
      ctx.fillText(labels[idx], cx, pad.top + chartH + 15);
    });

    // Target line
    ctx.strokeStyle = '#ed7d31';
    ctx.lineWidth = 2.2;
    ctx.beginPath();
    targets.forEach((val, idx) => {
      const cx = pad.left + slotW * idx + slotW / 2;
      const ty = pad.top + chartH - (val / maxVal) * chartH;
      if (idx === 0) ctx.moveTo(cx, ty);
      else ctx.lineTo(cx, ty);
    });
    ctx.stroke();

    // Target dots
    targets.forEach((val, idx) => {
      const cx = pad.left + slotW * idx + slotW / 2;
      const ty = pad.top + chartH - (val / maxVal) * chartH;
      ctx.fillStyle = '#ed7d31';
      ctx.beginPath();
      ctx.arc(cx, ty, 3.5, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = '#fff';
      ctx.lineWidth = 1;
      ctx.stroke();
    });
  }

  // =========================================================================
  // 3. RETRO SOUND ENGINE (MUTED BY DEFAULT FOR OFFICE STEALTH)
  // =========================================================================
  let soundEnabled = false;
  let audioCtx = null;

  function playBeep(freq, duration = 0.06, type = 'square', volume = 0.06) {
    if (!soundEnabled) return;
    try {
      if (!audioCtx) {
        const AC = window.AudioContext || window.webkitAudioContext;
        audioCtx = new AC();
      }
      if (audioCtx.state === 'suspended') audioCtx.resume();
      const osc = audioCtx.createOscillator();
      const gain = audioCtx.createGain();
      osc.type = type;
      osc.frequency.setValueAtTime(freq, audioCtx.currentTime);
      gain.gain.setValueAtTime(volume, audioCtx.currentTime);
      gain.gain.exponentialRampToValueAtTime(0.001, audioCtx.currentTime + duration);
      osc.connect(gain);
      gain.connect(audioCtx.destination);
      osc.start();
      osc.stop(audioCtx.currentTime + duration);
    } catch (_) {
      // Ignore audio errors
    }
  }

  // =========================================================================
  // 4. MULTI-GAME FLASH ARCADE SUITE (BREAKER / RUNNER / SNAKE / DODGE)
  // =========================================================================
  const canvas = document.getElementById('gameCanvas');
  const ctx = canvas.getContext('2d');
  const CW = canvas.width;
  const CH = canvas.height;

  const gamePanel = document.getElementById('gamePanel');
  const disguisePanel = document.getElementById('disguisePanel');
  const gameOverlay = document.getElementById('gameOverlay');
  const overlayBadge = document.getElementById('overlayBadge');
  const overlayTitle = document.getElementById('overlayTitle');
  const overlayDesc = document.getElementById('overlayDesc');
  const overlayActionBtn = document.getElementById('overlayActionBtn');

  const hudStat1Wrap = document.getElementById('hudStat1Wrap');
  const hudStat4Wrap = document.getElementById('hudStat4Wrap');
  const hudScore = document.getElementById('hudScore');
  const hudBest = document.getElementById('hudBest');
  const powerupStatus = document.getElementById('powerupStatus');
  const statusReady = document.getElementById('statusReady');
  const widgetTitleText = document.getElementById('widgetTitleText');

  const THEMES = {
    stealth: {
      name: '위장 테마',
      bg: '#f9fbfa',
      grid: '#e7eeea',
      paddle: '#217346',
      paddleHighlight: '#369a63',
      ball: '#185c37',
      pierceBall: '#c55a11',
      danger: '#c55a11',
      dangerAlt: '#c00000',
      accent: '#4472c4',
      gold: '#d97706',
      text: '#1f2937',
      bricks: ['#70ad47', '#4472c4', '#5b9bd5', '#217346'],
      brickBorder: '#ffffff',
      brickText: 'rgba(255,255,255,0.85)',
      particle: '#217346',
    },
    arcade: {
      name: '플래시 아케이드',
      bg: '#111827',
      grid: '#1f2937',
      paddle: '#38bdf8',
      paddleHighlight: '#bae6fd',
      ball: '#facc15',
      pierceBall: '#fb7185',
      danger: '#f43f5e',
      dangerAlt: '#fb923c',
      accent: '#a78bfa',
      gold: '#facc15',
      text: '#f8fafc',
      bricks: ['#34d399', '#60a5fa', '#f472b6', '#f59e0b'],
      brickBorder: '#0f172a',
      brickText: 'rgba(15,23,42,0.75)',
      particle: '#38bdf8',
    }
  };

  const GAME_META = {
    breaker: {
      badge: 'EXCEL ARCADE',
      title: 'CELL BREAKER',
      desc: '마우스 또는 ←/→ 키로 패들 이동<br/>클릭 또는 SPACE 로 발사 · <strong>ESC 보스 키</strong>',
      hint: '←/→ 또는 마우스 이동 · SPACE 발사',
      stealthTitle: '차트 1 - 분기별 탄력성 시뮬레이션',
      arcadeTitle: 'CELL BREAKER - 플래시 벽돌깨기',
    },
    runner: {
      badge: 'ENDLESS RUNNER',
      title: 'SHEET RUNNER',
      desc: 'SPACE / ↑ / 클릭으로 점프 (<strong>2단 점프</strong> 가능!)<br/>↓ 로 빠르게 착지 · 오류 셀(#REF!)을 피하세요',
      hint: 'SPACE/↑/클릭 2단 점프 · ↓ 급강하',
      stealthTitle: '차트 2 - 시계열 추세 모니터링',
      arcadeTitle: 'SHEET RUNNER - 엑셀 점프런',
    },
    snake: {
      badge: 'GRID CLASSIC',
      title: 'CELL SNAKE',
      desc: '방향키(←↑↓→) 또는 WASD로 이동<br/>함수 셀을 먹어 길어지세요 · 벽/몸 충돌 주의!',
      hint: '←↑↓→ / WASD 이동 · P 일시정지',
      stealthTitle: '차트 3 - 셀 연결 경로 추적',
      arcadeTitle: 'CELL SNAKE - 엑셀 스네이크',
    },
    dodge: {
      badge: 'BULLET DODGE',
      title: 'DATA DODGE',
      desc: '마우스 또는 방향키(WASD)로 이동<br/>사방에서 날아오는 오류 데이터를 피해 버티세요!',
      hint: '마우스 또는 ←↑↓→ / WASD 이동',
      stealthTitle: '차트 4 - 분산 산점도 시뮬레이션',
      arcadeTitle: 'DATA DODGE - 탄막 피하기',
    },
    doodle: {
      badge: 'VERTICAL JUMP',
      title: 'CELL JUMP',
      desc: '마우스 또는 ←/→ 키로 이동 (좌우 끝 연결!)<br/>발판·스프링을 밟고 더 높이 올라가세요!',
      hint: '마우스 또는 ←/→ 이동 · 고블린 밟기 가능!',
      stealthTitle: '차트 5 - 고도 상승 회귀 모델',
      arcadeTitle: 'CELL JUMP - 두들점프',
    },
    temple: {
      badge: '3D LANE RUN',
      title: 'CELL TEMPLE',
      desc: '←/→ 로 3개 레인 이동 · ↑/SPACE 로 점프<br/>↓ 로 급강하 · 높은 벽은 레인 이동, 낮은 벽/고블린은 점프!',
      hint: '←/→ 레인 이동 · ↑/SPACE 점프 · ↓ 급강하',
      stealthTitle: '차트 6 - 원근 경로 시뮬레이션',
      arcadeTitle: 'CELL TEMPLE - 템플런',
    }
  };

  let currentGame = 'breaker';
  let currentThemeKey = 'stealth';
  let currentChar = localStorage.getItem('excel_arcade_char') || 'chiikawa';
  let isBossMode = false;
  let animClock = 0;

  const CHAR_ACCENTS = {
    chiikawa: '#ffb3c6',
    hachiware: '#68b5f6',
    usagi: '#facc15',
  };

  // Preload the 3 transparent custom Chiikawa sprites extracted from user uploads
  const CHAR_SPRITES = {};
  ['chiikawa', 'hachiware', 'usagi'].forEach((key) => {
    const img = new Image();
    img.src = `assets/${key}.png`;
    CHAR_SPRITES[key] = img;
  });

  const GOBLIN_SPRITE = new Image();
  GOBLIN_SPRITE.src = 'assets/goblin.png';

  // Animated GIF sprite sheets (96x96 cells, horizontal strip)
  const GIF_SHEETS = {
    doodle_chiikawa: { img: new Image(), frames: 12, dur: 105, cell: 96 },
    doodle_hachiware: { img: new Image(), frames: 14, dur: 58, cell: 96 },
    doodle_usagi: { img: new Image(), frames: 14, dur: 72, cell: 96 },
    temple_chiikawa: { img: new Image(), frames: 12, dur: 62, cell: 96 },
  };
  Object.keys(GIF_SHEETS).forEach((k) => {
    GIF_SHEETS[k].img.src = `assets/${k}.png`;
  });

  function drawGifSheet(cx, cy, size, sheetKey, opts = {}) {
    const sh = GIF_SHEETS[sheetKey];
    if (!sh || !sh.img.complete || sh.img.naturalWidth === 0) {
      drawAnimatedSprite(cx, cy, size, currentChar, opts);
      return;
    }
    const {
      sx = 1, sy = 1, rot = 0, flipX = false, hopY = 0,
      anchorBottom = true, shadowY = null, shadowScale = 1,
      shake = 0, shock = false, sparkle = false, speedMult = 1,
    } = opts;

    const frameIdx = Math.floor((animClock * 1000 * speedMult) / sh.dur) % sh.frames;
    const jx = shake > 0 ? (Math.random() - 0.5) * shake : 0;
    const jy = shake > 0 ? (Math.random() - 0.5) * shake : 0;

    if (shadowY !== null) {
      ctx.save();
      ctx.fillStyle = currentThemeKey === 'stealth' ? 'rgba(30, 50, 40, 0.18)' : 'rgba(0, 0, 0, 0.38)';
      ctx.beginPath();
      ctx.ellipse(cx, shadowY, Math.max(4, size * 0.32 * shadowScale), Math.max(2, size * 0.09 * shadowScale), 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.restore();
    }

    ctx.save();
    ctx.translate(cx + jx, cy - hopY + jy);
    if (rot) ctx.rotate(rot);
    ctx.scale((flipX ? -1 : 1) * sx, sy);
    const dy = anchorBottom ? -size : -size / 2;
    ctx.drawImage(sh.img, frameIdx * sh.cell, 0, sh.cell, sh.cell, -size / 2, dy, size, size);
    ctx.restore();

    const topY = anchorBottom ? cy - hopY - size : cy - hopY - size / 2;
    if (sparkle) {
      ctx.save();
      ctx.fillStyle = '#facc15';
      ctx.font = 'bold 10px sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText('✦', cx - size * 0.4, topY + 6);
      ctx.fillText('✦', cx + size * 0.4, topY + 10);
      ctx.restore();
    }
    if (shock) {
      ctx.save();
      ctx.fillStyle = '#ef4444';
      ctx.font = 'bold 13px sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText('!', cx, topY - 2);
      ctx.restore();
    }
  }

  function spawnDust(x, y, count = 2) {
    for (let i = 0; i < count; i++) {
      particles.push({
        x: x + (Math.random() - 0.5) * 8,
        y: y + (Math.random() - 0.5) * 3,
        vx: -25 - Math.random() * 45,
        vy: -12 - Math.random() * 25,
        life: 0.24 + Math.random() * 0.14,
        maxLife: 0.38,
        size: 2.5 + Math.random() * 2.5,
        color: currentThemeKey === 'stealth' ? 'rgba(130, 145, 138, 0.55)' : 'rgba(203, 213, 225, 0.5)',
      });
    }
  }

  /**
   * Draws an animated custom character sprite with squash/stretch, tilt,
   * soft plushie shear/sway, horizontal stride flip, optional ground shadow,
   * and cartoon emotion indicators (sweat drop, sparkles, shock).
   */
  function drawAnimatedSprite(cx, cy, targetH, charKey = currentChar, opts = {}) {
    const img = CHAR_SPRITES[charKey] || CHAR_SPRITES.chiikawa;
    const {
      sx = 1,
      sy = 1,
      rot = 0,
      skewX = 0,
      flipX = false,
      hopY = 0,
      anchorBottom = false,
      shadowY = null,
      shadowScale = 1,
      shake = 0,
      sweat = false,
      sparkle = false,
      shock = false,
      glowColor = null,
    } = opts;

    const jx = shake > 0 ? (Math.random() - 0.5) * shake : 0;
    const jy = shake > 0 ? (Math.random() - 0.5) * shake : 0;

    // Optional soft ground contact shadow
    if (shadowY !== null) {
      ctx.save();
      ctx.fillStyle = currentThemeKey === 'stealth' ? 'rgba(30, 50, 40, 0.16)' : 'rgba(0, 0, 0, 0.35)';
      ctx.beginPath();
      ctx.ellipse(cx, shadowY, Math.max(4, targetH * 0.34 * shadowScale), Math.max(1.8, targetH * 0.1 * shadowScale), 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.restore();
    }

    ctx.save();
    ctx.translate(cx + jx, cy - hopY + jy);

    if (glowColor) {
      ctx.fillStyle = glowColor;
      ctx.beginPath();
      ctx.arc(0, anchorBottom ? -targetH * 0.45 : 0, targetH * 0.58, 0, Math.PI * 2);
      ctx.fill();
    }

    if (rot) ctx.rotate(rot);
    if (skewX) ctx.transform(1, 0, skewX, 1, 0, 0);
    ctx.scale((flipX ? -1 : 1) * sx, sy);

    if (img && img.complete && img.naturalWidth > 0) {
      const aspect = img.naturalWidth / img.naturalHeight;
      const drawH = targetH;
      const drawW = drawH * aspect;
      const dy = anchorBottom ? -drawH : -drawH / 2;
      ctx.drawImage(img, -drawW / 2, dy, drawW, drawH);
    } else {
      // Fallback soft dot while image is loading
      ctx.fillStyle = charKey === 'usagi' ? '#fff3b8' : '#ffffff';
      ctx.strokeStyle = '#333';
      ctx.lineWidth = 1.5;
      ctx.beginPath();
      ctx.arc(0, anchorBottom ? -targetH / 2 : 0, targetH * 0.4, 0, Math.PI * 2);
      ctx.fill();
      ctx.stroke();
    }

    ctx.restore();

    // Cartoon emotion overlays (always upright, unaffected by flip/rotation)
    const topY = anchorBottom ? cy - hopY - targetH : cy - hopY - targetH / 2;
    if (sweat) {
      const dropOff = (Math.sin(animClock * 16) * 0.5 + 0.5) * 3;
      const ex = cx + targetH * 0.36;
      const ey = topY + targetH * 0.22 + dropOff;
      ctx.save();
      ctx.fillStyle = '#38bdf8';
      ctx.strokeStyle = '#0369a1';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(ex, ey - 4.5);
      ctx.quadraticCurveTo(ex + 3.5, ey + 1, ex, ey + 3.5);
      ctx.quadraticCurveTo(ex - 3.5, ey + 1, ex, ey - 4.5);
      ctx.fill();
      ctx.stroke();
      ctx.restore();
    }
    if (sparkle) {
      ctx.save();
      ctx.fillStyle = '#facc15';
      ctx.font = 'bold 10px sans-serif';
      ctx.textAlign = 'center';
      const pulse = Math.sin(animClock * 14) * 2;
      ctx.fillText('✦', cx - targetH * 0.42, topY + 2 + pulse);
      ctx.fillText('✦', cx + targetH * 0.42, topY + 6 - pulse);
      ctx.restore();
    }
    if (shock) {
      ctx.save();
      ctx.fillStyle = '#ef4444';
      ctx.font = 'bold 12px sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText('!', cx, topY - 4);
      ctx.restore();
    }
  }

  // Game state: 'menu' | 'playing' | 'paused' | 'stageclear' | 'gameover'
  let gameState = 'menu';
  let score = 0;
  let shakeTime = 0;

  const bestScores = {
    breaker: Number(localStorage.getItem('excel_arcade_best_breaker') || localStorage.getItem('excel_arcade_best') || 0),
    runner: Number(localStorage.getItem('excel_arcade_best_runner') || 0),
    doodle: Number(localStorage.getItem('excel_arcade_best_doodle') || 0),
    temple: Number(localStorage.getItem('excel_arcade_best_temple') || 0),
    snake: Number(localStorage.getItem('excel_arcade_best_snake') || 0),
    dodge: Number(localStorage.getItem('excel_arcade_best_dodge') || 0),
  };

  const CELL_LABELS = ['SUM', 'AVG', 'MAX', 'MIN', 'IF', 'VLO', 'CNT', 'IRR', 'NPV', 'PMT', 'IDX', 'MTC'];
  const ERR_LABELS = ['#REF!', '#N/A', '#DIV/0', '#ERR', '#VAL!'];

  let particles = [];
  let popups = [];
  const keys = { left: false, right: false, up: false, down: false };

  // --- Shared helpers ---
  function spawnParticles(x, y, color, count = 8) {
    for (let i = 0; i < count; i++) {
      const a = Math.random() * Math.PI * 2;
      const spd = 40 + Math.random() * 110;
      particles.push({
        x, y,
        vx: Math.cos(a) * spd,
        vy: Math.sin(a) * spd,
        life: 0.32 + Math.random() * 0.2,
        maxLife: 0.5,
        size: 2 + Math.random() * 2.5,
        color,
      });
    }
  }

  function spawnPopup(x, y, text, color = '#217346') {
    popups.push({ x, y, text, color, life: 0.7 });
  }

  function updateBestScore() {
    if (score > bestScores[currentGame]) {
      bestScores[currentGame] = score;
      localStorage.setItem(`excel_arcade_best_${currentGame}`, String(score));
    }
  }

  function addScore(pts, x, y, showText = true) {
    score += pts;
    updateBestScore();
    if (showText && x !== undefined) {
      spawnPopup(x, y, `+${pts}`, currentThemeKey === 'stealth' ? '#185c37' : '#facc15');
    }
    updateHUD();
  }

  function showOverlay(badge, title, desc, btnText) {
    overlayBadge.textContent = badge;
    overlayTitle.textContent = title;
    overlayDesc.innerHTML = desc;
    overlayActionBtn.textContent = btnText;
    gameOverlay.classList.remove('hidden');
  }

  function hideOverlay() {
    gameOverlay.classList.add('hidden');
  }

  function triggerGameOver(extraInfo = '') {
    gameState = 'gameover';
    shakeTime = 0.24;
    playBeep(150, 0.2, 'sawtooth', 0.08);
    updateBestScore();
    updateHUD();
    showOverlay(
      'GAME OVER',
      `최종 점수: ${score.toLocaleString()}`,
      `최고 기록: <strong>${bestScores[currentGame].toLocaleString()}</strong>${extraInfo}<br/>다시 도전해 보세요!`,
      '다시 시작'
    );
  }

  // =========================================================================
  // 4A. GAME 1: CELL BREAKER (BRICK BREAKER)
  // =========================================================================
  let stage = 1;
  let lives = 3;
  let combo = 0;
  const paddle = {
    baseW: 76, w: 76, h: 10,
    x: (CW - 76) / 2, y: CH - 20,
    speed: 340, wideTimer: 0, bounce: 0,
  };
  let balls = [];
  let bricks = [];
  let powerups = [];
  let pierceTimer = 0;
  let slowTimer = 0;

  function makeBall(x, y, vx, vy, stuck = false) {
    return { x, y, vx, vy, r: 6.5, stuck, rot: 0, spin: 0, squash: 0 };
  }

  function resetBallOnPaddle() {
    balls = [makeBall(paddle.x + paddle.w / 2, paddle.y - 11, 0, 0, true)];
    combo = 0;
  }

  function getBaseBallSpeed() {
    const base = Math.min(220 + (stage - 1) * 20, 320);
    return slowTimer > 0 ? base * 0.72 : base;
  }

  function launchStuckBalls() {
    let launched = false;
    const speed = getBaseBallSpeed();
    balls.forEach(b => {
      if (b.stuck) {
        b.stuck = false;
        const angle = -Math.PI / 2 + (Math.random() * 0.5 - 0.25);
        b.vx = Math.cos(angle) * speed;
        b.vy = Math.sin(angle) * speed;
        launched = true;
      }
    });
    if (launched) playBeep(520, 0.06, 'triangle');
  }

  function buildStage(stageNum) {
    bricks = [];
    powerups = [];
    const cols = 9;
    const padX = 12;
    const padTop = 20;
    const gap = 3;
    const bw = (CW - padX * 2 - gap * (cols - 1)) / cols;
    const bh = 16;

    const pattern = (stageNum - 1) % 4;
    const rows = pattern === 2 ? 6 : 5;

    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        let include = true;
        let hp = 1;
        if (pattern === 0) {
          hp = r === 0 ? 2 : 1;
          if (stageNum > 4 && r === 1) hp = 2;
        } else if (pattern === 1) {
          include = (c >= r && c < cols - r) || r === rows - 1;
          hp = r === 0 || r === rows - 1 ? 2 : 1;
        } else if (pattern === 2) {
          include = (r + c) % 2 === 0 || r === 0;
          hp = r === 0 ? 3 : (r < 3 ? 2 : 1);
        } else {
          include = !(r === 2 && (c === 1 || c === cols - 2));
          hp = (r === 0 || c === 0 || c === cols - 1) ? 2 : (r === 2 && c === 4 ? 3 : 1);
        }
        if (!include) continue;
        bricks.push({
          x: padX + c * (bw + gap),
          y: padTop + r * (bh + gap),
          w: bw, h: bh, hp, maxHp: hp,
          colorIdx: (r + c) % 4,
          label: CELL_LABELS[(r * cols + c) % CELL_LABELS.length],
        });
      }
    }
  }

  function maybeSpawnPowerup(x, y) {
    if (Math.random() > 0.22) return;
    const types = [
      { code: 'W', color: '#2563eb', label: '패들 확장!' },
      { code: 'M', color: '#16a34a', label: '멀티볼!' },
      { code: 'P', color: '#ea580c', label: '관통볼!' },
      { code: 'S', color: '#7c3aed', label: '슬로우!' },
      { code: '+1', color: '#e11d48', label: '라이프 +1!' },
    ];
    const pick = types[Math.floor(Math.random() * types.length)];
    powerups.push({ x, y, w: 22, h: 14, vy: 85, ...pick });
  }

  function applyPowerup(pu) {
    playBeep(760, 0.09, 'sine', 0.08);
    spawnPopup(pu.x, pu.y - 6, pu.label, pu.color);
    if (pu.code === 'W') {
      paddle.wideTimer = 10;
      paddle.w = 104;
      paddle.x = Math.min(paddle.x, CW - paddle.w);
    } else if (pu.code === 'M') {
      const source = balls[0] || makeBall(paddle.x + paddle.w / 2, paddle.y - 8, 130, -180, false);
      if (balls.length < 6) {
        const spd = getBaseBallSpeed();
        balls.push(makeBall(source.x, source.y, spd * 0.55, -spd * 0.83, false));
        balls.push(makeBall(source.x, source.y, -spd * 0.55, -spd * 0.83, false));
      }
    } else if (pu.code === 'P') {
      pierceTimer = 7;
    } else if (pu.code === 'S') {
      slowTimer = 8;
      balls.forEach(b => { b.vx *= 0.78; b.vy *= 0.78; });
    } else if (pu.code === '+1') {
      lives = Math.min(5, lives + 1);
    }
    updateHUD();
  }

  function initBreaker() {
    stage = 1;
    lives = 3;
    paddle.w = paddle.baseW;
    paddle.x = (CW - paddle.w) / 2;
    paddle.wideTimer = 0;
    pierceTimer = 0;
    slowTimer = 0;
    buildStage(stage);
    resetBallOnPaddle();
  }

  function nextStage() {
    stage += 1;
    paddle.wideTimer = 0;
    paddle.w = paddle.baseW;
    pierceTimer = 0;
    slowTimer = 0;
    buildStage(stage);
    resetBallOnPaddle();
    gameState = 'playing';
    hideOverlay();
    updateHUD();
  }

  function updateBreaker(dt) {
    if (paddle.wideTimer > 0) {
      paddle.wideTimer -= dt;
      if (paddle.wideTimer <= 0) { paddle.w = paddle.baseW; updateHUD(); }
    }
    if (paddle.bounce > 0) paddle.bounce = Math.max(0, paddle.bounce - dt * 6);
    if (pierceTimer > 0) { pierceTimer -= dt; if (pierceTimer <= 0) updateHUD(); }
    if (slowTimer > 0) { slowTimer -= dt; if (slowTimer <= 0) updateHUD(); }

    if (keys.left) paddle.x -= paddle.speed * dt;
    if (keys.right) paddle.x += paddle.speed * dt;
    paddle.x = Math.max(2, Math.min(CW - paddle.w - 2, paddle.x));

    const remainingBalls = [];
    for (const b of balls) {
      if (b.squash > 0) b.squash = Math.max(0, b.squash - dt * 7);
      if (b.stuck) {
        b.x = paddle.x + paddle.w / 2;
        b.y = paddle.y - 11;
        b.rot = 0;
        remainingBalls.push(b);
        continue;
      }

      b.x += b.vx * dt;
      b.y += b.vy * dt;
      b.rot += (b.vx >= 0 ? 1 : -1) * Math.min(10, Math.hypot(b.vx, b.vy) * 0.025) * dt;

      if (b.x - b.r < 0) { b.x = b.r; b.vx = Math.abs(b.vx); b.squash = 1; playBeep(330, 0.04); }
      else if (b.x + b.r > CW) { b.x = CW - b.r; b.vx = -Math.abs(b.vx); b.squash = 1; playBeep(330, 0.04); }
      if (b.y - b.r < 0) { b.y = b.r; b.vy = Math.abs(b.vy); b.squash = 1; playBeep(360, 0.04); }

      if (
        b.vy > 0 &&
        b.y + b.r >= paddle.y && b.y - b.r <= paddle.y + paddle.h &&
        b.x >= paddle.x - 4 && b.x <= paddle.x + paddle.w + 4
      ) {
        const hitPos = (b.x - (paddle.x + paddle.w / 2)) / (paddle.w / 2);
        const clamped = Math.max(-0.9, Math.min(0.9, hitPos));
        const angle = -Math.PI / 2 + clamped * (Math.PI / 3);
        const spd = getBaseBallSpeed();
        b.vx = Math.cos(angle) * spd;
        b.vy = Math.sin(angle) * spd;
        b.y = paddle.y - b.r - 0.5;
        b.squash = 1.2;
        paddle.bounce = 1;
        combo = 0;
        playBeep(440, 0.05, 'triangle');
      }

      for (let i = bricks.length - 1; i >= 0; i--) {
        const br = bricks[i];
        if (b.x + b.r > br.x && b.x - b.r < br.x + br.w && b.y + b.r > br.y && b.y - b.r < br.y + br.h) {
          if (pierceTimer <= 0) {
            const ol = b.x + b.r - br.x;
            const or = br.x + br.w - (b.x - b.r);
            const ot = b.y + b.r - br.y;
            const ob = br.y + br.h - (b.y - b.r);
            const minO = Math.min(ol, or, ot, ob);
            if (minO === ol || minO === or) b.vx = -b.vx;
            else b.vy = -b.vy;
          }
          br.hp -= 1;
          b.squash = 1.1;
          combo += 1;
          const bColor = THEMES[currentThemeKey].bricks[br.colorIdx];
          if (br.hp <= 0) {
            bricks.splice(i, 1);
            const pts = 50 + Math.min(combo - 1, 8) * 15;
            addScore(pts, br.x + br.w / 2, br.y + br.h / 2);
            spawnParticles(br.x + br.w / 2, br.y + br.h / 2, bColor, 9);
            maybeSpawnPowerup(br.x + br.w / 2, br.y + br.h / 2);
            playBeep(500 + Math.min(combo, 10) * 45, 0.055);
          } else {
            spawnParticles(b.x, b.y, bColor, 4);
            playBeep(280, 0.04, 'sawtooth', 0.04);
          }
          if (pierceTimer <= 0) break;
        }
      }

      if (b.y - b.r <= CH + 6) remainingBalls.push(b);
    }

    balls = remainingBalls;
    if (balls.length === 0) {
      lives -= 1;
      shakeTime = 0.22;
      playBeep(150, 0.18, 'sawtooth', 0.08);
      updateHUD();
      if (lives <= 0) triggerGameOver(` · Stage ${stage}`);
      else resetBallOnPaddle();
    }

    if (bricks.length === 0 && gameState === 'playing') {
      gameState = 'stageclear';
      playBeep(660, 0.08, 'triangle');
      setTimeout(() => playBeep(880, 0.14, 'triangle'), 90);
      showOverlay(
        `STAGE ${stage} CLEAR!`,
        '다음 분기 실적 달성!',
        `현재 점수: <strong>${score.toLocaleString()}</strong><br/>Stage ${stage + 1}로 이동합니다.`,
        `Stage ${stage + 1} 시작`
      );
    }

    for (let i = powerups.length - 1; i >= 0; i--) {
      const pu = powerups[i];
      pu.y += pu.vy * dt;
      if (
        pu.x + pu.w / 2 >= paddle.x && pu.x - pu.w / 2 <= paddle.x + paddle.w &&
        pu.y + pu.h / 2 >= paddle.y && pu.y - pu.h / 2 <= paddle.y + paddle.h
      ) {
        applyPowerup(pu);
        powerups.splice(i, 1);
      } else if (pu.y > CH + 20) {
        powerups.splice(i, 1);
      }
    }
  }

  function renderBreaker(theme) {
    for (const br of bricks) {
      ctx.fillStyle = theme.bricks[br.colorIdx];
      ctx.fillRect(br.x, br.y, br.w, br.h);
      if (br.hp > 1) {
        ctx.fillStyle = 'rgba(0,0,0,0.18)';
        ctx.fillRect(br.x, br.y + br.h - 3, br.w, 3);
        ctx.strokeStyle = br.hp === 3 ? '#111827' : 'rgba(255,255,255,0.65)';
        ctx.lineWidth = 1.2;
        ctx.strokeRect(br.x + 0.6, br.y + 0.6, br.w - 1.2, br.h - 1.2);
      } else {
        ctx.strokeStyle = theme.brickBorder;
        ctx.lineWidth = 0.8;
        ctx.strokeRect(br.x, br.y, br.w, br.h);
      }
      ctx.fillStyle = theme.brickText;
      ctx.font = 'bold 8px "Segoe UI", sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(br.hp > 1 ? `${br.label}${br.hp}` : br.label, br.x + br.w / 2, br.y + br.h / 2 + 0.5);
    }

    for (const pu of powerups) {
      ctx.fillStyle = pu.color;
      ctx.beginPath();
      ctx.roundRect(pu.x - pu.w / 2, pu.y - pu.h / 2, pu.w, pu.h, 3);
      ctx.fill();
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 9px "Segoe UI", sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(pu.code, pu.x, pu.y + 0.5);
    }

    const pyOff = Math.sin(paddle.bounce * Math.PI) * 3;
    ctx.fillStyle = theme.paddle;
    ctx.beginPath();
    ctx.roundRect(paddle.x - pyOff * 0.6, paddle.y + pyOff, paddle.w + pyOff * 1.2, paddle.h, 5);
    ctx.fill();
    ctx.fillStyle = CHAR_ACCENTS[currentChar] || theme.paddleHighlight;
    ctx.fillRect(paddle.x + 6, paddle.y + 2 + pyOff, paddle.w - 12, 3);

    for (const b of balls) {
      if (b.stuck) {
        // Cute excited idle hop on top of the paddle before launching!
        const hop = Math.abs(Math.sin(animClock * 6.5)) * 3.5;
        const tilt = Math.sin(animClock * 6.5) * 0.12;
        const sq = Math.cos(animClock * 13) * 0.06;
        drawAnimatedSprite(b.x, paddle.y + 1 + pyOff, 24, currentChar, {
          anchorBottom: true,
          hopY: hop,
          rot: tilt,
          sx: 1 + sq,
          sy: 1 - sq,
          flipX: Math.sin(animClock * 3.25) < 0,
        });
      } else {
        const sq = b.squash * 0.22;
        drawAnimatedSprite(b.x, b.y, 23, currentChar, {
          rot: b.rot,
          sx: 1 + sq,
          sy: 1 - sq,
          glowColor: pierceTimer > 0 ? 'rgba(251, 113, 133, 0.34)' : null,
          sparkle: pierceTimer > 0,
        });
      }
    }
  }

  // =========================================================================
  // 4B. GAME 2: SHEET RUNNER (JUMP RUNNER WITH DOUBLE JUMP)
  // =========================================================================
  const GROUND_Y = CH - 30;
  const runner = {
    x: 56, y: GROUND_Y - 30, w: 22, h: 30,
    vy: 0, jumpsLeft: 2, speed: 200,
    spawnTimer: 0.9, coinTimer: 1.4, distAcc: 0,
    obstacles: [], coins: [], groundOffset: 0,
    landSquash: 0, flipAngle: 0, dustTimer: 0, wasAir: false, runPhase: 0,
  };

  function initRunner() {
    runner.y = GROUND_Y - runner.h;
    runner.vy = 0;
    runner.jumpsLeft = 2;
    runner.speed = 205;
    runner.spawnTimer = 0.8;
    runner.coinTimer = 1.2;
    runner.distAcc = 0;
    runner.obstacles = [];
    runner.coins = [];
    runner.landSquash = 0;
    runner.flipAngle = 0;
    runner.dustTimer = 0;
    runner.wasAir = false;
    runner.runPhase = 0;
  }

  function runnerJump() {
    if (runner.jumpsLeft > 0) {
      const isDouble = runner.jumpsLeft === 1;
      runner.vy = isDouble ? -340 : -385;
      runner.jumpsLeft -= 1;
      if (isDouble) runner.flipAngle = 0.01; // trigger 360 front-flip!
      spawnDust(runner.x + runner.w / 2, runner.y + runner.h, isDouble ? 5 : 4);
      playBeep(isDouble ? 660 : 480, 0.06, 'triangle');
      updateHUD();
    }
  }

  function updateRunner(dt) {
    runner.speed = Math.min(400, runner.speed + dt * 7);
    runner.groundOffset = (runner.groundOffset + runner.speed * dt) % 38;
    runner.runPhase += dt * (runner.speed * 0.065);
    if (runner.landSquash > 0) runner.landSquash = Math.max(0, runner.landSquash - dt * 7);

    runner.distAcc += dt * 15;
    if (runner.distAcc >= 1) {
      const add = Math.floor(runner.distAcc);
      runner.distAcc -= add;
      score += add;
      updateBestScore();
      updateHUD();
    }

    // Physics
    const gravity = keys.down ? 2100 : 1120;
    runner.vy += gravity * dt;
    runner.y += runner.vy * dt;
    const isAir = runner.y < GROUND_Y - runner.h - 1;

    if (isAir) {
      if (runner.flipAngle > 0) {
        runner.flipAngle += dt * 15;
        if (runner.flipAngle >= Math.PI * 2) runner.flipAngle = 0;
      }
      runner.wasAir = true;
    } else {
      runner.y = GROUND_Y - runner.h;
      runner.vy = 0;
      runner.flipAngle = 0;
      if (runner.wasAir) {
        runner.landSquash = 1;
        spawnDust(runner.x + runner.w / 2, GROUND_Y, 4);
        runner.wasAir = false;
      }
      if (runner.jumpsLeft !== 2) {
        runner.jumpsLeft = 2;
        updateHUD();
      }
      // Periodic running footstep dust puffs
      runner.dustTimer -= dt;
      if (runner.dustTimer <= 0) {
        spawnDust(runner.x + 6, GROUND_Y - 1, 1);
        runner.dustTimer = 0.22;
      }
    }

    // Spawn obstacles
    runner.spawnTimer -= dt;
    if (runner.spawnTimer <= 0) {
      const isFlying = runner.speed > 245 && Math.random() < 0.28;
      const w = isFlying ? 32 : (24 + Math.floor(Math.random() * 14));
      const h = isFlying ? 16 : (22 + Math.floor(Math.random() * 20));
      const y = isFlying ? (GROUND_Y - 56 - Math.random() * 26) : (GROUND_Y - h);
      runner.obstacles.push({
        x: CW + 12, y, w, h,
        label: ERR_LABELS[Math.floor(Math.random() * ERR_LABELS.length)],
        flying: isFlying,
      });
      const minGap = Math.max(0.58, 1.25 - (runner.speed - 200) * 0.0024);
      runner.spawnTimer = minGap + Math.random() * 0.55;
    }

    // Spawn collectible bonus cells
    runner.coinTimer -= dt;
    if (runner.coinTimer <= 0) {
      runner.coins.push({
        x: CW + 16,
        y: GROUND_Y - 40 - Math.random() * 68,
        r: 7,
      });
      runner.coinTimer = 1.6 + Math.random() * 1.4;
    }

    // Update obstacles
    for (let i = runner.obstacles.length - 1; i >= 0; i--) {
      const ob = runner.obstacles[i];
      ob.x -= runner.speed * dt;
      if (
        runner.x + 3 < ob.x + ob.w - 3 &&
        runner.x + runner.w - 3 > ob.x + 3 &&
        runner.y + 3 < ob.y + ob.h - 3 &&
        runner.y + runner.h - 2 > ob.y + 3
      ) {
        spawnParticles(runner.x + runner.w / 2, runner.y + runner.h / 2, THEMES[currentThemeKey].danger, 14);
        triggerGameOver(` · 속도 ${(runner.speed / 200).toFixed(1)}x`);
        return;
      }
      if (ob.x + ob.w < -20) runner.obstacles.splice(i, 1);
    }

    // Update coins
    for (let i = runner.coins.length - 1; i >= 0; i--) {
      const cn = runner.coins[i];
      cn.x -= runner.speed * dt;
      const dx = (runner.x + runner.w / 2) - cn.x;
      const dy = (runner.y + runner.h / 2) - cn.y;
      if (dx * dx + dy * dy < 19 * 19) {
        addScore(50, cn.x, cn.y - 8);
        spawnParticles(cn.x, cn.y, THEMES[currentThemeKey].gold, 7);
        playBeep(820, 0.07, 'sine', 0.07);
        runner.coins.splice(i, 1);
      } else if (cn.x < -15) {
        runner.coins.splice(i, 1);
      }
    }
  }

  function renderRunner(theme) {
    // Ground line
    ctx.strokeStyle = theme.paddle;
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(0, GROUND_Y);
    ctx.lineTo(CW, GROUND_Y);
    ctx.stroke();

    // Moving ground ticks
    ctx.strokeStyle = theme.grid;
    ctx.lineWidth = 1;
    for (let x = -runner.groundOffset; x < CW; x += 38) {
      ctx.beginPath();
      ctx.moveTo(x, GROUND_Y + 4);
      ctx.lineTo(x + 12, GROUND_Y + 4);
      ctx.stroke();
    }

    // Coins (cute star candy)
    for (const cn of runner.coins) {
      ctx.fillStyle = theme.gold;
      ctx.beginPath();
      ctx.arc(cn.x, cn.y, cn.r, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = '#fff';
      ctx.font = 'bold 9px sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText('★', cn.x, cn.y + 0.5);
    }

    // Obstacles
    for (const ob of runner.obstacles) {
      ctx.fillStyle = ob.flying ? theme.accent : theme.danger;
      ctx.beginPath();
      ctx.roundRect(ob.x, ob.y, ob.w, ob.h, 3);
      ctx.fill();
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 8px "Segoe UI", sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(ob.label, ob.x + ob.w / 2, ob.y + ob.h / 2 + 0.5);
    }

    // Player character (animated real sprite with stride, hop, squash/stretch, double-jump flip!)
    const footX = runner.x + runner.w / 2;
    const footY = runner.y + runner.h;
    const heightAbove = Math.max(0, GROUND_Y - footY);
    const isAir = heightAbove > 2;
    const shadowScale = Math.max(0.32, 1 - heightAbove / 140);

    let sx = 1, sy = 1, rot = 0, skewX = 0, hopY = 0, flipX = false;
    if (gameState === 'gameover') {
      sx = 1.12; sy = 0.88; rot = -0.22;
    } else if (isAir) {
      if (runner.vy < 0) { sx = 0.88; sy = 1.15; rot = -0.1; }
      else { sx = 1.07; sy = 0.93; rot = 0.1; }
      if (runner.flipAngle > 0) rot = runner.flipAngle;
    } else {
      const phase = runner.runPhase;
      hopY = Math.abs(Math.sin(phase)) * 5.5;
      rot = Math.sin(phase) * 0.13;
      skewX = Math.sin(phase) * 0.08;
      // Flip every stride so left/right foot visibly alternates stepping!
      flipX = Math.floor(phase / Math.PI) % 2 === 1;
      const runSq = Math.cos(phase * 2) * 0.07;
      const landSq = runner.landSquash * 0.24;
      sx = 1 + runSq + landSq;
      sy = 1 - runSq - landSq * 0.85;
    }

    drawAnimatedSprite(footX, footY + 1, currentChar === 'usagi' ? 42 : 36, currentChar, {
      anchorBottom: true,
      sx, sy, rot, skewX, hopY, flipX,
      shadowY: GROUND_Y + 1,
      shadowScale,
      shake: gameState === 'gameover' ? 3 : 0,
      shock: gameState === 'gameover',
      sparkle: runner.flipAngle > 0,
    });
  }

  // =========================================================================
  // 4C. GAME 3: CELL SNAKE
  // =========================================================================
  const SNAKE_CELL = 20;
  const SNAKE_COLS = Math.floor(CW / SNAKE_CELL); // 19
  const SNAKE_ROWS = Math.floor(CH / SNAKE_CELL); // 12
  const SNAKE_OX = Math.floor((CW - SNAKE_COLS * SNAKE_CELL) / 2);
  const SNAKE_OY = Math.floor((CH - SNAKE_ROWS * SNAKE_CELL) / 2);

  const snake = {
    body: [],
    dir: { x: 1, y: 0 },
    queue: [],
    food: { x: 14, y: 7, label: 'SUM', bonus: false },
    stepTimer: 0,
    stepInterval: 0.135,
  };

  function spawnSnakeFood() {
    let tries = 0;
    while (tries < 120) {
      const fx = Math.floor(Math.random() * SNAKE_COLS);
      const fy = Math.floor(Math.random() * SNAKE_ROWS);
      if (!snake.body.some(seg => seg.x === fx && seg.y === fy)) {
        snake.food = {
          x: fx, y: fy,
          label: CELL_LABELS[Math.floor(Math.random() * CELL_LABELS.length)],
          bonus: Math.random() < 0.18,
        };
        return;
      }
      tries += 1;
    }
  }

  function initSnake() {
    snake.body = [
      { x: 6, y: 7 },
      { x: 5, y: 7 },
      { x: 4, y: 7 },
    ];
    snake.dir = { x: 1, y: 0 };
    snake.queue = [];
    snake.stepTimer = 0;
    snake.stepInterval = 0.135;
    spawnSnakeFood();
  }

  function queueSnakeDir(nx, ny) {
    const last = snake.queue.length ? snake.queue[snake.queue.length - 1] : snake.dir;
    if (last.x + nx === 0 && last.y + ny === 0) return;
    if (last.x === nx && last.y === ny) return;
    if (snake.queue.length < 2) snake.queue.push({ x: nx, y: ny });
  }

  function updateSnake(dt) {
    snake.stepTimer += dt;
    if (snake.stepTimer < snake.stepInterval) return;
    snake.stepTimer -= snake.stepInterval;

    if (snake.queue.length) snake.dir = snake.queue.shift();
    const head = snake.body[0];
    const next = { x: head.x + snake.dir.x, y: head.y + snake.dir.y };

    // Wall or self collision
    if (
      next.x < 0 || next.x >= SNAKE_COLS ||
      next.y < 0 || next.y >= SNAKE_ROWS ||
      snake.body.some(seg => seg.x === next.x && seg.y === next.y)
    ) {
      spawnParticles(SNAKE_OX + head.x * SNAKE_CELL + 8, SNAKE_OY + head.y * SNAKE_CELL + 8, THEMES[currentThemeKey].danger, 14);
      triggerGameOver(` · 길이 ${snake.body.length}`);
      return;
    }

    snake.body.unshift(next);
    if (next.x === snake.food.x && next.y === snake.food.y) {
      const pts = snake.food.bonus ? 150 : 50;
      const px = SNAKE_OX + next.x * SNAKE_CELL + SNAKE_CELL / 2;
      const py = SNAKE_OY + next.y * SNAKE_CELL + SNAKE_CELL / 2;
      addScore(pts, px, py);
      spawnParticles(px, py, snake.food.bonus ? THEMES[currentThemeKey].gold : THEMES[currentThemeKey].paddle, 9);
      playBeep(snake.food.bonus ? 860 : 620, 0.06, 'triangle');
      snake.stepInterval = Math.max(0.068, 0.135 - (snake.body.length - 3) * 0.0025);
      spawnSnakeFood();
    } else {
      snake.body.pop();
    }
    updateHUD();
  }

  function renderSnake(theme) {
    // Border frame
    ctx.strokeStyle = theme.paddle;
    ctx.lineWidth = 1;
    ctx.strokeRect(SNAKE_OX - 1, SNAKE_OY - 1, SNAKE_COLS * SNAKE_CELL + 2, SNAKE_ROWS * SNAKE_CELL + 2);

    // Food cell
    const fx = SNAKE_OX + snake.food.x * SNAKE_CELL;
    const fy = SNAKE_OY + snake.food.y * SNAKE_CELL;
    ctx.fillStyle = snake.food.bonus ? theme.gold : theme.danger;
    ctx.beginPath();
    ctx.roundRect(fx + 1, fy + 1, SNAKE_CELL - 2, SNAKE_CELL - 2, 3);
    ctx.fill();
    ctx.fillStyle = '#fff';
    ctx.font = 'bold 7px sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(snake.food.bonus ? '★' : '+', fx + SNAKE_CELL / 2, fy + SNAKE_CELL / 2 + 0.5);

    // Snake body (Chiikawa friends parade!)
    const friendOrder = currentChar === 'chiikawa'
      ? ['chiikawa', 'hachiware', 'usagi']
      : currentChar === 'hachiware'
        ? ['hachiware', 'chiikawa', 'usagi']
        : ['usagi', 'chiikawa', 'hachiware'];

    for (let idx = snake.body.length - 1; idx >= 0; idx--) {
      const seg = snake.body[idx];
      const cx = SNAKE_OX + seg.x * SNAKE_CELL + SNAKE_CELL / 2;
      const cy = SNAKE_OY + seg.y * SNAKE_CELL + SNAKE_CELL / 2;
      const phase = animClock * 11 - idx * 0.85;
      const hop = Math.abs(Math.sin(phase)) * 3;
      const tilt = Math.sin(phase) * 0.14;
      const sq = Math.cos(phase * 2) * 0.06;

      // Determine horizontal facing from direction to the segment ahead
      let dx = snake.dir.x;
      if (idx > 0) dx = snake.body[idx - 1].x - seg.x;
      const flipX = dx < 0 ? true : (dx > 0 ? false : (Math.floor(phase / Math.PI) % 2 === 1));

      if (idx === 0) {
        drawAnimatedSprite(cx, cy + 1, 24, currentChar, {
          hopY: hop,
          rot: tilt,
          sx: 1 + sq,
          sy: 1 - sq,
          flipX,
          shake: gameState === 'gameover' ? 3 : 0,
          shock: gameState === 'gameover',
        });
      } else {
        const friend = friendOrder[idx % friendOrder.length];
        drawAnimatedSprite(cx, cy + 1, 20, friend, {
          hopY: hop,
          rot: tilt,
          sx: 1 + sq,
          sy: 1 - sq,
          flipX,
        });
      }
    }
  }

  // =========================================================================
  // 4D. GAME 4: DATA DODGE (BULLET HELL / DODGE)
  // =========================================================================
  const dodge = {
    x: CW / 2, y: CH / 2, prevX: CW / 2, prevY: CH / 2,
    r: 6, speed: 220, facing: 1, moveSpeed: 0, runPhase: 0,
    bulletScale: Number(localStorage.getItem('excel_arcade_goblin_scale') || 1.0),
    bullets: [], spawnTimer: 0.4, elapsed: 0, wave: 1,
    scoreAcc: 0,
  };

  function initDodge() {
    dodge.x = CW / 2;
    dodge.y = CH / 2;
    dodge.prevX = dodge.x;
    dodge.prevY = dodge.y;
    dodge.facing = 1;
    dodge.moveSpeed = 0;
    dodge.runPhase = 0;
    dodge.bullets = [];
    dodge.spawnTimer = 0.35;
    dodge.elapsed = 0;
    dodge.wave = 1;
    dodge.scoreAcc = 0;
  }

  function spawnDodgeBullet() {
    const side = Math.floor(Math.random() * 4);
    const margin = Math.round(14 * dodge.bulletScale);
    let bx, by;
    if (side === 0) { bx = Math.random() * CW; by = -margin; }
    else if (side === 1) { bx = CW + margin; by = Math.random() * CH; }
    else if (side === 2) { bx = Math.random() * CW; by = CH + margin; }
    else { bx = -margin; by = Math.random() * CH; }

    // Aim roughly toward player with slight spread
    const aimAngle = Math.atan2(dodge.y - by, dodge.x - bx) + (Math.random() - 0.5) * 0.42;
    const spd = 88 + Math.random() * 68 + dodge.wave * 11;
    const isBig = Math.random() < 0.2;
    dodge.bullets.push({
      x: bx, y: by,
      vx: Math.cos(aimAngle) * spd,
      vy: Math.sin(aimAngle) * spd,
      baseSize: isBig ? 22 : (15 + Math.random() * 4),
      rot: (Math.random() - 0.5) * 0.6,
      spin: (Math.random() < 0.5 ? -1 : 1) * (2.2 + Math.random() * 3.5),
      fast: spd > 155,
    });
  }

  function updateDodge(dt) {
    dodge.elapsed += dt;
    dodge.wave = 1 + Math.floor(dodge.elapsed / 8);

    dodge.scoreAcc += dt * 20;
    if (dodge.scoreAcc >= 1) {
      const add = Math.floor(dodge.scoreAcc);
      dodge.scoreAcc -= add;
      score += add;
      updateBestScore();
      updateHUD();
    }

    // Keyboard movement
    let dx = 0, dy = 0;
    if (keys.left) dx -= 1;
    if (keys.right) dx += 1;
    if (keys.up) dy -= 1;
    if (keys.down) dy += 1;
    if (dx !== 0 && dy !== 0) { dx *= 0.707; dy *= 0.707; }
    dodge.x = Math.max(dodge.r + 2, Math.min(CW - dodge.r - 2, dodge.x + dx * dodge.speed * dt));
    dodge.y = Math.max(dodge.r + 2, Math.min(CH - dodge.r - 2, dodge.y + dy * dodge.speed * dt));

    // Track velocity for lively running lean & alternating stride (works for both mouse & keyboard!)
    const vx = (dodge.x - dodge.prevX) / Math.max(0.001, dt);
    const vy = (dodge.y - dodge.prevY) / Math.max(0.001, dt);
    dodge.moveSpeed = dodge.moveSpeed * 0.65 + Math.hypot(vx, vy) * 0.35;
    if (Math.abs(vx) > 25) dodge.facing = vx > 0 ? 1 : -1;
    if (dodge.moveSpeed > 20) dodge.runPhase += dt * Math.min(20, 8 + dodge.moveSpeed * 0.04);
    dodge.prevX = dodge.x;
    dodge.prevY = dodge.y;

    // Spawn bullets
    dodge.spawnTimer -= dt;
    if (dodge.spawnTimer <= 0) {
      const burst = dodge.wave >= 4 && Math.random() < 0.35 ? 2 : 1;
      for (let i = 0; i < burst; i++) spawnDodgeBullet();
      dodge.spawnTimer = Math.max(0.11, 0.36 - dodge.wave * 0.032);
    }

    // Update bullets & collision
    for (let i = dodge.bullets.length - 1; i >= 0; i--) {
      const b = dodge.bullets[i];
      b.x += b.vx * dt;
      b.y += b.vy * dt;
      b.rot += b.spin * dt;

      const curSize = b.baseSize * dodge.bulletScale;
      const bulletHitR = curSize * 0.34;
      const distSq = (b.x - dodge.x) ** 2 + (b.y - dodge.y) ** 2;
      const hitR = bulletHitR + dodge.r - 1;
      if (distSq < hitR * hitR) {
        spawnParticles(dodge.x, dodge.y, '#84cc16', 16);
        triggerGameOver(` · 생존 ${dodge.elapsed.toFixed(1)}초`);
        return;
      }

      const bound = curSize + 24;
      if (b.x < -bound || b.x > CW + bound || b.y < -bound || b.y > CH + bound) {
        dodge.bullets.splice(i, 1);
      }
    }
  }

  function renderDodge(theme) {
    // Bullets (cute spinning goblin sprites scaled by dodge.bulletScale!)
    for (const b of dodge.bullets) {
      const drawH = b.baseSize * dodge.bulletScale;
      ctx.save();
      ctx.translate(b.x, b.y);
      ctx.rotate(b.rot);
      if (GOBLIN_SPRITE.complete && GOBLIN_SPRITE.naturalWidth > 0) {
        const aspect = GOBLIN_SPRITE.naturalWidth / GOBLIN_SPRITE.naturalHeight;
        const drawW = drawH * aspect;
        ctx.drawImage(GOBLIN_SPRITE, -drawW / 2, -drawH / 2, drawW, drawH);
      } else {
        ctx.fillStyle = '#a3e635';
        ctx.beginPath();
        ctx.arc(0, 0, drawH * 0.4, 0, Math.PI * 2);
        ctx.fill();
      }
      ctx.restore();
    }

    // Player cursor (animated real sprite with run bounce, lean, breathing idle, and panic sweat!)
    const nearDanger = dodge.bullets.some(b => ((b.x - dodge.x) ** 2 + (b.y - dodge.y) ** 2) < 38 * 38);
    const isMoving = dodge.moveSpeed > 22 && gameState === 'playing';
    let sx = 1, sy = 1, rot = 0, skewX = 0, hopY = 0;
    let flipX = dodge.facing < 0;

    if (isMoving) {
      hopY = Math.abs(Math.sin(dodge.runPhase)) * 4;
      rot = dodge.facing * 0.1 + Math.sin(dodge.runPhase) * 0.1;
      skewX = dodge.facing * 0.06;
      const sq = Math.cos(dodge.runPhase * 2) * 0.07;
      sx = 1 + sq; sy = 1 - sq;
      flipX = (Math.floor(dodge.runPhase / Math.PI) % 2 === 1) ? !flipX : flipX;
    } else {
      // Gentle plushie breathing squish while idle
      const breath = Math.sin(animClock * 4.5) * 0.05;
      sx = 1 + breath; sy = 1 - breath;
    }

    drawAnimatedSprite(dodge.x, dodge.y, currentChar === 'usagi' ? 35 : 30, currentChar, {
      sx, sy, rot, skewX, hopY, flipX,
      shadowY: dodge.y + 13,
      shadowScale: isMoving ? 0.85 : 1,
      shake: (gameState === 'gameover' || nearDanger) ? 2.6 : 0,
      sweat: nearDanger && gameState === 'playing',
      shock: gameState === 'gameover',
    });
  }

  // =========================================================================
  // 4E. GAME 5: CELL JUMP (DOODLE JUMP)
  // =========================================================================
  const doodle = {
    x: CW / 2, y: CH - 55, vx: 0, vy: 0,
    w: 28, h: 34, facing: 1,
    bounceSquash: 0, boostTimer: 0,
    heightPx: 0, bonusScore: 0,
    platforms: [], coins: [], goblins: [],
    highestPlatY: CH, lastSolidY: CH, lastSolidX: CW / 2,
  };

  function spawnDoodlePlatform(y) {
    const pw = 62;
    const alt = Math.floor(doodle.heightPx / 15);

    // ALWAYS spawn a guaranteed reachable SOLID platform at every row!
    // (Fragile platforms are ONLY added as optional extra decoys off to the side.)
    let type = 'normal';
    const roll = Math.random();
    if (roll < Math.min(0.24, 0.06 + alt * 0.0014)) {
      type = 'moving';
    } else if (roll > 0.87) {
      type = 'spring';
    }

    // Keep consecutive solid platforms comfortably reachable WITHOUT requiring screen wrap-around
    const minX = 10;
    const maxX = CW - pw - 10;
    const minCenter = minX + pw / 2;
    const maxCenter = maxX + pw / 2;
    const step = 36 + Math.random() * 88; // 36..124px horizontal shift
    let dir = Math.random() < 0.5 ? -1 : 1;
    let center = doodle.lastSolidX + dir * step;
    if (center < minCenter || center > maxCenter) {
      center = doodle.lastSolidX - dir * step;
    }
    center = Math.max(minCenter, Math.min(maxCenter, center));
    const px = center - pw / 2;

    doodle.lastSolidY = y;
    doodle.lastSolidX = center;

    doodle.platforms.push({
      x: px, y, w: pw, h: 9,
      type, broken: false,
      dir: Math.random() < 0.5 ? -1 : 1,
      spd: 36 + Math.random() * 40,
      springPop: 0,
    });

    // Optional extra fragile decoy platform on the opposite side (never blocks the real path!)
    if (alt > 5 && Math.random() < 0.16) {
      const decoyCenter = center < CW / 2
        ? Math.min(maxCenter, center + 110 + Math.random() * 60)
        : Math.max(minCenter, center - 110 - Math.random() * 60);
      if (Math.abs(decoyCenter - center) > pw + 18) {
        doodle.platforms.push({
          x: decoyCenter - pw / 2,
          y: y + (Math.random() - 0.5) * 14,
          w: pw - 4, h: 9,
          type: 'fragile', broken: false,
          dir: 1, spd: 0, springPop: 0,
        });
      }
    }

    if (Math.random() < 0.24) {
      doodle.coins.push({ x: px + pw / 2, y: y - 14, r: 6.5 });
    } else if (alt > 30 && type === 'normal' && Math.random() < 0.08) {
      doodle.goblins.push({
        x: px + pw / 2, y: y - 12,
        vx: (Math.random() < 0.5 ? -1 : 1) * 28,
        minX: Math.max(18, px - 20),
        maxX: Math.min(CW - 18, px + pw + 20),
        rot: 0,
      });
    }
  }

  function initDoodle() {
    doodle.x = CW / 2;
    doodle.y = CH - 52;
    doodle.vx = 0;
    doodle.vy = -380;
    doodle.facing = 1;
    doodle.bounceSquash = 0;
    doodle.boostTimer = 0;
    doodle.heightPx = 0;
    doodle.bonusScore = 0;
    doodle.platforms = [];
    doodle.coins = [];
    doodle.goblins = [];

    // Guaranteed safe starting platform
    doodle.platforms.push({ x: CW / 2 - 46, y: CH - 24, w: 92, h: 9, type: 'normal', broken: false, dir: 1, spd: 0, springPop: 0 });
    doodle.lastSolidY = CH - 24;
    doodle.lastSolidX = CW / 2;
    let y = CH - 58;
    while (y > -40) {
      spawnDoodlePlatform(y);
      y -= 30 + Math.random() * 11;
    }
    doodle.highestPlatY = y;
  }

  function updateDoodle(dt) {
    if (doodle.bounceSquash > 0) doodle.bounceSquash = Math.max(0, doodle.bounceSquash - dt * 6);
    if (doodle.boostTimer > 0) doodle.boostTimer -= dt;

    // Horizontal keyboard control
    const moveSpd = 260;
    if (keys.left) { doodle.vx = -moveSpd; doodle.facing = -1; }
    else if (keys.right) { doodle.vx = moveSpd; doodle.facing = 1; }
    else doodle.vx *= Math.pow(0.001, dt);

    doodle.x += doodle.vx * dt;
    // Classic Doodle Jump horizontal screen wrap-around!
    if (doodle.x < -16) doodle.x = CW + 16;
    if (doodle.x > CW + 16) doodle.x = -16;

    // Gravity
    doodle.vy += 820 * dt;
    doodle.y += doodle.vy * dt;

    // Moving platforms
    for (const pl of doodle.platforms) {
      if (pl.springPop > 0) pl.springPop = Math.max(0, pl.springPop - dt * 6);
      if (pl.broken) { pl.y += 220 * dt; continue; }
      if (pl.type === 'moving') {
        pl.x += pl.dir * pl.spd * dt;
        if (pl.x < 6) { pl.x = 6; pl.dir = 1; }
        if (pl.x + pl.w > CW - 6) { pl.x = CW - 6 - pl.w; pl.dir = -1; }
      }
    }

    // Platform bounce when falling
    if (doodle.vy > 0) {
      const footY = doodle.y;
      const prevFootY = doodle.y - doodle.vy * dt;
      for (const pl of doodle.platforms) {
        if (pl.broken) continue;
        if (
          doodle.x + 15 >= pl.x && doodle.x - 15 <= pl.x + pl.w &&
          prevFootY <= pl.y + 7 && footY >= pl.y - 2
        ) {
          if (pl.type === 'fragile') {
            pl.broken = true;
            spawnParticles(pl.x + pl.w / 2, pl.y + 4, '#c55a11', 6);
            playBeep(260, 0.05, 'sawtooth', 0.05);
          } else if (pl.type === 'spring') {
            doodle.vy = -640;
            doodle.boostTimer = 0.72;
            pl.springPop = 1;
            doodle.bounceSquash = 1.25;
            spawnParticles(doodle.x, pl.y, '#facc15', 10);
            spawnPopup(doodle.x, pl.y - 16, 'BOOST!', '#d97706');
            playBeep(760, 0.1, 'triangle', 0.08);
          } else {
            doodle.vy = -425;
            doodle.bounceSquash = 1;
            spawnDust(doodle.x, pl.y, 2);
            playBeep(460, 0.045, 'triangle');
          }
          if (!pl.broken) break;
        }
      }
    }

    // Scroll camera upward
    const threshold = CH * 0.42;
    if (doodle.y < threshold) {
      const shift = threshold - doodle.y;
      doodle.y = threshold;
      doodle.heightPx += shift;
      doodle.highestPlatY += shift;
      doodle.lastSolidY += shift;
      doodle.platforms.forEach(pl => { pl.y += shift; });
      doodle.coins.forEach(cn => { cn.y += shift; });
      doodle.goblins.forEach(gb => { gb.y += shift; });
      particles.forEach(p => { p.y += shift; });
      popups.forEach(pop => { pop.y += shift; });

      while (doodle.highestPlatY > -20) {
        doodle.highestPlatY -= 30 + Math.random() * 11;
        spawnDoodlePlatform(doodle.highestPlatY);
      }

      score = Math.floor(doodle.heightPx / 3) + doodle.bonusScore;
      updateBestScore();
      updateHUD();
    }

    // Coins
    for (let i = doodle.coins.length - 1; i >= 0; i--) {
      const cn = doodle.coins[i];
      if (Math.hypot(doodle.x - cn.x, (doodle.y - 18) - cn.y) < 20) {
        doodle.bonusScore += 50;
        addScore(50, cn.x, cn.y - 6);
        spawnParticles(cn.x, cn.y, '#facc15', 7);
        playBeep(820, 0.06, 'sine', 0.07);
        doodle.coins.splice(i, 1);
      } else if (cn.y > CH + 20) {
        doodle.coins.splice(i, 1);
      }
    }

    // Goblins (stomp from above to bounce!)
    for (let i = doodle.goblins.length - 1; i >= 0; i--) {
      const gb = doodle.goblins[i];
      gb.x += gb.vx * dt;
      gb.rot = Math.sin(animClock * 8 + i) * 0.18;
      if (gb.x < gb.minX || gb.x > gb.maxX) gb.vx = -gb.vx;

      const dist = Math.hypot(doodle.x - gb.x, (doodle.y - 16) - gb.y);
      if (dist < 18) {
        if (doodle.vy > 0 && doodle.y - 4 < gb.y + 4) {
          // Stomped!
          doodle.vy = -470;
          doodle.bounceSquash = 1.15;
          doodle.bonusScore += 100;
          addScore(100, gb.x, gb.y - 12);
          spawnParticles(gb.x, gb.y, '#84cc16', 10);
          playBeep(680, 0.08, 'triangle');
          doodle.goblins.splice(i, 1);
          continue;
        } else if (doodle.boostTimer <= 0) {
          triggerGameOver(` · 최고 고도 ${Math.floor(doodle.heightPx / 15)}m`);
          return;
        }
      }
      if (gb.y > CH + 30) doodle.goblins.splice(i, 1);
    }

    // Cull off-screen platforms
    doodle.platforms = doodle.platforms.filter(pl => pl.y < CH + 30);

    // Fall off bottom
    if (doodle.y - 40 > CH) {
      triggerGameOver(` · 최고 고도 ${Math.floor(doodle.heightPx / 15)}m`);
    }
  }

  function renderDoodle(theme) {
    // Platforms
    for (const pl of doodle.platforms) {
      ctx.save();
      if (pl.broken) ctx.globalAlpha = 0.45;
      ctx.fillStyle = pl.type === 'moving' ? theme.accent
        : pl.type === 'fragile' ? '#c55a11'
          : pl.type === 'spring' ? '#16a34a'
            : theme.paddle;
      ctx.beginPath();
      ctx.roundRect(pl.x, pl.y, pl.w, pl.h, 4);
      ctx.fill();
      ctx.fillStyle = 'rgba(255,255,255,0.35)';
      ctx.fillRect(pl.x + 5, pl.y + 1.5, pl.w - 10, 2);

      if (pl.type === 'fragile') {
        ctx.strokeStyle = 'rgba(255,255,255,0.7)';
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(pl.x + pl.w * 0.45, pl.y);
        ctx.lineTo(pl.x + pl.w * 0.55, pl.y + pl.h);
        ctx.stroke();
      } else if (pl.type === 'spring') {
        const sh = 5 + pl.springPop * 7;
        ctx.fillStyle = '#facc15';
        ctx.strokeStyle = '#92400e';
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.roundRect(pl.x + pl.w / 2 - 9, pl.y - sh, 18, sh, 2);
        ctx.fill(); ctx.stroke();
      }
      ctx.restore();
    }

    // Coins
    for (const cn of doodle.coins) {
      ctx.fillStyle = theme.gold;
      ctx.beginPath();
      ctx.arc(cn.x, cn.y, cn.r, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = '#fff';
      ctx.font = 'bold 9px sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText('★', cn.x, cn.y + 0.5);
    }

    // Goblins
    for (const gb of doodle.goblins) {
      ctx.save();
      ctx.translate(gb.x, gb.y);
      ctx.rotate(gb.rot);
      if (GOBLIN_SPRITE.complete && GOBLIN_SPRITE.naturalWidth > 0) {
        const aspect = GOBLIN_SPRITE.naturalWidth / GOBLIN_SPRITE.naturalHeight;
        ctx.drawImage(GOBLIN_SPRITE, -11 * aspect, -11, 22 * aspect, 22);
      }
      ctx.restore();
    }

    // Player (real animated Tenor GIF sprite sheet!)
    const sheetKey = `doodle_${currentChar}`;
    const sq = doodle.bounceSquash * 0.18;
    const stretch = doodle.vy < -260 ? 0.1 : 0;
    const sx = 1 + sq - stretch;
    const sy = 1 - sq + stretch;
    drawGifSheet(doodle.x, doodle.y + 3, 44, sheetKey, {
      sx, sy,
      rot: doodle.vx * 0.00045,
      flipX: doodle.facing < 0,
      anchorBottom: true,
      sparkle: doodle.boostTimer > 0,
      speedMult: doodle.boostTimer > 0 ? 1.8 : 1.0,
    });
  }

  // =========================================================================
  // 4F. GAME 6: CELL TEMPLE (3D PERSPECTIVE LANE RUNNER)
  // =========================================================================
  const HORIZON_Y = 74;
  const PLAYER_Z = 0.08;
  const temple = {
    lane: 0,       // -1, 0, 1
    laneX: 0,      // smooth interpolated -1..1
    jumpY: 0,      // height above ground (0..90)
    jumpVy: 0,
    speed: 0.72,   // z-units per second
    dist: 0,
    stripeOffset: 0,
    spawnTimer: 0.7,
    coinTimer: 0.5,
    items: [],     // { lane, z, kind: 'barrier'|'pillar'|'goblin'|'coin', label, rot }
    landSquash: 0,
  };

  function projectTemple(laneVal, z) {
    // z: 0 = bottom edge of canvas, 1 = vanishing horizon
    const persp = 1 / (1 + z * 3.8); // 1.0 at z=0, ~0.208 at z=1
    const y = HORIZON_Y + (CH - HORIZON_Y) * ((persp - 0.208) / 0.792);
    const roadHalfW = 14 + (142 - 14) * ((persp - 0.208) / 0.792);
    const x = CW / 2 + laneVal * (roadHalfW * 0.64);
    const scale = 0.22 + 0.92 * ((persp - 0.208) / 0.792);
    return { x, y, roadHalfW, scale };
  }

  function initTemple() {
    temple.lane = 0;
    temple.laneX = 0;
    temple.jumpY = 0;
    temple.jumpVy = 0;
    temple.speed = 0.68;
    temple.dist = 0;
    temple.stripeOffset = 0;
    temple.spawnTimer = 0.65;
    temple.coinTimer = 0.4;
    temple.items = [];
    temple.landSquash = 0;
  }

  function templeMoveLane(delta) {
    const next = Math.max(-1, Math.min(1, temple.lane + delta));
    if (next !== temple.lane) {
      temple.lane = next;
      playBeep(next === 0 ? 500 : 560, 0.035, 'triangle', 0.05);
    }
  }

  function templeJump() {
    if (temple.jumpY <= 1) {
      temple.jumpVy = 390;
      const p = projectTemple(temple.laneX, PLAYER_Z);
      spawnDust(p.x, p.y, 4);
      playBeep(620, 0.06, 'triangle', 0.06);
    }
  }

  function updateTemple(dt) {
    temple.speed = Math.min(1.45, temple.speed + dt * 0.018);
    temple.stripeOffset = (temple.stripeOffset + temple.speed * dt * 2.2) % 1;
    temple.dist += temple.speed * dt * 32;
    score = Math.max(score, Math.floor(temple.dist));
    updateBestScore();
    updateHUD();

    // Smooth lane lerp
    temple.laneX += (temple.lane - temple.laneX) * Math.min(1, dt * 16);
    if (temple.landSquash > 0) temple.landSquash = Math.max(0, temple.landSquash - dt * 7);

    // Jump physics
    if (temple.jumpY > 0 || temple.jumpVy !== 0) {
      const grav = keys.down ? 2200 : 1250;
      temple.jumpVy -= grav * dt;
      temple.jumpY += temple.jumpVy * dt;
      if (temple.jumpY <= 0) {
        temple.jumpY = 0;
        temple.jumpVy = 0;
        temple.landSquash = 1;
        const p = projectTemple(temple.laneX, PLAYER_Z);
        spawnDust(p.x, p.y, 3);
      }
    }

    // Spawn obstacles (always leave at least 1 lane open!)
    temple.spawnTimer -= dt;
    if (temple.spawnTimer <= 0) {
      const lanes = [-1, 0, 1];
      const count = temple.speed > 0.95 && Math.random() < 0.35 ? 2 : 1;
      for (let i = lanes.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [lanes[i], lanes[j]] = [lanes[j], lanes[i]];
      }
      for (let k = 0; k < count; k++) {
        const r = Math.random();
        const kind = r < 0.38 ? 'barrier' : (r < 0.72 ? 'pillar' : 'goblin');
        temple.items.push({
          lane: lanes[k], z: 1.0, kind,
          label: ERR_LABELS[Math.floor(Math.random() * ERR_LABELS.length)],
          rot: 0,
        });
      }
      temple.spawnTimer = Math.max(0.42, 0.96 - (temple.speed - 0.68) * 0.55) + Math.random() * 0.25;
    }

    // Spawn golden star coin lines
    temple.coinTimer -= dt;
    if (temple.coinTimer <= 0) {
      const lane = [-1, 0, 1][Math.floor(Math.random() * 3)];
      for (let i = 0; i < 3; i++) {
        temple.items.push({ lane, z: 1.0 + i * 0.11, kind: 'coin', rot: 0 });
      }
      temple.coinTimer = 1.2 + Math.random() * 0.9;
    }

    // Move & check collisions
    for (let i = temple.items.length - 1; i >= 0; i--) {
      const it = temple.items[i];
      it.z -= temple.speed * dt;
      if (it.kind === 'goblin') it.rot += dt * 7;

      if (Math.abs(it.z - PLAYER_Z) < 0.055 && Math.abs(it.lane - temple.laneX) < 0.42) {
        if (it.kind === 'coin') {
          const p = projectTemple(it.lane, it.z);
          temple.dist += 30;
          addScore(30, p.x, p.y - 24);
          spawnParticles(p.x, p.y - 14, '#facc15', 6);
          playBeep(840, 0.05, 'sine', 0.06);
          temple.items.splice(i, 1);
          continue;
        }
        const canJumpOver = it.kind === 'barrier' || it.kind === 'goblin';
        if (!(canJumpOver && temple.jumpY > 22)) {
          const p = projectTemple(temple.laneX, PLAYER_Z);
          spawnParticles(p.x, p.y - 20, it.kind === 'goblin' ? '#84cc16' : THEMES[currentThemeKey].danger, 16);
          triggerGameOver(` · 거리 ${Math.floor(temple.dist)}m`);
          return;
        }
      }

      if (it.z < -0.18) temple.items.splice(i, 1);
    }
  }

  function renderTemple(theme) {
    // Sky / upper backdrop
    const isStealth = currentThemeKey === 'stealth';
    ctx.fillStyle = isStealth ? '#eef5f0' : '#0f172a';
    ctx.fillRect(0, 0, CW, HORIZON_Y);
    ctx.fillStyle = isStealth ? '#f7faf8' : '#111827';
    ctx.fillRect(0, HORIZON_Y, CW, CH - HORIZON_Y);

    // Subtle Excel chart sky horizon line
    ctx.strokeStyle = isStealth ? '#cfe0d5' : '#334155';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(0, HORIZON_Y);
    ctx.lineTo(CW, HORIZON_Y);
    ctx.stroke();

    // Perspective 3-lane road trapezoid
    const far = projectTemple(0, 1);
    const near = projectTemple(0, 0);
    ctx.fillStyle = isStealth ? '#e3ede6' : '#1e293b';
    ctx.beginPath();
    ctx.moveTo(CW / 2 - far.roadHalfW, far.y);
    ctx.lineTo(CW / 2 + far.roadHalfW, far.y);
    ctx.lineTo(CW / 2 + near.roadHalfW, near.y);
    ctx.lineTo(CW / 2 - near.roadHalfW, near.y);
    ctx.closePath();
    ctx.fill();

    // Road borders & lane dividers
    ctx.strokeStyle = isStealth ? '#217346' : '#38bdf8';
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(CW / 2 - far.roadHalfW, far.y); ctx.lineTo(CW / 2 - near.roadHalfW, near.y);
    ctx.moveTo(CW / 2 + far.roadHalfW, far.y); ctx.lineTo(CW / 2 + near.roadHalfW, near.y);
    ctx.stroke();

    ctx.strokeStyle = isStealth ? 'rgba(33,115,70,0.3)' : 'rgba(148,163,184,0.35)';
    ctx.lineWidth = 1;
    for (const div of [-0.33, 0.33]) {
      ctx.beginPath();
      ctx.moveTo(CW / 2 + far.roadHalfW * div, far.y);
      ctx.lineTo(CW / 2 + near.roadHalfW * div, near.y);
      ctx.stroke();
    }

    // Scrolling depth stripes & decorative side bar-chart pillars
    for (let i = 0; i < 6; i++) {
      const z = 1 - ((i + temple.stripeOffset) / 6);
      if (z < 0 || z > 1) continue;
      const p = projectTemple(0, z);
      ctx.strokeStyle = isStealth ? 'rgba(33,115,70,0.16)' : 'rgba(56,189,248,0.18)';
      ctx.beginPath();
      ctx.moveTo(CW / 2 - p.roadHalfW, p.y);
      ctx.lineTo(CW / 2 + p.roadHalfW, p.y);
      ctx.stroke();

      // Side decorative pillars (minimal Excel bars / temple columns)
      const pw = Math.max(3, 12 * p.scale);
      const ph = Math.max(8, 42 * p.scale);
      ctx.fillStyle = isStealth ? '#b9d6c4' : '#334155';
      ctx.fillRect(CW / 2 - p.roadHalfW - pw - 6 * p.scale, p.y - ph, pw, ph);
      ctx.fillRect(CW / 2 + p.roadHalfW + 6 * p.scale, p.y - ph, pw, ph);
    }

    // Sort items far-to-near (painter's algorithm)
    const sorted = [...temple.items].filter(it => it.z <= 1.05).sort((a, b) => b.z - a.z);
    let playerDrawn = false;

    const drawTemplePlayer = () => {
      const p = projectTemple(temple.laneX, PLAYER_Z);
      const sheetKey = currentChar === 'chiikawa' ? 'temple_chiikawa' : `doodle_${currentChar}`;
      const isAir = temple.jumpY > 2;
      const landSq = temple.landSquash * 0.2;
      const sx = isAir ? 0.9 : (1 + landSq);
      const sy = isAir ? 1.12 : (1 - landSq);
      const tilt = (temple.lane - temple.laneX) * 0.35;
      drawGifSheet(p.x, p.y + 2, 54, sheetKey, {
        anchorBottom: true,
        hopY: temple.jumpY,
        sx, sy, rot: tilt,
        shadowY: p.y + 1,
        shadowScale: Math.max(0.4, 1 - temple.jumpY / 110),
        shake: gameState === 'gameover' ? 3 : 0,
        shock: gameState === 'gameover',
        speedMult: 0.9 + (temple.speed - 0.68) * 1.1,
      });
    };

    for (const it of sorted) {
      if (!playerDrawn && it.z < PLAYER_Z) {
        drawTemplePlayer();
        playerDrawn = true;
      }
      const p = projectTemple(it.lane, it.z);
      if (it.kind === 'coin') {
        const cr = Math.max(3, 8 * p.scale);
        ctx.fillStyle = theme.gold;
        ctx.beginPath();
        ctx.arc(p.x, p.y - cr * 1.6, cr, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = '#fff';
        ctx.font = `bold ${Math.max(6, Math.round(cr * 1.2))}px sans-serif`;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText('★', p.x, p.y - cr * 1.55);
      } else if (it.kind === 'goblin') {
        const gs = Math.max(8, 28 * p.scale);
        ctx.save();
        ctx.translate(p.x, p.y - gs * 0.55);
        ctx.rotate(it.rot);
        if (GOBLIN_SPRITE.complete && GOBLIN_SPRITE.naturalWidth > 0) {
          const aspect = GOBLIN_SPRITE.naturalWidth / GOBLIN_SPRITE.naturalHeight;
          ctx.drawImage(GOBLIN_SPRITE, -(gs * aspect) / 2, -gs / 2, gs * aspect, gs);
        }
        ctx.restore();
      } else if (it.kind === 'barrier') {
        const bw = p.roadHalfW * 0.54;
        const bh = Math.max(6, 20 * p.scale);
        ctx.fillStyle = theme.danger;
        ctx.beginPath();
        ctx.roundRect(p.x - bw / 2, p.y - bh, bw, bh, 3);
        ctx.fill();
        ctx.fillStyle = '#fff';
        ctx.font = `bold ${Math.max(6, Math.round(9 * p.scale))}px sans-serif`;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(it.label, p.x, p.y - bh / 2);
      } else if (it.kind === 'pillar') {
        const bw = p.roadHalfW * 0.52;
        const bh = Math.max(12, 54 * p.scale);
        ctx.fillStyle = theme.accent;
        ctx.beginPath();
        ctx.roundRect(p.x - bw / 2, p.y - bh, bw, bh, 3);
        ctx.fill();
        ctx.fillStyle = 'rgba(255,255,255,0.22)';
        ctx.fillRect(p.x - bw / 2 + 3, p.y - bh + 3, bw * 0.25, bh - 6);
        ctx.fillStyle = '#fff';
        ctx.font = `bold ${Math.max(6, Math.round(8.5 * p.scale))}px sans-serif`;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(it.label, p.x, p.y - bh / 2);
      }
    }

    if (!playerDrawn) drawTemplePlayer();
  }

  // =========================================================================
  // 5. UNIFIED HUD, GAME SWITCHER & MAIN LOOP
  // =========================================================================
  function updateWidgetTitle() {
    const meta = GAME_META[currentGame];
    widgetTitleText.textContent = currentThemeKey === 'stealth' ? meta.stealthTitle : meta.arcadeTitle;
  }

  function updateHUD() {
    hudScore.textContent = score.toLocaleString();
    hudBest.textContent = bestScores[currentGame].toLocaleString();

    if (currentGame === 'breaker') {
      hudStat1Wrap.innerHTML = `STG <strong>${stage}</strong>`;
      hudStat4Wrap.innerHTML = `LIFE <strong>${'♥'.repeat(Math.max(0, lives))}</strong>`;
      const activeEffects = [];
      if (paddle.wideTimer > 0) activeEffects.push(`확장 ${Math.ceil(paddle.wideTimer)}s`);
      if (pierceTimer > 0) activeEffects.push(`관통 ${Math.ceil(pierceTimer)}s`);
      if (slowTimer > 0) activeEffects.push(`감속 ${Math.ceil(slowTimer)}s`);
      if (balls.length > 1) activeEffects.push(`멀티볼 x${balls.length}`);
      powerupStatus.textContent = activeEffects.length ? activeEffects.join(' · ') : GAME_META.breaker.hint;
    } else if (currentGame === 'runner') {
      hudStat1Wrap.innerHTML = `SPD <strong>${(runner.speed / 200).toFixed(1)}x</strong>`;
      hudStat4Wrap.innerHTML = `JMP <strong>${'▲'.repeat(runner.jumpsLeft)}</strong>`;
      powerupStatus.textContent = GAME_META.runner.hint;
    } else if (currentGame === 'doodle') {
      hudStat1Wrap.innerHTML = `ALT <strong>${Math.floor(doodle.heightPx / 15)}m</strong>`;
      hudStat4Wrap.innerHTML = `PLAT <strong>${doodle.platforms.length}</strong>`;
      powerupStatus.textContent = GAME_META.doodle.hint;
    } else if (currentGame === 'temple') {
      hudStat1Wrap.innerHTML = `DIST <strong>${Math.floor(temple.dist)}m</strong>`;
      hudStat4Wrap.innerHTML = `SPD <strong>${(temple.speed / 0.68).toFixed(1)}x</strong>`;
      powerupStatus.textContent = GAME_META.temple.hint;
    } else if (currentGame === 'snake') {
      hudStat1Wrap.innerHTML = `LEN <strong>${snake.body.length}</strong>`;
      hudStat4Wrap.innerHTML = `SPD <strong>${Math.round((0.14 - snake.stepInterval) * 100 + 1)}</strong>`;
      powerupStatus.textContent = GAME_META.snake.hint;
    } else if (currentGame === 'dodge') {
      hudStat1Wrap.innerHTML = `TIME <strong>${dodge.elapsed.toFixed(1)}s</strong>`;
      hudStat4Wrap.innerHTML = `WAVE <strong>${dodge.wave}</strong>`;
      powerupStatus.textContent = GAME_META.dodge.hint;
    }
  }

  function switchGame(gameKey) {
    if (!GAME_META[gameKey]) return;
    currentGame = gameKey;
    document.querySelectorAll('.game-tab').forEach(btn => {
      btn.classList.toggle('active', btn.dataset.game === gameKey);
    });
    const dodgeSizeBar = document.getElementById('dodgeSizeBar');
    if (dodgeSizeBar) dodgeSizeBar.classList.toggle('hidden', gameKey !== 'dodge');

    score = 0;
    particles = [];
    popups = [];
    keys.left = keys.right = keys.up = keys.down = false;

    if (currentGame === 'breaker') initBreaker();
    else if (currentGame === 'runner') initRunner();
    else if (currentGame === 'doodle') initDoodle();
    else if (currentGame === 'temple') initTemple();
    else if (currentGame === 'snake') initSnake();
    else if (currentGame === 'dodge') initDodge();

    gameState = 'menu';
    const meta = GAME_META[currentGame];
    updateWidgetTitle();
    updateHUD();
    showOverlay(meta.badge, meta.title, meta.desc, '게임 시작');
  }

  function startNewGame() {
    score = 0;
    particles = [];
    popups = [];
    if (document.activeElement && document.activeElement !== document.body) {
      document.activeElement.blur();
    }
    if (currentGame === 'breaker') initBreaker();
    else if (currentGame === 'runner') initRunner();
    else if (currentGame === 'doodle') initDoodle();
    else if (currentGame === 'temple') initTemple();
    else if (currentGame === 'snake') initSnake();
    else if (currentGame === 'dodge') initDodge();

    gameState = 'playing';
    hideOverlay();
    updateHUD();
  }

  function togglePause() {
    if (isBossMode) return;
    if (gameState === 'playing') {
      gameState = 'paused';
      showOverlay('PAUSED', '일시정지', '계속하려면 아래 버튼 또는 <strong>P</strong> 키를 누르세요.<br/>보스 키: <strong>ESC</strong>', '계속하기');
    } else if (gameState === 'paused') {
      gameState = 'playing';
      hideOverlay();
    }
  }

  function toggleBossMode(forceState) {
    const nextState = typeof forceState === 'boolean' ? forceState : !isBossMode;
    isBossMode = nextState;

    if (isBossMode) {
      if (gameState === 'playing') {
        gameState = 'paused';
        showOverlay('PAUSED', '일시정지', '안전하게 복귀했습니다.<br/><strong>계속하기</strong> 또는 <strong>P</strong> 키로 재개하세요.', '계속하기');
      }
      gamePanel.classList.add('hidden');
      disguisePanel.classList.remove('hidden');
      drawFakeExcelChart();
      statusReady.textContent = '준비';
      if (document.activeElement) document.activeElement.blur();
    } else {
      disguisePanel.classList.add('hidden');
      gamePanel.classList.remove('hidden');
      statusReady.textContent = '준비';
    }
  }

  function update(dt) {
    animClock += dt;
    if (gameState !== 'playing' || isBossMode) return;
    if (shakeTime > 0) shakeTime -= dt;

    if (currentGame === 'breaker') updateBreaker(dt);
    else if (currentGame === 'runner') updateRunner(dt);
    else if (currentGame === 'doodle') updateDoodle(dt);
    else if (currentGame === 'temple') updateTemple(dt);
    else if (currentGame === 'snake') updateSnake(dt);
    else if (currentGame === 'dodge') updateDodge(dt);

    for (let i = particles.length - 1; i >= 0; i--) {
      const p = particles[i];
      p.x += p.vx * dt;
      p.y += p.vy * dt;
      p.vy += 200 * dt;
      p.life -= dt;
      if (p.life <= 0) particles.splice(i, 1);
    }

    for (let i = popups.length - 1; i >= 0; i--) {
      const pop = popups[i];
      pop.y -= 28 * dt;
      pop.life -= dt;
      if (pop.life <= 0) popups.splice(i, 1);
    }
  }

  function render() {
    const theme = THEMES[currentThemeKey];
    ctx.save();

    if (shakeTime > 0) {
      ctx.translate((Math.random() - 0.5) * 5, (Math.random() - 0.5) * 5);
    }

    ctx.fillStyle = theme.bg;
    ctx.fillRect(0, 0, CW, CH);

    // Subtle Excel gridlines
    ctx.strokeStyle = theme.grid;
    ctx.lineWidth = 1;
    const gx = currentGame === 'snake' ? SNAKE_CELL : 38;
    const gy = currentGame === 'snake' ? SNAKE_CELL : 22;
    const ox = currentGame === 'snake' ? SNAKE_OX : 0;
    const oy = currentGame === 'snake' ? SNAKE_OY : 0;

    for (let x = ox; x <= CW; x += gx) {
      ctx.beginPath(); ctx.moveTo(x, 0); ctx.lineTo(x, CH); ctx.stroke();
    }
    for (let y = oy; y <= CH; y += gy) {
      ctx.beginPath(); ctx.moveTo(0, y); ctx.lineTo(CW, y); ctx.stroke();
    }

    if (currentGame === 'breaker') renderBreaker(theme);
    else if (currentGame === 'runner') renderRunner(theme);
    else if (currentGame === 'doodle') renderDoodle(theme);
    else if (currentGame === 'temple') renderTemple(theme);
    else if (currentGame === 'snake') renderSnake(theme);
    else if (currentGame === 'dodge') renderDodge(theme);

    for (const p of particles) {
      ctx.globalAlpha = Math.max(0, p.life / p.maxLife);
      ctx.fillStyle = p.color;
      ctx.fillRect(p.x - p.size / 2, p.y - p.size / 2, p.size, p.size);
    }
    ctx.globalAlpha = 1;

    ctx.font = 'bold 10px "Malgun Gothic", sans-serif';
    ctx.textAlign = 'center';
    for (const pop of popups) {
      ctx.globalAlpha = Math.max(0, pop.life / 0.7);
      ctx.fillStyle = pop.color;
      ctx.fillText(pop.text, pop.x, pop.y);
    }
    ctx.globalAlpha = 1;

    ctx.restore();
  }

  let lastTime = performance.now();
  function loop(now) {
    const dt = Math.min(0.033, (now - lastTime) / 1000);
    lastTime = now;
    update(dt);
    render();
    requestAnimationFrame(loop);
  }

  // =========================================================================
  // 6. INPUT & UI EVENT HANDLERS
  // =========================================================================
  document.querySelectorAll('.game-tab').forEach(btn => {
    btn.addEventListener('click', () => switchGame(btn.dataset.game));
  });

  function setCharacter(charKey) {
    if (!CHAR_ACCENTS[charKey]) return;
    currentChar = charKey;
    localStorage.setItem('excel_arcade_char', charKey);
    document.querySelectorAll('.char-btn').forEach(btn => {
      btn.classList.toggle('active', btn.dataset.char === charKey);
    });
    const previewImg = document.getElementById('overlayCharImg');
    if (previewImg) previewImg.src = `assets/${charKey}.png`;
    playBeep(charKey === 'usagi' ? 740 : charKey === 'hachiware' ? 620 : 540, 0.05, 'triangle');
  }

  document.querySelectorAll('.char-btn').forEach(btn => {
    btn.addEventListener('click', () => setCharacter(btn.dataset.char));
  });
  setCharacter(currentChar);

  const goblinSizeSlider = document.getElementById('goblinSizeSlider');
  const goblinSizeVal = document.getElementById('goblinSizeVal');
  if (goblinSizeSlider && goblinSizeVal) {
    goblinSizeSlider.value = String(dodge.bulletScale);
    goblinSizeVal.textContent = `${dodge.bulletScale.toFixed(1)}x`;
    goblinSizeSlider.addEventListener('input', (e) => {
      dodge.bulletScale = Number(e.target.value);
      goblinSizeVal.textContent = `${dodge.bulletScale.toFixed(1)}x`;
      localStorage.setItem('excel_arcade_goblin_scale', String(dodge.bulletScale));
    });
    goblinSizeSlider.addEventListener('change', () => goblinSizeSlider.blur());
  }

  canvas.addEventListener('mousemove', (e) => {
    if (gameState !== 'playing' || isBossMode) return;
    const rect = canvas.getBoundingClientRect();
    const mx = ((e.clientX - rect.left) / rect.width) * CW;
    const my = ((e.clientY - rect.top) / rect.height) * CH;
    if (currentGame === 'breaker') {
      paddle.x = Math.max(2, Math.min(CW - paddle.w - 2, mx - paddle.w / 2));
    } else if (currentGame === 'doodle') {
      const diff = mx - doodle.x;
      if (Math.abs(diff) > 2) doodle.facing = diff > 0 ? 1 : -1;
      doodle.x = Math.max(10, Math.min(CW - 10, mx));
    } else if (currentGame === 'dodge') {
      dodge.x = Math.max(dodge.r + 2, Math.min(CW - dodge.r - 2, mx));
      dodge.y = Math.max(dodge.r + 2, Math.min(CH - dodge.r - 2, my));
    }
  });

  canvas.addEventListener('mousedown', (e) => {
    if (document.activeElement && document.activeElement.closest('#gridContainer')) {
      document.activeElement.blur();
    }
    if (gameState === 'playing' && !isBossMode) {
      if (currentGame === 'breaker') launchStuckBalls();
      else if (currentGame === 'runner') runnerJump();
      else if (currentGame === 'temple') {
        const rect = canvas.getBoundingClientRect();
        const relX = (e.clientX - rect.left) / rect.width;
        const targetLane = relX < 0.34 ? -1 : (relX > 0.66 ? 1 : 0);
        if (targetLane === temple.lane) templeJump();
        else temple.lane = targetLane;
      }
    }
  });

  overlayActionBtn.addEventListener('click', () => {
    if (gameState === 'menu' || gameState === 'gameover') {
      startNewGame();
    } else if (gameState === 'paused') {
      togglePause();
    } else if (gameState === 'stageclear') {
      nextStage();
    }
  });

  document.getElementById('themeToggleBtn').addEventListener('click', () => {
    currentThemeKey = currentThemeKey === 'stealth' ? 'arcade' : 'stealth';
    updateWidgetTitle();
  });

  document.getElementById('soundToggleBtn').addEventListener('click', (e) => {
    soundEnabled = !soundEnabled;
    e.currentTarget.textContent = soundEnabled ? '🔊' : '🔇';
    if (soundEnabled) playBeep(600, 0.06, 'triangle');
  });

  document.getElementById('pauseBtn').addEventListener('click', () => togglePause());
  document.getElementById('hideGameBtn').addEventListener('click', () => toggleBossMode(true));
  document.getElementById('bossBtn').addEventListener('click', () => toggleBossMode());
  document.getElementById('disguiseHeader').addEventListener('dblclick', () => toggleBossMode(false));
  document.getElementById('subtleReturnBtn').addEventListener('click', () => toggleBossMode(false));

  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      e.preventDefault();
      toggleBossMode();
      return;
    }

    if ((e.ctrlKey || e.metaKey) && !e.altKey) {
      const k = e.key.toLowerCase();
      if (k === 'b' && document.activeElement?.closest('#gridContainer')) {
        e.preventDefault(); document.getElementById('boldBtn').click(); return;
      }
      if (k === 'i' && document.activeElement?.closest('#gridContainer')) {
        e.preventDefault(); document.getElementById('italicBtn').click(); return;
      }
      if (k === 'u' && document.activeElement?.closest('#gridContainer')) {
        e.preventDefault(); document.getElementById('underlineBtn').click(); return;
      }
    }

    if (e.key === 'Delete' && document.activeElement?.closest('#gridContainer')) {
      const { c1, c2, r1, r2 } = getSelectionBounds();
      if (c1 !== c2 || r1 !== r2) {
        e.preventDefault(); clearSelectedCells(); return;
      }
    }

    const tag = document.activeElement?.tagName;
    const isEditing = tag === 'INPUT' || document.activeElement?.isContentEditable;
    if (isEditing || isBossMode) return;

    if (e.key === 'ArrowLeft' || e.key === 'a' || e.key === 'A') {
      e.preventDefault();
      if (!keys.left && currentGame === 'temple' && gameState === 'playing') templeMoveLane(-1);
      keys.left = true;
      if (currentGame === 'snake' && gameState === 'playing') queueSnakeDir(-1, 0);
    } else if (e.key === 'ArrowRight' || e.key === 'd' || e.key === 'D') {
      e.preventDefault();
      if (!keys.right && currentGame === 'temple' && gameState === 'playing') templeMoveLane(1);
      keys.right = true;
      if (currentGame === 'snake' && gameState === 'playing') queueSnakeDir(1, 0);
    } else if (e.key === 'ArrowUp' || e.key === 'w' || e.key === 'W') {
      e.preventDefault();
      keys.up = true;
      if (currentGame === 'snake' && gameState === 'playing') queueSnakeDir(0, -1);
      else if (currentGame === 'runner' && gameState === 'playing') runnerJump();
      else if (currentGame === 'temple' && gameState === 'playing') templeJump();
    } else if (e.key === 'ArrowDown' || e.key === 's' || e.key === 'S') {
      e.preventDefault();
      keys.down = true;
      if (currentGame === 'snake' && gameState === 'playing') queueSnakeDir(0, 1);
    } else if (e.key === ' ') {
      e.preventDefault();
      if (gameState === 'playing') {
        if (currentGame === 'breaker') launchStuckBalls();
        else if (currentGame === 'runner') runnerJump();
        else if (currentGame === 'temple') templeJump();
      } else if (gameState === 'menu' || gameState === 'gameover') {
        startNewGame();
      } else if (gameState === 'stageclear') {
        nextStage();
      }
    } else if (e.key === 'p' || e.key === 'P') {
      e.preventDefault();
      togglePause();
    }
  });

  window.addEventListener('keyup', (e) => {
    if (e.key === 'ArrowLeft' || e.key === 'a' || e.key === 'A') keys.left = false;
    if (e.key === 'ArrowRight' || e.key === 'd' || e.key === 'D') keys.right = false;
    if (e.key === 'ArrowUp' || e.key === 'w' || e.key === 'W') keys.up = false;
    if (e.key === 'ArrowDown' || e.key === 's' || e.key === 'S') keys.down = false;
  });

  // =========================================================================
  // 7. INIT
  // =========================================================================
  renderSheetTabs();
  renderGrid();
  switchGame('breaker');
  drawFakeExcelChart();
  requestAnimationFrame(loop);
})();
