/* PT·OT 시간표 카운터 — 핵심 로직 (DOM 의존 없음, JSZip + DOMParser만 사용)
 * 민감정보 없음. 업로드된 엑셀은 브라우저 메모리에서만 처리됨.
 */
(function (root) {
  'use strict';

  // ───────────────────────── 설정(사용자가 UI에서 수정 가능) ─────────────────────────
  const DEFAULTS = {
    // 1대다 접두 알파벳. 이 외의 접두 알파벳도 1대다로 처리하되 '기타 1대다'로 표시
    groupPrefixes: ['G', 'M', 'F'], // F = 낮병동의 FES 환자 표기 (F홍길동)
    // 확정 1대1 치료코드(접미). 그 외 접미/코드없음 → 1대1 '기타'
    oneCodes: ['N', 'G', 'M', 'Z', 'F'],
    // 장비·평가·주석으로 간주해 환자로 세지 않는 단어(부분 일치)
    // 장비·평가명. 같은 칸에 이 단어가 있으면 그 칸의 환자는 '기타(장비) 1대1'이고, 이름 뒤 알파벳 1글자는 동명이인 표기로 본다
    equipmentWords: ['ESWT', '에리고', '족저압', '체평형', '신장분사', '신장', '로코멧', '모닝', 'sEMG', 'SPPB'],
    // 평형검사. 한 칸에 이 검사를 받는 환자가 몇 명이든 1대1 1건으로 센다
    balanceWords: ['족저압', '체평형'],
    // 그 밖의 주석 단어(환자로 세지 않음)
    ignoreWords: ['RG', 'GE', 'OS', '통증', '접수', '건수', '점심', '병동', '외진', '부도사유', '조기퇴근', '퇴근', '연차', '반차', '휴가', '교육', '회의', '외출', '스케줄러', '방문재활', '낮병동', '소아', '당분간', '동작분석', '장애평가', '장애진단', '장애진단평가', '건강검진'],
    // 헤더(치료사명)에 괄호가 있으면 카운팅 제외 (예: 홍길동B(통증), 김철수(8병동팀))
    excludeHeaderWithParen: true,
    // ── OT ──
    // OT는 전부 1대1. 단, 같은 칸에 아래 코드 환자가 2명 이상이면 그 환자들은 1대다
    otGroupCodes: ['VT'],
    // OT 치료코드(표시·동명이인 글자 분리용). 긴 것부터 맞춰 본다
    otCodes: ['S', 'D', 'VD', 'VT', 'A', 'AOS', 'E', 'R5', 'R8', 'SE', 'RT', 'NC', 'GS', 'OS', 'rTMS', 'r-TMS', 'RS-STIM'],
    // OT에서 환자가 아닌 한글 주석 단어
    otNoteWords: ['족저압', '인모션', '아메오', '라파엘', '평형', '언어대체', '장애평가', '장애진단', '서비스', '월수금', '화목'],
  };

  // 층·팀 구성 기본값 (UI에서 수정 가능 — 화면 묶음용일 뿐, 판독 로직은 여기에 의존하지 않음)
  const DEFAULT_GROUPS = [
    { name: '1층', teams: [7, 8, 9, 10] },
    { name: '2층', teams: [3, 4, 5, 6] },
    { name: '낮병동', teams: [1, 2] },
  ];

  // ───────────────────────── XLSX 파싱 ─────────────────────────
  const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const NS_DRAW = 'http://schemas.openxmlformats.org/drawingml/2006/main';

  function parseXml(text) {
    return new DOMParser().parseFromString(text, 'application/xml');
  }
  function els(parent, tag, ns) {
    return Array.from(parent.getElementsByTagNameNS(ns || NS_MAIN, tag));
  }

  // 테마 색 배열: index 0=lt1,1=dk1,2=lt2,3=dk2,4..9=accent1..6
  function parseTheme(xml) {
    const out = [];
    if (!xml) return out;
    const doc = parseXml(xml);
    const scheme = els(doc, 'clrScheme', NS_DRAW)[0];
    if (!scheme) return out;
    const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
    for (const name of order) {
      const el = els(scheme, name, NS_DRAW)[0];
      let rgb = null;
      if (el) {
        const sys = els(el, 'sysClr', NS_DRAW)[0];
        const srgb = els(el, 'srgbClr', NS_DRAW)[0];
        if (sys) rgb = sys.getAttribute('lastClr');
        else if (srgb) rgb = srgb.getAttribute('val');
      }
      out.push(rgb || (name.startsWith('lt') ? 'FFFFFF' : '000000'));
    }
    return out;
  }

  function hexToRgb(hex) {
    hex = hex.replace('#', '');
    if (hex.length === 8) hex = hex.slice(2); // ARGB
    return [parseInt(hex.slice(0, 2), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(4, 6), 16)];
  }
  function applyTint(rgb, tint) {
    if (!tint) return rgb;
    return rgb.map(c => {
      if (tint < 0) return Math.round(c * (1 + tint));
      return Math.round(c + (255 - c) * tint);
    });
  }
  function rgbToHex(rgb) {
    return '#' + rgb.map(c => Math.max(0, Math.min(255, c)).toString(16).padStart(2, '0')).join('');
  }

  // <color .../> 엘리먼트 → {hex, isGrey}
  function resolveColor(colorEl, theme) {
    if (!colorEl) return { hex: '#000000', isGrey: false, raw: 'auto' };
    let rgb = null, raw = '';
    if (colorEl.hasAttribute('rgb')) {
      rgb = hexToRgb(colorEl.getAttribute('rgb'));
      raw = 'rgb:' + colorEl.getAttribute('rgb');
    } else if (colorEl.hasAttribute('theme')) {
      const idx = parseInt(colorEl.getAttribute('theme'), 10);
      const tint = parseFloat(colorEl.getAttribute('tint') || '0');
      const base = theme[idx] || (idx === 0 ? 'FFFFFF' : '000000');
      rgb = applyTint(hexToRgb(base), tint);
      raw = `theme${idx}/${tint.toFixed(2)}`;
    } else if (colorEl.hasAttribute('indexed')) {
      const i = parseInt(colorEl.getAttribute('indexed'), 10);
      // 자주 쓰이는 indexed 색 일부
      const table = { 8: '000000', 9: 'FFFFFF', 10: 'FF0000', 12: '0000FF', 22: 'C0C0C0', 23: '808080', 55: '969696', 56: '333333', 63: '333333', 64: '000000' };
      rgb = hexToRgb(table[i] || '000000');
      raw = 'indexed:' + i;
    } else {
      return { hex: '#000000', isGrey: false, raw: 'auto' };
    }
    const [r, g, b] = rgb;
    const avg = (r + g + b) / 3;
    const spread = Math.max(r, g, b) - Math.min(r, g, b);
    const isGrey = spread <= 24 && avg >= 40 && avg <= 236; // 검정(<40)·흰색(>236)은 회색 아님
    return { hex: rgbToHex(rgb), isGrey, raw };
  }

  function parseFontEl(fontEl, theme) {
    const color = resolveColor(els(fontEl, 'color')[0], theme);
    const strike = els(fontEl, 'strike').length > 0;
    return { color: color.hex, isGrey: color.isGrey, strike, raw: color.raw };
  }

  function parseStyles(xml, theme) {
    const doc = parseXml(xml);
    const fonts = els(els(doc, 'fonts')[0] || doc, 'font').map(f => parseFontEl(f, theme));
    const cellXfs = els(doc, 'cellXfs')[0];
    const xfs = cellXfs ? els(cellXfs, 'xf').map(x => parseInt(x.getAttribute('fontId') || '0', 10)) : [];
    return { fonts, xfs };
  }

  // sharedStrings → [ [ {text, font|null} , ... ], ... ]  (font null = 셀 글꼴 상속)
  function parseSharedStrings(xml, theme) {
    if (!xml) return [];
    const doc = parseXml(xml);
    return els(doc, 'si').map(si => siToRuns(si, theme));
  }
  function siToRuns(si, theme) {
    const runs = [];
    for (const child of Array.from(si.children)) {
      const ln = child.localName;
      if (ln === 't') runs.push({ text: child.textContent, font: null });
      else if (ln === 'r') {
        const rPr = els(child, 'rPr')[0];
        const t = els(child, 't')[0];
        runs.push({ text: t ? t.textContent : '', font: rPr ? parseFontEl(rPr, theme) : null });
      }
    }
    return runs;
  }

  function colLetterToIndex(letters) {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n; // 1-based
  }
  function indexToColLetter(n) {
    let s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function parseSheet(xml, shared, styles) {
    const doc = parseXml(xml);
    const cells = {}; // 'B5' → {runs:[{text,font}], cellFont, text}
    let maxRow = 0, maxCol = 0;
    for (const c of els(doc, 'c')) {
      const ref = c.getAttribute('r');
      const m = /^([A-Z]+)(\d+)$/.exec(ref);
      if (!m) continue;
      const s = parseInt(c.getAttribute('s') || '0', 10);
      const fontId = styles.xfs[s] ?? 0;
      const cellFont = styles.fonts[fontId] || { color: '#000000', isGrey: false, strike: false };
      const t = c.getAttribute('t');
      const v = els(c, 'v')[0];
      let runs = null;
      if (t === 's' && v) runs = shared[parseInt(v.textContent, 10)] || [];
      else if (t === 'inlineStr') { const is = els(c, 'is')[0]; runs = is ? siToRuns(is, []) : []; }
      else if (v) runs = [{ text: v.textContent, font: null }];
      if (!runs || !runs.length) continue;
      // 글꼴 상속 처리
      runs = runs.map(r => ({ text: r.text, font: r.font || cellFont }));
      const text = runs.map(r => r.text).join('');
      if (!text.trim()) continue;
      cells[ref] = { ref, runs, cellFont, text };
      maxRow = Math.max(maxRow, parseInt(m[2], 10));
      maxCol = Math.max(maxCol, colLetterToIndex(m[1]));
    }
    return { cells, maxRow, maxCol };
  }

  async function readWorkbook(arrayBuffer, filename) {
    const zip = await JSZip.loadAsync(arrayBuffer);
    const get = async p => (zip.file(p) ? zip.file(p).async('string') : null);
    const theme = parseTheme(await get('xl/theme/theme1.xml'));
    const styles = parseStyles(await get('xl/styles.xml'), theme);
    const shared = parseSharedStrings(await get('xl/sharedStrings.xml'), theme);
    // 첫 시트
    const wbXml = parseXml(await get('xl/workbook.xml'));
    const relsXml = parseXml(await get('xl/_rels/workbook.xml.rels'));
    const firstSheet = els(wbXml, 'sheet')[0];
    let sheetPath = 'xl/worksheets/sheet1.xml';
    if (firstSheet) {
      const rid = firstSheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || firstSheet.getAttribute('r:id');
      const rel = Array.from(relsXml.getElementsByTagName('Relationship')).find(r => r.getAttribute('Id') === rid);
      if (rel) {
        let target = rel.getAttribute('Target');
        if (target.startsWith('/')) target = target.slice(1); else target = 'xl/' + target;
        sheetPath = target;
      }
    }
    const sheet = parseSheet(await get(sheetPath), shared, styles);
    return { filename, sheet };
  }

  // ───────────────────────── 한글(.hwp) 읽기 ─────────────────────────
  // 1층 병동팀 시간표는 한글 파일. HWP 5.x = OLE 복합문서 + (압축된) 레코드 스트림. 본문의 첫 표를 엑셀 시트와 같은 모양으로 돌려준다.
  function hwpRecords(u8) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength), out = [];
    let p = 0;
    while (p + 4 <= u8.length) {
      const h = dv.getUint32(p, true); p += 4;
      let size = h >>> 20;
      if (size === 0xfff) { size = dv.getUint32(p, true); p += 4; }
      out.push({ tag: h & 0x3ff, level: (h >>> 10) & 0x3ff, dv: new DataView(u8.buffer, u8.byteOffset + p, Math.min(size, u8.length - p)) });
      p += size;
    }
    return out;
  }
  function greyOfRgb(r, g, b) { const spread = Math.max(r, g, b) - Math.min(r, g, b), avg = (r + g + b) / 3; return spread <= 24 && avg >= 40 && avg <= 236; }
  async function readHwp(arrayBuffer, filename) {
    const CFB = root.CFB, pako = root.pako;
    if (!CFB || !pako) throw new Error('한글 파일을 읽는 라이브러리를 불러오지 못했습니다 (인터넷 연결 확인)');
    const cfb = CFB.read(new Uint8Array(arrayBuffer), { type: 'array' });
    const raw = name => { const e = CFB.find(cfb, name); return e && e.content ? Uint8Array.from(e.content) : null; };
    const head = raw('Root Entry/FileHeader') || raw('FileHeader');
    if (!head || String.fromCharCode(...head.slice(0, 17)) !== 'HWP Document File') throw new Error('한글(HWP 5) 파일이 아닙니다');
    const flags = new DataView(head.buffer).getUint32(36, true);
    if (flags & 2) throw new Error('암호가 걸린 한글 파일입니다');
    if (flags & 4) throw new Error('배포용 한글 파일은 읽을 수 없습니다');
    const stream = name => { const u = raw('Root Entry/' + name) || raw(name); if (!u) throw new Error(name + ' 없음'); return (flags & 1) ? pako.inflateRaw(u) : u; };
    // 글자 모양: 색·취소선·음영(형광펜)
    const shapes = hwpRecords(stream('DocInfo')).filter(r => r.tag === 21 && r.dv.byteLength >= 64).map(r => {
      const attr = r.dv.getUint32(46, true), c = r.dv.getUint32(52, true), sh = r.dv.getUint32(60, true);
      const rgb = [c & 255, (c >> 8) & 255, (c >> 16) & 255];
      const shaded = (sh >>> 24) === 0 && (sh & 0xffffff) !== 0xffffff; // 음영색이 있고 흰색이 아님
      return { color: rgbToHex(rgb), isGrey: greyOfRgb(...rgb), strike: ((attr >>> 18) & 7) !== 0, hl: shaded, raw: 'hwp' };
    });
    const black = { color: '#000000', isGrey: false, strike: false, hl: false, raw: 'hwp' };
    const cells = {}; let maxRow = 0, maxCol = 0, inTable = false, done = false, cell = null, para = null, hlCount = 0;
    const flushPara = () => {
      if (!para || !cell) { para = null; return; }
      const runs = cell.runs;
      if (runs.length) runs[runs.length - 1].text += '\n';
      const t = para.text;
      if (t) {
        const fontAt = pos => {
          let id = para.shapes.length ? para.shapes[0][1] : -1;
          for (const [p, sid] of para.shapes) { if (p <= pos) id = sid; else break; }
          let f = shapes[id] || black;
          const hl = f.hl || para.ranges.some(([a, b]) => pos >= a && pos < b);
          if (hl) { f = Object.assign({}, f, { hl: true, isGrey: true }); } // 형광펜 = 뒷부도 표시 → 회색 글꼴과 같게 취급
          return f;
        };
        const n = t.byteLength >> 1;
        let last = null;
        for (let i = 0; i < n; i++) {
          const ch = t.getUint16(i * 2, true);
          let out = '';
          if (ch >= 32) out = String.fromCharCode(ch);
          else if (ch === 10) out = '\n';
          else if (ch === 0 || ch === 13 || (ch >= 24 && ch <= 31)) out = '';
          else { i += 7; continue; }                      // 확장·인라인 컨트롤은 8글자 자리
          if (!out) continue;
          const f = fontAt(i);
          if (f.hl && out.trim()) hlCount++;
          if (last && last.font.color === f.color && last.font.isGrey === f.isGrey && last.font.strike === f.strike) last.text += out;
          else { last = { text: out, font: f }; runs.push(last); }
        }
      }
      para = null;
    };
    const flushCell = () => {
      flushPara();
      if (cell) {
        const text = cell.runs.map(r => r.text).join('');
        if (text.trim()) {
          const ref = indexToColLetter(cell.col + 1) + (cell.row + 1);
          cells[ref] = { ref, runs: cell.runs, cellFont: (cell.runs[0] || {}).font || black, text };
          maxRow = Math.max(maxRow, cell.row + 1); maxCol = Math.max(maxCol, cell.col + 1);
        }
      }
      cell = null;
    };
    let tableLevel = -1;
    for (const r of hwpRecords(stream('BodyText/Section0'))) {
      if (done) break;
      if (r.tag === 77) { if (!inTable) { inTable = true; tableLevel = r.level; } continue; }
      if (!inTable) continue;
      if (r.level < tableLevel) { flushCell(); done = true; continue; } // 표가 끝남
      if (r.tag === 72 && r.level === tableLevel && r.dv.byteLength >= 26) { flushCell(); cell = { col: r.dv.getUint16(8, true), row: r.dv.getUint16(10, true), runs: [] }; }
      else if (r.tag === 66) { flushPara(); if (cell) para = { text: null, shapes: [], ranges: [] }; }
      else if (para && r.tag === 67) para.text = r.dv;
      else if (para && r.tag === 68) { for (let i = 0; i + 8 <= r.dv.byteLength; i += 8) para.shapes.push([r.dv.getUint32(i, true), r.dv.getUint32(i + 4, true)]); }
      else if (para && r.tag === 70) { for (let i = 0; i + 12 <= r.dv.byteLength; i += 12) para.ranges.push([r.dv.getUint32(i, true), r.dv.getUint32(i + 4, true)]); }
    }
    flushCell();
    if (!maxRow) throw new Error('한글 파일에서 표를 찾지 못함');
    return { filename, sheet: { cells, maxRow, maxCol }, hlCount };
  }
  /** 확장자에 맞는 리더로 읽기 (.xlsx / .hwp) */
  function readFile(arrayBuffer, filename) { return /\.hwp$/i.test(filename || '') ? readHwp(arrayBuffer, filename) : readWorkbook(arrayBuffer, filename); }

  // ───────────────────────── 시간표 구조 해석 ─────────────────────────
  const TIME_RE = /^\d{1,2}:\d{2}$/;
  // '8:30', '09:10', 엑셀 시간값(0.3333…=8:00) 모두 'H:MM'으로
  function normTime(s) {
    s = String(s).trim();
    const m = /^(\d{1,2}):(\d{2})(?::\d{2})?$/.exec(s);
    if (m) return `${parseInt(m[1], 10)}:${m[2]}`;
    if (/^0?\.\d+$/.test(s)) {
      const mins = Math.round(parseFloat(s) * 1440);
      return `${Math.floor(mins / 60)}:${String(mins % 60).padStart(2, '0')}`;
    }
    return null;
  }

  const HEADER_IGNORE_RE = /고정지원|검색|부도|기구|패널티|비고정|연차자/;
  const HALFDAY_RE = /^(AM|PM|오전|오후|오전반차|오후반차|반차)$/i;

  /** 시트 → 시간표 구조. 팀마다 서식이 달라 위치를 자동으로 찾는다.
   *  - 시간 열: A~C열 중 시간값이 가장 많은 열 (2층 일부 팀은 B열)
   *  - 헤더 행: 첫 시간 행 바로 위쪽에서 칸이 3개 이상 찬 행
   *  - 날짜·팀·PT/OT: 헤더 위 제목 칸에서 찾고, 없으면 파일명에서
   */
  function interpretSchedule(wb) {
    const { cells, maxRow, maxCol } = wb.sheet;
    const cellAt = (col, row) => cells[indexToColLetter(col) + row];
    const fname = wb.filename || '';

    let timeCol = 1, best = 0;
    for (let c = 1; c <= 3; c++) {
      let n = 0;
      for (let r = 1; r <= maxRow; r++) { const x = cellAt(c, r); if (x && normTime(x.text)) n++; }
      if (n > best) { best = n; timeCol = c; }
    }
    let firstRow = 0;
    for (let r = 1; r <= maxRow; r++) { const x = cellAt(timeCol, r); if (x && normTime(x.text)) { firstRow = r; break; } }
    const rowCount = r => { let n = 0; for (let c = timeCol + 1; c <= maxCol; c++) if (cellAt(c, r)) n++; return n; };
    let headerRow = Math.max(1, firstRow - 1);
    while (headerRow > 1 && rowCount(headerRow) < 3) headerRow--;
    // 헤더가 두 줄(이름 / 월수금·화목)인 서식이면 윗줄을 헤더로
    if (headerRow > 1) {
      let all = true, n = 0;
      for (let c = timeCol + 1; c <= maxCol; c++) { const x = cellAt(c, headerRow); if (x) { n++; if (!/^[월화수목금\/,\s]+$/.test(x.text)) all = false; } }
      if (n && all && rowCount(headerRow - 1) >= 3) headerRow--;
    }

    // 제목 영역
    let dateText = '', dateKey = '', team = null, kind = null;
    for (let r = 1; r < headerRow || r === 1; r++) {
      for (let c = 1; c <= Math.min(maxCol, 6); c++) {
        const cell = cellAt(c, r); if (!cell) continue;
        const t = cell.text;
        const dm = /(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일/.exec(t);
        if (dm && !dateKey) { dateKey = `${dm[1]}-${dm[2].padStart(2, '0')}-${dm[3].padStart(2, '0')}`; dateText = t.replace(/\s+/g, ' ').trim(); }
        const tm = /(\d+)\s*팀/.exec(t);
        if (tm && team == null && !/FES/.test(t)) team = parseInt(tm[1], 10);
        if (!kind) { if (/작업치료|OT/.test(t)) kind = 'OT'; else if (/물리치료|PT/.test(t)) kind = 'PT'; }
      }
    }
    // 파일명 보조 ('PT 시간표 2026.12.21 월 (7팀)…')
    const fd = /(\d{4})[.\s]+(\d{1,2})\.(\d{1,2})/.exec(fname);
    const fileDateKey = fd ? `${fd[1]}-${fd[2].padStart(2, '0')}-${fd[3].padStart(2, '0')}` : '';
    const ft = /(\d+)\s*팀/.exec(fname);
    const fileTeam = ft ? parseInt(ft[1], 10) : null;
    const fileKind = /^\s*OT|작업/i.test(fname) ? 'OT' : (/^\s*PT|물리/i.test(fname) ? 'PT' : null);
    const notes = [];
    // 날짜는 파일명 우선: 시트 제목 날짜는 전날 파일을 복사해 쓰다 안 고친 경우가 실제로 있음
    if (fileDateKey && dateKey !== fileDateKey) {
      if (dateKey) notes.push(`시트 날짜(${dateKey})와 파일명 날짜(${fileDateKey})가 다름 — 파일명 기준`);
      dateKey = fileDateKey; dateText = fileDateKey + ' (파일명)';
    }
    if (team == null) team = fileTeam;
    else if (fileTeam != null && fileTeam !== team && !/병동\s*시간표/.test(fname)) notes.push(`시트 팀(${team}팀)과 파일명 팀(${fileTeam}팀)이 다름 — 시트 기준`);

    // 병동팀 시간표: 헤더가 '이름(5)⏎PT' / '이름(4)⏎OT' — PT·OT 치료사가 한 시트에 섞여 있다
    const headLast = c => { const h = cellAt(c, headerRow); if (!h) return ''; const ls = h.text.split('\n').map(x => x.trim()).filter(Boolean); return ls.length > 1 ? ls[ls.length - 1].toUpperCase() : ''; };
    let wardCols = 0;
    for (let c = timeCol + 1; c <= maxCol && firstRow; c++) if (/^(PT|OT)$/.test(headLast(c))) wardCols++;
    const ward = wardCols >= 3;
    if (ward) {
      const fw = /(\d+)\s*병동/.exec(fname);
      let label = fw ? fw[1] : '';
      if (!label) for (let c = timeCol + 1; c <= maxCol; c++) { const g = cellAt(c, headerRow - 1); const gm = g && /(\d+)\s*병동/.exec(g.text); if (gm) label += gm[1]; }
      team = (label || '') + '병동'; kind = '병동';
    }
    // 열 분류
    const columns = []; // {col, letter, name, kind:'therapist'|'fes'|'ignore', fesKey, grey, hasParen}
    let hasFesCol = false;
    for (let c = timeCol + 1; c <= maxCol && firstRow; c++) {
      const h = cellAt(c, headerRow);
      const letter = indexToColLetter(c);
      if (!h) { columns.push({ col: c, letter, name: '', kind: 'ignore', reason: '헤더 없음' }); continue; }
      const text = h.text.trim();
      const fes = /^FES\s*(\d+)\s*-\s*(\d)/.exec(text);
      if (fes) { hasFesCol = true; columns.push({ col: c, letter, name: text, kind: 'fes', fesKey: `${fes[1]}-${fes[2]}` }); continue; }
      if (HEADER_IGNORE_RE.test(text)) { columns.push({ col: c, letter, name: text, kind: 'ignore', reason: text }); continue; }
      const grey = h.runs.every(r => r.font.isGrey);
      if (ward) {
        const sub = headLast(c);
        if (!/^(PT|OT)$/.test(sub)) { columns.push({ col: c, letter, name: text.replace(/\s+/g, ' '), kind: 'ignore', reason: 'PT/OT 표시 없음' }); continue; }
        columns.push({ col: c, letter, name: text.replace(/\s+/g, ' '), kind: 'therapist', grey, hasParen: false, sub });
        continue;
      }
      // 괄호(통증·병동팀 등)나 '4병동팀' 꼬리표 = 자동 제외 대상. 단 (AM)/(PM)/반차는 근무하는 사람이므로 제외하지 않음
      const pm = /[(（]([^)）]*)[)）]?/.exec(text);
      const hasParen = (!!pm && !HALFDAY_RE.test(pm[1].trim())) || /병동/.test(text);
      columns.push({ col: c, letter, name: text.replace(/\s+/g, ' '), kind: 'therapist', grey, hasParen });
    }
    if (!kind) kind = fileKind || (hasFesCol ? 'PT' : 'PT');

    // 시간 행
    const rows = []; // {row, time, label}
    for (let r = headerRow + 1; r <= maxRow && firstRow; r++) {
      const a = cellAt(timeCol, r);
      if (!a) continue;
      const raw = a.text.trim();
      const time = normTime(raw);
      if (time) rows.push({ row: r, time, label: time });
      else if (/건수/.test(raw)) break; // 건수 행 이후는 무시
      else rows.push({ row: r, time: null, label: raw, skip: true }); // 점심 등
    }
    if (wb.hlCount) notes.push(`형광펜 ${wb.hlCount}글자 인식 — 뒷부도(회색)로 처리`);
    return { filename: fname, dateText, dateKey, team, kind, ward, headerRow, timeCol, columns, rows, cells, cellAt, notes };
  }

  // ───────────────────────── 셀 내용 → 라인 ─────────────────────────
  // 런(run)을 줄 단위로 쪼개 각 줄에 글꼴 속성 부여
  function cellToLines(cell) {
    if (!cell) return [];
    const lines = [];
    let cur = { text: '', cf: [] }; // cf: 글자마다의 글꼴 — 한 줄을 여러 명으로 나눠도 각자의 색·취소선을 잃지 않게
    for (const run of cell.runs) {
      const parts = run.text.replace(/[\uFF01-\uFF5E]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0)).split('\n'); // 전각 문자('Ｎ', '／') → 반각
      parts.forEach((p, i) => {
        if (i > 0) { lines.push(cur); cur = { text: '', cf: [] }; }
        cur.text += p;
        for (let k = 0; k < p.length; k++) cur.cf.push(run.font);
      });
    }
    lines.push(cur);
    // 'F홍길동,F김철수' 처럼 쉼표로 이어 쓴 이름들은 한 명씩 나눈다 (낮병동)
    const split = [];
    const F_ONE = 'F\\/?[가-힣]{2,5}[A-EG-Z]?(?:\\([^)]*\\))?';
    const MULTI = /^\s*(?:\d{3,4}\s+)?[*\/]?[A-Z][가-힣]{2,5}[A-Z]?(?:\s+[*\/]?[A-Z][가-힣]{2,5}[A-Z]?)+\s*$/; // '1445 G홍길동 G김철수'
    const F_LINE = new RegExp('^(' + F_ONE + '(?:[\\s,，]*' + F_ONE + ')*)[\\s,，]*(-?\\s*\\d+팀)?$');
    for (const l of lines) {
      // 'F홍길동F김철수', 'F/홍길동(월수금)', 'F홍길동,F김철수  F이영희 3팀' → 한 명씩. 'F/이름' 은 회복기 F 환자라 '/F이름' 으로 바꿔 읽는다
      const fm = F_LINE.exec(l.text.trim());
      const off = l.text.length - l.text.trimStart().length;
      const names = fm ? Array.from(fm[1].matchAll(new RegExp(F_ONE, 'g'))) : [];
      if (names.length > 1 || (names.length === 1 && names[0][0][1] === '/')) {
        names.forEach(n => split.push(Object.assign(subLine(l, off + n.index, n[0].length), { text: n[0].replace(/^F\//, '/F') })));
        if (fm[2]) split.push(subLine(l, l.text.lastIndexOf(fm[2]), fm[2].length));
        continue;
      }
      if (MULTI.test(l.text)) { for (const m of l.text.matchAll(/\S+/g)) split.push(subLine(l, m.index, m[0].length)); continue; }
      const parts = Array.from(l.text.matchAll(/[^,，]+/g)).map(m => { const x = m[0].replace(/^[.\s]+/, ''); return subLine(l, m.index + m[0].length - x.length, x.trimEnd().length); }).filter(p => p.text);
      if (parts.length > 1 && parts.every(p => /^[*\/]?[A-Z]?[가-힣]{2,5}[A-Z]{0,2}$/.test(p.text))) split.push(...parts);
      else split.push(l);
    }
    return split.map(l => {
      const a = l.text.length - l.text.trimStart().length, text = l.text.trim();
      return withFont({ text, raw: l.text, cf: l.cf.slice(a, a + text.length) }, cell.cellFont);
    }).filter(l => l.text.length > 0);
  }
  // 줄의 일부(글자 위치 start 부터 len 글자)를 글꼴 정보와 함께 잘라 낸다
  function subLine(l, start, len) { return { text: l.text.slice(start, start + len), cf: l.cf.slice(start, start + len) }; }
  // 글자별 글꼴(cf) → 줄의 색·회색·취소선. 공백은 빼고, 모든 글자가 회색(취소선)일 때만 회색(취소선)으로 본다
  function withFont(l, fallback) {
    const fonts = l.cf.filter((x, i) => /\S/.test(l.text[i] || ''));
    const f = fonts[0] || fallback;
    return Object.assign(l, { color: f.color, isGrey: fonts.length ? fonts.every(x => x.isGrey) : f.isGrey, strike: fonts.length ? fonts.every(x => x.strike) : f.strike });
  }

  // ───────────────────────── 라인 해석 ─────────────────────────
  const FES_TOKEN_RE = /FES\s*(\d+)\s*-\s*(\d)(?:\s*[,.]\s*(\d)(?!\d))?/g;
  const NAME_RE = /^([A-Z]?)([가-힣]{2,5})([A-Z]{0,2})$/; // 접두1 + 이름(2~5자, 5자 외국인 한글표기 포함) + 접미0~2
  // 장비·주석 단어 판정: 영문 포함 단어는 부분일치, 한글 단어는 '단어로 시작하고 바로 뒤에 한글이 없을 때'(이름 오인 방지)
  function isIgnoredBy(core, w) {
    if (!w) return false;
    if (/[A-Za-z]/.test(w)) return core.toUpperCase().includes(w.toUpperCase());
    if (!core.startsWith(w)) return false;
    const next = core.charAt(w.length);
    return !/[가-힣]/.test(next);
  }
  function stripMarks(s) { return s.replace(/^\s*\d{3,4}\s+(?=[*\/가-힣A-Z])/, '').replace(/^[*\/\s,，]+/, '').replace(/^낮\s+/, '').replace(/[,，]+$/, '').trim(); } // '*낮 홍길동' = 낮병동 환자 표시

  // 외국인 이름(영문): 'ALEX N'(접미 코드), 'G ALEX'(접두 1대다), 'ALEX'
  const LATIN_RE = /^(?:([A-Z])\s+)?([A-Za-z]{3,})(?:\s+([A-Z]{1,2}))?$/;
  const latinWords = cfg => [...(cfg.equipmentWords || []), ...(cfg.ignoreWords || [])].filter(w => /[A-Za-z]/.test(w));

  /** 한 줄을 이름부 / 주석부로 분리.
   *  '/홍길동G RG (월수금)' → name '홍길동G', equipment(RG는 주석이라 false)
   *  '*김철수 ESWT S'      → name '김철수', equipment true
   *  '/이영희GRG'           → name '이영희G'
   *  '*박민수B RT3'         → name '박민수B', equipment true (평가코드)
   *  '최지우E1'             → name '최지우', equipment true
   *  '*(일)정하나'          → name '정하나'
   *  '/강다온B N'           → name '강다온BN'
   */
  function splitLine(core, cfg) {
    let s = core.replace(/^\([^)]*\)\s*/, '').replace(/\s*\([^)]*\)$/, ''); // 선행 괄호 (일), 붙은 꼬리 괄호 'G이영희B(월수금)' 제거
    const tokens = s.split(/\s+/).filter(Boolean);
    let name = tokens.shift() || '';
    let equipment = false;
    const eqWords = (cfg.equipmentWords || []), lw = latinWords(cfg);
    for (const t of tokens) {
      if (eqWords.some(w => isIgnoredBy(t, w))) { equipment = true; break; }
      if (lw.some(w => isIgnoredBy(t, w))) break;              // RG, OS 등 주석
      if (/\d/.test(t)) { equipment = true; break; }            // RT3 등 평가코드
      if (/^[A-Z]{1,2}$/.test(t) && (/[A-Z]*$/.exec(name)[0].length + t.length) <= 2) { name += t; continue; } // 띄어쓴 치료코드(접미 최대 2글자)
      break;                                                    // 그 외 주석
    }
    // 이름부 뒤에 붙은 영문/숫자 꼬리 정리
    const m = /^([A-Z]?)([가-힣]{2,5}|[A-Za-z]{3,})([A-Za-z0-9-]*)$/.exec(name);
    if (m) {
      let tail = m[3];
      for (const w of lw) { // 'GRG' → 'G', 'sEMG-A' → ''
        const i = tail.toUpperCase().indexOf(w.toUpperCase());
        if (i >= 0) { if (eqWords.includes(w)) equipment = true; tail = tail.slice(0, i); }
      }
      const ev = /^([A-Z]{0,2})[A-Z]\d+$/.exec(tail);         // 끝의 'E1' = 평가코드. 'E1' → 코드 없음, 'ZE1' → Z, 'BZE1' → BZ
      if (ev) { tail = ev[1]; if (!tail) equipment = true; }
      name = m[1] + m[2] + tail;
    }
    return { name, equipment };
  }
  function isEquipmentLine(line, cfg) {
    const core = stripMarks(line.text);
    if (!core) return false;
    const firstTok = core.replace(/^\([^)]*\)\s*/, '').split(/\s+/)[0] || '';
    const tokHasHangul = /[가-힣]/.test(firstTok);
    if ((cfg.equipmentWords || []).some(w => (/[A-Za-z]/.test(w) ? !tokHasHangul && isIgnoredBy(firstTok, w) : isIgnoredBy(firstTok, w)))) return true;
    // 'OS 6병동팀'처럼 주석 단어로 시작하는 줄은 장비 줄이 아니다
    if (!tokHasHangul && (cfg.ignoreWords || []).some(w => /[A-Za-z]/.test(w) && isIgnoredBy(firstTok, w))) return false;
    return splitLine(core, cfg).equipment;
  }
  function classifyLine(line, cfg, mode, ctx) {
    // mode: 'therapist' | 'fes'(FES열: 이름만, 전부 환자)   ctx.hasEquipment: 같은 칸에 장비명 줄이 있음
    ctx = ctx || {};
    const text = line.text;
    const fesTokens = [];
    for (const m of text.matchAll(FES_TOKEN_RE)) for (const sl of [m[2], m[3]]) if (sl) fesTokens.push({ team: parseInt(m[1], 10), slot: parseInt(sl, 10), key: `${m[1]}-${sl}` }); // 'FES6-1,2' = 6-1 과 6-2
    if (fesTokens.length) return { type: 'fes', tokens: fesTokens, line };
    if (/^[*\/\s]*FES\s*$/i.test(text)) return { type: 'note', line, bareFes: true }; // 번호 없는 FES
    const core = stripMarks(text).replace(/^([A-Z]?[가-힣]{2,5})([a-z]{1,2})(?=$|[\s(])/, (_, n, x) => n + x.toUpperCase()); // '홍길동z' = '홍길동Z'
    if (!core) return { type: 'skip', line };
    if (/^●/.test(core) || /[:：]$/.test(core)) return { type: 'note', line }; // 칸 아래 메모('● Hold : …', '기구:')
    // 줄 전체가 장비/주석인지: 첫 토큰 기준으로 판정 (이름 뒤에 붙은 'GRG' 같은 꼬리는 splitLine에서 처리)
    const firstTok = core.replace(/^\([^)]*\)\s*/, '').split(/\s+/)[0] || '';
    const tokHasHangul = /[가-힣]/.test(firstTok);
    const wordHits = w => (/[A-Za-z]/.test(w) ? !tokHasHangul && isIgnoredBy(firstTok, w) : isIgnoredBy(firstTok, w));
    if ((cfg.equipmentWords || []).some(wordHits)) return { type: 'note', line, equipment: true };
    if (cfg.ignoreWords.some(wordHits)) return { type: 'note', line };
    if (/^[\d\s:]+$/.test(core) || /^\(.*\)?$/.test(core) || /^-?\d+(병동)?팀$/.test(core)) return { type: 'note', line };
    if (!tokHasHangul && /\d/.test(firstTok)) return { type: 'note', line }; // E1, GE1, 1335
    const hadSlash = /^\s*[*\/]/.test(text);
    const sp = splitLine(core, cfg);
    const hasEquipment = ctx.hasEquipment || sp.equipment;
    let prefix, name, suffix;
    const m = NAME_RE.exec(sp.name);
    if (m) { [, prefix, name, suffix] = m; }
    else {
      const lm = LATIN_RE.exec(core);
      if (!lm) return { type: 'note', line, odd: true };
      prefix = lm[1] || ''; name = lm[2]; suffix = lm[3] || '';
    }
    if (mode === 'fes') {
      // FES열: 접두/접미 무시, 이름만 환자. 동명이인 표기는 접미 1글자
      return { type: 'patient', kind: 'group', name, dup: suffix.slice(0, 1) || '', code: 'FES', line, hadSlash };
    }
    if (prefix) {
      const known = cfg.groupPrefixes.includes(prefix);
      return { type: 'patient', kind: 'group', name, dup: suffix.slice(0, 1) || '', code: prefix, known, line, hadSlash };
    }
    let dup = '', code = '';
    if (suffix.length === 2) { dup = suffix[0]; code = suffix[1]; }
    else if (suffix.length === 1) { if (hasEquipment) dup = suffix; else code = suffix; } // 장비 칸이면 알파벳 1글자는 동명이인
    const known = code ? cfg.oneCodes.includes(code) : false;
    return { type: 'patient', kind: 'one', name, dup, code, known, isFesOne: code === 'F', line, hadSlash, shortName: name.length === 2 };
  }

  // ───────────────────────── OT 라인 해석 ─────────────────────────
  const escRe = x => x.replace(/[.*+?^(){}|[\]\\$]/g, '\\$&');
  /** OT 한 줄 → 환자 / 코드줄 / 주석.
   *  '/홍길동S' '/홍길동BVD' '/홍길동E R5' '홍길동족저압3' → 환자
   *  'SE2' 'r-TMS' 'NC' 'OS' → 코드줄(바로 위 환자의 코드)
   *  '(월수금)' '0905' '1-1' '-9팀' '인모션(월수)' → 주석
   */
  function classifyLineOT(line, cfg) {
    const core = stripMarks(line.text);
    if (!core) return { type: 'skip', line };
    const s = core.replace(/^\([^)]*\)\s*/, '');
    if (!s || /^[\d(（\-~.]/.test(s)) return { type: 'note', line };
    const codes = (cfg.otCodes || []).slice().sort((x, y) => y.length - x.length);
    const eq = cfg.equipmentWords || [];
    if (!/^[가-힣]/.test(s)) {
      // 영문 시작: 3글자 이상 순수 영문 이름(+코드)이면 외국인 환자, 아니면 코드줄
      const lm = /^([A-Za-z]{3,})(?:\s+([A-Za-z0-9-]{1,8}))?$/.exec(s);
      const up = s.toUpperCase();
      const looksCode = [...codes, ...eq.filter(w => /[A-Za-z]/.test(w))].some(w => w.length >= 2 && up.startsWith(w.toUpperCase()));
      if (!lm || looksCode) return { type: 'note', line, codeLine: s.split(/[\s(（]/)[0] };
      return { type: 'patient', kind: 'one', name: lm[1], dup: '', code: (lm[2] || '').toUpperCase(), tail: lm[2] || '', known: true, line };
    }
    const firstTok = s.split(/\s+/)[0];
    const noteWords = [...eq, ...(cfg.ignoreWords || []), ...(cfg.otNoteWords || [])].filter(w => /[가-힣]/.test(w));
    if (noteWords.some(w => isIgnoredBy(firstTok, w))) return { type: 'note', line };
    let body = s.replace(/[(（][^)）]*[)）]?/g, ' ');
    let glued = '';
    for (const w of noteWords) { const i = body.indexOf(w); if (i >= 2) { glued = w; body = body.slice(0, i); break; } } // '홍길동족저압3'
    const m = /^([가-힣]{2,5})([A-Za-z0-9\-\s.]*)/.exec(body);
    if (!m) return { type: 'note', line, odd: true };
    const name = m[1];
    // 꼬리: '.S' 'B S' 'E R5' → 붙여 읽고, 'R5 1-2' 의 '1-2' 같은 회차 표기는 버린다
    const toks = m[2].replace(/\./g, ' ').trim().split(/\s+/).filter(Boolean);
    let tail = toks[0] || '';
    if (toks[1] && tail.length <= 1 && /^[A-Za-z][A-Za-z0-9-]*$/.test(toks[1])) tail += toks[1];
    let dup = '', code = '';
    for (const c of codes) {
      const mm = new RegExp('^([A-Z]?)(' + escRe(c) + '\\d*)$', 'i').exec(tail);
      if (mm) { dup = mm[1].toUpperCase(); code = c; break; }
    }
    if (!code && /^[A-Z]$/.test(tail)) dup = tail;
    if (!code && glued) code = glued;
    return { type: 'patient', kind: 'one', name, dup, code, tail, known: true, line };
  }

  // ───────────────────────── 카운팅 ─────────────────────────
  /** 부도 판정. 이름 앞 '/' = 회복기 환자, 없으면 비회복기.
   *  회복기:   회색+취소선 = 부도(0) / 검정(비회색)+취소선 = 앞반부도(0.5) / 회색(취소선 없음) = 뒷반부도(0.5)
   *  비회복기: 회색 = 부도(0). 반부도 개념 없음 → 비회복기에 취소선만 있으면 '판독주의'로 표시하고 0.5로 센다
   *  반환: {w, label}
   */
  function weightOf(line, isRecovery) {
    const grey = line.isGrey, strike = line.strike;
    if (isRecovery) {
      if (grey && strike) return { w: 0, label: '부도' };
      if (strike) return { w: 0.5, label: '앞반부도' };
      if (grey) return { w: 0.5, label: '뒷반부도' };
      return { w: 1, label: '' };
    }
    if (grey) return { w: 0, label: '부도' };
    if (strike) return { w: 0.5, label: '취소선?', odd: true };
    return { w: 1, label: '' };
  }
  function isRecoveryLine(line) { const t = line.text.replace(/^\s*\d{3,4}\s+/, ''); return /^\s*\*?\s*\//.test(t) || /^\s*\/\s*\*/.test(t); }

  /** 이 시간표의 치료사 칸이 참조하는 타팀 번호 목록 (FES 교차참조) → 같이 올려야 하는 파일 */
  /** FES 열이 없는 시트(낮 2팀)의 FES 칸을 풀어 준다. 낮 2팀 치료사가 다른 팀 FES를 대신 볼 때 이렇게 적는다:
   *    'FES3-1 FES3-2⏎홍길동 /김철수C⏎-3팀'  → 이름은 FES3-n 의 명단. 건수는 FES3-n 에서 이미 세므로 다시 세지 않는다 (role 'list')
   *    '/홍길동(화목) 김철수⏎-6팀', 'FES 홍길동 -6팀' → 번호가 없으므로 적힌 이름을 1대다로 센다 (role 'name')
   *  반환: [{line, role?}] — role 없는 줄은 평소대로 해석 */
  function expandFesCell(lines) {
    if (!lines.some(l => /FES/.test(l.text) || /^\s*F\/?[가-힣]{2}/.test(l.text))) return lines.map(line => ({ line }));
    const NM = '[*\\/]?F?\\/?[가-힣]{2,5}[A-Z]?(?:\\([^)]*\\))?';
    const NAMES = new RegExp('^' + NM + '(?:[\\s,，]+' + NM + ')*$');
    const out = []; let token = false, bare = false, pending = [];
    for (const line of lines) {
      let t = line.text.trim(), tail = '', head = '', off = 0;
      const cut = (start, len) => Object.assign({}, line, withFont(subLine(line, start, len), line));
      const tm = /(?:^|\s)(-?\s*\d+\s*팀)$/.exec(t);
      if (tm) { tail = tm[1]; t = t.slice(0, tm.index).trimEnd(); }
      const hm = /^(?:FES\s*\d+\s*-\s*\d(?:\s*[,.]\s*\d(?!\d))?\s*)+/.exec(t);
      if (hm) { head = hm[0].trim(); t = t.slice(hm[0].length); off += hm[0].length; }
      const bm = !hm && /^FES\s+(?=[*\/가-힣])/.exec(t);
      if (bm) { t = t.slice(bm[0].length); off += bm[0].length; }
      t = t.replace(/[,，]+$/, '');
      const isNames = t && NAMES.test(t) && !/^(월수금|화목)/.test(t);
      if (t && !isNames) { out.push({ line }); continue; }      // 주석·코드 등
      if (head) { token = true; bare = false; pending = []; out.push({ line: cut(0, head.length) }); }
      if (bm) { token = false; bare = true; pending = []; }
      if (isNames) {
        const names = Array.from(t.matchAll(new RegExp(NM, 'g')));
        if (!head && names.every(n => /^[*\/]?F/.test(n[0]))) { token = false; bare = false; pending = []; out.push({ line: cut(off, t.length) }); }
        else for (const n of names) {
          const o = { line: cut(off + n.index, n[0].length) };
          if (token) o.role = 'list'; else if (bare) o.role = 'name'; else pending.push(o);
          out.push(o);
        }
      }
      if (tail) {
        pending.forEach(o => { o.role = 'name'; });
        token = false; bare = false; pending = [];
        out.push({ line: cut(line.text.length - tail.length, tail.length) });
      }
    }
    return out;
  }

  function referencedTeams(sch) {
    const set = new Set();
    for (const col of sch.columns) {
      if (col.kind !== 'therapist') continue;
      for (const row of sch.rows) {
        if (row.skip) continue;
        const cell = sch.cellAt(col.col, row.row);
        if (!cell) continue;
        for (const m of cell.text.matchAll(FES_TOKEN_RE)) { const t = parseInt(m[1], 10); if (t !== sch.team) set.add(t); }
      }
    }
    return Array.from(set).sort((a, b) => a - b);
  }

  /**
   * schedules: interpretSchedule 결과 배열(여러 팀·여러 날짜가 섞여 있어도 됨)
   * target: 카운팅할 시간표 객체(또는 팀 번호)
   * cfg: 설정
   */
  function analyze(schedules, target, cfg) {
    cfg = Object.assign({}, DEFAULTS, cfg || {});
    if (typeof target === 'number') { const n = target; target = schedules.find(s => s.team === n); if (!target) throw new Error(n + '팀 시간표가 없습니다'); }
    if (!target) throw new Error('시간표가 없습니다');
    const targetOT = target.kind === 'OT';
    const targetHasFes = target.ward || target.columns.some(c => c.kind === 'fes');
    // 같은 날짜·같은 종류(PT/OT)의 시간표만 교차참조 대상
    const byTeam = {};
    schedules.forEach(s => { if (s.kind === target.kind && (s.dateKey || '') === (target.dateKey || '')) byTeam[s.team] = s; });
    byTeam[target.team] = target;
    const refTeams = {}; // team → {missing}

    const toItem = (ln, c) => { const wo = weightOf(ln, isRecoveryLine(ln)); return Object.assign({}, c, { line: ln, weight: wo.w, wlabel: wo.label }); };
    // FES 열이 없는 시트(낮 2팀)가 'F홍길동 F김철수 -3팀' 처럼 toTeam 에 넘긴 F 환자. 비고정·기구 지원 열과 연차(회색) 치료사 열에서 찾는다
    function handedTo(sch, toTeam, time) {
      const row = sch.rows.find(r => r.time === time), items = [], refs = [];
      if (row) for (const c of sch.columns) {
        if (c.kind === 'therapist' && !c.grey) continue;
        let block = [], hit = false;
        for (const ln of cellToLines(sch.cellAt(c.col, row.row))) {
          const t = /^-\s*(\d+)\s*팀/.exec(ln.text);
          if (t) { if (parseInt(t[1], 10) === toTeam) { items.push(...block); hit = hit || block.length > 0; } block = []; continue; }
          const m = /^F([가-힣]{2,5})([A-Z]?)$/.exec(stripMarks(ln.text));
          if (m) block.push(toItem(ln, { type: 'patient', kind: 'group', name: m[1], dup: m[2], code: 'FES' }));
        }
        if (hit) refs.push(c.letter + row.row);
      }
      return { items, refs };
    }
    function ownFesItems(sch, time) {
      const row = sch.rows.find(r => r.time === time), out = [];
      if (row) for (const c of sch.columns) if (c.kind === 'fes') for (const ln of cellToLines(sch.cellAt(c.col, row.row))) { const k = classifyLine(ln, cfg, 'fes'); if (k.type === 'patient') out.push(toItem(ln, k)); }
      return out;
    }
    // sch 의 이 시간에 'FES2-1' 처럼 FES 열 없는 팀을 보는 치료사가 있으면, 그 환자들은 그 치료사 몫 → sch 의 FES 열에서는 뺀다
    function borrowed(sch, time) {
      const row = sch.rows.find(r => r.time === time), teams = new Set(), names = new Set();
      if (row) for (const c of sch.columns) if (c.kind === 'therapist') { const x = sch.cellAt(c.col, row.row); if (x) for (const m of x.text.matchAll(FES_TOKEN_RE)) { const t = parseInt(m[1], 10), o = byTeam[t]; if (o && t !== sch.team && !o.columns.some(q => q.kind === 'fes')) { const h = handedTo(o, sch.team, time); if (h.items.length) { teams.add(t); h.items.forEach(i => names.add(i.name)); } } } }
      // 이름 표기가 서로 달라(오타) 우리 팀 FES 열에서 못 찾은 인원 수
      const own = names.size ? ownFesItems(sch, time) : [];
      return { teams, names, unmatched: Array.from(names).filter(n => !own.some(o => o.name === n)).length };
    }

    // FES 조회: 팀/슬롯/시간 → 환자 항목들
    function fesPatients(team, slot, time) {
      const sch = byTeam[team];
      if (team !== target.team) refTeams[team] = { missing: !sch };
      if (!sch) return { missing: true, items: [] };
      const col = sch.columns.find(c => c.kind === 'fes' && c.fesKey === team + '-' + slot);
      const row = sch.rows.find(r => r.time === time);
      if (!col && row && !sch.columns.some(c => c.kind === 'fes')) {
        // 슬롯 구분이 없으므로 첫 슬롯(FESn-1)에 전부 싣고 나머지 슬롯은 0.
        const h = handedTo(sch, target.team, time);
        const own = ownFesItems(target, time);
        const items = slot !== 1 ? [] : h.items.map(it => own.find(o => o.name === it.name) || it); // 부도 표시는 우리 팀 FES 열에 적힌 쪽을 우선
        return { missing: false, items, ref: team + '팀 ' + (h.refs.join('·') || time + ' 해당 칸 없음') + (slot !== 1 ? ' (FES' + team + '-1에 합산)' : ''), notFound: !h.refs.length };
      }
      if (!col || !row) return { missing: true, items: [], detail: !col ? 'FES' + team + '-' + slot + ' 열 없음' : team + '팀 ' + time + ' 행 없음' };
      const cell = sch.cellAt(col.col, row.row);
      let items = [];
      const bor = borrowed(sch, time);
      for (const ln of cellToLines(cell)) {
        const mk = /^\(?\s*(?:FES\s*(\d+)|(\d+)\s*팀)\s*\)?$/.exec(ln.text); // '(FES2)', '2팀' = 위에 적힌 환자가 2팀에서 넘어왔다는 표시
        if (mk) { if (bor.teams.has(parseInt(mk[1] || mk[2], 10))) for (let k = bor.unmatched; k > 0 && items.length; k--) items.pop(); continue; } // 오타로 이름이 안 맞는 인원만큼만 뺀다
        const c = classifyLine(ln, cfg, 'fes');
        if (c.type === 'patient' && !bor.names.has(c.name)) items.push(toItem(ln, c));
      }
      return { missing: false, items, ref: team + '팀 ' + col.letter + row.row, empty: !cell };
    }

    const therapists = [];
    const warnings = [];
    const overrides = cfg.columnOverrides || {};
    for (const col of target.columns) {
      if (col.kind !== 'therapist') continue;
      const isOT = col.sub ? col.sub === 'OT' : targetOT; // 병동팀 시트는 열마다 PT/OT
      const autoExcluded = col.grey || (cfg.excludeHeaderWithParen && col.hasParen);
      const override = overrides[col.letter]; // true=강제 제외, false=강제 포함
      const excluded = override === undefined ? autoExcluded : override;
      const reason = !excluded ? '' : (override === true ? '수동 제외' : (col.grey ? '연차(회색 헤더)' : '헤더 괄호·병동'));
      const th = { col, name: col.name, sub: col.sub || target.kind, excluded, autoExcluded, excludeReason: reason, one: 0, group: 0, oneOther: 0, oneFes: 0, groupOther: 0, cells: [] };
      for (const row of target.rows) {
        const cell = target.cellAt(col.col, row.row);
        const entry = { row, ref: col.letter + row.row, lines: [], one: 0, group: 0, skipped: !!row.skip };
        if (cell && !row.skip) {
          const expanded = !isOT && !targetHasFes ? expandFesCell(cellToLines(cell)) : null;
          const lines = expanded ? expanded.map(e => e.line) : cellToLines(cell);
          const ctx = isOT ? null : { hasEquipment: lines.some(l => isEquipmentLine(l, cfg)) };
          const outs = [];
          for (const [li, ln] of lines.entries()) {
            const role = expanded && expanded[li].role;
            let c = isOT ? classifyLineOT(ln, cfg) : classifyLine(ln, cfg, role ? 'fes' : 'therapist', ctx);
            if (role && c.type === 'patient') {
              c = Object.assign(c, { known: true });
              if (role === 'list') c = { type: 'note', line: ln, listed: c };
            }
            const rec = isRecoveryLine(ln);
            const wo = weightOf(ln, rec);
            const out = { text: ln.text, color: ln.color, isGrey: ln.isGrey, strike: ln.strike, type: c.type, weight: wo.w, wlabel: wo.label, wodd: wo.odd, recovery: rec, tag: '', c };
            if (c.type === 'patient') { out.name = c.name; out.code = c.code; out.dup = c.dup; out.kind = c.kind; out.known = c.known; }
            outs.push(out);
          }
          if (isOT) {
            // 코드줄('SE2', 'OS' …)을 바로 위 환자에 붙인다. 이름 뒤 알파벳 1글자뿐이었다면 그건 동명이인 표기
            let last = null;
            for (const o of outs) {
              if (o.type === 'patient') last = o;
              else if (o.c.codeLine && last && (!last.code || /^[A-Z]$/i.test(last.c.tail || ''))) {
                if (/^[A-Z]$/i.test(last.c.tail || '')) last.dup = last.c.tail.toUpperCase();
                last.code = o.c.codeLine.toUpperCase();
              }
            }
            // 같은 칸에 VT(설정값) 환자가 2명 이상이면 그 환자들은 1대다
            const gcodes = (cfg.otGroupCodes || []).map(x => x.toUpperCase());
            const isG = o => o.type === 'patient' && o.weight > 0 && gcodes.some(g => (o.code || '').toUpperCase().replace(/\d+$/, '') === g);
            const vt = outs.filter(isG);
            if (vt.length >= 2) vt.forEach(o => { o.kind = 'group'; o.groupCode = o.code; });
          }
          // 'FES' 바로 아래 줄이 'N병동팀'이면 메모로 본다 — 그 환자는 이 시트의 FES 열에 이미 적혀 있어 FESn-m 으로 세어진다
          outs.forEach((o, i) => { if (o.c.bareFes && outs[i + 1] && /병동팀?\s*$/.test(outs[i + 1].text)) o.c.bareFes = false; });
          { // 'FES3-1' 뒤의 명단을 그 토큰 줄에 붙여 둔다 (상대 팀 파일이 없을 때 명단으로 셈)
            let tk = null;
            for (const o of outs) { if (o.c.type === 'fes') { tk = o; o.listed = []; } else if (o.c.listed && tk) { o.tag = '명단'; tk.listed.push(o); } }
          }
          mergeBalance(outs, cfg);
          const seenFes = new Set(); // 같은 칸에서 'FES6-2'(빌려 온 환자를 옮겨 적은 열)와 'FES5-1'(원래 열)에 같은 환자가 있으면 한 번만
          for (const out of outs) {
            const c = out.c, w = out.weight; delete out.c;
            const where = col.name + ' ' + entry.ref;
            if (out.wodd && c.type === 'patient') warnings.push(where + ': "' + out.text + '" 비회복기인데 취소선 — 0.5로 처리, 확인 필요');
            const half = w === 0.5 ? ' ½ ' + out.wlabel : '';
            if (c.type === 'patient') {
              if (out.kind === 'one') {
                out.tag = out.merged ? '평형 합산' : w === 0 ? '부도' : '1:1' + half;
                if (c.isFesOne) out.tag += ' F';
                if (!out.known && w > 0) { out.tag += ' 기타'; out.other = true; }
                if (c.shortName && w > 0) out.odd = true;
                entry.one += w;
                if (!excluded) { th.one += w; if (out.other) th.oneOther += w; if (c.isFesOne) th.oneFes += w; }
              } else {
                out.tag = w === 0 ? '부도' : '1:다' + half + (out.groupCode ? ' ' + out.groupCode : '');
                if (!out.known && w > 0) { out.tag += ' 기타'; out.other = true; }
                entry.group += w;
                if (!excluded) { th.group += w; if (out.other) th.groupOther += w; }
              }
            } else if (c.type === 'fes') {
              out.fes = [];
              if (w === 0) { out.tag = 'FES 부도'; }
              else if (w === 0.5) { out.tag = 'FES ½ ' + out.wlabel; }
              else {
                for (const tk of c.tokens) {
                  let res = fesPatients(tk.team, tk.slot, row.time);
                  if (res.missing && out.listed && out.listed.length) {
                    const first = tk === c.tokens[0];
                    res = { missing: false, ref: '이 칸의 명단', items: first ? out.listed.map(o => ({ name: o.text, dup: '', weight: o.weight, wlabel: o.wlabel, line: o })) : [] };
                  }
                  const keyOfItem = it => it.name + '|' + (it.dup || '');
                  const fresh = res.items.filter(it => !seenFes.has(keyOfItem(it)));
                  fresh.forEach(it => seenFes.add(keyOfItem(it)));
                  res = Object.assign({}, res, { items: fresh });
                  const f = { key: 'FES' + tk.key, missing: res.missing, detail: res.detail, ref: res.ref, items: res.items.map(it => ({ name: it.name, dup: it.dup, weight: it.weight * w, isGrey: it.line.isGrey, strike: it.line.strike, wlabel: it.wlabel })) };
                  const sum = f.items.reduce((a, b) => a + b.weight, 0);
                  f.sum = sum;
                  entry.group += sum;
                  if (!excluded) th.group += sum;
                  if (res.notFound && tk.slot === 1) warnings.push(where + ': ' + f.key + ' → ' + tk.team + '팀 시트에서 ' + row.time + ' "F이름 -' + target.team + '팀" 칸을 찾지 못함 — 0으로 처리');
                  if (res.missing) warnings.push(where + ': ' + f.key + ' → ' + (res.detail || tk.team + '팀 파일 없음') + ' — 0으로 처리');
                  out.fes.push(f);
                }
                out.tag = '1:다 ' + out.fes.map(f => f.sum).reduce((a, b) => a + b, 0);
              }
            } else if (c.type === 'note') {
              if (c.bareFes && w > 0) { out.tag = 'FES?'; out.other = true; warnings.push(where + ': 번호 없는 "FES" — 어느 열인지 알 수 없어 0으로 처리, 확인 필요'); }
              else if (c.odd && w > 0) { out.tag = '판독불가'; out.other = true; warnings.push(where + ': "' + out.text + '" 판독 불가 — 0으로 처리'); }
            }
            entry.lines.push(out);
          }
        }
        th.cells.push(entry);
      }
      therapists.push(th);
    }
    const refs = Object.keys(refTeams).map(Number).sort((a, b) => a - b).map(t => ({ team: t, missing: refTeams[t].missing }));
    if (!cfg.skipDupCheck && !targetOT) warnings.push(...duplicateFes(target, therapists, Object.values(byTeam), cfg));
    return { target, therapists, warnings, refs, cfg };
  }

  /** 한 칸에 평형검사(족저압·체평형) 환자가 여러 명이면 한 명만 남기고 나머지 건수를 0으로 한다.
   *  검사 줄은 바로 위 환자의 것으로 본다. 부도가 섞여 있으면 건수가 가장 큰 환자를 남긴다(모두 부도면 0) */
  function mergeBalance(outs, cfg) {
    const has = t => (cfg.balanceWords || []).some(w => w && t.includes(w));
    const pts = []; let last = null;
    for (const o of outs) {
      if (o.type === 'patient') last = o;
      if (last && last.kind === 'one' && !pts.includes(last) && has(o.text)) pts.push(last);
    }
    if (pts.length < 2) return;
    const keep = pts.reduce((a, b) => (b.weight > a.weight ? b : a));
    pts.forEach(o => { if (o !== keep && o.weight > 0) { o.weight = 0; o.merged = true; } });
  }

  /** 같은 시간에 같은 FES 환자를 다른 치료사 칸(같은 팀·다른 팀)에서도 세고 있으면 알린다. 건수는 바꾸지 않는다.
   *  올라와 있는 같은 날짜·종류의 시간표끼리만 비교한다. 부도(0)는 제외 */
  function duplicateFes(target, therapists, sheets, cfg) {
    const collect = (sch, ths) => {
      const out = [];
      for (const th of ths) if (!th.excluded) for (const e of th.cells) {
        const items = new Map();
        for (const l of e.lines) for (const f of l.fes || []) for (const it of f.items) if (it.weight > 0) items.set(it.name + '|' + (it.dup || ''), it.name + (it.dup || ''));
        if (items.size) out.push({ team: sch.team, name: th.name, ref: e.ref, time: e.row.time, items });
      }
      return out;
    };
    const mine = collect(target, therapists);
    if (!mine.length) return [];
    const all = mine.slice();
    for (const s of sheets) {
      if (s === target) continue;
      const sub = Object.assign({}, cfg, { skipDupCheck: true, columnOverrides: (cfg.overridesOf && cfg.overridesOf(s)) || {} });
      all.push(...collect(s, analyze(sheets, s, sub).therapists));
    }
    const out = [];
    mine.forEach((m, i) => all.forEach((o, j) => {
      if (o === m || o.time !== m.time || (j < mine.length && j < i)) return; // 같은 팀 안의 짝은 한 번만
      const same = Array.from(m.items.keys()).filter(k => o.items.has(k));
      if (same.length) out.push(m.name + ' ' + m.ref + ': ' + m.time + ' FES 환자 ' + same.length + '명(' + same.map(k => m.items.get(k)).join(', ') + ')을 ' + o.team + '팀 ' + o.name + ' ' + o.ref + '에서도 셈 — 중복 확인 필요 (건수는 양쪽 모두 그대로)');
    }));
    return out;
  }

  root.PTCounter = { DEFAULTS, DEFAULT_GROUPS, readFile, readHwp, readWorkbook, interpretSchedule, cellToLines, classifyLine, classifyLineOT, isEquipmentLine, referencedTeams, analyze, normTime };
})(typeof window !== 'undefined' ? window : globalThis);
