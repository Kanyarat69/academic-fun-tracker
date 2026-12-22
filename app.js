const STORAGE_KEY = 'grade_tracker_v4_state';

let state = {
  hasLoadedData: false,
  cutoff: 60,
  fileName: '',
  selectedRound: 'ALL',
  availableRounds: [],
  faculties: [],
  courses: [],
  totals: {
    seats: 0,
    subjects: 0,
    passBefore: 0,
    passAfter: 0,
    failBefore: 0,
    failAfter: 0,
    f: 0,
    u: 0,
    fu: 0,
    ne: 0,
    i: 0,
    w: 0
  },
  facultySort: { key: 'failPct', dir: 'desc' },
  courseSort: { key: 'seats', dir: 'desc' },
  stagedWb: null,
  stagedSheet: ''
};

let failChart = null;
let fuChart = null;

document.addEventListener('DOMContentLoaded', () => {
  if (typeof Chart !== 'undefined') {
    Chart.defaults.font.family = "'Sarabun', sans-serif";
    Chart.defaults.color = '#334155';
  }
  const fileInput = document.getElementById('fileInput');
  if (fileInput) fileInput.addEventListener('change', handleFileSelect);
  setupDropzone();
  syncGate();
});

function setupDropzone() {
  const dz = document.getElementById('importDropzone');
  if (!dz) return;
  ['dragenter', 'dragover'].forEach(evt => {
    dz.addEventListener(evt, e => {
      e.preventDefault();
      e.stopPropagation();
      dz.classList.add('dragover');
    });
  });
  ['dragleave', 'drop'].forEach(evt => {
    dz.addEventListener(evt, e => {
      e.preventDefault();
      e.stopPropagation();
      dz.classList.remove('dragover');
    });
  });
  dz.addEventListener('drop', e => {
    const file = e.dataTransfer?.files?.[0];
    if (file) readWorkbookFile(file);
  });
}

function syncGate() {
  const loaded = Boolean(state.hasLoadedData);
  const emptyGate = document.getElementById('emptyGate');
  const dashboardContent = document.getElementById('dashboardContent');
  const btnReset = document.getElementById('btnResetData');
  const badge = document.getElementById('headerDataBadge');

  if (emptyGate) emptyGate.style.display = loaded ? 'none' : 'block';
  if (dashboardContent) dashboardContent.style.display = loaded ? 'block' : 'none';
  if (btnReset) btnReset.disabled = !loaded;
  if (badge) {
    badge.textContent = loaded
      ? `● ข้อมูล: ${state.fileName || 'นำเข้าแล้ว'} (${state.faculties.length} คณะ)`
      : '● รออัปโหลดไฟล์ข้อมูล';
  }
}

function switchPage(page) {
  if (!state.hasLoadedData) {
    showToast('กรุณาอัปโหลดไฟล์ Excel / CSV ก่อนใช้งาน', true);
    return;
  }
  document.querySelectorAll('.nav-tab').forEach(t => t.classList.toggle('active', t.dataset.page === page));
  ['overview', 'faculty', 'courses'].forEach(p => {
    const sec = document.getElementById(`page-${p}`);
    if (sec) sec.style.display = p === page ? 'block' : 'none';
  });
  const labels = {
    overview: 'มหาวิทยาลัย › ภาพรวม',
    faculty: 'มหาวิทยาลัย › วิเคราะห์รายคณะ',
    courses: 'มหาวิทยาลัย › วิเคราะห์ตามรายวิชา'
  };
  setText('breadcrumbText', labels[page] || 'มหาวิทยาลัย');
  if (page === 'faculty') renderFacultyTable();
  if (page === 'courses') renderCoursesTable();
}

function openImportModal() {
  const m = document.getElementById('importModal');
  if (m) m.style.display = 'flex';
}

function closeImportModal() {
  const m = document.getElementById('importModal');
  if (m) m.style.display = 'none';
}

function handleFileSelect(e) {
  const file = e.target.files?.[0];
  if (file) readWorkbookFile(file);
  e.target.value = '';
}

function readWorkbookFile(file) {
  if (typeof XLSX === 'undefined') {
    showToast('ไม่พบไลบรารี XLSX สำหรับอ่านไฟล์', true);
    return;
  }
  const reader = new FileReader();
  reader.onload = evt => {
    try {
      const wb = XLSX.read(new Uint8Array(evt.target.result), { type: 'array' });
      const preferredSheet = wb.SheetNames.find(n => n.includes('แยกคณะ')) || wb.SheetNames[0];
      state.stagedWb = { fileName: file.name, wb };
      state.stagedSheet = preferredSheet;

      const previewArea = document.getElementById('importPreviewArea');
      if (previewArea) previewArea.style.display = 'block';
      setText('previewFileName', `${file.name} (${wb.SheetNames.length} ชีต)`);
      renderPreviewSheet(preferredSheet);
    } catch (err) {
      console.error(err);
      showToast('ไม่สามารถอ่านไฟล์ Excel / CSV ได้', true);
    }
  };
  reader.readAsArrayBuffer(file);
}

function renderPreviewSheet(sheetName) {
  if (!state.stagedWb) return;
  const ws = state.stagedWb.wb.Sheets[sheetName];
  if (!ws) return;
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' }).slice(0, 10);
  const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 0);
  const head = document.getElementById('previewHead');
  const body = document.getElementById('previewBody');
  if (head) head.innerHTML = '<tr>' + Array.from({ length: maxCols }, (_, i) => `<th>C${i + 1}</th>`).join('') + '</tr>';
  if (body) body.innerHTML = rows.map(r => '<tr>' + Array.from({ length: maxCols }, (_, i) => `<td>${esc(r[i] ?? '')}</td>`).join('') + '</tr>').join('');
}

function normHdr(v) {
  return String(v ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
}

function toNum(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  const cleaned = String(v ?? '').replace(/,/g, '').trim();
  if (!cleaned || cleaned === '-') return 0;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function findHeaderRow(matrix, keywords) {
  let bestIdx = 0;
  let bestScore = -1;
  const limit = Math.min(matrix.length, 20);
  for (let i = 0; i < limit; i++) {
    const row = matrix[i] || [];
    let score = 0;
    for (const cell of row) {
      const h = normHdr(cell);
      if (!h) continue;
      if (keywords.some(k => h === k || h.includes(k))) score += 1;
    }
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }
  return bestIdx;
}

function colIndex(headers, exactList, containsList = []) {
  for (const ex of exactList) {
    const idx = headers.findIndex(h => h === ex);
    if (idx >= 0) return idx;
  }
  for (const sub of containsList) {
    const idx = headers.findIndex(h => h.includes(sub));
    if (idx >= 0) return idx;
  }
  return -1;
}

function parseFacultySheet(ws) {
  const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (!matrix.length) return { faculties: [], totalRow: null };

  const hIdx = findHeaderRow(matrix, ['สังกัดรายวิชา', 'ที่นั่ง ลทบ.', 'f/u', 'ne']);
  const headers = (matrix[hIdx] || []).map(normHdr);

  const cFac = colIndex(headers, ['สังกัดรายวิชา', 'คณะ'], ['สังกัด', 'คณะ']);
  const cSubj = colIndex(headers, ['จำนวนวิชาที่เปิด'], ['วิชาที่เปิด']);
  const cSeats = colIndex(headers, ['ที่นั่ง ลทบ.', 'ลงทะเบียน'], ['ที่นั่ง', 'ลงทะเบียน']);
  const cFU = colIndex(headers, ['f/u'], ['f/u']);
  const cNE = colIndex(headers, ['ne'], []);
  const cI = colIndex(headers, ['i'], []);
  const cW = colIndex(headers, ['w'], []);

  const passIndices = headers.map((h, i) => (h === 'ผ่าน' ? i : -1)).filter(i => i >= 0);
  const failIndices = headers.map((h, i) => (h === 'ไม่ผ่าน' ? i : -1)).filter(i => i >= 0);
  const cPassBefore = passIndices.length >= 1 ? passIndices[0] : -1;
  const cFailBefore = failIndices.length >= 1 ? failIndices[0] : -1;
  const cPassAfter = passIndices.length >= 2 ? passIndices[passIndices.length - 1] : cPassBefore;
  const cFailAfter = failIndices.length >= 2 ? failIndices[failIndices.length - 1] : cFailBefore;

  const faculties = [];
  let totalRow = null;

  for (let i = hIdx + 1; i < matrix.length; i++) {
    const r = matrix[i] || [];
    const fac = cFac >= 0 ? String(r[cFac] || '').trim() : '';
    if (!fac) continue;

    const seats = cSeats >= 0 ? toNum(r[cSeats]) : 0;
    const subjects = cSubj >= 0 ? toNum(r[cSubj]) : 0;
    const passBefore = cPassBefore >= 0 ? toNum(r[cPassBefore]) : 0;
    const failBefore = cFailBefore >= 0 ? toNum(r[cFailBefore]) : 0;
    const fu = cFU >= 0 ? toNum(r[cFU]) : 0;
    const ne = cNE >= 0 ? toNum(r[cNE]) : 0;
    const iCnt = cI >= 0 ? toNum(r[cI]) : 0;
    const wCnt = cW >= 0 ? toNum(r[cW]) : 0;
    const passAfter = cPassAfter >= 0 ? toNum(r[cPassAfter]) : passBefore;
    const failAfter = cFailAfter >= 0 ? toNum(r[cFailAfter]) : failBefore;

    if (/^total/i.test(fac) || fac.includes('รวมทั้งหมด')) {
      totalRow = { seats, subjects, passBefore, failBefore, passAfter, failAfter, fu, ne, i: iCnt, w: wCnt };
      continue;
    }

    const failPct = seats > 0 ? (failBefore / seats) * 100 : 0;
    faculties.push({
      faculty: fac,
      subjects,
      seats,
      passBefore,
      failBefore,
      passAfter,
      failAfter,
      f: fu,
      u: 0,
      fu,
      ne,
      i: iCnt,
      w: wCnt,
      failPct
    });
  }

  faculties.sort((a, b) => b.failPct - a.failPct);
  return { faculties, totalRow };
}

function parseCoursesSheet(ws) {
  const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (!matrix.length) return { courses: [], totalRow: null };

  const hIdx = findHeaderRow(matrix, ['รหัสวิชา', 'ชื่อวิชา', 'เกรด f', 'ขาดสอบ ne']);
  const headers = (matrix[hIdx] || []).map(normHdr);

  const cCode = colIndex(headers, ['รหัสวิชา'], ['รหัส']);
  const cName = colIndex(headers, ['ชื่อวิชา'], ['ชื่อวิชา']);
  const cFac = colIndex(headers, ['สังกัดรายวิชา', 'คณะ'], ['สังกัด', 'คณะ']);
  const cSem = colIndex(headers, ['edu_sem(รอบ)', 'รอบ'], ['รอบ']);
  const cSeats = colIndex(headers, ['ลงทะเบียน'], ['ลงทะเบียน']);
  const cPass = colIndex(headers, ['สอบผ่าน'], ['สอบผ่าน']);
  const cF = colIndex(headers, ['เกรด f'], ['เกรด f']);
  const cU = colIndex(headers, ['เกรด u'], ['เกรด u']);
  const cNE = colIndex(headers, ['ขาดสอบ ne'], ['ขาดสอบ']);
  const cI = colIndex(headers, ['เกรด i'], ['เกรด i']);
  const cW = colIndex(headers, ['ถอน w'], ['ถอน w']);

  const courses = [];
  let totalRow = null;

  for (let i = hIdx + 1; i < matrix.length; i++) {
    const r = matrix[i] || [];
    const code = cCode >= 0 ? String(r[cCode] || '').trim() : '';
    if (!code) continue;

    const seats = cSeats >= 0 ? toNum(r[cSeats]) : 0;
    const pass = cPass >= 0 ? toNum(r[cPass]) : 0;
    const f = cF >= 0 ? toNum(r[cF]) : 0;
    const u = cU >= 0 ? toNum(r[cU]) : 0;
    const ne = cNE >= 0 ? toNum(r[cNE]) : 0;
    const iCnt = cI >= 0 ? toNum(r[cI]) : 0;
    const wCnt = cW >= 0 ? toNum(r[cW]) : 0;

    if (/^total$/i.test(code)) {
      totalRow = { seats, pass, f, u, ne, i: iCnt, w: wCnt };
      continue;
    }

    courses.push({
      code,
      name: cName >= 0 ? String(r[cName] || '-').trim() : '-',
      faculty: cFac >= 0 ? String(r[cFac] || 'ไม่ระบุคณะ').trim() : 'ไม่ระบุคณะ',
      round: cSem >= 0 ? String(r[cSem] || '-').trim() : '-',
      lecturer: '-',
      seats,
      pass,
      f,
      u,
      ne,
      i: iCnt,
      w: wCnt,
      score: null
    });
  }

  return { courses, totalRow };
}

function confirmImport() {
  if (!state.stagedWb) return;
  const { fileName, wb } = state.stagedWb;

  const facSheetName = wb.SheetNames.find(n => n.includes('แยกคณะ'));
  const crsSheetName = wb.SheetNames.find(n => n.includes('F,U,NE') || n.includes('รายวิชา'));

  const facParsed = facSheetName ? parseFacultySheet(wb.Sheets[facSheetName]) : { faculties: [], totalRow: null };
  const crsParsed = crsSheetName ? parseCoursesSheet(wb.Sheets[crsSheetName]) : { courses: [], totalRow: null };

  let faculties = facParsed.faculties;
  const courses = crsParsed.courses;

  if (!faculties.length && courses.length) {
    const map = new Map();
    for (const c of courses) {
      if (!map.has(c.faculty)) {
        map.set(c.faculty, {
          faculty: c.faculty, subjects: 0, seats: 0,
          passBefore: 0, failBefore: 0, passAfter: 0, failAfter: 0,
          f: 0, u: 0, fu: 0, ne: 0, i: 0, w: 0, failPct: 0
        });
      }
      const fm = map.get(c.faculty);
      fm.subjects += 1;
      fm.seats += c.seats;
      fm.passBefore += c.pass;
      fm.passAfter += c.pass;
      fm.f += c.f;
      fm.u += c.u;
      fm.fu += (c.f + c.u);
      fm.ne += c.ne;
      fm.i += c.i;
      fm.w += c.w;
      fm.failBefore += (c.f + c.u + c.ne);
      fm.failAfter += (c.f + c.u + c.ne);
    }
    faculties = [...map.values()].map(x => ({
      ...x,
      failPct: x.seats > 0 ? (x.failBefore / x.seats) * 100 : 0
    })).sort((a, b) => b.failPct - a.failPct);
  }

  if (courses.length && faculties.length) {
    const fuSplit = new Map();
    for (const c of courses) {
      if (!fuSplit.has(c.faculty)) fuSplit.set(c.faculty, { f: 0, u: 0 });
      const item = fuSplit.get(c.faculty);
      item.f += c.f;
      item.u += c.u;
    }
    for (const fm of faculties) {
      const split = fuSplit.get(fm.faculty);
      if (split) {
        fm.f = split.f;
        fm.u = split.u;
      }
    }
  }

  const rounds = [...new Set(courses.map(c => c.round).filter(r => r && r !== '-'))];
  state.availableRounds = rounds;
  state.selectedRound = 'ALL';
  populateRoundSelect();

  const sumFac = faculties.reduce((acc, x) => {
    acc.seats += x.seats;
    acc.subjects += x.subjects;
    acc.passBefore += x.passBefore;
    acc.failBefore += x.failBefore;
    acc.passAfter += x.passAfter;
    acc.failAfter += x.failAfter;
    acc.fu += x.fu;
    acc.f += x.f;
    acc.u += x.u;
    acc.ne += x.ne;
    acc.i += x.i;
    acc.w += x.w;
    return acc;
  }, {
    seats: 0, subjects: 0, passBefore: 0, failBefore: 0, passAfter: 0, failAfter: 0,
    fu: 0, f: 0, u: 0, ne: 0, i: 0, w: 0
  });

  const tr = facParsed.totalRow;
  const seats = tr ? tr.seats : sumFac.seats;
  const subjects = tr ? tr.subjects : (courses.length || sumFac.subjects);
  const passBeforeCnt = tr ? tr.passBefore : sumFac.passBefore;
  const failBeforeCnt = tr ? tr.failBefore : sumFac.failBefore;
  const passAfterCnt = tr ? tr.passAfter : sumFac.passAfter;
  const failAfterCnt = tr ? tr.failAfter : sumFac.failAfter;
  const fuCnt = tr ? tr.fu : sumFac.fu;
  const neCnt = tr ? tr.ne : sumFac.ne;
  const iCnt = tr ? tr.i : sumFac.i;
  const wCnt = tr ? tr.w : sumFac.w;

  state.totals = {
    seats,
    subjects,
    passBefore: seats > 0 ? (passBeforeCnt / seats) * 100 : 0,
    passAfter: seats > 0 ? (passAfterCnt / seats) * 100 : 0,
    failBefore: failBeforeCnt,
    failAfter: failAfterCnt,
    fu: fuCnt,
    f: crsParsed.totalRow ? crsParsed.totalRow.f : sumFac.f,
    u: crsParsed.totalRow ? crsParsed.totalRow.u : sumFac.u,
    ne: neCnt,
    i: iCnt,
    w: wCnt
  };

  state.hasLoadedData = true;
  state.fileName = fileName;
  state.faculties = faculties;
  state.courses = courses;

  try {
    const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
    if (saved && Array.isArray(saved.courses)) {
      const scoreMap = new Map(saved.courses.map(x => [x.code, x.score]));
      state.courses.forEach(c => {
        if (scoreMap.has(c.code)) c.score = scoreMap.get(c.code);
      });
    }
  } catch (_) {}

  populateSelects();
  closeImportModal();
  syncGate();
  renderDashboard();
  saveLocalState();
  showToast(`นำเข้าข้อมูลถูกต้อง (${faculties.length} คณะ, ${courses.length} รายวิชา)`);
}

function populateRoundSelect() {
  const sel = document.getElementById('roundFilterSelect');
  if (!sel) return;
  sel.innerHTML = '<option value="ALL">ทุกรอบ (รวมทั้งหมด)</option>' +
    state.availableRounds.map(r => `<option value="${esc(r)}">รอบ ${esc(r)}</option>`).join('');
  sel.value = state.selectedRound;
}

function onRoundChange(val) {
  state.selectedRound = val || 'ALL';
  renderCoursesTable();
}

function populateSelects() {
  const opts = '<option value="ALL">ทุกคณะ</option>' +
    state.faculties.map(f => `<option value="${esc(f.faculty)}">${esc(f.faculty)}</option>`).join('');
  const fSel = document.getElementById('facultyFilterSelect');
  const cSel = document.getElementById('courseFacultyFilter');
  if (fSel) fSel.innerHTML = opts;
  if (cSel) cSel.innerHTML = opts;
}

function renderDashboard() {
  const t = state.totals;
  const delta = t.passAfter - t.passBefore;

  setText('kpiSeats', t.seats.toLocaleString());
  setText('kpiSubjects', t.subjects.toLocaleString());
  setText('kpiFacCount', `${state.faculties.length} คณะ`);
  setText('kpiPassAfter', `${t.passAfter.toFixed(2)}%`);
  setText('kpiPassBefore', `ก่อน: ${t.passBefore.toFixed(2)}%`);
  setText('kpiPassDelta', `${delta >= 0 ? '+' : ''}${delta.toFixed(2)}%`);
  setText('kpiFU', t.fu.toLocaleString());
  setText('kpiFailBefore', t.failBefore.toLocaleString());
  setText('kpiNE', t.ne.toLocaleString());
  setText('kpiI', t.i.toLocaleString());
  setText('kpiW', t.w.toLocaleString());

  const scored = state.courses.filter(c => c.score !== null && c.score !== '');
  const avg = scored.length ? scored.reduce((s, c) => s + Number(c.score), 0) / scored.length : 0;
  const passedScore = scored.filter(c => Number(c.score) >= state.cutoff).length;
  setText('kpiAvgScore', avg.toFixed(1));
  setText('kpiScorePassPct', `ผ่านเกณฑ์: ${scored.length ? ((passedScore / scored.length) * 100).toFixed(0) : 0}%`);
  setText('kpiScoreCount', `${scored.length} วิชา`);

  const topFail = state.faculties.slice(0, 10);
  const failCtx = document.getElementById('failRateChart');
  if (failCtx && typeof Chart !== 'undefined') {
    if (failChart) failChart.destroy();
    failChart = new Chart(failCtx, {
      type: 'bar',
      data: {
        labels: topFail.map(x => x.faculty),
        datasets: [{ label: '% ไม่ผ่าน', data: topFail.map(x => Number(x.failPct.toFixed(2))), backgroundColor: '#c2185b', borderRadius: 6 }]
      },
      options: {
        indexAxis: 'y',
        responsive: true,
        maintainAspectRatio: false,
        onClick: (_, els) => { if (els[0]) drillToFaculty(topFail[els[0].index].faculty); },
        plugins: { legend: { display: false } }
      }
    });
  }

  const topSeats = [...state.faculties].sort((a, b) => b.seats - a.seats).slice(0, 8);
  const fuCtx = document.getElementById('fuVsNeChart');
  if (fuCtx && typeof Chart !== 'undefined') {
    if (fuChart) fuChart.destroy();
    fuChart = new Chart(fuCtx, {
      type: 'bar',
      data: {
        labels: topSeats.map(x => x.faculty),
        datasets: [
          { label: 'F / U', data: topSeats.map(x => x.fu), backgroundColor: '#1d2d44', borderRadius: 4 },
          { label: 'NE', data: topSeats.map(x => x.ne), backgroundColor: '#d99b26', borderRadius: 4 }
        ]
      },
      options: { responsive: true, maintainAspectRatio: false }
    });
  }

  const urgent = state.faculties[0];
  if (urgent) {
    setText('urgentFacultyName', urgent.faculty);
    setText('urgentFacultyMeta', `ไม่ผ่าน ${urgent.failPct.toFixed(2)}% • F/U=${urgent.fu.toLocaleString()}, NE=${urgent.ne.toLocaleString()}`);
  }
}

function drillToFaculty(name) {
  const sel = document.getElementById('courseFacultyFilter');
  if (sel) sel.value = name;
  switchPage('courses');
}

function drillToUrgentFaculty() {
  if (state.faculties[0]) drillToFaculty(state.faculties[0].faculty);
}

function sortFaculty(key) {
  state.facultySort.dir = (state.facultySort.key === key && state.facultySort.dir === 'desc') ? 'asc' : 'desc';
  state.facultySort.key = key;
  renderFacultyTable();
}

function renderFacultyTable() {
  const tb = document.getElementById('tbodyFaculty');
  if (!tb) return;
  const sel = document.getElementById('facultyFilterSelect')?.value || 'ALL';
  const q = (document.getElementById('facultySearchInput')?.value || '').trim().toLowerCase();

  let rows = state.faculties.filter(r =>
    (sel === 'ALL' || r.faculty === sel) &&
    (!q || r.faculty.toLowerCase().includes(q))
  );

  const { key, dir } = state.facultySort;
  const factor = dir === 'asc' ? 1 : -1;
  rows.sort((a, b) => {
    if (key === 'faculty') return a.faculty.localeCompare(b.faculty, 'th') * factor;
    return ((a[key] || 0) - (b[key] || 0)) * factor;
  });

  tb.innerHTML = rows.map((r, i) => {
    const safeFac = esc(r.faculty).replace(/'/g, "\\'");
    return `
      <tr>
        <td>${i + 1}</td>
        <td><a class="link-drill" onclick="drillToFaculty('${safeFac}')">${esc(r.faculty)}</a></td>
        <td style="text-align:right;">${r.seats.toLocaleString()}</td>
        <td style="text-align:right;color:var(--crimson);font-weight:700;">${r.fu.toLocaleString()}</td>
        <td style="text-align:right;color:var(--amber);font-weight:700;">${r.ne.toLocaleString()}</td>
        <td style="text-align:right;color:var(--blue);font-weight:700;">${r.i.toLocaleString()}</td>
        <td style="text-align:right;font-weight:800;">${r.failPct.toFixed(2)}%</td>
        <td style="text-align:center;"><button type="button" class="btn btn-outline btn-sm" onclick="drillToFaculty('${safeFac}')">ดูรายวิชา</button></td>
      </tr>
    `;
  }).join('');
}

function renderCoursesTable() {
  const tb = document.getElementById('tbodyCourses');
  if (!tb) return;
  const sel = document.getElementById('courseFacultyFilter')?.value || 'ALL';
  const roundSel = document.getElementById('roundFilterSelect')?.value || state.selectedRound || 'ALL';
  const q = (document.getElementById('courseSearchInput')?.value || '').trim().toLowerCase();

  const rows = state.courses.filter(c =>
    (sel === 'ALL' || c.faculty === sel) &&
    (roundSel === 'ALL' || c.round === roundSel) &&
    (!q || `${c.code} ${c.name} ${c.faculty}`.toLowerCase().includes(q))
  );

  tb.innerHTML = rows.map((c, idx) => {
    const val = c.score ?? '';
    const passBadge = val === ''
      ? '<span class="badge-soft">-</span>'
      : (Number(val) >= state.cutoff
        ? '<span class="badge-green">ผ่านเกณฑ์</span>'
        : '<span class="badge-rose">ต่ำกว่าเกณฑ์</span>');
    return `
      <tr>
        <td><span class="code-pill">${esc(c.code)}</span></td>
        <td><strong>${esc(c.name)}</strong></td>
        <td>${esc(c.faculty)}</td>
        <td>${esc(c.round)}</td>
        <td style="text-align:center;">${c.seats.toLocaleString()}</td>
        <td style="text-align:center;color:var(--crimson);font-weight:700;">${c.f}</td>
        <td style="text-align:center;color:var(--amber);font-weight:700;">${c.u}</td>
        <td style="text-align:center;color:var(--blue);font-weight:700;">${c.ne}</td>
        <td style="text-align:center;"><input type="number" class="score-input" min="0" max="100" value="${esc(val)}" onchange="updateCourseScore(${idx}, this.value)" /></td>
        <td style="text-align:center;">${passBadge}</td>
      </tr>
    `;
  }).join('');
}

function updateCourseScore(idx, val) {
  if (!state.courses[idx]) return;
  state.courses[idx].score = val === '' ? '' : Number(val);
  renderDashboard();
  renderCoursesTable();
  saveLocalState();
}

function updateCutoff(v) {
  state.cutoff = Number(v) || 60;
  renderDashboard();
  renderCoursesTable();
  saveLocalState();
}

function saveLocalState() {
  try {
    const compact = state.courses
      .filter(c => c.score !== null && c.score !== '')
      .map(c => ({ code: c.code, score: c.score }));
    localStorage.setItem(STORAGE_KEY, JSON.stringify({ cutoff: state.cutoff, courses: compact }));
  } catch (_) {}
  showToast('บันทึกข้อมูลในเบราว์เซอร์เรียบร้อย');
}

function resetAllData() {
  state.hasLoadedData = false;
  state.faculties = [];
  state.courses = [];
  state.availableRounds = [];
  state.selectedRound = 'ALL';
  state.totals = {
    seats: 0, subjects: 0, passBefore: 0, passAfter: 0, failBefore: 0, failAfter: 0,
    f: 0, u: 0, fu: 0, ne: 0, i: 0, w: 0
  };
  if (failChart) { failChart.destroy(); failChart = null; }
  if (fuChart) { fuChart.destroy(); fuChart = null; }
  syncGate();
  showToast('รีเซ็ตข้อมูลแล้ว ระบบจะรอจนกว่าจะอัปโหลดไฟล์ใหม่');
}

function togglePresentationMode() {
  document.body.classList.toggle('presentation-mode');
  showToast(document.body.classList.contains('presentation-mode') ? 'เปิดโหมดนำเสนอ' : 'ปิดโหมดนำเสนอ');
}

function downloadTemplateExcel() {
  if (typeof XLSX === 'undefined') return;
  const wb = XLSX.utils.book_new();
  const rows = [
    { สังกัดรายวิชา: 'วิศวกรรมศาสตร์', จำนวนวิชาที่เปิด: 209, 'ที่นั่ง ลทบ.': 13037, ผ่าน: 10426, ไม่ผ่าน: 2611, 'F/U': 581, NE: 1333, I: 522, W: 55 }
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'แยกคณะ');
  XLSX.writeFile(wb, 'Template_ติดตามผลการเรียน_F_U_NE.xlsx');
}

function exportFacultyCsv() {
  const csv = ['คณะ,ที่นั่งลงทะเบียน,F/U,NE,I,%ไม่ผ่าน', ...state.faculties.map(r => `"${r.faculty}",${r.seats},${r.fu},${r.ne},${r.i},${r.failPct.toFixed(2)}`)].join('\n');
  downloadCsv(csv, 'สรุปรายคณะ.csv');
}

function exportCoursesCsv() {
  const csv = ['รหัสวิชา,ชื่อวิชา,คณะ,รอบ,ลงทะเบียน,F,U,NE,คะแนนเก็บ', ...state.courses.map(c => `"${c.code}","${c.name}","${c.faculty}","${c.round}",${c.seats},${c.f},${c.u},${c.ne},${c.score ?? ''}`)].join('\n');
  downloadCsv(csv, 'วิเคราะห์ตามรายวิชา.csv');
}

function downloadCsv(csv, name) {
  const blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  a.click();
}

function showToast(msg, isErr = false) {
  const el = document.getElementById('toast');
  if (!el) return;
  el.textContent = msg;
  el.style.borderLeftColor = isErr ? '#c2185b' : '#16a085';
  el.style.display = 'block';
  clearTimeout(window._t);
  window._t = setTimeout(() => { el.style.display = 'none'; }, 3200);
}

function setText(id, val) {
  const el = document.getElementById(id);
  if (el) el.textContent = val;
}

function esc(s) {
  return String(s ?? '').replace(/[&<>"']/g, m => ({ '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;' }[m]));
}