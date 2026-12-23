(function (global) {
  'use strict';

  const STORAGE_KEY = 'grade_tracker_app_v2';

  const FACULTY_ALIASES = {
    'การบิน การท่องเที่ยวและการบริการ': 'การบิน การท่องเที่ยว และการบริการ'
  };

  const NOISE_FACULTY_PATTERNS = [
    /^สังกัดรายวิชา$/i,
    /^คณะ$/i,
    /^รวม(ทั้งหมด)?$/i,
    /^total/i,
    /^ปริญญาตรี/i,
    /ปี\/ภาค/i,
    /ภาค\s*\d+/i,
    /^หมายเหตุ/i
  ];

  const fmtInt = (n) => Number(n || 0).toLocaleString('th-TH');
  const fmtPct = (part, total) => {
    if (!total) return '0.00%';
    return `${((Number(part || 0) / Number(total)) * 100).toFixed(2)}%`;
  };

  function hasValue(val) {
    return val !== undefined && val !== null && String(val).trim() !== '';
  }

  function toNum(val) {
    if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
    const cleaned = String(val ?? '').replace(/,/g, '').replace(/%/g, '').trim();
    if (!cleaned || cleaned === '-' || cleaned.toLowerCase() === 'nan') return 0;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : 0;
  }

  function isNoiseFacultyName(name) {
    const t = String(name || '').trim();
    if (!t || t.toLowerCase() === 'nan' || t === '-') return true;
    return NOISE_FACULTY_PATTERNS.some((re) => re.test(t));
  }

  function normalizeFacultyName(name) {
    const trimmed = String(name || '').trim();
    if (!trimmed || trimmed.toLowerCase() === 'nan') return 'ไม่ระบุคณะ';
    return FACULTY_ALIASES[trimmed] || trimmed;
  }

  function pickNum(row, keys, fallback = 0) {
    for (const k of keys) {
      if (row && Object.prototype.hasOwnProperty.call(row, k) && hasValue(row[k])) {
        return toNum(row[k]);
      }
    }
    return fallback;
  }

  function normalizeFacultyRow(row = {}) {
    const rawName = row.faculty ?? row.คณะ ?? row.สังกัดรายวิชา ?? row.name ?? '';
    const faculty = normalizeFacultyName(rawName);
    const seats = pickNum(row, ['seats', 'registered', 'ที่นั่ง ลทบ.', 'ที่นั่งลงทะเบียน', 'ที่นั่ง', 'ลงทะเบียนรวม', 'ลงทะเบียน'], 0);
    const courses = pickNum(row, ['courses', 'subjects', 'จำนวนวิชาที่เปิด', 'จำนวนวิชา', 'วิชา'], 0);
    const students = pickNum(row, ['students', 'นศ. (คน)', 'นักศึกษา'], 0);

    const fu = pickNum(row, ['fu', 'f_u', 'F/U', 'fu_before'], 0);
    const ne = pickNum(row, ['ne', 'NE', 'ขาดสอบ NE'], 0);
    const i = pickNum(row, ['i', 'I', 'เกรด I'], 0);
    const w = pickNum(row, ['w', 'W', 'ถอน W'], 0);
    const noGrade = pickNum(row, ['no_grade', 'noGrade', 'ไม่มีเกรด', 'ไม่ออกเกรด'], 0);

    const passBefore = pickNum(row, ['pass_before', 'passBefore', 'ผ่านก่อน', 'สอบผ่านก่อน', 'สอบผ่าน', 'ผ่าน', 'pass'], 0);
    const passAfterRaw = row.pass_after ?? row.passAfter ?? row['ผ่านหลัง'] ?? row['สอบผ่านหลัง'];
    const passAfter = hasValue(passAfterRaw) ? toNum(passAfterRaw) : passBefore;

    const failBeforeDefault = fu + ne + i + w + noGrade;
    const failBeforeRaw = row.fail_before ?? row.failBefore ?? row['ไม่ผ่านก่อน'] ?? row['ไม่ผ่าน'];
    const failBefore = hasValue(failBeforeRaw)
      ? toNum(failBeforeRaw)
      : (seats > 0 && passBefore > 0 ? Math.max(0, seats - passBefore) : failBeforeDefault);

    const failAfterRaw = row.fail_after ?? row.failAfter ?? row['ไม่ผ่านหลัง'];
    const failAfter = hasValue(failAfterRaw)
      ? toNum(failAfterRaw)
      : (seats > 0 && passAfter > 0 ? Math.max(0, seats - passAfter) : failBefore);

    return {
      faculty,
      courses,
      seats,
      students,
      pass_before: passBefore,
      pass_after: passAfter,
      fail_before: failBefore,
      fail_after: failAfter,
      fu,
      ne,
      i,
      w,
      no_grade: noGrade
    };
  }

  function normalizeCourseRow(row = {}) {
    const f = pickNum(row, ['f', 'F', 'เกรด F'], 0);
    const u = pickNum(row, ['u', 'U', 'เกรด U'], 0);
    const ne = pickNum(row, ['ne', 'NE', 'ขาดสอบ NE'], 0);
    const i = pickNum(row, ['i', 'I', 'เกรด I'], 0);
    const w = pickNum(row, ['w', 'W', 'ถอน W'], 0);
    const noGrade = pickNum(row, ['no_grade', 'noGrade', 'ไม่มีเกรด'], 0);
    const seats = pickNum(row, ['seats', 'registered', 'ลงทะเบียน'], 0);

    const passBefore = pickNum(row, ['pass_before', 'passBefore', 'pass', 'สอบผ่าน'], 0);
    const passAfterRaw = row.pass_after ?? row.passAfter;
    const passAfter = hasValue(passAfterRaw) ? toNum(passAfterRaw) : passBefore;

    const fuBeforeDefault = f + u;
    const fuAfterRaw = row.fuAfter ?? row.fu_after;
    const fuAfter = hasValue(fuAfterRaw) ? toNum(fuAfterRaw) : fuBeforeDefault;

    const gradeChangeRaw = row.gradeChange ?? row.grade_change ?? row.changed;
    const gradeChange = hasValue(gradeChangeRaw) ? toNum(gradeChangeRaw) : (passAfter - passBefore);

    return {
      code: String(row.code ?? row.รหัสวิชา ?? '').trim(),
      name: String(row.name ?? row.ชื่อวิชา ?? '').trim(),
      faculty: normalizeFacultyName(row.faculty ?? row.คณะ ?? 'ไม่ระบุคณะ'),
      round: String(row.round ?? row.รอบ ?? '').trim(),
      seats,
      pass_before: passBefore,
      pass_after: passAfter,
      pass: passBefore,
      f,
      u,
      ne,
      i,
      w,
      noGrade,
      no_grade: noGrade,
      fuBefore: hasValue(row.fuBefore) ? toNum(row.fuBefore) : fuBeforeDefault,
      fuAfter,
      fu_after: fuAfter,
      gradeChange,
      grade_change: gradeChange
    };
  }

  function aggregateCoursesWithoutRound(courses = [], mode = 'before') {
    const list = Array.isArray(courses) ? courses : [];
    const map = new Map();
    const isAfter = mode === 'after';

    for (const raw of list) {
      const row = normalizeCourseRow(raw);
      if (!row.code && !row.name) continue;
      if (row.code.toLowerCase() === 'total' && row.faculty === 'ไม่ระบุคณะ') continue;
      if (isNoiseFacultyName(row.faculty) && !row.code) continue;

      const key = `${row.code}__${row.faculty}`;
      if (!map.has(key)) {
        map.set(key, {
          code: row.code,
          name: row.name,
          faculty: row.faculty,
          seats: 0,
          pass_before: 0,
          pass_after: 0,
          pass: 0,
          f: 0,
          u: 0,
          ne: 0,
          i: 0,
          w: 0,
          noGrade: 0,
          no_grade: 0,
          fuBefore: 0,
          fuAfter: 0,
          fu_after: 0,
          gradeChange: 0,
          grade_change: 0
        });
      }

      const acc = map.get(key);
      if (!acc.name && row.name) acc.name = row.name;
      acc.seats += row.seats;
      acc.pass_before += row.pass_before;
      acc.pass_after += row.pass_after;
      acc.f += row.f;
      acc.u += row.u;
      acc.ne += row.ne;
      acc.i += row.i;
      acc.w += row.w;
      acc.noGrade += row.noGrade;
      acc.no_grade += row.noGrade;
      acc.fuBefore += row.f + row.u;
      acc.fuAfter += row.fuAfter;
      acc.fu_after += row.fuAfter;
      acc.gradeChange += row.gradeChange;
      acc.grade_change += row.gradeChange;
    }

    return Array.from(map.values()).map((item) => {
      const fuBefore = item.f + item.u;
      const pass = isAfter ? item.pass_after : item.pass_before;
      return {
        ...item,
        pass,
        fuBefore,
        pctPass: fmtPct(pass, item.seats),
        pctF: fmtPct(item.f, item.seats),
        pctU: fmtPct(item.u, item.seats),
        pctNe: fmtPct(item.ne, item.seats),
        pctI: fmtPct(item.i, item.seats),
        pctW: fmtPct(item.w, item.seats),
        pctNoGrade: fmtPct(item.noGrade, item.seats),
        pctFuBefore: fmtPct(fuBefore, item.seats),
        pctFuAfter: fmtPct(item.fuAfter, item.seats)
      };
    });
  }

  function buildCourseAnalysisDataset(data, mode = 'before') {
    const rows = aggregateCoursesWithoutRound(data?.courses || [], mode);
    const headers = [
      'รหัสวิชา', 'ชื่อวิชา', 'คณะ',
      'ลงทะเบียน', 'สอบผ่าน', 'เกรด F', 'เกรด U', 'ขาดสอบ NE', 'เกรด I', 'ถอน W', 'ไม่มีเกรด',
      '% สอบผ่าน', '% F', '% U', '% NE', '% I', '% W',
      'F/U หลังปรับแก้', '% F/U หลัง', 'เปลี่ยนเกรด'
    ];
    const csvRows = rows.map((r) => [
      r.code, r.name, r.faculty,
      r.seats, r.pass, r.f, r.u, r.ne, r.i, r.w, r.noGrade,
      r.pctPass, r.pctF, r.pctU, r.pctNe, r.pctI, r.pctW,
      r.fuAfter, r.pctFuAfter, r.gradeChange
    ]);
    return { rows, headers, csvRows };
  }

  function pickPreferredSheetName(sheetNames = [], preferredKind = 'auto') {
    if (!Array.isArray(sheetNames) || !sheetNames.length) return '';
    if (preferredKind === 'courses') {
      return sheetNames.find((n) => /รายวิชา|course|subject|นศ/i.test(n)) || sheetNames[0];
    }
    if (preferredKind === 'faculty') {
      return sheetNames.find((n) => /แยกคณะ|faculty/i.test(n)) || sheetNames[0];
    }
    return sheetNames.find((n) => /แยกคณะ/i.test(n)) || sheetNames[0];
  }

  function parseFacultyMatrix(matrix = []) {
    const headerIdx = matrix.findIndex((r) => String(r?.[0] ?? '').trim() === 'สังกัดรายวิชา');
    if (headerIdx === -1) return [];
    const rows = [];
    for (let i = headerIdx + 1; i < matrix.length; i++) {
      const r = matrix[i] || [];
      const name = String(r[0] ?? '').trim();
      if (!name || isNoiseFacultyName(name)) continue;
      const seats = toNum(r[2]);
      const passBefore = toNum(r[4]);
      const failBefore = toNum(r[6]);
      const passAfter = hasValue(r[18]) ? toNum(r[18]) : passBefore;
      const failAfter = hasValue(r[20]) ? toNum(r[20]) : failBefore;
      rows.push({
        faculty: normalizeFacultyName(name),
        courses: toNum(r[1]),
        seats,
        students: toNum(r[3]),
        pass_before: passBefore,
        fail_before: failBefore,
        fu: toNum(r[8]),
        ne: toNum(r[10]),
        i: toNum(r[12]),
        w: toNum(r[14]),
        no_grade: toNum(r[16]),
        pass_after: passAfter,
        fail_after: failAfter
      });
    }
    return rows;
  }

  function parseCoursesMatrix(matrix = []) {
    const headerIdx = matrix.findIndex((r) => String(r?.[0] ?? '').trim() === 'รหัสวิชา');
    if (headerIdx === -1) return [];
    const rows = [];
    for (let i = headerIdx + 1; i < matrix.length; i++) {
      const r = matrix[i] || [];
      const code = String(r[0] ?? '').trim();
      if (!code || code.toLowerCase() === 'total') continue;
      const seats = toNum(r[6]);
      const pass = toNum(r[7]);
      const f = toNum(r[8]);
      const u = toNum(r[9]);
      const ne = toNum(r[10]);
      const iCnt = toNum(r[11]);
      const wCnt = toNum(r[12]);
      const noGrade = toNum(r[13]);
      const fuAfter = hasValue(r[20]) ? toNum(r[20]) : (f + u);
      const gradeChange = hasValue(r[22]) ? toNum(r[22]) : 0;
      rows.push({
        code,
        name: String(r[1] ?? '').trim(),
        faculty: normalizeFacultyName(r[2] ?? 'ไม่ระบุคณะ'),
        round: String(r[5] ?? '').trim(),
        seats,
        pass_before: pass,
        pass_after: pass,
        pass,
        f,
        u,
        ne,
        i: iCnt,
        w: wCnt,
        no_grade: noGrade,
        fu_after: fuAfter,
        grade_change: gradeChange
      });
    }
    return rows;
  }

  function parseWorkbookData(wb, XLSX) {
    if (!wb || !XLSX) return { faculty: [], courses: [], facultySheet: '', courseSheet: '' };
    const names = wb.SheetNames || [];
    const facSheet = names.find((n) => /แยกคณะ/i.test(n)) || '';
    const crsSheet = names.find((n) => /จำนวนนศ|รายวิชา/i.test(n)) || '';

    const faculty = facSheet
      ? parseFacultyMatrix(XLSX.utils.sheet_to_json(wb.Sheets[facSheet], { header: 1, defval: '' }))
      : [];
    const courses = crsSheet
      ? parseCoursesMatrix(XLSX.utils.sheet_to_json(wb.Sheets[crsSheet], { header: 1, defval: '' }))
      : [];

    return { faculty, courses, facultySheet: facSheet, courseSheet: crsSheet };
  }

  function buildFacultyAnalysisRow(row, mode = 'before') {
    const norm = normalizeFacultyRow(row);
    const seats = norm.seats;
    const pass = mode === 'after' ? norm.pass_after : norm.pass_before;
    const fail = mode === 'after' ? norm.fail_after : norm.fail_before;

    return {
      faculty: norm.faculty,
      courses: norm.courses,
      seats,
      students: norm.students,
      pass,
      pctPass: fmtPct(pass, seats),
      fail,
      pctFail: fmtPct(fail, seats),
      fu: norm.fu,
      pctFu: fmtPct(norm.fu, seats),
      ne: norm.ne,
      pctNe: fmtPct(norm.ne, seats),
      i: norm.i,
      pctI: fmtPct(norm.i, seats),
      w: norm.w,
      pctW: fmtPct(norm.w, seats),
      noGrade: norm.no_grade,
      pctNoGrade: fmtPct(norm.no_grade, seats)
    };
  }

  function buildFacultyAnalysisDataset(data, mode = 'before') {
    const rawList = Array.isArray(data?.faculty) ? data.faculty : [];
    const list = rawList.filter((item) => !isNoiseFacultyName(item?.faculty ?? item?.คณะ ?? item?.สังกัดรายวิชา));
    const rows = list.map((item) => buildFacultyAnalysisRow(item, mode));

    const totalsRaw = rows.reduce(
      (acc, r) => {
        acc.courses += r.courses;
        acc.seats += r.seats;
        acc.students += r.students;
        acc.pass += r.pass;
        acc.fail += r.fail;
        acc.fu += r.fu;
        acc.ne += r.ne;
        acc.i += r.i;
        acc.w += r.w;
        acc.noGrade += r.noGrade;
        return acc;
      },
      { courses: 0, seats: 0, students: 0, pass: 0, fail: 0, fu: 0, ne: 0, i: 0, w: 0, noGrade: 0 }
    );

    const totals = {
      ...totalsRaw,
      pctPass: fmtPct(totalsRaw.pass, totalsRaw.seats),
      pctFail: fmtPct(totalsRaw.fail, totalsRaw.seats),
      pctFu: fmtPct(totalsRaw.fu, totalsRaw.seats),
      pctNe: fmtPct(totalsRaw.ne, totalsRaw.seats),
      pctI: fmtPct(totalsRaw.i, totalsRaw.seats),
      pctW: fmtPct(totalsRaw.w, totalsRaw.seats),
      pctNoGrade: fmtPct(totalsRaw.noGrade, totalsRaw.seats)
    };

    return { rows, totals };
  }

  function hasMeaningfulFacultyData(list) {
    if (!Array.isArray(list) || !list.length) return false;
    return list.some((r) => {
      if (isNoiseFacultyName(r?.faculty ?? r?.คณะ ?? r?.สังกัดรายวิชา)) return false;
      const n = normalizeFacultyRow(r);
      return (n.seats + n.courses + n.pass_before + n.fail_before + n.fu + n.ne) > 0;
    });
  }

  function sanitizeDataset(data, fallbackData) {
    const rawFaculty = Array.isArray(data?.faculty) ? data.faculty : [];
    const cleanFaculty = rawFaculty
      .filter((r) => !isNoiseFacultyName(r?.faculty ?? r?.คณะ ?? r?.สังกัดรายวิชา))
      .map(normalizeFacultyRow);

    const rawCourses = Array.isArray(data?.courses) ? data.courses : [];
    const cleanCourses = rawCourses
      .filter((c) => !isNoiseFacultyName(c?.faculty ?? c?.คณะ) || Boolean(c?.code || c?.รหัสวิชา))
      .map(normalizeCourseRow);

    const fallbackFaculty = Array.isArray(fallbackData?.faculty) ? fallbackData.faculty : [];
    const fallbackCourses = Array.isArray(fallbackData?.courses) ? fallbackData.courses : [];

    return {
      meta: Object.assign({}, fallbackData?.meta || {}, data?.meta || {}),
      faculty: hasMeaningfulFacultyData(cleanFaculty) ? cleanFaculty : fallbackFaculty,
      courses: cleanCourses.length ? cleanCourses : fallbackCourses
    };
  }

  function saveDataToStorage(data) {
    try {
      if (!global.localStorage || !data) return false;
      const cleaned = sanitizeDataset(data, data);
      global.localStorage.setItem(STORAGE_KEY, JSON.stringify(cleaned));
      return true;
    } catch (_) {
      return false;
    }
  }

  function loadDataFromStorage(fallbackData) {
    try {
      if (!global.localStorage) return fallbackData || null;
      const raw = global.localStorage.getItem(STORAGE_KEY);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (!parsed || typeof parsed !== 'object') return null;

      const cleaned = sanitizeDataset(parsed, fallbackData);
      if (!hasMeaningfulFacultyData(cleaned.faculty) && cleaned.courses.length === 0) {
        return null;
      }
      return cleaned;
    } catch (_) {
      return fallbackData || null;
    }
  }

  function clearDataStorage() {
    try {
      if (global.localStorage) {
        global.localStorage.removeItem(STORAGE_KEY);
        global.localStorage.removeItem('grade_tracker_app_v1');
        global.localStorage.removeItem('grade_tracker_data_v1');
      }
    } catch (_) {}
  }

  function getFacultyGroupViewConfig(mode = 'before', groupView = 'ALL') {
    const isAfter = mode === 'after';
    const shortLabel = isAfter ? 'หลังปรับแก้' : 'ก่อนปรับแก้';
    const fullLabel = isAfter ? 'หลังปรับแก้เกรด' : 'ก่อนปรับแก้เกรด';
    const showPass = groupView === 'ALL' || groupView === 'PASS';
    const showFail = groupView === 'ALL' || groupView === 'FAIL';
    return {
      isAfter,
      shortLabel,
      fullLabel,
      groupView,
      showPass,
      showFail,
      passHeader: `✓ ผ่าน (${fullLabel})`,
      failHeader: `✕ ไม่ผ่าน (${fullLabel})`,
      passOptionLabel: `ผ่าน (${shortLabel})`,
      failOptionLabel: `ไม่ผ่าน (${shortLabel})`
    };
  }

  const api = {
    STORAGE_KEY,
    FACULTY_ALIASES,
    fmtInt,
    fmtPct,
    isNoiseFacultyName,
    normalizeFacultyName,
    toNum,
    normalizeFacultyRow,
    normalizeCourseRow,
    aggregateCoursesWithoutRound,
    buildCourseAnalysisDataset,
    pickPreferredSheetName,
    parseFacultyMatrix,
    parseCoursesMatrix,
    parseWorkbookData,
    buildFacultyAnalysisRow,
    buildFacultyAnalysisDataset,
    sanitizeDataset,
    saveDataToStorage,
    loadDataFromStorage,
    clearDataStorage,
    getFacultyGroupViewConfig
  };

  if (typeof window !== 'undefined') {
    window.GradeTrackerCore = api;
  }
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
