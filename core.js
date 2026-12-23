/* 편제표 계산 모음. 화면과 무관한 일만 한다. index.html, update.html, tests.html이 함께 쓴다. */
const Core = (() => {
  'use strict';

  const TOTAL_CREDITS = 174;
  const COURSE_COLUMNS = ['입학년도', '학기코드', '이수구분', '선택군', '선택방식', '교과(군)', '과목명', '과목구분', '고시외', '학점', '수능', '성취도', '석차등급'];
  const OPTIONAL_COLUMNS = ['학년', '학기']; // 있으면 학기코드와 맞는지 대조한다
  const GROUP_COLUMNS = ['입학년도', '학기코드', '선택군', '택N', '과목당 학점'];
  const REQUIRED = ['입학년도', '학기코드', '이수구분', '교과(군)', '과목명', '과목구분', '학점', '성취도', '석차등급'];
  const ALLOWED = {
    이수구분: ['공통 이수', '학생 선택'],
    과목구분: ['공통', '일반', '진로', '융합'],
    성취도: ['A~E', 'A·B·C', 'P', 'P/F'],
    석차등급: ['5등급', '미산출'],
    고시외: ['', '고시외'],
    수능: ['', '●'],
  };
  const GRADE_PAIRS = ['A~E/5등급', 'A~E/미산출', 'A·B·C/미산출', 'P/미산출', 'P/F/미산출'];

  /* ---------- CSV 읽기 ---------- */
  function decodeCsv(buffer) {
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(buffer);
    } catch {
      return new TextDecoder('euc-kr').decode(buffer); // 엑셀에서 다시 저장한 파일
    }
  }

  function parseCsv(text) {
    const rows = [];
    let row = [], cell = '', quoted = false;
    const endRow = () => { row.push(cell); rows.push(row); row = []; cell = ''; };
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (quoted) {
        if (ch !== '"') cell += ch;
        else if (text[i + 1] === '"') { cell += '"'; i++; }
        else quoted = false;
      } else if (ch === '"') quoted = true;
      else if (ch === ',') { row.push(cell); cell = ''; }
      else if (ch === '\n') endRow();
      else if (ch !== '\r') cell += ch;
    }
    if (cell || row.length) endRow();
    return rows;
  }

  const clean = s => (s || '').replace(/\s+/g, ' ').trim();

  // 열 제목 줄을 찾아 어느 탭인지 구분하고, 줄마다 {row: 시트 줄 번호, 열이름: 값}으로 바꾼다.
  function readTable(text) {
    const rows = parseCsv(text).map(r => r.map(clean));
    const find = (...names) => rows.findIndex(r => names.every(n => r.includes(n)));
    let kind = '과목목록', at = find('과목명', '이수구분');
    if (at < 0) { kind = '선택군'; at = find('택N', '과목당 학점'); }
    if (at < 0) return null;
    const header = rows[at];
    const columns = kind === '과목목록' ? COURSE_COLUMNS : GROUP_COLUMNS;
    const records = rows.slice(at + 1).map((r, i) => {
      const record = { row: at + 2 + i };
      [...columns, ...OPTIONAL_COLUMNS].forEach(c => { record[c] = r[header.indexOf(c)] || ''; });
      return record;
    }).filter(r => r['입학년도'] || r['과목명'] || r['택N']);
    const sourceCell = rows.slice(0, at).map(r => r[0]).find(c => c.startsWith('출처:'));
    return {
      kind, records,
      missing: columns.filter(c => !header.includes(c)),
      source: sourceCell ? clean(sourceCell.slice('출처:'.length).split('·')[0]) : '',
    };
  }

  /* ---------- 점검 ---------- */
  const groupKey = g => `${g.year} ${g.sem} 선택 ${g.group || g.mark}`;

  function checkCommon(record, tab, errors) {
    const bad = message => errors.push({ row: record.row, message: `${tab}: ${message}` });
    if (!/^20\d\d$/.test(record['입학년도'])) bad(`입학년도 '${record['입학년도']}'이(가) 올바르지 않습니다.`);
    if (!/^[123]-[12]$/.test(record['학기코드'])) bad(`학기코드 '${record['학기코드']}'이(가) 올바르지 않습니다. 2-1처럼 써야 합니다.`);
    return bad;
  }

  const isCredit = s => /^[1-9]\d*$/.test(s);

  function readCourses(records, errors) {
    return records.map(r => {
      const bad = checkCommon(r, '과목목록', errors);
      REQUIRED.filter(c => !r[c]).forEach(c => bad(`'${c}' 값이 비어 있습니다.`));
      Object.entries(ALLOWED).forEach(([c, values]) => {
        if ((r[c] || !REQUIRED.includes(c)) && !values.includes(r[c])) bad(`${c} '${r[c]}'은(는) 정해진 값이 아닙니다.`);
      });
      if (r['학점'] && !isCredit(r['학점'])) bad(`학점 '${r['학점']}'이(가) 숫자가 아닙니다.`);
      const pair = `${r['성취도']}/${r['석차등급']}`;
      if (ALLOWED.성취도.includes(r['성취도']) && ALLOWED.석차등급.includes(r['석차등급']) && !GRADE_PAIRS.includes(pair)) bad(`'${r['과목명']}'의 성취도/석차등급 ${pair}은(는) 성적 처리 기준에 없는 짝입니다.`);
      const term = `${r['학년']}-${r['학기']}`;
      if (r['학년'] && r['학기'] && r['학기코드'] && term !== r['학기코드']) bad(`'${r['과목명']}'의 학년·학기는 ${term}인데 학기코드는 ${r['학기코드']}입니다.`);
      if (r['이수구분'] === '학생 선택' && (!r['선택군'] || !/^택\d+$/.test(r['선택방식']))) bad(`'${r['과목명']}'의 선택군이나 선택방식이 올바르지 않습니다.`);
      if (r['이수구분'] === '공통 이수' && r['선택군']) bad(`'${r['과목명']}'은(는) 공통 이수인데 선택군이 적혀 있습니다.`);
      return {
        row: r.row, method: r['선택방식'],
        course: {
          year: +r['입학년도'], sem: r['학기코드'], kind: r['이수구분'], group: r['선택군'],
          area: r['교과(군)'], name: r['과목명'], type: r['과목구분'], extra: r['고시외'] === '고시외',
          credit: +r['학점'], suneung: r['수능'] === '●', achieve: r['성취도'], rank: r['석차등급'],
        },
      };
    });
  }

  function readGroups(records, errors) {
    return records.map(r => {
      const bad = checkCommon(r, '선택군', errors);
      if (!r['선택군']) bad("'선택군' 값이 비어 있습니다.");
      ['택N', '과목당 학점'].forEach(c => { if (!isCredit(r[c])) bad(`${c} '${r[c]}'이(가) 숫자가 아닙니다.`); });
      return { row: r.row, group: { year: +r['입학년도'], sem: r['학기코드'], mark: r['선택군'], pick: +r['택N'], credit: +r['과목당 학점'] } };
    });
  }

  function checkDuplicates(entries, errors) {
    const seen = new Map();
    entries.forEach(({ row, course: c }) => {
      const key = `${c.year}|${c.sem}|${c.name}`;
      if (c.name && seen.has(key)) errors.push({ row, message: `과목목록: ${c.year} ${c.sem}에 '${c.name}'이(가) 두 번 있습니다(${seen.get(key)}행).` });
      else seen.set(key, row);
    });
  }

  function checkGroups(entries, groupEntries, errors) {
    const groups = new Map();
    groupEntries.forEach(({ row, group: g }) => {
      if (groups.has(groupKey(g))) errors.push({ row, message: `선택군: ${groupKey(g)}이(가) 두 번 있습니다.` });
      groups.set(groupKey(g), { row, g, count: 0 });
    });
    const unknown = new Set();
    entries.filter(e => e.course.kind === '학생 선택').forEach(({ row, method, course: c }) => {
      const found = groups.get(groupKey(c));
      if (!found) {
        if (!unknown.has(groupKey(c))) errors.push({ row, message: `과목목록: ${groupKey(c)}이(가) 선택군 탭에 없습니다.` });
        unknown.add(groupKey(c));
        return;
      }
      found.count++;
      if (method !== `택${found.g.pick}`) errors.push({ row, message: `과목목록: '${c.name}'은(는) ${method}인데 선택군 탭에는 택${found.g.pick}입니다.` });
      if (c.credit !== found.g.credit) errors.push({ row, message: `과목목록: '${c.name}'은(는) ${c.credit}학점인데 선택군 탭에는 ${found.g.credit}학점입니다.` });
    });
    groups.forEach(({ row, g, count }, key) => {
      if (!count) errors.push({ row, message: `선택군: ${key}에 해당하는 과목이 과목목록에 없습니다.` });
      else if (count < g.pick) errors.push({ row, message: `선택군: ${key}에서 ${g.pick}과목을 골라야 하는데 ${count}과목만 있습니다.` });
    });
  }

  const sum = numbers => numbers.reduce((a, b) => a + b, 0);

  function totalCredits(courses, groups, year) {
    return sum(courses.filter(c => c.year === year && c.kind === '공통 이수').map(c => c.credit))
      + sum(groups.filter(g => g.year === year).map(g => g.pick * g.credit));
  }

  const yearsOf = courses => [...new Set(courses.map(c => c.year))].sort((a, b) => a - b);

  function collectWarnings(entries, groups) {
    const warnings = [];
    entries.forEach(({ row, course: c }) => {
      if (c.achieve !== 'P/F') return;
      c.achieve = 'P';
      warnings.push({ row, message: `과목목록: '${c.name}'의 성취도 P/F를 P로 바꿔 저장합니다.` });
    });
    const courses = entries.map(e => e.course);
    yearsOf(courses).forEach(year => {
      const total = totalCredits(courses, groups, year);
      if (total !== TOTAL_CREDITS) warnings.push({ row: null, message: `${year} 입학생의 3년 합계가 ${total}학점입니다. ${TOTAL_CREDITS}학점인지 확인하세요.` });
    });
    const first = new Map();
    entries.forEach(({ row, course: c }) => {
      const before = first.get(c.name);
      if (!before) { first.set(c.name, c); return; }
      const differs = [['area', '교과(군)'], ['type', '구분'], ['achieve', '성취도'], ['rank', '석차등급']].filter(([k]) => before[k] !== c[k]);
      differs.forEach(([k, label]) => warnings.push({ row, message: `과목목록: '${c.name}'의 ${label}이(가) ${before.year} 입학생은 ${before[k]}, ${c.year} 입학생은 ${c[k]}입니다.` }));
    });
    return warnings;
  }

  function importTables(texts) {
    const errors = [];
    const tables = texts.map(readTable);
    if (tables.includes(null)) errors.push({ row: null, message: '과목목록이나 선택군이 아닌 파일이 있습니다.' });
    const pick = kind => {
      const found = tables.filter(t => t && t.kind === kind);
      if (!found.length) errors.push({ row: null, message: `'${kind}' 탭의 CSV가 없습니다.` });
      if (found.length > 1) errors.push({ row: null, message: `'${kind}' 탭의 CSV가 ${found.length}개입니다. 하나만 넣어 주세요.` });
      return found[0];
    };
    const courseTable = pick('과목목록'), groupTable = pick('선택군');
    [courseTable, groupTable].filter(Boolean).forEach(t =>
      t.missing.forEach(c => errors.push({ row: null, message: `${t.kind} 탭에 '${c}' 열이 없습니다.` })));
    if (errors.length) return { source: '', courses: [], groups: [], errors, warnings: [] };

    const entries = readCourses(courseTable.records, errors);
    const groupEntries = readGroups(groupTable.records, errors);
    if (!entries.length) errors.push({ row: null, message: '과목목록에 과목이 없습니다.' });
    checkDuplicates(entries, errors);
    checkGroups(entries, groupEntries, errors);
    const groups = groupEntries.map(e => e.group);
    const warnings = errors.length ? [] : collectWarnings(entries, groups);
    return { source: courseTable.source, courses: entries.map(e => e.course), groups, errors, warnings };
  }

  /* ---------- 편제표 구성 ---------- */
  function listViews(data) {
    const years = yearsOf(data.courses);
    return [
      ...years.map(y => ({ id: `${y}`, label: `${y} 입학생` })),
      ...years.filter(y => years.includes(y - 1) && years.includes(y - 2)).map(y => ({ id: `all-${y}`, label: `${y}학년도 전체` })),
    ];
  }

  function resolveView(data, id) {
    return listViews(data).some(v => v.id === id) ? id : `${Math.max(...yearsOf(data.courses))}`;
  }

  function buildSemester(data, year, sem) {
    const courses = data.courses.filter(c => c.year === year && c.sem === sem);
    const fixed = courses.filter(c => c.kind === '공통 이수');
    const fixedCredits = sum(fixed.map(c => c.credit));
    const groups = data.groups.filter(g => g.year === year && g.sem === sem).map(g => ({
      mark: g.mark, pick: g.pick, credits: g.pick * g.credit,
      courses: courses.filter(c => c.kind === '학생 선택' && c.group === g.mark),
    }));
    const [grade, term] = sem.split('-');
    return { sem, label: `${grade}학년 ${term}학기`, year, fixed, fixedCredits, groups, total: fixedCredits + sum(groups.map(g => g.credits)) };
  }

  function buildView(data, id) {
    const whole = id.startsWith('all-');
    const year = +id.replace('all-', '');
    const semesters = [1, 2, 3].flatMap(grade => [1, 2].map(term =>
      buildSemester(data, whole ? year - grade + 1 : year, `${grade}-${term}`)));
    const total = list => sum(list.map(s => s.total));
    return {
      id, semesters,
      title: whole ? `${year}학년도 전체 편제표` : `${year}학년도 입학생 교육과정 편제표`,
      totals: whole
        ? [0, 1, 2].map(i => ({ label: `${i + 1}학년`, credits: total(semesters.slice(i * 2, i * 2 + 2)) }))
        : [{ label: '3년 이수학점 합계', credits: total(semesters) }],
    };
  }

  /* ---------- 표시 규칙 ---------- */
  function gradeNote(c) {
    let grade = c.rank === '미산출' ? '석차등급 미산출' : '';
    if (c.achieve === 'A·B·C') grade = '3단계, 석차등급 미산출';
    if (c.achieve === 'P') grade = '이수(P)';
    return [c.suneung ? '수능' : '', grade].filter(Boolean).join(' · ');
  }

  const nameClass = c => (c.suneung ? 'suneung' : c.rank === '미산출' ? 'ungraded' : '');

  const FILTERS = {
    수능: c => c.suneung,
    진로: c => c.type === '진로',
    미산출: c => c.rank === '미산출',
  };

  function matches(course, query, filter) {
    const squash = s => s.replace(/\s+/g, '').toLowerCase();
    return squash(course.name).includes(squash(query)) && (!filter || FILTERS[filter](course));
  }

  /* ---------- 데이터 파일 ---------- */
  function diffCourses(before, after) {
    const key = c => `${c.year}|${c.sem}|${c.name}`;
    const old = new Map(before.map(c => [key(c), c]));
    const now = new Set(after.map(key));
    return {
      added: after.filter(c => !old.has(key(c))),
      removed: before.filter(c => !now.has(key(c))),
      changed: after.filter(c => old.has(key(c)))
        .map(c => ({ before: old.get(key(c)), after: c }))
        .filter(p => JSON.stringify(p.before) !== JSON.stringify(p.after)),
    };
  }

  function toDataJs(data) {
    const lines = list => list.map(x => `    ${JSON.stringify(x)}`).join(',\n');
    return `// update.html이 만든 파일입니다. 직접 고치지 말고 구글 시트를 고친 뒤 다시 만드세요.
window.CURRICULUM = {
  "source": ${JSON.stringify(data.source)},
  "updated": ${JSON.stringify(data.updated)},
  "courses": [
${lines(data.courses)}
  ],
  "groups": [
${lines(data.groups)}
  ]
};
`;
  }

  return {
    decodeCsv, parseCsv, importTables, totalCredits, yearsOf,
    listViews, resolveView, buildView, gradeNote, nameClass, matches, diffCourses, toDataJs,
  };
})();
