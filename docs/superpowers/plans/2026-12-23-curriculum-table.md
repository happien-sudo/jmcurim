# 교육과정 편제표 웹앱 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 교사가 입학년도별·학년도 전체 편제표를 확인하고 가로 A4로 인쇄하는 정적 웹앱을 만든다.

**Architecture:** 계산은 화면과 무관한 `core.js`(전역 `Core`)에 모으고, `index.html`(보기·인쇄)과 `update.html`(CSV → `data.js`)이 함께 쓴다. 화면용 표와 인쇄용 표는 같은 `buildView` 결과로 따로 그린다.

**Tech Stack:** HTML, CSS, JavaScript(빌드·라이브러리 없음). 점검은 `tests.html`과 헤드리스 Edge.

**Spec:** `docs/superpowers/specs/2026-12-23-curriculum-table-design.md` (모양 참고: 같은 폴더의 `2026-12-23-layout-mockup.html` B안. 코드는 가져오지 않는다)

## Global Constraints

- 외부 라이브러리·빌드 없음. `index.html`을 더블클릭해도 열려야 하므로 `fetch`와 ES 모듈을 쓰지 않는다.
- 글꼴은 Pretendard, 실패하면 맑은 고딕. 화면 문구는 한국어.
- 수능 과목명은 빨강이며 굵게 하지 않는다. 석차등급 미산출은 파랑. 구분 색은 공통=회색, 일반=파랑, 진로=초록, 융합=보라.
- '비고', 시트 주소, 편집자 정보, 원본 CSV는 저장소에 넣지 않는다.
- 사용자가 학교의 공개 확인을 알려 주기 전에는 push하지 않는다.

## Review Focus

1. 엑셀에서 다시 저장한 CSV(BOM, CP949): 글자가 깨지지 않고 읽힌다 → Task 1
2. 엑셀이 학기코드 `2-1`을 `02월 01일`로 바꾼 CSV: 시트 줄 번호와 함께 오류로 알린다 → Task 1
3. 파일을 하나만 넣거나 같은 탭을 두 번 넣음: 빠진 탭 이름을 알린다 → Task 1
4. 과목명 앞뒤 공백이나 특수 공백: 다듬어 저장하고, 찾기에서도 무시한다 → Task 1, 2
5. 없어진 입학년도가 적힌 옛 주소: 빈 화면 대신 최근 입학년도를 보여 준다 → Task 2, 4

## 공통 점검 명령

`<폴더>`는 이 저장소의 전체 경로, `<임시>`는 저장소 밖 임시 폴더다. 동시에 실행할 때는 `--user-data-dir`을 서로 다르게 한다. Edge가 stderr에 쓰는 `ERROR:` 줄은 무시한다.

```powershell
# TEST
$e='C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
$u=([Uri]'<폴더>\tests.html').AbsoluteUri
Start-Process $e -Wait -WindowStyle Hidden -RedirectStandardOutput '<임시>\dom.txt' -ArgumentList '--headless=new','--disable-gpu','--user-data-dir=<임시>\edge','--virtual-time-budget=4000','--dump-dom',$u
Select-String -Path '<임시>\dom.txt' -Pattern 'RESULT:.*|FAIL .*' -Encoding utf8 -AllMatches | ForEach-Object { $_.Matches.Value }
```

통과하면 `RESULT: PASS n/n`이 나온다. 실패하면 `RESULT: FAIL`과 `FAIL <이름>: <기대값> / <실제값>`이 나온다.

---

### Task 1: CSV 읽기와 점검

**Files:** Create `core.js`, `tests.html`, `.gitignore`

**Interfaces — Produces:**
- `Course = {year:number, sem:string, kind:'공통 이수'|'학생 선택', group:string, area:string, name:string, type:string, extra:boolean, credit:number, suneung:boolean, achieve:string, rank:string}`
- `Group = {year:number, sem:string, mark:string, pick:number, credit:number}`
- `Issue = {row:number|null, message:string}` — `row`는 시트의 실제 줄 번호
- `Core.decodeCsv(buffer: ArrayBuffer): string`
- `Core.parseCsv(text: string): string[][]`
- `Core.importTables(texts: string[]): {source:string, courses:Course[], groups:Group[], errors:Issue[], warnings:Issue[]}`

- [ ] **Step 1: 점검 틀과 실패하는 테스트를 쓴다**

`tests.html`은 `test(name, fn)`, `eq(actual, expected)`(JSON 비교)와 위 `RESULT` 출력 형식을 갖춘다. 도우미 `sample(edit?)`는 2027 입학생의 작은 CSV 두 개 `[courseCsv, groupCsv]`를 돌려준다. 과목목록은 시트처럼 1행 제목, 2행 출처, 3행 빈 줄, 4행 열 제목, 5행부터 아래 4과목이다. 선택군도 4행이 열 제목이다.

| 줄 | 과목 | 학기 | 이수구분 | 선택군·방식 | 학점 | 수능 | 성취도/석차 |
|---|---|---|---|---|---|---|---|
| 5 | 문학(국어, 일반) | 2-1 | 공통 이수 | 필수 | 3 | ● | A~E/5등급 |
| 6 | 세계사(사회, 일반) | 2-1 | 학생 선택 | ① 택1 | 3 | | A~E/5등급 |
| 7 | 물리학(과학, 일반) | 2-1 | 학생 선택 | ① 택1 | 3 | | A~E/5등급 |
| 8 | 세계시민(고시외)(교양, 융합, 고시외) | 3-2 | 공통 이수 | 필수 | 2 | | P/F/미산출 |

```js
const has=(list,s)=>list.some(i=>i.message.includes(s));
test('csv: 따옴표·쉼표·줄바꿈',()=>eq(Core.parseCsv('a,"b,1"\r\n"x\ny","say ""hi"""\r\n'),[['a','b,1'],['x\ny','say "hi"']]));
test('csv: BOM 제거',()=>eq(Core.decodeCsv(new Uint8Array([0xEF,0xBB,0xBF,0x61]).buffer),'a'));
test('csv: CP949',()=>eq(Core.decodeCsv(new Uint8Array([0xB1,0xB9,0xBE,0xEE]).buffer),'국어'));
test('정상 표',()=>{const r=Core.importTables(sample());eq([r.errors.length,r.courses.length,r.groups.length],[0,4,1]);
  eq(r.source,'2027학년도 교육과정 편제표(안), 6월 24일')});
test('파일 순서와 무관',()=>eq(Core.importTables(sample().reverse()).errors.length,0));
test('P/F는 P로 바꾸고 경고',()=>{const r=Core.importTables(sample());eq(r.courses[3].achieve,'P');eq(has(r.warnings,'세계시민(고시외)'),true)});
test('174학점이 아니면 경고',()=>eq(has(Core.importTables(sample()).warnings,'174학점'),true));
test('과목명 공백 정리',()=>eq(Core.importTables(sample(s=>s.replace('세계사','\u00a0세계사 '))).courses[1].name,'세계사'));
test('학기코드가 날짜로 바뀜',()=>{const r=Core.importTables(sample(s=>s.replace(',2-1,',',02월 01일,')));eq([r.errors[0].row,has(r.errors,'학기코드')],[5,true])});
test('선택군 파일 없음',()=>eq(has(Core.importTables([sample()[0]]).errors,"'선택군'"),true));
test('같은 탭 두 번',()=>eq(has(Core.importTables([sample()[0],sample()[0]]).errors,"'선택군'"),true));
test('열 없음',()=>eq(has(Core.importTables(sample(s=>s.replace('석차등급','석차'))).errors,'석차등급'),true));
test('빈 필수 값',()=>eq(Core.importTables(sample(s=>s.replace('세계사',''))).errors[0].row,6));
test('정해지지 않은 구분',()=>eq(has(Core.importTables(sample(s=>s.replace('융합','융선'))).errors,'융선'),true));
test('같은 학기 과목 중복',()=>eq(has(Core.importTables(sample(s=>s.replace('물리학','세계사'))).errors,'두 번'),true));
test('택N 불일치',()=>eq(has(Core.importTables(sample(s=>s.replaceAll('택1','택2'))).errors,'택2'),true));
```

`edit`는 과목목록 문자열에만 적용한다. 추가로 같은 형식의 테스트를 하나씩 쓴다: 과목당 학점 불일치, 한쪽에만 있는 선택군, 개설 과목 수가 택N보다 적음, 같은 과목이 입학년도에 따라 구분이 다르면 경고.

- [ ] **Step 2: TEST 실행.** 기대: `RESULT: FAIL` 또는 `Core is not defined`
- [ ] **Step 3: `core.js`에 위 세 함수를 구현한다**
  - 탭 판별: 열 제목 줄에 `과목명`과 `이수구분`이 있으면 과목목록, `택N`과 `과목당 학점`이 있으면 선택군. 열은 위치가 아니라 제목으로 찾는다. 판별에 쓰지 않은 필수 열이 없으면 그 열 이름을 오류로 알린다.
  - 인코딩: UTF-8을 `fatal`로 읽고, 실패하면 `euc-kr`로 읽는다.
  - 출처: 과목목록 첫 열에서 `출처:`로 시작하는 줄의 `출처:` 뒤, 첫 ` · ` 앞.
  - 허용 값과 오류·경고 구분은 설계안 4절의 점검 규칙을 그대로 따른다. `P/F` 변환은 입학년도 간 비교보다 먼저 한다.
  - 3년 합계 = 공통 이수 학점 합 + 선택군별 `pick × credit` 합.
  - `입학년도`와 `과목명`이 모두 빈 줄은 건너뛴다.
- [ ] **Step 4: TEST 실행.** 기대: `RESULT: PASS`
- [ ] **Step 5: 커밋.** `.gitignore`에 `*.csv`를 넣고 설계안·계획과 함께 커밋한다: `CSV 읽기와 점검 규칙 추가`

---

### Task 2: 편제표 구성, 표시 규칙, 찾기

**Files:** Modify `core.js`, `tests.html`

**Interfaces**
- Consumes: Task 1의 `Course`, `Group`, `importTables`
- Produces:
  - `Data = {source:string, updated:'YYYY-MM-DD', courses:Course[], groups:Group[]}`
  - `Core.listViews(data): {id:string, label:string}[]` — `'2025'…`, 이어서 `'all-2027'`
  - `Core.resolveView(data, id: string): string` — 없는 id면 가장 최근 입학년도
  - `Core.buildView(data, id): View`
  - `View = {id, title:string, semesters:Semester[6], totals:{label:string, credits:number}[]}`
  - `Semester = {sem:string, label:string, year:number, fixed:Course[], fixedCredits:number, groups:{mark, pick, credits, courses:Course[]}[], total:number}`
  - `Core.gradeNote(course): string`, `Core.nameClass(course): 'suneung'|'ungraded'|''`
  - `Core.matches(course, query:string, filter:''|'수능'|'진로'|'미산출'): boolean`
  - `Core.diffCourses(before:Course[], after:Course[]): {added:Course[], removed:Course[], changed:{before:Course, after:Course}[]}`
  - `Core.toDataJs(data): string` — `window.CURRICULUM = {...};`

- [ ] **Step 1: 실패하는 테스트를 쓴다**

도우미 `c(over)`는 기본 과목(2027, 2-1, 공통 이수, 문학, 일반, 3학점, A~E/5등급)에 값을 덮어쓴다. `D(years)`는 입학년도마다 `sample()` 과목을 복제한 `Data`다.

```js
test('보기 목록',()=>eq(Core.listViews(D([2025,2026,2027])),[{id:'2025',label:'2025 입학생'},{id:'2026',label:'2026 입학생'},{id:'2027',label:'2027 입학생'},{id:'all-2027',label:'2027학년도 전체'}]));
test('세 해가 없으면 전체 없음',()=>eq(Core.listViews(D([2026,2027])).length,2));
test('2028 추가',()=>eq(Core.listViews(D([2025,2026,2027,2028])).slice(-2).map(v=>v.id),['all-2027','all-2028']));
test('옛 주소',()=>eq(['2019','','all-2019'].map(x=>Core.resolveView(D([2025,2026,2027]),x)),['2027','2027','2027']));
test('학기 합계',()=>{const s=Core.buildView(D([2027]),'2027').semesters[2];eq([s.label,s.fixedCredits,s.groups[0].credits,s.total],['2학년 1학기',3,3,6])});
test('전체 보기의 입학년도',()=>eq(Core.buildView(D([2025,2026,2027]),'all-2027').semesters.map(s=>s.year),[2027,2027,2026,2026,2025,2025]));
test('제목과 합계',()=>{const d=D([2025,2026,2027]);
  eq(Core.buildView(d,'2027').title,'2027학년도 입학생 교육과정 편제표');eq(Core.buildView(d,'2027').totals,[{label:'3년 이수학점 합계',credits:8}]);
  eq(Core.buildView(d,'all-2027').title,'2027학년도 전체 편제표');eq(Core.buildView(d,'all-2027').totals.map(t=>t.label),['1학년','2학년','3학년'])});
test('성적 문구',()=>eq([c({}),c({suneung:true}),c({rank:'미산출'}),c({achieve:'A·B·C',rank:'미산출'}),c({achieve:'P',rank:'미산출'}),c({suneung:true,rank:'미산출'})].map(Core.gradeNote),
  ['','수능','석차등급 미산출','3단계, 석차등급 미산출','이수(P)','수능 · 석차등급 미산출']));
test('이름 색',()=>eq([c({}),c({suneung:true}),c({rank:'미산출'}),c({suneung:true,rank:'미산출'})].map(Core.nameClass),['','suneung','ungraded','suneung']));
test('찾기는 띄어쓰기 무시',()=>eq([Core.matches(c({name:'영미 문학 읽기'}),' 영미문학','') ,Core.matches(c({name:'영미 문학 읽기'}),'영미문학','수능')],[true,false]));
test('필터',()=>eq([Core.matches(c({type:'진로'}),'','진로'),Core.matches(c({rank:'미산출'}),'','미산출'),Core.matches(c({}),'','미산출')],[true,true,false]));
test('바뀐 과목',()=>{const r=Core.diffCourses([c({}),c({name:'대수'})],[c({credit:4}),c({name:'기하'})]);eq([r.added[0].name,r.removed[0].name,r.changed[0].after.credit],['기하','대수',4])});
test('data.js 왕복',()=>{const w={},d=D([2027]);new Function('window',Core.toDataJs(d))(w);eq(w.CURRICULUM,d)});
```

- [ ] **Step 2: TEST 실행.** 기대: 새 테스트만 `FAIL`
- [ ] **Step 3: 위 함수를 구현한다.** 과목 순서는 입력 순서를 유지한다. `diffCourses`는 `입학년도+학기코드+과목명`이 같으면 같은 과목으로 본다. `toDataJs`는 과목 하나를 한 줄에 써서 git에서 변경을 알아보기 쉽게 하고, 첫 줄에 "update.html이 만든 파일이며 직접 고치지 않는다"는 주석을 넣는다.
- [ ] **Step 4: TEST 실행.** 기대: `RESULT: PASS`
- [ ] **Step 5: 커밋.** `편제표 구성과 표시 규칙 추가`

---

### Task 3: 데이터 변환 페이지와 실제 데이터

**Files:** Create `update.html`, `data.js`(페이지가 생성)

**Interfaces**
- Consumes: `decodeCsv`, `importTables`, `diffCourses`, `toDataJs`, 있으면 `window.CURRICULUM`
- Produces: `data.js` — `window.CURRICULUM: Data`

- [ ] **Step 1: `update.html`을 만든다**
  - 순서 안내 → CSV 2개 선택(끌어 놓기 가능) → 결과 → `data.js 내려받기` 버튼.
  - 결과는 오류, 경고, 입학년도별 과목 수·3년 합계, 이전 데이터와 달라진 과목(추가·삭제·변경 전후 값) 순서로 보여 준다. 줄 번호가 있으면 `과목목록 5행`처럼 쓴다.
  - 오류가 있으면 버튼을 비활성화하고 "오류를 시트에서 고친 뒤 다시 내려받아 주세요"를 표시한다.
  - `updated`는 변환한 날의 현지 날짜다. "파일은 이 브라우저 안에서만 처리됩니다"를 표시한다.
  - `data.js`가 없어도 열린다. 시트에서 온 글자는 `textContent`로만 넣는다.
- [ ] **Step 2: 실제 CSV로 확인한다**
  - 사용자에게 시트의 '과목목록'과 '선택군'을 CSV로 내려받아 `update.html`에 넣고, 내려받은 `data.js`를 저장소 폴더에 두도록 요청한다. 옮겨 적다가 틀리는 일을 막기 위해 데이터를 손으로 만들지 않는다.
  - 기대: 오류 0개, 입학년도별 98과목·174학점, `P/F` 경고 10과목(시트를 먼저 고쳤으면 0).
- [ ] **Step 3: 실제 데이터 테스트를 더한다.** `tests.html`에서 `data.js`를 읽는다.

```js
const R=window.CURRICULUM, V=id=>Core.buildView(R,id);
test('실제: 과목 수',()=>eq([2025,2026,2027].map(y=>R.courses.filter(x=>x.year===y).length),[98,98,98]));
test('실제: 3년 합계',()=>eq(['2025','2026','2027'].map(y=>V(y).totals[0].credits),[174,174,174]));
test('실제: 2027 학기 합계',()=>eq(V('2027').semesters.map(s=>s.total),[29,29,29,29,29,29]));
test('실제: 전체 합계',()=>eq(V('all-2027').totals.map(t=>t.credits),[58,58,56]));
test('실제: 비고 없음',()=>eq(R.courses.some(x=>'note' in x||'비고' in x),false));
```

- [ ] **Step 4: CSV와 항목별로 대조한다.** 저장소 밖 임시 Python 스크립트가 CSV를 `csv` 모듈로 직접 읽어 `data.js`의 294과목 12개 항목과 비교한다(`P/F`→`P`만 예외). 기대: `mismatch 0`
- [ ] **Step 5: TEST 통과를 확인하고 커밋.** `데이터 변환 페이지와 편제표 데이터 추가`. CSV가 커밋에 없는지 `git show --stat`으로 확인한다.

---

### Task 4: 편제표 화면

**Files:** Create `index.html`

**Interfaces**
- Consumes: `window.CURRICULUM`, `listViews`, `resolveView`, `buildView`, `gradeNote`, `nameClass`, `matches`
- Produces: `semesterEl(semester: Semester, showYear: boolean): HTMLElement`, 다시 그릴 때마다 호출되는 `render()`

- [ ] **Step 1: 화면을 만든다**
  - 구성은 설계안 5절, 모양은 시안 B를 따른다. 시안의 A/B 비교 줄은 넣지 않는다.
  - 묶음 제목: `학교 지정 / 14학점`, `선택 ① 8과목 중 4 / 12학점`. 과목 둘째 줄: `교과(군) · 3학점 · 성적 문구`.
  - 범례에 구분 4색, `수능 과목`, `석차등급 미산출`, `표시 없음 = 5단계/5등급`을 넣는다.
  - 보기는 `location.hash`(`#2027`, `#all-2027`)로 주고받는다. 뒤로 가기도 동작하고, 없는 값은 `resolveView`로 처리한다.
  - 찾기나 필터를 쓰면 `98과목 중 5과목`처럼 표시하고 맞지 않는 과목을 흐리게 한다. 켜진 필터를 다시 누르면 꺼진다.
  - 화면 과목명은 14px 이상. 900px 미만에서는 학기 버튼 6개와 선택한 학기 하나만 보여 준다. 찾는 중에는 맞는 과목이 있는 학기 버튼에 개수를 표시한다.
  - 버튼은 실제 `<button>`과 `aria-pressed`를 쓴다. 과목 글자는 `textContent`로만 넣는다.
  - `data.js`가 없으면 "data.js가 없습니다. update.html에서 만들어 같은 폴더에 두세요."를 보여 준다.
- [ ] **Step 2: 브라우저에서 확인한다.** `python -m http.server 8765 --bind 127.0.0.1`로 띄우고 다음을 본다.
  - 네 가지 보기의 학기 합계와 총합이 Task 3 테스트 값과 같다.
  - 2027 입학생에서 `영미문학`은 1과목, 필터 `수능`은 `suneung` 과목 수와 같다.
  - `#2019`로 열면 2027 입학생이 나온다.
  - 1280px에서 6개 학기, 375px에서 1개 학기가 보이고 `document.documentElement.scrollWidth <= innerWidth`다.
  - 콘솔 오류가 없다(글꼴 차단 제외). 파일을 직접 열어도 표가 나온다.
- [ ] **Step 3: 커밋.** `편제표 화면 추가`

---

### Task 5: A4 인쇄

**Files:** Modify `index.html`

**Interfaces**
- Consumes: Task 4의 `semesterEl`, `render`
- Produces: `preparePrint(): {scale:number, pages:1|2}` — `render()`와 `document.fonts.ready` 뒤에 실행하고, 결과를 `#print`의 `data-scale`, `data-pages`에 남긴다

- [ ] **Step 1: 인쇄용 표를 만든다**
  - 화면에는 보이지 않는 `#print`(폭 297mm)에 찾기·필터를 적용하지 않은 전체 보기를 그린다. 버튼뿐 아니라 Ctrl+P로도 같은 결과가 나와야 한다.
  - `@page {size: A4 landscape; margin: 0}`, 안쪽 여백은 위아래 5.5mm, 좌우 7mm. 제목, 출처, `데이터 기준일 YYYY-MM-DD`, 범례, 합계를 넣는다.
  - 과목명 기준 크기는 7.8pt이고 모든 인쇄 글자와 간격이 `--scale`을 따른다. 높이가 209mm를 넘으면 `--scale`을 1에서 0.02씩 줄이되 과목명이 6.5pt 밑으로 내려가지 않게 한다(최소 0.84).
  - 그래도 넘으면 `scale=1`, 두 장으로 한다. 첫 장은 학교 지정, 둘째 장은 학생 선택이며 두 장 모두 제목과 범례를 넣는다. 화면에는 "과목이 많아 두 장으로 인쇄됩니다"를 표시한다.
  - 어떤 경우에도 `overflow:hidden`으로 과목을 숨기지 않는다. 흑백에서도 구분·수능·미산출을 글자로 알 수 있어야 한다.
- [ ] **Step 2: 네 가지 보기를 PDF로 뽑는다.** TEST 명령에서 `--dump-dom` 대신 `--no-pdf-header-footer`, `--print-to-pdf=<임시>\<보기>.pdf`를 쓰고 주소에 `#<보기>`를 붙인다. 네 개를 동시에 실행한다. 기대: 모두 1쪽, 크기 약 842×595pt. PDF를 눈으로 열어 잘림과 겹침이 없는지 본다.
- [ ] **Step 3: 넘치는 경우를 확인한다.** 임시 폴더에 앱을 복사하고 `data.js`의 2027 3-1 선택 ② 과목을 늘린다. 3과목 추가: 1쪽이고 `data-scale`이 0.84 이상. 25과목 추가: 2쪽이고 추가한 과목명이 PDF에 모두 있다.
- [ ] **Step 4: 찾기를 켠 상태를 확인한다.** `#print`에 흐려진 과목이 0개다.
- [ ] **Step 5: 커밋.** `A4 인쇄 추가`

---

### Task 6: 사용 설명과 마지막 확인

**Files:** Create `README.md`

- [ ] **Step 1: `README.md`를 쓴다.** 하는 일, 여는 법, 데이터 바꾸는 순서(시트 → CSV 2개 → `update.html` → `data.js` 올리기), 엑셀로 CSV를 다시 저장하지 말라는 주의, 점검 방법, GitHub Pages 설정(Settings → Pages → `main` / `(root)`).
- [ ] **Step 2: 전체를 다시 확인한다.** TEST, PDF 네 개, `git status` 깨끗함, 저장소에 CSV·시트 주소·이메일이 없음(`git grep -nE "docs.google.com|@gmail|@goedu"` 결과 없음. 설계 문서의 이 명령 자체는 제외).
- [ ] **Step 3: 사용자가 크롬·엣지 인쇄 미리 보기와 실제 인쇄물을 확인한다.**
- [ ] **Step 4: 커밋.** `사용 설명 추가`
- [ ] **Step 5: 공개 여부를 묻는다.** 학교의 공개 확인이 끝났는지, 커밋 작성자 이메일이 공개 기록에 남아도 되는지 확인받은 뒤에만 push한다. Pages 설정은 사용자가 한다.
