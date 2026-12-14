/* 서버 없이 브라우저에서만 동작하는 로컬 저장/외부 API 레이어.
   File System Access API로 사용자가 고른 폴더에 db.json을 읽고 씁니다.
   IIFE로 감싸서 내부 함수/상수 이름이 다른 <script>(app.js 등)와 전역에서 충돌하지 않게 함. */
(function () {

/* ===================== 기본 데이터 모양 ===================== */
const DEFAULT_DB = {
  students: [],
  attendance: {},
  announcements: [],
  assignments: [],
  ddays: [],
  polls: [],
  newsletters: [],
  quickLinks: [],
  weeklyPlans: {},
  studentRecords: {},
  pointLog: [],
  settings: {
    darkMode: false,
    fontSize: 'medium',
    calendarId1: '',
    calendarId2: '',
    calendarId3: '',
    thermometerGoal: 1500,
    thermometerReward: '',
    dashboardLayouts: null,
    adminPassword: '',
    geminiApiKey: '',
  },
};

/* ===================== IndexedDB: 폴더 핸들 저장 ===================== */
const IDB_NAME = 'boongssam-local';
const IDB_STORE = 'handles';
const IDB_KEY = 'dataDir';

function openHandleDb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(IDB_STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function saveHandle(handle) {
  const db = await openHandleDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(IDB_STORE, 'readwrite');
    tx.objectStore(IDB_STORE).put(handle, IDB_KEY);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

async function loadSavedHandle() {
  const db = await openHandleDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(IDB_STORE, 'readonly');
    const req = tx.objectStore(IDB_STORE).get(IDB_KEY);
    req.onsuccess = () => resolve(req.result || null);
    req.onerror = () => reject(req.error);
  });
}

/* ===================== 폴더 권한 ===================== */
async function ensurePermission(handle, requestIfNeeded) {
  const opts = { mode: 'readwrite' };
  if ((await handle.queryPermission(opts)) === 'granted') return true;
  if (!requestIfNeeded) return false;
  return (await handle.requestPermission(opts)) === 'granted';
}

/* 폴더를 처음 고를 때(또는 다시 고를 때) 호출 */
async function pickFolder() {
  const handle = await window.showDirectoryPicker();
  await ensurePermission(handle, true);
  try { await navigator.storage.persist(); } catch (e) { /* 지원 안 해도 무방 */ }
  // 브라우저 저장소가 멈춰 있어도 폴더는 이번 접속 동안 쓸 수 있게, 저장은 3초만 기다림 (다음 접속 때는 폴더를 다시 골라야 함)
  try {
    await Promise.race([saveHandle(handle), new Promise((_, rej) => setTimeout(() => rej(new Error('저장 시간 초과')), 3000))]);
  } catch (e) { console.warn('폴더 정보를 브라우저에 저장하지 못했어요:', e); }
  return handle;
}

/* 저장해둔 폴더가 있으면 반환, 권한이 끊겼으면 재요청(사용자 클릭 필요) */
async function getActiveFolder() {
  // 브라우저 저장소가 응답하지 않으면 '불러오는 중...' 에서 영영 멈추므로, 6초 안에 못 읽으면 폴더 선택 화면으로 넘김
  const stuck = new Promise((resolve) => setTimeout(() => {
    console.warn('저장된 폴더 정보를 읽지 못해 폴더 선택 화면으로 넘어갑니다.');
    resolve(null);
  }, 6000));
  const read = (async () => {
    const handle = await loadSavedHandle();
    if (!handle) return null;
    const ok = await ensurePermission(handle, false);
    if (ok) return handle;
    return { needsReconnect: true, handle };
  })();
  return Promise.race([read, stuck]);
}

async function reconnectFolder(handle) {
  const ok = await ensurePermission(handle, true);
  return ok ? handle : null;
}

/* ===================== db.json 읽기/쓰기 ===================== */
async function readDb(folderHandle) {
  try {
    const fileHandle = await folderHandle.getFileHandle('db.json', { create: false });
    const file = await fileHandle.getFile();
    const text = await file.text();
    return { ...DEFAULT_DB, ...JSON.parse(text) };
  } catch (e) {
    // 파일이 아직 없으면 기본값으로 새로 만들어줌
    await writeDb(folderHandle, DEFAULT_DB);
    return { ...DEFAULT_DB };
  }
}

async function writeDb(folderHandle, data) {
  const fileHandle = await folderHandle.getFileHandle('db.json', { create: true });
  const writable = await fileHandle.createWritable();
  await writable.write(JSON.stringify(data, null, 2));
  await writable.close();
}

window.LocalStore = { DEFAULT_DB, pickFolder, getActiveFolder, reconnectFolder, readDb, writeDb };

/* ===================== 데모/테스트 모드: 주소 끝에 ?mock=1 을 붙이면 실제 폴더 없이 메모리상의 가짜 데이터로 둘러볼 수 있음 ===================== */
if (location.search.includes('mock=1')) {
  let MOCK_DATA = JSON.parse(JSON.stringify(DEFAULT_DB));
  MOCK_DATA.students = [
    { id: 1, number: 1, name: '강민준', gender: 'M', birthday: '2014-03-15', allergies: '', healthNotes: '', parentPhone: '010-1234-5678', points: 45, group: 1 },
    { id: 2, number: 2, name: '고서연', gender: 'F', birthday: '2014-07-22', allergies: '땅콩', healthNotes: '', parentPhone: '010-2345-6789', points: 52, group: 1 },
    ...['김도윤', '김하은', '박지호', '배수아', '서준우', '윤채원', '이시우', '임나은', '정우진', '최유나'].map((name, i) => ({ id: i + 3, number: i + 3, name, gender: i % 2 ? 'F' : 'M', birthday: '', allergies: '', healthNotes: '', parentPhone: '', points: 30 + i, group: 2 })),
  ];
  MOCK_DATA.assignments = [
    { id: 'as1', title: '독서록 2편 쓰기', subject: '활동', type: '과제', dueDate: '2026-11-12', createdAt: '2026-11-12T09:00:00Z', submissions: { 1: {}, 2: {}, 3: {}, 4: {}, 5: {}, 6: {}, 7: {}, 8: {}, 9: {}, 10: {}, 11: {}, 12: {} }, total: 12 },
    { id: 'as2', title: '과학 실험 보고서', subject: '활동', type: '수행평가', dueDate: '2026-11-13', createdAt: '2026-11-13T09:00:00Z', submissions: { 1: {}, 3: {}, 4: {}, 7: {} }, total: 12 },
    { id: 'as3', title: '수학 익힘책 34~35쪽', subject: '활동', type: '과제', dueDate: '2026-11-14', createdAt: '2026-11-14T09:00:00Z', submissions: { 2: {}, 5: {}, 6: {}, 8: {}, 9: {} }, total: 12 },
  ];
  MOCK_DATA.assignments[0].submissions[1] = { grade: '상' };
  MOCK_DATA.assignments[0].submissions[2] = { grade: '중' };
  MOCK_DATA.students[0].aiSummary = '친구들과 협력하여 과제를 해결하는 태도가 돋보이며, 맡은 역할을 끝까지 책임감 있게 수행함.';
  MOCK_DATA.studentRecords = {
    1: [{ id: 'r1', date: '2026-11-10', type: 'observation', category: '교우', content: '모둠 활동에서 친구의 의견을 먼저 듣고 정리해 줌.' }, { id: 'r2', date: '2026-11-12', type: 'counseling', category: '학습', content: '수학 분수 계산에서 어려움을 느낀다고 상담함.' }],
  };
  const mockWeek = { 월: ['국어', '수학', '사회', '체육', '음악', '창체'], 화: ['수학', '과학', '국어', '영어', '미술', '미술'], 수: ['국어', '도덕', '수학', '체육', '실과', ''], 목: ['과학', '과학', '영어', '국어', '사회', '음악'], 금: ['수학', '국어', '사회', '체육', '창체', ''], 토: ['국어', '수학', '과학', '사회', '영어', '음악'] };
  MOCK_DATA.weeklyPlans = { '2026-11-09': Object.fromEntries(Object.entries(mockWeek).map(([d, subs]) => [d, Object.fromEntries(subs.map((s, i) => [i + 1, { subject: s, content: s ? `${s} ${i + 3}단원` : '' }]))])) };
  MOCK_DATA.ddays = [{ id: 'd1', name: '현장체험학습', date: '2026-12-20', emoji: '🚌' }];
  MOCK_DATA.announcements = [{ id: 'a1', title: '테스트 공지', content: '목(mock) 모드 테스트용 공지입니다.', type: 'general', date: '2026-11-13' }];
  MOCK_DATA.settings.thermometerGoal = 100;
  MOCK_DATA.settings.googleApiKey = "mock";
  MOCK_DATA.settings.calendarId1 = 'ko.south_korea#holiday@group.v.calendar.google.com'; // 공개 공휴일 달력(확인용)

  const fakeHandle = {
    queryPermission: async () => 'granted',
    requestPermission: async () => 'granted',
    getFileHandle: async () => ({
      // 같은 탭에서 새로고침해도 남도록 sessionStorage에 둠 (탭을 닫으면 초기화)
      getFile: async () => ({ text: async () => { try { return sessionStorage.getItem('mockDb') || JSON.stringify(MOCK_DATA); } catch { return JSON.stringify(MOCK_DATA); } } }),
      createWritable: async () => ({
        write: async (text) => { MOCK_DATA = JSON.parse(text); try { sessionStorage.setItem('mockDb', text); } catch {} },
        close: async () => {},
      }),
    }),
  };

  window.LocalStore.pickFolder = async () => fakeHandle;
  window.LocalStore.getActiveFolder = async () => fakeHandle;
  window.LocalStore.reconnectFolder = async () => fakeHandle;
  console.warn('[mock 모드] 실제 폴더 대신 메모리 안의 가짜 데이터를 사용합니다. 새로고침하면 초기화됩니다.');
}

/* ===================== 날짜/기타 헬퍼 (utils/helpers.js 포팅) ===================== */
const DAYS_KR = ['일', '월', '화', '수', '목', '금', '토'];

function getDayName(date = new Date()) { return DAYS_KR[date.getDay()]; }

function formatDate(date, format = 'full') {
  const d = typeof date === 'string' ? new Date(date) : date;
  const y = d.getFullYear(), m = d.getMonth() + 1, day = d.getDate(), dow = DAYS_KR[d.getDay()];
  switch (format) {
    case 'full': return `${y}년 ${m}월 ${day}일 (${dow})`;
    case 'short': return `${m}/${day} (${dow})`;
    case 'month': return `${y}년 ${m}월`;
    case 'iso': return `${y}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    default: return `${m}월 ${day}일`;
  }
}

function getDday(targetDate) {
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const target = new Date(targetDate); target.setHours(0, 0, 0, 0);
  const diff = Math.ceil((target - today) / (1000 * 60 * 60 * 24));
  if (diff === 0) return 'D-Day';
  if (diff > 0) return `D-${diff}`;
  return `D+${Math.abs(diff)}`;
}

function isTodayBirthday(birthday) {
  if (!birthday) return false;
  const today = new Date(); const bd = new Date(birthday);
  return today.getMonth() === bd.getMonth() && today.getDate() === bd.getDate();
}

function getAvatarColor(gender) { return gender === 'M' ? 'male' : 'female'; }
function getInitials(name) { return name.slice(0, 1); }

function getCurrentPeriod() {
  const now = new Date();
  const time = now.getHours() * 60 + now.getMinutes();
  const periods = [
    { p: 1, start: 540, end: 580 }, { p: 2, start: 590, end: 630 },
    { p: 3, start: 650, end: 690 }, { p: 4, start: 700, end: 740 },
    { p: 5, start: 750, end: 790 }, { p: 6, start: 840, end: 880 },
  ];
  const found = periods.find(p => time >= p.start && time <= p.end);
  return found ? found.p : null;
}

function shuffleArray(arr) {
  const a = [...arr];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

function generateUUID() {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') return crypto.randomUUID();
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => {
    const r = Math.random() * 16 | 0, v = c === 'x' ? r : (r & 0x3 | 0x8);
    return v.toString(16);
  });
}

function getWeekStart(date = new Date()) {
  const d = new Date(date);
  const day = d.getDay();
  const diff = d.getDate() - day + (day === 0 ? -6 : 1);
  d.setDate(diff); d.setHours(0, 0, 0, 0);
  return d;
}

function toISODate(d) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

// 생일을 "YYYY-MM-DD" 로 맞춤. 엑셀 날짜 칸은 숫자(1900년부터 센 날 수)로 들어오고,
// 사람이 친 글자는 2014.3.15 / 2014/03/15 / 2014년 3월 15일 / 20140315 / 140315 처럼 제각각이라서.
// 알아볼 수 없으면 원래 값을 그대로 돌려줘서 지우지는 않음.
function normalizeBirthday(v) {
  if (v === null || v === undefined || v === "") return "";
  const iso = (y, m, d) => (m >= 1 && m <= 12 && d >= 1 && d <= 31) ? y + "-" + String(m).padStart(2, "0") + "-" + String(d).padStart(2, "0") : null;
  if (typeof v === "number" && v > 0 && v < 100000) {
    const dt = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return iso(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate()) || String(v);
  }
  if (v instanceof Date && !isNaN(v)) return iso(v.getFullYear(), v.getMonth() + 1, v.getDate());
  const s = String(v).trim();
  let m = s.match(/^(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return iso(+m[1], +m[2], +m[3]) || s;
  m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (m) return iso(+m[1], +m[2], +m[3]) || s;
  m = s.match(/^(\d{2})(\d{2})(\d{2})$/);
  if (m) return iso(2000 + +m[1], +m[2], +m[3]) || s;
  if (/^\d{5}$/.test(s)) return normalizeBirthday(+s);
  return s;
}

// 오늘부터 limit일 안에 오는 학생 생일·달력 일정을 '다가오는 날' 항목으로 만듦 (저장하지 않고 열 때마다 계산)
// 생일이 올해 이미 지났으면 내년 생일로, 2월 29일생은 평년엔 2월 28일로 봄
function upcomingAutoDays(students, events, today, limit) {
  const t0 = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const dayDiff = (d) => Math.round((d - t0) / 86400000);
  const out = [];
  for (const s of students || []) {
    const m = /^\d{4}-(\d{2})-(\d{2})$/.exec(normalizeBirthday(s.birthday));
    if (!m) continue;
    const mon = +m[1] - 1, day = +m[2];
    const onYear = (y) => { const d = new Date(y, mon, day); return d.getMonth() === mon ? d : new Date(y, mon + 1, 0); };
    let next = onYear(t0.getFullYear());
    if (next < t0) next = onYear(t0.getFullYear() + 1);
    if (dayDiff(next) <= limit) out.push({ id: "auto-bd-" + s.id, name: s.name + " 생일", date: toISODate(next), emoji: "🎂", auto: "생일" });
  }
  const seen = new Set();
  for (const ev of events || []) {
    const d = ev.allDay ? new Date(ev.start + "T00:00:00") : new Date(ev.start);
    const day = new Date(d.getFullYear(), d.getMonth(), d.getDate());
    const n = dayDiff(day);
    const key = ev.title + "|" + toISODate(day);
    if (n < 0 || n > limit || seen.has(key)) continue;
    seen.add(key);
    out.push({ id: "auto-cal-" + ev.id + "-" + toISODate(day), name: ev.title, date: toISODate(day), emoji: "📅", auto: "달력" });
  }
  return out;
}

window.Helpers = {
  getDayName, formatDate, getDday, isTodayBirthday, getAvatarColor, getInitials,
  getCurrentPeriod, shuffleArray, generateUUID, getWeekStart, toISODate, normalizeBirthday, upcomingAutoDays,
};

/* ===================== NEIS API (급식 / 학사일정) ===================== */
const ATPT_OFCDC_SC_CODE = 'F10';
const SD_SCHUL_CODE = '7402204'; // 하남중앙초 (NEIS 학교기본정보에서 확인)
const MEAL_URL = 'https://open.neis.go.kr/hub/mealServiceDietInfo';
const SCHEDULE_URL = 'https://open.neis.go.kr/hub/SchoolSchedule';

function neisTodayString() {
  const t = new Date();
  return `${t.getFullYear()}${String(t.getMonth() + 1).padStart(2, '0')}${String(t.getDate()).padStart(2, '0')}`;
}

async function fetchTodayLunch(date = neisTodayString()) {
  try {
    const url = `${MEAL_URL}?Type=json&pIndex=1&pSize=1&ATPT_OFCDC_SC_CODE=${ATPT_OFCDC_SC_CODE}&SD_SCHUL_CODE=${SD_SCHUL_CODE}&MLSV_YMD=${date}`;
    const res = await fetch(url, { signal: AbortSignal.timeout ? AbortSignal.timeout(8000) : undefined }); // NEIS가 막힌 망에서 무한 대기하지 않게
    if (!res.ok) throw new Error('네트워크 응답이 정상이 아닙니다.');
    const data = await res.json();
    if (!data.mealServiceDietInfo) return null;
    const row = data.mealServiceDietInfo[1].row[0];
    return {
      date: row.MLSV_YMD, type: row.MMEAL_SC_NM,
      menu: row.DDISH_NM.replace(/<br\/>/g, '\n').replace(/\([0-9.,]+\)/g, '').trim(),
      calories: row.CAL_INFO,
    };
  } catch (e) { console.error('급식 정보를 가져오는 중 오류 발생:', e); return null; }
}

async function fetchSchoolHoliday(date = neisTodayString()) {
  try {
    const url = `${SCHEDULE_URL}?Type=json&pIndex=1&pSize=10&ATPT_OFCDC_SC_CODE=${ATPT_OFCDC_SC_CODE}&SD_SCHUL_CODE=${SD_SCHUL_CODE}&AA_YMD=${date}`;
    const res = await fetch(url, { signal: AbortSignal.timeout ? AbortSignal.timeout(8000) : undefined });
    if (!res.ok) throw new Error('네트워크 응답이 정상이 아닙니다.');
    const data = await res.json();
    if (data.SchoolSchedule) {
      const row = data.SchoolSchedule[1].row.find(r => r.SBTR_DD_SC_NM === '휴업일');
      if (row) return { isHoliday: true, name: row.EVENT_NM || '휴업일' };
    }
    return { isHoliday: false, name: '' };
  } catch (e) { console.error('학사일정 정보를 가져오는 중 오류 발생:', e); return null; }
}

window.NeisApi = { fetchTodayLunch, fetchSchoolHoliday };

/* ===================== 날씨 · 미세먼지 (Open-Meteo, 키 필요 없음) ===================== */
const WEATHER_LAT = 35.1526, WEATHER_LON = 126.8895; // 광주 서구
function weatherLook(code) {
  if (code === 0) return ['☀️', '맑음'];
  if (code <= 2) return ['🌤️', '구름 조금'];
  if (code === 3) return ['☁️', '흐림'];
  if (code === 45 || code === 48) return ['🌫️', '안개'];
  if (code >= 51 && code <= 57) return ['🌦️', '이슬비'];
  if ((code >= 61 && code <= 67) || (code >= 80 && code <= 82)) return ['🌧️', '비'];
  if ((code >= 71 && code <= 77) || code === 85 || code === 86) return ['❄️', '눈'];
  if (code >= 95) return ['⛈️', '뇌우'];
  return ['🌡️', '날씨'];
}
// 환경부 기준 4단계 (pm10 / pm2.5)
function dustGrade(v, cuts) {
  if (v == null || isNaN(v)) return null;
  const names = ['좋음', '보통', '나쁨', '매우나쁨'];
  const i = v <= cuts[0] ? 0 : v <= cuts[1] ? 1 : v <= cuts[2] ? 2 : 3;
  return { level: i, label: names[i], value: Math.round(v) };
}
async function fetchWeather() {
  const opt = { signal: AbortSignal.timeout ? AbortSignal.timeout(8000) : undefined };
  const w = fetch(`https://api.open-meteo.com/v1/forecast?latitude=${WEATHER_LAT}&longitude=${WEATHER_LON}&current=temperature_2m,weather_code&timezone=Asia%2FSeoul`, opt).then(r => r.ok ? r.json() : Promise.reject(r.status));
  const a = fetch(`https://air-quality-api.open-meteo.com/v1/air-quality?latitude=${WEATHER_LAT}&longitude=${WEATHER_LON}&current=pm10,pm2_5&timezone=Asia%2FSeoul`, opt).then(r => r.ok ? r.json() : Promise.reject(r.status));
  const [wr, ar] = await Promise.allSettled([w, a]);
  const out = {};
  if (wr.status === 'fulfilled' && wr.value.current) {
    const [icon, label] = weatherLook(wr.value.current.weather_code);
    out.icon = icon; out.label = label; out.temp = Math.round(wr.value.current.temperature_2m);
  }
  if (ar.status === 'fulfilled' && ar.value.current) {
    out.pm10 = dustGrade(ar.value.current.pm10, [30, 80, 150]);
    out.pm25 = dustGrade(ar.value.current.pm2_5, [15, 35, 75]);
  }
  return (out.icon || out.pm10) ? out : null;
}

window.WeatherApi = { fetchWeather };


/* ===================== 구글 캘린더 일정 읽기 (공개 달력 + Google API 키) ===================== */
// 설정 칸에는 ID, 공유 주소, <iframe> 코드 무엇을 넣어도 달력 ID만 뽑아냄
function extractCalendarId(input) {
  const s = String(input || "").trim();
  if (!s) return "";
  const srcAttr = s.match(/src="([^"]+)"/);
  const u = srcAttr ? srcAttr[1] : s;
  if (u.includes("calendar.google.com") && u.includes("src=")) { const m = u.match(/src=([^&"]+)/); return m ? decodeURIComponent(m[1]) : ""; }
  return u;
}

async function fetchCalendarEvents(calendarInputs, apiKey, timeMin, timeMax) {
  const lists = await Promise.all(calendarInputs.map(async (raw) => {
    const id = extractCalendarId(raw);
    if (!id) return [];
    const params = new URLSearchParams({ key: apiKey, timeMin: timeMin.toISOString(), timeMax: timeMax.toISOString(), singleEvents: "true", orderBy: "startTime", maxResults: "250" });
    const res = await fetch("https://www.googleapis.com/calendar/v3/calendars/" + encodeURIComponent(id) + "/events?" + params);
    if (!res.ok) {
      const body = await res.json().catch(() => ({}));
      throw new Error((body && body.error && body.error.message) || ("HTTP " + res.status));
    }
    const data = await res.json();
    return (data.items || []).filter(e => e.status !== "cancelled" && e.start).map(e => ({
      id: e.id, title: e.summary || "(제목 없음)", allDay: !!e.start.date,
      start: e.start.dateTime || e.start.date, end: (e.end && (e.end.dateTime || e.end.date)) || e.start.dateTime || e.start.date,
    }));
  }));
  return lists.flat();
}

// 일정을 주간 표 칸에 나눔: 수업 시간과 겹치면 그 교시 칸, 하루 종일·수업 밖 시간이면 요일 머리에
// days: [{ day: "월", iso: "2026-11-09" }], slots: { 1: [540, 580], ... } (분 단위)
function placeEventsInWeek(events, days, slots) {
  const cells = {}, dayNotes = {};
  const push = (obj, k, v) => { (obj[k] = obj[k] || []).push(v); };
  const hhmm = (m) => String(Math.floor(m / 60)).padStart(2, "0") + ":" + String(m % 60).padStart(2, "0");
  for (const ev of events) {
    for (const d of days) {
      if (ev.allDay) { if (ev.start <= d.iso && d.iso < ev.end) push(dayNotes, d.day, ev.title); continue; }
      const s = new Date(ev.start), e = new Date(ev.end);
      const dayStart = new Date(d.iso + "T00:00:00"), dayEnd = new Date(dayStart.getTime() + 86400000);
      if (!(s < dayEnd && e > dayStart)) continue;
      const from = s <= dayStart ? 0 : s.getHours() * 60 + s.getMinutes();
      const to = e >= dayEnd ? 1440 : e.getHours() * 60 + e.getMinutes();
      let inClass = false;
      for (const p of Object.keys(slots)) { const [a, b] = slots[p]; if (from < b && to > a) { push(cells, d.day + "-" + p, ev.title); inClass = true; } }
      if (!inClass) push(dayNotes, d.day, (from > 0 ? hhmm(from) + " " : "") + ev.title);
    }
  }
  return { cells, dayNotes };
}

window.GoogleCalApi = { extractCalendarId, fetchCalendarEvents, placeEventsInWeek };
// 둘러보기(?mock=1) 모드: 실제 구글 대신 예시 일정 3개
if (location.search.includes("mock=1")) {
  window.GoogleCalApi.fetchCalendarEvents = async (inputs, key, timeMin) => {
    const day = (n) => { const x = new Date(timeMin); x.setDate(x.getDate() + n); return toISODate(x); };
    return [
      { id: "m1", title: "공개수업", allDay: false, start: day(0) + "T10:00:00", end: day(0) + "T11:20:00" },
      { id: "m2", title: "현장체험학습", allDay: true, start: day(2), end: day(3) },
      { id: "m3", title: "교직원 회의", allDay: false, start: day(3) + "T15:30:00", end: day(3) + "T16:30:00" },
    ];
  };
}

/* ===================== Gemini (브라우저에서 직접 호출) ===================== */
async function generateBehaviorSummary(studentData, apiKey) {
  if (!apiKey) throw new Error('Gemini API 키가 설정되지 않았습니다. 설정에서 입력해주세요.');

  const recordsText = (studentData.records || []).map(r => `- [${r.date}] [${r.category}] ${r.content}`).join('\n') || '기록 없음';
  const evaluationsText = (studentData.evaluations || []).map(e => `- [${e.title}] ${e.grade || '제출'}`).join('\n') || '기록 없음';

  const prompt = `
당신은 초등학교 교사입니다. 다음 학생의 기록을 바탕으로 생활기록부용 행동발달 종합의견을 작성해주세요.

[학생 정보]
이름: ${studentData.name}
성별: ${studentData.gender === 'M' ? '남' : '여'}
포인트: ${studentData.points || 0}점

[관찰/상담 기록]
${recordsText}

[과제/수행평가 결과]
${evaluationsText}

[요청 사항]
1. 이 학생의 학교생활, 교우관계, 학업태도를 종합적으로 요약해주세요.
2. 장점을 부각하되, 발전할 점도 부드럽게 포함해주세요.
3. 생활기록부에 들어갈 만한 정중한 교사 어투(~함, ~임 형태)로 300자 내외로 작성해 주세요.
`;

  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash:generateContent?key=${apiKey}`;
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }),
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.error?.message || 'AI 종합의견 생성 중 오류가 발생했습니다.');
  }
  const data = await res.json();
  const text = data?.candidates?.[0]?.content?.parts?.[0]?.text;
  if (!text) throw new Error('AI 응답을 읽을 수 없습니다.');
  return text;
}

window.GeminiApi = { generateBehaviorSummary };

/* ===================== 엑셀(학생 명단) ===================== */
function downloadStudentTemplate() {
  const templateData = [{ 번호: 1, 이름: '홍길동', 성별: 'M', 생일: '2014-01-01', 연락처: '010-0000-0000' }];
  const ws = XLSX.utils.json_to_sheet(templateData);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '학생명단');
  XLSX.writeFile(wb, '학생명단양식.xlsx');
}

function parseStudentExcel(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: 'binary' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        resolve(XLSX.utils.sheet_to_json(ws));
      } catch (e) { reject(e); }
    };
    reader.onerror = reject;
    reader.readAsBinaryString(file);
  });
}

window.ExcelApi = { downloadStudentTemplate, parseStudentExcel };

})();
