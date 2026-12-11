const EVENT_TAB = '행사';
const INTRO_TAB = '자기소개';
const SESSION_TTL = 12 * 60 * 60 * 1000;
const PHOTO_CHUNK = 30000;
const PHOTO_COLUMNS = 8;
const DETAILS_COLUMN = 7 + PHOTO_COLUMNS;
const DETAIL_FIELDS = [
  ['interests', '취미'],
  ['strength', '장점'],
  ['goal', '이번 행사에서 해보고 싶은 일'],
  ['motivation', 'Geek Byte 팀에 합류하게 된 계기'],
  ['improvement', '보완할 점']
];
const DETAIL_HEADINGS = [...DETAIL_FIELDS.map(([, heading]) => heading), '생년월일 (운영용)'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('자기소개 운영')
    .addItem('초기 설정', 'setup')
    .addItem('새 행사 만들기 및 활성화', 'createEvent')
    .addItem('선택한 행사 활성화', 'activateSelectedEvent')
    .addToUi();
}

function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw new Error('Google Sheets의 자기소개 운영 메뉴에서 실행하세요.');
  withLock_(() => {
    const properties = PropertiesService.getScriptProperties();
    properties.setProperty('SPREADSHEET_ID', book.getId());
    if (!properties.getProperty('SESSION_SECRET')) {
      properties.setProperty('SESSION_SECRET', Utilities.getUuid() + Utilities.getUuid());
    }
    const eventSheet = initSheet_(book, EVENT_TAB, ['행사 ID', '행사명', '활성', '표시 중인 소개 ID']);
    const intro = initSheet_(book, INTRO_TAB, [
      '소개 ID', '행사 ID', '접수 시각', '이름', '소속/역할', '자기소개',
      ...Array.from({ length: PHOTO_COLUMNS }, (_, i) => '사진 데이터 ' + (i + 1))
    ]);
    if (!intro.isColumnHiddenByUser(7)) intro.hideColumns(7, PHOTO_COLUMNS);
    ensureDetailHeaders_(intro);
    if (eventSheet.getLastRow() === 1) {
      eventSheet.appendRow([Utilities.getUuid(), '2026 Geek Byte Winter Workshop', true, '']);
    }
    eventSheet.getRange(2, 3, eventSheet.getMaxRows() - 1, 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  });
  book.toast('스크립트 속성에서 INPUT_PASSWORD와 SCREEN_PASSWORD를 확인하세요.');
}

function createEvent() {
  const ui = SpreadsheetApp.getUi();
  const result = ui.prompt('새 행사', '행사명을 입력하세요.', ui.ButtonSet.OK_CANCEL);
  if (result.getSelectedButton() !== ui.Button.OK) return;
  const title = field_(result.getResponseText(), 60, true);
  withLock_(() => {
    const events = book_().getSheetByName(EVENT_TAB);
    events.appendRow([Utilities.getUuid(), sheetText_(title), false, '']);
    activateRow_(events, events.getLastRow());
  });
  SpreadsheetApp.getActiveSpreadsheet().toast('새 행사가 활성화되었습니다.');
}

function activateSelectedEvent() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range || range.getSheet().getName() !== EVENT_TAB || range.getRow() < 2) {
    SpreadsheetApp.getUi().alert('행사 탭에서 활성화할 행사 행을 선택하세요.');
    return;
  }
  withLock_(() => activateRow_(range.getSheet(), range.getRow()));
}

function onEdit(e) {
  if (!e || e.range.getSheet().getName() !== EVENT_TAB ||
      e.range.getColumn() !== 3 || e.range.getRow() < 2 ||
      e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1 || e.value !== 'TRUE') return;
  withLock_(() => {
    const sheet = e.range.getSheet();
    if (sheet.getRange(e.range.getRow(), 1).getValue()) activateRow_(sheet, e.range.getRow());
    else e.range.setValue(false);
  });
}

function doGet() {
  return json_({ ok: true, service: 'geekbyte-intro' });
}

function doPost(e) {
  try {
    const body = e.postData.contents;
    if (typeof body !== 'string' || body.length > 250000) fail_('INVALID', '사진이 너무 큽니다.');
    const request = JSON.parse(body);
    if (request.action === 'login') return json_({ ok: true, ...login_(request) });
    const role = authenticate_(request.token);
    switch (request.action) {
      case 'inputStatus':
        requireRole_(role, 'input');
        return json_({ ok: true, event: activeEvent_()?.public || null });
      case 'submit':
        requireRole_(role, 'input');
        return json_({ ok: true, ...withLock_(() => submit_(request)) });
      case 'screen':
        requireRole_(role, 'screen');
        return json_({ ok: true, ...screen_(request) });
      case 'select':
        requireRole_(role, 'screen');
        return json_({ ok: true, ...withLock_(() => select_(request)) });
      default:
        fail_('INVALID', '지원하지 않는 요청입니다.');
    }
  } catch (error) {
    if (error.code) return json_({ ok: false, code: error.code, message: error.message });
    console.error(error.stack);
    return json_({ ok: false, code: 'SERVER', message: '서버 연결에 문제가 있습니다. 잠시 후 다시 시도하세요.' });
  }
}

function password_(role) {
  const properties = PropertiesService.getScriptProperties();
  const input = properties.getProperty('INPUT_PASSWORD');
  const screen = properties.getProperty('SCREEN_PASSWORD');
  if (!input || !screen || !properties.getProperty('SESSION_SECRET')) {
    fail_('SETUP', '운영자가 초기 설정과 입력용·스크린용 비밀번호를 설정해야 합니다.');
  }
  return role === 'input' ? input : screen;
}

function login_(request) {
  const role = request.role;
  if (role !== 'input' && role !== 'screen') fail_('INVALID', '잘못된 접속 경로입니다.');
  const password = password_(role);
  const cache = CacheService.getScriptCache();
  const key = 'failed-logins-' + role;
  withLock_(() => {
    const failures = Number(cache.get(key) || 0);
    if (failures >= 45) fail_('RATE', '시도 횟수가 많습니다. 5분 후 다시 시도하세요.');
    if (typeof request.password !== 'string' || request.password.length > 256 ||
        !same_(signature_(request.password), signature_(password))) {
      cache.put(key, String(failures + 1), 300);
      fail_('PASSWORD', '비밀번호가 맞지 않습니다.');
    }
    cache.remove(key);
  });
  const payload = [role, Date.now() + SESSION_TTL, Utilities.getUuid()].join('.');
  return { token: payload + '.' + signature_(payload + '.' + password) };
}

function authenticate_(token) {
  if (typeof token !== 'string' || token.length > 150) requireRole_('', 'input');
  const [role, expiry, nonce, supplied, extra] = token.split('.');
  if (!supplied || extra !== undefined || (role !== 'input' && role !== 'screen') ||
      !/^\d{13}$/.test(expiry) || Number(expiry) <= Date.now() || !isId_(nonce)) requireRole_('', 'input');
  const payload = [role, expiry, nonce, password_(role)].join('.');
  if (!same_(supplied, signature_(payload))) requireRole_('', 'input');
  return role;
}

function signature_(value) {
  const secret = PropertiesService.getScriptProperties().getProperty('SESSION_SECRET');
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(value, secret)).replace(/=+$/, '');
}

function same_(a, b) {
  let difference = a.length ^ b.length;
  for (let i = 0; i < b.length; i++) difference |= (a.charCodeAt(i) || 0) ^ b.charCodeAt(i);
  return difference === 0;
}

function requireRole_(actual, expected) {
  if (actual !== expected) fail_('AUTH', '이 화면에 다시 로그인하세요.');
}

function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) fail_('SETUP', 'Google Sheets의 자기소개 운영 메뉴에서 초기 설정을 실행하세요.');
  return SpreadsheetApp.openById(id);
}

function initSheet_(book, tab, headings) {
  const sheet = book.getSheetByName(tab) || book.insertSheet(tab);
  if (!sheet.getLastRow()) {
    sheet.getRange(1, 1, 1, headings.length).setValues([headings]).setFontWeight('bold')
      .setBackground('#172b46').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, Math.min(6, headings.length), 165);
  }
  return sheet;
}

function activateRow_(sheet, row) {
  if (!sheet.getRange(row, 1).getValue()) fail_('EVENT', '행사 ID가 있는 행을 선택하세요.');
  sheet.getRange(2, 3, sheet.getLastRow() - 1, 1)
    .setValues(Array.from({ length: sheet.getLastRow() - 1 }, (_, i) => [i + 2 === row]));
  SpreadsheetApp.flush();
}

function activeEvent_() {
  const sheet = book_().getSheetByName(EVENT_TAB);
  const data = sheet.getDataRange().getValues().slice(1);
  const index = data.findIndex(row => row[2] === true && row[0] && row[1]);
  if (index < 0) return null;
  const [id, title, , selected] = data[index];
  return { public: { id: String(id), title: String(title) }, selected: String(selected), row: index + 2, sheet };
}

function matchingEvent_(id) {
  const event = activeEvent_();
  if (!event || event.public.id !== id) fail_('EVENT', '활성 행사가 변경되었습니다. 새 행사를 확인하세요.');
  return event;
}

function introductions_(event) {
  const sheet = event.sheet.getParent().getSheetByName(INTRO_TAB);
  const count = sheet.getLastRow() - 1;
  const rows = count ? sheet.getRange(2, 1, count, 6).getValues() : [];
  const items = rows.map(([id, eventId, , name, role, bio], i) => ({
    id: String(id), eventId: String(eventId), name: String(name), role: String(role), bio: String(bio), row: i + 2
  })).filter(item => item.eventId === event.public.id && item.id && item.name);
  return { sheet, items };
}

function ensureDetailHeaders_(sheet) {
  const headers = sheet.getRange(1, DETAILS_COLUMN, 1, DETAIL_HEADINGS.length);
  if (headers.getValues()[0].every((heading, i) => heading === DETAIL_HEADINGS[i])) return;
  headers.setValues([DETAIL_HEADINGS]).setFontWeight('bold').setBackground('#172b46').setFontColor('#ffffff');
  sheet.setColumnWidths(DETAILS_COLUMN, DETAIL_HEADINGS.length, 200);
}

function submit_(request) {
  const event = matchingEvent_(request.eventId);
  if (!isId_(request.id)) fail_('INVALID', '접수 ID를 확인할 수 없습니다.');
  const name = field_(request.name, 24, true);
  const role = field_(request.position, 42, false);
  const bio = field_(request.bio, 100, true);
  const details = DETAIL_FIELDS.map(([key]) => field_(request[key], 32, true));
  const birthDate = birthDate_(request.birthDate);
  const photo = request.photo || '';
  if (typeof photo !== 'string' || photo.length > PHOTO_CHUNK * PHOTO_COLUMNS ||
      (photo && !/^data:image\/jpeg;base64,[A-Za-z0-9+/]+={0,2}$/.test(photo))) {
    fail_('INVALID', '사진 파일을 확인하세요.');
  }
  const { sheet, items } = introductions_(event);
  if (items.some(item => item.id === request.id)) return { receipt: request.id };
  const image = Array.from({ length: PHOTO_COLUMNS }, (_, i) => {
    const part = photo.slice(i * PHOTO_CHUNK, (i + 1) * PHOTO_CHUNK);
    return part ? 'p:' + part : '';
  });
  ensureDetailHeaders_(sheet);
  sheet.appendRow([request.id, event.public.id, new Date(), sheetText_(name), sheetText_(role), sheetText_(bio),
    ...image, ...details.map(sheetText_), birthDate ? "'" + birthDate : '']);
  SpreadsheetApp.flush();
  return { receipt: request.id };
}

function screen_(request) {
  const event = activeEvent_();
  if (!event) return { event: null, queue: [], profile: null, revision: '' };
  const { sheet, items } = introductions_(event);
  const item = items.find(item => item.id === event.selected);
  const queue = items.map(({ id, name }) => ({ id, name }));
  const profile = item ? { id: item.id, name: item.name, role: item.role, bio: item.bio } : null;
  if (profile) {
    const values = sheet.getRange(item.row, DETAILS_COLUMN, 1, DETAIL_FIELDS.length).getValues()[0];
    DETAIL_FIELDS.forEach(([key], index) => { profile[key] = String(values[index]); });
  }
  const revision = signature_(JSON.stringify([event.public.id, profile || null]));
  if (profile && revision !== request.revision) {
    const cells = sheet.getRange(item.row, 7, 1, PHOTO_COLUMNS).getValues()[0];
    profile.photo = cells.map(part => String(part).slice(2)).join('');
  }
  return { event: event.public, queue, profile, revision };
}

function select_(request) {
  const event = matchingEvent_(request.eventId);
  if (request.id !== '' && !introductions_(event).items.some(item => item.id === request.id)) {
    fail_('INVALID', '소개를 찾을 수 없습니다.');
  }
  event.sheet.getRange(event.row, 4).setValue(request.id);
  SpreadsheetApp.flush();
  return screen_({});
}

function field_(value, max, required) {
  const text = typeof value === 'string' ? value.replace(/\s+/g, ' ').trim() : '';
  if ((required && !text) || text.length > max) fail_('INVALID', '필수 항목과 입력 길이를 확인하세요.');
  return text;
}

function birthDate_(value) {
  if (value === undefined || value === '') return '';
  if (typeof value === 'string' && /^[1-9]\d{3}-\d{2}-\d{2}$/.test(value)) {
    const date = new Date(value + 'T00:00:00Z');
    const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
    if (!isNaN(date.getTime()) && date.toISOString().slice(0, 10) === value && value <= today) return value;
  }
  fail_('INVALID', '생년월일을 확인하세요.');
}

function sheetText_(text) {
  return /^[=+\-@']/.test(text) ? "'" + text : text;
}

function isId_(value) {
  return typeof value === 'string' && /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(value);
}

function withLock_(callback) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(7000)) fail_('BUSY', '요청이 몰리고 있습니다. 잠시 후 다시 시도하세요.');
  try { return callback(); } finally { lock.releaseLock(); }
}

function fail_(code, message) {
  const error = new Error(message);
  error.code = code;
  throw error;
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
