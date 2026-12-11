import { API_URL } from './config.js';

const role = document.body.dataset.role;
const el = id => document.getElementById(id);
const login = el('login');
const loginButton = login.querySelector('button');
const workspace = el('workspace');
const form = el('introduction');
const status = el('status');
const detailFields = ['interests', 'strength', 'goal'];
const storageKey = 'geekbyte-intro-' + role;
let token = sessionStorage.getItem(storageKey) || '';
let event = null;
let timer;
let generation = 0;
let receipt = '';
let photo = '';
let photoTask = Promise.resolve();
let queue = [];
let selected = '';
let revision = '';
let navigating = false;
let polling = false;
let selectionVersion = 0;

function notify(message = '', error = false) {
  status.textContent = message;
  status.dataset.error = String(error);
}

async function api(action, fields = {}) {
  if (!API_URL) throw new Error('운영자가 Apps Script 연결을 설정해야 합니다.');
  const response = await fetch(API_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=UTF-8' },
    body: JSON.stringify({ action, token, ...fields }),
    signal: AbortSignal.timeout(25000)
  });
  if (!response.ok) throw new Error('서버에 연결할 수 없습니다. 잠시 후 다시 시도하세요.');
  let result;
  try { result = await response.json(); }
  catch { throw new Error('Apps Script 배포 및 Google 권한 설정을 확인하세요.'); }
  if (!result.ok) throw Object.assign(new Error(result.message), { code: result.code });
  return result;
}

function handle(error) {
  if (error.code === 'AUTH') signOut();
  const message = error instanceof TypeError || error.name === 'TimeoutError'
    ? '서버 연결을 확인하고 다시 시도하세요.' : error.message;
  notify(message, true);
}

function showWorkspace(open) {
  const gate = el('gate');
  if (gate) gate.hidden = open;
  else login.hidden = open;
  workspace.hidden = !open;
}

function signOut() {
  generation++;
  clearTimeout(timer);
  sessionStorage.removeItem(storageKey);
  token = '';
  event = null;
  selected = '';
  revision = '';
  queue = [];
  if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
  if (form) clearForm();
  else paintScreen({ event: null, queue: [], profile: null, revision: '' });
  showWorkspace(false);
  notify();
  login.elements.password.focus();
}

function start() {
  clearTimeout(timer);
  showWorkspace(true);
  void poll(++generation);
}

async function poll(version) {
  if (version !== generation || !token) return;
  if (navigating || polling) {
    timer = setTimeout(() => poll(version), 750);
    return;
  }
  polling = true;
  const selecting = selectionVersion;
  try {
    const data = await api(role === 'input' ? 'inputStatus' : 'screen', { revision });
    if (version !== generation) return;
    if (role === 'input') {
      paintInput(data.event);
    } else if (!navigating && selecting === selectionVersion) {
      paintScreen(data);
      if (status.dataset.error === 'true') notify();
    }
  } catch (error) {
    if (version === generation) handle(error);
  } finally {
    polling = false;
    if (version === generation && token) {
      timer = setTimeout(() => poll(version), role === 'screen' ? 4000 : 10000);
    }
  }
}

login.addEventListener('submit', async e => {
  e.preventDefault();
  loginButton.disabled = true;
  notify('확인 중…');
  try {
    const result = await api('login', { role, password: login.elements.password.value });
    token = result.token;
    sessionStorage.setItem(storageKey, token);
    login.reset();
    notify();
    start();
  } catch (error) { handle(error); }
  finally { loginButton.disabled = false; }
});

el('logout').addEventListener('click', signOut);

function paintInput(updated) {
  if (event?.id !== updated?.id) {
    receipt = '';
    notify(event ? '행사가 변경되었습니다. 새 행사명을 확인한 뒤 제출해 주세요.' : '');
  }
  event = updated;
  el('event-title').textContent = updated?.title || '진행 중인 행사가 없습니다.';
  form.hidden = !updated;
}

function clearForm() {
  form.reset();
  receipt = '';
  photo = '';
  photoTask = Promise.resolve();
  el('photo-preview').hidden = true;
  el('photo-preview').removeAttribute('src');
  el('length').textContent = '0 / 100';
}

async function resizePhoto(file) {
  if (file.size > 25 * 1024 * 1024) throw new Error('25MB 이하의 사진을 선택하세요.');
  const url = URL.createObjectURL(file);
  const picture = new Image();
  picture.src = url;
  try {
    await picture.decode();
    const size = Math.min(880, picture.naturalWidth, picture.naturalHeight);
    const crop = Math.min(picture.naturalWidth, picture.naturalHeight);
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = size;
    const context = canvas.getContext('2d');
    context.fillStyle = '#eef4fc';
    context.fillRect(0, 0, size, size);
    context.drawImage(picture, (picture.naturalWidth - crop) / 2, (picture.naturalHeight - crop) / 2,
      crop, crop, 0, 0, size, size);
    for (const quality of [.85, .72, .57, .4, .24]) {
      const image = canvas.toDataURL('image/jpeg', quality);
      if (image.length <= 230000) return image;
    }
    throw new Error('용량이 더 작은 사진을 선택하세요.');
  } finally { URL.revokeObjectURL(url); }
}

if (form) {
  form.hidden = true;
  form.addEventListener('input', () => {
    receipt = '';
    el('length').textContent = form.elements.bio.value.length + ' / 100';
  });
  form.elements.photo.addEventListener('change', () => {
    const input = form.elements.photo;
    const file = input.files[0];
    const preview = el('photo-preview');
    photo = '';
    preview.hidden = true;
    preview.removeAttribute('src');
    const task = file ? resizePhoto(file) : Promise.resolve('');
    photoTask = task;
    task.then(image => {
      if (task !== photoTask || !image) return;
      photo = image;
      preview.src = image;
      preview.hidden = false;
    }).catch(() => {
      if (task === photoTask) notify('사진을 열 수 없습니다. 다른 사진을 선택하거나 첨부를 지워 주세요.', true);
    });
  });
  form.addEventListener('submit', async e => {
    e.preventDefault();
    if (!event) return;
    const eventAtSubmit = event.id;
    const version = generation;
    const { name, position, bio, interests, strength, goal } = Object.fromEntries(new FormData(form));
    if (!name.trim() || !bio.trim()) {
      notify('이름과 한 줄 자기소개를 입력하세요.', true);
      return;
    }
    for (const element of form.elements) element.disabled = true;
    notify('제출 중…');
    try {
      await photoTask;
      if (version !== generation) return;
      if (event?.id !== eventAtSubmit) throw new Error('행사가 변경되었습니다. 행사명을 확인해 주세요.');
      receipt ||= crypto.randomUUID();
      await api('submit', { id: receipt, eventId: eventAtSubmit, name, position, bio, photo,
        interests, strength, goal });
      if (version !== generation) return;
      clearForm();
      notify('자기소개가 제출되었습니다.');
    } catch (error) {
      if (version === generation) handle(error);
    } finally {
      for (const element of form.elements) element.disabled = false;
    }
  });
}

function paintScreen(data) {
  event = data.event;
  selected = data.profile?.id || '';
  const picker = el('queue');
  if (JSON.stringify(queue) !== JSON.stringify(data.queue) || picker.options.length === 0) {
    queue = data.queue;
    picker.replaceChildren(new Option('대기 화면', ''), ...queue.map(item => new Option(item.name, item.id)));
  }
  picker.value = selected;
  const index = queue.findIndex(item => item.id === selected);
  el('previous').disabled = index < 0;
  el('next').disabled = index >= queue.length - 1;
  el('event-title').textContent = event?.title || '';
  el('standby-event').textContent = event?.title || '진행 중인 행사가 없습니다';
  el('standby').hidden = Boolean(data.profile);
  el('profile').hidden = !data.profile;
  const details = el('details');
  if (details) {
    let hasDetails = false;
    for (const field of detailFields) {
      const value = data.profile?.[field] || '';
      el(field).textContent = value;
      el(field).parentElement.hidden = !value;
      hasDetails ||= Boolean(value);
    }
    details.hidden = !hasDetails;
    el('profile').classList.toggle('with-details', hasDetails);
  }
  if (data.profile) {
    const { name, role: position, bio, photo } = data.profile;
    el('person').textContent = name;
    el('person').classList.toggle('long-name', name.length > 15);
    el('position').textContent = position;
    el('bio').textContent = bio;
    if (photo !== undefined) {
      el('portrait').hidden = !/^data:image\/jpeg;base64,/.test(photo);
      if (el('portrait').hidden) el('portrait').removeAttribute('src');
      else el('portrait').src = photo;
    }
  } else {
    el('portrait').hidden = true;
    el('portrait').removeAttribute('src');
    for (const id of ['person', 'position', 'bio']) el(id).textContent = '';
  }
  revision = data.revision;
}

async function select(id) {
  if (!event || navigating) return;
  const version = generation;
  selectionVersion++;
  navigating = true;
  el('queue').disabled = true;
  try {
    const result = await api('select', { id, eventId: event.id });
    if (version === generation) {
      paintScreen(result);
      notify();
    }
  } catch (error) {
    if (version === generation) {
      el('queue').value = selected;
      handle(error);
    }
  } finally {
    navigating = false;
    el('queue').disabled = false;
  }
}

function move(step) {
  const index = queue.findIndex(item => item.id === selected) + step;
  if (index === -1) void select('');
  else if (queue[index]) void select(queue[index].id);
}

if (role === 'screen') {
  el('queue').addEventListener('change', e => void select(e.target.value));
  el('previous').addEventListener('click', () => move(-1));
  el('next').addEventListener('click', () => move(1));
  el('fullscreen').addEventListener('click', async () => {
    try { await el('stage-wrap').requestFullscreen(); }
    catch { notify('전체 화면을 열 수 없습니다. 브라우저의 F11 기능을 이용하세요.', true); }
  });
  document.addEventListener('keydown', e => {
    if (!token || e.altKey || e.ctrlKey || e.metaKey || e.target.matches?.('input,select,textarea') ||
        !['ArrowLeft', 'ArrowRight'].includes(e.key)) return;
    e.preventDefault();
    move(e.key === 'ArrowRight' ? 1 : -1);
  });
}

if (token) start();
