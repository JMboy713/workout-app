import { readWorkbook, createCalculator } from './xlsx.js';
import { parseProgram, RM_SHEET, LIFTS } from './program.js';

const KEY = 'workout-app';
const DAY_NAMES = ['월', '화', '수', '목', '금', '토'];
const $ = (id) => document.getElementById(id);

// state = { book, rm: {squat,...}, done: {"주-요일-운동-세트": true}, picks: {"주-요일-운동": "운동명"}, week }
let state = null;
let program = null;
let tab = 'workout';
let day = (new Date().getDay() + 6) % 7; // 월=0 … 일=6
let calc = { weight: '', reps: '' };

function load() {
  try {
    const saved = JSON.parse(localStorage.getItem(KEY));
    if (saved) adopt(saved);
  } catch (e) {
    console.error(e);
  }
}
function adopt(next) {
  program = parseProgram(next.book);
  state = { done: {}, picks: {}, week: 0, ...next };
}
function save() {
  try {
    localStorage.setItem(KEY, JSON.stringify(state));
  } catch {
    alert('저장 공간에 기록하지 못했습니다. 개인정보 보호 모드인지 확인해 주세요.');
  }
}

// 항상 textContent로만 넣어, 파일 속 글이 HTML로 실행되지 않게 한다.
function h(tag, props = {}, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k === 'onclick' || k === 'oninput') el[k] = v;
    else if (v !== undefined && v !== false) el.setAttribute(k, v);
  }
  el.append(...children.flat().filter((c) => c !== null && c !== undefined && c !== false));
  return el;
}
const button = (props, ...children) => h('button', { type: 'button', ...props }, ...children);

const fmt = (n) => String(Math.round(n * 100) / 100);
function calculator() {
  const inputs = Object.fromEntries(LIFTS.map((l) => [`${RM_SHEET}!${l.cell}`, state.rm[l.id]]));
  return createCalculator(state.book, inputs);
}

function progress(w, d) {
  let done = 0;
  let total = 0;
  program.weeks[w].days[d].blocks.forEach((b, i) => (b.sets ?? []).forEach((_, s) => {
    total++;
    if (state.done[`${w}-${d}-${i}-${s}`]) done++;
  }));
  return { done, total, complete: total > 0 && done === total };
}

/* ---------- 화면 ---------- */

function render() {
  $('tabs').hidden = !state;
  for (const b of $('tabs').children) {
    b.dataset.tab === tab ? b.setAttribute('aria-current', 'page') : b.removeAttribute('aria-current');
  }
  const view = !state ? introView : { workout: workoutView, rm: rmView, more: moreView }[tab];
  $('view').replaceChildren(...view().flat().filter(Boolean));
}

function introView() {
  const installed = navigator.standalone || matchMedia('(display-mode: standalone)').matches;
  return [h('div', { class: 'intro' },
    h('h1', {}, '거인의 비밀'),
    h('p', {}, '가지고 있는 엑셀 파일을 불러오면 시작합니다. 파일은 이 기기 안에만 저장되고 인터넷으로 전송되지 않습니다.'),
    !installed && h('ol', {},
      h('li', {}, 'Safari의 공유 버튼을 누릅니다.'),
      h('li', {}, '‘홈 화면에 추가’를 누릅니다.'),
      h('li', {}, '홈 화면에 생긴 앱을 열고, 거기서 엑셀을 불러옵니다.')),
    button({ class: 'btn primary', onclick: () => $('xlsx-file').click() }, '엑셀 파일 불러오기'),
    h('p', { class: 'error', id: 'error', role: 'alert' }))];
}

function workoutView() {
  const w = state.week;
  const week = program.weeks[w];
  const head = [
    h('div', { class: 'weeks' }, program.weeks.map((x, i) =>
      button({ 'aria-pressed': i === w, onclick: () => { state.week = i; save(); render(); } }, x.sheet))),
    h('div', { class: 'days' }, [...DAY_NAMES, '일'].map((name, i) =>
      button({
        'aria-pressed': i === day,
        class: i < 6 && progress(w, i).complete ? 'complete' : undefined,
        onclick: () => { day = i; render(); scrollTo(0, 0); },
      }, name))),
  ];
  if (day === 6) return [...head, h('h1', {}, '휴식'), h('p', { class: 'terms' }, '오늘은 쉬는 날입니다.')];

  const today = week.days[day];
  const value = calculator();
  const { done, total } = progress(w, day);
  return [
    ...head,
    h('div', { class: 'day-head' },
      h('h1', {}, today.title), h('span', { class: 'count', id: 'count' }, `${done} / ${total}세트`)),
    week.terms.map((t) => h('p', { class: 'terms' }, t)),
    week.coach && h('details', {}, h('summary', {}, '이번 주 포인트'), h('p', { class: 'pre' }, week.coach)),
    today.blocks.map((b, i) => blockView(b, `${w}-${day}-${i}`, (ref) => value(week.sheet, ref))),
  ];
}

function blockView(block, id, value) {
  if (block.note) return h('p', { class: 'note pre' }, block.note);
  const light = block.sets.every((s) => !s.ref);
  return h('div', { class: 'block' },
    h('div', { class: 'kind' }, block.kind + (block.name ? '' : ' · 하나 선택')),
    block.name && h('h2', {}, block.name),
    block.options.length > 0 && h('div', { class: 'options' }, block.options.map((o) =>
      button({
        'aria-pressed': state.picks[id] === o,
        onclick: () => {
          state.picks[id] === o ? delete state.picks[id] : state.picks[id] = o;
          save();
          render();
        },
      }, o))),
    h('div', { class: light ? 'sets light' : 'sets' }, block.sets.map((s, n) => {
      const key = `${id}-${n}`;
      return button({
        class: 'set',
        'aria-pressed': !!state.done[key],
        'aria-label': `${n + 1}세트 ${s.ref ? `${fmt(Math.max(0, value(s.ref)))}kg ` : ''}${s.reps}회`,
        onclick: () => {
          if (state.done[key]) delete state.done[key];
          else {
            state.done[key] = true;
            if (block.rest) startTimer(block.rest);
          }
          save();
          render();
        },
      },
      h('span', { class: 'no' }, String(n + 1)),
      s.ref && h('span', { class: 'load' }, fmt(Math.max(0, value(s.ref))), h('small', {}, 'kg')),
      h('span', { class: 'reps' }, s.ref ? `× ${s.reps}` : `${s.reps}회`),
      h('span', { class: 'tempo' }, s.tempo ?? ''),
      h('span', { class: 'box' }));
    })));
}

function numberField(label, value, unit, onValue) {
  const input = h('input', { type: 'text', inputmode: 'decimal', autocomplete: 'off', value: value === '' ? '' : fmt(value) });
  input.oninput = () => {
    const n = Number(input.value.trim().replace(',', '.'));
    const ok = input.value.trim() !== '' && n > 0 && n <= 1000;
    input.setAttribute('aria-invalid', String(!ok));
    onValue(ok ? n : null);
  };
  return h('label', { class: 'field' }, label, h('span', {}, input, unit));
}

function rmView() {
  const table = h('div', { class: 'table' });
  const drawTable = () => {
    const value = calculator();
    const rows = Array.from({ length: 10 }, (_, i) => h('tr', {},
      h('th', { scope: 'row' }, `${50 + i * 5}%`),
      LIFTS.map((l) => h('td', {}, fmt(value(RM_SHEET, l.cell[0] + (+l.cell.slice(1) + 1 + i)))))));
    table.replaceChildren(h('table', {},
      h('thead', {}, h('tr', {}, h('th', {}, 'kg'), LIFTS.map((l) => h('th', { scope: 'col' }, l.name.replace('프레스', ''))))),
      h('tbody', {}, rows)));
  };
  drawTable();

  const result = h('p', { class: 'result', 'aria-live': 'polite' });
  const drawResult = () => {
    const { weight, reps } = calc;
    result.replaceChildren(...(weight && reps
      ? ['예상 1RM ', h('strong', {}, `${createCalculator(state.book, { [`${RM_SHEET}!F8`]: weight, [`${RM_SHEET}!G8`]: reps })(RM_SHEET, 'F10')}kg`)]
      : ['중량과 횟수를 넣으면 예상 1RM이 나옵니다.']));
  };
  drawResult();

  return [
    h('h1', {}, '1RM'),
    h('p', { class: 'terms' }, '바꾸면 모든 주차의 중량이 바로 다시 계산됩니다.'),
    LIFTS.map((l) => numberField(l.name, state.rm[l.id], 'kg', (n) => {
      if (n === null) return;
      state.rm[l.id] = n;
      save();
      drawTable();
    })),
    h('section', {}, h('h2', {}, '1RM 계산기'),
      numberField('중량', calc.weight, 'kg', (n) => { calc.weight = n ?? ''; drawResult(); }),
      numberField('횟수', calc.reps, '회', (n) => { calc.reps = n ?? ''; drawResult(); }),
      result),
    h('section', {}, h('h2', {}, '퍼센트별 중량'), table),
  ];
}

function moreView() {
  return [
    h('h1', {}, '안내·설정'),
    program.rules && h('section', {}, h('h2', {}, '주의사항'), h('p', { class: 'pre terms' }, program.rules)),
    h('section', {}, h('h2', {}, '기록'),
      button({ class: 'btn primary', onclick: newCycle }, '새 6주 시작하기'),
      button({ class: 'btn', onclick: exportBackup }, '백업 파일 저장'),
      button({ class: 'btn', onclick: () => $('backup-file').click() }, '백업 파일 불러오기'),
      button({ class: 'btn', onclick: () => $('xlsx-file').click() }, '엑셀 다시 불러오기'),
      button({ class: 'btn danger', onclick: eraseAll }, '이 기기에서 모두 삭제'),
      h('p', { class: 'error', id: 'error', role: 'alert' })),
  ];
}

/* ---------- 동작 ---------- */

function newCycle() {
  if (!confirm('모든 세트 체크를 지우고 1주차부터 시작할까요? 1RM은 그대로 남습니다.')) return;
  state.done = {};
  state.picks = {};
  state.week = 0;
  tab = 'workout';
  save();
  render();
}

function eraseAll() {
  if (!confirm('불러온 프로그램과 기록을 모두 삭제할까요? 되돌릴 수 없습니다.')) return;
  localStorage.removeItem(KEY);
  state = program = null;
  tab = 'workout';
  stopTimer();
  render();
}

async function exportBackup() {
  const file = new File([JSON.stringify(state)], `workout-backup-${new Date().toLocaleDateString('sv')}.json`, { type: 'application/json' });
  if (navigator.canShare?.({ files: [file] })) {
    try {
      await navigator.share({ files: [file] });
      return;
    } catch (e) {
      if (e.name === 'AbortError') return;
    }
  }
  const url = URL.createObjectURL(file);
  h('a', { href: url, download: file.name }).click();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

function onFile(id, handle) {
  $(id).onchange = async (event) => {
    const file = event.target.files[0];
    event.target.value = '';
    if (!file) return;
    try {
      await handle(file);
      save();
      render();
    } catch (e) {
      console.error(e);
      $('error').textContent = e.message;
    }
  };
}

onFile('xlsx-file', async (file) => {
  const book = await readWorkbook(await file.arrayBuffer());
  parseProgram(book); // 올바른 파일인지 먼저 확인
  // 다시 불러올 때는 앱에서 입력한 1RM과 기록을 유지한다.
  const rm = state?.rm ?? Object.fromEntries(LIFTS.map((l) => [l.id, book[RM_SHEET].cells[l.cell].v]));
  const first = !state;
  adopt({ ...state, book, rm });
  tab = first ? 'rm' : 'workout';
});

onFile('backup-file', async (file) => {
  let data;
  try {
    data = JSON.parse(await file.text());
  } catch {
    throw new Error('백업 파일이 아닙니다.');
  }
  if (!data?.book || !LIFTS.every((l) => data.rm?.[l.id] > 0)) throw new Error('백업 파일이 아닙니다.');
  if (!confirm('지금 기록을 백업 파일의 내용으로 바꿀까요?')) return;
  adopt(data);
  tab = 'workout';
});

/* ---------- 휴식 타이머 ---------- */

let timerEnd = 0;
let ticking = null;
let audio = null;
let wakeLock = null;

function startTimer(seconds) {
  // iOS는 터치 직후에만 소리를 허용하므로 세트를 누를 때 준비한다.
  audio ??= new AudioContext();
  audio.resume();
  navigator.wakeLock?.request('screen').then((lock) => {
    wakeLock?.release();
    wakeLock = lock;
    if (!ticking) releaseLock();
  }).catch(() => {});
  timerEnd = Date.now() + seconds * 1000;
  clearInterval(ticking);
  ticking = setInterval(tick, 250);
  $('timer').hidden = false;
  $('timer').classList.remove('over');
  tick();
}
function tick() {
  const left = Math.max(0, Math.ceil((timerEnd - Date.now()) / 1000));
  $('timer-left').textContent = left ? `${Math.floor(left / 60)}:${String(left % 60).padStart(2, '0')}` : '다음 세트';
  if (left) return;
  clearInterval(ticking);
  ticking = null;
  releaseLock();
  $('timer').classList.add('over');
  for (const at of [0, 0.25, 0.5]) {
    const osc = audio.createOscillator();
    osc.frequency.value = 880;
    osc.connect(audio.destination);
    osc.start(audio.currentTime + at);
    osc.stop(audio.currentTime + at + 0.12);
  }
}
function releaseLock() {
  wakeLock?.release();
  wakeLock = null;
}
function stopTimer() {
  clearInterval(ticking);
  ticking = null;
  releaseLock();
  $('timer').hidden = true;
}
$('timer-add').onclick = () => startTimer(Math.max(0, (timerEnd - Date.now()) / 1000) + 30);
$('timer-stop').onclick = stopTimer;

for (const b of $('tabs').children) {
  b.onclick = () => { tab = b.dataset.tab; render(); scrollTo(0, 0); };
}

load();
render();
navigator.serviceWorker?.register('sw.js');
