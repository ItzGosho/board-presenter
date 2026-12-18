import './polyfills.js';
import { createPptxViewer, setWasmSource } from '@extend-ai/react-pptx/vanilla';
import '@extend-ai/react-pptx/styles.css';
import './main.css';

const $ = (id) => document.getElementById(id);
const home = $('home'), show = $('show'), stage = $('stage'), bar = $('bar'), grid = $('grid');
const blank = $('blank'), fileInput = $('file'), message = $('message');

const PRESENTATION = /\.(pptx?|pptm|ppsx?|ppsm)$/i;
const wasmUrl = new URL('app/pptx.wasm', document.baseURI).href;
setWasmSource(wasmUrl);

let viewer = null;      // the open presentation, or null on the home screen
let slide = 0;
let total = 0;
let thumbCleanups = [];
let thumbObserver = null;

/* ---------- Log ----------
   Kept on this device only, so problems seen on the board can be read on the board. */

const LOG_KEY = 'presenter-log';
const LOG_MAX = 300;

function readLog() {
  try { return JSON.parse(localStorage.getItem(LOG_KEY)) || []; } catch (e) { return []; }
}

function log(text, kind = '') {
  const entries = readLog();
  entries.push({ t: Date.now(), text: String(text).slice(0, 1500), kind });
  try { localStorage.setItem(LOG_KEY, JSON.stringify(entries.slice(-LOG_MAX))); } catch (e) { /* storage unavailable */ }
  if (!$('log').hidden) showLog();
}

const describe = (e) => (e && (e.stack || e.message)) || String(e);
const megabytes = (bytes) => (bytes / 1048576).toFixed(1) + ' MB';

function showLog() {
  const memory = navigator.deviceMemory ? navigator.deviceMemory + ' GB memory, ' : '';
  $('log-device').textContent = `${memory}window ${innerWidth}x${innerHeight} at ${devicePixelRatio}x, ` +
    `${navigator.onLine ? 'online' : 'offline'}. ${navigator.userAgent}`;
  const list = $('log-list');
  list.replaceChildren();
  const entries = readLog();
  // Newest attempt first, but each attempt's own lines in the order they happened.
  const attempts = [];
  for (const entry of entries) {
    if (entry.kind === 'start' || !attempts.length) attempts.push([]);
    attempts[attempts.length - 1].push(entry);
  }
  for (const entry of attempts.reverse().flat()) {
    const item = document.createElement('li');
    item.className = entry.kind;
    const when = new Date(entry.t);
    item.textContent = `${when.toLocaleDateString()} ${when.toLocaleTimeString()}  ${entry.text}`;
    list.append(item);
  }
  if (!entries.length) {
    const item = document.createElement('li');
    item.className = 'empty';
    item.textContent = 'Nothing yet. Each presentation opened on this device is recorded here.';
    list.append(item);
  }
  $('log').hidden = false;
}

// Hidden so it never gets in the way: tap the top-left corner five times within three seconds.
// Works on the home screen and on an error message, not during a presentation.
let cornerTaps = [];
document.addEventListener('click', (e) => {
  if (!show.hidden || e.clientX > innerWidth * 0.12 || e.clientY > innerHeight * 0.18) { cornerTaps = []; return; }
  const now = Date.now();
  cornerTaps = cornerTaps.filter((t) => now - t < 3000).concat(now);
  if (cornerTaps.length >= 5) { cornerTaps = []; showLog(); }
});
$('log-close').addEventListener('click', () => { $('log').hidden = true; });
$('log-clear').addEventListener('click', () => {
  try { localStorage.removeItem(LOG_KEY); } catch (e) { /* storage unavailable */ }
  showLog();
});

window.addEventListener('error', (e) => log('Script error: ' + describe(e.error || e.message), 'bad'));
window.addEventListener('unhandledrejection', (e) => log('Unhandled error: ' + describe(e.reason), 'bad'));

/* ---------- Opening and closing ---------- */

const ERRORS = {
  'encrypted-document': 'This presentation has a password. Remove the password in PowerPoint, save it, and open it again.',
  'unsupported-format': 'This is not a PowerPoint file. Choose a .pptx or .ppt file.',
  'invalid-source': 'This is not a PowerPoint file. Choose a .pptx or .ppt file.',
  'fetch-failed': 'The presentation could not be downloaded. Check the board’s internet connection. If it was just uploaded, wait a minute and try again.',
  'resource-limit': 'This presentation is too large to open here. Compress its pictures in PowerPoint and try again.',
};

// What kind of file this really is, whatever its name says.
function signature(buffer) {
  const b = new Uint8Array(buffer.slice(0, 8));
  if (b[0] === 0x50 && b[1] === 0x4b) return 'zip container (.pptx)';
  if (b[0] === 0xd0 && b[1] === 0xcf) return 'OLE container (.ppt, or password protected)';
  return 'unknown, starts with ' + Array.from(b, (x) => x.toString(16).padStart(2, '0')).join(' ');
}

async function openFile(file) {
  log(`Open file "${file.name}", ${megabytes(file.size)}, type "${file.type || 'none'}"`, 'start');
  goFullscreen(); // has to happen now, while the tap that chose the file still counts
  let buffer;
  try {
    // Read here rather than in the library, so a file the board cannot read is told apart from one it cannot show.
    buffer = await file.arrayBuffer();
  } catch (error) {
    log('Reading the file failed: ' + describe(error), 'bad');
    return fail('The board could not read this file. Copy it to the board’s Downloads folder and open it from there.', describe(error));
  }
  log(`Read ${megabytes(buffer.byteLength)}: ${signature(buffer)}`);
  open(buffer, file.name);
}

function open(source, name) {
  destroyViewer();
  window.presenterCause = null;
  const started = Date.now();
  const seconds = () => ((Date.now() - started) / 1000).toFixed(1) + ' s';
  if (typeof source === 'string') log(`Open hosted "${name}" from ${source}`, 'start');
  message.hidden = true;
  home.hidden = true;
  show.hidden = false;
  slide = 0;
  total = 0;
  document.title = name;
  updateBar();
  wakeBar();
  // Makes the board's Back button return to the home screen instead of leaving the page.
  if (!history.state || !history.state.showing) history.pushState({ showing: true }, '');
  goFullscreen();
  keepAwake();

  viewer = createPptxViewer(stage, {
    source,
    mode: 'slide',
    defaultZoom: 'fit-page',
    height: '100%',
    showToolbar: false,
    showThumbnails: false,
    loadingState: 'Opening ' + name,
    errorState: ' ',
    parseOptions: { maxInputBytes: 500 * 1024 * 1024 },
    onLoad(presentation) {
      total = presentation.document.slides.length;
      log(`Parsed in ${seconds()}: ${total} slides, format ${presentation.document.format}`);
      const counts = {};
      for (const w of presentation.warnings) counts[w.code] = (counts[w.code] || 0) + 1;
      const codes = Object.keys(counts);
      if (codes.length) log('Content that may not look right: ' + codes.map((c) => `${c} x${counts[c]}`).join(', '));
      for (const w of presentation.warnings.slice(0, 25)) {
        log(`  ${w.slideIndex === undefined ? '' : 'slide ' + (w.slideIndex + 1) + ': '}${w.message}`);
      }
      updateBar();
      if (!total) fail('This presentation has no slides.');
    },
    onReady() {
      log(`Showing first slide after ${seconds()}`);
    },
    onSlideChange(index) {
      slide = index;
      updateBar();
    },
    onError(error) {
      console.error(error);
      const causes = [error, error.cause, window.presenterCause].filter(Boolean).map((c) => c.message || String(c));
      log(`Failed after ${seconds()} on slide ${slide + 1} of ${total || '?'} [${error.code}]: ` +
        [...new Set(causes)].join(' | '), 'bad');
      if (ERRORS[error.code]) return fail(ERRORS[error.code]);
      fail('This presentation could not be opened on this device.',
        [...new Set(causes)].join(' | ') + ' | ' + navigator.userAgent);
    },
  });
}

function fail(text, detail = '') {
  // Deferred: this runs inside a viewer callback, and closing destroys the viewer.
  setTimeout(() => {
    close();
    $('message-text').textContent = text;
    $('message-detail').textContent = detail;
    message.hidden = false;
    $('message-ok').focus();
  });
}

function destroyViewer() {
  closeGrid();
  blank.hidden = true;
  if (viewer) viewer.destroy();
  viewer = null;
}

function close() {
  if (history.state && history.state.showing) history.back(); // popstate does the rest
  else showHome();
}

function showHome() {
  destroyViewer();
  show.hidden = true;
  home.hidden = false;
  document.title = 'Board Presenter';
  if (wakeLock) { wakeLock.release().catch(() => {}); wakeLock = null; }
  if (fullscreenElement()) (document.exitFullscreen || document.webkitExitFullscreen).call(document);
}

window.addEventListener('popstate', () => {
  if (!grid.hidden) { // Back closes the slide overview first
    closeGrid();
    history.pushState({ showing: true }, '');
  } else if (!show.hidden) showHome();
});

/* ---------- Moving between slides ---------- */

function go(index) {
  if (!viewer || !total) return;
  blank.hidden = true;
  const next = Math.max(0, Math.min(total - 1, index));
  if (next === slide) return wakeBar(); // first or last slide: show where we are
  slide = next;
  updateBar();
  hideBar(); // keep the bottom of the new slide clear
  viewer.getController().goToSlide(next).catch(console.error);
}

function updateBar() {
  $('count').textContent = total ? `${slide + 1} / ${total}` : '';
  for (const b of bar.querySelectorAll('button')) {
    const what = b.dataset.do;
    b.disabled = (what === 'prev' && slide === 0) || (what === 'next' && slide >= total - 1) || (what === 'grid' && !total);
  }
}

const actions = {
  prev: () => go(slide - 1),
  next: () => go(slide + 1),
  grid: openGrid,
  full: () => (fullscreenElement() ? (document.exitFullscreen || document.webkitExitFullscreen).call(document) : goFullscreen()),
  close,
};

bar.addEventListener('click', (e) => {
  const button = e.target.closest('button');
  if (!button) return;
  actions[button.dataset.do]();
  wakeBar(); // stays up while its buttons are in use
});

/* ---------- Touch, mouse and pen ---------- */

const INTERACTIVE = 'a[href], button, video, audio, iframe, [role="link"], [role="button"]';
let press = null;
let swiped = false;

stage.addEventListener('pointerdown', (e) => {
  swiped = false;
  // A second finger or a resting palm is not a swipe.
  press = press || !e.isPrimary ? null : { id: e.pointerId, x: e.clientX, y: e.clientY };
});
stage.addEventListener('pointerup', (e) => {
  if (!press || press.id !== e.pointerId) return;
  const dx = e.clientX - press.x, dy = e.clientY - press.y;
  press = null;
  if (Math.abs(dx) > innerWidth * 0.04 && Math.abs(dx) > Math.abs(dy) * 1.5) {
    swiped = true;
    go(slide + (dx < 0 ? 1 : -1));
  }
});
stage.addEventListener('pointercancel', () => { press = null; });

// Capture phase, so a mouse drag that ends on a link does not also follow it.
stage.addEventListener('click', (e) => {
  if (swiped) { swiped = false; e.preventDefault(); e.stopPropagation(); }
}, true);
stage.addEventListener('click', (e) => {
  if (e.defaultPrevented || e.target.closest(INTERACTIVE)) return;
  // Left side goes back, right side goes forward, the middle and the bottom edge show the controls.
  const x = e.clientX / innerWidth;
  const middle = x > 0.3 && x < 0.7;
  if (middle || e.clientY > innerHeight * 0.88) {
    // A second tap puts them away again. Not with a mouse, whose movement has just shown them.
    if (e.pointerType === 'touch' && !show.classList.contains('idle')) hideBar();
    else wakeBar();
    return;
  }
  go(slide + (x < 0.5 ? -1 : 1));
});
blank.addEventListener('click', () => { blank.hidden = true; });

let idleTimer;
function hideBar() {
  clearTimeout(idleTimer);
  show.classList.add('idle');
}
function wakeBar() {
  show.classList.remove('idle');
  clearTimeout(idleTimer);
  idleTimer = setTimeout(hideBar, 5000);
}
show.addEventListener('pointermove', (e) => { if (e.pointerType === 'mouse') wakeBar(); });
bar.addEventListener('focusin', wakeBar);

/* ---------- Keyboard and presentation clickers ---------- */

window.addEventListener('keydown', (e) => {
  if (!viewer || e.ctrlKey || e.metaKey || e.altKey) return;
  const onControl = e.target.closest && e.target.closest(INTERACTIVE);
  if ((e.key === ' ' || e.key === 'Enter') && onControl) return;

  if (!grid.hidden) {
    if (e.key === 'Escape') { closeGrid(); e.preventDefault(); }
    return;
  }
  switch (e.key) {
    case 'ArrowRight': case 'ArrowDown': case 'PageDown': case ' ': case 'Enter': case 'n': go(slide + 1); break;
    case 'ArrowLeft': case 'ArrowUp': case 'PageUp': case 'Backspace': case 'p': go(slide - 1); break;
    case 'Home': go(0); break;
    case 'End': go(total - 1); break;
    case 'b': case '.': blank.hidden = !blank.hidden; break;
    case 'g': openGrid(); break;
    case 'f': case 'F5': actions.full(); break;
    case 'Escape': close(); break; // in full screen the browser takes the first Esc itself
    default: return;
  }
  e.preventDefault();
});

/* ---------- All slides ---------- */

function openGrid() {
  if (!total || !grid.hidden) return;
  const controller = viewer.getController();
  const size = controller.getDocument().size || {};
  const ratio = size.width && size.height ? size.height / size.width : 9 / 16;

  thumbObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      thumbObserver.unobserve(entry.target);
      const thumb = entry.target;
      controller.renderThumbnail(Number(thumb.dataset.index), thumb.firstChild, { width: thumb.clientWidth })
        .then((cleanup) => (thumb.isConnected ? thumbCleanups.push(cleanup) : cleanup()))
        .catch(console.error);
    }
  }, { root: grid, rootMargin: '50%' });

  for (let i = 0; i < total; i++) {
    const button = document.createElement('button');
    button.type = 'button';
    button.setAttribute('aria-label', `Slide ${i + 1}`);
    if (i === slide) button.setAttribute('aria-current', 'true');
    button.innerHTML = `<span class="thumb" data-index="${i}"><div></div></span><span class="num">${i + 1}</span>`;
    button.firstChild.style.paddingTop = ratio * 100 + '%';
    button.addEventListener('click', () => { closeGrid(); go(i); });
    grid.append(button);
  }
  grid.hidden = false;
  const current = grid.querySelector('[aria-current]');
  current.scrollIntoView({ block: 'center' });
  current.focus({ preventScroll: true });
  for (const thumb of grid.querySelectorAll('.thumb')) thumbObserver.observe(thumb);
}

function closeGrid() {
  if (grid.hidden) return;
  thumbObserver.disconnect();
  thumbCleanups.forEach((cleanup) => cleanup());
  thumbCleanups = [];
  grid.replaceChildren();
  grid.hidden = true;
  wakeBar();
}

/* ---------- Full screen and keeping the board awake ---------- */

const fullscreenElement = () => document.fullscreenElement || document.webkitFullscreenElement;

function goFullscreen() {
  const root = document.documentElement;
  const request = root.requestFullscreen || root.webkitRequestFullscreen;
  if (!request || fullscreenElement()) return;
  // Browsers only allow this right after a tap. If refused, the button in the bar still works.
  try { Promise.resolve(request.call(root)).catch(() => {}); } catch (e) { /* same */ }
}

let wakeLock = null;
async function keepAwake() {
  if (!navigator.wakeLock || show.hidden || document.hidden) return;
  try {
    const lock = await navigator.wakeLock.request('screen');
    if (show.hidden) lock.release(); else wakeLock = lock;
  } catch (e) { /* the board's own sleep setting applies */ }
}
document.addEventListener('visibilitychange', keepAwake);

/* ---------- Home screen ---------- */

$('open').addEventListener('click', () => fileInput.click());
$('message-ok').addEventListener('click', () => { message.hidden = true; });
fileInput.addEventListener('change', () => {
  const file = fileInput.files[0];
  fileInput.value = ''; // so the same file can be chosen again
  if (file) openFile(file);
});

document.addEventListener('dragover', (e) => { e.preventDefault(); document.body.classList.add('dragging'); });
document.addEventListener('dragleave', (e) => { if (!e.relatedTarget) document.body.classList.remove('dragging'); });
document.addEventListener('drop', (e) => {
  e.preventDefault();
  document.body.classList.remove('dragging');
  const file = e.dataTransfer.files[0];
  if (file) openFile(file);
});

const openHosted = (name) => open(new URL('decks/' + encodeURIComponent(name), document.baseURI).href, name);

// GitHub Pages cannot list a folder, but GitHub's public API can.
async function listDecks() {
  const repo = document.querySelector('meta[name="github-repo"]').content;
  if (!repo) return;
  let names = null;
  try {
    const r = await fetch(`https://api.github.com/repos/${repo}/contents/decks`);
    if (r.ok) names = (await r.json()).filter((f) => f.type === 'file' && PRESENTATION.test(f.name)).map((f) => f.name);
  } catch (e) { /* offline or blocked: fall back to the remembered list */ }
  try {
    const key = 'decks:' + location.pathname;
    if (names) localStorage.setItem(key, JSON.stringify(names));
    else names = JSON.parse(localStorage.getItem(key) || '[]');
  } catch (e) { names = names || []; }

  const list = $('deck-list');
  for (const name of names) {
    const item = document.createElement('li');
    const button = document.createElement('button');
    button.type = 'button';
    button.textContent = name.replace(PRESENTATION, '');
    button.addEventListener('click', () => openHosted(name));
    item.append(button);
    list.append(item);
  }
  $('decks').hidden = !names.length;
}

// A reload keeps history.state, so clear it before anything relies on it.
history.replaceState(null, '');
window.presenterReady = true;
listDecks();

// ?deck=lesson.pptx opens decks/lesson.pptx straight away.
const linked = new URLSearchParams(location.search).get('deck');
if (linked) openHosted(linked);
else window.addEventListener('load', () => {
  // Warms the cache, and records it if the network keeps the parser from loading.
  fetch(wasmUrl).then((r) => { if (!r.ok) log(`PowerPoint parser download failed: HTTP ${r.status}`, 'bad'); })
    .catch((error) => log('PowerPoint parser download failed: ' + describe(error), 'bad'));
});
