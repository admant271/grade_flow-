import {createPen, repaint} from './pen.js';

const el = id => document.getElementById(id);
const viewer = el('viewer'), pages = el('pages'), form = el('grade-form');
const endpoint = document.body.dataset.endpoint;
const docKey = document.body.dataset.document;
const url = endpoint + '?document=' + encodeURIComponent(docKey);
const sheets = [], dirty = new Set();
let revision, timer, deadline, saving, zoom = 1, current = 0, leaving = false;
let submitting = false;
const pen = createPen(viewer, changed);

function state(message, status='') {
  el('save-state').textContent = message;
  el('save-state').dataset.status = status;
}
function warn(message) {
  el('notice').hidden = !message;
  el('notice').textContent = message;
}
function changed(sheet) {
  dirty.add(sheet);
  state('有未保存笔迹');
  clearTimeout(timer);
  timer = setTimeout(flush, 420);
  deadline ??= setTimeout(flush, 1800);
}
async function request(target, options) {
  let response;
  try {
    response = await fetch(target, {cache:'no-store', ...options});
  } catch {
    throw new Error('无法连接本机批改服务。请保留本页，启动服务后再点“保存笔迹”。');
  }
  const result = await response.json().catch(() => null);
  if (!response.ok || !result) {
    throw new Error(result?.error || '批注请求出错（HTTP ' + response.status + '）。请保留本页，稍后重试。');
  }
  return result;
}

// Each batch has a single revision. Edits during a request enter the next batch.
async function saveChanges() {
  while (dirty.size) {
    const batch = [...dirty];
    dirty.clear();
    state('保存中…');
    try {
      const pages = Object.fromEntries(batch.map(sheet => [sheet.number,sheet.strokes]));
      const result = await request(endpoint, {
        method:'PUT', headers:{'Content-Type':'application/json'},
        body:JSON.stringify({document:docKey,revision,pages})
      });
      revision = result.revision;
    } catch (error) {
      batch.forEach(sheet => dirty.add(sheet));
      state('保存失败', 'error');
      warn(error.message);
      return false;
    }
  }
  warn('');
  state('✓ 笔迹已保存','ok');
  return true;
}
function flush() {
  clearTimeout(timer);
  clearTimeout(deadline);
  deadline = undefined;
  if (!saving && dirty.size) saving = saveChanges().finally(() => { saving = null; });
  return saving || Promise.resolve(true);
}
el('save-ink').onclick = async () => {
  pen.finish();
  if (await flush()) state(revision ? '✓ 笔迹已保存' : '暂无笔迹', 'ok');
};
document.addEventListener('visibilitychange', () => {
  if (document.hidden) { pen.finish(); flush(); }
});
function gradeChanged() {
  return form.elements.comment.value !== form.elements.comment.defaultValue ||
    [...form.elements.grade].some(input => input.checked !== input.defaultChecked);
}
window.addEventListener('beforeunload', e => {
  if (!leaving && (pen.active || dirty.size || saving || gradeChanged())) {
    e.preventDefault();
    e.returnValue = true;
  }
});
window.addEventListener('pageshow', e => {
  leaving = false;
  if (e.persisted && !dirty.size && !gradeChanged()) location.reload();
});
form.addEventListener('submit', async e => {
  if (submitting || leaving) {
    e.preventDefault();
    return;
  }
  pen.finish();
  // Preserve the original native submission when there is nothing to flush.
  // Re-entering requestSubmit during the same submit event is ignored by Chrome.
  if (!dirty.size && !saving) {
    leaving = true;
    return;
  }
  e.preventDefault();
  submitting = true;
  const main = document.querySelector('main');
  main.inert = true;
  try {
    if (!await flush()) return;
  } finally {
    main.inert = false;
    submitting = false;
  }
  form.requestSubmit(e.submitter || undefined);
});
document.addEventListener('click', async e => {
  const link = e.target.closest('a');
  if (!link || (!dirty.size && !saving)) return;
  e.preventDefault();
  if (await flush()) {
    if (link.target === '_blank') window.open(link.href,'_blank','noopener');
    else location.href = link.href;
  }
});

function release(sheet) {
  if (pen.active === sheet) return;
  sheet.task?.cancel();
  sheet.task = null;
  sheet.layer = null;
  sheet.node.classList.remove('ready');
  for (const canvas of sheet.node.children) canvas.width = canvas.height = 0;
  sheet.node.replaceChildren();
  sheet.pdf.cleanup();
}

async function render(sheet) {
  if (sheet.task || sheet.layer) return;
  const canvas = document.createElement('canvas');
  const density = Math.min(2.5, window.devicePixelRatio || 1);
  const scale = Math.min(density*pages.clientWidth/sheet.view.width,
    Math.sqrt(10000000/(sheet.view.width*sheet.view.height)),
    8192/Math.max(sheet.view.width,sheet.view.height));
  const viewport = sheet.pdf.getViewport({scale});
  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  sheet.node.append(canvas);
  const task = sheet.pdf.render({canvas, viewport});
  sheet.task = task;
  try {
    await task.promise;
    if (sheet.task !== task) return;
    const layer = canvas.cloneNode();
    layer.className = 'layer';
    sheet.layer = layer;
    sheet.node.append(layer);
    repaint(sheet);
    pen.attach(sheet);
    sheet.node.classList.add('ready');
  } catch (error) {
    if (error.name !== 'RenderingCancelledException') {
      warn('第 ' + sheet.number + ' 页打开失败，请查看原稿并检查 PDF 是否完整。');
    }
  } finally {
    if (sheet.task === task) sheet.task = null;
  }
}

const observer = new IntersectionObserver(entries => {
  for (const entry of entries) {
    const sheet = sheets[Number(entry.target.dataset.index)];
    if (entry.isIntersecting) render(sheet);
    else release(sheet);
  }
}, {root:viewer, rootMargin:'65% 0px'});
function updatePage() {
  if (!sheets.length) return;
  const y = viewer.getBoundingClientRect().top + viewer.clientHeight*.35;
  current = Math.max(0,sheets.findLastIndex(sheet => sheet.node.getBoundingClientRect().top <= y));
  el('counter').textContent = (current+1)+' / '+sheets.length;
  el('prev').disabled = current === 0;
  el('next').disabled = current === sheets.length-1;
}
function layout(value) {
  if (!sheets.length || pen.active) return;
  const oldWidth = pages.clientWidth;
  const anchor = sheets[current].node;
  const offset = (viewer.getBoundingClientRect().top-anchor.getBoundingClientRect().top)/anchor.offsetHeight || 0;
  zoom = Math.max(.5,Math.min(3,value));
  const width = Math.max(180,Math.round((viewer.clientWidth-32)*zoom));
  el('fit').textContent = zoom===1 ? '适宽' : Math.round(zoom*100)+'%';
  if (width === oldWidth && pages.style.width) return;
  pages.style.width = width+'px';
  for (const sheet of sheets) {
    observer.unobserve(sheet.node);
    release(sheet);
    observer.observe(sheet.node);
  }
  viewer.scrollTop += anchor.getBoundingClientRect().top-viewer.getBoundingClientRect().top+offset*anchor.offsetHeight;
  viewer.scrollLeft = (width-viewer.clientWidth)/2;
  updatePage();
}
viewer.onscroll = updatePage;
el('out').onclick = () => layout(zoom-.25);
el('in').onclick = () => layout(zoom+.25);
el('fit').onclick = () => layout(1);
el('next').onclick = () => sheets[current+1]?.node.scrollIntoView({block:'start'});
el('prev').onclick = () => sheets[current-1]?.node.scrollIntoView({block:'start'});
let resizeTimer;
new ResizeObserver(() => {
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => layout(zoom),100);
}).observe(viewer);

document.addEventListener('keydown', e => {
  if (submitting || leaving || e.isComposing || e.altKey) return;
  const key = e.key.toLowerCase();
  const typing = e.target.closest('textarea, [contenteditable]');
  if (e.ctrlKey || e.metaKey) {
    if (key === 'enter') {
      e.preventDefault();
      if (!e.repeat) form.requestSubmit(el('save-next'));
    } else if (key === 's') {
      e.preventDefault(); el('save-ink').click();
    } else if (!typing && (key === 'z' || key === 'y')) {
      e.preventDefault();
      if (key === 'y' || e.shiftKey) pen.redo(); else pen.undo();
    }
    return;
  }
  if (typing || e.shiftKey) return;
  if (key === ' ') { e.preventDefault(); pen.setPan(true); }
  if (e.repeat) return;
  if (/^[1-4]$/.test(key)) el('grade-'+key).click();
  if (['r','b','e'].includes(key)) pen.choose({r:'red',b:'blue',e:'erase'}[key]);
});
document.addEventListener('keyup', e => { if (e.key === ' ') pen.setPan(false); });

async function openDocument() {
  const [pdfjs, model] = await Promise.all([import('./pdfjs/pdf.min.mjs'),request(url)]);
  const assets = new URL('./pdfjs/', import.meta.url).href;
  pdfjs.GlobalWorkerOptions.workerSrc = assets+'pdf.worker.min.mjs';
  const pdf = await pdfjs.getDocument({
    url:url+'&pdf=1', cMapUrl:assets+'cmaps/', cMapPacked:true,
    standardFontDataUrl:assets+'standard_fonts/', wasmUrl:assets+'wasm/',
    iccUrl:assets+'iccs/', isEvalSupported:false
  }).promise;
  revision = model.revision;
  for (let number = 1; number <= pdf.numPages; number++) {
    const page = await pdf.getPage(number);
    const view = page.getViewport({scale:1});
    const node = document.createElement('div');
    node.dataset.index = number-1;
    node.className = 'sheet';
    node.style.aspectRatio = view.width + ' / ' + view.height;
    sheets.push({pdf:page, number, view, node, strokes:model.pages[number] || []});
    pages.append(node);
    if (number === 1) {
      layout(1);
      viewer.scrollTop = 0;
      el('save-ink').disabled = false;
      state(revision ? '✓ 已载入笔迹' : '笔迹自动保存','ok');
    } else observer.observe(node);
  }
  updatePage();
}
openDocument().catch(error => {
  console.error(error);
  state('打开失败','error');
  warn('无法载入批注或 PDF，请刷新以核对当前作业。可从侧栏打开原稿。');
});
