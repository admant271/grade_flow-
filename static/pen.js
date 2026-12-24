// The editable model is in PDF coordinates, including variable stroke diameter.
// Canvas device pixels, scroll offsets, zoom and page rotation are display-only.
const colors = {red:'#e01a2b', blue:'#1a54db'};
const round = n => Math.round(n * 1000) / 1000;

function line(ctx, color, a, b) {
  ctx.beginPath();
  if (a[0] === b[0] && a[1] === b[1]) {
    ctx.fillStyle = colors[color];
    ctx.arc(a[0], a[1], a[2]/2, 0, Math.PI * 2);
    ctx.fill();
  } else {
    ctx.lineCap = 'round';
    ctx.strokeStyle = colors[color];
    ctx.lineWidth = (a[2]+b[2])/2;
    ctx.moveTo(a[0], a[1]);
    ctx.lineTo(b[0], b[1]);
    ctx.stroke();
  }
}

function context(sheet) {
  const canvas = sheet.layer;
  const ctx = canvas.getContext('2d');
  ctx.setTransform(canvas.width/sheet.view.width, 0, 0, canvas.height/sheet.view.height, 0, 0);
  ctx.transform(...sheet.view.transform);
  return ctx;
}

export function repaint(sheet) {
  if (!sheet.layer) return;
  const ctx = context(sheet);
  ctx.save();
  ctx.resetTransform();
  ctx.clearRect(0, 0, ctx.canvas.width, ctx.canvas.height);
  ctx.restore();
  for (const {color, points} of sheet.strokes) {
    for (let i = 0; i < points.length; i++) {
      line(ctx, color, points[i-1] || points[i], points[i]);
    }
  }
}

function hit(stroke, x, y, radius) {
  let a = stroke.points[0];
  for (const b of stroke.points) {
    const dx = b[0]-a[0], dy = b[1]-a[1];
    const t = Math.max(0,Math.min(1,((x-a[0])*dx + (y-a[1])*dy)/(dx*dx+dy*dy || 1)));
    if ((x-a[0]-dx*t)**2 + (y-a[1]-dy*t)**2 <= (radius+b[2]/2)**2) return true;
    a = b;
  }
  return false;
}

export function createPen(viewer, onChange) {
  const undo = [], redo = [];
  const tools = [...document.querySelectorAll('[data-tool]')];
  const width = document.querySelector('#width');
  const pressure = document.querySelector('#pressure');
  const undoButton = document.querySelector('#undo');
  const redoButton = document.querySelector('#redo');
  let tool = 'red', active = null, space = false;
  // A native cursor has no DOM hit target and needs no pointermove handler.
  function updateCursor() {
    if (tool === 'erase') return;
    const center = 10 + Math.round(Number(width.value)/2);
    const star = 'M12 2 L15 9 L22 12 L15 15 L12 22 L9 15 L2 12 L9 9 Z';
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${center*2}" height="${center*2}" viewBox="0 0 24 24" fill="none" stroke-linejoin="round">
      <path d="${star}" stroke="white" stroke-width="4"/>
      <path d="${star}" stroke="${colors[tool]}" stroke-width="2"/>
    </svg>`;
    viewer.style.setProperty('--pen-cursor',
      `url("data:image/svg+xml,${encodeURIComponent(svg)}") ${center} ${center}, crosshair`);
  }
  try { width.value = localStorage.getItem('ink-width') || 3; } catch {}
  function setWidth() {
    document.querySelector('#thickness').value = width.value;
    updateCursor();
    try { localStorage.setItem('ink-width', width.value); } catch {}
  }
  width.oninput = setWidth;
  setWidth();

  function choose(name) {
    finish();
    setPan(false);
    tool = name;
    updateCursor();
    tools.forEach(btn => btn.setAttribute('aria-pressed', btn.dataset.tool === tool));
    viewer.classList.toggle('erase', tool === 'erase');
  }
  tools.forEach(btn => btn.onclick = () => choose(btn.dataset.tool));
  function updateHistory() {
    undoButton.disabled = !undo.length;
    redoButton.disabled = !redo.length;
  }
  function revert(from, to) {
    if (!from.length || active) return;
    const {sheet, strokes} = from.pop();
    to.push({sheet, strokes:sheet.strokes});
    sheet.strokes = strokes;
    repaint(sheet);
    onChange(sheet);
    updateHistory();
  }
  undoButton.onclick = () => revert(undo, redo);
  redoButton.onclick = () => revert(redo, undo);

  function sample(e, ending=false) {
    const {sheet, action, bounds, ctx, stroke} = active;
    if (action === 'pan') {
      viewer.scrollLeft = active.left + active.x - e.clientX;
      viewer.scrollTop = active.top + active.y - e.clientY;
      return;
    }
    const [x,y] = sheet.view.convertToPdfPoint(
      (e.clientX-bounds.left)*sheet.view.width/bounds.width,
      (e.clientY-bounds.top)*sheet.view.height/bounds.height
    );
    const unit = sheet.view.width / bounds.width / sheet.view.userUnit;
    if (action === 'erase') {
      const kept = sheet.strokes.filter(s => !hit(s, x, y, 10*unit));
      if (kept.length !== sheet.strokes.length) {
        sheet.strokes = kept;
        repaint(sheet);
      }
      return;
    }
    const stylus = e.pointerType === 'pen';
    const force = stylus && e.pressure > 0 ? e.pressure : .5;
    if (stylus && !ending) {
      pressure.classList.add('pen');
      if (pressure.lastChild) pressure.lastChild.nodeValue = '笔压 ' + Math.round(force*100) + '%';
    }
    // Reference the physical page, not the current zoom.
    const diameter = width.value * sheet.view.width / (850 * sheet.view.userUnit)
                   * (stylus ? .22 + 1.74*force : 1);
    const last = stroke.points.at(-1);
    if (last && Math.hypot(x-last[0],y-last[1]) < .25*unit) return;
    // Damp fine hand tremor without rounding off sharp corners or the pen-up point.
    const weight = !last || ending ? 1 : Math.min(1, .6 + .08*Math.hypot(x-last[0],y-last[1])/unit);
    const widthAtPoint = ending && last ? last[2] : last ? .55*diameter+.45*last[2] : diameter;
    const point = [round(last ? last[0]+weight*(x-last[0]) : x),
                   round(last ? last[1]+weight*(y-last[1]) : y),
                   Math.max(.001,round(widthAtPoint))];
    stroke.points.push(point);
    line(ctx, stroke.color, last || point, point);
  }

  function finish(e) {
    if (!active || (e && e.pointerId !== active.id)) return;
    const {sheet, before, action, stroke} = active;
    if (action === 'draw' && stroke.points.length) sheet.strokes = [...before, stroke];
    active = null;
    viewer.classList.remove('dragging');
    if (before !== sheet.strokes) {
      undo.push({sheet, strokes:before});
      if (undo.length > 100) undo.shift();
      redo.length = 0;
      updateHistory();
      onChange(sheet);
    }
  }
  function attach(sheet) {
    const layer = sheet.layer;
    function begin(e) {
      const stylus = e.pointerType === 'pen';
      if (e.pointerType === 'touch' && (!e.isPrimary || active)) return;
      if (!stylus && ![0,1].includes(e.button)) return;
      if (stylus && ![0,5].includes(e.button) && !(e.buttons & 1) && !e.pressure) return;
      // Pen contact takes priority over palm touches. A fresh down also
      // recovers from a lost pointerup without throwing away the last stroke.
      finish();
      e.preventDefault();
      viewer.focus({preventScroll:true});
      const action = space || (!stylus && e.button === 1) || e.pointerType === 'touch' ? 'pan'
                   : tool === 'erase' || e.button === 5 ? 'erase' : 'draw';
      if (action === 'pan') viewer.classList.add('dragging');
      try {
        layer.setPointerCapture(e.pointerId);
      } catch {
        // Some drivers release the pointer before capture. Still draw locally.
      }
      active = {
        id:e.pointerId, action, sheet, before:sheet.strokes,
        bounds:layer.getBoundingClientRect(), ctx:context(sheet),
        x:e.clientX, y:e.clientY, left:viewer.scrollLeft, top:viewer.scrollTop,
        stroke:{color:tool, points:[]}
      };
      sample(e);
    }
    layer.onpointerdown = begin;
    layer.onpointermove = e => {
      // Pen drivers can report tip contact as a buttons change on pointermove.
      if (active?.id !== e.pointerId && e.pointerType === 'pen' && (e.buttons & 1) && e.pressure > 0) {
        begin(e);
        return;
      }
      if (active?.id !== e.pointerId) return;
      if (e.buttons === 0 && e.pressure === 0) return finish(e);
      const events = e.getCoalescedEvents?.();
      for (const event of events?.length ? events : [e]) sample(event);
    };
    layer.onpointerup = e => {
      if (active?.id !== e.pointerId) return;
      if (active.action === 'draw') sample(e, true);
      finish(e);
    };
    layer.onlostpointercapture = finish;
    layer.oncontextmenu = e => e.preventDefault();
  }
  function setPan(value) {
    space = value;
    viewer.classList.toggle('pan', space);
  }
  window.addEventListener('pointerup', finish);
  window.addEventListener('pointercancel', finish);
  window.addEventListener('blur', () => { setPan(false); finish(); });
  return {attach, choose, setPan, finish, undo:undoButton.onclick, redo:redoButton.onclick,
          get active() { return active?.sheet; }};
}
