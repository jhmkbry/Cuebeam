let items = [], selected = 0, filter = 'all', stage = null, stageReady = false, stagePptxKey = null, loopMode = 'off';
let queueView = 'list';
try { const saved = localStorage.getItem('cuebeam-queue-view'); if (saved === 'grid' || saved === 'list') queueView = saved; } catch {}
let dragIndex = null;
let pdfDoc = null, pdfPage = 1, pdfToken = 0;
let controllerPptx = null, controllerPptxKey = null, pptxToken = 0, sourceSeq = 0, itemSeq = 0;
const $ = s => document.querySelector(s);
const list = $('#mediaList'), preview = $('#previewContent'), previewFrame = $('#previewFrame');

function kind(file) { return file.type.startsWith('video') ? 'video' : file.type === 'application/pdf' || /powerpoint|presentation/.test(file.type) || /\.(pdf|pptx?)$/i.test(file.name) ? 'document' : 'image'; }

function injectPptxThumbCss(sourceId, css) {
  if (!css || document.querySelector(`style[data-pptx-thumb-style="${sourceId}"]`)) return;
  const scope = `[data-pptx-thumb="${sourceId}"]`;
  const scoped = css.split('\n').filter(Boolean).map(rule => (rule.startsWith(' ') ? scope + rule : `${scope} ${rule}`)).join('\n');
  const style = document.createElement('style');
  style.dataset.pptxThumbStyle = sourceId;
  style.textContent = scoped;
  document.head.appendChild(style);
}

function fitPptxThumbs() {
  document.querySelectorAll('.pptx-thumb-host').forEach(host => {
    const tw = parseFloat(host.dataset.tw) || 1280;
    const th = parseFloat(host.dataset.th) || 720;
    const w = host.clientWidth;
    const h = host.clientHeight;
    if (!w || !h) return;
    const scale = Math.min(w / tw, h / th);
    host.style.setProperty('--tw', `${tw}px`);
    host.style.setProperty('--th', `${th}px`);
    host.style.setProperty('--ts', String(scale));
  });
}

function refreshThumbSlots(item) {
  const html = renderThumbContent(item);
  document.querySelectorAll(`[data-thumb-uid="${item.uid}"]`).forEach(el => {
    el.innerHTML = html;
  });
  if (item.thumbHtml) fitPptxThumbs();
  updateSidePreviews();
}

function renderThumbContent(item) {
  if (!item) return '';
  if (item.thumbUrl) return `<img src="${item.thumbUrl}" alt="">`;
  if (item.thumbHtml) {
    return `<div class="pptxjs pptx-thumb-host" data-pptx-thumb="${item.sourceId}" data-tw="${item.thumbW || 1280}" data-th="${item.thumbH || 720}"><div class="pptx-thumb-inner">${item.thumbHtml}</div></div>`;
  }
  if (item.type === 'image') return `<img src="${item.url}" alt="">`;
  if (item.type === 'video') return `<span class="thumb-badge">▶</span>`;
  if (item.format === 'pdf') return `<span class="thumb-badge">PDF</span>`;
  if (item.format === 'pptx' || item.format === 'ppt') return `<span class="thumb-badge">${item.format.toUpperCase()}</span>`;
  return `<span class="thumb-badge">${(item.format || 'FILE').toUpperCase().slice(0, 4)}</span>`;
}

function generateVideoThumb(item) {
  const video = document.createElement('video');
  video.muted = true;
  video.playsInline = true;
  video.preload = 'auto';
  video.src = item.url;
  let done = false;
  const cleanup = () => {
    video.onloadeddata = null;
    video.onseeked = null;
    video.onerror = null;
    video.src = '';
  };
  const capture = () => {
    if (done) return;
    done = true;
    try {
      const vw = video.videoWidth || 320;
      const vh = video.videoHeight || 180;
      const targetW = 320;
      const targetH = Math.max(1, Math.round(targetW * (vh / vw)));
      const canvas = document.createElement('canvas');
      canvas.width = targetW;
      canvas.height = targetH;
      canvas.getContext('2d').drawImage(video, 0, 0, targetW, targetH);
      item.thumbUrl = canvas.toDataURL('image/jpeg', 0.78);
      refreshThumbSlots(item);
    } catch {}
    cleanup();
  };
  video.onloadeddata = () => {
    const seekTo = Number.isFinite(video.duration) && video.duration > 0 ? Math.min(0.5, video.duration * 0.25) : 0;
    if (seekTo > 0) {
      video.onseeked = capture;
      try { video.currentTime = seekTo; } catch { capture(); }
    } else {
      capture();
    }
  };
  video.onerror = cleanup;
}

async function generatePdfThumbs(doc, pdfItems) {
  for (const item of pdfItems) {
    try {
      const page = await doc.getPage(item.page);
      const base = page.getViewport({ scale: 1 });
      const scale = Math.max(0.1, 320 / base.width);
      const viewport = page.getViewport({ scale });
      const canvas = document.createElement('canvas');
      canvas.width = Math.round(viewport.width);
      canvas.height = Math.round(viewport.height);
      await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
      item.thumbUrl = canvas.toDataURL('image/jpeg', 0.8);
      refreshThumbSlots(item);
    } catch {}
  }
}

async function generatePptxThumbs(file, sourceId, pptxItems) {
  try {
    const mod = window.PPTXjs;
    if (!mod || !mod.renderToHtml) return;
    const res = await mod.renderToHtml(file, { idPrefix: `thumb-${sourceId}`, incremental: false });
    if (!res || !res.slides?.length) return;
    injectPptxThumbCss(sourceId, res.css);
    pptxItems.forEach((item, idx) => {
      const slide = res.slides[idx] || res.slides[item.page - 1];
      if (!slide) return;
      item.thumbHtml = slide.html;
      item.thumbW = res.width || 1280;
      item.thumbH = res.height || 720;
      refreshThumbSlots(item);
    });
  } catch (err) {
    console.warn('PPTX thumbnail generation failed:', err);
  }
}

async function addFiles(files) {
  let pdfjs;
  try {
    pdfjs = await import('./node_modules/pdfjs-dist/legacy/build/pdf.mjs');
    pdfjs.GlobalWorkerOptions.workerSrc = new URL('./node_modules/pdfjs-dist/legacy/build/pdf.worker.mjs', document.baseURI).href;
  } catch {}
  const JSZip = window.JSZip;
  const pdfJobs = [];
  const pptxJobs = [];
  for (const file of [...files]) {
    const format = (file.name.split('.').pop() || '').toLowerCase();
    const url = URL.createObjectURL(file);
    const sourceId = `src-${++sourceSeq}`;
    if (format === 'pdf' && pdfjs) {
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const doc = await pdfjs.getDocument({ data: bytes }).promise;
        const pdfItems = [];
        for (let page = 1; page <= doc.numPages; page++) {
          const entry = { uid: `item-${++itemSeq}`, name: `${file.name} — page ${page}`, type: 'document', format, url, file, page, numPages: doc.numPages, sourceId };
          items.push(entry);
          pdfItems.push(entry);
        }
        pdfJobs.push({ doc, pdfItems });
      } catch (err) {
        console.warn('PDF load failed:', err);
        items.push({ uid: `item-${++itemSeq}`, name: file.name, type: 'document', format, url, file, sourceId });
      }
    } else if (format === 'pptx' && JSZip) {
      const zip = await JSZip.loadAsync(file);
      const slides = Object.keys(zip.files).filter(name => /^ppt\/slides\/slide\d+\.xml$/i.test(name)).length || 1;
      const pptxItems = [];
      for (let page = 1; page <= slides; page++) {
        const entry = { uid: `item-${++itemSeq}`, name: `${file.name} — slide ${page}`, type: 'document', format, url, file, page, numPages: slides, sourceId };
        items.push(entry);
        pptxItems.push(entry);
      }
      pptxJobs.push({ file, sourceId, pptxItems });
    } else {
      const fileType = kind(file);
      const entry = { uid: `item-${++itemSeq}`, name: file.name, type: fileType, format, url, file, sourceId, thumbUrl: fileType === 'image' ? url : null };
      items.push(entry);
      if (fileType === 'video') generateVideoThumb(entry);
    }
  }
  draw();
  pdfJobs.forEach(job => generatePdfThumbs(job.doc, job.pdfItems));
  pptxJobs.forEach(job => generatePptxThumbs(job.file, job.sourceId, job.pptxItems));
}
function move(i, delta) { const to = i + delta; if (to < 0 || to >= items.length) return; const active = items[selected]; [items[i], items[to]] = [items[to], items[i]]; selected = items.indexOf(active); draw(); }
function thumb(item) { return item ? `<div class="preview-thumb ${item.type}" data-thumb-uid="${item.uid}">${renderThumbContent(item)}</div>` : '<div class="preview-thumb empty-thumb">—</div>'; }
function updateSidePreviews() {
  const prev = items[selected - 1], next = items[selected + 1];
  $('#previousPreview').innerHTML = `${thumb(prev)}<div class="side-meta"><span>PREVIOUS</span><strong>${prev ? prev.name : '—'}</strong></div>`;
  $('#nextPreview').innerHTML = `${thumb(next)}<div class="side-meta"><span>NEXT</span><strong>${next ? next.name : '—'}</strong></div>`;
  if (typeof updateMainVisualOverview === 'function') updateMainVisualOverview();
  fitPptxThumbs();
}

function destroyControllerPptx() {
  pptxToken++;
  if (controllerPptx) {
    try { controllerPptx.destroy(); } catch {}
    controllerPptx = null;
  }
  controllerPptxKey = null;
}

function relayoutControllerPptx() {
  if (controllerPptx) {
    try { controllerPptx.setOptions({}); } catch {}
  }
}

function clearDragIndicators() {
  list.querySelectorAll('.media-row').forEach(r => r.classList.remove('dragging', 'drop-before', 'drop-after'));
}

function reorder(from, target, placeAfter) {
  if (from === null || from < 0 || from >= items.length) return;
  let to = placeAfter ? target + 1 : target;
  if (from < to) to--;
  to = Math.max(0, Math.min(items.length - 1, to));
  if (from === to) return;
  const active = items[selected];
  const [moved] = items.splice(from, 1);
  items.splice(to, 0, moved);
  selected = active ? items.indexOf(active) : 0;
  draw();
}

function setQueueView(view) {
  queueView = view === 'grid' ? 'grid' : 'list';
  try { localStorage.setItem('cuebeam-queue-view', queueView); } catch {}
  document.querySelectorAll('.view-btn').forEach(b => b.classList.toggle('active', b.dataset.view === queueView));
  list.classList.toggle('view-grid', queueView === 'grid');
  draw();
}

function draw() {
  list.innerHTML = ''; $('#itemCount').textContent = items.length;
  list.classList.toggle('view-grid', queueView === 'grid');
  document.querySelectorAll('.view-btn').forEach(b => b.classList.toggle('active', b.dataset.view === queueView));
  items.forEach((item, i) => {
    if (filter !== 'all' && item.type !== filter) return;
    const row = document.createElement('div');
    row.className = 'media-row ' + (i === selected ? 'selected' : '');
    row.draggable = true;
    row.dataset.index = String(i);
    row.innerHTML = `<span class="drag-handle" title="Drag to reorder" aria-hidden="true">⋮⋮</span><div class="thumb ${item.type}" data-thumb-uid="${item.uid}">${renderThumbContent(item)}</div><div class="media-meta"><strong>${item.name}</strong><small>${item.type.toUpperCase()}</small></div><span class="row-type">${i + 1}</span><button class="move up">↑</button><button class="move down">↓</button>`;
    row.onclick = e => { if (!e.target.classList.contains('move')) { selected = i; draw(); } };
    row.querySelector('.up').onclick = e => { e.stopPropagation(); move(i, -1); };
    row.querySelector('.down').onclick = e => { e.stopPropagation(); move(i, 1); };
    row.addEventListener('dragstart', e => {
      if (e.target.closest('.move')) { e.preventDefault(); return; }
      dragIndex = i;
      row.classList.add('dragging');
      e.dataTransfer.effectAllowed = 'move';
      e.dataTransfer.setData('text/plain', String(i));
    });
    row.addEventListener('dragover', e => {
      if (dragIndex === null) return;
      e.preventDefault();
      e.dataTransfer.dropEffect = 'move';
      if (dragIndex === i) {
        clearDragIndicators();
        row.classList.add('dragging');
        return;
      }
      const rect = row.getBoundingClientRect();
      const after = queueView === 'grid'
        ? e.clientX > rect.left + rect.width / 2
        : e.clientY > rect.top + rect.height / 2;
      list.querySelectorAll('.drop-before, .drop-after').forEach(r => r.classList.remove('drop-before', 'drop-after'));
      row.classList.add(after ? 'drop-after' : 'drop-before');
    });
    row.addEventListener('dragleave', e => {
      if (!row.contains(e.relatedTarget)) row.classList.remove('drop-before', 'drop-after');
    });
    row.addEventListener('drop', e => {
      if (dragIndex === null) return;
      e.preventDefault();
      e.stopPropagation();
      const rect = row.getBoundingClientRect();
      const after = queueView === 'grid'
        ? e.clientX > rect.left + rect.width / 2
        : e.clientY > rect.top + rect.height / 2;
      const from = dragIndex;
      dragIndex = null;
      clearDragIndicators();
      reorder(from, i, after);
    });
    row.addEventListener('dragend', () => {
      dragIndex = null;
      clearDragIndicators();
    });
    list.appendChild(row);
  });
  fitPptxThumbs();
  render();
}

list.addEventListener('dragover', e => {
  if (dragIndex === null) return;
  if (e.target.closest('.media-row')) return;
  e.preventDefault();
  e.dataTransfer.dropEffect = 'move';
  const rows = list.querySelectorAll('.media-row');
  rows.forEach(r => r.classList.remove('drop-before', 'drop-after'));
  if (rows.length) rows[rows.length - 1].classList.add('drop-after');
});

list.addEventListener('drop', e => {
  if (dragIndex === null) return;
  if (e.target.closest('.media-row')) return;
  e.preventDefault();
  const rows = list.querySelectorAll('.media-row');
  const from = dragIndex;
  dragIndex = null;
  clearDragIndicators();
  if (rows.length) reorder(from, Number(rows[rows.length - 1].dataset.index), true);
});

async function renderPdf(item, token) {
  destroyControllerPptx();
  try {
    const pdfjs = await import('./node_modules/pdfjs-dist/legacy/build/pdf.mjs');
    pdfjs.GlobalWorkerOptions.workerSrc = new URL('./node_modules/pdfjs-dist/legacy/build/pdf.worker.mjs', document.baseURI).href;
    const src = item.file ? { data: new Uint8Array(await item.file.arrayBuffer()) } : { url: item.url };
    pdfDoc = await pdfjs.getDocument(src).promise;
    if (token !== pdfToken) return;
    pdfPage = Math.min(Math.max(item.page || pdfPage, 1), pdfDoc.numPages);
    preview.innerHTML = `<canvas class="pdf-canvas"></canvas><div class="document-controls"><button id="pdfPrev">←</button><span>Page <b>${pdfPage}</b> / ${pdfDoc.numPages}</span><button id="pdfNext">→</button></div>`;
    const page = await pdfDoc.getPage(pdfPage), canvas = preview.querySelector('canvas'), ctx = canvas.getContext('2d');
    const base = page.getViewport({ scale: 1 });
    const padX = document.fullscreenElement === previewFrame ? 0 : 40;
    const padY = document.fullscreenElement === previewFrame ? 0 : 70;
    const scale = Math.min((preview.clientWidth - padX) / base.width, (preview.clientHeight - padY) / base.height);
    const viewport = page.getViewport({ scale: Math.max(scale, .1) });
    canvas.width = viewport.width; canvas.height = viewport.height;
    await page.render({ canvasContext: ctx, viewport }).promise;
    $('#pdfPrev').onclick = () => { if (pdfPage > 1) { pdfPage--; item.page = pdfPage; renderPdf(item, token); } };
    $('#pdfNext').onclick = () => { if (pdfPage < pdfDoc.numPages) { pdfPage++; item.page = pdfPage; renderPdf(item, token); } };
    syncStage(item);
  } catch (error) { preview.innerHTML = '<div class="slide">Unable to render PDF</div>'; }
}

async function renderPptx(item) {
  const key = item.sourceId || item.url;
  const targetIndex = Math.max(0, (item.page || 1) - 1);

  if (controllerPptx && controllerPptxKey === key && preview.querySelector('#pptxViewer')) {
    controllerPptx.goTo(targetIndex);
    relayoutControllerPptx();
    if (items[selected] === item) syncStage(item);
    return;
  }

  destroyControllerPptx();
  const token = pptxToken;

  try {
    const mod = window.PPTXjs;
    if (!mod || !mod.PptxViewer) throw new Error('PPTXjs viewer is not loaded');
    preview.innerHTML = '<div id="pptxViewer" class="pptx-viewer"></div>';
    const viewer = new mod.PptxViewer('#pptxViewer', {
      mode: 'slideshow',
      scale: 'contain',
      slideshow: { nav: false, transition: 'none', background: '#090b0c' },
      keyboard: false,
      showProgress: false
    });
    controllerPptx = viewer;
    controllerPptxKey = key;
    await viewer.load(item.file || item.url);
    if (token !== pptxToken || controllerPptx !== viewer) return;
    viewer.goTo(targetIndex);
    relayoutControllerPptx();
    if (items[selected] === item) syncStage(item);
  } catch (error) {
    if (token !== pptxToken) return;
    destroyControllerPptx();
    if (items[selected] === item) preview.textContent = 'PowerPoint could not be rendered: ' + error.message;
  }
}

function render() {
  if (!items.length) {
    destroyControllerPptx();
    preview.innerHTML = '<div class="empty">Add media to begin</div>';
    updateSidePreviews();
    syncStage(null);
    return;
  }
  const item = items[selected]; pdfToken++; pdfPage = item.page || 1;
  if (item.type === 'document' && item.format === 'pdf') renderPdf(item, pdfToken);
  else if (item.type === 'document' && item.format === 'pptx') renderPptx(item);
  else {
    destroyControllerPptx();
    preview.innerHTML = item.type === 'video' ? `<video src="${item.url}" autoplay ${masterMuted || visualMuted ? 'muted' : ''} playsinline controls ${loopMode === 'single' ? 'loop' : ''}></video>` : item.type === 'image' ? `<img src="${item.url}" alt="${item.name}">` : `<div class="slide"><small>POWERPOINT</small>${item.name.toUpperCase()}</div>`;
    const nextVideo = preview.querySelector('video');
    if (nextVideo) {
      // Selecting the next/previous queue item is a user action. Explicitly
      // start the new video instead of relying only on the autoplay attribute,
      // which can remain paused after the preview element is replaced.
      nextVideo.play().catch(() => {});
    }
    applyAudioLevels();
    syncStage(item);
  }
  updateSidePreviews();
}
function step(delta) { if (items.length) { selected = (selected + delta + items.length) % items.length; draw(); } }

function openStage() {
  if (stage && !stage.closed) {
    stage.focus?.();
    syncStage(items[selected] || null);
    return;
  }
  stageReady = false;
  stagePptxKey = null;
  stage = window.open('stage.html', 'cuebeam-stage', 'width=1280,height=720');
  if (!stage) return;
  stage.focus?.();
}

function syncStage(item) {
  if (!stage || stage.closed || !stageReady) return;
  if (!item) {
    stagePptxKey = null;
    stage.postMessage({ type: 'stage-empty' }, '*');
    return;
  }
  if (item.format === 'pptx') {
    const key = item.sourceId || item.url;
    if (stagePptxKey === key) {
      stage.postMessage({ type: 'stage-pptx-goto', key, page: item.page || 1 }, '*');
    } else {
      stagePptxKey = key;
      stage.postMessage({ type: 'stage-pptx', key, file: item.file, url: item.url, page: item.page || 1 }, '*');
    }
  } else if (item.format === 'pdf') {
    stagePptxKey = null;
    const canvas = preview.querySelector('canvas');
    if (canvas) {
      stage.postMessage({ type: 'stage-pdf', dataUrl: canvas.toDataURL('image/png') }, '*');
    }
  } else if (item.type === 'video' || item.type === 'image') {
    stagePptxKey = null;
    const effVideoMuted = masterMuted || visualMuted;
    const effVideoVol = effVideoMuted ? 0 : Math.max(0, Math.min(1, masterVolume * visualVolume));
    const controllerVideo = item.type === 'video' ? getControllerVideo() : null;
    stage.postMessage({
      type: 'stage-media',
      mediaType: item.type,
      url: item.url,
      loop: loopMode === 'single',
      // A newly selected visual should start immediately on the stage. The
      // controller video is also explicitly started in render(), so the two
      // views do not leave the stage stuck on a paused first frame.
      autoplay: true,
      currentTime: controllerVideo && Number.isFinite(controllerVideo.currentTime) ? controllerVideo.currentTime : 0,
      muted: effVideoMuted,
      volume: effVideoVol,
      sinkId: selectedSinkId
    }, '*');
  } else {
    stagePptxKey = null;
    stage.postMessage({ type: 'stage-fallback', label: item.name.toUpperCase() }, '*');
  }
}

function getControllerVideo() {
  return preview.querySelector('video');
}

function sendStageVideoControl(action) {
  if (!stage || stage.closed || !stageReady) return;
  const video = getControllerVideo();
  stage.postMessage({
    type: 'stage-media-control',
    action,
    currentTime: video && Number.isFinite(video.currentTime) ? video.currentTime : undefined
  }, '*');
}

function updateVisualPlayButton() {
  const video = getControllerVideo();
  const playing = Boolean(video && !video.paused && !video.ended);
  $('#playBtn').textContent = playing ? 'Ⅱ' : '▶';
  if ($('#mainStageBtn')) $('#mainStageBtn').textContent = playing ? 'Ⅱ' : '▶';
  return playing;
}

function toggleVisualPlayback() {
  const video = getControllerVideo();
  if (!video) {
    openStage();
    return;
  }
  if (video.paused || video.ended) {
    video.play().then(() => {
      sendStageVideoControl('play');
      updateVisualPlayButton();
    }).catch(() => {});
  } else {
    video.pause();
    sendStageVideoControl('pause');
    updateVisualPlayButton();
  }
  openStage();
}

function togglePreviewFullscreen() {
  if (document.fullscreenElement === previewFrame) {
    document.exitFullscreen?.().catch(() => {});
  } else if (document.fullscreenElement) {
    document.exitFullscreen?.().catch(() => {});
  } else {
    previewFrame.requestFullscreen?.().catch(() => {});
  }
}

document.addEventListener('fullscreenchange', () => {
  const isFull = document.fullscreenElement === previewFrame;
  $('#fullscreenBtn').textContent = isFull ? '✕ Exit fullscreen' : '⛶ Fullscreen';
  const item = items[selected];
  if (item && item.format === 'pptx') relayoutControllerPptx();
  else if (item && item.format === 'pdf') renderPdf(item, pdfToken);
});

previewFrame.addEventListener('dblclick', () => {
  togglePreviewFullscreen();
});

$('#addBtn').onclick = () => $('#fileInput').click(); $('#browseBtn').onclick = () => $('#fileInput').click(); $('#fileInput').onchange = e => addFiles(e.target.files);
['dragenter', 'dragover'].forEach(t => $('#dropzone').addEventListener(t, e => { if (dragIndex !== null) return; e.preventDefault(); $('#dropzone').classList.add('dragging'); }));
['dragleave', 'drop'].forEach(t => $('#dropzone').addEventListener(t, e => { if (dragIndex !== null) return; e.preventDefault(); $('#dropzone').classList.remove('dragging'); if (t === 'drop') addFiles(e.dataTransfer.files); }));
document.querySelectorAll('.filter').forEach(b => b.onclick = () => { document.querySelector('.filter.active').classList.remove('active'); b.classList.add('active'); filter = b.dataset.filter; draw(); });
document.querySelectorAll('.view-btn').forEach(b => b.onclick = () => setQueueView(b.dataset.view));
$('#nextBtn').onclick = () => step(1); $('#prevBtn').onclick = () => step(-1); $('#nextPreview').onclick = () => step(1); $('#previousPreview').onclick = () => step(-1); $('#openStageBtn').onclick = openStage;
$('#playBtn').onclick = toggleVisualPlayback;
$('#fullscreenBtn').onclick = togglePreviewFullscreen;
$('#muteBtn').onclick = () => { visualMuted = !visualMuted; applyAudioLevels(); };
$('#loopBtn').onclick = () => { loopMode = loopMode === 'off' ? 'single' : loopMode === 'single' ? 'all' : 'off'; $('#loopBtn').textContent = `↻ Loop: ${loopMode[0].toUpperCase() + loopMode.slice(1)}`; render(); };

// =========================================================================
// Tabs: Audio | Main | Visuals
// =========================================================================
let activeTab = 'main';
try {
  const savedTab = localStorage.getItem('cuebeam-active-tab');
  if (savedTab === 'audio' || savedTab === 'main' || savedTab === 'visuals') activeTab = savedTab;
} catch {}

function setActiveTab(tab) {
  if (tab !== 'audio' && tab !== 'main' && tab !== 'visuals') tab = 'main';
  activeTab = tab;
  try { localStorage.setItem('cuebeam-active-tab', tab); } catch {}
  document.querySelectorAll('.tab-btn').forEach(b => {
    const on = b.dataset.tab === tab;
    b.classList.toggle('active', on);
    b.setAttribute('aria-selected', on ? 'true' : 'false');
  });
  document.querySelectorAll('[data-tab-panel]').forEach(p => {
    p.hidden = p.dataset.tabPanel !== tab;
  });
  if (tab === 'visuals') {
    requestAnimationFrame(() => { relayoutControllerPptx(); fitPptxThumbs(); });
  } else if (tab === 'main') {
    updateMainVisualOverview();
    requestAnimationFrame(() => fitPptxThumbs());
  } else if (tab === 'audio') {
    drawAudio();
    requestAnimationFrame(() => resizeAudioViz());
  }
}

document.querySelectorAll('.tab-btn').forEach(b => b.onclick = () => setActiveTab(b.dataset.tab));
document.querySelectorAll('[data-go-tab]').forEach(b => b.onclick = () => setActiveTab(b.dataset.goTab));

function updateMainVisualOverview() {
  const countEl = $('#mainVisualCount');
  const statusEl = $('#mainVisualStatus');
  const nameEl = $('#mainVisualName');
  const prevEl = $('#mainVisualPreview');
  if (!countEl || !prevEl) return;
  countEl.textContent = items.length;
  const item = items[selected];
  if (!item) {
    statusEl.textContent = 'Standby';
    nameEl.textContent = '—';
    prevEl.innerHTML = '<div class="empty">Add media in Visuals tab</div>';
    return;
  }
  statusEl.textContent = stage && !stage.closed ? 'On stage' : 'Ready';
  nameEl.textContent = item.name;
  prevEl.innerHTML = item.type === 'video'
    ? `<video src="${item.url}" muted playsinline preload="auto"></video>`
    : renderThumbContent(item);
  prevEl.dataset.thumbUid = item.uid;
  fitPptxThumbs();
  syncMainVisualVideo();
}

function syncMainVisualVideo() {
  const source = preview.querySelector('video');
  const mirror = $('#mainVisualPreview video');
  if (!source || !mirror) return;
  mirror.muted = true;
  if (Number.isFinite(source.currentTime) && Math.abs(mirror.currentTime - source.currentTime) > 0.08) {
    try { mirror.currentTime = source.currentTime; } catch {}
  }
  if (!source.paused) mirror.play().catch(() => {});
  else mirror.pause();
}

$('#mainPrevBtn').onclick = () => step(-1);
$('#mainNextBtn').onclick = () => step(1);
$('#mainStageBtn').onclick = () => { toggleVisualPlayback(); updateMainVisualOverview(); };
preview.addEventListener('play', () => { syncMainVisualVideo(); sendStageVideoControl('play'); updateVisualPlayButton(); });
preview.addEventListener('pause', () => { syncMainVisualVideo(); sendStageVideoControl('pause'); updateVisualPlayButton(); });
preview.addEventListener('ended', updateVisualPlayButton);
['timeupdate', 'seeking', 'ratechange'].forEach(eventName => preview.addEventListener(eventName, syncMainVisualVideo));

// =========================================================================
// Audio Controller & Audio Tab (mirrors Visuals tab)
// =========================================================================
let masterVolume = 1, masterMuted = true;
let visualVolume = 1, visualMuted = false;
let bgmVolume = 0.8, bgmMuted = false, bgmLoop = false;
let selectedSinkId = 'default';
try {
  const savedSink = localStorage.getItem('cuebeam-audio-sink');
  if (savedSink) selectedSinkId = savedSink;
} catch {}

function normalizeSinkId(id) {
  return !id || id === 'default' ? '' : id;
}

function cleanOutputLabel(raw) {
  return String(raw || '').replace(/^(default|communications)\s*[-–—]\s*/i, '').trim();
}

function syncOutputSelectValues() {
  ['#audioOutputSelect', '#mainAudioOutput'].forEach(sel => {
    const el = $(sel);
    if (!el) return;
    if ([...el.options].some(o => o.value === selectedSinkId)) el.value = selectedSinkId;
    else if (el.options.length) el.value = el.options[0].value;
  });
}

async function applyAudioSink(sinkId = selectedSinkId) {
  const nextId = sinkId || 'default';
  const specSink = normalizeSinkId(nextId);
  let applied = nextId === 'default';

  if (audioCtx && typeof audioCtx.setSinkId === 'function') {
    try { await audioCtx.setSinkId(specSink); applied = true; }
    catch (err) {
      console.warn('AudioContext.setSinkId failed:', err);
    }
  }
  if (bgmAudio && typeof bgmAudio.setSinkId === 'function') {
    try { await bgmAudio.setSinkId(specSink); applied = true; }
    catch (err) {
      console.warn('bgmAudio.setSinkId failed:', err);
    }
  }
  const video = preview.querySelector('video');
  if (video && typeof video.setSinkId === 'function') {
    try { await video.setSinkId(specSink); applied = true; }
    catch (err) { console.warn('video.setSinkId failed:', err); }
  }

  if (!applied && nextId !== 'default') {
    selectedSinkId = 'default';
    try { localStorage.setItem('cuebeam-audio-sink', 'default'); } catch {}
    if (audioCtx && typeof audioCtx.setSinkId === 'function') {
      try { await audioCtx.setSinkId(''); } catch {}
    }
    if (bgmAudio && typeof bgmAudio.setSinkId === 'function') {
      try { await bgmAudio.setSinkId(''); } catch {}
    }
    if (video && typeof video.setSinkId === 'function') {
      try { await video.setSinkId(''); } catch {}
    }
  } else {
    selectedSinkId = nextId;
    try { localStorage.setItem('cuebeam-audio-sink', selectedSinkId); } catch {}
  }

  syncOutputSelectValues();
  if (stage && !stage.closed && stageReady) {
    stage.postMessage({ type: 'stage-sink', sinkId: selectedSinkId }, '*');
  }
}

async function refreshAudioOutputs(promptForLabels = false) {
  const selects = ['#audioOutputSelect', '#mainAudioOutput'].map(s => $(s)).filter(Boolean);
  if (!selects.length) return;
  const canSetSink = typeof HTMLMediaElement !== 'undefined' && typeof HTMLMediaElement.prototype.setSinkId === 'function';
  if (!canSetSink || !navigator.mediaDevices?.enumerateDevices) {
    selects.forEach(sel => {
      sel.innerHTML = '<option value="default">System default (browser controlled)</option>';
      sel.disabled = true;
    });
    return;
  }

  try {
    let devices = await navigator.mediaDevices.enumerateDevices();
    let outputs = devices.filter(d => d.kind === 'audiooutput');
    const missingLabels = outputs.length > 0 && outputs.every(d => !d.label);

    if (promptForLabels && typeof navigator.mediaDevices.selectAudioOutput === 'function') {
      if (typeof navigator.mediaDevices.selectAudioOutput === 'function') {
        try {
          const picked = await navigator.mediaDevices.selectAudioOutput();
          if (picked?.deviceId) selectedSinkId = picked.deviceId;
        } catch {}
      } else if (typeof navigator.mediaDevices.getUserMedia === 'function') {
        try {
          const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
          stream.getTracks().forEach(t => t.stop());
        } catch {}
      }
      devices = await navigator.mediaDevices.enumerateDevices();
      outputs = devices.filter(d => d.kind === 'audiooutput');
    }

    // Deduplicate Windows pseudo-devices ("communications", duplicate "default" hardware names)
    const filtered = outputs.filter(d => d.deviceId !== 'communications');
    const seenIds = new Set();
    const listOut = [];
    for (let i = 0; i < filtered.length; i++) {
      const d = filtered[i];
      const id = d.deviceId || (i === 0 ? 'default' : '');
      if (!id || seenIds.has(id)) continue;
      seenIds.add(id);
      let label;
      if (id === 'default') {
        const hw = cleanOutputLabel(d.label);
        label = hw ? `Default — ${hw}` : 'System default';
      } else {
        label = cleanOutputLabel(d.label) || `Audio output ${listOut.length + 1}`;
      }
      listOut.push({ id, label });
    }

    if (!listOut.length) {
      listOut.push({ id: 'default', label: 'System default' });
    }

    const optionsHtml = listOut.map(o =>
      `<option value="${o.id.replace(/"/g, '&quot;')}">${o.label.replace(/</g, '&lt;').replace(/>/g, '&gt;')}</option>`
    ).join('');

    const missingSaved = !listOut.some(o => o.id === selectedSinkId);
    if (missingSaved) selectedSinkId = listOut[0].id;

    selects.forEach(sel => {
      sel.innerHTML = optionsHtml;
      sel.disabled = false;
      sel.value = selectedSinkId;
    });

    const hasNoLabels = outputs.length > 1 && outputs.every(d => !d.label);
    document.querySelectorAll('[data-refresh-outputs]').forEach(btn => {
      btn.title = hasNoLabels
        ? 'Click to unlock real speaker names & refresh devices'
        : 'Refresh audio devices';
    });

    if (missingSaved) applyAudioSink(selectedSinkId);
  } catch (err) {
    console.warn('Could not list audio outputs:', err);
    selects.forEach(sel => {
      sel.innerHTML = '<option value="default">System default</option>';
    });
  }
}
let audioTracks = [], audioIndex = 0, fadeTimer = null;
let audioFilter = 'all', audioDragIndex = null, audioQueueView = 'list';
try {
  const savedAudioView = localStorage.getItem('cuebeam-audio-view');
  if (savedAudioView === 'grid' || savedAudioView === 'list') audioQueueView = savedAudioView;
} catch {}
const bgmAudio = $('#bgmAudio');
const audioList = $('#audioList');

function classifyAudio(name, duration = 0) {
  if (/\b(sfx|sting|chime|bell|horn|applause|beep|cue|hit|whoosh|click|alert|drop|riser|boom)\b/i.test(name)) return 'sfx';
  if (duration > 0 && duration <= 10) return 'sfx';
  return 'music';
}

function fmtTime(sec) {
  if (!Number.isFinite(sec) || sec < 0) return '0:00';
  const m = Math.floor(sec / 60);
  const s = Math.floor(sec % 60);
  return `${m}:${String(s).padStart(2, '0')}`;
}

function paintSlider(el, pct) {
  if (!el) return;
  const clamped = Math.max(0, Math.min(100, pct));
  el.style.background = `linear-gradient(to right, var(--accent) ${clamped}%, #2a2f36 ${clamped}%)`;
}

function cancelFade() {
  if (fadeTimer !== null) {
    clearInterval(fadeTimer);
    fadeTimer = null;
  }
}

function updateAudioStatus() {
  const playing = bgmAudio && !bgmAudio.paused && audioTracks.length > 0;
  let text = 'Ready';
  let mode = '';
  if (fadeTimer !== null) {
    text = 'Fading out…';
    mode = 'active';
  } else if (masterMuted) {
    text = 'Master muted';
    mode = 'muted';
  } else if (playing) {
    text = `Playing · ${audioIndex + 1}/${audioTracks.length}`;
    mode = 'active';
  } else if (audioTracks.length) {
    text = `Ready · ${audioTracks.length} track${audioTracks.length === 1 ? '' : 's'}`;
  }

  ['#audioDot', '#mainAudioDot', '#audioQueueDot'].forEach(sel => {
    const d = $(sel);
    if (!d) return;
    d.classList.remove('active', 'muted');
    if (mode) d.classList.add(mode);
  });
  if ($('#audioStatus')) $('#audioStatus').textContent = text;
  if ($('#mainAudioStatus')) $('#mainAudioStatus').textContent = text;
  if ($('#audioQueueState')) $('#audioQueueState').textContent = playing ? 'playing' : masterMuted ? 'muted' : 'ready';
  const badge = $('#audioLiveBadge');
  if (badge) {
    badge.textContent = playing ? 'LIVE' : fadeTimer !== null ? 'FADING' : 'IDLE';
    badge.classList.toggle('live', playing || fadeTimer !== null);
  }
  const playGlyph = playing ? 'Ⅱ' : '▶';
  if ($('#audioPlayBtn')) $('#audioPlayBtn').textContent = playGlyph;
  if ($('#mainAudioPlayBtn')) $('#mainAudioPlayBtn').textContent = playGlyph;
}

function applyAudioLevels() {
  const effVideoMuted = masterMuted || visualMuted;
  const effVideoVol = effVideoMuted ? 0 : Math.max(0, Math.min(1, masterVolume * visualVolume));
  const video = preview.querySelector('video');
  if (video) {
    video.volume = effVideoVol;
    video.muted = effVideoMuted;
    const specSink = normalizeSinkId(selectedSinkId);
    if (typeof video.setSinkId === 'function' && video.sinkId !== specSink) {
      video.setSinkId(specSink).catch(() => {});
    }
  }
  if (bgmAudio) {
    bgmAudio.volume = masterMuted || bgmMuted ? 0 : Math.max(0, Math.min(1, masterVolume * bgmVolume));
    bgmAudio.muted = masterMuted || bgmMuted;
    bgmAudio.loop = bgmLoop;
  }
  if (stage && !stage.closed && stageReady) {
    stage.postMessage({ type: 'stage-audio', volume: effVideoVol, muted: effVideoMuted }, '*');
  }
  const masterPct = Math.round(masterVolume * 100);
  const visualPct = Math.round(visualVolume * 100);
  const bgmPct = Math.round(bgmVolume * 100);
  const masterValStr = masterMuted ? 'MUTE' : `${masterPct}%`;
  const visualValStr = visualMuted ? 'MUTE' : `${visualPct}%`;
  const bgmValStr = bgmMuted ? 'MUTE' : `${bgmPct}%`;
  ['#masterVolVal', '#mainMasterVolVal', '#visualMasterVolVal'].forEach(s => { if ($(s)) $(s).textContent = masterValStr; });
  ['#visualVolVal', '#mainVisualVolVal'].forEach(s => { if ($(s)) $(s).textContent = visualValStr; });
  ['#bgmVolVal', '#mainBgmVolVal'].forEach(s => { if ($(s)) $(s).textContent = bgmValStr; });
  ['#masterVol', '#mainMasterVol', '#visualMasterVol'].forEach(s => {
    const el = $(s);
    if (!el) return;
    el.value = masterPct;
    paintSlider(el, masterMuted ? 0 : masterPct);
  });
  ['#visualVol', '#mainVisualVol'].forEach(s => {
    const el = $(s);
    if (!el) return;
    el.value = visualPct;
    paintSlider(el, visualMuted ? 0 : visualPct);
  });
  ['#bgmVol', '#mainBgmVol'].forEach(s => {
    const el = $(s);
    if (!el) return;
    el.value = bgmPct;
    paintSlider(el, bgmMuted ? 0 : bgmPct);
  });
  ['#masterMuteBtn', '#mainMasterMuteBtn', '#visualMasterMuteBtn'].forEach(s => { if ($(s)) $(s).classList.toggle('muted', masterMuted); });
  ['#visualMuteBtn', '#mainVisualMuteBtn'].forEach(s => { if ($(s)) $(s).classList.toggle('muted', visualMuted); });
  ['#bgmMuteBtn', '#mainBgmMuteBtn'].forEach(s => { if ($(s)) $(s).classList.toggle('muted', bgmMuted); });
  $('#muteBtn').textContent = effVideoMuted ? '◖ Muted' : '◖ Audio';
  if ($('#audioHeaderMuteBtn')) $('#audioHeaderMuteBtn').textContent = masterMuted ? '◖ Muted' : '◖ Audio';
  updateAudioStatus();
}

function audioThumb(track) {
  if (!track) return '<div class="preview-thumb empty-thumb">—</div>';
  const glyph = track.category === 'sfx' ? '✦' : '♪';
  const label = track.duration ? fmtTime(track.duration) : track.category.toUpperCase();
  return `<div class="preview-thumb ${track.category}"><span class="thumb-badge">${glyph} ${label}</span></div>`;
}

function updateAudioSidePreviews() {
  const prev = audioTracks[audioIndex - 1], next = audioTracks[audioIndex + 1];
  const prevEl = $('#audioPrevPreview'), nextEl = $('#audioNextPreview');
  if (prevEl) prevEl.innerHTML = `${audioThumb(prev)}<div class="side-meta"><span>PREVIOUS</span><strong>${prev ? prev.name : '—'}</strong></div>`;
  if (nextEl) nextEl.innerHTML = `${audioThumb(next)}<div class="side-meta"><span>NEXT</span><strong>${next ? next.name : '—'}</strong></div>`;
}

function clearAudioDragIndicators() {
  audioList?.querySelectorAll('.media-row').forEach(r => r.classList.remove('dragging', 'drop-before', 'drop-after'));
}

function reorderAudio(from, target, placeAfter) {
  if (from === null || from < 0 || from >= audioTracks.length) return;
  let to = placeAfter ? target + 1 : target;
  if (from < to) to--;
  to = Math.max(0, Math.min(audioTracks.length - 1, to));
  if (from === to) return;
  const active = audioTracks[audioIndex];
  const [moved] = audioTracks.splice(from, 1);
  audioTracks.splice(to, 0, moved);
  audioIndex = active ? audioTracks.indexOf(active) : 0;
  drawAudio();
}

function moveAudio(i, delta) {
  const to = i + delta;
  if (to < 0 || to >= audioTracks.length) return;
  const active = audioTracks[audioIndex];
  [audioTracks[i], audioTracks[to]] = [audioTracks[to], audioTracks[i]];
  audioIndex = audioTracks.indexOf(active);
  drawAudio();
}

function setAudioQueueView(view) {
  audioQueueView = view === 'grid' ? 'grid' : 'list';
  try { localStorage.setItem('cuebeam-audio-view', audioQueueView); } catch {}
  document.querySelectorAll('.audio-view-btn').forEach(b => b.classList.toggle('active', b.dataset.audioView === audioQueueView));
  audioList?.classList.toggle('view-grid', audioQueueView === 'grid');
  drawAudio();
}

function drawAudio() {
  if (!audioList) return;
  audioList.innerHTML = '';
  $('#audioCount').textContent = audioTracks.length;
  audioList.classList.toggle('view-grid', audioQueueView === 'grid');
  document.querySelectorAll('.audio-view-btn').forEach(b => b.classList.toggle('active', b.dataset.audioView === audioQueueView));

  audioTracks.forEach((track, i) => {
    if (audioFilter !== 'all' && track.category !== audioFilter) return;
    const row = document.createElement('div');
    row.className = 'media-row ' + (i === audioIndex ? 'selected' : '');
    row.draggable = true;
    row.dataset.index = String(i);
    const glyph = track.category === 'sfx' ? '✦' : '♪';
    const sub = `${track.category.toUpperCase()}${track.duration ? ' · ' + fmtTime(track.duration) : ''}`;
    row.innerHTML = `<span class="drag-handle" title="Drag to reorder" aria-hidden="true">⋮⋮</span><div class="thumb ${track.category}"><span class="thumb-badge">${glyph}</span></div><div class="media-meta"><strong>${track.name}</strong><small>${sub}</small></div><span class="row-type">${i + 1}</span><button class="move up">↑</button><button class="move down">↓</button>`;
    row.onclick = e => { if (!e.target.classList.contains('move')) loadAudioTrack(i, !bgmAudio.paused); };
    row.querySelector('.up').onclick = e => { e.stopPropagation(); moveAudio(i, -1); };
    row.querySelector('.down').onclick = e => { e.stopPropagation(); moveAudio(i, 1); };
    row.addEventListener('dragstart', e => {
      if (e.target.closest('.move')) { e.preventDefault(); return; }
      audioDragIndex = i;
      row.classList.add('dragging');
      e.dataTransfer.effectAllowed = 'move';
      e.dataTransfer.setData('text/plain', String(i));
    });
    row.addEventListener('dragover', e => {
      if (audioDragIndex === null) return;
      e.preventDefault();
      e.dataTransfer.dropEffect = 'move';
      if (audioDragIndex === i) { clearAudioDragIndicators(); row.classList.add('dragging'); return; }
      const rect = row.getBoundingClientRect();
      const after = audioQueueView === 'grid' ? e.clientX > rect.left + rect.width / 2 : e.clientY > rect.top + rect.height / 2;
      audioList.querySelectorAll('.drop-before, .drop-after').forEach(r => r.classList.remove('drop-before', 'drop-after'));
      row.classList.add(after ? 'drop-after' : 'drop-before');
    });
    row.addEventListener('dragleave', e => {
      if (!row.contains(e.relatedTarget)) row.classList.remove('drop-before', 'drop-after');
    });
    row.addEventListener('drop', e => {
      if (audioDragIndex === null) return;
      e.preventDefault();
      e.stopPropagation();
      const rect = row.getBoundingClientRect();
      const after = audioQueueView === 'grid' ? e.clientX > rect.left + rect.width / 2 : e.clientY > rect.top + rect.height / 2;
      const from = audioDragIndex;
      audioDragIndex = null;
      clearAudioDragIndicators();
      reorderAudio(from, i, after);
    });
    row.addEventListener('dragend', () => { audioDragIndex = null; clearAudioDragIndicators(); });
    audioList.appendChild(row);
  });

  updateAudioSidePreviews();
  updateAudioStatus();
}

audioList?.addEventListener('dragover', e => {
  if (audioDragIndex === null || e.target.closest('.media-row')) return;
  e.preventDefault();
  e.dataTransfer.dropEffect = 'move';
  const rows = audioList.querySelectorAll('.media-row');
  rows.forEach(r => r.classList.remove('drop-before', 'drop-after'));
  if (rows.length) rows[rows.length - 1].classList.add('drop-after');
});
audioList?.addEventListener('drop', e => {
  if (audioDragIndex === null || e.target.closest('.media-row')) return;
  e.preventDefault();
  const rows = audioList.querySelectorAll('.media-row');
  const from = audioDragIndex;
  audioDragIndex = null;
  clearAudioDragIndicators();
  if (rows.length) reorderAudio(from, Number(rows[rows.length - 1].dataset.index), true);
});

function loadAudioTrack(idx, autoplay = false) {
  cancelFade();
  if (!audioTracks.length) {
    $('#audioTrackName').textContent = 'Add audio to begin';
    $('#mainAudioTrackName').textContent = 'No track loaded';
    ['#audioTime', '#mainAudioTime'].forEach(s => { if ($(s)) $(s).textContent = '0:00 / 0:00'; });
    ['#audioSeek', '#mainAudioSeek'].forEach(s => { if ($(s)) { $(s).value = 0; paintSlider($(s), 0); } });
    updateAudioSidePreviews();
    updateAudioStatus();
    return;
  }
  audioIndex = (idx + audioTracks.length) % audioTracks.length;
  const track = audioTracks[audioIndex];
  bgmAudio.src = track.url;
  bgmAudio.load();
  $('#audioTrackName').textContent = track.name;
  $('#mainAudioTrackName').textContent = track.name;
  $('#mainAudioBadge').textContent = track.category === 'sfx' ? '✦' : '♪';
  ['#audioTime', '#mainAudioTime'].forEach(s => { if ($(s)) $(s).textContent = `0:00 / ${track.duration ? fmtTime(track.duration) : '0:00'}`; });
  ['#audioSeek', '#mainAudioSeek'].forEach(s => { if ($(s)) { $(s).value = 0; paintSlider($(s), 0); } });
  applyAudioLevels();
  drawAudio();
  if (autoplay) {
    ensureAudioViz();
    bgmAudio.play().then(() => updateAudioStatus()).catch(() => {});
  } else {
    updateAudioStatus();
  }
}

function probeAudioDuration(track) {
  const probe = document.createElement('audio');
  probe.preload = 'metadata';
  probe.src = track.url;
  probe.onloadedmetadata = () => {
    track.duration = probe.duration || 0;
    track.category = classifyAudio(track.name, track.duration);
    probe.src = '';
    drawAudio();
  };
  probe.onerror = () => { probe.src = ''; };
}

function addAudioFiles(files) {
  const added = [...files].filter(f => f.type.startsWith('audio') || /\.(mp3|wav|ogg|m4a|aac|flac)$/i.test(f.name));
  if (!added.length) return;
  const wasEmpty = audioTracks.length === 0;
  added.forEach(file => {
    const name = file.name.replace(/\.[^.]+$/, '');
    const track = { name, url: URL.createObjectURL(file), file, category: classifyAudio(name), duration: 0 };
    audioTracks.push(track);
    probeAudioDuration(track);
  });
  if (wasEmpty) loadAudioTrack(0, false);
  else drawAudio();
}

function toggleAudioPlay() {
  if (!audioTracks.length) { $('#audioFileInput').click(); return; }
  cancelFade();
  ensureAudioViz();
  if (bgmAudio.paused) {
    if (masterMuted) masterMuted = false;
    applyAudioLevels();
    bgmAudio.play().then(() => updateAudioStatus()).catch(() => {});
  } else {
    bgmAudio.pause();
    updateAudioStatus();
  }
}

function toggleAudioLoop() {
  bgmLoop = !bgmLoop;
  bgmAudio.loop = bgmLoop;
  const text = bgmLoop ? '↻ Loop: On' : '↻ Loop: Off';
  ['#audioLoopBtn', '#mainAudioLoopBtn'].forEach(s => {
    const el = $(s);
    if (!el) return;
    el.textContent = text;
    el.classList.toggle('active', bgmLoop);
  });
}

function startAudioFade() {
  if (!audioTracks.length || bgmAudio.paused) return;
  cancelFade();
  const startVol = bgmVolume;
  const steps = 20;
  let stepCount = 0;
  fadeTimer = setInterval(() => {
    stepCount++;
    const next = Math.max(0, startVol * (1 - stepCount / steps));
    bgmVolume = next;
    applyAudioLevels();
    if (stepCount >= steps) {
      cancelFade();
      bgmAudio.pause();
      bgmVolume = startVol;
      applyAudioLevels();
    }
  }, 100);
  updateAudioStatus();
}

$('#audioAddBtn').onclick = () => $('#audioFileInput').click();
$('#audioBrowseBtn').onclick = () => $('#audioFileInput').click();
$('#mainAudioAddBtn').onclick = () => $('#audioFileInput').click();
$('#audioFileInput').onchange = e => { addAudioFiles(e.target.files); e.target.value = ''; };
['dragenter', 'dragover'].forEach(t => $('#audioDropzone').addEventListener(t, e => { if (audioDragIndex !== null) return; e.preventDefault(); $('#audioDropzone').classList.add('dragging'); }));
['dragleave', 'drop'].forEach(t => $('#audioDropzone').addEventListener(t, e => { if (audioDragIndex !== null) return; e.preventDefault(); $('#audioDropzone').classList.remove('dragging'); if (t === 'drop') addAudioFiles(e.dataTransfer.files); }));
['dragenter', 'dragover'].forEach(t => $('#audioPanel').addEventListener(t, e => { if (audioDragIndex !== null) return; e.preventDefault(); }));
$('#audioPanel').addEventListener('drop', e => { if (audioDragIndex !== null) return; e.preventDefault(); addAudioFiles(e.dataTransfer.files); });

document.querySelectorAll('.audio-filter').forEach(b => b.onclick = () => {
  document.querySelector('.audio-filter.active').classList.remove('active');
  b.classList.add('active');
  audioFilter = b.dataset.audioFilter;
  drawAudio();
});
document.querySelectorAll('.audio-view-btn').forEach(b => b.onclick = () => setAudioQueueView(b.dataset.audioView));

['#masterVol', '#mainMasterVol', '#visualMasterVol'].forEach(s => {
  $(s).oninput = e => {
    cancelFade();
    masterVolume = Number(e.target.value) / 100;
    if (masterVolume > 0 && masterMuted) masterMuted = false;
    applyAudioLevels();
  };
});
['#visualVol', '#mainVisualVol'].forEach(s => {
  $(s).oninput = e => {
    visualVolume = Number(e.target.value) / 100;
    if (visualVolume > 0 && visualMuted) visualMuted = false;
    applyAudioLevels();
  };
});
['#bgmVol', '#mainBgmVol'].forEach(s => {
  $(s).oninput = e => {
    cancelFade();
    bgmVolume = Number(e.target.value) / 100;
    if (bgmVolume > 0 && bgmMuted) bgmMuted = false;
    applyAudioLevels();
  };
});
['#masterMuteBtn', '#mainMasterMuteBtn', '#visualMasterMuteBtn', '#audioHeaderMuteBtn'].forEach(s => {
  $(s).onclick = () => { cancelFade(); masterMuted = !masterMuted; applyAudioLevels(); };
});
['#visualMuteBtn', '#mainVisualMuteBtn'].forEach(s => {
  $(s).onclick = () => { visualMuted = !visualMuted; applyAudioLevels(); };
});
['#bgmMuteBtn', '#mainBgmMuteBtn'].forEach(s => {
  $(s).onclick = () => { cancelFade(); bgmMuted = !bgmMuted; applyAudioLevels(); };
});

['#audioPlayBtn', '#mainAudioPlayBtn'].forEach(s => $(s).onclick = toggleAudioPlay);
['#audioPrevBtn', '#mainAudioPrevBtn', '#audioPrevPreview'].forEach(s => $(s).onclick = () => { if (audioTracks.length) loadAudioTrack(audioIndex - 1, !bgmAudio.paused); });
['#audioNextBtn', '#mainAudioNextBtn', '#audioNextPreview'].forEach(s => $(s).onclick = () => { if (audioTracks.length) loadAudioTrack(audioIndex + 1, !bgmAudio.paused); });
['#audioLoopBtn', '#mainAudioLoopBtn'].forEach(s => $(s).onclick = toggleAudioLoop);
['#audioFadeBtn', '#mainAudioFadeBtn'].forEach(s => $(s).onclick = startAudioFade);
['#audioSeek', '#mainAudioSeek'].forEach(s => {
  $(s).oninput = e => {
    if (!Number.isFinite(bgmAudio.duration) || bgmAudio.duration <= 0) return;
    bgmAudio.currentTime = (Number(e.target.value) / 100) * bgmAudio.duration;
    paintSlider($(s), Number(e.target.value));
  };
});
['#audioOutputSelect', '#mainAudioOutput'].forEach(s => {
  const el = $(s);
  if (el) el.onchange = e => applyAudioSink(e.target.value);
});
document.querySelectorAll('[data-refresh-outputs]').forEach(btn => {
  btn.onclick = () => refreshAudioOutputs(true);
});
if (navigator.mediaDevices?.addEventListener) {
  navigator.mediaDevices.addEventListener('devicechange', () => refreshAudioOutputs(false));
}

bgmAudio.addEventListener('loadedmetadata', () => {
  if (audioTracks[audioIndex]) audioTracks[audioIndex].duration = bgmAudio.duration || 0;
  const text = `${fmtTime(bgmAudio.currentTime)} / ${fmtTime(bgmAudio.duration)}`;
  ['#audioTime', '#mainAudioTime'].forEach(s => { if ($(s)) $(s).textContent = text; });
});
bgmAudio.addEventListener('timeupdate', () => {
  const dur = bgmAudio.duration || 0;
  const pct = dur > 0 ? (bgmAudio.currentTime / dur) * 100 : 0;
  const text = `${fmtTime(bgmAudio.currentTime)} / ${fmtTime(dur)}`;
  ['#audioSeek', '#mainAudioSeek'].forEach(s => { if ($(s)) { $(s).value = pct; paintSlider($(s), pct); } });
  ['#audioTime', '#mainAudioTime'].forEach(s => { if ($(s)) $(s).textContent = text; });
});
bgmAudio.addEventListener('ended', () => {
  if (bgmLoop) return;
  if (audioTracks.length > 1) loadAudioTrack(audioIndex + 1, true);
  else updateAudioStatus();
});

// Live reactive Canvas visualizer for Audio tab
let audioCtx = null, analyser = null, freqData = null, vizStarted = false;
function ensureAudioViz() {
  if (!audioCtx) {
    try {
      const AC = window.AudioContext || window.webkitAudioContext;
      if (AC) {
        audioCtx = new AC();
        const src = audioCtx.createMediaElementSource(bgmAudio);
        analyser = audioCtx.createAnalyser();
        analyser.fftSize = 128;
        src.connect(analyser);
        analyser.connect(audioCtx.destination);
        freqData = new Uint8Array(analyser.frequencyBinCount);
      }
    } catch {}
  }
  if (audioCtx && audioCtx.state === 'suspended') audioCtx.resume().catch(() => {});
  if (audioCtx && typeof audioCtx.setSinkId === 'function') {
    audioCtx.setSinkId(normalizeSinkId(selectedSinkId)).catch(() => {});
  }
  if (!vizStarted) { vizStarted = true; renderAudioViz(); }
}

function resizeAudioViz() {
  const canvas = $('#audioViz');
  if (!canvas) return;
  const rect = canvas.getBoundingClientRect();
  if (rect.width > 0 && rect.height > 0) {
    canvas.width = Math.round(rect.width * (window.devicePixelRatio || 1));
    canvas.height = Math.round(rect.height * (window.devicePixelRatio || 1));
  }
}

function renderAudioViz() {
  const canvas = $('#audioViz');
  if (canvas && activeTab === 'audio') {
    if (!canvas.width || !canvas.height) resizeAudioViz();
    const ctx = canvas.getContext('2d');
    const w = canvas.width, h = canvas.height;
    ctx.clearRect(0, 0, w, h);
    const bars = 40;
    const gap = Math.max(4, w * 0.008);
    const padX = w * 0.06;
    const barW = Math.max(4, (w - padX * 2 - gap * (bars - 1)) / bars);
    const baseY = h * 0.68;
    const maxH = h * 0.44;
    const playing = !bgmAudio.paused && audioTracks.length > 0;
    if (analyser && freqData && playing) analyser.getByteFrequencyData(freqData);
    const t = performance.now() * 0.003;
    for (let i = 0; i < bars; i++) {
      let level = 0.06;
      if (playing && !masterMuted && !bgmMuted) {
        if (freqData) level = Math.max(0.08, freqData[i % freqData.length] / 255);
        else level = 0.25 + 0.55 * Math.abs(Math.sin(t + i * 0.35));
      } else if (playing) {
        level = 0.1 + 0.08 * Math.abs(Math.sin(t + i * 0.4));
      } else {
        level = 0.05 + 0.04 * Math.abs(Math.sin(t * 0.5 + i * 0.28));
      }
      const bh = Math.max(4, level * maxH);
      const x = padX + i * (barW + gap);
      const y = baseY - bh;
      ctx.fillStyle = masterMuted || bgmMuted ? 'rgba(255,138,87,0.45)' : playing ? 'rgba(185,255,72,0.88)' : 'rgba(141,148,157,0.28)';
      ctx.beginPath();
      if (ctx.roundRect) ctx.roundRect(x, y, barW, bh, 4);
      else ctx.rect(x, y, barW, bh);
      ctx.fill();
    }
  }
  requestAnimationFrame(renderAudioViz);
}

applyAudioLevels();
drawAudio();
refreshAudioOutputs();
if (!vizStarted) { vizStarted = true; renderAudioViz(); }
setInterval(() => { const now = new Date(); $('#clock').textContent = now.toLocaleTimeString([], { minute: '2-digit', second: '2-digit' }); $('#realTime').textContent = now.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }); $('#todayLabel').textContent = now.toLocaleDateString([], { weekday: 'long', day: '2-digit', month: 'long', year: 'numeric' }).toUpperCase(); }, 1000);
preview.addEventListener('ended', () => { if (loopMode === 'all') step(1); });
window.addEventListener('message', e => {
  if (!stage || e.source !== stage) return;
  if (!e.data || typeof e.data !== 'object') return;
  if (e.data.type === 'stage-ready') {
    stageReady = true;
    stagePptxKey = null;
    syncStage(items[selected] || null);
  } else if (e.data.type === 'stage-resync') {
    stagePptxKey = null;
    syncStage(items[selected] || null);
  } else if (e.data.type === 'stage-step') {
    step(e.data.delta || 1);
  } else if (e.data.type === 'stage-ended' && loopMode === 'all') {
    step(1);
  }
});
window.addEventListener('keydown', e => {
  if (e.target && /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName)) return;
  if (e.key === 'ArrowRight') {
    e.preventDefault();
    if (activeTab === 'audio') { if (audioTracks.length) loadAudioTrack(audioIndex + 1, !bgmAudio.paused); }
    else step(1);
  }
  if (e.key === 'ArrowLeft') {
    e.preventDefault();
    if (activeTab === 'audio') { if (audioTracks.length) loadAudioTrack(audioIndex - 1, !bgmAudio.paused); }
    else step(-1);
  }
  if ((e.key === 'f' || e.key === 'F') && !e.ctrlKey && !e.metaKey && !e.altKey) {
    e.preventDefault();
    if (activeTab === 'visuals') togglePreviewFullscreen();
  }
});
window.addEventListener('resize', () => { relayoutControllerPptx(); fitPptxThumbs(); resizeAudioViz(); });
draw();
setActiveTab(activeTab);
