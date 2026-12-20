import { PptxViewer, RECOMMENDED_ZIP_LIMITS } from './aiden0z-pptx-renderer.browser.es.js';

const $ = (id) => document.getElementById(id);
const home = $('home');
const viewerScreen = $('viewer-screen');
const loading = $('loading');
const errorPanel = $('error-panel');
const slideArea = $('slide-area');
const controls = $('viewer-controls');
const container = $('pptx-container');
const stage = $('pptx-stage');
let activeViewer = null;
let slideCount = 0;
let currentSlide = 0;
let zoom = 100;
let isOpening = false;
let exportFormat = 'png';
let selectedSlides = new Set();
let isExporting = false;
let presenting = false;
let presentIndex = 0;
let presentSaved = null;
let presentControlsVisible = false;
let presentTouchX = null;
let presentSuppressClickUntil = 0;

function showHome() {
  if (presenting) exitPresentation(false);
  disposeViewer();
  viewerScreen.classList.add('hidden');
  home.classList.remove('hidden');
}

function showViewer() {
  home.classList.add('hidden');
  viewerScreen.classList.remove('hidden');
  loading.classList.remove('hidden');
  errorPanel.classList.add('hidden');
  slideArea.classList.add('hidden');
  controls.classList.add('hidden');
}

function disposeViewer() {
  if (activeViewer) {
    try { activeViewer.destroy(); } catch (_) {}
    activeViewer = null;
  }
  container.replaceChildren();
  container.style.zoom = '1';
  container.style.transform = ''; container.style.transformOrigin = 'top left';
  stage.style.width = ''; stage.style.height = '';
  container.style.width = '100%';
  container.style.minWidth = '';
  container.style.gap = '';
  container.classList.remove('zoomed');
  delete container.dataset.baseWidth; delete container.dataset.baseHeight; delete container.dataset.baseGap;
  slideArea.scrollTop = 0; slideArea.scrollLeft = 0;
  slideCount = 0;
  currentSlide = 0;
  isOpening = false;
}

function setError(message) {
  loading.classList.add('hidden');
  slideArea.classList.add('hidden');
  controls.classList.add('hidden');
  errorPanel.classList.remove('hidden');
  $('error-message').textContent = message || 'Check that this is a valid PowerPoint presentation.';
}

function updateNavigation() {
  $('slide-number').textContent = String(Math.min(currentSlide + 1, Math.max(slideCount, 1)));
  $('slide-total').textContent = String(slideCount);
  $('previous-slide').disabled = currentSlide <= 0;
  $('next-slide').disabled = currentSlide >= slideCount - 1;
  $('zoom-label').textContent = `${Math.round(zoom)}%`;
}

async function readNativeDocument(size) {
  const chunkSize = 48 * 1024;
  if (!Number.isFinite(size) || size <= 0) throw new Error('The selected file is empty.');
  if (size > 250 * 1024 * 1024) throw new Error('This presentation is larger than the 250 MB safety limit.');
  const bytes = new Uint8Array(size);
  for (let offset = 0; offset < size; offset += chunkSize) {
    const wanted = Math.min(chunkSize, size - offset);
    const encoded = window.DecksNative.readDocumentChunk(offset, wanted);
    if (!encoded) throw new Error('The presentation could not be read completely. Please try opening it again.');
    const binary = atob(encoded);
    if (binary.length !== wanted) throw new Error('The selected file could not be read completely.');
    for (let i = 0; i < binary.length; i++) bytes[offset + i] = binary.charCodeAt(i);
    if (offset === 0 || offset % (chunkSize * 8) === 0) {
      $('loading-message').textContent = `Reading file… ${Math.min(100, Math.round(((offset + wanted) / size) * 100))}%`;
      await new Promise(resolve => setTimeout(resolve, 0));
    }
  }
  return bytes.buffer;
}

async function openNativeDocument(name, size) {
  if (isOpening) return;
  isOpening = true;
  disposeViewer();
  isOpening = true;
  showViewer();
  $('document-name').textContent = name || 'Presentation.pptx';
  $('document-status').textContent = 'Opening local file';
  $('loading-title').textContent = 'Opening presentation';
  $('loading-message').textContent = 'Reading your local file…';
  try {
    const buffer = await readNativeDocument(size);
    $('loading-title').textContent = 'Rendering slides';
    $('loading-message').textContent = 'Preparing presentation layout…';
    slideArea.classList.remove('hidden');
    activeViewer = await PptxViewer.open(buffer, container, {
      zipLimits: RECOMMENDED_ZIP_LIMITS,
      lazySlides: true,
      lazyMedia: true,
      renderMode: 'list',
      listOptions: { windowed: false, showSlideLabels: false },
      onSlideChange: (index) => {
        currentSlide = index;
        updateNavigation();
      },
      onSlideError: () => {
        $('document-status').textContent = 'Some slide content could not be rendered';
      }
    });
    slideCount = activeViewer.presentationData?.slides?.length || activeViewer.slideCount || 0;
    if (!slideCount) {
      const rendered = container.querySelectorAll('[data-slide-index], .pptx-slide');
      slideCount = rendered.length;
    }
    if (!slideCount) throw new Error('No slides were found in this PowerPoint file.');
    currentSlide = 0;
    zoom = 100;
    applyZoom(100, slideArea.clientWidth / 2, slideArea.clientHeight / 2);
    loading.classList.add('hidden');
    errorPanel.classList.add('hidden');
    slideArea.classList.remove('hidden');
    controls.classList.remove('hidden');
    $('document-status').textContent = `${slideCount} slide${slideCount === 1 ? '' : 's'}`;
    $('export-subtitle').textContent = `${slideCount} slides · saved locally to Downloads`;
    updateNavigation();
    await activeViewer.goToSlide(0, { behavior: 'instant', block: 'start' }).catch(() => {});
    if (window.DecksNative.markDocumentOpened) window.DecksNative.markDocumentOpened();
    renderRecentFiles();
  } catch (error) {
    if (activeViewer) {
      try { activeViewer.destroy(); } catch (_) {}
      activeViewer = null;
    }
    setError(error?.message || 'This PowerPoint file could not be rendered.');
  } finally {
    isOpening = false;
  }
}

async function moveSlide(delta) {
  if (!activeViewer || slideCount < 1) return;
  const target = Math.max(0, Math.min(slideCount - 1, currentSlide + delta));
  currentSlide = target;
  updateNavigation();
  try { await activeViewer.goToSlide(target, { behavior: 'smooth', block: 'start' }); } catch (_) {}
}

function getSlides() {
  return Array.from(container.querySelectorAll('[data-slide-index], .pptx-slide'));
}

function applyZoom(nextZoom, focalX, focalY) {
  const next = Math.max(100, Math.min(250, nextZoom));
  if (!activeViewer || next === zoom) return;
  const areaRect = slideArea.getBoundingClientRect();
  const localX = (Number.isFinite(focalX) ? focalX : areaRect.left + areaRect.width / 2) - areaRect.left;
  const localY = (Number.isFinite(focalY) ? focalY : areaRect.top + areaRect.height / 2) - areaRect.top;
  const oldScale = zoom / 100, nextScale = next / 100;
  if (!container.dataset.baseWidth) {
    const first = getSlides()[0];
    if (!first) return;
    const rect = first.getBoundingClientRect();
    container.dataset.baseWidth = String(rect.width / oldScale);
    container.dataset.baseHeight = String(container.scrollHeight / oldScale);
  }
  const baseWidth = Number(container.dataset.baseWidth);
  const baseHeight = Number(container.dataset.baseHeight);
  const anchorX = (slideArea.scrollLeft + localX) / oldScale;
  const anchorY = (slideArea.scrollTop + localY) / oldScale;
  zoom = next;
  // Transform the existing rendered DOM; only the stage's spacer dimensions change.
  // This avoids recalculating every slide's width and gap on every pinch frame.
  container.style.width = `${baseWidth}px`;
  container.style.transformOrigin = 'top left';
  container.style.transform = `scale(${nextScale})`;
  stage.style.width = `${baseWidth * nextScale}px`;
  stage.style.height = `${baseHeight * nextScale}px`;
  requestAnimationFrame(() => {
    slideArea.scrollLeft = Math.max(0, anchorX * nextScale - localX);
    slideArea.scrollTop = Math.max(0, anchorY * nextScale - localY);
  });
}
let zoomButtonFrame = 0;
async function changeZoom(delta) {
  if (zoomButtonFrame) cancelAnimationFrame(zoomButtonFrame);
  const from = zoom, to = Math.max(50, Math.min(250, from + delta));
  const started = performance.now(), duration = 190;
  const animate = now => {
    const t = Math.min(1, (now - started) / duration);
    const eased = 1 - Math.pow(1 - t, 3);
    applyZoom(from + (to - from) * eased);
    if (t < 1) zoomButtonFrame = requestAnimationFrame(animate); else zoomButtonFrame = 0;
  };
  zoomButtonFrame = requestAnimationFrame(animate);
}



function setPresentControls(visible) {
  presentControlsVisible = visible;
  $('present-overlay').classList.toggle('overlay-hidden', !visible);
}

async function renderPresentSlide() {
  if (!presenting || !activeViewer) return;
  try { await activeViewer.goToSlide(presentIndex, { behavior: 'instant', block: 'start' }); } catch (_) {}
  await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
  if (!presenting) return;
  let slide = findRenderedSlide(presentIndex);
  if (!slide) {
    await new Promise(resolve => setTimeout(resolve, 160));
    slide = findRenderedSlide(presentIndex);
  }
  const stageEl = $('present-stage');
  stageEl.replaceChildren();
  if (slide) {
    const rect = slide.getBoundingClientRect();
    const scale = zoom / 100;
    const baseWidth = rect.width / scale;
    const baseHeight = rect.height / scale;
    if (baseWidth > 0 && baseHeight > 0) {
      const fit = Math.min(window.innerWidth / baseWidth, window.innerHeight / baseHeight);
      const wrap = document.createElement('div');
      wrap.className = 'present-slide';
      wrap.style.width = `${baseWidth * fit}px`;
      wrap.style.height = `${baseHeight * fit}px`;
      const clone = slide.cloneNode(true);
      clone.classList.add('present-slide-inner');
      clone.removeAttribute('id');
      clone.querySelectorAll('[id]').forEach(node => node.removeAttribute('id'));
      clone.style.width = `${baseWidth}px`;
      clone.style.height = `${baseHeight}px`;
      clone.style.margin = '0';
      clone.style.transform = `scale(${fit})`;
      wrap.append(clone);
      stageEl.append(wrap);
    }
  }
  $('present-counter').textContent = `${presentIndex + 1} / ${slideCount}`;
  $('present-prev').disabled = presentIndex <= 0;
  $('present-next').disabled = presentIndex >= slideCount - 1;
}

async function enterPresentation() {
  if (!activeViewer || !slideCount || presenting) return;
  presentSaved = {
    slide: currentSlide,
    scrollTop: slideArea.scrollTop,
    scrollLeft: slideArea.scrollLeft,
    zoom
  };
  presentIndex = currentSlide;
  presenting = true;
  setPresentControls(false);
  $('present-mode').classList.remove('hidden');
  if (window.DecksNative.setPresentationMode) window.DecksNative.setPresentationMode(true);
  await renderPresentSlide();
}

async function movePresent(delta, keepControls = false) {
  if (!presenting) return;
  if (!keepControls) setPresentControls(false);
  const target = Math.max(0, Math.min(slideCount - 1, presentIndex + delta));
  if (target === presentIndex) return;
  presentIndex = target;
  await renderPresentSlide();
}

async function exitPresentation(restore = true) {
  if (!presenting) return;
  presenting = false;
  setPresentControls(false);
  $('present-mode').classList.add('hidden');
  $('present-stage').replaceChildren();
  if (window.DecksNative.setPresentationMode) window.DecksNative.setPresentationMode(false);
  const saved = presentSaved;
  presentSaved = null;
  if (restore && saved && activeViewer) {
    currentSlide = saved.slide;
    try { await activeViewer.goToSlide(saved.slide, { behavior: 'instant', block: 'start' }); } catch (_) {}
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    slideArea.scrollTop = saved.scrollTop;
    slideArea.scrollLeft = saved.scrollLeft;
    updateNavigation();
  }
}

function openExportPanel() {
  if (!activeViewer || !slideCount) return;
  selectedSlides = new Set(Array.from({length: slideCount}, (_, i) => i));
  $('slide-selection').replaceChildren();
  for (let i = 0; i < slideCount; i++) {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'slide-choice selected';
    button.textContent = String(i + 1);
    button.setAttribute('aria-pressed', 'true');
    button.setAttribute('aria-label', `Select slide ${i + 1}`);
    button.addEventListener('click', () => {
      if (selectedSlides.has(i)) selectedSlides.delete(i); else selectedSlides.add(i);
      button.classList.toggle('selected', selectedSlides.has(i));
      button.setAttribute('aria-pressed', String(selectedSlides.has(i)));
      updateExportSelection();
    });
    $('slide-selection').append(button);
  }
  updateExportSelection();
  $('export-progress').textContent = '';
  exportPercentShown = 0;
  $('export-progress-percent').textContent = '0%';
  $('export-progress-wrap').classList.add('hidden');
  $('export-progress-wrap').classList.remove('is-done', 'is-error');
  $('export-panel').classList.remove('hidden');
}
function updateExportSelection() {
  $('selection-count').textContent = `${selectedSlides.size} of ${slideCount} selected`;
  $('export-start').disabled = selectedSlides.size === 0 || isExporting;
  $('select-all').textContent = selectedSlides.size === slideCount ? 'Clear selection' : 'Select all';
  $('export-start').textContent = isExporting ? 'Exporting…' : exportFormat === 'pdf' ? 'Export PDF' : `Export ${selectedSlides.size} slide${selectedSlides.size === 1 ? '' : 's'}`;
}
function inlineTreeStyles(source, clone) {
  if (source.nodeType === 1 && clone.nodeType === 1) {
    const computed = getComputedStyle(source);
    let css = '';
    for (let i = 0; i < computed.length; i++) {
      const key = computed[i]; css += `${key}:${computed.getPropertyValue(key)};`;
    }
    clone.setAttribute('style', css);
  }
  const sourceChildren = source.childNodes || [], cloneChildren = clone.childNodes || [];
  for (let i = 0; i < Math.min(sourceChildren.length, cloneChildren.length); i++) inlineTreeStyles(sourceChildren[i], cloneChildren[i]);
}
function findRenderedSlide(index) {
  return container.querySelector(`[data-slide-index=\"${index}\"]`) || [...container.querySelectorAll('.pptx-slide')][index] || null;
}

/* Export progress: sheet bar (done/error state + fallback) mirrored to the
   native opaque overlay that covers the WebView while slides are captured,
   so the capture stage is never visible and nothing flickers. */
let exportPercentShown = 0;
let exportPercentFrame = 0;
function setExportProgress(state, position, total, message) {
  const percent = total > 0 ? Math.max(0, Math.min(100, Math.round((position / total) * 100))) : 0;
  const target = state === 'done' ? 100 : percent;
  const wrap = $('export-progress-wrap');
  wrap.classList.remove('hidden', 'is-done', 'is-error');
  if (state === 'done') wrap.classList.add('is-done');
  if (state === 'error') wrap.classList.add('is-error');
  $('export-progress-fill').style.transform = `scaleX(${target / 100})`;
  $('export-progress-bar').setAttribute('aria-valuenow', String(target));
  // Count the percent up fast between slide steps; the target is the slide
  // currently rendering, so the count never runs ahead of real progress.
  cancelAnimationFrame(exportPercentFrame);
  const from = exportPercentShown;
  const reduced = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  if (reduced || target <= from) {
    exportPercentShown = target;
    $('export-progress-percent').textContent = `${target}%`;
  } else {
    const started = performance.now();
    const tick = (now) => {
      const t = Math.min(1, (now - started) / 320);
      const eased = 1 - (1 - t) * (1 - t);
      exportPercentShown = Math.round(from + (target - from) * eased);
      $('export-progress-percent').textContent = `${exportPercentShown}%`;
      if (t < 1) exportPercentFrame = requestAnimationFrame(tick);
    };
    exportPercentFrame = requestAnimationFrame(tick);
  }
  if (message !== undefined) $('export-progress').textContent = message;
  return percent;
}
function nativeExportOverlay(method, ...args) {
  try {
    if (window.DecksNative && typeof window.DecksNative[method] === 'function') {
      return window.DecksNative[method](...args);
    }
  } catch (error) { /* Overlay is best-effort; sheet bar still reports progress. */ }
  return undefined;
}

/**
 * Extracts selectable-text runs from a rendered slide clone: ONE RUN PER
 * WORD with its exact visual box relative to the slide.
 *
 * Why per word, and why the size is derived from the word rect: the PPTX
 * renderer can shrink text with an autofit transform (and the clone itself
 * is scaled to fit), so getComputedStyle().fontSize is the *design* size,
 * not the size on screen. Drawing line runs at that design size made the
 * PDF selection highlight oversized and shifted versus the visible words.
 * A Range rect, however, is the true visual box (transforms included), so:
 *   effective font size = rect.height * fontSize / lineHeight
 * (rect height is the visual line box; this recovers fontSize * total
 * scale exactly, whatever transforms were applied), and the baseline sits
 * at half-leading + font ascent inside that line box. Native then fits
 * each word's width exactly with textScaleX, so the highlight lands on
 * the visible word. Any failure returns an empty list — the image page
 * still exports; the text layer is an enhancement, never a blocker.
 */
function extractSlideTextRuns(clone, wrapRect, fit) {
  const words = [];
  try {
    const measureCtx = document.createElement('canvas').getContext('2d');
    const walker = document.createTreeWalker(clone, NodeFilter.SHOW_TEXT);
    const seen = new Set();
    let node;
    while ((node = walker.nextNode()) && words.length < 1200) {
      const raw = node.nodeValue || '';
      if (!raw.trim()) continue;
      const parent = node.parentElement;
      if (!parent) continue;
      const style = getComputedStyle(parent);
      if (style.display === 'none' || style.visibility === 'hidden') continue;
      const designSize = parseFloat(style.fontSize) || 16;
      let lineHeight = parseFloat(style.lineHeight);
      if (!lineHeight || Number.isNaN(lineHeight)) lineHeight = designSize * 1.2;
      // Font ascent as a fraction of the design size, from canvas metrics
      // in the element's own font (falls back to a typical 0.8em).
      let ascentRatio = 0.8;
      try {
        measureCtx.font = `${style.fontStyle} ${style.fontWeight} ${designSize}px ${style.fontFamily}`;
        const metrics = measureCtx.measureText('Ag');
        if (metrics.fontBoundingBoxAscent > 0) {
          ascentRatio = Math.min(1.2, Math.max(0.5, metrics.fontBoundingBoxAscent / designSize));
        }
      } catch (error) { /* keep fallback ratio */ }
      const pattern = /\S+/g;
      let match;
      while ((match = pattern.exec(raw)) !== null && words.length < 1200) {
        const range = document.createRange();
        range.setStart(node, match.index);
        range.setEnd(node, match.index + match[0].length);
        const rect = range.getBoundingClientRect();
        if (!(rect.width > 0 && rect.height > 0)) continue;
        // Skip words clipped outside the slide box.
        if (rect.right < wrapRect.left || rect.left > wrapRect.right ||
            rect.bottom < wrapRect.top || rect.top > wrapRect.bottom) continue;
        const size = rect.height * designSize / lineHeight;
        const baseline = (rect.height - size) / 2 + ascentRatio * size;
        const word = {
          t: match[0],
          x: Math.round((rect.left - wrapRect.left) * 100) / 100,
          y: Math.round((rect.top - wrapRect.top) * 100) / 100,
          w: Math.round(rect.width * 100) / 100,
          h: Math.round(rect.height * 100) / 100,
          s: Math.round(size * 100) / 100,
          b: Math.round(baseline * 100) / 100
        };
        if (word.w <= 0 || word.h <= 0 || word.s <= 0) continue;
        const key = `${word.t}|${Math.round(word.x * 2)}|${Math.round(word.y * 2)}`;
        if (seen.has(key)) continue;
        seen.add(key);
        words.push(word);
      }
    }
  } catch (error) {
    return [];
  }
  // Reading order for copy: cluster words into visual lines (tops within
  // half a line height), lines top-to-bottom, words left-to-right. Draw
  // order in the PDF is this order, which is what readers copy in.
  const lines = [];
  for (const word of words) {
    const line = lines.find(entry => Math.abs(entry.top - word.y) < Math.max(2, word.h * 0.5));
    if (line) line.words.push(word);
    else lines.push({ top: word.y, words: [word] });
  }
  lines.sort((a, b) => a.top - b.top);
  const runs = [];
  for (const line of lines) {
    line.words.sort((a, b) => a.x - b.x);
    line.words.forEach((word, index) => {
      // Trailing-space flag: native appends a space after the drawn word
      // (not measured into its width) so copied text keeps word breaks.
      if (index < line.words.length - 1) word.sp = 1;
      runs.push(word);
    });
  }
  return runs.slice(0, 1200);
}

async function captureSlideNative(slide, index, folder, format) {
  await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
  const rect = slide.getBoundingClientRect();
  if (!rect.width || !rect.height) throw new Error(`Slide ${index + 1} is not laid out yet. Please try again.`);
  const requestId = `slide-${index}-${Date.now()}`;
  return await new Promise((resolve, reject) => {
    const timeout = setTimeout(() => { delete captureCallbacks[requestId]; reject(new Error('Timed out while capturing the slide.')); }, 15000);
    captureCallbacks[requestId] = result => {
      clearTimeout(timeout); delete captureCallbacks[requestId];
      if (result === 'OK') resolve(true); else reject(new Error((result || 'Could not save this slide.').replace(/^ERROR:/, '')));
    };
    window.DecksNative.captureSlideImage(requestId, folder, `${index + 1}.${format}`, format, rect.left, rect.top, rect.width, rect.height, window.innerWidth);
  });
}
const captureCallbacks = Object.create(null);

async function captureFullSlideToPdf(slide, index) {
  // Clone the complete slide into a full-screen stage fitted to the viewport so
  // the whole slide is captured — nothing cropped, no header or controls — even
  // when the slide is larger than the viewport or the viewer is zoomed.
  const rect = slide.getBoundingClientRect();
  const scale = zoom / 100;
  const baseWidth = rect.width / scale;
  const baseHeight = rect.height / scale;
  if (!baseWidth || !baseHeight) throw new Error(`Slide ${index + 1} is not laid out yet. Please try again.`);
  const fit = Math.min(window.innerWidth / baseWidth, window.innerHeight / baseHeight);
  const overlay = document.createElement('div');
  overlay.className = 'present-mode';
  overlay.style.zIndex = '60';
  const stageEl = document.createElement('div');
  stageEl.className = 'present-stage';
  const wrap = document.createElement('div');
  wrap.className = 'present-slide';
  wrap.style.width = `${baseWidth * fit}px`;
  wrap.style.height = `${baseHeight * fit}px`;
  const clone = slide.cloneNode(true);
  clone.classList.add('present-slide-inner');
  clone.removeAttribute('id');
  clone.querySelectorAll('[id]').forEach(node => node.removeAttribute('id'));
  clone.style.width = `${baseWidth}px`;
  clone.style.height = `${baseHeight}px`;
  clone.style.margin = '0';
  clone.style.transform = `scale(${fit})`;
  wrap.append(clone);
  stageEl.append(wrap);
  overlay.append(stageEl);
  document.body.append(overlay);
  try {
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    const captureRect = wrap.getBoundingClientRect();
    if (!captureRect.width || !captureRect.height) throw new Error(`Slide ${index + 1} is not laid out yet. Please try again.`);
    // Selectable-text runs for this slide (empty list is fine: image-only page).
    const textRuns = extractSlideTextRuns(clone, captureRect, fit);
    const requestId = `pdf-slide-${index}-${Date.now()}`;
    await new Promise((resolve, reject) => {
      const timeout = setTimeout(() => { delete captureCallbacks[requestId]; reject(new Error('Timed out while capturing the slide.')); }, 15000);
      captureCallbacks[requestId] = result => {
        clearTimeout(timeout); delete captureCallbacks[requestId];
        if (result === 'OK') resolve(true); else reject(new Error((result || 'Could not add this slide to the PDF.').replace(/^ERROR:/, '')));
      };
      window.DecksNative.captureSlideToPdf(requestId, captureRect.left, captureRect.top, captureRect.width, captureRect.height, window.innerWidth, JSON.stringify(textRuns));
    });
  } finally {
    overlay.remove();
  }
}

async function exportSelected() {
  if (isExporting || !selectedSlides.size) return;
  isExporting = true; updateExportSelection();
  const indexes = [...selectedSlides].sort((a,b) => a-b);
  const folder = ( $('document-name').textContent || 'Presentation.pptx').replace(/\.pptx$/i, '').trim() || 'Presentation';
  const isPdf = exportFormat === 'pdf';
  const total = indexes.length;
  let done = 0;
  let cancelled = false;
  const previousTop = slideArea.scrollTop, previousLeft = slideArea.scrollLeft, previousZoom = zoom, previousSlide = currentSlide;
  // Native opaque overlay covers the WebView for the whole export: the
  // capture stage and viewer scrolling happen underneath it, never visible,
  // and the export sheet no longer flickers in and out per slide. The sheet
  // bar mirrors progress for the done/error state shown after overlay closes.
  const overlayShown = nativeExportOverlay('showExportProgress', exportFormat.toUpperCase(), total, slideCount) === true;
  if (overlayShown) $('export-panel').classList.add('hidden');
  setExportProgress('working', 0, total, `Preparing ${exportFormat.toUpperCase()} export…`);
  try {
    if (isPdf) {
      const begin = window.DecksNative.beginPdfExport ? window.DecksNative.beginPdfExport(folder) : 'ERROR:PDF export is not available.';
      if (begin !== 'OK') throw new Error((begin || 'Could not start PDF export.').replace(/^ERROR:/, ''));
    }
    for (let position = 0; position < indexes.length; position++) {
      const index = indexes[position];
      if (nativeExportOverlay('isExportCancelled') === true) { cancelled = true; break; }
      const message = `Exporting ${exportFormat.toUpperCase()} · slide ${index + 1} of ${slideCount}`;
      setExportProgress('working', position + 1, total, message);
      nativeExportOverlay('updateExportProgress', position + 1, total, message);
      await activeViewer.goToSlide(index, {behavior:'instant', block:'start'});
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      let slide = findRenderedSlide(index);
      if (!slide) { await new Promise(resolve => setTimeout(resolve, 120)); slide = findRenderedSlide(index); }
      if (!slide) throw new Error(`Slide ${index + 1} is not available for export.`);
      if (isPdf) {
        await captureFullSlideToPdf(slide, index);
      } else {
        slide.scrollIntoView({behavior:'instant', block:'start'});
        await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
        await captureSlideNative(slide, index, folder, exportFormat);
      }
      done++;
      await new Promise(resolve => setTimeout(resolve, 0));
    }
    if (cancelled) {
      if (isPdf && window.DecksNative.cancelPdfExport) window.DecksNative.cancelPdfExport();
      const message = isPdf
        ? 'Export cancelled. No PDF was saved.'
        : `Export cancelled. ${done} image${done === 1 ? '' : 's'} saved to Downloads/Decks/${folder}/`;
      setExportProgress('error', done, total, message);
      nativeExportOverlay('finishExportProgress', false, message);
    } else {
      if (isPdf) {
        const finish = window.DecksNative.finishPdfExport ? window.DecksNative.finishPdfExport() : 'ERROR:PDF export is not available.';
        if (finish !== 'OK') throw new Error((finish || 'Could not save the PDF.').replace(/^ERROR:/, ''));
      }
      const message = isPdf
        ? `Done — PDF with ${done} full slide${done === 1 ? '' : 's'} and selectable text saved to Downloads/Decks/${folder}.pdf`
        : `Done — ${done} image${done === 1 ? '' : 's'} saved to Downloads/Decks/${folder}/`;
      setExportProgress('done', total, total, message);
      nativeExportOverlay('finishExportProgress', true, message);
    }
  } catch (error) {
    if (isPdf && window.DecksNative.cancelPdfExport) window.DecksNative.cancelPdfExport();
    const message = isPdf
      ? `Export stopped: ${error?.message || 'Unknown error'}. No PDF was saved.`
      : `Export stopped: ${error?.message || 'Unknown error'}. ${done} image${done === 1 ? '' : 's'} saved.`;
    setExportProgress('error', done, total, message);
    nativeExportOverlay('finishExportProgress', false, message);
  } finally {
    const restoreZoom = previousZoom; zoom = 100; container.style.transform = 'scale(1)'; stage.style.width = ''; stage.style.height = ''; applyZoom(restoreZoom, slideArea.getBoundingClientRect().left, slideArea.getBoundingClientRect().top);
    slideArea.scrollLeft = previousLeft; slideArea.scrollTop = previousTop;
    currentSlide = previousSlide;
    if (activeViewer) activeViewer.currentSlide = previousSlide;
    isExporting = false; updateNavigation(); updateExportSelection();
    if (!overlayShown) $('export-panel').classList.remove('hidden');
  }
}
let pinchStartDistance = 0;
let pinchStartZoom = 100;
let pinchLastZoom = 100;
let pinchFrame = 0;
let pendingPinch = null;
const slideViewport = $('slide-area');
function touchDistance(touches) {
  return Math.hypot(touches[0].clientX - touches[1].clientX, touches[0].clientY - touches[1].clientY);
}
slideViewport.addEventListener('touchstart', event => {
  if (event.touches.length === 2) {
    pinchStartDistance = touchDistance(event.touches); pinchStartZoom = zoom; pinchLastZoom = zoom;
  }
}, { passive: true });
slideViewport.addEventListener('touchmove', event => {
  if (event.touches.length !== 2 || !activeViewer || pinchStartDistance <= 0) return;
  event.preventDefault();
  const ratio = touchDistance(event.touches) / pinchStartDistance;
  const nextZoom = Math.max(50, Math.min(250, pinchStartZoom * ratio));
  const focalX = (event.touches[0].clientX + event.touches[1].clientX) / 2;
  const focalY = (event.touches[0].clientY + event.touches[1].clientY) / 2;
  pendingPinch = { nextZoom, focalX, focalY };
  if (!pinchFrame) {
    pinchFrame = requestAnimationFrame(() => {
      pinchFrame = 0;
      if (!pendingPinch) return;
      const update = pendingPinch; pendingPinch = null;
      if (Math.abs(update.nextZoom - zoom) >= 0.35) applyZoom(update.nextZoom, update.focalX, update.focalY);
    });
  }
}, { passive: false });
slideViewport.addEventListener('touchend', event => {
  if (event.touches.length < 2) { pinchStartDistance = 0; }
}, { passive: true });

async function renderRecentFiles() {
  const list = $('recent-files'); if (!list || !window.DecksNative.getRecentDocuments) return;
  let entries = [];
  try { entries = JSON.parse(window.DecksNative.getRecentDocuments() || '[]'); } catch (_) {}
  list.replaceChildren();
  if (!entries.length) {
    const empty = document.createElement('p'); empty.className = 'recent-empty'; empty.textContent = 'Your opened presentations will appear here.'; list.append(empty); return;
  }
  for (const entry of entries) {
    const button = document.createElement('button'); button.type = 'button'; button.className = 'recent-item';
    const icon = document.createElement('span'); icon.className = 'recent-file-icon'; icon.textContent = 'P';
    const detail = document.createElement('span'); detail.className = 'recent-detail';
    const name = document.createElement('strong'); name.textContent = entry.name || 'Presentation.pptx';
    const time = document.createElement('small'); time.textContent = new Date(entry.openedAt).toLocaleString();
    detail.append(name, time); const arrow = document.createElement('span'); arrow.className = 'link-arrow'; arrow.textContent = '›';
    button.append(icon, detail, arrow); button.addEventListener('click', () => window.DecksNative.reopenRecent(entry.uri)); list.append(button);
  }
}

function applyTheme(theme) {
  document.documentElement.dataset.theme = theme;
  document.querySelector('meta[name="color-scheme"]')?.setAttribute('content', theme);
  $('theme-toggle').innerHTML = theme === 'dark' ? '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 2v2m0 16v2M2 12h2m16 0h2M4.93 4.93l1.41 1.41m11.32 11.32 1.41 1.41m0-14.14-1.41 1.41M6.34 17.66l-1.41 1.41"/></svg>' : '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M20.5 14.5A8.5 8.5 0 0 1 9.5 3.5 8.5 8.5 0 1 0 20.5 14.5Z"/></svg>'; 
  $('theme-toggle').setAttribute('aria-label', theme === 'dark' ? 'Switch to light theme' : 'Switch to dark theme');
  $('theme-light').classList.toggle('selected', theme === 'light');
  $('theme-dark').classList.toggle('selected', theme === 'dark');
  $('theme-light').setAttribute('aria-pressed', String(theme === 'light'));
  $('theme-dark').setAttribute('aria-pressed', String(theme === 'dark'));
  window.DecksNative.setTheme(theme);
}

function syncLauncherSetting() {
  let visible = true;
  try {
    if (window.DecksNative.getLauncherVisible) visible = !!window.DecksNative.getLauncherVisible();
  } catch (_) {}
  $('launcher-toggle').checked = visible;
  $('launcher-note').textContent = visible
    ? 'Decks icon is visible on your home screen and app drawer.'
    : 'Decks icon is hidden. Tap a PPTX file to open Decks, then turn this back on here.';
}

function openSettings() {
  syncLauncherSetting();
  $('settings-panel').classList.remove('hidden');
}

$('open-file').addEventListener('click', () => window.DecksNative.openDocument());
$('open-another').addEventListener('click', () => window.DecksNative.openDocument());
$('try-again').addEventListener('click', () => window.DecksNative.openDocument());
$('back-home').addEventListener('click', showHome);
$('previous-slide').addEventListener('click', () => moveSlide(-1));
$('next-slide').addEventListener('click', () => moveSlide(1));
$('zoom-out').addEventListener('click', () => changeZoom(-10));
$('zoom-in').addEventListener('click', () => changeZoom(10));
$('export-open').addEventListener('click', openExportPanel);
$('export-close').addEventListener('click', () => $('export-panel').classList.add('hidden'));
$('export-start').addEventListener('click', exportSelected);
$('select-all').addEventListener('click', () => {
  const select = selectedSlides.size !== slideCount;
  selectedSlides = new Set(select ? Array.from({length:slideCount}, (_,i)=>i) : []);
  [...$('slide-selection').querySelectorAll('.slide-choice')].forEach((button, i) => { button.classList.toggle('selected', select); button.setAttribute('aria-pressed', String(select)); });
  updateExportSelection();
});
document.querySelectorAll('.format-option').forEach(button => button.addEventListener('click', () => {
  exportFormat = button.dataset.format;
  document.querySelectorAll('.format-option').forEach(option => option.classList.toggle('selected', option === button));
  updateExportSelection();
}));
$('theme-toggle').addEventListener('click', () => applyTheme(document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark'));
document.querySelectorAll('[data-open-url]').forEach(button => {
  button.addEventListener('click', () => {
    if (window.DecksNative.openUrl) window.DecksNative.openUrl(button.dataset.openUrl);
  });
});
$('settings-open').addEventListener('click', openSettings);
$('settings-close').addEventListener('click', () => $('settings-panel').classList.add('hidden'));
$('launcher-toggle').addEventListener('change', event => {
  if (window.DecksNative.setLauncherVisible) window.DecksNative.setLauncherVisible(event.target.checked);
  setTimeout(syncLauncherSetting, 60);
});
$('theme-light').addEventListener('click', () => applyTheme('light'));
$('theme-dark').addEventListener('click', () => applyTheme('dark'));
$('present-open').addEventListener('click', enterPresentation);
$('present-exit').addEventListener('click', event => { event.stopPropagation(); exitPresentation(true); });
$('present-prev').addEventListener('click', event => { event.stopPropagation(); movePresent(-1, true); });
$('present-next').addEventListener('click', event => { event.stopPropagation(); movePresent(1, true); });
$('present-mode').addEventListener('click', event => {
  if (!presenting || Date.now() < presentSuppressClickUntil) return;
  const x = event.clientX / Math.max(1, window.innerWidth);
  movePresent(x < 0.5 ? -1 : 1);
});
$('present-mode').addEventListener('touchstart', event => {
  presentTouchX = event.touches.length === 1 ? event.touches[0].clientX : null;
}, { passive: true });
$('present-mode').addEventListener('touchend', event => {
  if (presentTouchX === null || !event.changedTouches.length) return;
  const delta = event.changedTouches[0].clientX - presentTouchX;
  presentTouchX = null;
  if (Math.abs(delta) > 56) { presentSuppressClickUntil = Date.now() + 450; movePresent(delta < 0 ? 1 : -1); }
}, { passive: true });
window.addEventListener('resize', () => { if (presenting) renderPresentSlide(); });
applyTheme(window.DecksNative.getTheme() || 'dark');
renderRecentFiles();

window.Decks = {
  onNativeCaptureResult(requestId, result) { if (captureCallbacks[requestId]) captureCallbacks[requestId](result); },
  onExportOverlayClosed() {
    // Native progress overlay closed after done/error: show the sheet again
    // with its final bar state so the result stays readable.
    if (!viewerScreen.classList.contains('hidden')) $('export-panel').classList.remove('hidden');
  },
  openNativeDocument,
  returnHome: showHome,
  handleBack() {
    if (isExporting) return true;
    if (presenting) { setPresentControls(!presentControlsVisible); return true; }
    if (!$('settings-panel').classList.contains('hidden')) { $('settings-panel').classList.add('hidden'); return true; }
    if (!$('export-panel').classList.contains('hidden')) { $('export-panel').classList.add('hidden'); return true; }
    if (!viewerScreen.classList.contains('hidden')) {
      showHome();
      return true;
    }
    return false;
  }
};
