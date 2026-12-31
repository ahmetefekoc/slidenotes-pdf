const state = {
  quality: 'lossless',
  includeNotes: false,
  pdfA: false,
  maxFileSizeMb: 100,
  jobs: [],
  activePreviewId: null,
};

const els = {
  workspace: document.getElementById('app-workspace'),
  studioLayout: document.getElementById('studio-layout'),
  dropzone: document.getElementById('dropzone'),
  fileInput: document.getElementById('file-input'),
  browseBtn: document.getElementById('browse-btn'),
  sampleBtn: document.getElementById('sample-btn'),
  qualityLossless: document.getElementById('quality-lossless'),
  qualityBalanced: document.getElementById('quality-balanced'),
  optNotes: document.getElementById('opt-notes'),
  optPdfA: document.getElementById('opt-pdfa'),
  jobsSection: document.getElementById('jobs-section'),
  jobsCount: document.getElementById('jobs-count'),
  jobList: document.getElementById('job-list'),
  downloadZipBtn: document.getElementById('download-zip-btn'),
  clearJobsBtn: document.getElementById('clear-jobs-btn'),
  globalAlert: document.getElementById('global-alert'),
  globalAlertText: document.getElementById('global-alert-text'),
  globalAlertClose: document.getElementById('global-alert-close'),
  previewPanel: document.getElementById('preview-panel'),
  previewTitle: document.getElementById('preview-title'),
  previewSubtitle: document.getElementById('preview-subtitle'),
  previewIframe: document.getElementById('preview-iframe'),
  previewNewtab: document.getElementById('preview-newtab'),
  previewDownload: document.getElementById('preview-download'),
  previewClose: document.getElementById('preview-close'),
  engineDot: document.getElementById('engine-dot'),
  engineLabel: document.getElementById('engine-label'),
  footerEngineInfo: document.getElementById('footer-engine-info'),
  maxSizeLabel: document.getElementById('max-size-label'),
  ttlLabel: document.getElementById('ttl-label'),
  themeToggle: document.getElementById('theme-toggle'),
};

// ── Theme Persistence ───────────────────────────────────────────────────────

function applyTheme(theme) {
  document.documentElement.setAttribute('data-theme', theme);
  try {
    localStorage.setItem('slidenotes-pdf-theme', theme);
  } catch {
    // ignore storage restrictions
  }
}

(function initTheme() {
  let saved = null;
  try {
    saved = localStorage.getItem('slidenotes-pdf-theme');
  } catch {
    saved = null;
  }
  const prefersDark = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches;
  applyTheme(saved || (prefersDark ? 'dark' : 'light'));
})();

els.themeToggle.addEventListener('click', () => {
  const current = document.documentElement.getAttribute('data-theme');
  applyTheme(current === 'dark' ? 'light' : 'dark');
});

// ── Utilities ───────────────────────────────────────────────────────────────

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB'];
  const idx = Math.min(units.length - 1, Math.floor(Math.log(bytes) / Math.log(1024)));
  const val = bytes / 1024 ** idx;
  return `${val >= 100 ? Math.round(val) : val.toFixed(val >= 10 ? 1 : 2)} ${units[idx]}`;
}

function formatDuration(ms) {
  if (!Number.isFinite(ms)) return '';
  if (ms < 1000) return `${ms} ms`;
  return `${(ms / 1000).toFixed(1)} sn`;
}

function showAlert(message) {
  els.globalAlertText.textContent = message;
  els.globalAlert.classList.remove('hidden');
}

function hideAlert() {
  els.globalAlert.classList.add('hidden');
}

els.globalAlertClose.addEventListener('click', hideAlert);

// ── Health Check ────────────────────────────────────────────────────────────

async function checkEngineHealth() {
  try {
    const res = await fetch('/api/health');
    const data = await res.json();
    if (data.maxFileSizeMb) {
      state.maxFileSizeMb = data.maxFileSizeMb;
      els.maxSizeLabel.textContent = String(data.maxFileSizeMb);
    }
    if (data.fileTtlMinutes) {
      els.ttlLabel.textContent = String(data.fileTtlMinutes);
    }
    if (data.ready) {
      els.engineDot.className = 'status-dot is-ready';
      els.engineLabel.textContent = 'Motor hazır';
      const shortEngine = (data.engine || 'LibreOffice').split(' ').slice(0, 2).join(' ');
      const fontNote = data.calibriFont && data.calibriFont.includes('Carlito')
        ? ' • Office Metrik Fontlar Aktif'
        : '';
      const verNote = data.appVersion ? ` • v${data.appVersion}` : '';
      els.footerEngineInfo.textContent = `${shortEngine}${fontNote}${verNote}`;
    } else {
      els.engineDot.className = 'status-dot is-error';
      els.engineLabel.textContent = 'Motor çevrimdışı';
      showAlert('LibreOffice dönüştürme motoru şu an erişilemiyor.');
    }
  } catch {
    els.engineDot.className = 'status-dot is-error';
    els.engineLabel.textContent = 'Bağlantı yok';
  }
}

// ── Quality & Export Options ────────────────────────────────────────────────

function setQuality(q) {
  state.quality = q === 'balanced' ? 'balanced' : 'lossless';
  const isLossless = state.quality === 'lossless';
  els.qualityLossless.classList.toggle('is-active', isLossless);
  els.qualityLossless.setAttribute('aria-checked', String(isLossless));
  els.qualityBalanced.classList.toggle('is-active', !isLossless);
  els.qualityBalanced.setAttribute('aria-checked', String(!isLossless));
}

els.qualityLossless.addEventListener('click', () => setQuality('lossless'));
els.qualityBalanced.addEventListener('click', () => setQuality('balanced'));
els.optNotes.addEventListener('change', (e) => { state.includeNotes = e.target.checked; });
els.optPdfA.addEventListener('change', (e) => { state.pdfA = e.target.checked; });

// ── Preview Panel ───────────────────────────────────────────────────────────

function openPreview(job) {
  if (!job || job.status !== 'done') return;
  state.activePreviewId = job.clientId;
  els.studioLayout.classList.add('has-preview');
  els.workspace.classList.add('is-split');
  els.previewPanel.classList.remove('hidden');

  els.previewTitle.textContent = job.pdfName;
  const parts = [];
  if (job.pageCount) parts.push(`${job.pageCount} sayfa`);
  parts.push(formatBytes(job.pdfSize));
  if (job.quality === 'lossless') parts.push('Kayıpsız');
  else parts.push('300 DPI');
  if (job.pdfA) parts.push('PDF/A-2b');
  els.previewSubtitle.textContent = parts.join(' • ');

  els.previewIframe.src = `${job.previewUrl}#view=FitH`;
  els.previewNewtab.href = job.previewUrl;
  els.previewDownload.href = job.downloadUrl;
  els.previewDownload.setAttribute('download', job.pdfName);
  renderJobs();
}

function closePreview() {
  state.activePreviewId = null;
  els.studioLayout.classList.remove('has-preview');
  els.workspace.classList.remove('is-split');
  els.previewPanel.classList.add('hidden');
  els.previewIframe.src = 'about:blank';
  renderJobs();
}

els.previewClose.addEventListener('click', closePreview);
document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && state.activePreviewId) {
    closePreview();
  }
});

// ── Rendering Jobs ──────────────────────────────────────────────────────────

function renderJobs() {
  const count = state.jobs.length;
  els.jobsSection.classList.toggle('hidden', count === 0);
  els.jobsCount.textContent = String(count);

  const completedJobs = state.jobs.filter((j) => j.status === 'done');
  els.downloadZipBtn.classList.toggle('hidden', completedJobs.length < 2);

  els.jobList.innerHTML = '';

  for (const job of state.jobs) {
    const li = document.createElement('li');
    li.className = 'job-item';
    if (state.activePreviewId === job.clientId) {
      li.classList.add('is-selected');
    }

    const top = document.createElement('div');
    top.className = 'job-top';

    const info = document.createElement('div');
    info.className = 'job-info';

    const tag = document.createElement('span');
    tag.className = 'format-tag';
    if (job.status === 'done') {
      tag.classList.add('is-done');
      tag.textContent = 'PDF';
    } else if (job.status === 'error') {
      tag.classList.add('is-error');
      tag.textContent = 'HATA';
    } else {
      tag.textContent = job.extLabel;
    }

    const textWrap = document.createElement('div');
    textWrap.className = 'job-text';

    const nameEl = document.createElement('p');
    nameEl.className = 'job-name';
    nameEl.textContent = job.status === 'done' ? job.pdfName : job.originalName;
    nameEl.title = nameEl.textContent;

    const metaEl = document.createElement('p');
    metaEl.className = 'job-meta';

    if (job.status === 'uploading') {
      metaEl.textContent = `Yükleniyor… %${job.uploadProgress}`;
    } else if (job.status === 'converting') {
      metaEl.textContent = 'LibreOffice ile orijinal düzende PDF oluşturuluyor…';
    } else if (job.status === 'done') {
      const pieces = [];
      if (job.format) pieces.push(`${job.format} → PDF`);
      if (job.pageCount) pieces.push(`${job.pageCount} sayfa`);
      pieces.push(`${formatBytes(job.originalSize)} → ${formatBytes(job.pdfSize)}`);
      if (job.durationMs) pieces.push(formatDuration(job.durationMs));
      metaEl.innerHTML = pieces.map((p) => `<span class="mono">${escapeHtml(p)}</span>`).join('<span>•</span>');
    } else if (job.status === 'error') {
      const errSpan = document.createElement('span');
      errSpan.className = 'job-error-msg';
      errSpan.textContent = job.error || 'Dönüştürme başarısız.';
      metaEl.appendChild(errSpan);
    }

    textWrap.appendChild(nameEl);
    textWrap.appendChild(metaEl);
    info.appendChild(tag);
    info.appendChild(textWrap);

    const actions = document.createElement('div');
    actions.className = 'job-actions';

    if (job.status === 'done') {
      const previewBtn = document.createElement('button');
      previewBtn.type = 'button';
      previewBtn.className = 'btn btn-secondary btn-sm';
      previewBtn.textContent = state.activePreviewId === job.clientId ? 'Önizleniyor' : 'Önizle';
      previewBtn.addEventListener('click', () => openPreview(job));

      const dlLink = document.createElement('a');
      dlLink.className = 'btn btn-primary btn-sm';
      dlLink.href = job.downloadUrl;
      dlLink.setAttribute('download', job.pdfName);
      dlLink.textContent = 'İndir';

      actions.appendChild(previewBtn);
      actions.appendChild(dlLink);
    } else if (job.status === 'error' && job.fileRef) {
      const retryBtn = document.createElement('button');
      retryBtn.type = 'button';
      retryBtn.className = 'btn btn-secondary btn-sm';
      retryBtn.textContent = 'Tekrar Dene';
      retryBtn.addEventListener('click', () => retryJob(job));
      actions.appendChild(retryBtn);
    }

    const removeBtn = document.createElement('button');
    removeBtn.type = 'button';
    removeBtn.className = 'icon-btn icon-btn-sm';
    removeBtn.setAttribute('aria-label', 'Listeden kaldır');
    removeBtn.title = 'Kaldır';
    removeBtn.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>`;
    removeBtn.addEventListener('click', () => {
      if (state.activePreviewId === job.clientId) closePreview();
      state.jobs = state.jobs.filter((j) => j.clientId !== job.clientId);
      renderJobs();
    });
    actions.appendChild(removeBtn);

    top.appendChild(info);
    top.appendChild(actions);
    li.appendChild(top);

    if (job.status === 'uploading' || job.status === 'converting') {
      const track = document.createElement('div');
      track.className = 'progress-track';
      const bar = document.createElement('div');
      bar.className = 'progress-bar';
      if (job.status === 'converting') {
        bar.classList.add('is-indeterminate');
      } else {
        bar.style.width = `${job.uploadProgress}%`;
      }
      track.appendChild(bar);
      li.appendChild(track);
    }

    els.jobList.appendChild(li);
  }
}

function escapeHtml(str) {
  return String(str)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

// ── File Upload & Conversion ────────────────────────────────────────────────

function validateClientFile(file) {
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  if (!['ppt', 'pptx', 'ppsx', 'potx'].includes(ext)) {
    return `"${file.name}" desteklenmiyor. Lütfen .ppt veya .pptx dosyası seçin.`;
  }
  const maxBytes = state.maxFileSizeMb * 1024 * 1024;
  if (file.size > maxBytes) {
    return `"${file.name}" çok büyük (${formatBytes(file.size)}). En fazla ${state.maxFileSizeMb} MB yüklenebilir.`;
  }
  return null;
}

function enqueueFiles(fileList) {
  hideAlert();
  const files = Array.from(fileList || []);
  if (files.length === 0) return;

  for (const file of files) {
    const validationErr = validateClientFile(file);
    if (validationErr) {
      showAlert(validationErr);
      continue;
    }

    const extLabel = (file.name.split('.').pop() || 'PPTX').toUpperCase();
    const job = {
      clientId: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      originalName: file.name,
      extLabel,
      fileRef: file,
      status: 'uploading',
      uploadProgress: 0,
      error: null,
    };

    state.jobs.unshift(job);
    renderJobs();
    runFileConversion(job);
  }
}

function retryJob(job) {
  job.status = 'uploading';
  job.uploadProgress = 0;
  job.error = null;
  renderJobs();
  runFileConversion(job);
}

function runFileConversion(job) {
  const formData = new FormData();
  formData.append('file', job.fileRef);
  formData.append('quality', state.quality);
  formData.append('includeNotes', String(state.includeNotes));
  formData.append('pdfA', String(state.pdfA));

  const xhr = new XMLHttpRequest();
  xhr.open('POST', '/api/convert');

  xhr.upload.addEventListener('progress', (event) => {
    if (!event.lengthComputable) return;
    const pct = Math.min(100, Math.round((event.loaded / event.total) * 100));
    job.uploadProgress = pct;
    if (pct >= 100) {
      job.status = 'converting';
    }
    renderJobs();
  });

  xhr.upload.addEventListener('load', () => {
    if (job.status === 'uploading') {
      job.status = 'converting';
      renderJobs();
    }
  });

  xhr.addEventListener('load', () => {
    let payload = null;
    try {
      payload = JSON.parse(xhr.responseText);
    } catch {
      payload = null;
    }

    if (xhr.status >= 200 && xhr.status < 300 && payload) {
      Object.assign(job, payload, { status: 'done', error: null });
      renderJobs();
      if (!state.activePreviewId) {
        openPreview(job);
      }
    } else {
      job.status = 'error';
      job.error = payload?.error || `Sunucu hatası (HTTP ${xhr.status})`;
      renderJobs();
    }
  });

  xhr.addEventListener('error', () => {
    job.status = 'error';
    job.error = 'Sunucuya bağlanılamadı. Lütfen bağlantınızı kontrol edip tekrar deneyin.';
    renderJobs();
  });

  xhr.send(formData);
}

// ── Sample Deck One-Click Test ──────────────────────────────────────────────

async function convertSampleDeck() {
  hideAlert();
  els.sampleBtn.disabled = true;

  const job = {
    clientId: `sample-${Date.now()}`,
    originalName: 'SlideNotes_Ornek_Sunum.pptx',
    extLabel: 'PPTX',
    fileRef: null,
    status: 'converting',
    uploadProgress: 100,
    error: null,
  };
  state.jobs.unshift(job);
  renderJobs();

  try {
    const res = await fetch('/api/convert-sample', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        quality: state.quality,
        includeNotes: state.includeNotes,
        pdfA: state.pdfA,
      }),
    });
    let data = null;
    try {
      data = await res.json();
    } catch {
      data = null;
    }
    if (!res.ok || !data) {
      throw new Error(data?.error || `Örnek sunum dönüştürülemedi (HTTP ${res.status}).`);
    }
    Object.assign(job, data, { status: 'done', error: null });
    renderJobs();
    openPreview(job);
  } catch (err) {
    job.status = 'error';
    job.error = err.message || 'Örnek sunum dönüştürülemedi.';
    renderJobs();
  } finally {
    els.sampleBtn.disabled = false;
  }
}

// ── Batch ZIP Download ──────────────────────────────────────────────────────

async function downloadAllZip() {
  const ids = state.jobs.filter((j) => j.status === 'done').map((j) => j.id);
  if (ids.length === 0) return;

  els.downloadZipBtn.disabled = true;
  try {
    const res = await fetch('/api/download-zip', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ids }),
    });
    if (!res.ok) {
      const errData = await res.json().catch(() => ({}));
      throw new Error(errData.error || 'ZIP arşivi indirilemedi.');
    }
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'SlideNotes_PDF_Dosyalari.zip';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  } catch (err) {
    showAlert(err.message || 'ZIP indirme sırasında hata oluştu.');
  } finally {
    els.downloadZipBtn.disabled = false;
  }
}

// ── Event Wiring ────────────────────────────────────────────────────────────

els.browseBtn.addEventListener('click', (e) => {
  e.stopPropagation();
  els.fileInput.click();
});

els.sampleBtn.addEventListener('click', (e) => {
  e.stopPropagation();
  convertSampleDeck();
});

els.dropzone.addEventListener('click', () => {
  els.fileInput.click();
});

els.dropzone.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' || e.key === ' ') {
    e.preventDefault();
    els.fileInput.click();
  }
});

els.fileInput.addEventListener('change', (e) => {
  if (e.target.files?.length) {
    enqueueFiles(e.target.files);
    e.target.value = '';
  }
});

['dragenter', 'dragover'].forEach((evName) => {
  els.dropzone.addEventListener(evName, (e) => {
    e.preventDefault();
    e.stopPropagation();
    els.dropzone.classList.add('is-dragover');
  });
});

['dragleave', 'drop'].forEach((evName) => {
  els.dropzone.addEventListener(evName, (e) => {
    e.preventDefault();
    e.stopPropagation();
    els.dropzone.classList.remove('is-dragover');
  });
});

els.dropzone.addEventListener('drop', (e) => {
  if (e.dataTransfer?.files?.length) {
    enqueueFiles(e.dataTransfer.files);
  }
});

// Prevent browser from navigating away if dropped outside dropzone
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => {
  if (!els.dropzone.contains(e.target)) {
    e.preventDefault();
  }
});

els.downloadZipBtn.addEventListener('click', downloadAllZip);

els.clearJobsBtn.addEventListener('click', () => {
  closePreview();
  state.jobs = [];
  renderJobs();
});

checkEngineHealth();
