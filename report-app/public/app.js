'use strict';

/* ------------------------------------------------------------------ */
/* State                                                               */
/* ------------------------------------------------------------------ */

const state = {
  user: null,
  authMode: 'login',
  reportId: null,
  list: [],
  search: '',
  filterUserId: '',
  processDefaults: [],
  report: blankReport(null),
  dirty: false,
  signerTouched: false,
  activeProject: 0,
  activeSection: 'tasks', // 'tasks' | 'pending' | 'next' | 'process'
  infoCollapsed: false,
  showPreview: false,
};

function blankReport(user = (state && state.user)) {
  const defaultName = user ? (user.full_name || user.username || '') : '';
  return {
    report_date: new Date().toISOString().slice(0, 10),
    sender: defaultName,
    recipient: '',
    cc: '',
    group_name: '',
    subject: 'Weekly Report',
    signer: defaultName,
    projects: [],
  };
}

function blankProject(processDefaults) {
  return {
    code: '',
    name: '',
    is_saas: false,
    is_desktop: false,
    is_mobile: false,
    is_rlink: false,
    other_text: '',
    version: '',
    tasks: [],
    pending_tasks: [],
    next_actions: [],
    process_status: (processDefaults || []).map(n => ({ task_name: n, status: '' })),
  };
}

function blankTask() {
  return {
    ma_cv: '', title: '', detail_content: '', detail_docs: '', detail_images: [],
    time_period: '', progress: '', issues: '',
  };
}

function blankPending() {
  return { ma_cv: '', title: '', status_now: '', next_step: '', due_date: '' };
}

/* ------------------------------------------------------------------ */
/* Utils                                                               */
/* ------------------------------------------------------------------ */

const $ = sel => document.querySelector(sel);

function el(tag, attrs = {}, children = []) {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === 'class') node.className = v;
    else if (k === 'text') node.textContent = v;
    else if (k.startsWith('on') && typeof v === 'function') node.addEventListener(k.slice(2), v);
    else if (v === true) node.setAttribute(k, '');
    else if (v !== false && v != null) node.setAttribute(k, v);
  }
  (Array.isArray(children) ? children : [children]).forEach(c => {
    if (c == null) return;
    node.appendChild(typeof c === 'string' ? document.createTextNode(c) : c);
  });
  return node;
}

function toast(msg, kind = '') {
  const t = el('div', { class: 'toast ' + kind, text: msg });
  $('#toast').appendChild(t);
  setTimeout(() => t.remove(), 3200);
}

function markDirty(isDirty = true) {
  state.dirty = isDirty;
  const badge = $('#dirtyBadge');
  if (badge) badge.hidden = !isDirty;
  if (state.showPreview) renderPreview();
}

async function api(url, opts = {}) {
  const res = await fetch(url, {
    headers: { 'Content-Type': 'application/json' },
    ...opts,
  });
  if (!res.ok) {
    let msg = `HTTP ${res.status}`;
    try { const j = await res.json(); if (j.error) msg = j.error; } catch (_) { /* ignore */ }
    if (res.status === 401 && !url.startsWith('/api/auth/')) {
      setAuthenticatedUser(null);
    }
    throw new Error(msg);
  }
  return res.status === 204 ? null : res.json();
}

function fmtDate(iso) {
  if (!iso) return '';
  const [y, m, d] = String(iso).slice(0, 10).split('-');
  return `${d}/${m}/${y}`;
}

/* ------------------------------------------------------------------ */
/* Image -> PNG + Gzipped 24-bit BMP (for Word Paint.Picture OLE)      */
/* ------------------------------------------------------------------ */

function bytesToBase64(bytes) {
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

function imageDataToBmp24(imgData) {
  const { width: w, height: h, data } = imgData;
  const rowStride = Math.ceil((w * 3) / 4) * 4;
  const pixelSize = rowStride * h;
  const buf = new Uint8Array(54 + pixelSize);
  const view = new DataView(buf.buffer);

  // BITMAPFILEHEADER (14 bytes)
  buf[0] = 0x42; buf[1] = 0x4D; // 'BM'
  view.setUint32(2, 54 + pixelSize, true);
  view.setUint32(10, 54, true);

  // BITMAPINFOHEADER (40 bytes)
  view.setUint32(14, 40, true);
  view.setInt32(18, w, true);
  view.setInt32(22, h, true); // bottom-up
  view.setUint16(26, 1, true);
  view.setUint16(28, 24, true);
  view.setUint32(34, pixelSize, true);
  view.setInt32(38, 3780, true); // 96 DPI
  view.setInt32(42, 3780, true);

  for (let y = 0; y < h; y++) {
    const srcRow = (h - 1 - y) * w * 4;
    const dstRow = 54 + y * rowStride;
    for (let x = 0; x < w; x++) {
      const si = srcRow + x * 4;
      const di = dstRow + x * 3;
      buf[di] = data[si + 2];     // B
      buf[di + 1] = data[si + 1]; // G
      buf[di + 2] = data[si];     // R
    }
  }
  return buf;
}

async function gzipBytes(bytes) {
  const cs = new CompressionStream('gzip');
  const writer = cs.writable.getWriter();
  writer.write(bytes);
  writer.close();
  const ab = await new Response(cs.readable).arrayBuffer();
  return new Uint8Array(ab);
}

async function encodeImageForPaintOle(file) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((resolve, reject) => {
      const im = new Image();
      im.onload = () => resolve(im);
      im.onerror = () => reject(new Error('Không đọc được file ảnh'));
      im.src = url;
    });
    const maxW = 1000;
    const scale = img.width > maxW ? maxW / img.width : 1;
    const w = Math.max(1, Math.round(img.width * scale));
    const h = Math.max(1, Math.round(img.height * scale));

    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(img, 0, 0, w, h);

    const pngDataUrl = canvas.toDataURL('image/png');
    const png_b64 = pngDataUrl.split(',')[1];
    const bmpBytes = imageDataToBmp24(ctx.getImageData(0, 0, w, h));
    const gzBytes = await gzipBytes(bmpBytes);

    return {
      name: file.name || 'image.png',
      width: w,
      height: h,
      png_b64,
      bmp_gz_b64: bytesToBase64(gzBytes),
    };
  } finally {
    URL.revokeObjectURL(url);
  }
}

/* ------------------------------------------------------------------ */
/* Voice-to-Text (Web Speech API)                                      */
/* ------------------------------------------------------------------ */

const SpeechRec = window.SpeechRecognition || window.webkitSpeechRecognition;
const voice = { rec: null, btn: null, target: null, banner: null };

function showVoiceBanner(text) {
  if (!voice.banner) {
    voice.banner = el('div', { class: 'voice-interim' }, [
      el('span', { class: 'dot-rec' }),
      el('span', { class: 'txt', text: '' }),
    ]);
    document.body.appendChild(voice.banner);
  }
  voice.banner.querySelector('.txt').textContent = text || 'Đang nghe…';
}

function hideVoiceBanner() {
  if (voice.banner) {
    voice.banner.remove();
    voice.banner = null;
  }
}

function stopVoice() {
  if (voice.rec) {
    try { voice.rec.stop(); } catch (_) { /* ignore */ }
  }
  if (voice.btn) {
    voice.btn.classList.remove('recording');
    voice.btn.textContent = '🎙️';
    voice.btn.title = 'Nhập bằng giọng nói';
  }
  voice.rec = null;
  voice.btn = null;
  voice.target = null;
  hideVoiceBanner();
}

function insertTranscript(target, rawText) {
  let text = rawText.trim();
  if (!text) return;

  if (target.tagName === 'TEXTAREA') {
    text = text.replace(/\s*\bxuống dòng\b\s*/gi, '\n');
  }

  const start = typeof target.selectionStart === 'number' ? target.selectionStart : target.value.length;
  const end = typeof target.selectionEnd === 'number' ? target.selectionEnd : target.value.length;
  const before = target.value.slice(0, start);
  const after = target.value.slice(end);

  const needsSpace = before.length > 0 && !/[\s\n]$/.test(before) && !text.startsWith('\n');
  const inserted = (needsSpace ? ' ' : '') + text;

  target.value = before + inserted + after;
  const caret = before.length + inserted.length;
  target.focus();
  if (typeof target.setSelectionRange === 'function') {
    target.setSelectionRange(caret, caret);
  }
  target.dispatchEvent(new Event('input', { bubbles: true }));
}

function toggleVoice(target, btn) {
  if (!SpeechRec) {
    toast('Trình duyệt chưa hỗ trợ giọng nói (hãy dùng Chrome hoặc Edge)', 'err');
    return;
  }
  if (voice.target === target) {
    stopVoice();
    return;
  }
  stopVoice();

  const rec = new SpeechRec();
  const langEl = $('#speechLang');
  rec.lang = (langEl && langEl.value) || 'vi-VN';
  rec.continuous = true;
  rec.interimResults = true;

  voice.rec = rec;
  voice.btn = btn;
  voice.target = target;

  btn.classList.add('recording');
  btn.textContent = '● Dừng';
  btn.title = 'Bấm để dừng ghi âm';
  showVoiceBanner('Đang nghe…');

  rec.onresult = event => {
    let interim = '';
    for (let i = event.resultIndex; i < event.results.length; i++) {
      const res = event.results[i];
      const transcript = res[0] ? res[0].transcript : '';
      if (res.isFinal) insertTranscript(target, transcript);
      else interim += transcript;
    }
    if (voice.rec === rec) showVoiceBanner(interim.trim() || 'Đang nghe…');
  };

  rec.onerror = event => {
    if (event.error === 'no-speech') return;
    const map = {
      'not-allowed': 'Vui lòng cấp quyền Micro cho trình duyệt',
      'service-not-allowed': 'Trình duyệt chặn dịch vụ nhận diện giọng nói',
      'network': 'Lỗi mạng khi nhận diện giọng nói',
      'audio-capture': 'Không tìm thấy thiết bị Micro',
    };
    if (event.error !== 'aborted') {
      toast(map[event.error] || `Lỗi giọng nói: ${event.error}`, 'err');
    }
    if (voice.rec === rec) stopVoice();
  };

  rec.onend = () => {
    if (voice.rec === rec) stopVoice();
  };

  try {
    rec.start();
  } catch (e) {
    toast('Không khởi động được Micro: ' + e.message, 'err');
    stopVoice();
  }
}

function micButton(target) {
  const btn = el('button', {
    type: 'button',
    class: 'mic-btn',
    title: SpeechRec ? 'Nhập bằng giọng nói' : 'Trình duyệt không hỗ trợ giọng nói',
    onclick: e => {
      e.preventDefault();
      toggleVoice(target, btn);
    },
  }, '🎙️');
  if (!SpeechRec) btn.disabled = true;
  return btn;
}

/* ------------------------------------------------------------------ */
/* List                                                                */
/* ------------------------------------------------------------------ */

async function loadList() {
  const rows = await api('/api/reports');
  state.list = rows;
  renderList();
}

function renderList() {
  const box = $('#reportList');
  box.innerHTML = '';
  const q = state.search.trim().toLowerCase();
  const filtered = state.list.filter(r => {
    if (state.filterUserId === 'unassigned' && r.user_id != null) return false;
    if (state.filterUserId && state.filterUserId !== 'unassigned' && String(r.user_id) !== state.filterUserId) return false;
    if (!q) return true;
    return `${r.report_date_display} ${r.sender} ${r.subject} ${r.group_name} ${r.owner_username || ''} ${r.owner_name || ''}`.toLowerCase().includes(q);
  });

  if (!filtered.length) {
    box.appendChild(el('div', {
      class: 'empty',
      text: state.list.length ? 'Không tìm thấy báo cáo phù hợp.' : 'Chưa có báo cáo nào. Bấm "+ Tạo mới" để bắt đầu.',
    }));
    return;
  }
  filtered.forEach(r => {
    const ownerTag = (state.user && state.user.role === 'admin')
      ? (r.owner_username ? ` • @${r.owner_username}` : ' • (Chưa gán)')
      : '';
    const item = el('div', {
      class: 'report-item' + (String(r.id) === String(state.reportId) ? ' active' : ''),
      onclick: () => openReport(r.id),
    }, [
      el('div', { class: 't', text: `${r.report_date_display} — ${r.subject || 'Weekly Report'}` }),
      el('div', { class: 'm', text: `${r.sender || '(Chưa có người gửi)'} • ${r.project_count} dự án${ownerTag}` }),
    ]);
    box.appendChild(item);
  });
}

/* ------------------------------------------------------------------ */
/* Editor: header fields                                               */
/* ------------------------------------------------------------------ */

const HEADER_FIELDS = ['report_date', 'sender', 'recipient', 'cc', 'group_name', 'subject', 'signer'];

function updateInfoSummary() {
  const box = $('#infoSummaryText');
  if (!box) return;
  const r = state.report;
  box.innerHTML = '';
  box.appendChild(el('span', { text: 'Thông tin chung' }));
  if (r.report_date) box.appendChild(el('span', { class: 'info-pill', text: fmtDate(r.report_date) }));
  if (r.sender || r.recipient) {
    box.appendChild(el('span', { class: 'info-pill', text: `${r.sender || '...'} → ${r.recipient || '...'}` }));
  }
  if (r.group_name) box.appendChild(el('span', { class: 'info-pill', text: r.group_name }));
}

function bindHeaderFields() {
  HEADER_FIELDS.forEach(f => {
    const input = document.getElementById(f);
    if (!input) return;
    input.value = state.report[f] || '';
    input.oninput = () => {
      state.report[f] = input.value;
      if (f === 'signer') {
        state.signerTouched = true;
      } else if (f === 'sender' && !state.signerTouched) {
        state.report.signer = input.value;
        const signerEl = document.getElementById('signer');
        if (signerEl) signerEl.value = input.value;
      }
      updateInfoSummary();
      markDirty(true);
    };
  });
  updateInfoSummary();
}

/* ------------------------------------------------------------------ */
/* Editor: tabbed project workspace                                    */
/* ------------------------------------------------------------------ */

function renderProjects() {
  const root = $('#projectsWorkspace');
  root.innerHTML = '';

  const projects = state.report.projects;
  if (state.activeProject >= projects.length) {
    state.activeProject = Math.max(0, projects.length - 1);
  }

  // Project Tabs Bar
  const tabsBar = el('div', { class: 'proj-tabs-bar' });
  projects.forEach((p, idx) => {
    const label = p.code || `Dự án ${idx + 1}`;
    const tab = el('button', {
      type: 'button',
      class: 'proj-tab' + (idx === state.activeProject ? ' active' : ''),
      onclick: () => { state.activeProject = idx; renderProjects(); },
    }, [
      el('span', { text: label }),
      el('span', { class: 'count', text: String(p.tasks.length) }),
    ]);
    tabsBar.appendChild(tab);
  });
  tabsBar.appendChild(el('button', {
    type: 'button',
    class: 'sm ghost',
    onclick: addProject,
  }, '+ Thêm dự án'));
  root.appendChild(tabsBar);

  if (!projects.length) {
    root.appendChild(el('div', {
      class: 'empty',
      text: 'Chưa có dự án nào. Bấm "+ Thêm dự án" để bắt đầu nhập công việc.',
    }));
    if (state.showPreview) renderPreview();
    return;
  }

  const pi = state.activeProject;
  const p = projects[pi];

  // Active Project Metadata Card
  const metaCard = el('section', { class: 'proj-meta-card' }, [
    el('div', { class: 'proj-meta-top' }, [
      el('span', { class: 'title', text: p.code ? `${p.code}${p.name ? ' — ' + p.name : ''}` : `Dự án ${pi + 1}` }),
      el('button', { class: 'sm', onclick: () => moveProject(pi, -1), disabled: pi === 0, title: 'Chuyển sang trái' }, '←'),
      el('button', { class: 'sm', onclick: () => moveProject(pi, 1), disabled: pi === projects.length - 1, title: 'Chuyển sang phải' }, '→'),
      el('button', { class: 'sm danger', onclick: () => removeProject(pi), title: 'Xóa dự án này' }, 'Xóa dự án'),
    ]),
    el('div', { class: 'grid c2' }, [
      field('Mã dự án / Project code', p.code, v => { p.code = v; refreshActiveProjectTab(pi); }, { placeholder: 'DA-01' }),
      field('Tên dự án', p.name, v => { p.name = v; refreshActiveProjectTab(pi); }, { placeholder: 'Dự án 1' }),
    ]),
    el('div', { class: 'platform-row' }, [
      checkbox('SaaS', p.is_saas, v => p.is_saas = v),
      checkbox('Desktop app', p.is_desktop, v => p.is_desktop = v),
      checkbox('Mobile', p.is_mobile, v => p.is_mobile = v),
      checkbox('R-Link', p.is_rlink, v => p.is_rlink = v),
      field('Other', p.other_text, v => p.other_text = v, { placeholder: 'Khác…', voice: false }),
      field('Version', p.version, v => p.version = v, { placeholder: '1.0.0', voice: false }),
    ]),
  ]);
  root.appendChild(metaCard);

  // Section Pills inside active project
  const sections = [
    { id: 'tasks', label: `Công việc (${p.tasks.length})`, addLabel: '+ Thêm công việc', onAdd: () => { p.tasks.push(blankTask()); markDirty(true); renderProjects(); } },
    { id: 'pending', label: `Pending (${p.pending_tasks.length})`, addLabel: '+ Thêm Pending', onAdd: () => { p.pending_tasks.push(blankPending()); markDirty(true); renderProjects(); } },
    { id: 'next', label: `Next Actions (${p.next_actions.length})`, addLabel: '+ Thêm hành động', onAdd: () => { p.next_actions.push({ content: '' }); markDirty(true); renderProjects(); } },
    { id: 'process', label: `Process (${p.process_status.length})`, addLabel: '+ Thêm dòng', onAdd: () => { p.process_status.push({ task_name: 'Mục mới', status: '' }); markDirty(true); renderProjects(); } },
  ];

  const activeSecObj = sections.find(s => s.id === state.activeSection) || sections[0];
  const pillsBar = el('div', { class: 'section-pills' });
  sections.forEach(s => {
    pillsBar.appendChild(el('button', {
      type: 'button',
      class: 'sec-pill' + (s.id === state.activeSection ? ' active' : ''),
      onclick: () => { state.activeSection = s.id; renderProjects(); },
    }, s.label));
  });
  pillsBar.appendChild(el('span', { class: 'spacer' }));
  pillsBar.appendChild(el('button', {
    type: 'button',
    class: 'sm primary',
    onclick: activeSecObj.onAdd,
  }, activeSecObj.addLabel));
  root.appendChild(pillsBar);

  // Section Content
  const contentBox = el('div', {});
  if (state.activeSection === 'tasks') {
    if (!p.tasks.length) {
      contentBox.appendChild(el('div', { class: 'empty', text: 'Chưa có công việc nào. Bấm "+ Thêm công việc" để nhập.' }));
    } else {
      p.tasks.forEach((t, ti) => contentBox.appendChild(renderTask(t, pi, ti)));
    }
  } else if (state.activeSection === 'pending') {
    if (!p.pending_tasks.length) {
      contentBox.appendChild(el('div', { class: 'empty', text: 'Không có công việc tồn đọng.' }));
    } else {
      p.pending_tasks.forEach((t, ti) => contentBox.appendChild(renderPending(t, pi, ti)));
    }
  } else if (state.activeSection === 'next') {
    if (!p.next_actions.length) {
      p.next_actions.push({ content: '' });
    }
    p.next_actions.forEach((a, ai) => {
      const ta = el('textarea', {
        rows: 2,
        placeholder: 'Nội dung hành động tiếp theo…',
        oninput: e => { a.content = e.target.value; markDirty(true); },
      }, a.content || '');
      contentBox.appendChild(el('div', { class: 'row-card next-card' }, [
        el('div', { class: 'row-top' }, [
          el('span', { class: 'badge', text: `Hành động #${ai + 1}` }),
          el('span', { class: 'spacer' }),
          micButton(ta),
          el('button', { class: 'sm danger', onclick: () => { p.next_actions.splice(ai, 1); markDirty(true); renderProjects(); } }, 'Xóa'),
        ]),
        ta,
      ]));
    });
  } else if (state.activeSection === 'process') {
    if (!p.process_status.length) {
      p.process_status = (state.processDefaults || []).map(n => ({ task_name: n, status: '' }));
    }
    const procList = el('div', { class: 'proc-list' });
    p.process_status.forEach((ps, si) => {
      const lineCount = Math.max(1, (ps.task_name || '').split(/\r?\n/).length);
      const nameInput = el('textarea', {
        class: 'proc-name',
        rows: Math.min(4, lineCount),
        placeholder: 'Tên công việc…',
        oninput: e => { ps.task_name = e.target.value; markDirty(true); },
      });
      nameInput.value = ps.task_name || '';

      procList.appendChild(el('div', { class: 'proc-row' }, [
        nameInput,
        el('input', {
          type: 'text',
          list: 'processStatusOptions',
          placeholder: 'Trạng thái…',
          value: ps.status || '',
          oninput: e => { ps.status = e.target.value; markDirty(true); },
        }),
        el('button', {
          class: 'sm danger',
          title: 'Xóa dòng',
          onclick: () => { p.process_status.splice(si, 1); markDirty(true); renderProjects(); },
        }, '×'),
      ]));
    });
    contentBox.appendChild(procList);
  }
  root.appendChild(contentBox);

  if (state.showPreview) renderPreview();
}

function refreshActiveProjectTab(pi) {
  const p = state.report.projects[pi];
  const titleEl = document.querySelector('.proj-meta-top .title');
  if (titleEl) {
    titleEl.textContent = p.code ? `${p.code}${p.name ? ' — ' + p.name : ''}` : `Dự án ${pi + 1}`;
  }
  const tabEls = document.querySelectorAll('.proj-tab');
  if (tabEls[pi] && tabEls[pi].firstChild) {
    tabEls[pi].firstChild.textContent = p.code || `Dự án ${pi + 1}`;
  }
}

function moveItem(arr, index, delta) {
  const j = index + delta;
  if (j < 0 || j >= arr.length) return;
  [arr[index], arr[j]] = [arr[j], arr[index]];
  markDirty(true);
  renderProjects();
}

function renderTask(t, pi, ti) {
  const tasks = state.report.projects[pi].tasks;
  if (!Array.isArray(t.detail_images)) t.detail_images = [];

  async function addFiles(files) {
    const imgs = [...files].filter(f => f && f.type && f.type.startsWith('image/'));
    if (!imgs.length) return;
    try {
      for (const f of imgs) {
        const encoded = await encodeImageForPaintOle(f);
        t.detail_images.push(encoded);
      }
      markDirty(true);
      renderProjects();
      toast(`Đã thêm ${imgs.length} hình ảnh (Paint OLE)`, 'ok');
    } catch (err) {
      toast(err.message, 'err');
    }
  }

  const docsField = area('Tài liệu', t.detail_docs, v => t.detail_docs = v, 'Đường dẫn, tên tài liệu hoặc dán ảnh (Ctrl+V)', 3);
  const docsTa = docsField.querySelector('textarea');
  if (docsTa) {
    docsTa.addEventListener('paste', e => {
      const items = e.clipboardData && e.clipboardData.items;
      if (!items) return;
      const files = [];
      for (const it of items) {
        if (it.type && it.type.startsWith('image/')) {
          const f = it.getAsFile();
          if (f) files.push(f);
        }
      }
      if (files.length) {
        e.preventDefault();
        addFiles(files);
      }
    });
  }

  const fileInput = el('input', {
    type: 'file',
    accept: 'image/*',
    multiple: true,
    style: 'display:none',
    onchange: e => {
      if (e.target.files && e.target.files.length) addFiles(e.target.files);
      e.target.value = '';
    },
  });

  const imgGrid = el('div', { class: 'doc-img-grid' });
  t.detail_images.forEach((im, ii) => {
    imgGrid.appendChild(el('div', { class: 'doc-img-item' }, [
      el('img', { src: `data:image/png;base64,${im.png_b64}`, alt: im.name || 'image' }),
      el('span', { class: 'img-tag', text: im.name || `Ảnh #${ii + 1}` }),
      el('button', {
        type: 'button',
        class: 'doc-img-del',
        title: 'Xóa ảnh',
        onclick: () => { t.detail_images.splice(ii, 1); markDirty(true); renderProjects(); },
      }, '×'),
    ]));
  });

  const docsWrap = el('div', {}, [
    docsField,
    el('div', { class: 'doc-img-bar' }, [
      fileInput,
      el('button', {
        type: 'button',
        class: 'sm ghost',
        onclick: () => fileInput.click(),
      }, '🖼 Đính kèm ảnh (mở bằng Paint)'),
    ]),
    t.detail_images.length ? imgGrid : null,
  ]);

  const progressNum = String(t.progress || '').replace(/\D+/g, '');
  const progressInput = el('input', {
    type: 'number',
    min: '0',
    max: '100',
    step: '1',
    inputmode: 'numeric',
    placeholder: '0 - 100',
    value: progressNum,
    oninput: () => {
      const digits = progressInput.value.replace(/\D+/g, '');
      const num = digits === '' ? '' : String(Math.min(100, Number(digits)));
      if (progressInput.value !== num) progressInput.value = num;
      t.progress = num === '' ? '' : `${num}%`;
      progressChips.querySelectorAll('.progress-chip').forEach(b => b.classList.toggle('active', b.textContent === t.progress));
      markDirty(true);
    },
  });
  const progressField = el('div', { class: 'field' }, [
    el('div', { class: 'field-head' }, [el('label', { text: 'Tiến độ (%)' })]),
    el('div', { class: 'progress-input-box' }, [
      progressInput,
      el('span', { class: 'progress-suffix', text: '%' }),
    ]),
  ]);
  const progressChips = el('div', { class: 'progress-chips' }, ['25%', '50%', '75%', '100%'].map(pct =>
    el('button', {
      type: 'button',
      class: 'progress-chip' + (t.progress === pct ? ' active' : ''),
      onclick: () => {
        t.progress = pct;
        progressInput.value = pct.replace('%', '');
        progressChips.querySelectorAll('.progress-chip').forEach(b => b.classList.toggle('active', b.textContent === pct));
        markDirty(true);
      },
    }, pct),
  ));
  const progressWrap = el('div', { class: 'progress-wrap' }, [progressField, progressChips]);

  return el('div', { class: 'row-card' }, [
    el('div', { class: 'row-top' }, [
      el('span', { class: 'badge', text: `CV #${ti + 1}` }),
      el('span', { class: 'spacer' }),
      el('button', { class: 'sm', title: 'Lên', disabled: ti === 0, onclick: () => moveItem(tasks, ti, -1) }, '↑'),
      el('button', { class: 'sm', title: 'Xuống', disabled: ti === tasks.length - 1, onclick: () => moveItem(tasks, ti, 1) }, '↓'),
      el('button', {
        class: 'sm',
        title: 'Nhân bản công việc này',
        onclick: () => {
          tasks.splice(ti + 1, 0, { ...t, detail_images: (t.detail_images || []).map(x => ({ ...x })) });
          markDirty(true);
          renderProjects();
        },
      }, '⧉'),
      el('button', { class: 'sm danger', onclick: () => { tasks.splice(ti, 1); markDirty(true); renderProjects(); } }, 'Xóa'),
    ]),
    el('div', { class: 'grid', style: 'grid-template-columns:120px 1fr' }, [
      field('Mã CV', t.ma_cv, v => t.ma_cv = v, { voice: false }),
      field('Công việc', t.title, v => t.title = v, { placeholder: 'Tên công việc' }),
    ]),
    el('div', { class: 'grid c2', style: 'margin-top:10px' }, [
      area('Chi tiết công việc', t.detail_content, v => t.detail_content = v, 'Nhập chi tiết công việc…', 3),
      docsWrap,
    ]),
    el('div', { class: 'grid', style: 'margin-top:10px;grid-template-columns:1fr 1fr 2fr;align-items:start' }, [
      field('Thời gian thực hiện', t.time_period, v => t.time_period = v, { placeholder: 'DD/MM/YYYY', voice: false }),
      progressWrap,
      field('Vấn đề cần hỗ trợ', t.issues, v => t.issues = v, { placeholder: 'Nếu có' }),
    ]),
  ]);
}

function renderPending(t, pi, ti) {
  const pending = state.report.projects[pi].pending_tasks;
  return el('div', { class: 'row-card pending-card' }, [
    el('div', { class: 'row-top' }, [
      el('span', { class: 'badge', text: `Pending #${ti + 1}` }),
      el('span', { class: 'spacer' }),
      el('button', { class: 'sm', title: 'Lên', disabled: ti === 0, onclick: () => moveItem(pending, ti, -1) }, '↑'),
      el('button', { class: 'sm', title: 'Xuống', disabled: ti === pending.length - 1, onclick: () => moveItem(pending, ti, 1) }, '↓'),
      el('button', { class: 'sm danger', onclick: () => { pending.splice(ti, 1); markDirty(true); renderProjects(); } }, 'Xóa'),
    ]),
    el('div', { class: 'grid', style: 'grid-template-columns:120px 1fr' }, [
      field('Mã CV', t.ma_cv, v => t.ma_cv = v, { voice: false }),
      field('Công việc', t.title, v => t.title = v, { placeholder: 'Tên công việc' }),
    ]),
    el('div', { class: 'grid c2', style: 'margin-top:10px' }, [
      area('Hiện trạng công việc', t.status_now, v => t.status_now = v, '', 2),
      area('Bước tiếp theo', t.next_step, v => t.next_step = v, '', 2),
    ]),
    el('div', { class: 'grid', style: 'margin-top:10px;grid-template-columns:1fr 1fr' }, [
      field('Thời gian kết thúc theo yêu cầu', t.due_date, v => t.due_date = v, { placeholder: 'DD/MM/YYYY', voice: false }),
    ]),
  ]);
}

/* ------------------------------------------------------------------ */
/* Live Print Preview                                                  */
/* ------------------------------------------------------------------ */

function renderPreview() {
  const pane = $('#previewPane');
  if (!pane || !state.showPreview) return;
  const r = state.report;
  pane.innerHTML = '';

  const sheet = el('div', { class: 'paper-sheet' });
  sheet.appendChild(el('div', { class: 'paper-info' }, [
    el('div', {}, [
      el('div', {}, [el('strong', { text: 'Ngày/Date: ' }), fmtDate(r.report_date)]),
      el('div', {}, [el('strong', { text: 'Người nhận/To: ' }), r.recipient || '']),
      el('div', {}, [el('strong', { text: 'Đồng gửi/Cc: ' }), r.cc || '']),
    ]),
    el('div', {}, [
      el('div', {}, [el('strong', { text: 'Người gửi/From: ' }), r.sender || '']),
      el('div', {}, [el('strong', { text: 'Nhóm/Group: ' }), r.group_name || '']),
      el('div', {}, [el('strong', { text: 'Về việc/Subject: ' }), r.subject || '']),
    ]),
  ]));

  (r.projects || []).forEach(p => {
    const hasOther = !!(p.other_text && p.other_text.trim());
    const platformItems = [
      `${p.is_saas ? '☑' : '☐'} SaaS`,
      `${p.is_desktop ? '☑' : '☐'} Desktop app`,
      `${p.is_mobile ? '☑' : '☐'} Mobile`,
      `${p.is_rlink ? '☑' : '☐'} R-Link`,
      `${hasOther ? '☑' : '☐'} Other: ${p.other_text || ''}`,
    ];

    const tbl = el('table', { class: 'paper-table' });
    tbl.appendChild(el('tr', {}, [
      el('th', { colspan: '3', style: 'white-space:normal' }, `Project name: ${p.code || ''} ${p.name || ''}`),
      el('th', { colspan: '2', style: 'white-space:normal' }, el('div', { class: 'paper-platforms' }, platformItems.map(txt => el('span', { text: txt })))),
      el('th', {}, `Version: ${p.version || ''}`),
    ]));
    tbl.appendChild(el('tr', {}, [
      el('th', { style: 'width:48px' }, 'Mã CV'),
      el('th', { style: 'width:26%' }, 'Công việc'),
      el('th', {}, 'Chi tiết công việc'),
      el('th', { style: 'width:76px' }, 'Thời gian'),
      el('th', { style: 'width:58px' }, 'Tiến độ'),
      el('th', { style: 'width:18%' }, 'Vấn đề'),
    ]));
    tbl.appendChild(el('tr', {}, [el('td', { colspan: '6', class: 'paper-sec', text: 'Công việc' })]));

    const tasks = p.tasks.length ? p.tasks : [blankTask()];
    tasks.forEach(t => {
      const detail = el('td', {});
      if (t.detail_content) {
        detail.appendChild(el('div', {}, [el('strong', { text: 'Nội dung:' })]));
        t.detail_content.split(/\r?\n/).forEach(line => {
          detail.appendChild(el('div', { text: line }));
        });
      }
      detail.appendChild(el('div', {}, [el('strong', { text: 'Tài liệu:' })]));
      if (t.detail_docs) detail.appendChild(el('div', { text: t.detail_docs }));
      if (Array.isArray(t.detail_images)) {
        t.detail_images.forEach(im => {
          if (im && im.png_b64) {
            detail.appendChild(el('img', {
              src: `data:image/png;base64,${im.png_b64}`,
              style: 'max-width:140px;max-height:90px;display:block;margin-top:4px;border:1px solid #cbd5e1',
            }));
          }
        });
      }

      tbl.appendChild(el('tr', {}, [
        el('td', { text: t.ma_cv || '' }),
        el('td', { text: t.title || '' }),
        detail,
        el('td', { text: t.time_period || '' }),
        el('td', { text: t.progress || '' }),
        el('td', { text: t.issues || '' }),
      ]));
    });

    sheet.appendChild(tbl);
  });

  sheet.appendChild(el('div', { class: 'paper-footer' }, [
    el('span', { text: 'Ref: MDS.PED.WI27-FM01 v1.2' }),
    el('span', { text: 'CONFIDENTIAL' }),
    el('span', { text: `Ký tên: ${r.signer || ''}` }),
  ]));

  pane.appendChild(sheet);
}

/* ------------------------------------------------------------------ */
/* Small form builders                                                 */
/* ------------------------------------------------------------------ */

function field(labelText, value, onChange, opts = {}) {
  const input = el('input', {
    type: 'text',
    value: value || '',
    placeholder: opts.placeholder || '',
    list: opts.list || null,
    oninput: e => { onChange(e.target.value); markDirty(true); },
  });
  const head = el('div', { class: 'field-head' }, [
    el('label', { text: labelText }),
    opts.voice !== false ? micButton(input) : null,
  ]);
  return el('div', { class: 'field' }, [head, input]);
}

function area(labelText, value, onChange, placeholder = '', rows = 3) {
  const ta = el('textarea', {
    rows,
    placeholder,
    oninput: e => { onChange(e.target.value); markDirty(true); },
  });
  ta.value = value || '';
  const head = el('div', { class: 'field-head' }, [
    el('label', { text: labelText }),
    micButton(ta),
  ]);
  return el('div', { class: 'field' }, [head, ta]);
}

function checkbox(labelText, checked, onChange) {
  const cb = el('input', {
    type: 'checkbox',
    onchange: e => { onChange(e.target.checked); markDirty(true); },
  });
  cb.checked = !!checked;
  return el('label', { class: 'checkbox' }, [cb, labelText]);
}

/* ------------------------------------------------------------------ */
/* Project operations                                                  */
/* ------------------------------------------------------------------ */

function addProject() {
  state.report.projects.push(blankProject(state.processDefaults));
  state.activeProject = state.report.projects.length - 1;
  state.activeSection = 'tasks';
  markDirty(true);
  renderProjects();
}

function removeProject(pi) {
  const p = state.report.projects[pi];
  const label = p.code || `Dự án ${pi + 1}`;
  if (!confirm(`Xóa ${label}?`)) return;
  state.report.projects.splice(pi, 1);
  state.activeProject = Math.max(0, Math.min(state.activeProject, state.report.projects.length - 1));
  markDirty(true);
  renderProjects();
}

function moveProject(pi, delta) {
  const arr = state.report.projects;
  const j = pi + delta;
  if (j < 0 || j >= arr.length) return;
  [arr[pi], arr[j]] = [arr[j], arr[pi]];
  state.activeProject = j;
  markDirty(true);
  renderProjects();
}

/* ------------------------------------------------------------------ */
/* Save / export                                                       */
/* ------------------------------------------------------------------ */

function collectPayload() {
  const r = state.report;
  return {
    report_date: r.report_date || new Date().toISOString().slice(0, 10),
    sender: r.sender || '',
    recipient: r.recipient || '',
    cc: r.cc || '',
    group_name: r.group_name || '',
    subject: r.subject || 'Weekly Report',
    signer: r.signer || '',
    projects: (r.projects || []).map(p => ({
      code: p.code, name: p.name,
      is_saas: p.is_saas, is_desktop: p.is_desktop, is_mobile: p.is_mobile, is_rlink: p.is_rlink,
      other_text: p.other_text, version: p.version,
      tasks: p.tasks.map(t => ({
        ma_cv: t.ma_cv, title: t.title,
        detail_content: t.detail_content, detail_docs: t.detail_docs,
        detail_images: t.detail_images || [],
        time_period: t.time_period, progress: t.progress, issues: t.issues,
      })),
      pending_tasks: p.pending_tasks,
      next_actions: p.next_actions.filter(a => a.content && a.content.trim()),
      process_status: p.process_status,
    })),
  };
}

async function save() {
  const payload = collectPayload();
  if (state.reportId) {
    await api(`/api/reports/${state.reportId}`, { method: 'PUT', body: JSON.stringify(payload) });
  } else {
    const { id } = await api('/api/reports', { method: 'POST', body: JSON.stringify(payload) });
    state.reportId = id;
  }
  $('#editorTitle').textContent = `Sửa báo cáo — ${fmtDate(state.report.report_date)}`;
  $('#btnDelete').disabled = false;
  $('#btnDuplicate').disabled = false;
  markDirty(false);
  const now = new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
  const hint = $('#saveHint');
  if (hint) hint.textContent = `Đã lưu lúc ${now}`;
  await loadList();
  toast('Đã lưu báo cáo', 'ok');
  return state.reportId;
}

function parseFilenameFromHeader(header) {
  if (!header) return 'weekly-report.docx';
  const utf8Match = header.match(/filename\*=UTF-8''([^;]+)/i);
  if (utf8Match) return decodeURIComponent(utf8Match[1]);
  const asciiMatch = header.match(/filename="([^"]+)"/i);
  return asciiMatch ? asciiMatch[1] : 'weekly-report.docx';
}

async function saveAndExport() {
  const btn = $('#btnSaveDocx');
  btn.disabled = true;
  const origText = btn.textContent;
  btn.textContent = 'Đang xuất…';
  try {
    const id = await save();
    const res = await fetch(`/api/reports/${id}/docx`);
    if (!res.ok) {
      let msg = `HTTP ${res.status}`;
      try { const j = await res.json(); if (j.error) msg = j.error; } catch (_) { /* ignore */ }
      throw new Error(msg);
    }
    const blob = await res.blob();
    const fileName = parseFilenameFromHeader(res.headers.get('Content-Disposition'));
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    toast(`Đã xuất ${fileName}`, 'ok');
  } finally {
    btn.disabled = false;
    btn.textContent = origText;
  }
}

/* ------------------------------------------------------------------ */
/* Open / new                                                          */
/* ------------------------------------------------------------------ */

function confirmDiscardIfDirty() {
  if (!state.dirty) return true;
  return confirm('Bạn có thay đổi chưa lưu. Bạn có chắc muốn bỏ qua?');
}

async function openReport(id) {
  if (String(id) === String(state.reportId)) return;
  if (!confirmDiscardIfDirty()) return;
  stopVoice();
  const r = await api(`/api/reports/${id}`);
  state.reportId = r.id;
  state.signerTouched = true;
  state.activeProject = 0;
  state.activeSection = 'tasks';
  state.report = {
    report_date: String(r.report_date).slice(0, 10),
    sender: r.sender,
    recipient: r.recipient,
    cc: r.cc,
    group_name: r.group_name,
    subject: r.subject,
    signer: r.signer,
    projects: (r.projects || []).map(p => ({
      code: p.code, name: p.name,
      is_saas: !!p.is_saas, is_desktop: !!p.is_desktop, is_mobile: !!p.is_mobile, is_rlink: !!p.is_rlink,
      other_text: p.other_text, version: p.version,
      tasks: p.tasks || [],
      pending_tasks: p.pending_tasks || [],
      next_actions: p.next_actions && p.next_actions.length ? p.next_actions : [],
      process_status: p.process_status && p.process_status.length
        ? p.process_status
        : (state.processDefaults || []).map(n => ({ task_name: n, status: '' })),
    })),
  };
  $('#editorTitle').textContent = `Sửa báo cáo — ${fmtDate(state.report.report_date)}`;
  $('#btnDelete').disabled = false;
  $('#btnDuplicate').disabled = false;
  $('#saveHint').textContent = 'Ctrl+S để lưu nhanh';
  markDirty(false);
  bindHeaderFields();
  renderProjects();
  renderList();
}

function newReport() {
  if (!confirmDiscardIfDirty()) return;
  stopVoice();
  state.reportId = null;
  state.signerTouched = false;
  state.activeProject = 0;
  state.activeSection = 'tasks';
  state.report = blankReport();
  $('#editorTitle').textContent = 'Tạo báo cáo mới';
  $('#btnDelete').disabled = true;
  $('#btnDuplicate').disabled = true;
  $('#saveHint').textContent = 'Ctrl+S để lưu nhanh';
  markDirty(false);
  bindHeaderFields();
  renderProjects();
  renderList();
}

async function deleteReport() {
  if (!state.reportId) return;
  if (!confirm('Xóa báo cáo này? Hành động không thể hoàn tác.')) return;
  await api(`/api/reports/${state.reportId}`, { method: 'DELETE' });
  markDirty(false);
  toast('Đã xóa', 'ok');
  await loadList();
  newReport();
}

async function duplicateReport() {
  if (!state.reportId) return;
  const d = new Date(state.report.report_date || Date.now());
  d.setDate(d.getDate() + 7);
  const nextDate = d.toISOString().slice(0, 10);
  const { id } = await api(`/api/reports/${state.reportId}/duplicate`, {
    method: 'POST',
    body: JSON.stringify({ report_date: nextDate }),
  });
  markDirty(false);
  await loadList();
  await openReport(id);
  toast('Đã sao chép sang tuần kế tiếp', 'ok');
}

/* ------------------------------------------------------------------ */
/* Auth & Account Management                                           */
/* ------------------------------------------------------------------ */

function setAuthenticatedUser(user) {
  state.user = user || null;
  const isAuthed = !!state.user;
  $('#authScreen').hidden = isAuthed;
  $('#topbar').hidden = !isAuthed;
  $('#appShell').hidden = !isAuthed;
  $('#userPill').hidden = !isAuthed;
  $('#btnAdminUsers').hidden = !(isAuthed && state.user.role === 'admin');
  $('#filterUser').hidden = !(isAuthed && state.user.role === 'admin');

  if (isAuthed) {
    const name = state.user.full_name || state.user.username;
    $('#userName').textContent = state.user.role === 'admin' ? `${name} (Admin)` : name;
    $('#userAvatar').textContent = name.trim().charAt(0).toUpperCase() || 'U';
  } else {
    stopVoice();
    closeModal();
    state.reportId = null;
    state.list = [];
    state.filterUserId = '';
    state.report = blankReport(null);
    markDirty(false);
    setTimeout(() => { const u = $('#authUsername'); if (u) u.focus(); }, 50);
  }
}

function setAuthMode(mode) {
  state.authMode = mode;
  document.querySelectorAll('.auth-tab').forEach(b => {
    b.classList.toggle('active', b.dataset.auth === mode);
  });
  const isReg = mode === 'register';
  $('#authTitle').textContent = isReg ? 'Tạo tài khoản mới' : 'Đăng nhập';
  $('#authSubtitle').textContent = isReg
    ? 'Tài khoản đầu tiên được tạo sẽ có quyền quản trị'
    : 'Đăng nhập để truy cập báo cáo của bạn';
  $('#authFullNameWrap').hidden = !isReg;
  $('#authConfirmWrap').hidden = !isReg;
  $('#authSubmitBtn').textContent = isReg ? 'Đăng ký tài khoản' : 'Đăng nhập';
  $('#authPassword').setAttribute('autocomplete', isReg ? 'new-password' : 'current-password');
  $('#authError').hidden = true;
}

async function submitAuth(e) {
  e.preventDefault();
  const errBox = $('#authError');
  errBox.hidden = true;
  const username = $('#authUsername').value.trim();
  const full_name = $('#authFullName').value.trim();
  const password = $('#authPassword').value;
  const confirmPw = $('#authConfirm').value;

  if (!username || !password) {
    errBox.textContent = 'Vui lòng nhập đầy đủ tên đăng nhập và mật khẩu';
    errBox.hidden = false;
    return;
  }
  if (state.authMode === 'register' && password !== confirmPw) {
    errBox.textContent = 'Mật khẩu nhập lại không khớp';
    errBox.hidden = false;
    return;
  }

  const btn = $('#authSubmitBtn');
  btn.disabled = true;
  try {
    const endpoint = state.authMode === 'register' ? '/api/auth/register' : '/api/auth/login';
    const body = state.authMode === 'register'
      ? { username, full_name, password }
      : { username, password };
    const { user } = await api(endpoint, { method: 'POST', body: JSON.stringify(body) });
    $('#authPassword').value = '';
    $('#authConfirm').value = '';
    setAuthenticatedUser(user);
    await loadWorkspace();
    toast(`Xin chào, ${user.full_name || user.username}`, 'ok');
  } catch (err) {
    errBox.textContent = err.message;
    errBox.hidden = false;
  } finally {
    btn.disabled = false;
  }
}

async function logout() {
  if (!confirmDiscardIfDirty()) return;
  await api('/api/auth/logout', { method: 'POST' }).catch(() => {});
  setAuthenticatedUser(null);
  toast('Đã đăng xuất');
}

async function refreshAdminUserFilter() {
  const sel = $('#filterUser');
  if (!sel || !state.user || state.user.role !== 'admin') return;
  try {
    const users = await api('/api/users');
    sel.innerHTML = '';
    sel.appendChild(el('option', { value: '' }, 'Tất cả tài khoản'));
    users.forEach(u => {
      sel.appendChild(el('option', { value: String(u.id) }, `${u.full_name || u.username} (@${u.username}) • ${u.report_count}`));
    });
    sel.appendChild(el('option', { value: 'unassigned' }, 'Báo cáo chưa gán chủ sở hữu'));
    sel.value = state.filterUserId;
  } catch (_) { /* ignore */ }
}

async function loadWorkspace() {
  const d = await api('/api/defaults');
  state.processDefaults = d.processDefaults || [];
  state.reportId = null;
  state.signerTouched = false;
  state.report = blankReport(state.user);
  state.report.report_date = d.today;
  $('#editorTitle').textContent = 'Tạo báo cáo mới';
  $('#btnDelete').disabled = true;
  $('#btnDuplicate').disabled = true;
  markDirty(false);
  bindHeaderFields();
  await loadList();
  await refreshAdminUserFilter();
  renderProjects();
}

/* ------------------------------------------------------------------ */
/* Modals (Profile & Admin User Management)                            */
/* ------------------------------------------------------------------ */

function openModal(title, contentNodes) {
  $('#modalTitle').textContent = title;
  const body = $('#modalBody');
  body.innerHTML = '';
  (Array.isArray(contentNodes) ? contentNodes : [contentNodes]).forEach(n => body.appendChild(n));
  $('#modalBackdrop').hidden = false;
}

function closeModal() {
  const bd = $('#modalBackdrop');
  if (bd) bd.hidden = true;
}

function openAccountModal() {
  const u = state.user;
  if (!u) return;

  const nameInput = el('input', { type: 'text', value: u.full_name || '' });
  const profileForm = el('form', {
    class: 'modal-section',
    onsubmit: async e => {
      e.preventDefault();
      try {
        const res = await api('/api/auth/profile', {
          method: 'PUT',
          body: JSON.stringify({ full_name: nameInput.value.trim() }),
        });
        setAuthenticatedUser(res.user);
        toast('Đã cập nhật họ và tên', 'ok');
      } catch (err) { toast(err.message, 'err'); }
    },
  }, [
    el('h4', { text: 'Thông tin cá nhân' }),
    el('div', { class: 'grid c2' }, [
      el('div', { class: 'field' }, [
        el('label', { text: 'Tên đăng nhập' }),
        el('input', { type: 'text', value: u.username, disabled: true }),
      ]),
      el('div', { class: 'field' }, [
        el('label', { text: 'Vai trò' }),
        el('input', { type: 'text', value: u.role === 'admin' ? 'Quản trị viên' : 'Thành viên', disabled: true }),
      ]),
    ]),
    el('div', { class: 'field', style: 'margin-top:10px' }, [
      el('label', { text: 'Họ và tên' }),
      nameInput,
    ]),
    el('div', { style: 'margin-top:12px;display:flex;justify-content:flex-end' }, [
      el('button', { type: 'submit', class: 'primary sm' }, 'Lưu thông tin'),
    ]),
  ]);

  const curPw = el('input', { type: 'password', required: true });
  const newPw = el('input', { type: 'password', required: true });
  const cfmPw = el('input', { type: 'password', required: true });
  const pwForm = el('form', {
    class: 'modal-section',
    onsubmit: async e => {
      e.preventDefault();
      if (newPw.value !== cfmPw.value) {
        toast('Mật khẩu mới nhập lại không khớp', 'err');
        return;
      }
      try {
        await api('/api/auth/password', {
          method: 'PUT',
          body: JSON.stringify({ current_password: curPw.value, new_password: newPw.value }),
        });
        curPw.value = ''; newPw.value = ''; cfmPw.value = '';
        toast('Đã đổi mật khẩu thành công', 'ok');
      } catch (err) { toast(err.message, 'err'); }
    },
  }, [
    el('h4', { text: 'Đổi mật khẩu' }),
    el('div', { class: 'grid c3' }, [
      el('div', { class: 'field' }, [el('label', { text: 'Mật khẩu hiện tại' }), curPw]),
      el('div', { class: 'field' }, [el('label', { text: 'Mật khẩu mới' }), newPw]),
      el('div', { class: 'field' }, [el('label', { text: 'Nhập lại' }), cfmPw]),
    ]),
    el('div', { style: 'margin-top:12px;display:flex;justify-content:flex-end' }, [
      el('button', { type: 'submit', class: 'primary sm' }, 'Đổi mật khẩu'),
    ]),
  ]);

  openModal('Hồ sơ tài khoản', [profileForm, pwForm]);
}

async function openAdminUsersModal() {
  const users = await api('/api/users');
  const uName = el('input', { type: 'text', placeholder: 'vd: nguyenvana', required: true });
  const fName = el('input', { type: 'text', placeholder: 'Nguyễn Văn A' });
  const pw = el('input', { type: 'password', placeholder: 'Tối thiểu 4 ký tự', required: true });
  const roleSel = el('select', {}, [
    el('option', { value: 'user' }, 'Thành viên'),
    el('option', { value: 'admin' }, 'Quản trị viên'),
  ]);

  const createForm = el('form', {
    class: 'modal-section',
    onsubmit: async e => {
      e.preventDefault();
      try {
        await api('/api/users', {
          method: 'POST',
          body: JSON.stringify({
            username: uName.value.trim(),
            full_name: fName.value.trim(),
            password: pw.value,
            role: roleSel.value,
          }),
        });
        toast('Đã tạo tài khoản mới', 'ok');
        await refreshAdminUserFilter();
        openAdminUsersModal();
      } catch (err) { toast(err.message, 'err'); }
    },
  }, [
    el('h4', { text: 'Tạo tài khoản mới' }),
    el('div', { class: 'grid c4' }, [
      el('div', { class: 'field' }, [el('label', { text: 'Tên đăng nhập' }), uName]),
      el('div', { class: 'field' }, [el('label', { text: 'Họ và tên' }), fName]),
      el('div', { class: 'field' }, [el('label', { text: 'Mật khẩu' }), pw]),
      el('div', { class: 'field' }, [el('label', { text: 'Vai trò' }), roleSel]),
    ]),
    el('div', { style: 'margin-top:10px;display:flex;justify-content:flex-end' }, [
      el('button', { type: 'submit', class: 'primary sm' }, '+ Thêm tài khoản'),
    ]),
  ]);

  const tbody = el('tbody', {});
  users.forEach(u => {
    const isSelf = state.user && u.id === state.user.id;
    tbody.appendChild(el('tr', {}, [
      el('td', { text: u.username }),
      el('td', { text: u.full_name || '' }),
      el('td', {}, el('span', { class: 'role-badge' + (u.role === 'admin' ? ' admin' : ''), text: u.role === 'admin' ? 'Admin' : 'User' })),
      el('td', { text: String(u.report_count || 0) }),
      el('td', { style: 'display:flex;gap:6px' }, [
        el('button', {
          type: 'button',
          class: 'sm',
          onclick: async () => {
            const newPw = prompt(`Đặt mật khẩu mới cho @${u.username} (bỏ trống để giữ nguyên):`);
            if (newPw === null) return;
            const newRole = isSelf ? u.role : (u.role === 'admin' ? 'user' : 'admin');
            const changeRole = !isSelf && confirm(`Đổi vai trò của @${u.username} thành ${newRole}?`);
            try {
              await api(`/api/users/${u.id}`, {
                method: 'PUT',
                body: JSON.stringify({
                  full_name: u.full_name,
                  role: changeRole ? newRole : u.role,
                  password: newPw || undefined,
                }),
              });
              toast('Đã cập nhật tài khoản', 'ok');
              openAdminUsersModal();
            } catch (err) { toast(err.message, 'err'); }
          },
        }, 'Sửa / Đổi MK'),
        el('button', {
          type: 'button',
          class: 'sm danger',
          disabled: isSelf,
          onclick: async () => {
            if (!confirm(`Xóa tài khoản @${u.username}? (Báo cáo của tài khoản này sẽ chuyển thành chưa gán)`)) return;
            try {
              await api(`/api/users/${u.id}`, { method: 'DELETE' });
              toast('Đã xóa tài khoản', 'ok');
              await refreshAdminUserFilter();
              await loadList();
              openAdminUsersModal();
            } catch (err) { toast(err.message, 'err'); }
          },
        }, 'Xóa'),
      ]),
    ]));
  });

  const listSection = el('div', { class: 'modal-section' }, [
    el('h4', { text: `Danh sách tài khoản (${users.length})` }),
    el('table', { class: 'user-table' }, [
      el('thead', {}, el('tr', {}, [
        el('th', { text: 'Username' }),
        el('th', { text: 'Họ và tên' }),
        el('th', { text: 'Vai trò' }),
        el('th', { text: 'Số BC' }),
        el('th', { text: 'Thao tác' }),
      ])),
      tbody,
    ]),
  ]);

  openModal('Quản lý tài khoản', [createForm, listSection]);
}

/* ------------------------------------------------------------------ */
/* Init                                                                */
/* ------------------------------------------------------------------ */

async function checkHealth() {
  try {
    const h = await api('/api/health');
    const cls = 'dot ' + (h.db ? 'ok' : 'err');
    const txt = h.db ? 'MySQL đã kết nối' : 'Không kết nối được MySQL';
    $('#dbDot').className = cls;
    $('#dbText').textContent = txt;
    $('#authDbDot').className = cls;
    $('#authDbText').textContent = txt;
  } catch (e) {
    $('#dbDot').className = 'dot err';
    $('#dbText').textContent = 'Máy chủ không phản hồi';
    $('#authDbDot').className = 'dot err';
    $('#authDbText').textContent = 'Máy chủ không phản hồi';
  }
}

function wire() {
  $('#authForm').onsubmit = submitAuth;
  document.querySelectorAll('.auth-tab').forEach(b => {
    b.onclick = () => setAuthMode(b.dataset.auth);
  });
  document.querySelectorAll('.pw-toggle').forEach(btn => {
    btn.onclick = () => {
      const inp = document.getElementById(btn.dataset.target);
      if (!inp) return;
      inp.type = inp.type === 'password' ? 'text' : 'password';
    };
  });
  $('#btnLogout').onclick = () => logout().catch(e => toast(e.message, 'err'));
  $('#btnAccount').onclick = openAccountModal;
  $('#btnAdminUsers').onclick = () => openAdminUsersModal().catch(e => toast(e.message, 'err'));
  $('#btnCloseModal').onclick = closeModal;
  $('#modalBackdrop').onclick = e => { if (e.target === $('#modalBackdrop')) closeModal(); };
  $('#filterUser').onchange = e => { state.filterUserId = e.target.value; renderList(); };

  $('#btnNew').onclick = newReport;
  $('#btnSave').onclick = () => save().catch(e => toast(e.message, 'err'));
  $('#btnSaveDocx').onclick = () => saveAndExport().catch(e => toast(e.message, 'err'));
  $('#btnDelete').onclick = () => deleteReport().catch(e => toast(e.message, 'err'));
  $('#btnDuplicate').onclick = () => duplicateReport().catch(e => toast(e.message, 'err'));
  $('#searchReports').oninput = e => { state.search = e.target.value; renderList(); };

  $('#infoToggle').onclick = () => {
    state.infoCollapsed = !state.infoCollapsed;
    $('.info-card').classList.toggle('collapsed', state.infoCollapsed);
    $('#infoChevron').textContent = state.infoCollapsed ? '▸' : '▾';
  };

  $('#btnPreview').onclick = () => {
    state.showPreview = !state.showPreview;
    $('#btnPreview').classList.toggle('active-toggle', state.showPreview);
    $('#editorGrid').classList.toggle('with-preview', state.showPreview);
    $('#previewPane').hidden = !state.showPreview;
    if (state.showPreview) renderPreview();
  };

  window.addEventListener('keydown', e => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's' && state.user) {
      e.preventDefault();
      save().catch(err => toast(err.message, 'err'));
    }
    if (e.key === 'Escape') closeModal();
  });
}

(async function init() {
  wire();
  await checkHealth();
  try {
    const { user } = await api('/api/auth/me');
    setAuthenticatedUser(user);
    if (user) {
      await loadWorkspace();
    }
  } catch (e) {
    setAuthenticatedUser(null);
    toast('Lỗi khởi tạo: ' + e.message, 'err');
  }
})();
