/* app.js (with pagination for picks & participants + status badge) */
(() => {
  // ---------- Utilities ----------
  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => document.querySelectorAll(sel);
  const toastEl = $('#appToast');
  const toast = toastEl ? new bootstrap.Toast(toastEl) : null;
  const showToast = (msg, mode='primary') => {
    const el = $('#appToast');
    if (!el) return;
    el.className = `toast align-items-center text-bg-${mode} border-0`;
    $('#toastMsg').textContent = msg;
    toast.show();
  };

  // ---------- Local Storage ----------
  const LS = {
    participants: 'tc_participants_v1',
    cycle: 'tc_cycle_v1',
    stats: 'tc_stats_v1',
    settings: 'tc_settings_v1'
  };

  const loadJSON = (k, def) => {
    try { return JSON.parse(localStorage.getItem(k)) ?? def; }
    catch { return def; }
  };
  const saveJSON = (k, v) => localStorage.setItem(k, JSON.stringify(v));

  // ---------- State Getters ----------
  const getToday = () => {
    const st = loadJSON(LS.settings, {});
    if (st?.todayOverride) return st.todayOverride;
    const d = new Date();
    const pad = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
  };

  const getParticipants = () => loadJSON(LS.participants, []);
  const setParticipants = (arr) => saveJSON(LS.participants, arr);

  const getCycle = () => {
    let c = loadJSON(LS.cycle, null);
    if (!c) {
      c = { day: 1, date: getToday(), assignedByDay: {}, responded: [] };
      saveJSON(LS.cycle, c);
    }
    return c;
  };
  const setCycle = (c) => saveJSON(LS.cycle, c);

  const getStats = () => loadJSON(LS.stats, { totalResponses: 0, byProgram: {}, history: [] });
  const setStats = (s) => saveJSON(LS.stats, s);

  const getSettings = () => loadJSON(LS.settings, { programs: [], todayOverride: '' });
  const setSettings = (s) => saveJSON(LS.settings, s);

  // ---------- Navbar auto-hide on click ----------
  document.addEventListener('click', (ev) => {
    const link = ev.target.closest('.navbar .nav-link');
    const navbar = $('#mainNavbar');
    if (link && navbar && navbar.classList.contains('show')) {
      const collapse = bootstrap.Collapse.getOrCreateInstance(navbar);
      collapse.hide();
    }
  });

  /* === SPA Navigation: tampilkan 1 halaman per menu === */
const SECTION_IDS = ['dashboard','upload','picks','stats','settings'];

function showSection(targetId) {
  SECTION_IDS.forEach(id => {
    const el = document.getElementById(id);
    if (!el) return;
    if (id === targetId) el.classList.remove('d-none');
    else el.classList.add('d-none');
  });

  // Update active state pada nav-link
  document.querySelectorAll('.navbar .nav-link[data-nav]').forEach(a => {
    a.classList.toggle('active', a.dataset.nav === targetId);
  });
}

function navigateFromHash() {
  const hash = (location.hash || '#dashboard').replace('#','');
  const id = SECTION_IDS.includes(hash) ? hash : 'dashboard';
  showSection(id);
}

// Klik menu => tampilkan section + ubah hash
document.querySelectorAll('.navbar .nav-link[data-nav]').forEach(a => {
  a.addEventListener('click', (e) => {
    const id = a.dataset.nav;
    if (!SECTION_IDS.includes(id)) return;
    // biar bisa di-bookmark, set hash
    location.hash = `#${id}`;
    // tampilkan segera (tanpa menunggu event hashchange)
    showSection(id);
  });
});

// Klik brand => ke dashboard
const brand = document.querySelector('.navbar .navbar-brand');
if (brand) {
  brand.addEventListener('click', (e) => {
    e.preventDefault();
    location.hash = '#dashboard';
    showSection('dashboard');
  });
}

// Reaksi saat hash berubah (misal back/forward browser)
window.addEventListener('hashchange', navigateFromHash);

// Inisialisasi tampilan pertama kali
navigateFromHash();
/* === END SPA Navigation === */


  // ---------- Template Download ----------
  $('#btnTemplate').addEventListener('click', () => {
    const data = [
      ['Program','Nama','ID'],
      ['KLP1','Nama Peserta 1','KLP1-001'],
      ['Magang D1 AKPY','Nama Peserta 2','D1-001'],
      ['Magang S1 INSTIPER','Nama Peserta 3','S1-001']
    ];
    const ws = XLSX.utils.aoa_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Peserta');
    const wbout = XLSX.write(wb, { bookType:'xlsx', type:'array' });
    const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'template_peserta.xlsx';
    a.click();
    URL.revokeObjectURL(a.href);
  });

  // ---------- Upload & Parse Excel ----------
  $('#fileInput').addEventListener('change', async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const ab = await file.arrayBuffer();
    const wb = XLSX.read(ab, { type: 'array' });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    const participants = [];
    const programsSet = new Set();
    rows.forEach((r, idx) => {
      const program = String(r.Program || '').trim();
      const nama = String(r.Nama || '').trim();
      const id = String(r.ID || `${program}-${idx+1}`).trim();
      if (!program || !nama) return;
      participants.push({ id, nama, program });
      programsSet.add(program);
    });
    if (!participants.length) {
      showToast('Tidak ada data valid yang terdeteksi.', 'danger');
      return;
    }
    setParticipants(participants);
    // Reset siklus saat data diunggah ulang
    setCycle({ day: 1, date: getToday(), assignedByDay: {}, responded: [] });
    // Simpan program bila user belum override
    const st = getSettings();
    if (!st.programs || !st.programs.length) {
      st.programs = Array.from(programsSet);
      setSettings(st);
    }
    renderAll();
    showToast(`Berhasil memuat ${participants.length} peserta. Siklus di-reset ke hari 1.`, 'success');
  });

  // ---------- Proportional Daily Picks ----------
  function generateDailyPicks() {
    const today = getToday();
    const cycle = getCycle();
    const participants = getParticipants();
    if (!participants.length) {
      showToast('Belum ada data peserta.', 'danger');
      return;
    }
    // If already generated for today, just re-render
    if (cycle.assignedByDay[today]?.length) {
      showToast('Daftar hari ini sudah dibuat.', 'secondary');
      renderPicks();
      return;
    }

    // Determine remaining (not yet responded in this 3-day cycle)
    const responded = new Set(cycle.responded);
    const remaining = participants.filter(p => !responded.has(p.id));

    if (!remaining.length) {
      showToast('Semua peserta pada siklus ini sudah habis. Mulai siklus baru.', 'warning');
      return;
    }

    // Determine programs
    const st = getSettings();
    let programs = st.programs?.length ? st.programs : Array.from(new Set(participants.map(p=>p.program)));

    // Compute days remaining including today
    const day = cycle.day || 1;
    const daysRemaining = Math.max(1, 4 - day);
    const totalRemaining = remaining.length;

    // Target today = ceil(totalRemaining / daysRemaining)
    const targetToday = Math.ceil(totalRemaining / daysRemaining);

    // Split by program proportional to remaining per program
    const remByProgram = Object.fromEntries(programs.map(pg => [pg, remaining.filter(p=>p.program===pg)]));
    const sizes = Object.fromEntries(programs.map(pg => [pg, remByProgram[pg].length]));
    const sizeSum = programs.reduce((a,pg)=>a+sizes[pg],0);

    // Initial quotas
    let quotas = {};
    let assignedTotal = 0;
    programs.forEach(pg => {
      const q = Math.min(sizes[pg], Math.floor((sizes[pg] / (sizeSum||1)) * targetToday));
      quotas[pg] = q;
      assignedTotal += q;
    });
    // Distribute remaining slots
    let slotsLeft = Math.max(0, targetToday - assignedTotal);
    while (slotsLeft > 0) {
      let bestPg = null;
      let bestNeed = -1;
      programs.forEach(pg => {
        const need = sizes[pg] - quotas[pg];
        if (need > bestNeed) { bestNeed = need; bestPg = pg; }
      });
      if (!bestPg || bestNeed <= 0) break;
      quotas[bestPg] += 1;
      slotsLeft -= 1;
    }

    // Randomly pick for each program according to quota
    const todayPicks = [];
    programs.forEach(pg => {
      const pool = remByProgram[pg].slice();
      shuffleArray(pool);
      todayPicks.push(...pool.slice(0, quotas[pg]));
    });

    // Save
    cycle.assignedByDay[today] = todayPicks.map(p=>p.id);
    setCycle(cycle);
    renderPicks();
    showToast(`Pengacakan hari ini dibuat (${todayPicks.length} peserta).`, 'success');
  }

  function shuffleArray(arr) {
    for (let i = arr.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [arr[i], arr[j]] = [arr[j], arr[i]];
    }
  }

  // ---------- Picks Pagination State ----------
  const picksState = {
    page: 1,
    perPage: 10
  };
  $('#picksPerPage').addEventListener('change', () => {
    const n = parseInt($('#picksPerPage').value, 10);
    picksState.perPage = isFinite(n) && n > 0 ? n : 10;
    picksState.page = 1;
    renderPicks();
  });

  // ---------- Render Picks UI (Paginated) ----------
  function renderPicks() {
    const today = getToday();
    const cycle = getCycle();
    const participants = getParticipants();
    const picksIds = cycle.assignedByDay[today] || [];
    const picks = picksIds.map(id => participants.find(p=>p.id===id)).filter(Boolean);

    const info = $('#infoToday');
    const day = cycle.day || 1;
    info.textContent = `Hari ke-${day} dari 3. Tanggal: ${today}. Tandai "Sudah Direspon" untuk memperbarui statistik.`;

    const container = $('#picksContainer');
    container.innerHTML = '';
    const paginator = $('#picksPagination');
    paginator.innerHTML = '';

    if (!picks.length) {
      container.innerHTML = `<div class="col-12"><div class="alert alert-secondary">Belum ada daftar untuk hari ini. Klik "Generate Pengacakan".</div></div>`;
      return;
    }

    const flat = picks.slice().sort((a,b)=> (a.program||'').localeCompare(b.program||'') || (a.nama||'').localeCompare(b.nama||''));
    const total = flat.length;
    const totalPages = Math.max(1, Math.ceil(total / picksState.perPage));
    if (picksState.page > totalPages) picksState.page = totalPages;
    const start = (picksState.page - 1) * picksState.perPage;
    const end = Math.min(total, start + picksState.perPage);
    const pageItems = flat.slice(start, end);

    // Group the current page items by program and render
    const groups = {};
    pageItems.forEach(p => {
      groups[p.program] = groups[p.program] || [];
      groups[p.program].push(p);
    });

    Object.keys(groups).forEach(program => {
      const list = groups[program];
      const col = document.createElement('div');
      col.className = 'col-12';

      const badgeClass = 'badge-program ' + ('program-' + program.replace(/\s/g,'\\ '));
      const card = document.createElement('div');
      card.className = 'card shadow-sm';
      card.innerHTML = `
        <div class="card-header d-flex justify-content-between align-items-center">
          <span>${program} <span class="badge ${badgeClass}">${list.length}</span></span>
          <div class="form-check">
            <input class="form-check-input" type="checkbox" id="checkAll-${cssSafe(program)}">
            <label class="form-check-label" for="checkAll-${cssSafe(program)}">Pilih Semua (halaman ini)</label>
          </div>
        </div>
        <div class="card-body p-0">
          <div class="list-group list-group-flush" id="list-${cssSafe(program)}"></div>
        </div>`;
      col.appendChild(card);
      container.appendChild(col);

      const ul = card.querySelector(`#list-${cssSafe(program)}`);
      list.forEach(p => {
        const item = document.createElement('label');
        item.className = 'list-group-item d-flex justify-content-between align-items-start';
        item.innerHTML = `
          <div>
            <div class="fw-semibold">${escapeHtml(p.nama)}</div>
            <div class="small text-muted">ID: ${escapeHtml(p.id)}</div>
          </div>
          <div class="form-check m-0">
            <input class="form-check-input pick-check" type="checkbox" data-id="${p.id}" ${isResponded(p.id) ? 'checked' : ''}>
            <span class="small ms-2">Sudah direspon</span>
          </div>
        `;
        ul.appendChild(item);
      });

      const master = card.querySelector(`#checkAll-${cssSafe(program)}`);
      master.addEventListener('change', () => {
        ul.querySelectorAll('.pick-check').forEach(cb => {
          if (cb.checked !== master.checked) cb.click();
        });
      });
    });

    // Pagination controls
    const addPageItem = (text, page, disabled=false, active=false) => {
      const li = document.createElement('li');
      li.className = `page-item ${disabled?'disabled':''} ${active?'active':''}`;
      const a = document.createElement('a');
      a.className = 'page-link';
      a.href = '#picks';
      a.textContent = text;
      if (!disabled && !active) {
        a.addEventListener('click', () => { picksState.page = page; renderPicks(); });
      }
      li.appendChild(a);
      paginator.appendChild(li);
    };
    addPageItem('«', Math.max(1, picksState.page-1), picksState.page===1, false);
    for (let p = 1; p <= totalPages; p++) addPageItem(String(p), p, false, p===picksState.page);
    addPageItem('»', Math.min(totalPages, picksState.page+1), picksState.page===totalPages, false);

    // Save responses toggle handler (delegated)
    container.addEventListener('change', (ev) => {
      const cb = ev.target.closest('.pick-check');
      if (!cb) return;
      const checked = cb.checked;
      const id = cb.dataset.id;
      const person = participants.find(p=>p.id===id);
      if (!person) return;

      const cycle = getCycle();
      const stats = getStats();
      if (checked) {
        if (!cycle.responded.includes(id)) cycle.responded.push(id);
        stats.totalResponses += 1;
        stats.byProgram[person.program] = (stats.byProgram[person.program] || 0) + 1;
        stats.history.push({ ts: new Date().toISOString(), id: person.id, program: person.program });
      } else {
        const idx = cycle.responded.indexOf(id);
        if (idx > -1) cycle.responded.splice(idx,1);
        stats.totalResponses = Math.max(0, stats.totalResponses - 1);
        if (stats.byProgram[person.program]) stats.byProgram[person.program] = Math.max(0, stats.byProgram[person.program]-1);
        const hidx = [...stats.history].reverse().findIndex(h => h.id===id);
        if (hidx > -1) stats.history.splice(stats.history.length-1-hidx, 1);
      }
      setCycle(cycle);
      setStats(stats);
      renderDashboard();
      renderStats();
      // Refresh table because status badge may change
      renderParticipantsTable();
    }, { once: false });
  }

  function isResponded(id) {
    const cycle = getCycle();
    return (cycle.responded || []).includes(id);
  }

  function cssSafe(txt) { return txt.replace(/\s+/g,'-').replace(/[^a-zA-Z0-9_-]/g,''); }
  function escapeHtml(s) { return s.replace(/[&<>"']/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m])); }

  // ---------- Lock Day (advance to next day) ----------
  $('#btnLockDay').addEventListener('click', () => {
    const cycle = getCycle();
    if (cycle.day >= 3) {
      showToast('Hari ke-3 terkunci. Gunakan Reset Siklus untuk mulai hari ke-1 kembali.', 'warning');
      return;
    }
    cycle.day += 1;
    cycle.date = getToday();
    setCycle(cycle);
    renderAll();
    showToast(`Berpindah ke hari ke-${cycle.day}.`, 'success');
  });

  // ---------- Generate Picks Button ----------
  $('#btnGenerate').addEventListener('click', generateDailyPicks);

  // ---------- Settings ----------
  $('#btnSaveSettings').addEventListener('click', () => {
    const raw = $('#inputPrograms').value.trim();
    const todayOverride = $('#inputToday').value || '';
    const programs = raw ? raw.split(',').map(s=>s.trim()).filter(Boolean) : [];
    setSettings({ programs, todayOverride });
    showToast('Pengaturan disimpan.', 'success');
    renderAll();
  });

  // ---------- Reset Cycle (Day 1, keep participants & stats) ----------
  $('#btnResetCycle').addEventListener('click', () => {
    if (!confirm('Mulai siklus baru (hari ke-1)? Peserta tetap, statistik tetap, daftar harian akan dikosongkan.')) return;
    const cycle = { day: 1, date: getToday(), assignedByDay: {}, responded: [] };
    setCycle(cycle);
    showToast('Siklus di-reset ke hari 1.', 'success');
    renderAll();
  });

  // ---------- Reset All (wipe everything) ----------
  $('#btnResetAll').addEventListener('click', () => {
    if (!confirm('Hapus SEMUA data (peserta, siklus, statistik, pengaturan)? Tindakan ini tidak dapat dibatalkan.')) return;
    localStorage.removeItem(LS.participants);
    localStorage.removeItem(LS.cycle);
    localStorage.removeItem(LS.stats);
    localStorage.removeItem(LS.settings);
    showToast('Aplikasi di-reset total.', 'danger');
    renderAll();
  });

  // ---------- Dashboard ----------
  function renderDashboard() {
    const participants = getParticipants();
    const cycle = getCycle();
    const st = getSettings();
    const programs = st.programs?.length ? st.programs : Array.from(new Set(participants.map(p=>p.program)));

    $('#cycleDay').textContent = cycle.day || 1;
    $('#totalParticipants').textContent = participants.length;

    const counts = Object.fromEntries(programs.map(pg => [pg, participants.filter(p=>p.program===pg).length]));
    const parts = programs.map(pg => `${pg}: ${counts[pg]||0}`).join(' • ');
    $('#byProgramSummary').textContent = parts || '-';

    const responded = (cycle.responded || []).length;
    $('#totalRespondedCycle').textContent = responded;
    const remaining = Math.max(0, participants.length - responded);
    $('#remainingCycle').textContent = `Sisa belum direspon: ${remaining}`;

    renderParticipantsTable();
  }

  // ---------- Participants Table Pagination State ----------
  const participantsState = {
    page: 1,
    perPage: 15,
    query: '',
    program: ''
  };
  $('#participantsPerPage').addEventListener('change', () => {
    const n = parseInt($('#participantsPerPage').value, 10);
    participantsState.perPage = isFinite(n) && n > 0 ? n : 15;
    participantsState.page = 1;
    renderParticipantsTable();
  });

  // ---------- Full Participants Table on Dashboard (Paginated + Status Badge) ----------
  function renderParticipantsTable() {
    const tbody = $('#participantsTableBody');
    const participants = getParticipants().slice().sort((a,b)=> (a.program||'').localeCompare(b.program||'') || (a.nama||'').localeCompare(b.nama||''));

    // Build program filter
    const programSelect = $('#participantProgramFilter');
    const uniquePrograms = Array.from(new Set(participants.map(p=>p.program)));
    const selected = participantsState.program || programSelect.value || '';
    programSelect.innerHTML = `<option value="">Semua Program</option>` + uniquePrograms.map(pg=>`<option value="${escapeHtml(pg)}">${escapeHtml(pg)}</option>`).join('');
    programSelect.value = selected;

    participantsState.query = ($('#participantSearch').value || '').toLowerCase();
    participantsState.program = programSelect.value || '';

    const filtered = participants.filter(p => {
      const matchesText = !participantsState.query || p.nama.toLowerCase().includes(participantsState.query) || p.program.toLowerCase().includes(participantsState.query) || p.id.toLowerCase().includes(participantsState.query);
      const matchesProgram = !participantsState.program || p.program === participantsState.program;
      return matchesText && matchesProgram;
    });

    // Pagination
    const total = filtered.length;
    const totalPages = Math.max(1, Math.ceil(total / participantsState.perPage));
    if (participantsState.page > totalPages) participantsState.page = totalPages;
    const start = (participantsState.page - 1) * participantsState.perPage;
    const end = Math.min(total, start + participantsState.perPage);
    const pageItems = filtered.slice(start, end);

    // Range info
    $('#participantsRangeInfo').textContent = total ? `Menampilkan ${start+1}–${end} dari ${total} peserta` : 'Tidak ada peserta';

    // Render rows
    tbody.innerHTML = '';
    const respondedSet = new Set(getCycle().responded || []);
    pageItems.forEach((p, idx) => {
      const isDone = respondedSet.has(p.id);
      const badge = isDone
        ? `<span class="badge text-bg-success badge-status">Sudah</span>`
        : `<span class="badge text-bg-secondary badge-status">Belum</span>`;
      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td>${start + idx + 1}</td>
        <td>${escapeHtml(p.nama)}</td>
        <td><span class="badge badge-program ${'program-' + p.program.replace(/\s/g,'\\ ')}">${escapeHtml(p.program)}</span></td>
        <td>${escapeHtml(p.id)}</td>
        <td>${badge}</td>
      `;
      tbody.appendChild(tr);
    });

    // Build pagination controls
    const pag = $('#participantsPagination');
    pag.innerHTML = '';
    const addPageItem = (text, page, disabled=false, active=false) => {
      const li = document.createElement('li');
      li.className = `page-item ${disabled?'disabled':''} ${active?'active':''}`;
      const a = document.createElement('a');
      a.className = 'page-link';
      a.href = '#dashboard';
      a.textContent = text;
      if (!disabled && !active) {
        a.addEventListener('click', () => { participantsState.page = page; renderParticipantsTable(); });
      }
      li.appendChild(a);
      pag.appendChild(li);
    };
    addPageItem('«', Math.max(1, participantsState.page-1), participantsState.page===1, false);
    for (let p = 1; p <= totalPages; p++) addPageItem(String(p), p, false, p===participantsState.page);
    addPageItem('»', Math.min(totalPages, participantsState.page+1), participantsState.page===totalPages, false);
  }
  $('#participantSearch').addEventListener('input', () => { participantsState.page = 1; renderParticipantsTable(); });
  $('#participantProgramFilter').addEventListener('change', () => { participantsState.page = 1; renderParticipantsTable(); });

  // ---------- Stats ----------
  function renderStats() {
    const stats = getStats();
    const overall = $('#statsOverall');
    overall.innerHTML = '';
    const li1 = document.createElement('li');
    li1.className = 'list-group-item d-flex justify-content-between align-items-center';
    li1.innerHTML = `<span>Total aksi respon</span><span class="badge text-bg-primary">${stats.totalResponses}</span>`;
    overall.appendChild(li1);

    const li2 = document.createElement('li');
    li2.className = 'list-group-item';
    const last3 = stats.history.slice(-3).reverse();
    li2.innerHTML = `<div class="fw-semibold">Riwayat terbaru</div>` + (last3.length ?
      `<ol class="mb-0 small">${last3.map(h=>`<li>${new Date(h.ts).toLocaleString('id-ID',{hour12:false})} • ${h.program} • ${h.id}</li>`).join('')}</ol>` :
      `<div class="small text-muted">Belum ada aktivitas.</div>`);
    overall.appendChild(li2);

    const byProg = $('#statsByProgram');
    byProg.innerHTML = '';
    const statsProg = stats.byProgram || {};
    const keys = Object.keys(statsProg);
    if (!keys.length) {
      const li = document.createElement('li');
      li.className = 'list-group-item small text-muted';
      li.textContent = 'Belum ada data per program.';
      byProg.appendChild(li);
    } else {
      keys.forEach(pg => {
        const li = document.createElement('li');
        li.className = 'list-group-item d-flex justify-content-between align-items-center';
        li.innerHTML = `<span>${pg}</span><span class="badge text-bg-secondary">${statsProg[pg]}</span>`;
        byProg.appendChild(li);
      });
    }
  }

  // ---------- Picks & Page Init ----------
  function renderAll() {
    // Initialize state inputs
    $('#picksPerPage').value = String(picksState.perPage);
    $('#participantsPerPage').value = String(participantsState.perPage);
    renderDashboard();
    renderPicks();
    renderStats();
    preloadSettingsToForm();
  }

  function preloadSettingsToForm() {
    const st = getSettings();
    $('#inputPrograms').value = (st.programs || []).join(', ');
    $('#inputToday').value = st.todayOverride || '';
  }

  // ---------- Initial render ----------
  renderAll();
})();
