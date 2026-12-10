import { loadState, saveState, resetToSeed, exportJsonBackup } from './store.js?v=3.3';
import * as Classifier from './classifier.js?v=3.3';

const ENV_THEMES = Classifier.ENV_THEMES || [
  'Bisnis Rendah Karbon & Capex',
  'Target & Roadmap Dekarbonisasi (Scope 1&2)',
  'Scope 3 & Emisi Produk',
  'Risiko Iklim & Analisis Skenario',
  'Biodiversitas & Nature',
  'ESG Strategy & Stakeholder Engagement'
];
const SOC_THEMES = Classifier.SOC_THEMES || [
  'Just Transition & Tenaga Kerja',
  'Komunitas & Mekanisme Keluhan',
  'HSSE Policies / Commitment / Risk & Mitigation',
  'Safety Incidents',
  'Worker Welfare & Wellbeing',
  'CSR & Community Engagement'
];
const GOV_THEMES = Classifier.GOV_THEMES || [
  'Governance, Assurance & Insentif',
  'Corruption',
  'Corporate Ethics',
  'Legal Lawsuits'
];
const stripTaxonomyCode = Classifier.stripTaxonomyCode || ((str) => String(str || '').replace(/^T\d+\s*[-–:]\s*/i, '').trim());
const autoClassify = Classifier.autoClassify || ((text, pref) => ({ pillar: pref === 'Auto' ? 'Environment' : pref, theme: ENV_THEMES[5], pic: 'Sustainability & Decarbonization' }));
import { parseExcelFile, parseWordFile, exportToExcel, exportToPpt } from './io.js?v=3.3';
import {
  initOneDriveHandle,
  getOneDriveStatus,
  linkNewOneDriveFile,
  openExistingOneDriveFile,
  readStateFromOneDrive,
  writeStateToOneDrive,
  clearSavedOneDriveHandle
} from './onedrive-sync.js?v=3.3';


let S = loadState();
const ui = {
  route: 'dashboard',
  pillar: 'ALL',       // ALL | Environment | Social | Governance
  theme: 'ALL',        // ALL | <clean taxonomy theme>
  source: 'ALL',       // ALL | <sourceSheet>
  year: 'ALL',         // ALL | 2026 | 2025 | 2024 | ...
  quarter: 'ALL',      // ALL | Q1 (Jan-Mar) | Q2 (YTD Jan-Jun) | Q3 (YTD Jan-Sep) | Q4 (FY Jan-Des)
  status: 'ALL',       // ALL | Answered | In Progress | Pending | OVERDUE | ENGAGEMENT
  search: '',
  page: 1,
  pageSize: 50,
  selectedIds: new Set(),
  editId: null,
  reminderPic: null,
  reminderLang: 'ID',
  engModalId: null,    // ID pertanyaan untuk atur Engagement Reminder
  engLang: 'ID',
  wordPreview: null,
  toast: null
};

const app = document.getElementById('app');
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function toast(msg) {
  ui.toast = msg;
  render();
  clearTimeout(toast._t);
  toast._t = setTimeout(() => { ui.toast = null; render(); }, 4200);
}

function todayStr() {
  return new Date().toISOString().slice(0, 10);
}

function isOverdue(q) {
  return q.status !== 'Answered' && q.deadline && q.deadline < todayStr();
}

function isDueSoon(q) {
  if (q.status === 'Answered' || !q.deadline) return false;
  const diff = (new Date(q.deadline) - new Date(todayStr())) / 86400000;
  return diff >= 0 && diff <= 3;
}

function hasActiveEngagement(q) {
  return Boolean(q.engagementDate) && q.engagementStatus !== 'Done';
}

function isEngagementDueSoon(q) {
  if (!hasActiveEngagement(q)) return false;
  const diff = (new Date(q.engagementDate) - new Date(todayStr())) / 86400000;
  return diff <= 7; // Lewat jadwal atau H-7
}

function getAvailableYears() {
  const ys = new Set([String(new Date().getFullYear())]);
  S.queries.forEach((q) => { if (q.date && q.date.length >= 4) ys.add(q.date.slice(0, 4)); });
  return [...ys].sort().reverse();
}

function getAvailableSources() {
  const map = {};
  S.queries.forEach((q) => {
    const k = q.sourceSheet || 'Lainnya';
    map[k] = (map[k] || 0) + 1;
  });
  return Object.entries(map).map(([name, count]) => ({ name, count }));
}


function getAvailableThemes() {
  const map = {};
  S.queries.forEach((q) => {
    if (ui.pillar !== 'ALL' && q.pillar !== ui.pillar) return;
    if (ui.source !== 'ALL' && (q.sourceSheet || 'Lainnya') !== ui.source) return;
    if (ui.year !== 'ALL' && (!q.date || !q.date.startsWith(ui.year))) return;
    const t = stripTaxonomyCode(q.theme) || 'Lainnya';
    map[t] = (map[t] || 0) + 1;
  });
  return Object.entries(map)
    .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
    .map(([name, count]) => ({ name, count }));
}

function getFilteredQueries(ignorePillar = false) {
  return S.queries.filter((q) => {
    if (!ignorePillar && ui.pillar !== 'ALL' && q.pillar !== ui.pillar) return false;
    if (ui.theme !== 'ALL' && stripTaxonomyCode(q.theme) !== ui.theme) return false;
    if (ui.source !== 'ALL' && (q.sourceSheet || 'Lainnya') !== ui.source) return false;
    if (ui.year !== 'ALL' && (!q.date || !q.date.startsWith(ui.year))) return false;
    // Filter Kuartal Akumulasi (YTD Cumulative):
    // Q1 = Jan-Mar (bulan 1..3)
    // Q2 = Q1 + Q2 (bulan 1..6)
    // Q3 = Q1 + Q2 + Q3 (bulan 1..9)
    // Q4 = Q1 + Q2 + Q3 + Q4 (bulan 1..12)
    if (ui.quarter !== 'ALL' && q.date) {
      const m = +q.date.slice(5, 7);
      const maxMonth = ui.quarter === 'Q1' ? 3 : ui.quarter === 'Q2' ? 6 : ui.quarter === 'Q3' ? 9 : 12;
      if (m > maxMonth) return false;
    }
    if (ui.status === 'OVERDUE' && !isOverdue(q)) return false;
    if (ui.status === 'ENGAGEMENT' && !hasActiveEngagement(q)) return false;
    if (ui.status !== 'ALL' && ui.status !== 'OVERDUE' && ui.status !== 'ENGAGEMENT' && q.status !== ui.status) return false;
    if (ui.search.trim()) {
      const s = ui.search.toLowerCase();
      const hay = `${q.id} ${q.investor} ${q.theme} ${q.question} ${q.pic} ${q.answer} ${q.engagementTitle || ''} ${q.engagementNote || ''}`.toLowerCase();
      if (!hay.includes(s)) return false;
    }
    return true;
  }).sort((a, b) => (b.date || '').localeCompare(a.date || ''));
}

function periodLabel() {
  const parts = [];
  if (ui.source !== 'ALL') parts.push(ui.source);
  if (ui.theme !== 'ALL') parts.push(ui.theme);
  if (ui.quarter !== 'ALL') {
    const qLbl = ui.quarter === 'Q1' ? 'Q1 (Jan–Mar)' : ui.quarter === 'Q2' ? 'Q1–Q2 YTD (Jan–Jun)' : ui.quarter === 'Q3' ? 'Q1–Q3 YTD (Jan–Sep)' : 'Q1–Q4 FY (Jan–Des)';
    parts.push(qLbl);
  }
  parts.push(ui.year === 'ALL' ? 'All Years' : ui.year);
  return parts.join(' · ');
}

function pillarBadge(pillar) {
  if (pillar === 'Environment') return `<span class="pill ok">Environment (E)</span>`;
  if (pillar === 'Social') return `<span class="pill info">Social (S)</span>`;
  return `<span class="pill navy">Governance (G)</span>`;
}


function renderOneDriveBar() {
  const od = getOneDriveStatus();
  if (!od.supported) {
    return `<div class="od-bar">
      <div class="od-status">
        <span>☁️ <b>OneDrive Sync:</b> Gunakan Chrome/Edge di desktop untuk auto-save langsung ke folder OneDrive, atau gunakan tombol <b>Backup / Pulihkan (.json)</b> di Pengaturan.</span>
      </div>
    </div>`;
  }
  if (od.linked) {
    const syncTime = od.lastSyncAt ? new Date(od.lastSyncAt).toLocaleTimeString('id-ID') : 'Siap';
    return `<div class="od-bar linked">
      <div class="od-status">
        <span class="pill ok">☁️ OneDrive Terhubung</span>
        <span>File: <b>${esc(od.fileName)}</b> · Auto-Save Aktif (Terakhir sinkron: ${esc(syncTime)})</span>
      </div>
      <div style="display:flex;gap:6px;flex-wrap:wrap;">
        <button class="btn sm primary" data-act="od-pull">🔄 Muat Terbaru dari OneDrive</button>
        <button class="btn sm" data-act="od-push">💾 Paksa Simpan ke OneDrive</button>
        <button class="btn sm ghost" data-act="od-unlink">Putuskan</button>
      </div>
    </div>`;
  }
  return `<div class="od-bar">
    <div class="od-status">
      <span>☁️ <b>OneDrive Private Sync:</b> Hubungkan ke folder OneDrive lokal agar setiap perubahan otomatis tersimpan &amp; sinkron lintas komputer.</span>
    </div>
    <div style="display:flex;gap:6px;flex-wrap:wrap;">
      <button class="btn sm primary" data-act="od-open">📂 Buka File Master di OneDrive</button>
      <button class="btn sm navy" data-act="od-create">＋ Buat File Master Baru di OneDrive</button>
    </div>
  </div>`;
}

// ---------------- HEADER & GLOBAL FILTERS ----------------
function renderHeader() {
  const nav = [
    ['dashboard', 'Executive Dashboard'],
    ['longlist', 'Master Long List'],
    ['input', '+ Input & Dataset'],
    ['settings', 'Pengaturan PIC']
  ];
  return `<header class="top"><div class="wrap top-row">
    <div class="brand">
      <div class="logo">IR</div>
      <div>
        <div class="brand-name">Investor Q&amp;A Tracker &amp; Dashboard</div>
        <div class="brand-sub">${esc(S.settings.company)} · ${esc(S.settings.unit)}</div>
      </div>
    </div>
    <nav class="nav">
      ${nav.map(([r, label]) => `<a href="#/${r}" class="${ui.route === r ? 'on' : ''}">${label}</a>`).join('')}
    </nav>
    <div class="actions">
      <button class="btn" data-act="export-excel">⬇ Export Excel</button>
      <button class="btn gold" data-act="export-ppt">⬇ Download PPT</button>
    </div>
  </div></header>`;
}

function renderFilterBar() {
  const years = getAvailableYears();
  const sources = getAvailableSources();
  const themes = getAvailableThemes();
  return `<div class="filter-bar">
    <div class="filter-group">
      <span class="filter-label">Filter:</span>
      <select data-filter="source" title="Sumber Dataset">
        <option value="ALL" ${ui.source === 'ALL' ? 'selected' : ''}>Semua Dataset (${S.queries.length})</option>
        ${sources.map((s) => `<option value="${esc(s.name)}" ${ui.source === s.name ? 'selected' : ''}>${esc(s.name)} (${s.count})</option>`).join('')}
      </select>
      <select data-filter="theme" title="Filter Taksonomi / Topik" style="max-width:240px;">
        <option value="ALL" ${ui.theme === 'ALL' ? 'selected' : ''}>Semua Topik / Taksonomi (${themes.length})</option>
        ${themes.map((t) => `<option value="${esc(t.name)}" ${ui.theme === t.name ? 'selected' : ''}>${esc(t.name)} (${t.count})</option>`).join('')}
      </select>
      <select data-filter="year">
        <option value="ALL" ${ui.year === 'ALL' ? 'selected' : ''}>Semua Tahun</option>
        ${years.map((y) => `<option value="${y}" ${ui.year === y ? 'selected' : ''}>Tahun ${y}</option>`).join('')}
      </select>
      <select data-filter="quarter" title="Filter Kuartal Akumulatif (YTD)">
        <option value="ALL" ${ui.quarter === 'ALL' ? 'selected' : ''}>Semua Kuartal</option>
        <option value="Q1" ${ui.quarter === 'Q1' ? 'selected' : ''}>Q1 (Jan–Mar)</option>
        <option value="Q2" ${ui.quarter === 'Q2' ? 'selected' : ''}>Q2 · Akumulasi Q1+Q2 (Jan–Jun)</option>
        <option value="Q3" ${ui.quarter === 'Q3' ? 'selected' : ''}>Q3 · Akumulasi Q1+Q2+Q3 (Jan–Sep)</option>
        <option value="Q4" ${ui.quarter === 'Q4' ? 'selected' : ''}>Q4 · Akumulasi Q1–Q4 (Jan–Des)</option>
      </select>
      <select data-filter="status">
        <option value="ALL" ${ui.status === 'ALL' ? 'selected' : ''}>Semua Status</option>
        <option value="Answered" ${ui.status === 'Answered' ? 'selected' : ''}>✓ Answered</option>
        <option value="In Progress" ${ui.status === 'In Progress' ? 'selected' : ''}>⏳ In Progress / Draft</option>
        <option value="Pending" ${ui.status === 'Pending' ? 'selected' : ''}>● Pending</option>
        <option value="OVERDUE" ${ui.status === 'OVERDUE' ? 'selected' : ''}>⚠ Overdue Jawaban</option>
        <option value="ENGAGEMENT" ${ui.status === 'ENGAGEMENT' ? 'selected' : ''}>📅 Ada Reminder Engagement</option>
      </select>
    </div>
    <div class="filter-group">
      <input type="text" id="global-search" placeholder="Cari pertanyaan, investor, tema, PIC..." value="${esc(ui.search)}" data-filter="search" style="min-width:220px;">
      ${(ui.source !== 'ALL' || ui.theme !== 'ALL' || ui.year !== 'ALL' || ui.quarter !== 'ALL' || ui.status !== 'ALL' || ui.search) ? `<button class="btn sm ghost" data-act="clear-filters">Reset</button>` : ''}
    </div>
  </div>`;
}

function renderPillarTabs() {
  const baseList = getFilteredQueries(true);
  const cntAll = baseList.length;
  const cntE = baseList.filter((q) => q.pillar === 'Environment').length;
  const cntS = baseList.filter((q) => q.pillar === 'Social').length;
  const cntG = baseList.filter((q) => q.pillar === 'Governance').length;

  const tabs = [
    ['ALL', `Semua Pilar`, cntAll],
    ['Environment', `Environment (E)`, cntE],
    ['Social', `Social (S)`, cntS],
    ['Governance', `Governance (G)`, cntG]
  ];
  return `<div class="tabs">
    ${tabs.map(([k, lbl, c]) => `<button class="tab ${ui.pillar === k ? 'on' : ''}" data-act="set-pillar" data-v="${k}">${lbl} <span class="cnt">${c}</span></button>`).join('')}
  </div>`;
}

// ---------------- VIEW 1: EXECUTIVE DASHBOARD ----------------
function viewDashboard() {
  const list = getFilteredQueries();
  const total = list.length;
  const envCount = list.filter((q) => q.pillar === 'Environment').length;
  const socCount = list.filter((q) => q.pillar === 'Social').length;
  const govCount = list.filter((q) => q.pillar === 'Governance').length;
  const answered = list.filter((q) => q.status === 'Answered').length;
  const unanswered = total - answered;
  const overdueList = list.filter(isOverdue);
  const engList = list.filter(hasActiveEngagement).sort((a, b) => (a.engagementDate || '').localeCompare(b.engagementDate || ''));
  const respRate = total ? Math.round((answered / total) * 100) : 0;
  const uniqueInv = new Set(list.map((q) => q.investor)).size;

  const themeMap = {};
  list.forEach((q) => {
    const cleanT = stripTaxonomyCode(q.theme);
    if (!themeMap[cleanT]) themeMap[cleanT] = { theme: cleanT, pillar: q.pillar, count: 0, invs: new Set() };
    themeMap[cleanT].count++;
    themeMap[cleanT].invs.add(q.investor);
  });
  const topThemes = Object.values(themeMap).sort((a, b) => b.count - a.count);
  const top1 = topThemes[0];

  const monthMap = {};
  list.forEach((q) => {
    const m = q.date ? q.date.slice(0, 7) : 'Unknown';
    monthMap[m] = (monthMap[m] || 0) + 1;
  });
  const months = Object.keys(monthMap).sort();
  const maxMonthVal = Math.max(1, ...Object.values(monthMap));

  const picPendingMap = {};
  list.filter((q) => q.status !== 'Answered').forEach((q) => {
    if (!picPendingMap[q.pic]) picPendingMap[q.pic] = { pic: q.pic, count: 0, overdue: 0 };
    picPendingMap[q.pic].count++;
    if (isOverdue(q)) picPendingMap[q.pic].overdue++;
  });
  const pendingPics = Object.values(picPendingMap).sort((a, b) => b.overdue - a.overdue || b.count - a.count);

  return `
    ${renderOneDriveBar()}
    ${renderFilterBar()}
    ${renderPillarTabs()}

    <div class="kpi-grid">
      <div class="kpi-card navy">
        <div class="kpi-top">Total Pertanyaan (${ui.quarter === 'ALL' ? 'Periode Aktif' : `Akumulasi ${ui.quarter}`})</div>
        <div class="kpi-hero"><span class="kpi-num">${total}</span><span class="kpi-unit">pertanyaan</span></div>
        <div class="kpi-sub"><b>${uniqueInv}</b> Investor/CRA · E: <b>${envCount}</b> | S: <b>${socCount}</b> | G: <b>${govCount}</b></div>
      </div>
      <div class="kpi-card green">
        <div class="kpi-top">Sudah Dijawab (Response Rate)</div>
        <div class="kpi-hero"><span class="kpi-num">${respRate}%</span><span class="kpi-unit">(${answered}/${total})</span></div>
        <div class="kpi-sub"><b>${unanswered}</b> pertanyaan terbuka · <b>${engList.length}</b> jadwal engagement</div>
      </div>
      <div class="kpi-card gold">
        <div class="kpi-top">Topik Paling Banyak Ditanyakan</div>
        <div class="kpi-hero"><span class="kpi-num sm-txt">${top1 ? esc(top1.theme) : '–'}</span></div>
        <div class="kpi-sub">${top1 ? `<b>${top1.count} pertanyaan</b> dari <b>${top1.invs.size}</b> institusi` : 'Belum ada data'}</div>
      </div>
      <div class="kpi-card ${overdueList.length ? 'red' : 'green'}">
        <div class="kpi-top">Monitoring Deadline Jawaban</div>
        <div class="kpi-hero"><span class="kpi-num" style="color:${overdueList.length ? 'var(--red)' : 'var(--green)'}">${overdueList.length}</span><span class="kpi-unit">overdue</span></div>
        <div class="kpi-sub">${overdueList.length ? 'Segera kirim email reminder ke PIC' : 'Semua deadline jawaban aman'}</div>
      </div>
    </div>

    ${engList.length ? `
    <section class="card eng-card">
      <div class="card-head">
        <div>
          <h2>📅 Reminder Engagement &amp; Follow-Up Investor (${engList.length} Jadwal Aktif)</h2>
          <div class="muted small">Daftar permintaan 1-on-1 meeting, update call, atau follow-up khusus yang diminta investor</div>
        </div>
      </div>
      <div class="scroll"><table class="tbl">
        <thead>
          <tr><th>Target Tanggal</th><th>Investor / CRA</th><th>Agenda / Permintaan Engagement</th><th>PIC / Kontak</th><th>Status</th><th>Aksi</th></tr>
        </thead>
        <tbody>
          ${engList.map((q) => {
            const past = q.engagementDate < todayStr();
            const soon = isEngagementDueSoon(q);
            return `<tr>
              <td style="white-space:nowrap;">
                <div class="b" style="color:${past ? 'var(--red)' : soon ? '#B45309' : 'var(--navy)'}">${esc(q.engagementDate)}</div>
                <div class="small muted">${past ? 'Lewat jadwal' : soon ? 'Segera (≤ 7 hari)' : 'Terjadwal'}</div>
              </td>
              <td><div class="b">${esc(q.investor)}</div><div class="muted small">${esc(q.id)} · ${esc(q.pillar)}</div></td>
              <td>
                <div class="b">${esc(q.engagementTitle || 'Follow-up / Engagement Request')}</div>
                <div class="small muted">${esc(q.engagementNote || q.question.slice(0, 110))}</div>
              </td>
              <td><div class="b">${esc(q.pic)}</div><div class="muted small">${esc(q.engagementContact || '')}</div></td>
              <td><span class="pill ${past ? 'bad' : 'warn'}">${esc(q.engagementStatus || 'Scheduled')}</span></td>
              <td style="white-space:nowrap;">
                <div style="display:flex;gap:5px;flex-wrap:wrap;">
                  <button class="btn sm navy" data-act="open-eng" data-v="${esc(q.id)}">📅 Kelola / Email</button>
                  <button class="btn sm" data-act="done-eng" data-v="${esc(q.id)}">✓ Selesai</button>
                </div>
              </td>
            </tr>`;
          }).join('')}
        </tbody>
      </table></div>
    </section>` : ''}

    <div class="grid-2">
      <section class="card">
        <div class="card-head">
          <div>
            <h2>Jumlah Pertanyaan per Bulan</h2>
            <div class="muted small">${esc(periodLabel())} · Menampilkan ${months.length} bulan aktif</div>
          </div>
        </div>
        ${months.length ? `<div class="vchart">
          ${months.map((m) => {
            const val = monthMap[m];
            const pct = Math.max(8, Math.round((val / maxMonthVal) * 100));
            const isPeak = val === maxMonthVal && val > 0;
            return `<div class="vbar-col">
              <div class="vbar-val">${val}</div>
              <div class="vbar ${isPeak ? 'peak' : ''}" style="height:${pct}%"></div>
              <div class="vbar-lbl">${m}</div>
            </div>`;
          }).join('')}
        </div>` : '<p class="muted">Tidak ada data pada periode ini.</p>'}
      </section>

      <section class="card">
        <div class="card-head">
          <div>
            <h2>Topik Paling Banyak Ditanyakan</h2>
            <div class="muted small">Distribusi topik bersih (tanpa kode taksonomi)</div>
          </div>
        </div>
        ${topThemes.length ? `<div class="hbar-list">
          ${topThemes.slice(0, 8).map((t, idx) => {
            const pct = Math.max(5, Math.round((t.count / topThemes[0].count) * 100));
            const cls = idx === 0 ? 'top1' : idx === 1 ? 'top2' : '';
            const isSelectedTheme = ui.theme === t.theme;
            return `<div class="hbar-row" data-act="toggle-theme" data-v="${esc(t.theme)}" style="cursor:pointer;${isSelectedTheme ? 'background:#FEF3C7;border-radius:8px;padding:3px 6px;' : ''}" title="Klik untuk filter topik: ${esc(t.theme)}">
              <div class="hbar-lbl">${isSelectedTheme ? '✓ ' : ''}${esc(t.theme)}</div>
              <div class="hbar-track"><div class="hbar-fill ${cls}" style="width:${pct}%"></div></div>
              <div class="hbar-num">${t.count} <span class="muted small">(${t.invs.size})</span></div>
            </div>`;
          }).join('')}
        </div>
        <div class="insight-box">
          <b>Key Insight:</b> Topik <b>"${esc(top1.theme)}"</b> mendominasi perhatian investor dengan <b>${top1.count} pertanyaan</b> dari <b>${top1.invs.size} institusi</b>.
        </div>` : '<p class="muted">Belum ada data topik.</p>'}
      </section>
    </div>

    <section class="card">
      <div class="card-head">
        <div>
          <h2>Monitoring Pertanyaan Belum Terjawab &amp; Generator Email Reminder PIC</h2>
          <div class="muted small">Klik tombol PIC di bawah ini untuk membuat email reminder otomatis berisi daftar pertanyaan yang belum selesai</div>
        </div>
      </div>
      ${pendingPics.length ? `
        <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px;">
          ${pendingPics.map((p) => `
            <button class="btn sm ${p.overdue ? 'danger' : 'navy'}" data-act="open-reminder" data-v="${esc(p.pic)}">
              ✉ Reminder ${esc(p.pic)} (${p.count}${p.overdue ? ` · ${p.overdue} Overdue` : ''})
            </button>
          `).join('')}
        </div>
        ${renderQueryTable(list.filter((q) => q.status !== 'Answered'), true)}
      ` : '<p class="pill ok">✓ Seluruh pertanyaan pada filter ini sudah terjawab!</p>'}
    </section>
  `;
}

// ---------------- VIEW 2: MASTER LONG LIST ----------------
function viewLonglist() {
  const list = getFilteredQueries();
  return `
    ${renderOneDriveBar()}
    ${renderFilterBar()}
    ${renderPillarTabs()}
    <section class="card">
      <div class="card-head">
        <div>
          <h2>Master Long List Pertanyaan Investor (${list.length})</h2>
          <div class="muted small">Centang beberapa baris untuk hapus massal, atau gunakan tombol <b>Edit</b>, <b>📅 Engagement</b>, dan <b>🗑 Hapus</b> di tiap baris</div>
        </div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          ${list.length ? `<button class="btn danger" data-act="delete-filtered">🗑 Hapus Semua Hasil Filter (${list.length})</button>` : ''}
          <a href="#/input" class="btn primary">+ Tambah Pertanyaan</a>
        </div>
      </div>
      ${renderQueryTable(list, true)}
    </section>
  `;
}

function renderQueryTable(list, paginate = false) {
  if (!list.length) return '<p class="muted">Tidak ada pertanyaan yang cocok dengan filter saat ini.</p>';
  const totalPages = paginate ? Math.max(1, Math.ceil(list.length / ui.pageSize)) : 1;
  if (ui.page > totalPages) ui.page = totalPages;
  const slice = paginate ? list.slice((ui.page - 1) * ui.pageSize, ui.page * ui.pageSize) : list;

  const selectedCount = ui.selectedIds.size;
  const bulkBar = selectedCount > 0 ? `
    <div class="bulk-bar">
      <div><b>${selectedCount}</b> pertanyaan dipilih</div>
      <div style="display:flex;gap:8px;">
        <button class="btn sm" data-act="clear-select">Batal Pilih</button>
        <button class="btn sm danger" data-act="delete-selected">🗑 Hapus ${selectedCount} Pertanyaan Terpilih</button>
      </div>
    </div>` : '';

  const allOnPageSelected = slice.length > 0 && slice.every((q) => ui.selectedIds.has(q.id));

  const pager = (paginate && totalPages > 1) ? `
    <div style="display:flex;justify-content:space-between;align-items:center;margin-top:14px;flex-wrap:wrap;gap:10px;">
      <div class="muted small">Menampilkan ${(ui.page - 1) * ui.pageSize + 1}–${Math.min(ui.page * ui.pageSize, list.length)} dari <b>${list.length}</b> pertanyaan</div>
      <div style="display:flex;gap:6px;">
        <button class="btn sm" data-act="page-prev" ${ui.page <= 1 ? 'disabled' : ''}>← Sebelumnya</button>
        <span class="pill neutral">Hal ${ui.page} / ${totalPages}</span>
        <button class="btn sm" data-act="page-next" ${ui.page >= totalPages ? 'disabled' : ''}>Berikutnya →</button>
      </div>
    </div>` : '';

  return `${bulkBar}<div class="scroll"><table class="tbl">
    <thead>
      <tr>
        <th style="width:32px;"><input type="checkbox" ${allOnPageSelected ? 'checked' : ''} data-act="toggle-page-select" title="Pilih semua di halaman ini"></th>
        <th>ID &amp; Pilar</th>
        <th>Investor / CRA</th>
        <th>Tgl Masuk</th>
        <th>Tema &amp; Pertanyaan</th>
        <th>PIC &amp; Engagement</th>
        <th>Deadline</th>
        <th>Status</th>
        <th>Aksi</th>
      </tr>
    </thead>
    <tbody>
      ${slice.map((q) => {
        const od = isOverdue(q);
        const soon = isDueSoon(q);
        const cleanTheme = stripTaxonomyCode(q.theme);
        const checked = ui.selectedIds.has(q.id);
        const stBadge = q.status === 'Answered'
          ? `<span class="pill ok">✓ Answered</span>`
          : od
            ? `<span class="pill bad">⚠ Overdue</span>`
            : q.status === 'In Progress'
              ? `<span class="pill warn">⏳ In Progress</span>`
              : `<span class="pill neutral">● Pending</span>`;
        const engBadge = q.engagementDate
          ? `<div style="margin-top:5px;"><span class="pill badge-eng ${q.engagementStatus === 'Done' ? 'done' : ''}">📅 Eng: ${esc(q.engagementDate)} (${esc(q.engagementStatus || 'Scheduled')})</span></div>`
          : '';
        return `<tr class="${od ? 'overdue-row' : ''}">
          <td><input type="checkbox" ${checked ? 'checked' : ''} data-sel-id="${esc(q.id)}"></td>
          <td>
            <div class="b">${esc(q.id)}</div>
            <div style="margin-top:4px;">${pillarBadge(q.pillar)}</div>
          </td>
          <td>
            <div class="b">${esc(q.investor)}</div>
            <div class="muted small">${esc(q.investorType || 'Investor')}</div>
          </td>
          <td style="white-space:nowrap;">${esc(q.date)}</td>
          <td style="max-width:380px;">
            <div class="small b" style="color:var(--teal-dark);margin-bottom:3px;">${esc(cleanTheme)}</div>
            <div>${esc(q.question)}</div>
            ${q.answer ? `<div class="small muted" style="margin-top:6px;background:#F8FAFC;padding:6px 8px;border-radius:6px;"><b>Jawaban:</b> ${esc(q.answer.length > 200 ? q.answer.slice(0, 197) + '…' : q.answer)}</div>` : ''}
            ${engBadge}
          </td>
          <td>
            <div class="b">${esc(q.pic)}</div>
            <div class="muted small">${esc(q.sourceSheet || '')}</div>
          </td>
          <td style="white-space:nowrap;">
            <div class="${od ? 'b' : ''}" style="color:${od ? 'var(--red)' : soon ? '#B45309' : 'inherit'}">${esc(q.deadline || '–')}</div>
            ${od ? '<div class="small" style="color:var(--red);">Lewat batas</div>' : soon ? '<div class="small" style="color:#B45309;">H-3 Deadline</div>' : ''}
          </td>
          <td>${stBadge}</td>
          <td style="white-space:nowrap;">
            <div style="display:flex;flex-direction:column;gap:4px;">
              <button class="btn sm" data-act="edit-query" data-v="${esc(q.id)}">✎ Edit / Jawab</button>
              <button class="btn sm" style="background:#FFFBEB;border-color:#FDE68A;color:#92400E;" data-act="open-eng" data-v="${esc(q.id)}">📅 Engagement</button>
              ${q.status !== 'Answered' ? `<button class="btn sm navy" data-act="open-reminder" data-v="SINGLE:${esc(q.id)}">✉ Reminder PIC</button>` : ''}
              <button class="btn sm danger" data-act="delete-query" data-v="${esc(q.id)}">🗑 Hapus</button>
            </div>
          </td>
        </tr>`;
      }).join('')}
    </tbody>
  </table></div>${pager}`;
}

// ---------------- VIEW 3: INPUT, DATASET & HISTORY UPLOAD ----------------
function viewInput() {
  const allThemes = [...new Set([...ENV_THEMES, ...SOC_THEMES, ...GOV_THEMES])];
  const datasets = getAvailableSources();
  const history = S.uploadHistory || [];

  return `
    <div class="grid-2">
      <section class="card">
        <div class="card-head">
          <div>
            <h2>1. Import / Tambah dari Excel (.xlsx)</h2>
            <div class="muted small">Unggah file Excel baru — tercatat otomatis di Riwayat Upload &amp; bisa dihapus kapan saja</div>
          </div>
        </div>
        <label class="drop" id="drop-excel">
          <div style="font-size:24px;">📊</div>
          <b>Klik atau Seret File Excel (.xlsx / .xls / .csv)</b>
          <span class="muted small">Mendukung <i>Dashboard_Investor_Queries</i> &amp; <i>Investor &amp; CRA Main Contact Database</i></span>
          <input type="file" id="file-excel" accept=".xlsx,.xls,.csv" hidden>
        </label>
      </section>

      <section class="card">
        <div class="card-head">
          <div>
            <h2>2. Ekstrak Pertanyaan dari Word (.docx)</h2>
            <div class="muted small">Otomatis membaca poin-poin pertanyaan dari notulensi rapat atau dokumen analis</div>
          </div>
        </div>
        <label class="drop" id="drop-word">
          <div style="font-size:24px;">📝</div>
          <b>Klik atau Seret File Microsoft Word (.docx)</b>
          <span class="muted small">Sistem otomatis mengelompokkan ke E / S / G &amp; menyarankan PIC penjawab</span>
          <input type="file" id="file-word" accept=".docx" hidden>
        </label>
      </section>
    </div>

    ${ui.wordPreview ? renderWordPreviewCard() : ''}

    <section class="card">
      <div class="card-head">
        <div>
          <h2>3. Riwayat Upload &amp; Manajemen Dataset (${datasets.length} Dataset Aktif)</h2>
          <div class="muted small">Lacak seluruh riwayat unggahan file dan hapus dataset tertentu beserta seluruh pertanyaannya jika sudah tidak diperlukan</div>
        </div>
      </div>
      ${datasets.length ? `
        <div style="margin-bottom:16px;">
          <div class="small b muted" style="margin-bottom:8px;">DATASET AKTIF SAAT INI (BERDASARKAN SUMBER):</div>
          <div class="scroll"><table class="tbl">
            <thead><tr><th>Nama Dataset</th><th>Jumlah Pertanyaan</th><th>Aksi</th></tr></thead>
            <tbody>
              ${datasets.map((d) => `<tr>
                <td class="b">${esc(d.name)}</td>
                <td><span class="pill info">${d.count} pertanyaan</span></td>
                <td><button class="btn sm danger" data-act="delete-dataset" data-v="${esc(d.name)}">🗑 Hapus Seluruh Dataset Ini</button></td>
              </tr>`).join('')}
            </tbody>
          </table></div>
        </div>` : '<p class="muted small">Tidak ada dataset aktif.</p>'}

      <div class="small b muted" style="margin-bottom:8px;">LOG HISTORY UPLOAD FILE:</div>
      ${history.length ? `<div class="scroll"><table class="tbl">
        <thead><tr><th>Waktu Upload</th><th>Nama File / Sumber</th><th>Tipe</th><th>Baris Masuk</th><th>Duplikat Dilewati</th><th>Aksi</th></tr></thead>
        <tbody>
          ${history.slice().reverse().map((h) => `<tr>
            <td style="white-space:nowrap;">${esc(h.uploadedAt ? new Date(h.uploadedAt).toLocaleString('id-ID') : '–')}</td>
            <td><div class="b">${esc(h.fileName || h.datasetName)}</div><div class="muted small">${esc(h.datasetName || '')}</div></td>
            <td><span class="pill neutral">${esc(h.type || 'Excel')}</span></td>
            <td class="b" style="color:var(--green);">+${h.addedCount ?? 0}</td>
            <td class="muted">${h.duplicateSkipped ?? 0}</td>
            <td>
              <div style="display:flex;gap:6px;flex-wrap:wrap;">
                ${h.batchId ? `<button class="btn sm danger" data-act="delete-batch" data-v="${esc(h.batchId)}">🗑 Hapus Batch Data</button>` : ''}
                <button class="btn sm ghost" data-act="del-hist-log" data-v="${esc(h.id)}">Hapus Log</button>
              </div>
            </td>
          </tr>`).join('')}
        </tbody>
      </table></div>` : '<p class="muted small">Belum ada riwayat upload.</p>'}
    </section>

    <section class="card">
      <div class="card-head">
        <div>
          <h2>4. Input Manual / Quick Paste Pertanyaan (+ Opsional Jadwal Engagement)</h2>
          <div class="muted small">Masukkan satu pertanyaan atau tempel beberapa baris sekaligus (1 baris = 1 pertanyaan)</div>
        </div>
      </div>
      <form id="manual-form">
        <div class="form-grid" style="margin-bottom:12px;">
          <div class="fld">
            <label>Nama Investor / CRA *</label>
            <input type="text" id="m-investor" required placeholder="Contoh: BlackRock / Fitch Ratings">
          </div>
          <div class="fld">
            <label>Tipe Entitas</label>
            <select id="m-type">
              <option value="Investor">Investor</option>
              <option value="CRA">CRA (Rating Agency)</option>
              <option value="Lender">Lender / Bank</option>
            </select>
          </div>
          <div class="fld">
            <label>Tanggal Masuk *</label>
            <input type="date" id="m-date" value="${todayStr()}" required>
          </div>
          <div class="fld">
            <label>Deadline Jawaban *</label>
            <input type="date" id="m-deadline" value="${new Date(Date.now() + 14 * 86400000).toISOString().slice(0, 10)}" required>
          </div>
          <div class="fld">
            <label>Pilar (E / S / G)</label>
            <select id="m-pillar">
              <option value="Auto">Auto-Detect dari Teks</option>
              <option value="Environment">Environment (E)</option>
              <option value="Social">Social (S)</option>
              <option value="Governance">Governance (G)</option>
            </select>
          </div>
          <div class="fld">
            <label>PIC / Fungsi Penjawab</label>
            <select id="m-pic">
              <option value="AUTO">Auto-Assign sesuai Tema</option>
              ${S.settings.pics.map((p) => `<option value="${esc(p.unit)}">${esc(p.unit)}</option>`).join('')}
            </select>
          </div>
        </div>
        <div class="form-grid" style="margin-bottom:12px;">
          <div class="fld">
            <label>Tema Spesifik (Opsional — kosongkan untuk Auto-Tagging)</label>
            <select id="m-theme">
              <option value="">-- Otomatis Deteksi Tema --</option>
              ${allThemes.map((t) => `<option value="${esc(t)}">${esc(t)}</option>`).join('')}
            </select>
          </div>
          <div class="fld">
            <label>Tanggal Reminder Engagement (Opsional — jika investor minta follow-up/call)</label>
            <input type="date" id="m-eng-date">
          </div>
          <div class="fld">
            <label>Agenda / Catatan Engagement (Opsional)</label>
            <input type="text" id="m-eng-title" placeholder="Contoh: 1-on-1 Update Call Q3 / Follow-up NZE">
          </div>
        </div>
        <div class="fld" style="margin-bottom:14px;">
          <label>Daftar Pertanyaan * (Pisahkan dengan Enter/baris baru jika lebih dari 1 pertanyaan)</label>
          <textarea id="m-questions" rows="4" required placeholder="Contoh:&#10;1. What is Pertamina's updated Capex allocation for NRE in 2027?&#10;2. How is the progress of ISO 37001 certification across subholdings?"></textarea>
        </div>
        <button type="submit" class="btn primary">+ Simpan ke Dashboard</button>
      </form>
    </section>
  `;
}

function renderWordPreviewCard() {
  const wp = ui.wordPreview;
  return `<section class="card" style="border:2px solid var(--teal);">
    <div class="card-head">
      <div>
        <h2>Preview Ekstraksi Dokumen Word: ${esc(wp.fileName)}</h2>
        <div class="muted small">Ditemukan ${wp.items.length} kandidat pertanyaan. Centang yang ingin dimasukkan ke dashboard.</div>
      </div>
      <button class="btn sm ghost" data-act="cancel-word">Tutup Preview</button>
    </div>
    <div class="form-grid" style="margin-bottom:14px;">
      <div class="fld"><label>Investor / CRA</label><input type="text" id="wp-investor" value="${esc(wp.investor)}"></div>
      <div class="fld"><label>Tanggal Masuk</label><input type="date" id="wp-date" value="${esc(wp.date)}"></div>
      <div class="fld"><label>Deadline</label><input type="date" id="wp-deadline" value="${esc(wp.deadline)}"></div>
    </div>
    <div class="scroll" style="margin-bottom:14px;">
      <table class="tbl">
        <thead><tr><th>Pilih</th><th>Pertanyaan Terdeteksi</th><th>Pilar</th><th>Saran Tema</th><th>Saran PIC</th></tr></thead>
        <tbody>
          ${wp.items.map((it, idx) => `<tr>
            <td><input type="checkbox" ${it.selected ? 'checked' : ''} data-wp-idx="${idx}"></td>
            <td><input type="text" value="${esc(it.question)}" data-wp-text="${idx}" style="width:100%;min-width:300px;"></td>
            <td>${pillarBadge(it.pillar)}</td>
            <td class="small">${esc(it.theme)}</td>
            <td class="small b">${esc(it.pic)}</td>
          </tr>`).join('')}
        </tbody>
      </table>
    </div>
    <button class="btn primary" data-act="commit-word">✓ Masukkan Pertanyaan Terpilih ke Dashboard</button>
  </section>`;
}

// ---------------- VIEW 4: SETTINGS & PIC ----------------
function viewSettings() {
  return `
    <section class="card">
      <div class="card-head"><h2>Profil Perusahaan &amp; Unit</h2></div>
      <div class="form-grid">
        <div class="fld"><label>Nama Perusahaan</label><input type="text" id="set-company" value="${esc(S.settings.company)}"></div>
        <div class="fld"><label>Divisi / Fungsi</label><input type="text" id="set-unit" value="${esc(S.settings.unit)}"></div>
      </div>
      <div style="margin-top:12px;"><button class="btn primary" data-act="save-company">Simpan Profil</button></div>
    </section>

    <section class="card">
      <div class="card-head">
        <div>
          <h2>Daftar Email PIC / Fungsi Penjawab (Untuk Email Reminder)</h2>
          <div class="muted small">Alamat email di bawah ini otomatis terisi saat Anda membuat Email Reminder</div>
        </div>
      </div>
      <div class="scroll">
        <table class="tbl">
          <thead><tr><th>Nama Fungsi / PIC</th><th>Alamat Email</th><th>Aksi</th></tr></thead>
          <tbody>
            ${S.settings.pics.map((p, idx) => `<tr>
              <td class="b">${esc(p.unit)}</td>
              <td><input type="email" value="${esc(p.email)}" data-pic-email="${idx}" style="min-width:260px;"></td>
              <td><button class="btn sm danger" data-act="del-pic" data-v="${idx}">Hapus</button></td>
            </tr>`).join('')}
          </tbody>
        </table>
      </div>
      <div class="form-grid" style="margin-top:14px;">
        <div class="fld"><label>Tambah Fungsi Baru</label><input type="text" id="new-pic-unit" placeholder="Nama Fungsi / Divisi"></div>
        <div class="fld"><label>Email Fungsi</label><input type="email" id="new-pic-email" placeholder="nama.fungsi@pertamina.com"></div>
      </div>
      <div style="margin-top:10px;"><button class="btn" data-act="add-pic">+ Tambah PIC</button></div>
    </section>

    <section class="card">
      <div class="card-head"><h2>Cadangan &amp; Reset Database (${S.queries.length} Baris Aktif)</h2></div>
      <div style="display:flex;gap:10px;flex-wrap:wrap;">
        <button class="btn" data-act="backup-json">Unduh Backup (.json)</button>
        <label class="btn">Pulihkan Backup (.json)<input type="file" id="restore-json" accept=".json" hidden></label>
        <button class="btn danger" data-act="reset-db">Reset ke Master Excel Awal (604 Baris)</button>
      </div>
    </section>
  `;
}

// ---------------- MODALS: EDIT QUERY, ENGAGEMENT REMINDER, & PIC EMAIL REMINDER ----------------
function renderEditModal() {
  if (!ui.editId) return '';
  const q = S.queries.find((x) => x.id === ui.editId);
  if (!q) return '';
  const allThemes = [...new Set([...ENV_THEMES, ...SOC_THEMES, ...GOV_THEMES])];
  return `<div class="modal-backdrop" id="modal-bg">
    <div class="modal">
      <div class="modal-head">
        <h3>Edit &amp; Update Jawaban (${esc(q.id)} · ${esc(q.investor)})</h3>
        <button class="close-x" data-act="close-modal">&times;</button>
      </div>
      <form id="edit-form">
        <div class="form-grid" style="margin-bottom:12px;">
          <div class="fld"><label>Pilar</label>
            <select id="e-pillar">
              <option value="Environment" ${q.pillar === 'Environment' ? 'selected' : ''}>Environment (E)</option>
              <option value="Social" ${q.pillar === 'Social' ? 'selected' : ''}>Social (S)</option>
              <option value="Governance" ${q.pillar === 'Governance' ? 'selected' : ''}>Governance (G)</option>
            </select>
          </div>
          <div class="fld"><label>Status Jawaban</label>
            <select id="e-status">
              <option value="Pending" ${q.status === 'Pending' ? 'selected' : ''}>Pending (Belum Dijawab)</option>
              <option value="In Progress" ${q.status === 'In Progress' ? 'selected' : ''}>In Progress (Draft / Review)</option>
              <option value="Answered" ${q.status === 'Answered' ? 'selected' : ''}>Answered (Sudah Dijawab)</option>
            </select>
          </div>
          <div class="fld"><label>PIC Penjawab</label>
            <input type="text" id="e-pic" value="${esc(q.pic)}">
          </div>
          <div class="fld"><label>Deadline Jawaban</label>
            <input type="date" id="e-deadline" value="${esc(q.deadline)}">
          </div>
        </div>
        <div class="fld" style="margin-bottom:12px;">
          <label>Tema</label>
          <input type="text" id="e-theme" list="theme-options" value="${esc(stripTaxonomyCode(q.theme))}">
          <datalist id="theme-options">${allThemes.map((t) => `<option value="${esc(t)}">`).join('')}</datalist>
        </div>
        <div class="fld" style="margin-bottom:12px;">
          <label>Pertanyaan</label>
          <textarea id="e-question" rows="3">${esc(q.question)}</textarea>
        </div>
        <div class="fld" style="margin-bottom:16px;">
          <label>Jawaban / Tanggapan Resmi</label>
          <textarea id="e-answer" rows="4" placeholder="Isi ringkasan jawaban atau posisi resmi Pertamina...">${esc(q.answer || '')}</textarea>
        </div>
        <div style="display:flex;justify-content:space-between;gap:10px;">
          <button type="button" class="btn danger" data-act="delete-query" data-v="${esc(q.id)}">🗑 Hapus Pertanyaan</button>
          <div style="display:flex;gap:8px;">
            <button type="button" class="btn" data-act="close-modal">Batal</button>
            <button type="submit" class="btn primary">Simpan Perubahan</button>
          </div>
        </div>
      </form>
    </div>
  </div>`;
}

function renderEngagementModal() {
  if (!ui.engModalId) return '';
  const q = S.queries.find((x) => x.id === ui.engModalId);
  if (!q) return '';

  const isEN = ui.engLang === 'EN';
  const engDate = q.engagementDate || new Date(Date.now() + 7 * 86400000).toISOString().slice(0, 10);
  const engTitle = q.engagementTitle || `Follow-Up Engagement & Update (${q.investor})`;
  const engContact = q.engagementContact || '';

  const subject = isEN
    ? `[ENGAGEMENT FOLLOW-UP] ${engTitle} – PT Pertamina (Persero)`
    : `[FOLLOW-UP ENGAGEMENT] ${engTitle} – PT Pertamina (Persero)`;

  const body = isEN
    ? `Dear ${q.investor} Team,

Following up on our recent discussion regarding "${stripTaxonomyCode(q.theme)}" (${q.id}), we would like to coordinate our upcoming engagement scheduled around ${engDate}.

Agenda / Reference:
- Topic: ${engTitle}
- Key Query: ${q.question}
${q.engagementNote ? `- Notes: ${q.engagementNote}
` : ''}
Please let us know your preferred time slot or any specific materials you would like us to prepare ahead of the session.

Best regards,
${S.settings.unit}
${S.settings.company}`
    : `Yth. Tim ${q.investor},

Menindaklanjuti diskusi kita sebelumnya terkait "${stripTaxonomyCode(q.theme)}" (${q.id}), bersama ini kami sampaikan pengingat dan koordinasi jadwal engagement/follow-up yang direncanakan pada ${engDate}.

Agenda / Referensi:
- Topik: ${engTitle}
- Pertanyaan Terkait: ${q.question}
${q.engagementNote ? `- Catatan: ${q.engagementNote}
` : ''}
Mohon konfirmasi ketersediaan waktu Bapak/Ibu atau materi tambahan yang diharapkan untuk dapat kami siapkan.

Terima kasih,
${S.settings.unit}
${S.settings.company}`;

  const mailtoHref = `mailto:${encodeURIComponent(engContact)}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;

  return `<div class="modal-backdrop" id="modal-bg">
    <div class="modal">
      <div class="modal-head">
        <h3>📅 Reminder Engagement Investor (${esc(q.investor)} · ${esc(q.id)})</h3>
        <button class="close-x" data-act="close-modal">&times;</button>
      </div>
      <form id="eng-form">
        <div class="form-grid" style="margin-bottom:12px;">
          <div class="fld">
            <label>Tanggal Target Engagement *</label>
            <input type="date" id="eng-date" value="${esc(engDate)}" required>
          </div>
          <div class="fld">
            <label>Status Engagement</label>
            <select id="eng-status">
              <option value="Scheduled" ${(q.engagementStatus || 'Scheduled') === 'Scheduled' ? 'selected' : ''}>Scheduled (Terjadwal)</option>
              <option value="Need Follow-Up" ${q.engagementStatus === 'Need Follow-Up' ? 'selected' : ''}>Need Follow-Up (Perlu Reminder)</option>
              <option value="Done" ${q.engagementStatus === 'Done' ? 'selected' : ''}>Done (Sudah Terlaksana)</option>
            </select>
          </div>
          <div class="fld">
            <label>Email Kontak Investor / PIC</label>
            <input type="email" id="eng-contact" value="${esc(engContact)}" placeholder="analyst@investor.com">
          </div>
          <div class="fld">
            <label>Judul / Jenis Engagement</label>
            <input type="text" id="eng-title" value="${esc(engTitle)}" placeholder="1-on-1 Call / Follow-up Update">
          </div>
        </div>
        <div class="fld" style="margin-bottom:12px;">
          <label>Catatan Permintaan Investor</label>
          <input type="text" id="eng-note" value="${esc(q.engagementNote || '')}" placeholder="Contoh: Investor meminta update setelah rilis SR atau putusan final">
        </div>
        <div style="display:flex;justify-content:space-between;gap:8px;margin-bottom:16px;padding-bottom:12px;border-bottom:1px solid var(--border);">
          ${q.engagementDate ? `<button type="button" class="btn sm danger" data-act="clear-eng" data-v="${esc(q.id)}">Hapus Jadwal Engagement</button>` : '<span></span>'}
          <button type="submit" class="btn primary">💾 Simpan Jadwal Reminder</button>
        </div>
      </form>

      <div>
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
          <span class="small b" style="color:var(--navy);">DRAF EMAIL FOLLOW-UP ENGAGEMENT:</span>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn sm ${!isEN ? 'navy' : ''}" data-act="eng-lang" data-v="ID">ID</button>
            <button type="button" class="btn sm ${isEN ? 'navy' : ''}" data-act="eng-lang" data-v="EN">EN</button>
          </div>
        </div>
        <textarea id="eng-body" rows="7" style="width:100%;margin-bottom:10px;">${esc(body)}</textarea>
        <div style="display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap;">
          <button type="button" class="btn" data-act="copy-eng-email" data-subj="${esc(subject)}">📋 Salin Draf Email</button>
          <a class="btn navy" href="${mailtoHref}">✉ Buka di Outlook / Mail</a>
        </div>
      </div>
    </div>
  </div>`;
}

function renderReminderModal() {
  if (!ui.reminderPic) return '';
  let targetItems = [];
  let picName = '';
  if (ui.reminderPic.startsWith('SINGLE:')) {
    const id = ui.reminderPic.slice(7);
    const item = S.queries.find((x) => x.id === id);
    if (item) { targetItems = [item]; picName = item.pic; }
  } else {
    picName = ui.reminderPic;
    targetItems = getFilteredQueries().filter((x) => x.pic === picName && x.status !== 'Answered');
  }
  if (!targetItems.length) return '';

  const picObj = S.settings.pics.find((p) => p.unit.toLowerCase() === picName.toLowerCase());
  const toEmail = (targetItems[0] && targetItems[0].picEmail) || (picObj && picObj.email) || '';

  const isEN = ui.reminderLang === 'EN';
  const subject = isEN
    ? `[REMINDER] Action Required: Investor ESG & Governance Queries (${picName}) – ${targetItems.length} Outstanding Item(s)`
    : `[REMINDER] Mohon Tindak Lanjut Jawaban Pertanyaan Investor (${picName}) – ${targetItems.length} Pertanyaan`;

  const bulletList = targetItems.map((q, idx) => (
    isEN
      ? `${idx + 1}. [${q.id} | ${q.investor} | Deadline: ${q.deadline}${isOverdue(q) ? ' - OVERDUE' : ''}]\n   Topic: ${stripTaxonomyCode(q.theme)}\n   Question: ${q.question}`
      : `${idx + 1}. [${q.id} | ${q.investor} | Deadline: ${q.deadline}${isOverdue(q) ? ' - LEWAT DEADLINE' : ''}]\n   Tema: ${stripTaxonomyCode(q.theme)}\n   Pertanyaan: ${q.question}`
  )).join('\n\n');

  const body = isEN
    ? `Dear ${picName} Team,\n\nWe kindly follow up on the outstanding investor/CRA queries assigned to your function that are approaching or past their response deadline:\n\n${bulletList}\n\nWe would appreciate it if you could share the official input/response by the stated deadline so we can consolidate our reply to the respective institutions.\n\nThank you for your support and collaboration.\n\nBest regards,\n${S.settings.unit}\n${S.settings.company}`
    : `Yth. Tim ${picName},\n\nBersama ini kami sampaikan pengingat (reminder) terkait tindak lanjut pertanyaan dari Investor / CRA yang ditujukan kepada fungsi Bapak/Ibu dan sedang mendekati/melewati batas waktu (deadline):\n\n${bulletList}\n\nMohon bantuan Bapak/Ibu untuk dapat mengirimkan draf tanggapan/data pendukung sesuai deadline di atas agar dapat segera kami sampaikan kepada pihak investor.\n\nAtas perhatian dan kerja sama Bapak/Ibu, kami ucapkan terima kasih.\n\nSalam hangat,\n${S.settings.unit}\n${S.settings.company}`;

  const mailtoHref = `mailto:${encodeURIComponent(toEmail)}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;

  return `<div class="modal-backdrop" id="modal-bg">
    <div class="modal">
      <div class="modal-head">
        <h3>✉ Generator Email Reminder PIC (${esc(picName)})</h3>
        <button class="close-x" data-act="close-modal">&times;</button>
      </div>
      <div style="display:flex;gap:8px;margin-bottom:12px;">
        <button class="btn sm ${!isEN ? 'navy' : ''}" data-act="rem-lang" data-v="ID">Bahasa Indonesia</button>
        <button class="btn sm ${isEN ? 'navy' : ''}" data-act="rem-lang" data-v="EN">English</button>
      </div>
      <div class="fld" style="margin-bottom:10px;">
        <label>Kepada (Email PIC)</label>
        <input type="email" id="rem-to" value="${esc(toEmail)}" placeholder="email.pic@pertamina.com">
      </div>
      <div class="fld" style="margin-bottom:10px;">
        <label>Subjek Email</label>
        <input type="text" id="rem-subj" value="${esc(subject)}">
      </div>
      <div class="fld" style="margin-bottom:14px;">
        <label>Isi Email Reminder (Siap Salin / Kirim)</label>
        <textarea id="rem-body" rows="11">${esc(body)}</textarea>
      </div>
      <div style="display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap;">
        <button class="btn" data-act="copy-email">📋 Salin Teks Email</button>
        <a class="btn primary" href="${mailtoHref}">✉ Buka di Outlook / Mail App</a>
      </div>
    </div>
  </div>`;
}

// ---------------- RENDER & EVENT HANDLERS ----------------
function render() {
  const active = document.activeElement;
  const keepSearchFocus = active && active.id === 'global-search';
  const selStart = keepSearchFocus ? active.selectionStart : null;
  const selEnd = keepSearchFocus ? active.selectionEnd : null;
  const scrollY = window.scrollY;

  const view = {
    dashboard: viewDashboard,
    longlist: viewLonglist,
    input: viewInput,
    settings: viewSettings
  }[ui.route] || viewDashboard;

  app.innerHTML = renderHeader()
    + `<main class="wrap main">${view()}</main>`
    + renderEditModal()
    + renderEngagementModal()
    + renderReminderModal()
    + (ui.toast ? `<div class="toast">${esc(ui.toast)}</div>` : '');

  if (keepSearchFocus) {
    const inp = document.getElementById('global-search');
    if (inp) {
      inp.focus();
      if (selStart !== null && selEnd !== null) {
        try { inp.setSelectionRange(selStart, selEnd); } catch (_) {}
      }
    }
  }
  window.scrollTo(0, scrollY);
}

document.addEventListener('click', async (e) => {
  if (e.target.id === 'modal-bg') { ui.editId = null; ui.reminderPic = null; ui.engModalId = null; render(); return; }
  const btn = e.target.closest('[data-act]');
  if (!btn) return;
  const act = btn.dataset.act, v = btn.dataset.v;

  if (act === 'set-pillar') { ui.pillar = v; ui.theme = 'ALL'; ui.page = 1; render(); }
  else if (act === 'toggle-theme') { ui.theme = (ui.theme === v ? 'ALL' : v); ui.page = 1; render(); }
  else if (act === 'page-prev') { if (ui.page > 1) { ui.page--; render(); } }
  else if (act === 'page-next') { ui.page++; render(); }
  else if (act === 'clear-filters') { ui.source = 'ALL'; ui.theme = 'ALL'; ui.year = 'ALL'; ui.quarter = 'ALL'; ui.status = 'ALL'; ui.search = ''; ui.page = 1; render(); }
  else if (act === 'edit-query') { ui.editId = v; render(); }
  else if (act === 'close-modal') { ui.editId = null; ui.reminderPic = null; ui.engModalId = null; render(); }
  else if (act === 'open-reminder') { ui.reminderPic = v; render(); }
  else if (act === 'rem-lang') { ui.reminderLang = v; render(); }
  else if (act === 'open-eng') { ui.engModalId = v; render(); }
  else if (act === 'eng-lang') { ui.engLang = v; render(); }
  else if (act === 'done-eng') {
    const q = S.queries.find((x) => x.id === v);
    if (q) { q.engagementStatus = 'Done'; saveState(S); toast(`Jadwal engagement ${q.investor} ditandai selesai.`); }
  }
  else if (act === 'clear-eng') {
    const q = S.queries.find((x) => x.id === v);
    if (q) { delete q.engagementDate; delete q.engagementTitle; delete q.engagementNote; delete q.engagementStatus; saveState(S); ui.engModalId = null; toast('Jadwal engagement dihapus.'); }
  }
  else if (act === 'copy-eng-email') {
    const subj = btn.dataset.subj;
    const body = document.getElementById('eng-body').value;
    await navigator.clipboard.writeText(`Subject: ${subj}\n\n${body}`);
    toast('Draf email engagement disalin ke clipboard!');
  }
  else if (act === 'copy-email') {
    const subj = document.getElementById('rem-subj').value;
    const body = document.getElementById('rem-body').value;
    await navigator.clipboard.writeText(`Subject: ${subj}\n\n${body}`);
    toast('Subjek & isi email reminder disalin ke clipboard!');
  }
  else if (act === 'delete-query') {
    if (confirm(`Hapus pertanyaan ${v}?`)) {
      S.queries = S.queries.filter((x) => x.id !== v);
      ui.selectedIds.delete(v);
      saveState(S); ui.editId = null; toast('Pertanyaan dihapus.');
    }
  }
  else if (act === 'toggle-page-select') {
    const list = getFilteredQueries();
    const slice = list.slice((ui.page - 1) * ui.pageSize, ui.page * ui.pageSize);
    const allSel = slice.every((q) => ui.selectedIds.has(q.id));
    slice.forEach((q) => { if (allSel) ui.selectedIds.delete(q.id); else ui.selectedIds.add(q.id); });
    render();
  }
  else if (act === 'clear-select') { ui.selectedIds.clear(); render(); }
  else if (act === 'delete-selected') {
    const cnt = ui.selectedIds.size;
    if (cnt && confirm(`Yakin hapus ${cnt} pertanyaan yang dipilih?`)) {
      S.queries = S.queries.filter((x) => !ui.selectedIds.has(x.id));
      ui.selectedIds.clear();
      saveState(S); toast(`${cnt} pertanyaan berhasil dihapus.`);
    }
  }
  else if (act === 'delete-filtered') {
    const list = getFilteredQueries();
    if (list.length && confirm(`Yakin hapus SELURUH ${list.length} pertanyaan yang tampil di filter saat ini?`)) {
      const delSet = new Set(list.map((x) => x.id));
      S.queries = S.queries.filter((x) => !delSet.has(x.id));
      ui.selectedIds.clear();
      saveState(S); toast(`${delSet.size} pertanyaan berhasil dihapus.`);
    }
  }
  else if (act === 'delete-dataset') {
    const count = S.queries.filter((q) => (q.sourceSheet || 'Lainnya') === v).length;
    if (confirm(`Hapus seluruh dataset "${v}" (${count} pertanyaan)?`)) {
      S.queries = S.queries.filter((q) => (q.sourceSheet || 'Lainnya') !== v);
      if (ui.source === v) ui.source = 'ALL';
      ui.selectedIds.clear();
      saveState(S); toast(`Dataset "${v}" (${count} pertanyaan) dihapus.`);
    }
  }
  else if (act === 'delete-batch') {
    const count = S.queries.filter((q) => q.uploadBatchId === v).length;
    if (confirm(`Hapus semua data dari batch upload ini (${count} pertanyaan)?`)) {
      S.queries = S.queries.filter((q) => q.uploadBatchId !== v);
      S.uploadHistory = (S.uploadHistory || []).filter((h) => h.batchId !== v);
      saveState(S); toast(`Batch upload (${count} pertanyaan) berhasil dihapus.`);
    }
  }
  else if (act === 'del-hist-log') {
    S.uploadHistory = (S.uploadHistory || []).filter((h) => h.id !== v);
    saveState(S); toast('Catatan riwayat upload dihapus.');
  }
  else if (act === 'export-excel') {
    const list = getFilteredQueries();
    exportToExcel(list, { company: S.settings.company, unit: S.settings.unit, periodLabel: periodLabel() });
    toast(`File Excel (${list.length} pertanyaan) berhasil diunduh!`);
  }
  else if (act === 'export-ppt') {
    const list = getFilteredQueries();
    await exportToPpt(list, { company: S.settings.company, unit: S.settings.unit, periodLabel: periodLabel() });
    toast(`Deck PowerPoint (${periodLabel()}) berhasil diunduh!`);
  }
  else if (act === 'cancel-word') { ui.wordPreview = null; render(); }
  else if (act === 'commit-word') {
    const wp = ui.wordPreview;
    if (!wp) return;
    const inv = document.getElementById('wp-investor').value.trim() || 'Investor (Word Import)';
    const date = document.getElementById('wp-date').value || todayStr();
    const deadline = document.getElementById('wp-deadline').value || todayStr();
    const batchId = `BATCH-${Date.now()}`;
    const srcLabel = `Word: ${wp.fileName}`;
    let added = 0;
    wp.items.forEach((it, idx) => {
      if (!it.selected) return;
      const qText = document.querySelector(`[data-wp-text="${idx}"]`).value.trim();
      if (!qText) return;
      const prefix = it.pillar === 'Environment' ? 'E' : it.pillar === 'Social' ? 'S' : 'G';
      S.queries.unshift({
        id: `${prefix}${Math.floor(100 + Math.random() * 900)}`,
        pillar: it.pillar,
        investor: inv,
        investorType: 'Investor',
        date,
        theme: stripTaxonomyCode(it.theme),
        subtopic: '',
        posisi: '',
        question: qText,
        pic: it.pic,
        picEmail: '',
        deadline,
        status: 'Pending',
        answer: '',
        answeredDate: '',
        sourceSheet: srcLabel,
        uploadBatchId: batchId,
        includeFlag: 'Include'
      });
      added++;
    });
    if (!Array.isArray(S.uploadHistory)) S.uploadHistory = [];
    S.uploadHistory.push({
      id: `HIST-${Date.now()}`,
      batchId,
      datasetName: srcLabel,
      fileName: wp.fileName,
      type: 'Word (.docx)',
      uploadedAt: new Date().toISOString(),
      addedCount: added,
      duplicateSkipped: 0
    });
    saveState(S);
    ui.wordPreview = null;
    ui.route = 'dashboard';
    location.hash = '#/dashboard';
    toast(`${added} pertanyaan dari Word berhasil ditambahkan!`);
  }
  else if (act === 'save-company') {
    S.settings.company = document.getElementById('set-company').value.trim();
    S.settings.unit = document.getElementById('set-unit').value.trim();
    saveState(S); toast('Profil perusahaan disimpan.');
  }
  else if (act === 'add-pic') {
    const unit = document.getElementById('new-pic-unit').value.trim();
    const email = document.getElementById('new-pic-email').value.trim();
    if (!unit) return;
    S.settings.pics.push({ unit, email });
    saveState(S); toast('PIC baru ditambahkan.');
  }
  else if (act === 'del-pic') {
    S.settings.pics.splice(+v, 1);
    saveState(S); toast('PIC dihapus.');
  }
  else if (act === 'od-create') {
    try {
      await linkNewOneDriveFile(S);
      toast('Terhubung! File master OneDrive dibuat & auto-save aktif.');
    } catch (err) {
      if (err.name !== 'AbortError') toast('Gagal menghubungkan OneDrive: ' + err.message);
    }
  }
  else if (act === 'od-open') {
    try {
      const loaded = await openExistingOneDriveFile();
      S = loaded;
      saveState(S);
      toast(`Berhasil memuat ${S.queries.length} pertanyaan terbaru dari OneDrive!`);
    } catch (err) {
      if (err.name !== 'AbortError') toast('Gagal membuka file OneDrive: ' + err.message);
    }
  }
  else if (act === 'od-pull') {
    try {
      const loaded = await readStateFromOneDrive();
      S = loaded;
      saveState(S);
      toast(`Data diperbarui dari OneDrive (${S.queries.length} pertanyaan).`);
    } catch (err) {
      toast('Gagal memuat dari OneDrive: ' + err.message);
    }
  }
  else if (act === 'od-push') {
    const ok = await writeStateToOneDrive(S);
    toast(ok ? 'Seluruh data berhasil disimpan ke file OneDrive!' : 'Gagal menyimpan. Klik "Buka File Master di OneDrive" untuk memberi izin akses.');
  }
  else if (act === 'od-unlink') {
    await clearSavedOneDriveHandle();
    toast('Koneksi file OneDrive diputus.');
  }
  else if (act === 'backup-json') { exportJsonBackup(S); }
  else if (act === 'reset-db') {
    if (confirm('Kembalikan database ke master lengkap dari kedua file Excel (604 baris)?')) { S = resetToSeed(); toast('Database dipulihkan ke master lengkap.'); }
  }
});

document.addEventListener('change', async (e) => {
  const t = e.target;
  if (t.dataset.filter) {
    ui[t.dataset.filter] = t.value;
    ui.page = 1;
    render();
    return;
  }
  if (t.dataset.selId) {
    if (t.checked) ui.selectedIds.add(t.dataset.selId);
    else ui.selectedIds.delete(t.dataset.selId);
    render();
    return;
  }
  if (t.dataset.wpIdx != null) {
    ui.wordPreview.items[+t.dataset.wpIdx].selected = t.checked;
    return;
  }
  if (t.dataset.picEmail != null) {
    S.settings.pics[+t.dataset.picEmail].email = t.value.trim();
    saveState(S);
    toast('Email PIC diperbarui.');
    return;
  }
  if (t.id === 'file-excel' && t.files[0]) {
    const file = t.files[0];
    try {
      const batchId = `BATCH-${Date.now()}`;
      const rows = await parseExcelFile(file, batchId);
      if (!rows.length) { toast('Tidak ditemukan baris pertanyaan valid di file Excel.'); return; }
      const existingKeys = new Set(S.queries.map((x) => `${x.investor}||${x.question.slice(0, 60)}`));
      const fresh = rows.filter((x) => !existingKeys.has(`${x.investor}||${x.question.slice(0, 60)}`));
      const dupCount = rows.length - fresh.length;
      S.queries = [...fresh, ...S.queries];
      if (!Array.isArray(S.uploadHistory)) S.uploadHistory = [];
      S.uploadHistory.push({
        id: `HIST-${Date.now()}`,
        batchId,
        datasetName: fresh[0] ? fresh[0].sourceSheet : file.name,
        fileName: file.name,
        type: 'Excel (.xlsx)',
        uploadedAt: new Date().toISOString(),
        addedCount: fresh.length,
        duplicateSkipped: dupCount
      });
      saveState(S);
      ui.route = 'dashboard';
      location.hash = '#/dashboard';
      toast(`Upload selesai! ${fresh.length} baris baru masuk (${dupCount} duplikat dilewati).`);
    } catch (err) {
      toast('Gagal membaca Excel: ' + err.message);
    }
    t.value = '';
  }
  if (t.id === 'file-word' && t.files[0]) {
    try {
      const items = await parseWordFile(t.files[0]);
      if (!items.length) { toast('Tidak ditemukan poin pertanyaan di dokumen Word.'); return; }
      const d = new Date(); d.setDate(d.getDate() + 14);
      ui.wordPreview = {
        fileName: t.files[0].name,
        investor: t.files[0].name.replace(/\.docx$/i, '').replace(/[_\-]+/g, ' '),
        date: todayStr(),
        deadline: d.toISOString().slice(0, 10),
        items
      };
      render();
    } catch (err) {
      toast('Gagal membaca Word: ' + err.message);
    }
    t.value = '';
  }
  if (t.id === 'restore-json' && t.files[0]) {
    try {
      const txt = await t.files[0].text();
      const parsed = JSON.parse(txt);
      if (parsed && Array.isArray(parsed.queries)) {
        S = parsed; saveState(S); toast('Backup berhasil dipulihkan!');
      }
    } catch (err) { toast('File backup tidak valid.'); }
    t.value = '';
  }
});

document.addEventListener('input', (e) => {
  if (e.target.dataset.filter === 'search') {
    ui.search = e.target.value;
    ui.page = 1;
    render();
  }
});

document.addEventListener('submit', (e) => {
  if (e.target.id === 'manual-form') {
    e.preventDefault();
    const investor = document.getElementById('m-investor').value.trim();
    const investorType = document.getElementById('m-type').value;
    const date = document.getElementById('m-date').value;
    const deadline = document.getElementById('m-deadline').value;
    const prefPillar = document.getElementById('m-pillar').value;
    const prefPic = document.getElementById('m-pic').value;
    const prefTheme = stripTaxonomyCode(document.getElementById('m-theme').value);
    const engDate = document.getElementById('m-eng-date').value;
    const engTitle = document.getElementById('m-eng-title').value.trim();
    const rawLines = document.getElementById('m-questions').value
      .split(/\r?\n+/)
      .map((l) => l.replace(/^[\s\d\.\-\*\)]+/, '').trim())
      .filter((l) => l.length > 3);

    rawLines.forEach((qText) => {
      const cls = autoClassify(qText + ' ' + prefTheme, prefPillar);
      const pillar = prefPillar === 'Auto' ? cls.pillar : prefPillar;
      const prefix = pillar === 'Environment' ? 'E' : pillar === 'Social' ? 'S' : 'G';
      S.queries.unshift({
        id: `${prefix}${Math.floor(100 + Math.random() * 900)}`,
        pillar,
        investor,
        investorType,
        date,
        theme: prefTheme || cls.theme,
        subtopic: '',
        posisi: '',
        question: qText,
        pic: prefPic === 'AUTO' ? cls.pic : prefPic,
        picEmail: '',
        deadline,
        status: 'Pending',
        answer: '',
        answeredDate: '',
        engagementDate: engDate || '',
        engagementTitle: engTitle || (engDate ? `Follow-up Engagement (${investor})` : ''),
        engagementStatus: engDate ? 'Scheduled' : '',
        sourceSheet: 'Manual Input',
        includeFlag: 'Include'
      });
    });
    saveState(S);
    ui.route = 'dashboard';
    location.hash = '#/dashboard';
    toast(`${rawLines.length} pertanyaan berhasil ditambahkan!`);
  }
  else if (e.target.id === 'edit-form') {
    e.preventDefault();
    const q = S.queries.find((x) => x.id === ui.editId);
    if (!q) return;
    q.pillar = document.getElementById('e-pillar').value;
    q.status = document.getElementById('e-status').value;
    q.pic = document.getElementById('e-pic').value.trim();
    q.deadline = document.getElementById('e-deadline').value;
    q.theme = stripTaxonomyCode(document.getElementById('e-theme').value.trim());
    q.question = document.getElementById('e-question').value.trim();
    q.answer = document.getElementById('e-answer').value.trim();
    if (q.status === 'Answered' && !q.answeredDate) q.answeredDate = todayStr();
    saveState(S);
    ui.editId = null;
    toast(`Pertanyaan ${q.id} diperbarui.`);
  }
  else if (e.target.id === 'eng-form') {
    e.preventDefault();
    const q = S.queries.find((x) => x.id === ui.engModalId);
    if (!q) return;
    q.engagementDate = document.getElementById('eng-date').value;
    q.engagementStatus = document.getElementById('eng-status').value;
    q.engagementContact = document.getElementById('eng-contact').value.trim();
    q.engagementTitle = document.getElementById('eng-title').value.trim();
    q.engagementNote = document.getElementById('eng-note').value.trim();
    saveState(S);
    ui.engModalId = null;
    toast(`Reminder engagement untuk ${q.investor} (${q.engagementDate}) disimpan!`);
  }
});

function syncRoute() {
  const r = (location.hash.replace(/^#\/?/, '') || 'dashboard').split('/')[0];
  ui.route = ['dashboard', 'longlist', 'input', 'settings'].includes(r) ? r : 'dashboard';
  render();
}
window.addEventListener('hashchange', syncRoute);
initOneDriveHandle().then(() => render());
syncRoute();
