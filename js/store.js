import * as Seed from './seed.js';
import { writeStateToOneDrive } from './onedrive-sync.js';

const STORAGE_KEY = 'pertamina_ir_qa_tracker_v3';

function buildInitialHistory(queries) {
  const counts = {};
  queries.forEach((q) => {
    const src = q.sourceSheet || 'Master Seed';
    counts[src] = (counts[src] || 0) + 1;
  });
  return Object.entries(counts).map(([name, count], idx) => ({
    id: `HIST-INIT-${idx + 1}`,
    datasetName: name,
    fileName: name.includes('2026') ? 'Dashboard_Investor_Queries_ESG_Pertamina v2.xlsx' : 'Investor & CRA Main Contact Database (Responses) - ESG.xlsx',
    type: 'Excel Master',
    uploadedAt: '2026-01-01T00:00:00.000Z',
    addedCount: count,
    duplicateSkipped: 0,
    isBuiltIn: true
  }));
}

export function loadState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && Array.isArray(parsed.queries)) {
        if (!Array.isArray(parsed.uploadHistory)) {
          parsed.uploadHistory = buildInitialHistory(parsed.queries);
        }
        return parsed;
      }
    }
  } catch (e) {
    console.warn('Gagal membaca storage:', e);
  }
  const initialQueries = Seed.SEED_QUERIES || [];
  return {
    settings: {
      company: 'PT Pertamina (Persero)',
      unit: 'Sustainability Rating & Disclosure',
      pics: Seed.DEFAULT_PICS || []
    },
    queries: initialQueries,
    uploadHistory: buildInitialHistory(initialQueries)
  };
}

export function saveState(state, onOneDriveSynced = null) {
  state.updatedAt = new Date().toISOString();
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch (e) {
    console.warn('Storage penuh, gunakan Backup JSON:', e);
  }
  // Auto-save ke file OneDrive jika sudah dihubungkan
  writeStateToOneDrive(state).then((ok) => {
    if (ok && typeof onOneDriveSynced === 'function') onOneDriveSynced();
  });
}

export function resetToSeed() {
  localStorage.removeItem(STORAGE_KEY);
  return loadState();
}

export function exportJsonBackup(state) {
  const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `Pertamina_Investor_QA_OneDrive_${new Date().toISOString().slice(0, 10)}.json`;
  a.click();
}
