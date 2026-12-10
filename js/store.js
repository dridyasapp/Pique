import { SEED_QUERIES, DEFAULT_PICS } from './seed.js';

const STORAGE_KEY = 'pertamina_ir_qa_tracker_v2';

export function loadState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && Array.isArray(parsed.queries) && parsed.queries.length > 0) return parsed;
    }
  } catch (e) {
    console.warn('Gagal membaca storage:', e);
  }
  return {
    settings: {
      company: 'PT Pertamina (Persero)',
      unit: 'Sustainability Rating & Disclosure',
      pics: DEFAULT_PICS
    },
    queries: SEED_QUERIES
  };
}

export function saveState(state) {
  state.updatedAt = new Date().toISOString();
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch (e) {
    console.warn('Storage penuh, gunakan Backup JSON:', e);
  }
}

export function resetToSeed() {
  localStorage.removeItem(STORAGE_KEY);
  return loadState();
}

export function exportJsonBackup(state) {
  const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `Pertamina_Investor_QA_FullBackup_${new Date().toISOString().slice(0, 10)}.json`;
  a.click();
}
