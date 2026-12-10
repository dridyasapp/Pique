// OneDrive Local Folder Direct Sync via File System Access API
// 100% privat di folder OneDrive pengguna tanpa server pihak ketiga

const IDB_NAME = 'pertamina_ir_onedrive_handles';
const IDB_STORE = 'handles';
const HANDLE_KEY = 'master_json_handle';

let activeFileHandle = null;
let lastSyncAt = null;
let linkedFileName = '';

function openHandleDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(IDB_STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function saveHandleToIDB(handle) {
  try {
    const db = await openHandleDB();
    const tx = db.transaction(IDB_STORE, 'readwrite');
    tx.objectStore(IDB_STORE).put(handle, HANDLE_KEY);
  } catch (e) {
    console.warn('Gagal menyimpan handle OneDrive ke IndexedDB:', e);
  }
}

async function loadHandleFromIDB() {
  try {
    const db = await openHandleDB();
    return await new Promise((resolve) => {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(HANDLE_KEY);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => resolve(null);
    });
  } catch (e) {
    return null;
  }
}

export async function clearSavedOneDriveHandle() {
  activeFileHandle = null;
  linkedFileName = '';
  lastSyncAt = null;
  try {
    const db = await openHandleDB();
    const tx = db.transaction(IDB_STORE, 'readwrite');
    tx.objectStore(IDB_STORE).delete(HANDLE_KEY);
  } catch (_) {}
}

export function isFileSystemAccessSupported() {
  return typeof window.showSaveFilePicker === 'function' && typeof window.showOpenFilePicker === 'function';
}

export function getOneDriveStatus() {
  return {
    supported: isFileSystemAccessSupported(),
    linked: Boolean(activeFileHandle),
    fileName: linkedFileName,
    lastSyncAt
  };
}

// Cek apakah pernah terhubung sebelumnya di browser ini
export async function initOneDriveHandle() {
  if (!isFileSystemAccessSupported()) return getOneDriveStatus();
  const saved = await loadHandleFromIDB();
  if (saved) {
    activeFileHandle = saved;
    linkedFileName = saved.name || 'Pertamina_Investor_QA_OneDrive.json';
  }
  return getOneDriveStatus();
}

// Buat file master baru di folder OneDrive & langsung hubungkan (Auto-Save)
export async function linkNewOneDriveFile(state) {
  if (!isFileSystemAccessSupported()) {
    throw new Error('Browser ini tidak mendukung akses langsung folder OneDrive. Gunakan Google Chrome atau Microsoft Edge di komputer.');
  }
  const handle = await window.showSaveFilePicker({
    suggestedName: 'Pertamina_Investor_QA_OneDrive.json',
    types: [{
      description: 'Pertamina Investor Q&A Master Database (JSON)',
      accept: { 'application/json': ['.json'] }
    }]
  });
  activeFileHandle = handle;
  linkedFileName = handle.name;
  await saveHandleToIDB(handle);
  await writeStateToOneDrive(state);
  return getOneDriveStatus();
}

// Buka & muat file master yang sudah ada di folder OneDrive (untuk sinkronisasi di komputer lain)
export async function openExistingOneDriveFile() {
  if (!isFileSystemAccessSupported()) {
    throw new Error('Browser ini tidak mendukung akses langsung folder OneDrive. Gunakan Google Chrome atau Microsoft Edge di komputer.');
  }
  const [handle] = await window.showOpenFilePicker({
    multiple: false,
    types: [{
      description: 'Pertamina Investor Q&A Master Database (JSON)',
      accept: { 'application/json': ['.json'] }
    }]
  });
  activeFileHandle = handle;
  linkedFileName = handle.name;
  await saveHandleToIDB(handle);
  const parsed = await readStateFromOneDrive();
  return parsed;
}

export async function readStateFromOneDrive() {
  if (!activeFileHandle) throw new Error('Belum ada file OneDrive yang dihubungkan.');
  const perm = await activeFileHandle.queryPermission({ mode: 'readwrite' });
  if (perm !== 'granted') {
    const req = await activeFileHandle.requestPermission({ mode: 'readwrite' });
    if (req !== 'granted') throw new Error('Izin akses file OneDrive ditolak oleh browser.');
  }
  const file = await activeFileHandle.getFile();
  const txt = await file.text();
  const parsed = JSON.parse(txt);
  if (!parsed || !Array.isArray(parsed.queries)) {
    throw new Error('Format file OneDrive tidak valid.');
  }
  lastSyncAt = new Date().toISOString();
  return parsed;
}

export async function writeStateToOneDrive(state) {
  if (!activeFileHandle) return false;
  try {
    const perm = await activeFileHandle.queryPermission({ mode: 'readwrite' });
    if (perm !== 'granted') {
      const req = await activeFileHandle.requestPermission({ mode: 'readwrite' });
      if (req !== 'granted') return false;
    }
    const writable = await activeFileHandle.createWritable();
    await writable.write(JSON.stringify(state, null, 2));
    await writable.close();
    lastSyncAt = new Date().toISOString();
    return true;
  } catch (e) {
    console.warn('Auto-save ke OneDrive tertunda:', e);
    return false;
  }
}
