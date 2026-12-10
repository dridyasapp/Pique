import { ES_THEMES, GOV_THEMES } from './seed.js';

const ES_RULES = [
  { theme: 'Bisnis Rendah Karbon & Capex', kw: ['capex', 'low carbon', 'rendah karbon', 'nre', 'ebt', 'biofuel', 'saf', 'hydrogen', 'geothermal', 'renewable', 'ccs', 'ccus', 'scalable'] },
  { theme: 'Target & Roadmap Dekarbonisasi (Scope 1&2)', kw: ['scope 1', 'scope 2', 'decarbon', 'dekarbonisasi', 'sbti', 'nze', 'net zero', '2050', '2060', 'peaking', 'ndc', 'abatement', 'offset', 'rdmp', 'tuban'] },
  { theme: 'Scope 3 & Emisi Produk', kw: ['scope 3', 'cat. 11', 'category 11', 'product intensity', 'lifecycle', 'lng', 'supplier', 'customer enablement'] },
  { theme: 'Risiko Iklim & Analisis Skenario', kw: ['physical climate', 'scenario', 'skenario', 'tcfd', 'stranded asset', 'flooding', 'sea-level', 'risiko iklim'] },
  { theme: 'Biodiversitas & Nature', kw: ['biodiversity', 'biodiversitas', 'nature', 'npi', 'bap', 'palm oil', 'ispo', 'rspo', 'deforestation', 'eudr', 'tnfd', 'species', 'ibat', 'kba'] },
  { theme: 'Just Transition & Tenaga Kerja', kw: ['just transition', 'workforce', 'tenaga kerja', 'reskill', 'redeploy', 'social dialogue', 'workers'] },
  { theme: 'Governance, Assurance & Insentif', kw: ['board oversight', 'c-suite', 'compensation', 'incentive', 'insentif', 'assurance', 'internal control'] },
  { theme: 'Metana & Flaring', kw: ['methane', 'metana', 'ogmp', 'flaring'] },
  { theme: 'Tumpahan & Pencemaran Laut', kw: ['bilge', 'oil slick', 'spill', 'tumpahan', 'satellite monitoring', 'offshore'] },
  { theme: 'Air & Risiko Air', kw: ['water', 'air'] },
  { theme: 'Komunitas & Mekanisme Keluhan', kw: ['complaint', 'grievance', 'keluhan', 'komunitas'] }
];

const GOV_RULES = [
  { idx: 1, kw: ['putusan', 'vonis', 'kerugian negara', 'kasasi', 'amar', 'usd 17', 'perma', 'pasal 54'] },
  { idx: 0, kw: ['investigasi', 'status kasus', 'status hukum', 'petral', 'patra niaga', 'sipp', 'perkara', 'tersangka'] },
  { idx: 2, kw: ['remediasi', 'perbaikan tata kelola', 'pasca-kasus', 'pasca-investigasi', 'pertamina clean'] },
  { idx: 3, kw: ['abc', 'abac', 'anti-bribery', 'anti-korupsi', 'bribery risk', 'gratifikasi', 'iso 37001', 'training'] },
  { idx: 4, kw: ['compliance', 'internal audit', 'testing', 'monitoring', 'upg', 'aml', 'cft', 'hrtc'] },
  { idx: 5, kw: ['board', 'dewan komisaris', 'boc', 'tone from the top', 'komite risiko', 'akuntabilitas pimpinan'] },
  { idx: 6, kw: ['vendor', 'pihak ketiga', 'third party', 'mitra', 'due diligence', 'blocked-party', 'pengadaan'] },
  { idx: 7, kw: ['whistleblowing', 'wbs', 'disipliner', 'headcount'] },
  { idx: 8, kw: ['anak usaha', 'subholding', 'grup', 'arbitrase', 'pgn', 'merger', 'kontrak'] },
  { idx: 9, kw: ['dampak kasus', 'breach', 'perjanjian', 'kpb', 'operasi', 'keuangan'] }
];

export function autoClassify(text, preferredPillar = 'Auto') {
  const q = String(text || '').toLowerCase();
  const isGovHint = preferredPillar === 'Governance' ||
    (preferredPillar === 'Auto' && /(korupsi|putusan|vonis|investigasi|abac|abc|compliance|whistleblowing|arbitrase|kasasi|hukum|pengadilan|gratifikasi|iso 37001|petral|patra niaga)/.test(q));

  if (isGovHint) {
    for (const r of GOV_RULES) {
      if (r.kw.some((k) => q.includes(k))) {
        const gt = GOV_THEMES[r.idx];
        return {
          pillar: 'Governance',
          theme: `${gt.code} - ${gt.name}`,
          concern: gt.concern,
          pic: r.idx <= 1 || r.idx >= 8 ? 'Legal Counsel & Litigation' : 'Chief Compliance & GCG'
        };
      }
    }
    const defG = GOV_THEMES[2];
    return { pillar: 'Governance', theme: `${defG.code} - ${defG.name}`, concern: defG.concern, pic: 'Chief Compliance & GCG' };
  }

  for (const r of ES_RULES) {
    if (r.kw.some((k) => q.includes(k))) {
      let pic = 'Sustainability & Decarbonization';
      if (r.theme.includes('Capex')) pic = 'Corporate Strategy & NRE';
      else if (r.theme.includes('Biodiversitas') || r.theme.includes('Air') || r.theme.includes('Tumpahan')) pic = 'HSSE & Environment';
      else if (r.theme.includes('Just Transition')) pic = 'Human Capital';
      return { pillar: 'E&S', theme: r.theme, concern: r.theme, pic };
    }
  }
  return { pillar: 'E&S', theme: ES_THEMES[7], concern: 'ESG Strategy', pic: 'Sustainability & Decarbonization' };
}

export function normalizeDate(raw) {
  if (!raw) return new Date().toISOString().slice(0, 10);
  if (raw instanceof Date && !isNaN(raw)) return raw.toISOString().slice(0, 10);
  if (typeof raw === 'number' && raw > 20000) {
    // Excel serial date
    const d = new Date(Math.round((raw - 25569) * 86400 * 1000));
    if (!isNaN(d)) return d.toISOString().slice(0, 10);
  }
  const s = String(raw).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const months = { jan: '01', feb: '02', mar: '03', apr: '04', may: '05', mei: '05', jun: '06', jul: '07', aug: '08', agu: '08', sep: '09', oct: '10', okt: '10', nov: '11', dec: '12', des: '12' };
  // Format 28-Jan-26 atau 28 Jan 2026
  const m1 = s.match(/^(\d{1,2})[\s\-\/]([A-Za-z]{3,})[\s\-\/](\d{2,4})/);
  if (m1) {
    const dd = m1[1].padStart(2, '0');
    const mm = months[m1[2].slice(0, 3).toLowerCase()] || '01';
    const yy = m1[3].length === 2 ? '20' + m1[3] : m1[3];
    return `${yy}-${mm}-${dd}`;
  }
  // Format Jun-26 atau Jun 2026
  const m2 = s.match(/^([A-Za-z]{3,})[\s\-\/](\d{2,4})$/);
  if (m2) {
    const mm = months[m2[1].slice(0, 3).toLowerCase()] || '01';
    const yy = m2[2].length === 2 ? '20' + m2[2] : m2[2];
    return `${yy}-${mm}-15`;
  }
  const parsed = new Date(s);
  if (!isNaN(parsed)) return parsed.toISOString().slice(0, 10);
  return new Date().toISOString().slice(0, 10);
}
