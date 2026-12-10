import * as Seed from './seed.js';

const ENV_THEMES = Seed.ENV_THEMES || Seed.ES_THEMES || [
  'Bisnis Rendah Karbon & Capex',
  'Target & Roadmap Dekarbonisasi (Scope 1&2)',
  'Scope 3 & Emisi Produk',
  'Risiko Iklim & Analisis Skenario',
  'Biodiversitas & Nature',
  'ESG Strategy & Stakeholder Engagement'
];
const SOC_THEMES = Seed.SOC_THEMES || [
  'Just Transition & Tenaga Kerja',
  'Komunitas & Mekanisme Keluhan',
  'HSSE Policies / Commitment / Risk & Mitigation',
  'Safety Incidents',
  'Worker Welfare & Wellbeing',
  'CSR & Community Engagement'
];
const GOV_THEMES = Seed.GOV_THEMES || [
  'Governance, Assurance & Insentif',
  'Corruption',
  'Corporate Ethics',
  'Legal Lawsuits'
];

export { ENV_THEMES, SOC_THEMES, GOV_THEMES };

export function stripTaxonomyCode(str) {
  return String(str || '').replace(/^T\d+\s*[-–:]\s*/i, '').trim();
}

const GOV_KW = ['korupsi', 'corruption', 'putusan', 'vonis', 'investigasi', 'abac', 'abc', 'anti-bribery', 'compliance', 'whistleblowing', 'arbitrase', 'kasasi', 'hukum', 'pengadilan', 'gratifikasi', 'iso 37001', 'petral', 'patra niaga', 'ethics', 'lawsuit', 'cyber security', 'board', 'komisaris', 'remuneration', 'assurance', 'insentif', 'audit'];
const SOC_KW = ['just transition', 'tenaga kerja', 'workforce', 'reskill', 'komunitas', 'community', 'keluhan', 'grievance', 'safety', 'hsse', 'fatality', 'fire', 'kebakaran', 'plumpang', 'csr', 'welfare', 'wellbeing', 'indigenous', 'human rights', 'hak asasi'];
const ENV_RULES = [
  { theme: 'Bisnis Rendah Karbon & Capex', kw: ['capex', 'low carbon', 'rendah karbon', 'nre', 'ebt', 'biofuel', 'saf', 'hydrogen', 'geothermal', 'renewable', 'ccs', 'ccus', 'scalable'] },
  { theme: 'Target & Roadmap Dekarbonisasi (Scope 1&2)', kw: ['scope 1', 'scope 2', 'decarbon', 'dekarbonisasi', 'sbti', 'nze', 'net zero', '2050', '2060', 'peaking', 'ndc', 'abatement', 'offset', 'rdmp', 'tuban'] },
  { theme: 'Scope 3 & Emisi Produk', kw: ['scope 3', 'cat. 11', 'category 11', 'product intensity', 'lifecycle', 'lng', 'supplier', 'customer enablement'] },
  { theme: 'Risiko Iklim & Analisis Skenario', kw: ['physical climate', 'scenario', 'skenario', 'tcfd', 'stranded asset', 'flooding', 'sea-level', 'risiko iklim', 'climate change'] },
  { theme: 'Biodiversitas & Nature', kw: ['biodiversity', 'biodiversitas', 'nature', 'npi', 'bap', 'palm oil', 'ispo', 'rspo', 'deforestation', 'eudr', 'tnfd', 'species', 'ibat', 'kba'] },
  { theme: 'Metana & Flaring', kw: ['methane', 'metana', 'ogmp', 'flaring'] },
  { theme: 'Tumpahan & Pencemaran Laut', kw: ['bilge', 'oil slick', 'spill', 'tumpahan', 'satellite monitoring', 'offshore'] },
  { theme: 'Air & Risiko Air', kw: ['water', 'air'] }
];

export function autoClassify(text, preferredPillar = 'Auto') {
  const q = String(text || '').toLowerCase();

  if (preferredPillar === 'Governance' || (preferredPillar === 'Auto' && GOV_KW.some((k) => q.includes(k)))) {
    let theme = 'Corporate Governance & Compliance';
    if (/(putusan|vonis|kerugian negara|kasasi)/.test(q)) theme = 'Klarifikasi putusan pengadilan (kerugian negara, dasar vonis)';
    else if (/(investigasi|petral|patra niaga|status kasus|lawsuit|arbitrase)/.test(q)) theme = 'Update status kasus hukum & investigasi';
    else if (/(remediasi|perbaikan tata kelola|pertamina clean)/.test(q)) theme = 'Remediasi & program perbaikan tata kelola pasca-kasus';
    else if (/(korupsi|corruption|abc|abac|bribery|gratifikasi|iso 37001)/.test(q)) theme = 'Corruption & Anti-Bribery (ABC)';
    else if (/(ethics|whistleblowing|wbs)/.test(q)) theme = 'Corporate Ethics & Whistleblowing';
    else if (/(board|komisaris|boc|insentif|assurance)/.test(q)) theme = 'Governance, Assurance & Insentif';
    const pic = /(hukum|putusan|vonis|investigasi|lawsuit|arbitrase)/.test(q) ? 'Legal Counsel & Litigation' : 'Chief Compliance & GCG';
    return { pillar: 'Governance', theme, pic };
  }

  if (preferredPillar === 'Social' || (preferredPillar === 'Auto' && SOC_KW.some((k) => q.includes(k)))) {
    let theme = 'Social & HSSE';
    let pic = 'Human Capital & CSR';
    if (/(just transition|tenaga kerja|workforce|reskill)/.test(q)) theme = 'Just Transition & Tenaga Kerja';
    else if (/(komunitas|community|keluhan|grievance)/.test(q)) theme = 'Komunitas & Mekanisme Keluhan';
    else if (/(safety|hsse|fire|kebakaran|fatality)/.test(q)) { theme = 'HSSE & Safety Incidents'; pic = 'HSSE & Environment'; }
    else if (/(csr|welfare)/.test(q)) theme = 'CSR & Worker Welfare';
    return { pillar: 'Social', theme, pic };
  }

  for (const r of ENV_RULES) {
    if (r.kw.some((k) => q.includes(k))) {
      let pic = 'Sustainability & Decarbonization';
      if (r.theme.includes('Capex')) pic = 'Corporate Strategy & NRE';
      else if (r.theme.includes('Biodiversitas') || r.theme.includes('Air') || r.theme.includes('Tumpahan')) pic = 'HSSE & Environment';
      return { pillar: 'Environment', theme: r.theme, pic };
    }
  }
  return { pillar: preferredPillar === 'Auto' ? 'Environment' : preferredPillar, theme: ENV_THEMES[5], pic: 'Sustainability & Decarbonization' };
}

export function normalizeDate(raw) {
  if (!raw) return new Date().toISOString().slice(0, 10);
  if (raw instanceof Date && !isNaN(raw)) return raw.toISOString().slice(0, 10);
  if (typeof raw === 'number' && raw > 20000) {
    const d = new Date(Math.round((raw - 25569) * 86400 * 1000));
    if (!isNaN(d)) return d.toISOString().slice(0, 10);
  }
  const s = String(raw).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const months = { jan: '01', feb: '02', mar: '03', apr: '04', may: '05', mei: '05', jun: '06', jul: '07', aug: '08', agu: '08', sep: '09', oct: '10', okt: '10', nov: '11', dec: '12', des: '12' };
  const m1 = s.match(/^(\d{1,2})[\s\-\/]([A-Za-z]{3,})[\s\-\/](\d{2,4})/);
  if (m1) {
    const dd = m1[1].padStart(2, '0');
    const mm = months[m1[2].slice(0, 3).toLowerCase()] || '01';
    const yy = m1[3].length === 2 ? '20' + m1[3] : m1[3];
    return `${yy}-${mm}-${dd}`;
  }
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
