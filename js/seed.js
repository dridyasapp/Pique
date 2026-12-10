// Seed dataset berdasarkan struktur PT Pertamina (Persero) 2026 & kompatibel multi-tahun
export const ES_THEMES = [
  'Bisnis Rendah Karbon & Capex',
  'Target & Roadmap Dekarbonisasi (Scope 1&2)',
  'Scope 3 & Emisi Produk',
  'Risiko Iklim & Analisis Skenario',
  'Biodiversitas & Nature',
  'Just Transition & Tenaga Kerja',
  'Governance, Assurance & Insentif',
  'ESG Strategy & Stakeholder Engagement',
  'Metana & Flaring',
  'Tumpahan & Pencemaran Laut',
  'Air & Risiko Air',
  'Komunitas & Mekanisme Keluhan'
];

export const GOV_THEMES = [
  { code: 'T01', name: 'Update status kasus hukum & investigasi', concern: 'K1 - Eksposur hukum & reputasi' },
  { code: 'T02', name: 'Klarifikasi putusan pengadilan (kerugian negara, dasar vonis)', concern: 'K1 - Eksposur hukum & reputasi' },
  { code: 'T03', name: 'Remediasi & program perbaikan tata kelola pasca-kasus', concern: 'K3 - Remediasi & perbaikan tata kelola' },
  { code: 'T04', name: 'Kerangka & program Anti-Bribery & Corruption (ABC)', concern: 'K2 - Efektivitas sistem kepatuhan (ABC/AML)' },
  { code: 'T05', name: 'Fungsi Compliance, Internal Audit & monitoring kontrol', concern: 'K2 - Efektivitas sistem kepatuhan (ABC/AML)' },
  { code: 'T06', name: 'Peran Board, Tone from the Top & akuntabilitas pimpinan', concern: 'K4 - Pengawasan Board & grup' },
  { code: 'T07', name: 'Due diligence pihak ketiga, vendor & AML', concern: 'K2 - Efektivitas sistem kepatuhan (ABC/AML)' },
  { code: 'T08', name: 'Whistleblowing & tindakan terhadap personel', concern: 'K2 - Efektivitas sistem kepatuhan (ABC/AML)' },
  { code: 'T09', name: 'Pengawasan grup / anak usaha & governance kontrak', concern: 'K4 - Pengawasan Board & grup' },
  { code: 'T10', name: 'Dampak kasus ke operasi, keuangan & perjanjian', concern: 'K1 - Eksposur hukum & reputasi' }
];

export const DEFAULT_PICS = [
  { unit: 'Corporate Strategy & NRE', email: 'strategy.nre@pertamina.com' },
  { unit: 'Sustainability & Decarbonization', email: 'sustainability@pertamina.com' },
  { unit: 'HSSE & Environment', email: 'hsse.corp@pertamina.com' },
  { unit: 'Legal Counsel & Litigation', email: 'legal.corp@pertamina.com' },
  { unit: 'Chief Compliance & GCG', email: 'compliance@pertamina.com' },
  { unit: 'Internal Audit', email: 'internal.audit@pertamina.com' },
  { unit: 'Corporate Finance & IR', email: 'ir@pertamina.com' },
  { unit: 'Human Capital', email: 'hc.corp@pertamina.com' }
];

export const SEED_QUERIES = [
  { id: 'Q001', pillar: 'E&S', investor: 'M&G', investorType: 'Investor', date: '2026-06-12', theme: 'Scope 3 & Emisi Produk', concern: 'Scope 3 Disclosure', question: 'Detailed timeline and methodology for quantifying/disclosing Scope 3, with interim milestones', pic: 'Sustainability & Decarbonization', picEmail: 'sustainability@pertamina.com', deadline: '2026-06-26', status: 'Answered', answer: 'Metodologi inventarisasi Scope 3 Cat. 11 mengacu pada GHG Protocol dan IPIECA dengan target publikasi bertahap pada SR 2026.', answeredDate: '2026-06-24' },
  { id: 'Q007', pillar: 'E&S', investor: 'M&G', investorType: 'Investor', date: '2026-06-12', theme: 'Bisnis Rendah Karbon & Capex', concern: 'Capex Allocation', question: 'Capex split between fossil and NRE with trajectory beyond 10-15% NRE capex target', pic: 'Corporate Strategy & NRE', picEmail: 'strategy.nre@pertamina.com', deadline: '2026-06-26', status: 'Answered', answer: 'Alokasi Capex Low Carbon dialokasikan ~14-15% dalam RJPP untuk pengembangan biofuel, panas bumi, dan CCS/CCUS.', answeredDate: '2026-06-25' },
  { id: 'Q016', pillar: 'E&S', investor: 'AIA', investorType: 'Investor', date: '2026-07-15', theme: 'Bisnis Rendah Karbon & Capex', concern: 'Capex Alignment', question: '[Mitigation & Transition Plan] Capex alignment: Capex aligned with climate transition plan?', pic: 'Corporate Strategy & NRE', picEmail: 'strategy.nre@pertamina.com', deadline: '2026-07-30', status: 'Answered', answer: 'Seluruh proyek investasi baru melewati carbon pricing internal dan uji keselarasan peta jalan NZE 2060.', answeredDate: '2026-07-28' },
  { id: 'Q026', pillar: 'E&S', investor: 'Aviva', investorType: 'Investor', date: '2026-07-20', theme: 'Biodiversitas & Nature', concern: 'Net Positive Impact', question: 'NPI-definition, methodology and target date (2025 progress update)', pic: 'HSSE & Environment', picEmail: 'hsse.corp@pertamina.com', deadline: '2026-08-05', status: 'Answered', answer: 'Program Net Positive Impact diterapkan pada 8 lokasi Biodiversity Action Plan (BAP) prioritas.', answeredDate: '2026-08-03' },
  { id: 'Q040', pillar: 'E&S', investor: 'Amundi', investorType: 'Investor', date: '2026-07-22', theme: 'Just Transition & Tenaga Kerja', concern: 'Just Transition', question: 'Has the company developed a formal just transition strategy?', pic: 'Human Capital', picEmail: 'hc.corp@pertamina.com', deadline: '2026-08-10', status: 'Answered', answer: 'Kajian pemetaan tenaga kerja transisi energi sedang difinalisasi bersama fungsi Sustainability dan HC.', answeredDate: '2026-08-09' },
  { id: 'Q051', pillar: 'E&S', investor: 'HSBC AM', investorType: 'Investor', date: '2026-08-14', theme: 'Bisnis Rendah Karbon & Capex', concern: 'SAF Scaling', question: 'Plans to scale SAF; engagement with local airlines on uptake', pic: 'Corporate Strategy & NRE', picEmail: 'strategy.nre@pertamina.com', deadline: '2026-08-28', status: 'Answered', answer: 'Produksi Sustainable Aviation Fuel (SAF) berbasis UCO telah diuji coba komersial bersama Pelita Air dan maskapai nasional.', answeredDate: '2026-08-27' },
  { id: 'Q057', pillar: 'E&S', investor: 'Eastspring', investorType: 'Investor', date: '2026-08-19', theme: 'Bisnis Rendah Karbon & Capex', concern: 'Scalable Low-Carbon Tech', question: 'Which low-carbon technology is easiest/most scalable in near (1-3y) and mid term (4-10y)?', pic: 'Corporate Strategy & NRE', picEmail: 'strategy.nre@pertamina.com', deadline: '2026-09-02', status: 'Answered', answer: 'Jangka pendek (1-3 thn): Biofuel (B40/HVO/SAF) dan Geothermal. Jangka menengah (4-10 thn): CCS/CCUS hub dan Green Hydrogen.', answeredDate: '2026-09-01' },
  { id: 'Q062', pillar: 'E&S', investor: 'Amundi', investorType: 'Investor', date: '2026-09-10', theme: 'Scope 3 & Emisi Produk', concern: 'LNG Lifecycle Intensity', question: 'Commit to publicly disclosing lifecycle carbon intensity for LNG and show how it influences decisions?', pic: 'Sustainability & Decarbonization', picEmail: 'sustainability@pertamina.com', deadline: '2026-12-18', status: 'In Progress', answer: 'Draf perhitungan LCA LNG sedang direview oleh Subholding Gas dan tim Sustainability.', answeredDate: '' },
  { id: 'Q068', pillar: 'E&S', investor: 'Robeco', investorType: 'Investor', date: '2026-10-15', theme: 'Bisnis Rendah Karbon & Capex', concern: '2027 NRE Capex Guidance', question: 'Updated NRE Capex guidance and geothermal expansion pipeline for 2027', pic: 'Corporate Strategy & NRE', picEmail: 'strategy.nre@pertamina.com', deadline: '2026-12-05', status: 'Pending', answer: '', answeredDate: '' },
  { id: '377', pillar: 'Governance', investor: 'Deutsche Bank', investorType: 'Investor', date: '2026-01-28', theme: 'T01 - Update status kasus hukum & investigasi', concern: 'K1 - Eksposur hukum & reputasi', question: 'Perkembangan investigasi Petral sejak pemberitaan Okt/Nov 2025', pic: 'Legal Counsel & Litigation', picEmail: 'legal.corp@pertamina.com', deadline: '2026-02-10', status: 'Answered', answer: 'Pertamina menghormati proses hukum yang berjalan dan telah melikuidasi entitas tersebut sejak 2015 serta memperkuat tata kelola pengadaan.', answeredDate: '2026-02-09' },
  { id: '383', pillar: 'Governance', investor: 'The Norwegian Government Pension Fund Global', investorType: 'Investor', date: '2026-01-28', theme: 'T04 - Kerangka & program Anti-Bribery & Corruption (ABC)', concern: 'K2 - Efektivitas sistem kepatuhan (ABC/AML)', question: 'Risk assessment korupsi & prosedur Bribery Risk Assessment (BRA)', pic: 'Chief Compliance & GCG', picEmail: 'compliance@pertamina.com', deadline: '2026-02-12', status: 'Answered', answer: 'Bribery Risk Assessment (BRA) dilakukan secara tahunan di seluruh Subholding mengacu pada standar ISO 37001 SMAP.', answeredDate: '2026-02-11' },
  { id: '409', pillar: 'Governance', investor: 'HSBC', investorType: 'Investor', date: '2026-03-26', theme: 'T10 - Dampak kasus ke operasi, keuangan & perjanjian', concern: 'K1 - Eksposur hukum & reputasi', question: 'Dampak putusan Feb-2026 pada proyek KPB & potensi breach perjanjian', pic: 'Corporate Finance & IR', picEmail: 'ir@pertamina.com', deadline: '2026-04-08', status: 'Answered', answer: 'Operasional dan pendanaan proyek RDMP Balikpapan (KPB) berjalan normal tanpa memicu event of default pada perjanjian fasilitas.', answeredDate: '2026-04-07' },
  { id: '422', pillar: 'Governance', investor: 'Bank of America', investorType: 'Investor', date: '2026-04-28', theme: 'T03 - Remediasi & program perbaikan tata kelola pasca-kasus', concern: 'K3 - Remediasi & perbaikan tata kelola', question: 'Remediasi untuk memperkuat program ABAC', pic: 'Chief Compliance & GCG', picEmail: 'compliance@pertamina.com', deadline: '2026-05-12', status: 'Answered', answer: 'Penguatan kontrol dual-signature pengadaan, digitalisasi e-procurement terintegrasi, dan perluasan sertifikasi ISO 37001.', answeredDate: '2026-05-10' },
  { id: '442', pillar: 'Governance', investor: 'The Norwegian Government Pension Fund Global', investorType: 'Investor', date: '2026-06-17', theme: 'T02 - Klarifikasi putusan pengadilan (kerugian negara, dasar vonis)', concern: 'K1 - Eksposur hukum & reputasi', question: 'Rujukan putusan: kerugian negara USD 17 miliar dinyatakan tidak terbukti', pic: 'Legal Counsel & Litigation', picEmail: 'legal.corp@pertamina.com', deadline: '2026-06-30', status: 'Answered', answer: 'Sesuai amar putusan majelis hakim, klaim kerugian perekonomian negara sebesar USD 17 miliar dinyatakan tidak terbukti.', answeredDate: '2026-06-29' },
  { id: '482', pillar: 'Governance', investor: 'MUFG', investorType: 'Investor', date: '2026-09-02', theme: 'T09 - Pengawasan grup / anak usaha & governance kontrak', concern: 'K4 - Pengawasan Board & grup', question: 'Pengawasan grup atas penanganan arbitrase PGN', pic: 'Legal Counsel & Litigation', picEmail: 'legal.corp@pertamina.com', deadline: '2026-12-01', status: 'Pending', answer: '', answeredDate: '' },
  { id: '494', pillar: 'Governance', investor: 'International Islamic Trade Finance Corporation', investorType: 'CRA / Lender', date: '2026-09-17', theme: 'T01 - Update status kasus hukum & investigasi', concern: 'K1 - Eksposur hukum & reputasi', question: 'Status hukum kasus, termasuk Pertamina Patra Niaga', pic: 'Legal Counsel & Litigation', picEmail: 'legal.corp@pertamina.com', deadline: '2026-12-20', status: 'In Progress', answer: 'Menunggu rilis salinan resmi untuk konfirmasi final kepada lender.', answeredDate: '' }
];
