import { autoClassify, normalizeDate, stripTaxonomyCode } from './classifier.js';

// 1. Parse Dual-Format Excel (.xlsx / .xls / .csv) tanpa kehilangan 1 baris pun
export async function parseExcelFile(file, uploadBatchId = '') {
  const buf = await file.arrayBuffer();
  const wb = window.XLSX.read(buf, { type: 'array', cellDates: true });
  const imported = [];

  for (const sheetName of wb.SheetNames) {
    const sLow = sheetName.toLowerCase();
    // Lewati sheet grafik/panduan non-data
    if (sLow === 'dashboard' || sLow === 'graph' || sLow === 'taksonomi' || sLow === 'cara pakai' || sLow.includes('agenda')) continue;

    const ws = wb.Sheets[sheetName];
    const rows = window.XLSX.utils.sheet_to_json(ws, { defval: '' });
    if (!rows.length) continue;

    const isCraSheet = sLow.includes('cra');

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const keys = Object.keys(r);
      const findExactOrPartial = (patterns) => {
        for (const p of patterns) {
          const exact = keys.find((k) => k.trim().toLowerCase() === p);
          if (exact && String(r[exact]).trim() !== '') return r[exact];
        }
        for (const p of patterns) {
          const part = keys.find((k) => k.toLowerCase().includes(p));
          if (part && String(r[part]).trim() !== '') return r[part];
        }
        return '';
      };

      const qText = String(findExactOrPartial(['pertanyaan', 'queries/concerns', 'question', 'query'])).trim();
      if (!qText || qText.length < 4) continue;

      const rawId = String(findExactOrPartial(['id', 'no. pertanyaan'])).trim();
      const investor = String(findExactOrPartial(['investor', 'institution', 'institusi', 'cra', 'organization'])).trim() || 'Unknown';
      const invType = String(findExactOrPartial(['tipe investor', 'type'])).trim() || (isCraSheet ? 'CRA' : 'Investor');
      const rawDate = findExactOrPartial(['received date', 'tanggal', 'period', 'bulan', 'date']);
      const rawResDate = findExactOrPartial(['resolved date', 'responded date']);
      const incFlag = String(findExactOrPartial(['include/exclude'])).trim() || 'Include';

      // Cek kolom pilar eksplisit (dari file Investor & CRA Database)
      const esgCat = String(findExactOrPartial(['esg / sustainability'])).trim();
      const envCol = String(findExactOrPartial(['environment'])).trim();
      const socCol = String(findExactOrPartial(['social'])).trim();
      const govCol = String(findExactOrPartial(['governance'])).trim();
      const rawThemeCol = String(findExactOrPartial(['tema', 'key tagging', 'additional issues', 'theme'])).trim();
      const subtopic = String(findExactOrPartial(['sub-topik', 'subtopic', 'key points'])).trim();
      const posisi = String(findExactOrPartial(['posisi pertamina'])).trim();

      const rawPic = String(findExactOrPartial(['pic / fungsi', 'pic', 'fungsi', 'divisi'])).trim();
      const rawPicEmail = String(findExactOrPartial(['email pic'])).trim();
      const rawDeadline = findExactOrPartial(['deadline', 'due', 'batas']);
      const rawStatus = String(findExactOrPartial(['status jawaban', 'status'])).trim();
      const rawAnswer = String(findExactOrPartial(['ringkasan jawaban', 'response', 'respons asli', 'jawaban', 'answer'])).trim();

      const date = normalizeDate(rawDate);
      const resDate = rawResDate ? normalizeDate(rawResDate) : '';

      let pillar = '';
      let theme = '';
      if (govCol || esgCat.toLowerCase().includes('gov')) {
        pillar = 'Governance';
        theme = stripTaxonomyCode(govCol || rawThemeCol || 'Corporate Governance');
      } else if (socCol || esgCat.toLowerCase().includes('soc')) {
        pillar = 'Social';
        theme = stripTaxonomyCode(socCol || rawThemeCol || 'Social & HSSE');
      } else if (envCol || esgCat.toLowerCase().includes('env') || esgCat.toLowerCase().includes('nze')) {
        pillar = 'Environment';
        theme = stripTaxonomyCode(envCol || (esgCat.toLowerCase() === 'nze roadmap' ? 'NZE Roadmap' : rawThemeCol) || 'Decarbonization');
      } else {
        const cleanT = stripTaxonomyCode(rawThemeCol);
        const cls = autoClassify(qText + ' ' + cleanT, 'Auto');
        pillar = cls.pillar;
        theme = cleanT || cls.theme;
      }

      const clsFallback = autoClassify(qText + ' ' + theme, pillar);

      let status = 'Pending';
      const stLow = rawStatus.toLowerCase();
      if (stLow.includes('resolv') || stLow.includes('final') || stLow.includes('answer') || stLow.includes('selesai') || stLow.includes('clos')) {
        status = 'Answered';
      } else if (stLow.includes('draft') || stLow.includes('progress') || stLow.includes('review') || rawAnswer.length > 15) {
        status = 'In Progress';
      }

      const dObj = new Date(date);
      dObj.setDate(dObj.getDate() + 14);
      const deadline = rawDeadline ? normalizeDate(rawDeadline) : dObj.toISOString().slice(0, 10);

      const prefix = pillar === 'Environment' ? 'E' : pillar === 'Social' ? 'S' : 'G';
      imported.push({
        id: rawId || `${prefix}${String(i + 1).padStart(3, '0')}`,
        pillar,
        investor,
        investorType: invType,
        date,
        theme,
        subtopic,
        posisi,
        question: qText,
        pic: (rawPic && rawPic.toLowerCase() !== 'n/a') ? rawPic : clsFallback.pic,
        picEmail: rawPicEmail,
        deadline,
        status,
        answer: rawAnswer,
        answeredDate: status === 'Answered' ? (resDate || date) : '',
        sourceSheet: `${sheetName} (${file.name.replace(/\.[^.]+$/, '')})`, uploadBatchId,
        includeFlag: incFlag
      });
    }
  }
  return imported;
}

// 2. Parse Word (.docx) menggunakan Mammoth.js
export async function parseWordFile(file) {
  const buf = await file.arrayBuffer();
  const res = await window.mammoth.extractRawText({ arrayBuffer: buf });
  const lines = res.value
    .split(/\r?\n+/)
    .map((l) => l.replace(/^[\s•\-\*\d\.\)]+/, '').trim())
    .filter((l) => l.length >= 12);

  const candidates = lines.filter((l) => l.includes('?') || l.split(' ').length >= 5);
  return candidates.map((text) => {
    const cls = autoClassify(text, 'Auto');
    return {
      selected: true,
      question: text,
      pillar: cls.pillar,
      theme: cls.theme,
      pic: cls.pic
    };
  });
}

// 3. Export Excel (.xlsx) multi-sheet lengkap dengan pemisahan E, S, G (tanpa kode T0x)
export function exportToExcel(queries, meta) {
  const wb = window.XLSX.utils.book_new();

  const total = queries.length;
  const answered = queries.filter((q) => q.status === 'Answered').length;
  const inProg = queries.filter((q) => q.status === 'In Progress').length;
  const pending = queries.filter((q) => q.status !== 'Answered' && q.status !== 'In Progress').length;
  const envCount = queries.filter((q) => q.pillar === 'Environment').length;
  const socCount = queries.filter((q) => q.pillar === 'Social').length;
  const govCount = queries.filter((q) => q.pillar === 'Governance').length;
  const investors = new Set(queries.map((q) => q.investor)).size;

  const summaryRows = [
    ['DASHBOARD INVESTOR QUERIES — ' + (meta.company || 'PT Pertamina (Persero)').toUpperCase()],
    ['Unit: ' + (meta.unit || 'Sustainability Rating & Disclosure') + ' | Periode Filter: ' + (meta.periodLabel || 'Semua Periode')],
    ['Tanggal Export: ' + new Date().toLocaleDateString('id-ID')],
    [],
    ['METRIK UTAMA', 'NILAI', 'KETERANGAN'],
    ['Total Pertanyaan Masuk', total, `Environment: ${envCount} | Social: ${socCount} | Governance: ${govCount}`],
    ['Total Institusi (Investor & CRA)', investors, 'Entitas unik yang mengajukan pertanyaan'],
    ['Sudah Dijawab (Answered)', answered, total ? `${((answered / total) * 100).toFixed(1)}% Response Rate` : '0%'],
    ['Sedang Diproses (In Progress)', inProg, 'Draft / menunggu finalisasi PIC'],
    ['Belum Dijawab (Pending)', pending, 'Perlu tindak lanjut / email reminder'],
    [],
    ['REKAP PER TEMA PERTANYAAN', 'PILAR', 'JUMLAH PERTANYAAN', 'JUMLAH INVESTOR']
  ];

  const themeMap = {};
  queries.forEach((q) => {
    const cleanT = stripTaxonomyCode(q.theme);
    const k = `${q.pillar}||${cleanT}`;
    if (!themeMap[k]) themeMap[k] = { pillar: q.pillar, theme: cleanT, count: 0, invs: new Set() };
    themeMap[k].count++;
    themeMap[k].invs.add(q.investor);
  });
  Object.values(themeMap)
    .sort((a, b) => b.count - a.count)
    .forEach((t) => {
      summaryRows.push([t.theme, t.pillar, t.count, t.invs.size]);
    });

  const wsSummary = window.XLSX.utils.aoa_to_sheet(summaryRows);
  wsSummary['!cols'] = [{ wch: 52 }, { wch: 16 }, { wch: 24 }, { wch: 20 }];
  window.XLSX.utils.book_append_sheet(wb, wsSummary, 'Executive Summary');

  // Sheet 2: Master Database
  const masterData = queries.map((q) => ({
    'ID': q.id,
    'Pilar': q.pillar,
    'Tanggal Masuk': q.date,
    'Bulan': q.date ? q.date.slice(0, 7) : '',
    'Investor / CRA': q.investor,
    'Tipe Entitas': q.investorType || 'Investor',
    'Tema Pertanyaan': stripTaxonomyCode(q.theme),
    'Sub-topik': q.subtopic || '',
    'Posisi Pertamina': q.posisi || '',
    'Pertanyaan': q.question,
    'PIC / Fungsi Penjawab': q.pic,
    'Email PIC': q.picEmail || '',
    'Deadline': q.deadline,
    'Status': q.status,
    'Tanggal Dijawab': q.answeredDate || '',
    'Jawaban / Tanggapan': q.answer || '',
    'Reminder Engagement': q.engagementDate ? `${q.engagementDate} (${q.engagementTitle || 'Meeting/Follow-up'}) [${q.engagementStatus || 'Scheduled'}]` : '', 'Sumber Data': q.sourceSheet || ''
  }));
  const wsMaster = window.XLSX.utils.json_to_sheet(masterData);
  wsMaster['!cols'] = [
    { wch: 11 }, { wch: 14 }, { wch: 14 }, { wch: 10 }, { wch: 28 },
    { wch: 14 }, { wch: 36 }, { wch: 26 }, { wch: 20 }, { wch: 55 },
    { wch: 28 }, { wch: 24 }, { wch: 14 }, { wch: 14 }, { wch: 15 }, { wch: 55 }, { wch: 22 }
  ];
  window.XLSX.utils.book_append_sheet(wb, wsMaster, 'Master_Database');

  // Sheet 3: Rekap Per Investor
  const invMap = {};
  queries.forEach((q) => {
    if (!invMap[q.investor]) invMap[q.investor] = { investor: q.investor, type: q.investorType || 'Investor', total: 0, env: 0, soc: 0, gov: 0, answered: 0, pending: 0 };
    invMap[q.investor].total++;
    if (q.pillar === 'Environment') invMap[q.investor].env++;
    else if (q.pillar === 'Social') invMap[q.investor].soc++;
    else invMap[q.investor].gov++;
    if (q.status === 'Answered') invMap[q.investor].answered++; else invMap[q.investor].pending++;
  });
  const invRows = Object.values(invMap)
    .sort((a, b) => b.total - a.total)
    .map((x) => ({
      'Investor / CRA': x.investor,
      'Tipe': x.type,
      'Total Pertanyaan': x.total,
      'Environment': x.env,
      'Social': x.soc,
      'Governance': x.gov,
      'Sudah Dijawab': x.answered,
      'Belum Selesai': x.pending
    }));
  const wsInv = window.XLSX.utils.json_to_sheet(invRows);
  wsInv['!cols'] = [{ wch: 36 }, { wch: 15 }, { wch: 18 }, { wch: 14 }, { wch: 12 }, { wch: 14 }, { wch: 15 }, { wch: 15 }];
  window.XLSX.utils.book_append_sheet(wb, wsInv, 'Rekap_Investor');

  const safePeriod = (meta.periodLabel || 'All').replace(/[^a-zA-Z0-9_-]/g, '_');
  window.XLSX.writeFile(wb, `Dashboard_Investor_Queries_Pertamina_${safePeriod}.xlsx`);
}

// 4. Export PowerPoint (.pptx) dengan slide terpisah untuk Environment, Social, dan Governance
export async function exportToPpt(queries, meta) {
  const pptx = new window.PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.author = meta.company || 'PT Pertamina (Persero)';
  pptx.title = `Dashboard Investor Queries - ${meta.periodLabel || 'All'}`;

  const NAVY = '0B2545';
  const TEAL = '0E7490';
  const GREEN = '059669';
  const GOLD = 'F59E0B';
  const SLATE = '475569';
  const LIGHT = 'F8FAFC';

  const addFooter = (slide, pageNum) => {
    slide.addShape(pptx.ShapeType.line, { x: 0.5, y: 7.05, w: 12.33, h: 0, line: { color: 'CBD5E1', width: 0.75 } });
    slide.addText('pertamina.com', { x: 0.5, y: 7.1, w: 3, h: 0.3, fontSize: 10, color: SLATE, fontFace: 'Arial' });
    slide.addText(`${meta.company || 'PT Pertamina (Persero)'} · ${meta.unit || 'Sustainability Rating & Disclosure'}`, { x: 3.5, y: 7.1, w: 7, h: 0.3, fontSize: 9.5, color: SLATE, align: 'center', fontFace: 'Arial' });
    slide.addText(String(pageNum), { x: 11.8, y: 7.1, w: 1, h: 0.3, fontSize: 10, color: NAVY, bold: true, align: 'right', fontFace: 'Arial' });
  };

  // SLIDE 1: COVER
  const s1 = pptx.addSlide();
  s1.background = { color: NAVY };
  s1.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 0.35, h: 7.5, fill: { color: GOLD } });
  s1.addShape(pptx.ShapeType.rect, { x: 0.35, y: 0, w: 0.15, h: 7.5, fill: { color: TEAL } });
  s1.addText('PERTAMINA', { x: 1.0, y: 1.1, w: 6, h: 0.5, fontSize: 22, bold: true, color: 'FFFFFF', fontFace: 'Arial' });
  s1.addText(`Dashboard Investor Queries\n${meta.periodLabel || 'Multi-Year'}`, { x: 1.0, y: 2.3, w: 10.5, h: 1.8, fontSize: 40, bold: true, color: 'FFFFFF', fontFace: 'Arial' });
  s1.addShape(pptx.ShapeType.rect, { x: 1.0, y: 4.3, w: 2.2, h: 0.08, fill: { color: GOLD } });
  s1.addText(`${meta.unit || 'Sustainability Rating & Disclosure'}\n${meta.company || 'PT Pertamina (Persero)'}`, { x: 1.0, y: 4.6, w: 8, h: 1.0, fontSize: 16, color: 'CBD5E1', fontFace: 'Arial' });
  s1.addText(`Generated: ${new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' })}`, { x: 1.0, y: 6.4, w: 6, h: 0.4, fontSize: 11, color: '94A3B8', fontFace: 'Arial' });

  const buildPillarSlide = (pillarName, accentCol, pageNum) => {
    const list = queries.filter((q) => q.pillar === pillarName);
    const slide = pptx.addSlide();
    slide.background = { color: 'FFFFFF' };

    slide.addText(`${meta.periodLabel || ''} – ${pillarName}`, { x: 0.5, y: 0.35, w: 9.5, h: 0.45, fontSize: 20, bold: true, color: NAVY, fontFace: 'Arial' });
    slide.addText(`PERTAMINA`, { x: 10.5, y: 0.35, w: 2.3, h: 0.45, fontSize: 16, bold: true, color: accentCol, align: 'right', fontFace: 'Arial' });
    slide.addText(`Monitoring dashboard Investor Queries (${pillarName}) · Periode: ${meta.periodLabel || 'Semua'}`, { x: 0.5, y: 0.78, w: 11, h: 0.3, fontSize: 11, color: SLATE, fontFace: 'Arial' });

    const totalQ = list.length;
    const totalInv = new Set(list.map((q) => q.investor)).size;
    const ansQ = list.filter((q) => q.status === 'Answered').length;
    const ansPct = totalQ ? Math.round((ansQ / totalQ) * 100) : 0;

    const themeCounts = {};
    list.forEach((q) => {
      const cleanT = stripTaxonomyCode(q.theme);
      if (!themeCounts[cleanT]) themeCounts[cleanT] = { theme: cleanT, count: 0, invs: new Set() };
      themeCounts[cleanT].count++;
      themeCounts[cleanT].invs.add(q.investor);
    });
    const sortedThemes = Object.values(themeCounts).sort((a, b) => b.count - a.count);
    const topTheme = sortedThemes[0] ? sortedThemes[0].theme : '-';

    const kpis = [
      { label: 'Total Pertanyaan', val: String(totalQ), sub: `${ansQ} Terjawab (${ansPct}%)`, col: accentCol },
      { label: 'Total Investor / CRA', val: String(totalInv), sub: 'Institusi bertanya', col: NAVY },
      { label: 'Response Rate', val: `${ansPct}%`, sub: `${totalQ - ansQ} Belum selesai`, col: ansPct >= 80 ? GREEN : GOLD },
      { label: 'Concern Tertinggi', val: topTheme.length > 26 ? topTheme.slice(0, 24) + '…' : topTheme, sub: sortedThemes[0] ? `${sortedThemes[0].count} pertanyaan` : '-', col: GOLD, smallVal: true }
    ];
    kpis.forEach((k, idx) => {
      const x = 0.5 + idx * 3.12;
      slide.addShape(pptx.ShapeType.rect, { x, y: 1.2, w: 2.95, h: 1.15, fill: { color: LIGHT }, line: { color: 'E2E8F0', width: 1 } });
      slide.addShape(pptx.ShapeType.rect, { x, y: 1.2, w: 2.95, h: 0.06, fill: { color: k.col } });
      slide.addText(k.label, { x: x + 0.12, y: 1.3, w: 2.7, h: 0.25, fontSize: 10, bold: true, color: SLATE, fontFace: 'Arial' });
      slide.addText(k.val, { x: x + 0.12, y: 1.58, w: 2.7, h: 0.42, fontSize: k.smallVal ? 13 : 22, bold: true, color: NAVY, fontFace: 'Arial' });
      slide.addText(k.sub, { x: x + 0.12, y: 2.02, w: 2.7, h: 0.25, fontSize: 9.5, color: SLATE, fontFace: 'Arial' });
    });

    const monthMap = {};
    list.forEach((q) => {
      const m = q.date ? q.date.slice(0, 7) : 'Unknown';
      monthMap[m] = (monthMap[m] || 0) + 1;
    });
    const mKeys = Object.keys(monthMap).sort();
    if (mKeys.length) {
      slide.addText('Jumlah Pertanyaan per Bulan', { x: 0.5, y: 2.52, w: 5.5, h: 0.3, fontSize: 12, bold: true, color: NAVY, fontFace: 'Arial' });
      slide.addChart(pptx.ChartType.bar, [{
        name: 'Pertanyaan',
        labels: mKeys,
        values: mKeys.map((k) => monthMap[k])
      }], {
        x: 0.5, y: 2.85, w: 5.6, h: 2.8,
        barDir: 'col',
        chartColors: [accentCol],
        showLegend: false,
        showValue: true,
        dataLabelFontSize: 8.5,
        catAxisLabelFontSize: 8.5,
        valAxisLabelFontSize: 8.5,
        valGridLine: { color: 'E2E8F0' }
      });
    }

    slide.addText('Top Tema Pertanyaan & Investor', { x: 6.35, y: 2.52, w: 6.4, h: 0.3, fontSize: 12, bold: true, color: NAVY, fontFace: 'Arial' });
    const tRows = [
      [
        { text: 'Tema Pertanyaan', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 9.5 } },
        { text: 'Tanya', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 9.5, align: 'center' } },
        { text: 'Investor', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 9.5, align: 'center' } }
      ],
      ...sortedThemes.slice(0, 7).map((t, idx) => [
        { text: t.theme, options: { fontSize: 9, fill: idx % 2 ? LIGHT : 'FFFFFF' } },
        { text: String(t.count), options: { fontSize: 9, align: 'center', bold: true, fill: idx % 2 ? LIGHT : 'FFFFFF' } },
        { text: String(t.invs.size), options: { fontSize: 9, align: 'center', fill: idx % 2 ? LIGHT : 'FFFFFF' } }
      ])
    ];
    slide.addTable(tRows, { x: 6.35, y: 2.85, w: 6.48, colW: [4.78, 0.85, 0.85], border: { pt: 0.5, color: 'CBD5E1' } });

    const summaryText = sortedThemes.length
      ? `Key Highlight (${pillarName}): Topik "${sortedThemes[0].theme}" mendominasi diskusi dengan ${sortedThemes[0].count} pertanyaan dari ${sortedThemes[0].invs.size} institusi. Tingkat penyelesaian mencapai ${ansPct}% (${ansQ} dari ${totalQ} pertanyaan terjawab).`
      : `Belum ada data pertanyaan pada pilar ${pillarName} untuk periode terpilih.`;
    slide.addShape(pptx.ShapeType.rect, { x: 0.5, y: 5.85, w: 12.33, h: 0.95, fill: { color: 'ECFEFF' }, line: { color: accentCol, width: 1 } });
    slide.addText(summaryText, { x: 0.68, y: 5.95, w: 11.95, h: 0.75, fontSize: 10.5, color: NAVY, fontFace: 'Arial' });

    addFooter(slide, pageNum);
  };

  buildPillarSlide('Environment', GREEN, 2);
  buildPillarSlide('Social', TEAL, 3);
  buildPillarSlide('Governance', NAVY, 4);

  // SLIDE 5+: LONG LIST PERTANYAAN (Maksimal 120 baris teratas agar file tetap ringan)
  const exportList = queries.slice(0, 120);
  const chunkSize = 10;
  let page = 5;
  for (let i = 0; i < exportList.length; i += chunkSize) {
    const chunk = exportList.slice(i, i + chunkSize);
    const s = pptx.addSlide();
    s.addText(`LONG LIST PERTANYAAN INVESTOR (${i + 1}–${i + chunk.length} dari ${queries.length})`, { x: 0.5, y: 0.35, w: 10, h: 0.4, fontSize: 16, bold: true, color: NAVY, fontFace: 'Arial' });
    s.addText('PERTAMINA', { x: 10.8, y: 0.35, w: 2.0, h: 0.4, fontSize: 14, bold: true, color: TEAL, align: 'right', fontFace: 'Arial' });

    const tableData = [
      [
        { text: 'ID', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 8.5 } },
        { text: 'Pilar', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 8.5 } },
        { text: 'Investor', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 8.5 } },
        { text: 'Tanggal', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 8.5 } },
        { text: 'Tema', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 8.5 } },
        { text: 'Pertanyaan', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 8.5 } },
        { text: 'PIC & Status', options: { bold: true, fill: NAVY, color: 'FFFFFF', fontSize: 8.5 } }
      ],
      ...chunk.map((q, idx) => {
        const bg = idx % 2 ? LIGHT : 'FFFFFF';
        const stColor = q.status === 'Answered' ? GREEN : 'DC2626';
        return [
          { text: q.id, options: { fontSize: 8, bold: true, fill: bg } },
          { text: q.pillar, options: { fontSize: 8, fill: bg } },
          { text: q.investor, options: { fontSize: 8, bold: true, fill: bg } },
          { text: q.date, options: { fontSize: 8, fill: bg } },
          { text: stripTaxonomyCode(q.theme), options: { fontSize: 8, fill: bg } },
          { text: q.question.length > 130 ? q.question.slice(0, 127) + '…' : q.question, options: { fontSize: 8, fill: bg } },
          { text: `${q.pic}\n[${q.status}]`, options: { fontSize: 8, bold: true, color: stColor, fill: bg } }
        ];
      })
    ];
    s.addTable(tableData, {
      x: 0.5, y: 0.88, w: 12.33,
      colW: [0.75, 0.95, 1.85, 0.95, 2.05, 4.08, 1.7],
      border: { pt: 0.5, color: 'CBD5E1' }
    });
    addFooter(s, page++);
  }

  // THANK YOU SLIDE
  const sEnd = pptx.addSlide();
  sEnd.background = { color: NAVY };
  sEnd.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 0.35, h: 7.5, fill: { color: GOLD } });
  sEnd.addText('Thank You', { x: 1.0, y: 2.3, w: 8, h: 0.9, fontSize: 42, bold: true, color: 'FFFFFF', fontFace: 'Arial' });
  sEnd.addText(`${meta.company || 'PT Pertamina (Persero)'}\nGrha Pertamina, Jl. Medan Merdeka Timur no. 11-13, Jakarta 10110 Indonesia\n${meta.unit || 'Sustainability Rating & Disclosure'} · pertamina.com`, { x: 1.0, y: 3.4, w: 10, h: 1.4, fontSize: 14, color: 'CBD5E1', fontFace: 'Arial' });

  const safePeriod = (meta.periodLabel || 'All').replace(/[^a-zA-Z0-9_-]/g, '_');
  await pptx.writeFile({ fileName: `Dashboard_Investor_Queries_Pertamina_${safePeriod}.pptx` });
}
