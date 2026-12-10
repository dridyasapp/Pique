import { autoClassify, normalizeDate } from './classifier.js';

// 1. Parse Excel (.xlsx / .xls / .csv)
export async function parseExcelFile(file) {
  const buf = await file.arrayBuffer();
  const wb = window.XLSX.read(buf, { type: 'array', cellDates: true });
  const imported = [];

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const rows = window.XLSX.utils.sheet_to_json(ws, { defval: '' });
    if (!rows.length) continue;

    // Deteksi pilar dari nama sheet jika ada
    const sLow = sheetName.toLowerCase();
    const sheetPillar = sLow.includes('gov') ? 'Governance' : (sLow.includes('e&s') || sLow.includes('env') || sLow.includes('esg')) ? 'E&S' : 'Auto';

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const keys = Object.keys(r);
      const findCol = (patterns) => {
        const k = keys.find((key) => patterns.some((p) => key.toLowerCase().includes(p)));
        return k ? r[k] : '';
      };

      const qText = String(findCol(['pertanyaan', 'question', 'query', 'isu', 'issue', 'detail'])).trim();
      if (!qText || qText.length < 5) continue;

      const rawId = String(findCol(['id', 'no', 'kode'])).trim();
      const investor = String(findCol(['investor', 'institusi', 'cra', 'organization', 'entity', 'name', 'nama'])).trim() || 'Unknown Investor';
      const invType = String(findCol(['type', 'jenis', 'kategori investor'])).trim() || (investor.toLowerCase().includes('rating') || investor.toLowerCase().includes('fitch') || investor.toLowerCase().includes('moody') ? 'CRA' : 'Investor');
      const rawDate = findCol(['tanggal', 'date', 'bulan', 'month', 'timestamp', 'waktu']);
      const rawTheme = String(findCol(['tema', 'theme', 'topik', 'topic', 'category'])).trim();
      const rawConcern = String(findCol(['concern', 'sub-tema', 'subtema'])).trim();
      const rawPic = String(findCol(['pic', 'fungsi', 'divisi', 'owner', 'department'])).trim();
      const rawPicEmail = String(findCol(['email', 'kontak'])).trim();
      const rawDeadline = findCol(['deadline', 'due', 'batas', 'target']);
      const rawStatus = String(findCol(['status', 'state', 'keterangan'])).trim();
      const rawAnswer = String(findCol(['jawaban', 'answer', 'response', 'tanggapan', 'remark'])).trim();

      const date = normalizeDate(rawDate);
      const cls = autoClassify(qText + ' ' + rawTheme, sheetPillar);
      const pillar = rawId.toUpperCase().startsWith('Q') ? 'E&S' : (/^\d+$/.test(rawId) ? 'Governance' : cls.pillar);

      let status = 'Pending';
      const stLow = rawStatus.toLowerCase();
      if (stLow.includes('answer') || stLow.includes('selesai') || stLow.includes('done') || stLow.includes('closed') || rawAnswer.length > 10) {
        status = 'Answered';
      } else if (stLow.includes('progress') || stLow.includes('review') || stLow.includes('proses')) {
        status = 'In Progress';
      }

      const dObj = new Date(date);
      dObj.setDate(dObj.getDate() + 14);
      const deadline = rawDeadline ? normalizeDate(rawDeadline) : dObj.toISOString().slice(0, 10);

      imported.push({
        id: rawId || `${pillar === 'E&S' ? 'Q' : 'G'}${String(Math.floor(100 + Math.random() * 900))}`,
        pillar,
        investor,
        investorType: invType,
        date,
        theme: rawTheme || cls.theme,
        concern: rawConcern || cls.concern,
        question: qText,
        pic: rawPic || cls.pic,
        picEmail: rawPicEmail || '',
        deadline,
        status,
        answer: rawAnswer,
        answeredDate: status === 'Answered' ? date : ''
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

  // Heuristik: ambil kalimat yang berakhiran '?' atau cukup panjang seperti poin pertanyaan
  const candidates = lines.filter((l) => l.includes('?') || l.split(' ').length >= 5);
  return candidates.map((text) => {
    const cls = autoClassify(text, 'Auto');
    return {
      selected: true,
      question: text,
      pillar: cls.pillar,
      theme: cls.theme,
      concern: cls.concern,
      pic: cls.pic
    };
  });
}

// 3. Export Excel (.xlsx) multi-sheet lengkap dengan Ringkasan, Master DB, dan Rekap Tema/Investor
export function exportToExcel(queries, meta) {
  const wb = window.XLSX.utils.book_new();

  // Sheet 1: Executive Summary
  const total = queries.length;
  const answered = queries.filter((q) => q.status === 'Answered').length;
  const inProg = queries.filter((q) => q.status === 'In Progress').length;
  const pending = queries.filter((q) => q.status !== 'Answered' && q.status !== 'In Progress').length;
  const esCount = queries.filter((q) => q.pillar === 'E&S').length;
  const govCount = queries.filter((q) => q.pillar === 'Governance').length;
  const investors = new Set(queries.map((q) => q.investor)).size;

  const summaryRows = [
    ['DASHBOARD INVESTOR QUERIES — ' + (meta.company || 'PT Pertamina (Persero)').toUpperCase()],
    ['Unit: ' + (meta.unit || 'Sustainability Rating & Disclosure') + ' | Periode Filter: ' + (meta.periodLabel || 'Semua Periode')],
    ['Tanggal Export: ' + new Date().toLocaleDateString('id-ID')],
    [],
    ['METRIK UTAMA', 'NILAI', 'KETERANGAN'],
    ['Total Pertanyaan Masuk', total, `E&S: ${esCount} | Governance: ${govCount}`],
    ['Total Institusi (Investor & CRA)', investors, 'Entitas unik yang mengajukan pertanyaan'],
    ['Sudah Dijawab (Answered)', answered, total ? `${((answered / total) * 100).toFixed(1)}% Response Rate` : '0%'],
    ['Sedang Diproses (In Progress)', inProg, 'Menunggu finalisasi PIC'],
    ['Belum Dijawab (Pending)', pending, 'Perlu tindak lanjut / email reminder'],
    [],
    ['REKAP PER TEMA PERTANYAAN', 'PILAR', 'JUMLAH PERTANYAAN', 'JUMLAH INVESTOR']
  ];

  const themeMap = {};
  queries.forEach((q) => {
    const k = `${q.pillar}||${q.theme}`;
    if (!themeMap[k]) themeMap[k] = { pillar: q.pillar, theme: q.theme, count: 0, invs: new Set() };
    themeMap[k].count++;
    themeMap[k].invs.add(q.investor);
  });
  Object.values(themeMap)
    .sort((a, b) => b.count - a.count)
    .forEach((t) => {
      summaryRows.push([t.theme, t.pillar, t.count, t.invs.size]);
    });

  const wsSummary = window.XLSX.utils.aoa_to_sheet(summaryRows);
  wsSummary['!cols'] = [{ wch: 52 }, { wch: 18 }, { wch: 24 }, { wch: 20 }];
  window.XLSX.utils.book_append_sheet(wb, wsSummary, 'Executive Summary');

  // Sheet 2: Master Database (All Queries)
  const masterData = queries.map((q) => ({
    'ID': q.id,
    'Pilar': q.pillar,
    'Tanggal Masuk': q.date,
    'Bulan': q.date ? q.date.slice(0, 7) : '',
    'Investor / CRA': q.investor,
    'Tipe Entitas': q.investorType || 'Investor',
    'Tema Pertanyaan': q.theme,
    'Kategori Concern': q.concern || '',
    'Pertanyaan': q.question,
    'PIC / Fungsi Penjawab': q.pic,
    'Email PIC': q.picEmail || '',
    'Deadline': q.deadline,
    'Status': q.status,
    'Tanggal Dijawab': q.answeredDate || '',
    'Jawaban / Tanggapan': q.answer || ''
  }));
  const wsMaster = window.XLSX.utils.json_to_sheet(masterData);
  wsMaster['!cols'] = [
    { wch: 10 }, { wch: 13 }, { wch: 14 }, { wch: 10 }, { wch: 28 },
    { wch: 14 }, { wch: 36 }, { wch: 28 }, { wch: 55 }, { wch: 28 },
    { wch: 24 }, { wch: 14 }, { wch: 14 }, { wch: 15 }, { wch: 55 }
  ];
  window.XLSX.utils.book_append_sheet(wb, wsMaster, 'Master_Database');

  // Sheet 3: Rekap Per Investor
  const invMap = {};
  queries.forEach((q) => {
    if (!invMap[q.investor]) invMap[q.investor] = { investor: q.investor, type: q.investorType || 'Investor', total: 0, es: 0, gov: 0, answered: 0, pending: 0 };
    invMap[q.investor].total++;
    if (q.pillar === 'E&S') invMap[q.investor].es++; else invMap[q.investor].gov++;
    if (q.status === 'Answered') invMap[q.investor].answered++; else invMap[q.investor].pending++;
  });
  const invRows = Object.values(invMap)
    .sort((a, b) => b.total - a.total)
    .map((x) => ({
      'Investor / CRA': x.investor,
      'Tipe': x.type,
      'Total Pertanyaan': x.total,
      'E&S': x.es,
      'Governance': x.gov,
      'Sudah Dijawab': x.answered,
      'Belum Selesai': x.pending
    }));
  const wsInv = window.XLSX.utils.json_to_sheet(invRows);
  wsInv['!cols'] = [{ wch: 36 }, { wch: 15 }, { wch: 18 }, { wch: 10 }, { wch: 14 }, { wch: 15 }, { wch: 15 }];
  window.XLSX.utils.book_append_sheet(wb, wsInv, 'Rekap_Investor');

  const safePeriod = (meta.periodLabel || 'All').replace(/[^a-zA-Z0-9_-]/g, '_');
  window.XLSX.writeFile(wb, `Dashboard_Investor_Queries_Pertamina_${safePeriod}.xlsx`);
}

// 4. Export PowerPoint (.pptx) sesuai template Pertamina
export async function exportToPpt(queries, meta) {
  const pptx = new window.PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE'; // 13.33 x 7.5 inches
  pptx.author = meta.company || 'PT Pertamina (Persero)';
  pptx.title = `Dashboard Investor Queries - ${meta.periodLabel || '2026'}`;

  const NAVY = '0B2545';
  const TEAL = '0E7490';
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
  s1.addText(`Dashboard Investor Queries\n${meta.periodLabel || '2026'}`, { x: 1.0, y: 2.3, w: 10.5, h: 1.8, fontSize: 40, bold: true, color: 'FFFFFF', fontFace: 'Arial' });
  s1.addShape(pptx.ShapeType.rect, { x: 1.0, y: 4.3, w: 2.2, h: 0.08, fill: { color: GOLD } });
  s1.addText(`${meta.unit || 'Sustainability Rating & Disclosure'}\n${meta.company || 'PT Pertamina (Persero)'}`, { x: 1.0, y: 4.6, w: 8, h: 1.0, fontSize: 16, color: 'CBD5E1', fontFace: 'Arial' });
  s1.addText(`Generated: ${new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' })}`, { x: 1.0, y: 6.4, w: 6, h: 0.4, fontSize: 11, color: '94A3B8', fontFace: 'Arial' });

  // Helper untuk membuat slide dashboard pilar (E&S & Governance)
  const buildPillarSlide = (pillarName, slideTitle, pageNum) => {
    const list = queries.filter((q) => q.pillar === pillarName);
    const slide = pptx.addSlide();
    slide.background = { color: 'FFFFFF' };

    // Header bar
    slide.addText(slideTitle, { x: 0.5, y: 0.35, w: 9.5, h: 0.45, fontSize: 20, bold: true, color: NAVY, fontFace: 'Arial' });
    slide.addText(`PERTAMINA`, { x: 10.5, y: 0.35, w: 2.3, h: 0.45, fontSize: 16, bold: true, color: TEAL, align: 'right', fontFace: 'Arial' });
    slide.addText(`Monitoring dashboard Investor Queries (${pillarName}) · Periode: ${meta.periodLabel || 'Semua'}`, { x: 0.5, y: 0.78, w: 11, h: 0.3, fontSize: 11, color: SLATE, fontFace: 'Arial' });

    const totalQ = list.length;
    const totalInv = new Set(list.map((q) => q.investor)).size;
    const ansQ = list.filter((q) => q.status === 'Answered').length;
    const ansPct = totalQ ? Math.round((ansQ / totalQ) * 100) : 0;

    // Hitung tema teratas
    const themeCounts = {};
    list.forEach((q) => {
      if (!themeCounts[q.theme]) themeCounts[q.theme] = { theme: q.theme, count: 0, invs: new Set() };
      themeCounts[q.theme].count++;
      themeCounts[q.theme].invs.add(q.investor);
    });
    const sortedThemes = Object.values(themeCounts).sort((a, b) => b.count - a.count);
    const topTheme = sortedThemes[0] ? sortedThemes[0].theme : '-';

    // 4 KPI Cards
    const kpis = [
      { label: 'Total Pertanyaan', val: String(totalQ), sub: `${ansQ} Terjawab (${ansPct}%)`, col: TEAL },
      { label: 'Total Investor / CRA', val: String(totalInv), sub: 'Institusi bertanya', col: NAVY },
      { label: 'Response Rate', val: `${ansPct}%`, sub: `${totalQ - ansQ} Belum selesai`, col: ansPct >= 80 ? '059669' : GOLD },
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

    // Left: Monthly Trend Chart (Native PptxGenJS Bar Chart)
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
        chartColors: [TEAL],
        showLegend: false,
        showValue: true,
        dataLabelFontSize: 9,
        catAxisLabelFontSize: 9,
        valAxisLabelFontSize: 9,
        valGridLine: { color: 'E2E8F0' }
      });
    }

    // Right: Top Themes Table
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

    // Executive Summary Callout at bottom
    const summaryText = sortedThemes.length
      ? `Key Highlight: Topik "${sortedThemes[0].theme}" mendominasi diskusi dengan ${sortedThemes[0].count} pertanyaan dari ${sortedThemes[0].invs.size} institusi. Tingkat penyelesaian saat ini mencapai ${ansPct}% (${ansQ} dari ${totalQ} pertanyaan terjawab).`
      : 'Belum ada data pertanyaan pada pilar ini untuk periode terpilih.';
    slide.addShape(pptx.ShapeType.rect, { x: 0.5, y: 5.85, w: 12.33, h: 0.95, fill: { color: 'ECFEFF' }, line: { color: TEAL, width: 1 } });
    slide.addText(summaryText, { x: 0.68, y: 5.95, w: 11.95, h: 0.75, fontSize: 10.5, color: NAVY, fontFace: 'Arial' });

    addFooter(slide, pageNum);
  };

  buildPillarSlide('E&S', `${meta.periodLabel || '2026'} – Environmental & Social`, 2);
  buildPillarSlide('Governance', `${meta.periodLabel || '2026'} – Governance`, 3);

  // SLIDE 4+: LONG LIST PERTANYAAN (Paginated 10 rows per slide)
  const chunkSize = 10;
  let page = 4;
  for (let i = 0; i < queries.length; i += chunkSize) {
    const chunk = queries.slice(i, i + chunkSize);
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
        const stColor = q.status === 'Answered' ? '059669' : 'DC2626';
        return [
          { text: q.id, options: { fontSize: 8, bold: true, fill: bg } },
          { text: q.pillar, options: { fontSize: 8, fill: bg } },
          { text: q.investor, options: { fontSize: 8, bold: true, fill: bg } },
          { text: q.date, options: { fontSize: 8, fill: bg } },
          { text: q.theme, options: { fontSize: 8, fill: bg } },
          { text: q.question.length > 130 ? q.question.slice(0, 127) + '…' : q.question, options: { fontSize: 8, fill: bg } },
          { text: `${q.pic}\n[${q.status}]`, options: { fontSize: 8, bold: true, color: stColor, fill: bg } }
        ];
      })
    ];
    s.addTable(tableData, {
      x: 0.5, y: 0.88, w: 12.33,
      colW: [0.65, 0.85, 1.85, 0.95, 2.15, 4.18, 1.7],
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
