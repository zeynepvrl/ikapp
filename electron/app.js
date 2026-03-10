const XLSX = require('xlsx');
const { Chart, registerables } = require('chart.js');
const ChartDataLabels = require('chartjs-plugin-datalabels');
const { jsPDF } = require('jspdf');
const PptxGenJS = require('pptxgenjs');

Chart.register(...registerables, ChartDataLabels);
// Grafik ve export görsellerinin daha net olması için çözünürlüğü artır
Chart.defaults.devicePixelRatio = 3;

const HOURS_PER_DAY = 9;

function getWorkingDatesInMonth(year, month) {
  const dates = [];
  const lastDay = new Date(year, month, 0).getDate();
  for (let d = 1; d <= lastDay; d++) {
    const dt = new Date(year, month - 1, d);
    const wd = dt.getDay(); // 0=Sun, 6=Sat
    if (wd >= 1 && wd <= 5) dates.push(dt);
  }
  return dates;
}

function dateKey(d) {
  const y = d.getFullYear();
  const m = d.getMonth() + 1;
  const day = d.getDate();
  return `${y}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

function parseExcelDate(val, year, month) {
  if (!val) return null;
  if (val instanceof Date) return val;
  if (typeof val === 'number') {
    const dt = new Date((val - 25569) * 86400 * 1000);
    return isNaN(dt.getTime()) ? null : dt;
  }
  const s = String(val).trim().replace(/-/g, '/');
  const parts = s.split('/');
  if (parts.length >= 3) {
    const m = parseInt(parts[0], 10);
    const d = parseInt(parts[1], 10);
    const y = parseInt(parts[2], 10);
    return new Date(y, m - 1, d);
  }
  if (parts.length === 2) {
    const m = parseInt(parts[0], 10);
    const d = parseInt(parts[1], 10);
    return new Date(year, m - 1, d);
  }
  return null;
}

function parseTime(val) {
  if (val == null) return null;
  const s = String(val).trim();
  const m = s.match(/(\d+):(\d+)/);
  if (!m) return null;
  const h = parseInt(m[1], 10);
  const min = parseInt(m[2], 10);
  if (Number.isNaN(h) || Number.isNaN(min) || h < 0 || h > 23 || min < 0 || min > 59) return null;
  return h + min / 60;
}

function timeToStr(h) {
  if (h == null) return '';
  const ih = Math.floor(h);
  const m = Math.round((h - ih) * 60);
  return `${String(ih).padStart(2, '0')}:${String(m).padStart(2, '0')}`;
}

function weekKey(d) {
  const one = new Date(d);
  one.setDate(d.getDate() - d.getDay() + 1); // haftanın Pazartesi’si
  return one.getTime();
}

function loadAndAnalyze(workbook) {
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(sheet, { header: 1 });
  if (!data.length) throw new Error('Excel boş');

  const headers = data[0].map(h => String(h || '').trim());
  const col = name => {
    const i = headers.findIndex(h => h.toLowerCase().includes(name.toLowerCase()));
    if (i < 0) throw new Error(`Sütun bulunamadı: ${name} (Personel, Tarih, Saat, Durum bekleniyor)`);
    return i;
  };

  const pi = col('Personel');
  const ti = col('Tarih');
  const si = col('Saat');
  const di = col('Durum');

  let firstDate = null;
  const rows = [];

  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    const person = String(row[pi] || '').trim();
    const tarih = row[ti];
    const saat = row[si];
    const durum = String(row[di] || '').trim().toLowerCase();
    if (!person || tarih == null || saat == null || !durum) continue;

    const d = parseExcelDate(tarih, 2026, 1);
    if (!d || isNaN(d.getTime())) continue;
    if (!firstDate) firstDate = d;
    const t = parseTime(saat);
    if (t == null) continue;
    rows.push({ person, date: d, time: t, durum });
  }

  if (!firstDate) throw new Error('Geçerli tarih bulunamadı');

  const year = firstDate.getFullYear();
  const month = firstDate.getMonth() + 1;
  const workingDates = getWorkingDatesInMonth(year, month);
  const workingKeys = new Set(workingDates.map(dateKey));

  const byPerson = {};
  const allAttended = new Set();

  for (const row of rows) {
    if (!byPerson[row.person]) {
      byPerson[row.person] = {
        actual: 0,
        attended: new Set(),
        dayTimes: {},
        byDay: {},
        incomplete: new Set(),
      };
    }
    const p = byPerson[row.person];
    const k = dateKey(row.date);
    if (!p.byDay[k]) p.byDay[k] = { giris: [], cikis: [] };
    if (row.durum.includes('giriş')) p.byDay[k].giris.push(row.time);
    if (row.durum.includes('çıkış') || row.durum.includes('cikis')) p.byDay[k].cikis.push(row.time);
  }

  for (const person of Object.keys(byPerson)) {
    const p = byPerson[person];
    for (const k of Object.keys(p.byDay)) {
      const day = p.byDay[k];
      const giris = day.giris.sort((a, b) => a - b);
      const cikis = day.cikis.sort((a, b) => a - b);
      const pairCount = Math.min(giris.length, cikis.length);

      if (pairCount > 0) {
        for (let i = 0; i < pairCount; i++) {
          if (cikis[i] > giris[i]) p.actual += cikis[i] - giris[i];
        }
        const firstG = giris[0];
        const lastC = cikis[cikis.length - 1];
        if (lastC > firstG) {
          p.attended.add(k);
          allAttended.add(k);
          p.dayTimes[k] = [firstG, lastC];
        }
      } else if (workingKeys.has(k) && (giris.length >= 1 || cikis.length >= 1)) {
        // Sadece giriş veya sadece çıkış: kayıt eksik, çalışılmış sayılır
        p.incomplete.add(k);
        p.attended.add(k);
        allAttended.add(k);
      }
    }
  }

  const companyHolidays = [...workingKeys].filter(k => !allAttended.has(k)).sort();
  const effectiveDays = workingDates.length - companyHolidays.length;
  const expectedHours = effectiveDays * HOURS_PER_DAY;

  const notesDict = {};
  const personActualHours = {};
  const personDayTimes = {};
  const incompleteDays = {};
  const incompleteDayTimes = {}; // { person: { dateKey: { giris: number|null, cikis: number|null } } }

  for (const person of Object.keys(byPerson)) {
    const p = byPerson[person];
    const allMissed = [...workingKeys].filter(k => !p.attended.has(k)).sort();
    const eksik = [...(p.incomplete || [])].filter(k => !companyHolidays.includes(k));
    const missedNotHoliday = allMissed.filter(
      k => !companyHolidays.includes(k) && !p.incomplete?.has(k),
    );
    notesDict[person] = missedNotHoliday;
    personActualHours[person] = p.actual;
    personDayTimes[person] = p.dayTimes || {};
    incompleteDays[person] = eksik;
    incompleteDayTimes[person] = {};
    for (const dk of eksik) {
      const day = p.byDay[dk];
      if (!day) continue;
      let single = null;
      if (day.giris && day.giris.length) {
        single = day.giris.sort((a, b) => a - b)[0];
      } else if (day.cikis && day.cikis.length) {
        single = day.cikis.sort((a, b) => a - b)[day.cikis.length - 1];
      }
      let girisTime = null;
      let cikisTime = null;
      if (single != null) {
        if (single < 12) girisTime = single;
        else cikisTime = single;
      }
      incompleteDayTimes[person][dk] = { giris: girisTime, cikis: cikisTime };
    }
  }

  return {
    persons: Object.keys(byPerson).sort(),
    year,
    month,
    notesDict,
    companyHolidays,
    personActualHours,
    personDayTimes,
    expectedHours,
    effectiveDays,
    workingDates: [...workingKeys].sort(),
    incompleteDays,
    incompleteDayTimes,
  };
}

const ETIKET_TIPLERI = ['', 'evden', 'sahada', 'izinli'];
const ETIKET_LABEL = {
  '': '—',
  evden: 'Evden çalışma',
  sahada: 'Sahada çalışma',
  izinli: 'İzinli',
};

let state = null;
let gunEtiketleri = {};
let mesaiChart = null;
let dailyChart = null;
let exportSelected = new Set(); // PDF/PPTX’e manuel eklenecek kişiler

function getEffectiveHours(person) {
  if (!state) return 0;
  const actual = state.personActualHours[person] || 0;
  const etiketler = gunEtiketleri[person] || {};
  const evdenSahada = Object.values(etiketler).filter(t => t === 'evden' || t === 'sahada').length;
  const eksikCount =
    state.incompleteDays && state.incompleteDays[person]
      ? state.incompleteDays[person].length
      : 0;
  return actual + evdenSahada * HOURS_PER_DAY + eksikCount * HOURS_PER_DAY;
}

function getExpectedHoursFor(person) {
  if (!state || !state.expectedHours) return 0;
  const etiketler = gunEtiketleri[person] || {};
  const izinli = Object.values(etiketler).filter(t => t === 'izinli').length;
  // Eksik kayıt günleri beklenen saatten düşürülmez (tam gün çalışılmış kabul edilir)
  const adj = state.expectedHours - izinli * HOURS_PER_DAY;
  return Math.max(0, adj);
}

function onEksikGirisCikisChange(person, dk, girisStr, cikisStr) {
  if (!state) return;
  const g = parseTime(girisStr);
  const c = parseTime(cikisStr);

  if (g == null || c == null) {
    alert('Saat formatı geçersiz. Örnek: 09:15');
    return;
  }
  if (c <= g) {
    alert('Çıkış saati giriş saatinden büyük olmalı.');
    return;
  }

  // Eksik kayıt listesinden çıkar
  if (state.incompleteDays && state.incompleteDays[person]) {
    state.incompleteDays[person] = state.incompleteDays[person].filter(k => k !== dk);
  }
  if (state.incompleteDayTimes && state.incompleteDayTimes[person]) {
    delete state.incompleteDayTimes[person][dk];
  }

  // Günlük saatler ve toplam actual süreyi güncelle
  if (!state.personDayTimes[person]) state.personDayTimes[person] = {};
  const eski = state.personDayTimes[person][dk];
  const eskiSure = eski ? Math.max(0, eski[1] - eski[0]) : 0;

  state.personDayTimes[person][dk] = [g, c];

  if (!state.personActualHours[person]) state.personActualHours[person] = 0;
  state.personActualHours[person] =
    state.personActualHours[person] - eskiSure + (c - g);

  render();
}

function getPct(person) {
  const expected = getExpectedHoursFor(person);
  if (!expected) return 0;
  return Math.min(100, (getEffectiveHours(person) / expected) * 100);
}

function onGunEtiketiChange(person, dk, value) {
  if (!gunEtiketleri[person]) gunEtiketleri[person] = {};
  const v = value || '';
  if (!v) {
    delete gunEtiketleri[person][dk];
  } else {
    if (v === 'evden') {
      // Haftada en fazla 1 evden çalışma
      const d = new Date(dk);
      const wk = weekKey(d);
      Object.entries(gunEtiketleri[person]).forEach(([other, t]) => {
        if (t === 'evden' && weekKey(new Date(other)) === wk && other !== dk) {
          delete gunEtiketleri[person][other];
        }
      });
    }
    gunEtiketleri[person][dk] = v;
  }
  render();
}

function show(id) {
  const el = document.getElementById(id);
  if (el) el.classList.remove('hidden');
}

function render() {
  if (!state) return;

  show('evdenSection');
  show('statsBar');
  show('chartSection');
  show('exportSection');
  show('dailySection');
  show('notesSection');

  document.getElementById('expectedHours').textContent = Math.round(state.expectedHours);

  // Mesai yüzdesi verileri
  const pcts = state.persons.map(p => getPct(p));
  const sorted = state.persons
    .map((p, i) => ({ person: p, pct: pcts[i] }))
    .sort((a, b) => a.pct - b.pct);
  const sortedPersons = sorted.map(x => x.person);
  const sortedPcts = sorted.map(x => x.pct);

  const chartMax = 100;
  const goodPct = Math.min(
    100,
    Math.max(
      0,
      parseInt(document.getElementById('mesaiGood')?.value || '90', 10) || 90,
    ),
  );
  const midPct = Math.min(
    100,
    Math.max(
      0,
      parseInt(document.getElementById('mesaiMid')?.value || '85', 10) || 85,
    ),
  );
  const goodColor = document.getElementById('mesaiGoodColor')?.value || '#059669';
  const midColor = document.getElementById('mesaiMidColor')?.value || '#d97706';
  const badColor = document.getElementById('mesaiBadColor')?.value || '#dc2626';
  const colors = sortedPcts.map(p =>
    p >= goodPct ? goodColor : p >= midPct ? midColor : badColor,
  );

  const mesaiHeight = Math.max(420, sortedPersons.length * 30);
  document.getElementById('mesaiChart').parentElement.style.height = `${mesaiHeight}px`;

  // Grafik altındaki manuel seçim listesi (+ / ✓)
  const listDiv = document.getElementById('exportPersonList');
  if (listDiv) {
    listDiv.innerHTML = sortedPersons
      .map(p => {
        const selected = exportSelected.has(p);
        const symbol = selected ? '✓' : '+';
        const cls = selected ? 'export-chip export-chip-selected' : 'export-chip';
        return `<span class="${cls}" data-person="${p}">${symbol} ${p}</span>`;
      })
      .join(' ');
    listDiv.onclick = e => {
      const target = e.target.closest('.export-chip');
      if (target && target.dataset && target.dataset.person) {
        const person = target.dataset.person;
        if (exportSelected.has(person)) exportSelected.delete(person);
        else exportSelected.add(person);
        render();
      }
    };
  }

  if (mesaiChart) mesaiChart.destroy();
  mesaiChart = new Chart(document.getElementById('mesaiChart'), {
    type: 'bar',
    data: {
      labels: sortedPersons,
      datasets: [
        {
          label: 'Mesai %',
          data: sortedPcts,
          backgroundColor: colors,
          borderRadius: 6,
          maxBarThickness: 28,
          barPercentage: 0.75,
          categoryPercentage: 0.85,
        },
      ],
    },
    options: {
      indexAxis: 'y',
      responsive: true,
      maintainAspectRatio: false,
      layout: { padding: { top: 8, bottom: 8, right: 24 } },
      plugins: {
        legend: { display: false },
        datalabels: {
          display: true,
          anchor: 'end',
          align: 'right',
          clamp: true,
          clip: false,
          color: '#0f172a',
          font: { size: 10, weight: '600' },
          formatter: (value, ctx) => {
            const person = sortedPersons[ctx.dataIndex];
            const pct = sortedPcts[ctx.dataIndex] ?? 0;
            const h = Math.round(getEffectiveHours(person));
            const expected = Math.round(getExpectedHoursFor(person));
            return `${pct.toFixed(1)}% (${h}/${expected} saat)`;
          },
        },
        tooltip: {
          callbacks: {
            label: ctx => {
              const p = sortedPersons[ctx.dataIndex];
              const h = getEffectiveHours(p);
              const expected = getExpectedHoursFor(p);
              return `%${ctx.raw.toFixed(1)} (${Math.round(h)}/${Math.round(
                expected,
              )} saat)`;
            },
          },
        },
      },
      onClick: (evt, elements, chart) => {
        const point = chart.getElementsAtEventForMode(
          evt,
          'nearest',
          { intersect: true },
          true,
        )[0];
        if (!point) return;
        const idx = point.index;
        const person = sortedPersons[idx];
        if (!person) return;
        if (exportSelected.has(person)) exportSelected.delete(person);
        else exportSelected.add(person);
        render();
      },
      scales: {
        x: {
          min: 0,
          max: chartMax,
          grid: { color: 'rgba(0,0,0,0.06)' },
          ticks: {
            color: '#64748b',
            font: { size: 11 },
            stepSize: 10,
            callback: v => (v % 50 === 0 ? `${v}%` : ''),
          },
        },
        y: {
          grid: { display: false },
          ticks: {
            color: '#111827',
            font: { size: 12, weight: '600' },
            padding: 10,
            callback: (value, index) => {
              const person = sortedPersons[index] || '';
              const selected = exportSelected.has(person);
              // Varsayılan: sadece isim; seçildiyse başında ✓ olsun
              return selected ? `✓ ${person}` : person;
            },
          },
          offset: true,
        },
      },
    },
  });

  // Gelinmeyen günlerin etiketlenmesi + eksik kayıtların tamamlanması
  const evdenDiv = document.getElementById('evdenCheckboxes');
  if (evdenDiv) {
    evdenDiv.innerHTML = '';
    let hasContent = false;

    state.persons.forEach(person => {
      const missed = state.notesDict[person] || [];
      const eksik =
        state.incompleteDays && state.incompleteDays[person]
          ? state.incompleteDays[person]
          : [];
      const incompleteInfo =
        state.incompleteDayTimes && state.incompleteDayTimes[person]
          ? state.incompleteDayTimes[person]
          : {};

      if (!missed.length && !eksik.length) return;
      hasContent = true;

      const row = document.createElement('div');
      row.className = 'evden-row';

      const nameSpan = document.createElement('div');
      nameSpan.className = 'evden-name';
      nameSpan.textContent = person;
      row.appendChild(nameSpan);

      const daysDiv = document.createElement('div');
      daysDiv.className = 'evden-days';

      // 1) Hiç gelinmeyen günler: evden/sahada/izinli etiketi
      missed.forEach(dk => {
        const wrap = document.createElement('span');
        wrap.className = 'day-tag';
        const [y, m, d] = dk.split('-');
        const dateSpan = document.createElement('span');
        dateSpan.className = 'day-date';
        dateSpan.textContent = `${d}.${m}`;
        const sel = document.createElement('select');
        sel.className = 'day-select';
        const current = (gunEtiketleri[person] || {})[dk] || '';
        ETIKET_TIPLERI.forEach(t => {
          const opt = document.createElement('option');
          opt.value = t;
          opt.textContent = ETIKET_LABEL[t];
          if (t === current) opt.selected = true;
          sel.appendChild(opt);
        });
        sel.onchange = () => onGunEtiketiChange(person, dk, sel.value);
        wrap.appendChild(dateSpan);
        wrap.appendChild(sel);
        daysDiv.appendChild(wrap);
      });

      // 2) Kayıt eksik günler: turuncu chip + giriş/çıkış saatleri
      eksik.forEach(dk => {
        const info = incompleteInfo[dk] || { giris: null, cikis: null };
        const wrap = document.createElement('span');
        wrap.className = 'day-tag day-tag-incomplete';

        const [y, m, d] = dk.split('-');
        const dateSpan = document.createElement('span');
        dateSpan.className = 'day-date';
        dateSpan.textContent = `${d}.${m}`;

        const badge = document.createElement('span');
        badge.className = 'day-badge';
        badge.textContent = 'Kayıt eksik';

        const girisInput = document.createElement('input');
        girisInput.type = 'text';
        girisInput.placeholder = 'Giriş';
        girisInput.className = 'time-input';
        if (info.giris != null) girisInput.value = timeToStr(info.giris);

        const cikisInput = document.createElement('input');
        cikisInput.type = 'text';
        cikisInput.placeholder = 'Çıkış';
        cikisInput.className = 'time-input';
        if (info.cikis != null) cikisInput.value = timeToStr(info.cikis);

        const apply = () => {
          if (girisInput.value && cikisInput.value) {
            onEksikGirisCikisChange(person, dk, girisInput.value, cikisInput.value);
          }
        };
        girisInput.addEventListener('change', apply);
        cikisInput.addEventListener('change', apply);
        girisInput.addEventListener('blur', apply);
        cikisInput.addEventListener('blur', apply);

        wrap.appendChild(dateSpan);
        wrap.appendChild(badge);
        wrap.appendChild(girisInput);
        wrap.appendChild(cikisInput);
        daysDiv.appendChild(wrap);
      });

      row.appendChild(daysDiv);
      evdenDiv.appendChild(row);
    });

    if (!hasContent) {
      evdenDiv.innerHTML =
        '<p style="color:#64748b;font-size:0.875rem;">Tüm personel tüm iş günlerinde tam kayıtlı.</p>';
    }
  }

  // Günlük grafik için personel seçimi
  const sel = document.getElementById('personSelect');
  if (sel) {
    sel.innerHTML = state.persons.map(p => `<option value="${p}">${p}</option>`).join('');
    sel.onchange = () => renderDailyChart(sel.value);
    renderDailyChart(sel.value);
  }

  // Notlar
  let notes = '';
  if (state.companyHolidays.length) {
    notes +=
      'Şirket geneli gelinmeyen günler: ' +
      state.companyHolidays
        .map(k => {
          const [y, m, d] = k.split('-');
          return `${d}.${m}.${y}`;
        })
        .join(', ') +
      '\n\n';
  }

  state.persons.forEach(person => {
    const missed = state.notesDict[person] || [];
    const etiketler = gunEtiketleri[person] || {};
    const evden = Object.entries(etiketler)
      .filter(([, t]) => t === 'evden')
      .map(([k]) => k)
      .sort();
    const sahada = Object.entries(etiketler)
      .filter(([, t]) => t === 'sahada')
      .map(([k]) => k)
      .sort();
    const izinli = Object.entries(etiketler)
      .filter(([, t]) => t === 'izinli')
      .map(([k]) => k)
      .sort();
    const eksik =
      state.incompleteDays && state.incompleteDays[person]
        ? [...state.incompleteDays[person]].sort()
        : [];
    const etiketsiz = missed.filter(k => !etiketler[k]).sort();

    const fmt = k => {
      const [y, m, d] = k.split('-');
      return `${d}.${m}.${y}`;
    };

    if (evden.length) notes += `• ${person}: Evden çalışma — ${evden.map(fmt).join(', ')}\n`;
    if (sahada.length) notes += `• ${person}: Sahada çalışma — ${sahada.map(fmt).join(', ')}\n`;
    if (izinli.length) notes += `• ${person}: İzinli — ${izinli.map(fmt).join(', ')}\n`;
    if (eksik.length)
      notes += `• ${person}: Eksik kayıt (sadece giriş/çıkış) — ${eksik.map(fmt).join(', ')}\n`;
    if (etiketsiz.length)
      notes += `• ${person}: İşe gelinmeyen günler — ${etiketsiz.map(fmt).join(', ')}\n`;
    if (!missed.length && !evden.length && !sahada.length && !izinli.length && !eksik.length)
      notes += `• ${person}: Tüm iş günlerinde kayıtlı.\n`;
  });

  const notesEl = document.getElementById('notesContent');
  if (notesEl) notesEl.textContent = notes || 'Veri yok.';
}

function renderDailyChart(person) {
  if (!state || !person) return;

  const dayData = state.personDayTimes[person] || {};
  const allDates = state.workingDates;
  const companySet = new Set(state.companyHolidays || []);
  const eksikSet =
    state.incompleteDays && state.incompleteDays[person]
      ? new Set(state.incompleteDays[person])
      : new Set();
  const etiketler = gunEtiketleri[person] || {};

  const labels = allDates.map(dk => {
    const [, m, d] = dk.split('-');
    return `${d}.${m}`;
  });

  const barData = [];
  const barInfo = [];
  const girisList = [];
  const cikisList = [];

  allDates.forEach(dk => {
    const dt = dayData[dk];
    const et = etiketler[dk];
    let type = 'absent';
    let g = 8;
    let c = 17;
    let hours = null;

    if (dt) {
      g = dt[0];
      c = dt[1];
      hours = Math.round((c - g) * 10) / 10;
      type = 'office';
      girisList.push(g);
      cikisList.push(c);
    } else if (eksikSet.has(dk)) {
      type = 'eksik';
    } else if (et === 'evden') {
      type = 'evden';
      hours = HOURS_PER_DAY;
    } else if (et === 'sahada') {
      type = 'sahada';
      hours = HOURS_PER_DAY;
    } else if (et === 'izinli') {
      type = 'izinli';
    } else if (companySet.has(dk)) {
      type = 'tatil';
    } else {
      type = 'absent';
    }

    // Eksik / tatil / gelmedi / etiketli ama ofis kaydı olmayan günlerde
    // full gün bant (08–17) gösteriyoruz
    if (!dt) {
      g = 8;
      c = 17;
    }

    barData.push([g, c]);
    barInfo.push({ type, hours });
  });

  const colors = barInfo.map(info =>
    info.type === 'office'
      ? info.hours >= 8
        ? 'rgba(59,130,246,0.9)'
        : 'rgba(239,68,68,0.9)'
      : info.type === 'evden'
      ? 'rgba(34,197,94,0.9)'
      : info.type === 'sahada'
      ? 'rgba(14,165,233,0.9)'
      : info.type === 'izinli'
      ? 'rgba(250,204,21,0.9)'
      : info.type === 'tatil'
      ? 'rgba(148,163,184,0.9)'
      : info.type === 'eksik'
      ? 'rgba(249,115,22,0.9)'
      : 'rgba(229,231,235,0.9)',
  );

  const xMin = girisList.length
    ? Math.max(0, Math.floor(Math.min(...girisList)) - 1)
    : 7;
  const xMax = cikisList.length
    ? Math.min(24, Math.ceil(Math.max(...cikisList)) + 1)
    : 19;

  const dailyHeight = Math.max(420, allDates.length * 24);
  document.getElementById('dailyChart').parentElement.style.height = `${dailyHeight}px`;

  if (dailyChart) dailyChart.destroy();

  dailyChart = new Chart(document.getElementById('dailyChart'), {
    type: 'bar',
    data: {
      labels,
      datasets: [
        {
          label: 'Saat',
          data: barData,
          backgroundColor: colors,
          maxBarThickness: 24,
          barPercentage: 0.75,
          categoryPercentage: 0.85,
          borderRadius: 4,
        },
      ],
    },
    options: {
      indexAxis: 'y',
      responsive: true,
      maintainAspectRatio: false,
      layout: { padding: { top: 8, bottom: 8 } },
      plugins: {
        legend: { display: false },
        datalabels: {
          // Tüm barların üzerinde açıklama göster
          display: () => true,
          anchor: 'center',
          align: 'center',
          color: '#0f172a',
          font: { size: 9, weight: '600' },
          formatter: (value, ctx) => {
            const info = barInfo[ctx.dataIndex];
            if (!info) return '';
            if (info.type === 'office') {
              const h = Math.round((info.hours || 0) * 10) / 10;
              return `${h.toString().replace('.', ',')} saat`;
            }
            if (info.type === 'evden') return 'Evden çalışma';
            if (info.type === 'sahada') return 'Sahada çalışma';
            if (info.type === 'izinli') return 'İzinli';
            if (info.type === 'tatil') return 'Şirket geneli gelinmeyen gün';
            if (info.type === 'eksik') return 'Kayıt eksik';
            return 'Gelmedi';
          },
        },
        tooltip: {
          callbacks: {
            label: ctx => {
              const dk = state.workingDates[ctx.dataIndex];
              const info = barInfo[ctx.dataIndex];
              if (info.type === 'office') {
                const [g, c] = dayData[dk];
                return `${timeToStr(g)} - ${timeToStr(c)} (${info.hours} saat)`;
              }
              if (info.type === 'evden')
                return `Evden çalışma (${HOURS_PER_DAY} saat kabul edilir)`;
              if (info.type === 'sahada')
                return `Sahada çalışma (${HOURS_PER_DAY} saat kabul edilir)`;
              if (info.type === 'izinli') return 'İzinli (çalışma süresine dahil edilmez)';
              if (info.type === 'tatil') return 'Şirket geneli gelinmeyen gün';
              if (info.type === 'eksik')
                return 'Eksik kayıt (sadece giriş veya çıkış kaydı var)';
              return 'Gelmedi';
            },
          },
        },
      },
      scales: {
        x: {
          min: xMin,
          max: xMax,
          grid: { color: 'rgba(0,0,0,0.06)' },
          ticks: {
            stepSize: 1,
            color: '#64748b',
            font: { size: 11 },
            callback: v => `${String(Math.floor(v)).padStart(2, '0')}:00`,
          },
        },
        y: {
          grid: { display: false },
          ticks: { color: '#475569', font: { size: 11 }, padding: 8 },
          offset: true,
        },
      },
    },
  });
}

document.getElementById('excelInput').addEventListener('change', async e => {
  const file = e.target.files[0];
  if (!file) return;
  const label = document.getElementById('fileLabel');
  try {
    label.textContent = 'Yükleniyor...';
    label.className = 'file-label';
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    state = loadAndAnalyze(wb);
    gunEtiketleri = {};
    exportSelected = new Set();
    state.persons.forEach(p => {
      gunEtiketleri[p] = {};
    });
    label.textContent = file.name;
    label.className = 'file-label loaded';
    render();
  } catch (err) {
    label.textContent = 'Hata: ' + err.message;
    label.className = 'file-label error';
    alert('Hata: ' + err.message);
  }
});

async function exportPdf() {
  if (!state) {
    alert('Önce bir Excel dosyası yükleyin.');
    return;
  }
  try {
    const thresholdInput = document.getElementById('pdfThreshold');

    let persons = [];
    if (exportSelected.size) {
      persons = [...exportSelected].filter(p => state.persons.includes(p));
    } else {
      const t = thresholdInput ? parseFloat(thresholdInput.value || '0') : 0;
      persons = state.persons.filter(p => getPct(p) < t);
    }

    if (!persons.length) {
      alert(
        'PDF\'e eklenecek personel bulunamadı. Yukarıdan + ile kişi seçebilir veya yüzde eşiğini düşürebilirsiniz.',
      );
      return;
    }

    const doc = new jsPDF({ orientation: 'p', unit: 'mm', format: 'a4' });
    const pageWidth = doc.internal.pageSize.getWidth();

    // Sayfa 1: Mesai yüzdesi grafiği
    const mesaiCanvas = document.getElementById('mesaiChart');
    if (mesaiCanvas) {
      const imgData = mesaiCanvas.toDataURL('image/png', 1.0);
      const imgWidth = pageWidth - 28;
      const imgHeight = (mesaiCanvas.height / mesaiCanvas.width) * imgWidth;
      doc.addImage(imgData, 'PNG', 14, 20, imgWidth, imgHeight);
    }

    // Devamında her kişi için günlük grafik
    for (let i = 0; i < persons.length; i++) {
      const person = persons[i];
      doc.addPage();
      renderDailyChart(person);
      await new Promise(resolve => setTimeout(resolve, 150));

      const dailyCanvas = document.getElementById('dailyChart');
      if (dailyCanvas) {
        const imgData = dailyCanvas.toDataURL('image/png', 1.0);
        const imgWidth = pageWidth - 28;
        const imgHeight = (dailyCanvas.height / dailyCanvas.width) * imgWidth;
        doc.addImage(imgData, 'PNG', 14, 20, imgWidth, imgHeight);
      }
    }

    doc.save('mesai-raporu.pdf');
  } catch (err) {
    console.error(err);
    alert('PDF oluşturulurken bir hata oluştu: ' + err.message);
  }
}

const exportBtn = document.getElementById('exportPdfBtn');
if (exportBtn) {
  exportBtn.addEventListener('click', () => {
    exportPdf();
  });
}

['mesaiGood', 'mesaiMid', 'mesaiGoodColor', 'mesaiMidColor', 'mesaiBadColor'].forEach(
  id => {
    const el = document.getElementById(id);
    if (el) {
      el.addEventListener('change', () => {
        if (state) render();
      });
      el.addEventListener('input', () => {
        if (state) render();
      });
    }
  },
);

async function exportPptx() {
  if (!state) {
    alert('Önce bir Excel dosyası yükleyin.');
    return;
  }
  const thresholdInput = document.getElementById('pdfThreshold');

  let persons = [];
  if (exportSelected.size) {
    persons = [...exportSelected].filter(p => state.persons.includes(p));
  } else {
    const t = thresholdInput ? parseFloat(thresholdInput.value || '0') : 0;
    persons = state.persons.filter(p => getPct(p) < t);
  }
  if (!persons.length) {
    alert(
      'Sunuma eklenecek personel bulunamadı. Yukarıdan + ile kişi seçebilir veya yüzde eşiğini düşürebilirsiniz.',
    );
    return;
  }

  try {
    const pptx = new PptxGenJS();

    // Slide 1: Mesai yüzdesi grafiği
    const slide1 = pptx.addSlide();
    slide1.addText('Mesai Yüzdesi', {
      x: 0.5,
      y: 0.3,
      fontSize: 20,
      bold: true,
    });
    const mesaiCanvas = document.getElementById('mesaiChart');
    if (mesaiCanvas) {
      const imgData = mesaiCanvas.toDataURL('image/png', 1.0);
      // Kişiler grafiğini slaytta biraz daha yukarıda göstermek için y değerini küçülttük
      slide1.addImage({ data: imgData, x: 0.3, y: 0.6, w: 9.4, h: 5.0 });
    }

    // Kişi bazlı günlük grafikler
    for (let i = 0; i < persons.length; i++) {
      const person = persons[i];
      const slide = pptx.addSlide();
      slide.addText(person, {
        x: 0.5,
        y: 0.3,
        fontSize: 18,
        bold: true,
      });

      renderDailyChart(person);
      await new Promise(resolve => setTimeout(resolve, 150));
      const dailyCanvas = document.getElementById('dailyChart');
      if (dailyCanvas) {
        const imgData = dailyCanvas.toDataURL('image/png', 1.0);
        // Kişi bazlı günlük grafikleri de biraz daha yukarı taşıdık
        slide.addImage({ data: imgData, x: 0.3, y: 0.6, w: 9.4, h: 5.0 });
      }
    }

    await pptx.writeFile('mesai_sunumu.pptx');
  } catch (err) {
    console.error(err);
    alert('PPTX oluşturulurken bir hata oluştu: '  + err.message);
  }
}

const exportPptxBtn = document.getElementById('exportPptxBtn');
if (exportPptxBtn) {
  exportPptxBtn.addEventListener('click', () => {
    exportPptx();
  });
}

