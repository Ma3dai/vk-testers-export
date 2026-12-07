// ==UserScript==
// @name         VK Testers — выгрузка моих отчётов в Excel
// @namespace    vk-testers-export
// @version      1.0.2
// @description  Кнопка на странице «Мои отчёты» VK Testers: ID, продукт, заголовок, тип, приоритет, статус, даты, выплата и дата выплаты — в Excel (XLSX) и CSV. Только чтение через обычные страницы отчётов.
// @match        https://vk.ru/*
// @match        https://vk.com/*
// @homepageURL  https://github.com/Ma3dai/vk-testers-export
// @downloadURL  https://github.com/Ma3dai/vk-testers-export/raw/main/vk-testers-export.user.js
// @updateURL    https://github.com/Ma3dai/vk-testers-export/raw/main/vk-testers-export.user.js
// @grant        none
// @run-at       document-idle
// ==/UserScript==

/*
 * Как работает
 *  - На странице «Мои отчёты» (/bugs?act=my) над списком справа, в строке «Найдено N отчётов», появляются кнопки «Выгрузить в Excel» и «CSV».
 *  - По нажатию открывается одно небольшое окно. В нём скрипт открывает список «Мои отчёты»,
 *    нажимает «Показать ещё», затем по очереди открывает страницы ваших отчётов и читает текст
 *    («Текущий статус», «Приоритет», «Оплачен … руб.»). Окно можно свернуть, закрывать нельзя.
 *  - Никаких запросов к API и никаких изменений: только открытие страниц, как вручную, с паузой 1–2 с.
 *  - Прочитанное кэшируется в localStorage этого браузера. При повторной выгрузке страницы
 *    оплаченных отчётов не открываются; отклонённые — только если сменился статус;
 *    остальные — если сменился статус или с прошлой проверки прошло 3 дня.
 *    Shift + клик по кнопке — перечитать все страницы (например, после пришедшей выплаты).
 *  - «CSV» выгружает то же самое из кэша, без нового прохода.
 */
(function () {
  'use strict';

  const PAUSE_MS = [1000, 2000];
  const RECHECK_DAYS = 3;
  const PAGE_TIMEOUT_MS = 30000;
  const STATUSES = ['открыт', 'верифицирован', 'отклонён', 'исправлен', 'не будет исправлен', 'неактуален',
    'на рассмотрении', 'в работе', 'готов к тестированию', 'дубликат', 'отложен', 'переоткрыт', 'закрыт',
    'не воспроизводится', 'требует уточнения', 'заблокирован'];
  const FINAL_UNPAID = ['отклонён', 'дубликат'];
  const MONTHS = { янв: 0, фев: 1, мар: 2, апр: 3, мая: 4, май: 4, июн: 5, июл: 6, авг: 7, сен: 8, окт: 9, ноя: 10, дек: 11 };
  const COLS = [
    ['id', 'ID отчёта', 11], ['product', 'Продукт', 24], ['title', 'Заголовок', 70], ['type', 'Тип', 24],
    ['priority', 'Приоритет', 12], ['status', 'Статус', 20], ['grade', 'Оценка', 16], ['created', 'Создан', 16],
    ['changed', 'Изменён', 16], ['paidRub', 'Выплата, ₽', 11], ['paidAt', 'Дата выплаты', 16],
    ['platforms', 'Платформы', 14], ['version', 'Версия', 10]];

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const pause = () => sleep(PAUSE_MS[0] + Math.random() * (PAUSE_MS[1] - PAUSE_MS[0]));
  const uid = () => (window.vk && window.vk.id) || 0;
  const cacheKey = () => 'vk-testers-export:' + uid();
  const loadCache = () => { try { return JSON.parse(localStorage.getItem(cacheKey()) || '{}'); } catch (e) { return {}; } };
  const saveCache = (c) => localStorage.setItem(cacheKey(), JSON.stringify(c));
  const isMyReports = () => location.pathname === '/bugs' && new URLSearchParams(location.search).get('act') === 'my';
  const cap = (s) => (s ? s[0].toUpperCase() + s.slice(1) : '');

  // ------------------------------------------------------------ даты: «4 ноя 2026, 22:07», «17 ноя в 18:19», «вчера в 16:20»
  function parseDate(s) {
    if (!s) return null;
    s = s.trim().toLowerCase();
    const now = new Date();
    const tm = s.match(/(\d{1,2}):(\d{2})/);
    const hh = tm ? +tm[1] : 0, mi = tm ? +tm[2] : 0;
    if (/^(сегодня|вчера)/.test(s)) {
      const d = new Date(now.getFullYear(), now.getMonth(), now.getDate() - (s.startsWith('вчера') ? 1 : 0), hh, mi);
      return d;
    }
    const m = s.match(/^(\d{1,2})\s+([а-я]{3})[а-я]*\.?\s*(\d{4})?/);
    if (!m || !(m[2] in MONTHS)) return null;
    let d = new Date(m[3] ? +m[3] : now.getFullYear(), MONTHS[m[2]], +m[1], hh, mi);
    if (!m[3] && d - now > 864e5) d = new Date(d.getFullYear() - 1, d.getMonth(), d.getDate(), hh, mi);
    return d;
  }
  const excelDate = (d) => (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes()) - Date.UTC(1899, 11, 30)) / 864e5;
  const isoDate = (d) => d ? `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}` : '';

  // ------------------------------------------------------------ окно-проходчик
  async function waitFor(w, pred, timeout) {
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      if (w.closed) throw new Error('окно выгрузки закрыто');
      try { const v = pred(); if (v) return v; } catch (e) { /* документ ещё грузится */ }
      await sleep(300);
    }
    return null;
  }

  function listRows(doc) {
    const out = new Map();
    for (const a of doc.querySelectorAll('a[href]')) {
      const m = (a.getAttribute('href') || '').match(/^\/bug(\d+)$/);
      if (!m || out.has(m[1])) continue;
      const title = (a.innerText || '').trim();
      if (!title) continue;
      let row = a;
      for (let i = 0; i < 8 && row.parentElement; i++) {
        const ids = new Set([...row.parentElement.querySelectorAll('a[href]')]
          .map((x) => ((x.getAttribute('href') || '').match(/^\/bug(\d+)$/) || [])[1]).filter(Boolean));
        if (ids.size > 1) break;
        row = row.parentElement;
      }
      const lines = (row.innerText || '').split('\n').map((x) => x.trim().toLowerCase()).filter(Boolean);
      out.set(m[1], { id: m[1], title, listStatus: lines.find((l) => STATUSES.includes(l)) || '' });
    }
    return [...out.values()];
  }

  async function readList(w, say) {
    w.location.href = '/bugs?act=my';
    const ok = await waitFor(w, () => w.location.search.includes('act=my') && listRows(w.document).length > 0, PAGE_TIMEOUT_MS);
    if (!ok) throw new Error('список «Мои отчёты» не открылся');
    const total = +((w.document.body.innerText.match(/Найдено\s+(\d+)/) || [])[1] || 0);
    let misses = 0;
    for (let k = 0; k < 300 && misses < 4; k++) {
      const n = listRows(w.document).length;
      say(`Список: ${n} из ${total || '?'}`);
      if (total && n >= total) break;
      const btn = await waitFor(w, () => {
        w.scrollTo(0, w.document.body.scrollHeight);
        const b = [...w.document.querySelectorAll('button')].find((x) => /Показать ещё/.test(x.innerText || ''));
        if (b) b.scrollIntoView({ block: 'center' });
        return b;
      }, 10000);
      if (!btn) { misses++; console.log('[vk-testers-export] нет «Показать ещё» при', n); continue; }
      btn.click();
      if (await waitFor(w, () => listRows(w.document).length > n, 20000)) { misses = 0; await pause(); }
      else { misses++; console.log('[vk-testers-export] список не вырос после клика при', n); }
    }
    const rows = listRows(w.document);
    return { rows, total };
  }

  async function readReport(w, id) {
    w.location.href = '/bug' + id;
    const got = await waitFor(w, () => {
      if (w.location.pathname !== '/bug' + id) return null;
      const t = w.document.body.innerText;
      return /Текущий статус/.test(t) && /Дата создания/.test(t);
    }, PAGE_TIMEOUT_MS);
    if (!got) return null;
    await sleep(400);   // блок выплаты дорисовывается вместе с «Общей информацией», даём кадр
    const t = w.document.body.innerText;
    const g = (re) => ((t.match(re) || [])[1] || '').trim();
    const pay = t.match(/Оплачен\s+([^\n]+?)\s*\n\s*([\d\s]+)\s*руб/);
    return {
      product: g(new RegExp('#' + id + '\\s*\\n\\s*([^\\n]+)')),
      pageTitle: (w.document.title || '').trim(),
      status: g(/Текущий статус\s*\n\s*([^\n]+)/),
      type: g(/Тип проблемы\s*\n\s*([^\n]+)/),
      priority: g(/Приоритет\s*\n\s*([^\n]+)/),
      version: g(/Версия продукта в отчёте\s*\n\s*([^\n]+)/),
      created: g(/Дата создания\s*\n\s*([^\n]+)/),
      changed: g(/Последнее изменение\s*([^\n]+)/),
      platforms: g(/Платформы и версии ОС\s*\n\s*([^\n]+)/),
      grade: pay ? 'Оплачен' : (/ожидает оценки/i.test(t) ? 'Ожидает оценки' : ''),
      paidRub: pay ? +pay[2].replace(/\D/g, '') : null,
      paidRaw: pay ? pay[1].trim() : '',
      fetched: Date.now(),
    };
  }

  function needPage(row, c, full) {
    if (full || !c || !c.fetched) return true;
    if (c.paidRub) return false;
    if (row.listStatus && row.listStatus !== c.listStatus) return true;
    if (FINAL_UNPAID.includes(row.listStatus || (c.status || '').toLowerCase())) return false;
    return Date.now() - c.fetched >= RECHECK_DAYS * 864e5;
  }

  // ------------------------------------------------------------ записи для выгрузки
  function records(cache) {
    const order = cache._order || Object.keys(cache).filter((k) => /^\d+$/.test(k));
    const recs = order.map((id) => {
      const c = cache[id] || {};
      return {
        id: +id, product: c.product || '', title: c.title || c.pageTitle || '', type: c.type || '',
        priority: c.priority || '', status: cap(c.listStatus || (c.status || '').toLowerCase()),
        grade: c.grade || '', created: parseDate(c.created), changed: parseDate(c.changed),
        paidRub: c.paidRub || null, paidAt: parseDate(c.paidRaw), platforms: c.platforms || '', version: c.version || '',
      };
    });
    recs.sort((a, b) => (b.created || 0) - (a.created || 0));
    return recs;
  }

  // ------------------------------------------------------------ XLSX без библиотек (zip без сжатия)
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(u8) { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC[(c ^ u8[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function zip(files, type) {
    const enc = new TextEncoder(), parts = [], central = [];
    let offset = 0;
    for (const f of files) {
      const name = enc.encode(f.name), data = enc.encode(f.text), crc = crc32(data), sz = data.length;
      const lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true);
      lh.setUint16(12, 0x21, true); lh.setUint32(14, crc, true); lh.setUint32(18, sz, true); lh.setUint32(22, sz, true);
      lh.setUint16(26, name.length, true);
      parts.push(new Uint8Array(lh.buffer), name, data);
      const ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true);
      ch.setUint16(14, 0x21, true); ch.setUint32(16, crc, true); ch.setUint32(20, sz, true); ch.setUint32(24, sz, true);
      ch.setUint16(28, name.length, true); ch.setUint32(42, offset, true);
      central.push(new Uint8Array(ch.buffer), name);
      offset += 30 + name.length + sz;
    }
    const cd = central.reduce((s, p) => s + p.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
    end.setUint32(12, cd, true); end.setUint32(16, offset, true);
    return new Blob([...parts, ...central, new Uint8Array(end.buffer)], { type });
  }

  const esc = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const colName = (i) => { let s = ''; i++; while (i) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = (i - m - 1) / 26; } return s; };
  // стили: 0 обычный, 1 шапка, 2 дата, 3 рубли, 4 ссылка, 5 жирный
  function cellXml(ref, v, s) {
    if (v === null || v === undefined || v === '') return s ? `<c r="${ref}" s="${s}"/>` : '';
    if (typeof v === 'object' && 'f' in v) {
      const isStr = typeof v.v === 'string';
      return `<c r="${ref}"${s ? ` s="${s}"` : ''}${isStr ? ' t="str"' : ''}><f>${esc(v.f)}</f><v>${esc(v.v)}</v></c>`;
    }
    if (typeof v === 'number') return `<c r="${ref}"${s ? ` s="${s}"` : ''}><v>${v}</v></c>`;
    return `<c r="${ref}"${s ? ` s="${s}"` : ''} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  }
  const rowXml = (r, cells) => `<row r="${r}">${cells.map(([v, s], j) => cellXml(colName(j) + r, v, s)).join('')}</row>`;

  function buildXlsx(recs) {
    const n = recs.length + 1, last = colName(COLS.length - 1);
    const rows = [rowXml(1, COLS.map(([, h]) => [h, 1]))];
    recs.forEach((r, i) => rows.push(rowXml(i + 2, COLS.map(([k]) => {
      const v = r[k];
      if (k === 'id') return [{ f: `HYPERLINK("https://vk.ru/bug${v}",${v})`, v }, 4];
      if (v instanceof Date) return [excelDate(v), 2];
      if (k === 'paidRub') return [v, 3];
      return [v, 0];
    }))));
    const sheet1 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetViews><sheetView workbookViewId="0" tabSelected="1"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>
<cols>${COLS.map(([, , w], j) => `<col min="${j + 1}" max="${j + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>
<sheetData>${rows.join('')}</sheetData>
<autoFilter ref="A1:${last}${n}"/>
</worksheet>`;

    // «Итоги»: формулы от листа «Отчёты», значения посчитаны заранее (видны и без пересчёта)
    const col = (k) => colName(COLS.findIndex(([x]) => x === k));
    const rng = (k) => `'Отчёты'!$${col(k)}$2:$${col(k)}$${n}`;
    const paid = recs.filter((r) => r.paidRub);
    const sum = (arr) => arr.reduce((s, r) => s + (r.paidRub || 0), 0);
    const srows = [
      [['Всего отчётов', 5], [{ f: `COUNTA(${rng('title')})`, v: recs.length }, 0]],
      [['Выплачено, ₽', 5], [{ f: `SUM(${rng('paidRub')})`, v: sum(paid) }, 3]],
      [['Оплаченных отчётов', 5], [{ f: `COUNT(${rng('paidRub')})`, v: paid.length }, 0]],
      [['Выгружено', 5], [excelDate(new Date()), 2]],
      [],
    ];
    const block = (title, key, values) => {
      srows.push([[title, 1], ['Отчётов', 1], ['Выплачено, ₽', 1]]);
      for (const v of values) {
        const r = srows.length + 1, same = recs.filter((x) => x[key] === v);
        srows.push([[v, 0], [{ f: `COUNTIF(${rng(key)},A${r})`, v: same.length }, 0],
          [{ f: `SUMIFS(${rng('paidRub')},${rng(key)},A${r})`, v: sum(same) }, 3]]);
      }
      srows.push([]);
    };
    const uniq = (key) => [...new Set(recs.map((r) => r[key]).filter(Boolean))];
    block('Статус', 'status', uniq('status').sort());
    block('Приоритет', 'priority', ['Уязвимость', 'Критический', 'Высокий', 'Средний', 'Низкий'].filter((p) => recs.some((r) => r.priority === p)));
    block('Продукт', 'product', uniq('product').sort((a, b) => recs.filter((r) => r.product === b).length - recs.filter((r) => r.product === a).length));
    const sheet2 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cols><col min="1" max="1" width="34" customWidth="1"/><col min="2" max="2" width="16" customWidth="1"/><col min="3" max="3" width="14" customWidth="1"/></cols>
<sheetData>${srows.map((cells, i) => rowXml(i + 1, cells)).join('')}</sheetData>
</worksheet>`;

    const files = [
      { name: '[Content_Types].xml', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>` },
      { name: '_rels/.rels', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>` },
      { name: 'xl/workbook.xml', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<bookViews><workbookView/></bookViews>
<sheets><sheet name="Отчёты" sheetId="1" r:id="rId1"/><sheet name="Итоги" sheetId="2" r:id="rId2"/></sheets>
<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'Отчёты'!$A$1:$${last}$${n}</definedName></definedNames>
<calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>` },
      { name: 'xl/_rels/workbook.xml.rels', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>` },
      { name: 'xl/styles.xml', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="dd.mm.yyyy hh:mm"/><numFmt numFmtId="165" formatCode="#,##0"/></numFmts>
<fonts count="3"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font><font><u/><sz val="10"/><color rgb="FF0563C1"/><name val="Arial"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDE6F0"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="6">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="1" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>` },
      { name: 'xl/worksheets/sheet1.xml', text: sheet1 },
      { name: 'xl/worksheets/sheet2.xml', text: sheet2 },
    ];
    return zip(files, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  }

  function buildCsv(recs) {
    const q = (v) => { const s = v instanceof Date ? isoDate(v) : (v === null || v === undefined ? '' : String(v)); return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
    const lines = [COLS.map(([k]) => k).join(',')].concat(recs.map((r) => COLS.map(([k]) => q(r[k])).join(',')));
    return new Blob(['﻿' + lines.join('\r\n') + '\r\n'], { type: 'text/csv;charset=utf-8' });
  }

  function download(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }
  const stamp = () => isoDate(new Date()).replace(/[: ]/g, '-');

  // ------------------------------------------------------------ панель
  let panel, btn, csvBtn, info, running = false, stopFlag = false;
  function say(msg) { if (info) { info.textContent = msg; info.title = msg; } }

  // Панель встраивается справа в строку «Найдено N отчётов» над списком — ничего не перекрывает.
  // Если такой строки нет (вёрстка поменялась), панель висит сверху справа под шапкой VK.
  const PANEL_INLINE = 'float:right;margin:-6px 12px 0 12px;display:flex;font-weight:400;align-items:center;gap:8px;font:13px/1.4 -apple-system,Segoe UI,Roboto,Arial,sans-serif;color:#000';
  const PANEL_FIXED = 'position:fixed;right:20px;top:64px;z-index:10000;display:flex;align-items:center;gap:8px;background:#fff;border:1px solid #d3d9de;border-radius:10px;padding:8px 10px;box-shadow:0 4px 16px rgba(0,0,0,.12);font:13px/1.4 -apple-system,Segoe UI,Roboto,Arial,sans-serif;color:#000';
  const findAnchor = () => document.querySelector('.bt_reports_found') ||
    [...document.querySelectorAll('h1,h2,h3,h4')].find((e) => /^Найдено\s+\d+\s+отч/.test((e.firstChild && e.firstChild.textContent || '').trim()));

  function placePanel() {
    const a = findAnchor();
    if (a) {
      panel.style.cssText = PANEL_INLINE; panel.dataset.mode = 'inline';
      if (panel.parentElement !== a) a.appendChild(panel);   // внутрь строки, левее значка сортировки
    } else if (!panel.isConnected) {
      panel.style.cssText = PANEL_FIXED; panel.dataset.mode = 'fixed';
      document.body.appendChild(panel);
    }
  }

  function makePanel() {
    panel = document.createElement('div');
    panel.id = 'vk-testers-export';
    info = document.createElement('span');
    info.style.cssText = 'color:#626d7a;font-size:12px;max-width:420px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis';
    btn = document.createElement('button');
    btn.textContent = 'Выгрузить в Excel';
    btn.title = 'Откроется отдельное окно, его можно свернуть. Shift + клик — перечитать все страницы отчётов';
    btn.style.cssText = 'background:#0077ff;color:#fff;border:0;border-radius:8px;padding:6px 14px;font:inherit;font-weight:600;cursor:pointer;white-space:nowrap';
    csvBtn = document.createElement('button');
    csvBtn.textContent = 'CSV';
    csvBtn.title = 'Выгрузить CSV из последнего прохода';
    csvBtn.style.cssText = 'background:#f0f2f5;color:#000;border:0;border-radius:8px;padding:6px 12px;font:inherit;cursor:pointer';
    const c = loadCache();
    info.textContent = c._at ? `Последняя выгрузка: ${isoDate(new Date(c._at))}` : '';
    panel.append(info, btn, csvBtn);
    placePanel();
    btn.addEventListener('click', (e) => (running ? (stopFlag = true, say('Останавливаю…')) : run(e.shiftKey)));
    csvBtn.addEventListener('click', () => {
      const cache = loadCache();
      if (!cache._order) return say('Сначала нажмите «Выгрузить в Excel».');
      download(buildCsv(records(cache)), `vk-testers-reports-${stamp()}.csv`);
    });
  }

  async function run(full) {
    if (!uid()) return say('Не удалось определить аккаунт: войдите в VK и обновите страницу.');
    const w = window.open('/bugs?act=my', 'vk-testers-export', 'popup,width=520,height=420,left=40,top=40');
    if (!w) return say('Браузер заблокировал окно: разрешите всплывающие окна для vk.ru и нажмите ещё раз.');
    running = true; stopFlag = false; btn.textContent = 'Стоп';
    const cache = loadCache();
    try {
      const { rows, total } = await readList(w, say);
      if (total && rows.length < total) say(`Внимание: в списке ${rows.length} из ${total}`);
      const limit = +(localStorage.getItem('vk-testers-export:limit') || 0);   // для проверки скрипта
      let todo = rows.filter((r) => needPage(r, cache[r.id], full));
      if (limit) todo = todo.slice(0, limit);
      let k = 0;
      for (const r of todo) {
        if (stopFlag) break;
        k++;
        say(`Отчёт ${k} из ${todo.length} (#${r.id}), осталось ~${Math.ceil((todo.length - k) * 4.5 / 60)} мин`);
        const d = await readReport(w, r.id);
        if (d) cache[r.id] = Object.assign(cache[r.id] || {}, d, { listStatus: r.listStatus || (d.status || '').toLowerCase() });
        if (k % 10 === 0) saveCache(cache);
        await pause();
      }
      for (const r of rows) {
        const c = cache[r.id] = cache[r.id] || {};
        c.title = r.title;
        if (r.listStatus) c.listStatus = r.listStatus;
      }
      // неполный список не затирает прошлый: отчёты, которые не догрузились, остаются из кэша
      const ids = rows.map((r) => r.id);
      const partial = total && rows.length < total;
      cache._order = partial ? ids.concat((cache._order || []).filter((id) => !ids.includes(id))) : ids;
      cache._at = Date.now();
      saveCache(cache);
      const recs = records(cache);
      download(buildXlsx(recs), `vk-testers-reports-${stamp()}.xlsx`);
      const paid = recs.filter((r) => r.paidRub);
      say(`${stopFlag ? 'Остановлено. ' : ''}Готово: ${recs.length} отчётов, оплачено ${paid.length} на ${paid.reduce((s, r) => s + r.paidRub, 0).toLocaleString('ru-RU')} ₽` +
        (partial ? `. Список догрузился не полностью (${rows.length} из ${total}) — запустите ещё раз` : ''));
    } catch (e) {
      saveCache(cache);
      say('Ошибка: ' + e.message + '. Прочитанное сохранено, можно запустить снова.');
    } finally {
      running = false; btn.textContent = 'Выгрузить в Excel';
      try { if (!w.closed) w.close(); } catch (e) { /* уже закрыто */ }
    }
  }

  // VK — одностраничное приложение: панель показываем, только пока открыт «Мои отчёты»,
  // и не показываем внутри окна-проходчика.
  setInterval(() => {
    if (window.name === 'vk-testers-export') return;
    const want = isMyReports();
    if (want && !panel) makePanel();
    else if (want && (!panel.isConnected || panel.dataset.mode === 'fixed' || panel.parentElement !== findAnchor())) placePanel();
    if (!want && panel && panel.isConnected && !running) panel.remove();
  }, 1000);
})();
