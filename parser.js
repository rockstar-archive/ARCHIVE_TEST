/* ============================================================================
 * parser.js — Dynamic Archive Tracker XLSX Parser
 * Zero external dependencies. Supports:
 *   - Multi-tag comma-separated Content Types (with typo normalization)
 *   - Section divider rows inside tabs (e.g. LOST MEDIA / WANTED MEDIA)
 *   - Rich-text Excel font color runs (Archived/Incomplete/Missing/Not Relevant)
 *   - Notice banners & invite/community tabs
 *   - Hyperlinks (native, HYPERLINK() formulas, inline URLs)
 *   - Smart platform, year, file extension & title extraction
 * ============================================================================ */

(function (global) {
  'use strict';

  const STATUS_META = {
    archived: { key: 'archived', label: 'Archived', dot: 'dot-archived', badge: 'st-archived', order: 1 },
    devkit:   { key: 'devkit',   label: 'Devkit',   dot: 'dot-devkit',   badge: 'st-devkit',   order: 2 },
    lost:     { key: 'lost',     label: 'Lost Media', dot: 'dot-lost',   badge: 'st-lost',     order: 3 },
    wanted:   { key: 'wanted',   label: 'Wanted Media', dot: 'dot-wanted', badge: 'st-wanted', order: 4 },
    other:    { key: 'other',    label: 'Other',    dot: 'dot-other',    badge: 'st-other',    order: 5 },
  };

  const DEVKIT_ITEM_META = {
    archived:    { key: 'archived',    label: 'Archived',     badge: 'st-archived',    dot: 'dot-archived' },
    incomplete:  { key: 'incomplete',  label: 'Incomplete',   badge: 'st-incomplete',  dot: 'dot-incomplete' },
    missing:     { key: 'missing',     label: 'Missing',      badge: 'st-lost',        dot: 'dot-lost' },
    notrelevant: { key: 'notrelevant', label: 'Not Relevant', badge: 'st-notrelevant', dot: 'dot-notrelevant' },
    unknown:     { key: 'unknown',     label: 'Info',         badge: 'st-other',       dot: 'dot-other' },
  };

  // ---------- Helpers ----------

  function extractSheetId(input) {
    const trimmed = String(input || '').trim();
    if (!trimmed) return null;
    const match = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{20,})/);
    if (match) return match[1];
    if (/^[a-zA-Z0-9_-]{20,}$/.test(trimmed)) return trimmed;
    return null;
  }

  function getExportUrl(sheetId) {
    return `https://docs.google.com/spreadsheets/d/${encodeURIComponent(sheetId)}/export?format=xlsx`;
  }

  function getSheetViewUrl(sheetId) {
    return `https://docs.google.com/spreadsheets/d/${encodeURIComponent(sheetId)}`;
  }

  function colLettersToIndex(letters) {
    let idx = 0;
    for (let i = 0; i < letters.length; i++) idx = idx * 26 + (letters.charCodeAt(i) - 64);
    return idx - 1;
  }

  function splitCellRef(ref) {
    const m = /^([A-Z]+)(\d+)$/.exec(ref || '');
    return m ? { col: colLettersToIndex(m[1]), row: parseInt(m[2], 10) } : null;
  }

  function cleanText(s) {
    return String(s || '').replace(/\r\n?/g, '\n').replace(/[ \t]+\n/g, '\n').replace(/\n[ \t]+/g, '\n').trim();
  }

  function singleLine(s) {
    return String(s || '').replace(/\s+/g, ' ').trim();
  }

  function isPlaceholder(v) {
    const s = String(v || '').trim().toLowerCase();
    return s === '' || s === '-' || s === '—' || s === '–' || s === 'n/a' || s === 'none';
  }

  function sanitizeUrl(url) {
    const u = String(url || '').trim();
    if (/^(https?|pnm):\/\/\S+/i.test(u)) return u;
    return null;
  }

  function getUrlDomain(url) {
    try {
      const parsed = new URL(url);
      if (parsed.protocol === 'pnm:') return `${parsed.hostname} (legacy pnm)`;
      const h = parsed.hostname.replace(/^www\./, '');
      if (h.includes('archive.org')) return 'Archive.org';
      if (h.includes('buzzheavier.com')) return 'Buzzheavier';
      if (h.includes('youtube.com') || h.includes('youtu.be')) return 'YouTube';
      if (h.includes('drive.google.com')) return 'Google Drive';
      if (h.includes('discord.')) return 'Discord';
      if (h === 'x.com' || h.includes('twitter.com')) return 'X / Twitter';
      if (h.includes('imgur.com')) return 'Imgur';
      if (h.includes('umdatabase.net')) return 'UMDatabase';
      if (h.includes('assemblergames.')) return 'AssemblerGames';
      if (h.includes('reddit.com')) return 'Reddit';
      if (h.includes('wayback') || h.includes('web.archive.org')) return 'Wayback';
      return h;
    } catch (_) {
      return 'link';
    }
  }

  // ---------- Minimal Pure-JS ZIP Extractor ----------

  async function inflateRaw(compressedBytes) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('This browser does not support DecompressionStream.');
    }
    const ds = new DecompressionStream('deflate-raw');
    const stream = new Blob([compressedBytes]).stream().pipeThrough(ds);
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function unzipEntries(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const decoder = new TextDecoder('utf-8');

    const minPos = Math.max(0, bytes.length - 65557);
    let eocdOffset = -1;
    for (let i = bytes.length - 22; i >= minPos; i--) {
      if (view.getUint32(i, true) === 0x06054b50) { eocdOffset = i; break; }
    }
    if (eocdOffset === -1) throw new Error('Invalid .xlsx file (ZIP directory not found).');

    const total = view.getUint16(eocdOffset + 10, true);
    const cdOffset = view.getUint32(eocdOffset + 16, true);
    const entries = new Map();

    let ptr = cdOffset;
    for (let i = 0; i < total; i++) {
      if (view.getUint32(ptr, true) !== 0x02014b50) break;
      const method = view.getUint16(ptr + 10, true);
      const compSize = view.getUint32(ptr + 20, true);
      const nameLen = view.getUint16(ptr + 28, true);
      const extraLen = view.getUint16(ptr + 30, true);
      const commentLen = view.getUint16(ptr + 32, true);
      const lhOffset = view.getUint32(ptr + 42, true);
      const name = decoder.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;
      if (name.endsWith('.xml') || name.endsWith('.rels')) {
        entries.set(name, { method, compSize, lhOffset });
      }
    }

    async function readText(name) {
      const e = entries.get(name);
      if (!e) return null;
      const lh = e.lhOffset;
      if (view.getUint32(lh, true) !== 0x04034b50) throw new Error(`Corrupt entry: ${name}`);
      const ln = view.getUint16(lh + 26, true);
      const le = view.getUint16(lh + 28, true);
      const comp = bytes.subarray(lh + 30 + ln + le, lh + 30 + ln + le + e.compSize);
      if (e.method === 0) return decoder.decode(comp);
      if (e.method === 8) return decoder.decode(await inflateRaw(comp));
      throw new Error(`Unsupported compression method ${e.method}`);
    }

    return { readText };
  }

  // ---------- XML Helpers ----------

  function parseXml(xmlText) {
    return new DOMParser().parseFromString(xmlText, 'application/xml');
  }

  function childByLocal(el, name) {
    for (let i = 0; i < el.childNodes.length; i++) {
      const n = el.childNodes[i];
      if (n.nodeType === 1 && n.localName === name) return n;
    }
    return null;
  }

  function childrenByLocal(el, name) {
    const out = [];
    for (let i = 0; i < el.childNodes.length; i++) {
      const n = el.childNodes[i];
      if (n.nodeType === 1 && n.localName === name) out.push(n);
    }
    return out;
  }

  function allByLocal(doc, name) {
    const all = doc.getElementsByTagName('*');
    const out = [];
    for (let i = 0; i < all.length; i++) {
      if (all[i].localName === name) out.push(all[i]);
    }
    return out;
  }

  // ---------- Rich Text Color Classification ----------

  function classifyRgbColor(argb) {
    if (!argb || argb.length < 6) return 'unknown';
    const hex = argb.length === 8 ? argb.slice(2).toUpperCase() : argb.toUpperCase();
    const r = parseInt(hex.slice(0, 2), 16);
    const g = parseInt(hex.slice(2, 4), 16);
    const b = parseInt(hex.slice(4, 6), 16);
    if (Number.isNaN(r) || Number.isNaN(g) || Number.isNaN(b)) return 'unknown';
    // Ignore near-black / near-white neutral text
    if (r + g + b < 80 || r + g + b > 700) return 'unknown';
    // Green = Archived
    if (g > 150 && g > r + 40 && g > b + 40) return 'archived';
    // Red = Missing
    if (r > 170 && g < 90 && b < 90) return 'missing';
    // Blue = Not Relevant (retail)
    if (b > 150 && b > r + 40 && b > g + 40) return 'notrelevant';
    // Amber / Yellow / Orange = Incomplete
    if (r > 180 && g > 120 && b < 110) return 'incomplete';
    return 'unknown';
  }

  function parseDevkitRuns(runs) {
    if (!runs || !runs.length) return [];
    // Rebuild logical lines while keeping dominant status color per line
    const lines = [];
    let currentText = '';
    let currentStatus = 'unknown';

    const flush = () => {
      const cleaned = singleLine(currentText);
      if (cleaned && !isPlaceholder(cleaned)) {
        lines.push({ text: cleaned, status: currentStatus });
      }
      currentText = '';
      currentStatus = 'unknown';
    };

    for (const run of runs) {
      const status = classifyRgbColor(run.color);
      const parts = String(run.text || '').replace(/\r\n?/g, '\n').split('\n');
      parts.forEach((part, idx) => {
        if (part.trim() && status !== 'unknown' && currentStatus === 'unknown') {
          currentStatus = status;
        } else if (part.trim() && status !== 'unknown' && currentStatus !== status && currentText.trim()) {
          // Handle inline color switch inside same paragraph when semicolon-separated
          if (currentText.trim().endsWith(';') || /^\d+\./.test(part.trim())) {
            flush();
            currentStatus = status;
          }
        }
        currentText += part;
        if (idx < parts.length - 1) flush();
      });
    }
    flush();

    return lines.map((l) => ({
      text: l.text,
      status: l.status,
      ...(DEVKIT_ITEM_META[l.status] || DEVKIT_ITEM_META.unknown),
    }));
  }

  // ---------- Link Extraction ----------

  function extractFormulaLinks(formula) {
    if (!formula) return [];
    const out = [];
    const re = /HYPERLINK\s*\(\s*"((?:""|[^"])*)"\s*(?:[,;]\s*"((?:""|[^"])*)")?\s*\)/gi;
    let m;
    while ((m = re.exec(formula)) !== null) {
      const url = sanitizeUrl(m[1].replace(/""/g, '"'));
      const label = (m[2] || '').replace(/""/g, '"').trim();
      if (url) out.push({ url, label: label || getUrlDomain(url), domain: getUrlDomain(url) });
    }
    return out;
  }

  function extractInlineUrls(text) {
    if (!text) return [];
    const out = [];
    const re = /(?:https?|pnm):\/\/[^\s<>"')\]}]+/gi;
    let m;
    while ((m = re.exec(text)) !== null) {
      const url = sanitizeUrl(m[0].replace(/[.,;:!?]+$/, ''));
      if (url) out.push({ url, label: getUrlDomain(url), domain: getUrlDomain(url) });
    }
    return out;
  }

  function dedupeLinks(links) {
    const seen = new Set();
    const out = [];
    for (const l of links) {
      if (!l || !l.url || seen.has(l.url)) continue;
      seen.add(l.url);
      out.push(l);
    }
    return out;
  }

  // ---------- Smart Metadata Extraction ----------

  function normalizeTypeTag(tag) {
    const t = singleLine(tag);
    if (!t) return '';
    if (/^presentaion$/i.test(t)) return 'Presentation';
    return t;
  }

  function extractTypes(rawType) {
    if (!rawType || isPlaceholder(rawType)) return [];
    const seen = new Set();
    const out = [];
    for (const part of String(rawType).split(/[,;|]/)) {
      const clean = normalizeTypeTag(part);
      if (!clean) continue;
      const low = clean.toLowerCase();
      if (!seen.has(low)) {
        seen.add(low);
        out.push(clean);
      }
    }
    return out;
  }

  function extractFileExt(title) {
    const m = /\.(rar|zip|7z|iso|tar|gz|pdf|pkg|mp4|mov|wmv)$/i.exec(String(title || '').trim());
    return m ? m[1].toLowerCase() : '';
  }

  function normalizePlatform(val) {
    const low = singleLine(val).toLowerCase();
    if (!low) return '';
    if (/^playstation\s*1$|^ps1$|^psx$/.test(low)) return 'PS1';
    if (/^playstation\s*2$|^ps2$/.test(low)) return 'PS2';
    if (/^playstation\s*3$|^ps3$/.test(low)) return 'PS3';
    if (/^playstation\s*4$|^ps4$/.test(low)) return 'PS4';
    if (/^playstation\s*5$|^ps5$/.test(low)) return 'PS5';
    if (/^psp$/.test(low)) return 'PSP';
    if (/xbox\s*360|x360/.test(low)) return 'Xbox 360';
    if (/xbox\s*one/.test(low)) return 'Xbox One';
    if (/og\s*xbox|original\s*xbox|^xbox$/.test(low)) return 'Original Xbox';
    if (/ms-?dos/.test(low)) return 'MS-DOS';
    if (/^win(dows)?\b|^pc$/.test(low)) return 'PC / Windows';
    if (/android/.test(low)) return 'Android';
    if (/game\s*boy\s*advance|^gba$/.test(low)) return 'Game Boy Advance';
    if (/game\s*boy|^gb$/.test(low)) return 'Game Boy';
    if (/dreamcast/.test(low)) return 'Dreamcast';
    if (/^wii$/.test(low)) return 'Nintendo Wii';
    if (/^n64$|nintendo\s*64/.test(low)) return 'Nintendo 64';
    if (/^nds$|nintendo\s*ds/.test(low)) return 'Nintendo DS';
    if (/snes/.test(low)) return 'SNES';
    if (/mac|osx|macos/.test(low)) return 'Mac';
    return singleLine(val);
  }

  function inferPlatforms(explicitConsole, title, desc) {
    if (explicitConsole && !isPlaceholder(explicitConsole)) {
      return [normalizePlatform(explicitConsole)];
    }
    const text = `${title} ${desc}`.toLowerCase();
    const found = new Set();
    const rules = [
      [/\b(ps1|psx|playstation\s*1)\b/, 'PS1'],
      [/\b(ps2|playstation\s*2)\b/, 'PS2'],
      [/\b(ps3|playstation\s*3)\b/, 'PS3'],
      [/\b(ps4|playstation\s*4)\b/, 'PS4'],
      [/\b(ps5|playstation\s*5)\b/, 'PS5'],
      [/\bpsp\b/, 'PSP'],
      [/\b(xbox\s*360|x360)\b/, 'Xbox 360'],
      [/\b(xbox\s*one)\b/, 'Xbox One'],
      [/\b(og\s*xbox|original\s*xbox)\b|\(\s*xbox\s*\)/, 'Original Xbox'],
      [/\bms-?dos\b/, 'MS-DOS'],
      [/\(\s*win(dows)?\s*\)|\bwindows\b|\(\s*pc\s*\)/, 'PC / Windows'],
      [/\bandroid\b/, 'Android'],
      [/\bgba\b|game\s*boy\s*advance/, 'Game Boy Advance'],
      [/\bdreamcast\b/, 'Dreamcast'],
      [/\bwii\b/, 'Nintendo Wii'],
      [/\bn64\b|nintendo\s*64/, 'Nintendo 64'],
      [/\bnds\b|nintendo\s*ds/, 'Nintendo DS'],
      [/\bsnes\b/, 'SNES'],
      [/\bios\b/, 'iOS'],
      [/\bmac(os)?\b/, 'Mac'],
    ];
    for (const [re, label] of rules) {
      if (re.test(text)) found.add(label);
    }
    return Array.from(found);
  }

  function extractYear(title, desc) {
    const tMatch = String(title || '').match(/\b(19[89]\d|20[0-2]\d)\b/);
    if (tMatch) return parseInt(tMatch[1], 10);
    const dMatch = String(desc || '').match(/\b(19[89]\d|20[0-2]\d)\b/);
    return dMatch ? parseInt(dMatch[1], 10) : null;
  }

  function isSectionDividerRow(cells, headerCols) {
    const c0 = cells[0] ? singleLine(cells[0].text) : '';
    const c1 = cells[1] ? singleLine(cells[1].text) : '';
    const c2 = cells[2] ? singleLine(cells[2].text) : '';
    if (!c0) return false;
    // Pattern: ALL-CAPS short label in col 0 (e.g. "LOST MEDIA", "WANTED MEDIA", "FOUND MEDIA"), optional description in col 1, empty owner/links
    const nonEmptyCount = headerCols.filter((ci) => cells[ci] && singleLine(cells[ci].text)).length;
    if (c0 === c0.toUpperCase() && /[A-Z]{3,}/.test(c0) && c0.length <= 40 && nonEmptyCount <= 2 && !c2) {
      if (/MEDIA|ARCHIVE|WANTED|LOST|FOUND|PENDING|SECTION/i.test(c0)) {
        return true;
      }
    }
    return false;
  }

  function isNoticeBannerRow(cells) {
    const c0 = cells[0] ? singleLine(cells[0].text) : '';
    const c1 = cells[1] ? singleLine(cells[1].text) : '';
    if (!c0) return false;
    if (/^download can be found/i.test(c0) || /^links?$/i.test(c1)) return true;
    return false;
  }

  function sectionKeyFromName(sectionName, tabName) {
    const sec = String(sectionName || '').toLowerCase();
    if (/\blost\b/.test(sec) && !/\bwanted\b/.test(sec)) return 'lost';
    if (/\bwanted\b/.test(sec)) return 'wanted';
    if (/\bdevkit\b/.test(sec)) return 'devkit';
    if (/leak|rare|archive|content/.test(sec)) return 'archived';

    const tab = String(tabName || '').toLowerCase();
    if (/devkit/.test(tab)) return 'devkit';
    if (/lost/.test(tab) && !/wanted/.test(tab)) return 'lost';
    if (/wanted/.test(tab)) return 'wanted';
    if (/leak|rare|archive|content/.test(tab)) return 'archived';
    return 'other';
  }

  function isCommunityTab(tabName, rows) {
    if (/discord|invite|about|info|readme|links?/i.test(tabName) && rows.length <= 10) return true;
    return false;
  }

  function mapColumns(headers) {
    const roles = {
      titleCol: 0,
      typeCol: -1,
      descCol: -1,
      consoleCol: -1,
      studioCol: -1,
      ownerCol: -1,
      contentCol: -1,
      linkCol: -1,
      statusCol: -1,
    };
    headers.forEach((h, i) => {
      const k = singleLine(h).toLowerCase();
      if (/^(archive\s*name|name|title)$/.test(k)) roles.titleCol = i;
      else if (roles.typeCol === -1 && /\btype\b/.test(k)) roles.typeCol = i;
      else if (roles.consoleCol === -1 && /\b(console|platform|plaform|system)\b/.test(k)) roles.consoleCol = i;
      else if (roles.studioCol === -1 && /\b(studio|developer)\b/.test(k)) roles.studioCol = i;
      else if (roles.ownerCol === -1 && /\bowner|holder\b/.test(k)) roles.ownerCol = i;
      else if (roles.contentCol === -1 && /\bcontent\b/.test(k)) roles.contentCol = i;
      else if (roles.descCol === -1 && /\b(details?|description|notes?)\b/.test(k)) roles.descCol = i;
      else if (roles.linkCol === -1 && /\b(links?|proof|url|archive)\b/.test(k)) roles.linkCol = i;
      else if (roles.statusCol === -1 && /\bstatus\b/.test(k)) roles.statusCol = i;
    });
    return roles;
  }

  // ---------- Main XLSX Parser ----------

  async function parseXlsxWorkbook(arrayBuffer, meta = {}) {
    const zip = await unzipEntries(arrayBuffer);

    // 1. Shared strings WITH rich-text runs + colors!
    const sharedStrings = [];
    const ssXml = await zip.readText('xl/sharedStrings.xml');
    if (ssXml) {
      const ssDoc = parseXml(ssXml);
      for (const si of allByLocal(ssDoc, 'si')) {
        const runs = [];
        const rEls = childrenByLocal(si, 'r');
        let fullText = '';
        if (rEls.length > 0) {
          for (const rEl of rEls) {
            const rPr = childByLocal(rEl, 'rPr');
            let color = null;
            if (rPr) {
              const colEl = childByLocal(rPr, 'color');
              if (colEl) color = colEl.getAttribute('rgb') || null;
            }
            const tEls = childrenByLocal(rEl, 't');
            let rText = '';
            for (const tn of tEls) rText += tn.textContent || '';
            fullText += rText;
            runs.push({ text: rText, color });
          }
        } else {
          for (const tn of allByLocal(si, 't')) fullText += tn.textContent || '';
        }
        sharedStrings.push({ text: fullText, runs });
      }
    }

    // 2. Workbook & sheet relationships
    const wbXml = await zip.readText('xl/workbook.xml');
    const wbRelsXml = await zip.readText('xl/_rels/workbook.xml.rels');
    if (!wbXml || !wbRelsXml) throw new Error('Missing workbook metadata.');

    const wbRelsDoc = parseXml(wbRelsXml);
    const relMap = new Map();
    for (const rel of allByLocal(wbRelsDoc, 'Relationship')) {
      let target = (rel.getAttribute('Target') || '').replace(/^\/+/, '');
      if (!target.startsWith('xl/')) target = 'xl/' + target;
      relMap.set(rel.getAttribute('Id'), target);
    }

    const wbDoc = parseXml(wbXml);
    const sheetEls = allByLocal(wbDoc, 'sheet');

    const tabs = [];
    const items = [];
    const notices = [];
    const community = { tabName: null, lines: [], links: [] };
    let nextId = 1;

    for (let sIdx = 0; sIdx < sheetEls.length; sIdx++) {
      const shEl = sheetEls[sIdx];
      const tabName = (shEl.getAttribute('name') || `Sheet ${sIdx + 1}`).trim();
      const state = shEl.getAttribute('state') || 'visible';
      if (state === 'hidden' || state === 'veryHidden') continue;

      let rid = shEl.getAttribute('r:id');
      if (!rid) {
        for (let a = 0; a < shEl.attributes.length; a++) {
          if (shEl.attributes[a].localName === 'id') { rid = shEl.attributes[a].value; break; }
        }
      }
      const target = relMap.get(rid);
      if (!target) continue;
      const sheetXml = await zip.readText(target);
      if (!sheetXml) continue;

      // Worksheet rels for native hyperlinks
      const relPath = target.replace('xl/worksheets/', 'xl/worksheets/_rels/') + '.rels';
      const shRelMap = new Map();
      const shRelXml = await zip.readText(relPath);
      if (shRelXml) {
        for (const rel of allByLocal(parseXml(shRelXml), 'Relationship')) {
          const url = sanitizeUrl(rel.getAttribute('Target'));
          if (url) shRelMap.set(rel.getAttribute('Id'), url);
        }
      }

      const shDoc = parseXml(sheetXml);

      const cellNativeLinks = new Map();
      for (const hl of allByLocal(shDoc, 'hyperlink')) {
        const ref = hl.getAttribute('ref');
        let hRid = null;
        for (let a = 0; a < hl.attributes.length; a++) {
          if (hl.attributes[a].localName === 'id') { hRid = hl.attributes[a].value; break; }
        }
        const url = hRid ? shRelMap.get(hRid) : sanitizeUrl(hl.getAttribute('location'));
        if (ref && url) {
          if (!cellNativeLinks.has(ref)) cellNativeLinks.set(ref, []);
          cellNativeLinks.get(ref).push(url);
        }
      }

      const rawRows = [];
      let maxCol = -1;
      for (const rowEl of allByLocal(shDoc, 'row')) {
        const rowNum = parseInt(rowEl.getAttribute('r') || '0', 10);
        const cells = [];
        let hasContent = false;
        for (const cEl of childrenByLocal(rowEl, 'c')) {
          const ref = cEl.getAttribute('r') || '';
          const pos = splitCellRef(ref);
          if (!pos) continue;
          const t = cEl.getAttribute('t') || '';
          const vEl = childByLocal(cEl, 'v');
          const fEl = childByLocal(cEl, 'f');
          const isEl = childByLocal(cEl, 'is');

          let text = '';
          let runs = [];
          if (vEl && vEl.textContent !== null) {
            const rawVal = vEl.textContent;
            if (t === 's') {
              const ssObj = sharedStrings[parseInt(rawVal, 10)];
              if (ssObj) { text = ssObj.text; runs = ssObj.runs; }
              else text = rawVal;
            } else {
              text = rawVal;
            }
          } else if (isEl) {
            for (const tn of allByLocal(isEl, 't')) text += tn.textContent || '';
          }

          const formula = fEl ? (fEl.textContent || '') : '';
          const nativeLinks = (cellNativeLinks.get(ref) || []).map((u) => ({
            url: u,
            label: getUrlDomain(u),
            domain: getUrlDomain(u),
          }));
          const links = dedupeLinks([
            ...extractFormulaLinks(formula),
            ...nativeLinks,
            ...extractInlineUrls(text),
          ]);

          text = cleanText(text);
          if (text !== '' || links.length > 0) {
            hasContent = true;
            if (pos.col > maxCol) maxCol = pos.col;
            cells[pos.col] = { text, runs, links, ref };
          }
        }
        if (hasContent) rawRows.push({ rowNum, cells });
      }

      if (!rawRows.length) continue;

      // Community / Invite tab
      if (isCommunityTab(tabName, rawRows)) {
        community.tabName = tabName;
        for (const rr of rawRows) {
          for (const c of rr.cells) {
            if (!c) continue;
            if (c.text && !/^https?:\/\//i.test(c.text)) community.lines.push(c.text);
            for (const l of c.links) community.links.push(l);
          }
        }
        community.links = dedupeLinks(community.links);
        tabs.push({ name: tabName, kind: 'community', headers: [], rowCount: rawRows.length, headerRowNum: null });
        continue;
      }

      const headerRow = rawRows[0];
      const colSet = new Set();
      for (let ci = 0; ci <= maxCol; ci++) {
        if ((headerRow.cells[ci] && singleLine(headerRow.cells[ci].text))
          || rawRows.slice(1).some((r) => r.cells[ci] && (r.cells[ci].text || r.cells[ci].links.length))) {
          colSet.add(ci);
        }
      }
      const activeCols = Array.from(colSet).sort((a, b) => a - b);
      const headers = activeCols.map((ci, i) => (headerRow.cells[ci] ? singleLine(headerRow.cells[ci].text) : '') || `Column ${i + 1}`);
      const roles = mapColumns(headers);

      let currentSection = '';
      let currentSectionDesc = '';
      let tabItemCount = 0;
      const sectionCounts = {};

      for (const rr of rawRows.slice(1)) {
        const mapped = activeCols.map((ci) => rr.cells[ci] || null);

        // Notice banner (e.g. "DOWNLOAD CAN BE FOUND ON DISCORD")
        if (isNoticeBannerRow(mapped)) {
          const text = singleLine(mapped[0].text);
          const links = mapped.flatMap((c) => (c ? c.links : []));
          notices.push({ tab: tabName, text, links: dedupeLinks(links) });
          continue;
        }

        // Section divider banner (e.g. "LOST MEDIA", "WANTED MEDIA")
        if (isSectionDividerRow(mapped, activeCols.map((_, i) => i))) {
          currentSection = singleLine(mapped[0].text)
            .toLowerCase()
            .replace(/\b\w/g, (ch) => ch.toUpperCase());
          currentSectionDesc = mapped[1] ? singleLine(mapped[1].text) : '';
          continue;
        }

        const getCell = (idx) => (idx >= 0 ? mapped[idx] : null);
        const getText = (idx) => (idx >= 0 && mapped[idx] ? mapped[idx].text : '');

        const title = singleLine(getText(roles.titleCol));
        if (!title || isPlaceholder(title)) continue;

        const rawType = getText(roles.typeCol);
        const types = extractTypes(rawType);
        const desc = roles.contentCol !== -1 ? getText(roles.contentCol) : getText(roles.descCol);
        const contentCell = getCell(roles.contentCol);
        const devkitItems = roles.contentCol !== -1 && contentCell ? parseDevkitRuns(contentCell.runs) : [];
        const devkitCounts = {};
        for (const di of devkitItems) {
          devkitCounts[di.status] = (devkitCounts[di.status] || 0) + 1;
        }

        const explicitConsole = getText(roles.consoleCol);
        const platforms = inferPlatforms(explicitConsole, title, desc);
        const studio = singleLine(getText(roles.studioCol));
        const ownerRaw = singleLine(getText(roles.ownerCol));
        const owner = ownerRaw && !isPlaceholder(ownerRaw) ? ownerRaw : '';
        const fileExt = extractFileExt(title);
        const year = extractYear(title, desc);

        const rawStatus = getText(roles.statusCol);
        const sectionLabel = currentSection
          || (/devkit/i.test(tabName) ? 'Devkit' : 'Archived');
        const statusCategory = rawStatus && !isPlaceholder(rawStatus)
          ? sectionKeyFromName(rawStatus, tabName)
          : sectionKeyFromName(sectionLabel, tabName);
        const statusMetaObj = STATUS_META[statusCategory] || STATUS_META.other;
        sectionCounts[statusCategory] = (sectionCounts[statusCategory] || 0) + 1;

        const allLinks = dedupeLinks(mapped.flatMap((c) => (c ? c.links : [])));
        const rawFields = headers.map((h, i) => ({
          header: h,
          value: mapped[i] ? mapped[i].text : '',
          links: mapped[i] ? mapped[i].links : [],
        }));

        const searchBlob = [
          title,
          tabName,
          sectionLabel,
          currentSectionDesc,
          types.join(' '),
          platforms.join(' '),
          studio,
          owner,
          fileExt,
          year || '',
          desc,
          ...allLinks.map((l) => l.url + ' ' + l.label),
          ...rawFields.map((f) => f.value),
        ].join(' ').toLowerCase();

        items.push({
          id: nextId++,
          sheetOrder: items.length,
          tab: tabName,
          rowNum: rr.rowNum,
          title,
          section: sectionLabel,
          statusCategory,
          statusLabel: statusMetaObj.label,
          types,
          platforms,
          platformLabel: platforms.join(', '),
          studio: studio && !isPlaceholder(studio) ? studio : '',
          owner,
          fileExt,
          year,
          description: desc && !isPlaceholder(desc) ? desc : '',
          devkitItems,
          devkitCounts,
          links: allLinks,
          linkCount: allLinks.length,
          rawFields,
          searchBlob,
        });
        tabItemCount++;
      }

      tabs.push({
        name: tabName,
        kind: 'data',
        headers,
        rowCount: tabItemCount,
        headerRowNum: headerRow.rowNum,
        sectionCounts,
      });
    }

    // Build facets dynamically
    const statusMap = new Map();
    const typeMap = new Map();
    const platformMap = new Map();
    const ownerMap = new Map();
    const studioMap = new Map();
    const extMap = new Map();
    const devkitStatusTotals = {};

    for (const it of items) {
      statusMap.set(it.statusCategory, (statusMap.get(it.statusCategory) || 0) + 1);
      for (const t of it.types) typeMap.set(t, (typeMap.get(t) || 0) + 1);
      for (const p of it.platforms) platformMap.set(p, (platformMap.get(p) || 0) + 1);
      if (it.owner) ownerMap.set(it.owner, (ownerMap.get(it.owner) || 0) + 1);
      if (it.studio) studioMap.set(it.studio, (studioMap.get(it.studio) || 0) + 1);
      if (it.fileExt) extMap.set(it.fileExt, (extMap.get(it.fileExt) || 0) + 1);
      for (const [k, v] of Object.entries(it.devkitCounts)) {
        devkitStatusTotals[k] = (devkitStatusTotals[k] || 0) + v;
      }
    }

    const toSortedList = (m) => Array.from(m.entries())
      .map(([value, count]) => ({ value, count }))
      .sort((a, b) => b.count - a.count || a.value.localeCompare(b.value));

    const statuses = Array.from(statusMap.entries())
      .map(([key, count]) => ({ ...(STATUS_META[key] || STATUS_META.other), count }))
      .sort((a, b) => a.order - b.order || b.count - a.count);

    const years = Array.from(new Set(items.map((i) => i.year).filter(Boolean))).sort((a, b) => b - a);
    const totalLinks = items.reduce((sum, i) => sum + i.linkCount, 0);

    return {
      sheetId: meta.sheetId || '',
      sourceMode: meta.sourceMode || 'live',
      fetchedAt: meta.fetchedAt || new Date().toISOString(),
      title: meta.title || 'Archive Tracker',
      tabs,
      dataTabs: tabs.filter((t) => t.kind === 'data'),
      notices,
      community,
      items,
      stats: {
        totalItems: items.length,
        dataTabCount: tabs.filter((t) => t.kind === 'data').length,
        totalTabs: tabs.length,
        totalLinks,
        withLinks: items.filter((i) => i.linkCount > 0).length,
        uniqueTypes: typeMap.size,
        uniquePlatforms: platformMap.size,
        devkitStatusTotals,
      },
      facets: {
        statuses,
        types: toSortedList(typeMap),
        platforms: toSortedList(platformMap),
        owners: toSortedList(ownerMap),
        studios: toSortedList(studioMap),
        fileExts: toSortedList(extMap),
        years,
      },
    };
  }

  async function fetchLiveSheet(sheetId) {
    const id = extractSheetId(sheetId);
    if (!id) throw new Error('Please enter a valid Google Sheets URL or Spreadsheet ID.');
    const resp = await fetch(getExportUrl(id), {
      method: 'GET',
      cache: 'no-store',
      mode: 'cors',
      referrerPolicy: 'no-referrer',
    });
    if (!resp.ok) {
      throw new Error(`Google Sheets returned HTTP ${resp.status}. Make sure the sheet is shared publicly ("Anyone with the link can view").`);
    }
    const ct = resp.headers.get('content-type') || '';
    const buf = await resp.arrayBuffer();
    if (ct.includes('text/html') || buf.byteLength < 1000) {
      throw new Error('Google Sheets returned HTML instead of an Excel workbook. Check the sheet link permissions.');
    }
    let title = null;
    const cd = resp.headers.get('content-disposition') || '';
    const star = cd.match(/filename\*=UTF-8''([^;]+)/i);
    if (star) {
      try { title = decodeURIComponent(star[1]).replace(/\.xlsx$/i, ''); } catch (_) {}
    }
    return { buffer: buf, sheetId: id, title };
  }

  global.TrackerArchive = {
    STATUS_META,
    DEVKIT_ITEM_META,
    extractSheetId,
    getExportUrl,
    getSheetViewUrl,
    getUrlDomain,
    sanitizeUrl,
    fetchLiveSheet,
    parseXlsxWorkbook,
  };
})(typeof window !== 'undefined' ? window : globalThis);
