/*  Dienstplan Anästhesie – als Google-Web-App (nur lesen)
    ------------------------------------------------------
    1. Unten bei TABELLE den Link eurer Google-Tabelle zwischen die Anführungszeichen einfügen.
    2. Speichern, dann  Bereitstellen → Neue Bereitstellung → Web-App.
    Die App liest die Tabelle nur. Sie schreibt nie hinein.                                   */

const TABELLE = 'HIER DEN LINK ZUR GOOGLE-TABELLE EINFÜGEN';

const APP_URL = 'https://dundgag.github.io/Dienstplan-AN/index.html';

function doGet() {
  let html = UrlFetchApp.fetch(APP_URL + '?v=' + Date.now(), { muteHttpExceptions: true }).getContentText('UTF-8');
  html = html
    .replace('<script src="config.js"></script>', '<script>window.DP_CONFIG={gas:true};</script>')
    .replace('<script src="https://accounts.google.com/gsi/client" async defer></script>', '')
    .replace('<link rel="manifest" href="manifest.webmanifest">', '');
  return HtmlService.createHtmlOutput(html)
    .setTitle('Dienstplan Anästhesie')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function tabelle_() {
  const t = String(TABELLE).trim();
  const m = t.match(/\/d\/([a-zA-Z0-9_-]{20,})/) || t.match(/^([a-zA-Z0-9_-]{20,})$/);
  if (!m) throw new Error('In Code.gs ist bei TABELLE noch kein Link zur Google-Tabelle eingetragen.');
  return SpreadsheetApp.openById(m[1]);
}

function spalte_(s) { let n = 0; for (const c of s) n = n * 26 + c.charCodeAt(0) - 64; return n; }

/* Die App fragt hierüber nur zwei Dinge ab: welche Blätter es gibt und deren Inhalt. */
function dpApi(method, path) {
  if (method !== 'GET') throw new Error('Nur Ansicht – eingetragen wird in der Google-Tabelle.');
  const ss = tabelle_();
  if (path.indexOf('?fields=sheets') === 0) {
    return JSON.stringify({ sheets: ss.getSheets().map(s => ({ properties: { sheetId: s.getSheetId(), title: s.getName(), hidden: s.isSheetHidden() } })) });
  }
  if (path.indexOf('/values:batchGet') === 0) {
    const ranges = path.split('?')[1].split('&').filter(x => x.indexOf('ranges=') === 0).map(x => decodeURIComponent(x.slice(7)));
    return JSON.stringify({ valueRanges: ranges.map(r => {
      const m = r.match(/^'((?:[^']|'')*)'!([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
      const sh = m && ss.getSheetByName(m[1].replace(/''/g, "'"));
      if (!sh) return { range: r, values: [] };
      const r0 = +m[3], c0 = spalte_(m[2]);
      const r1 = Math.min(m[5] ? +m[5] : r0, sh.getLastRow()), c1 = Math.min(m[4] ? spalte_(m[4]) : c0, sh.getLastColumn());
      if (r1 < r0 || c1 < c0) return { range: r, values: [] };
      return { range: r, values: sh.getRange(r0, c0, r1 - r0 + 1, c1 - c0 + 1).getDisplayValues() };
    }) });
  }
  throw new Error('Unbekannte Anfrage');
}
