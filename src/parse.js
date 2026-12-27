// Reads item descriptions such as "ALL FLANGED TEE 500 X 80 PN-16" and resolves them to one item,
// whether they are written the quotation way or the SAP way.

const ALIASES = [ // [pattern at start of description, SAP-style name]
  [/^DBL FLG WELD PIPE\b/, 'D F PIPE WELDED JT'],
  [/^FLG SPG WELD PIPE\b/, 'S F PIPE WELDED JT'],
  [/^DBL SPG BARREL PIPE\b/, 'DOUBLE SPIGOT PIPE'],
  [/^DBL FLG SCREWED PIPE\b/, 'D F PIPE SCREWED JT'],
  [/^FLG SPG SCREWED PIPE\b/, 'S F PIPE SCREWED JT'],
  [/^DBL FLG LONG RADIUS BEND\b/, 'D F LONG RADIUS BEND'],
  [/^DBL FLG 90 DUCK FOOT BEND (\d+)(?! X)/, 'D F DUCK FOOT BEND $1 X 90'],
  [/^(DBL|DOUBLE) MECH JT COLLAR (W\/ACC|WITH ACC)\.?( DN)?/, 'DOUBLE MECH JT COLLAR'],
  [/^ALL FLG 45 (ANGLE BR|BRANCH) TEE\b/, 'ALL FLG 45 BRANCH TEE'],
  [/^(DISMANTLING JT WITH ACC\.|LOOSE FLANGE \(SET\)|MJ RUBBER GASKET|RUBBER GASKET) DN[- ]?/, '$1 '],
];
// Pricing categories that are spelt differently from the SAP name.
const CATEGORY_OF = {
  'D F LONG RADIUS BEND': 'DBL FLG LONG RADIUS BEND', 'D F DUCK FOOT BEND': 'DBL FLG 90° DUCK FOOT BEND',
  'DOUBLE MECH JT COLLAR': 'DBL MECH JT COLLAR W/ACC', 'ALL FLG 45 BRANCH TEE': 'ALL FLG 45° ANGLE BR TEE',
  'DISMANTLING JT WITH ACC.': 'DISMANTLING JT WITH ACC. DN', 'LOOSE FLANGE (SET)': 'LOOSE FLANGE (SET) DN', 'MJ RUBBER GASKET': 'MJ RUBBER GASKET DN',
  'D S FLG BRANCH TEE': 'DBL SKT FLG BR TEE',
};
const PIPES = { 'D F PIPE WELDED JT': [2, 'WELDING'], 'S F PIPE WELDED JT': [1, 'WELDING'], 'D F PIPE SCREWED JT': [2, 'THREADING'], 'S F PIPE SCREWED JT': [1, 'THREADING'], 'DOUBLE SPIGOT PIPE': [0, 'BARREL'] };

export const clean = (s) => String(s ?? '').toUpperCase().replace(/[×✕]/g, 'X').replace(/[°º]/g, '').replace(/\s+/g, ' ').trim();

export function parseItem(description) {
  let s = clean(description);
  for (const [re, to] of ALIASES) if (re.test(s)) { s = s.replace(re, to); break; }
  s = s.replace(/\bMM\b/g, '').replace(/\s+/g, ' ').trim();
  let pn = null;
  const pm = s.match(/\bPN[- ]?(\d+(?:\/\d+)?)(?![-\d])/);
  if (pm) { pn = pm[1]; s = (s.slice(0, pm.index) + s.slice(pm.index + pm[0].length)).replace(/\s+/g, ' ').trim(); }
  // the size is the last "123" or "123 X 456" group that follows the item name ("ALL FLG 45 BRANCH TEE 500 X 500")
  const m = s.match(/^(.*?[A-Z).])\s+(?:DN ?)?(\d+)(?:\s*X\s*(\d+(?:\.\d+)?))?(?![\d.]| [A-Z]+ TEE)(.*)$/);
  const name = (m ? m[1] : s).trim();
  const dn = m ? Number(m[2]) : null, second = m && m[3] ? Number(m[3]) : null, rest = m ? m[4].trim() : '';
  const isPipe = /\bPIPE\b|\b[A-Z]*PP? (WLD|SCR) JT|\bWELDED JT/.test(name);
  const known = PIPES[name];
  const process = known ? known[1] : /WELD|WLD/.test(name) ? 'WELDING' : /SCR/.test(name) ? 'THREADING' : 'CASTED';
  return {
    name, dn, second, pn, rest, kind: isPipe ? 'pipe' : 'fitting', category: CATEGORY_OF[name] ?? name,
    flanges: isPipe && known && !rest ? known[0] : null, process: isPipe ? process : null, length: isPipe ? second : null,
    branch: !isPipe && /TEE|REDUCER|CROSS|REDUCING/.test(name) ? second : null,
    key: dn ? [name, dn, second ?? '', pn ?? '', rest].join('|') : null
  };
}
/** Keys to try, most exact first: PN-10/16 items serve both PN-10 and PN-16. */
export function lookupKeys(p) {
  if (!p.key) return [];
  const k = (pn) => [p.name, p.dn, p.second ?? '', pn, p.rest].join('|');
  return p.pn === '10' || p.pn === '16' ? [k(p.pn), k('10/16')] : [p.key];
}
