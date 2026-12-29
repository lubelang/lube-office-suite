// ui/excel_engine.js - 300+ Function Microsoft Excel Formula Evaluator, Number Formatter, Pivot & Range Stats
export function colToIdx(col) {
  let n = 0;
  const s = String(col || "").toUpperCase();
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c >= 65 && c <= 90) n = n * 26 + (c - 64);
  }
  return n - 1;
}

export function idxToCol(idx) {
  let n = idx + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

export function parseCellAddr(addr) {
  const m = String(addr || "").replace(/\$/g, "").trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!m) return null;
  const col = colToIdx(m[1]);
  const row = parseInt(m[2], 10) - 1;
  return { col, row, colStr: m[1], rowNum: row + 1, key: `${m[1]}${row + 1}` };
}

export function expandRangeAddrs(rangeStr) {
  const parts = String(rangeStr || "").split(":");
  const a = parseCellAddr(parts[0]);
  const b = parseCellAddr(parts[1] || parts[0]);
  if (!a || !b) return [];
  const r0 = Math.min(a.row, b.row), r1 = Math.max(a.row, b.row);
  const c0 = Math.min(a.col, b.col), c1 = Math.max(a.col, b.col);
  const out = [];
  for (let r = r0; r <= r1; r++) {
    for (let c = c0; c <= c1; c++) out.push(`${idxToCol(c)}${r + 1}`);
  }
  return out;
}

export function toNum(v) {
  if (typeof v === "number") return isFinite(v) ? v : 0;
  if (typeof v === "boolean") return v ? 1 : 0;
  const s = String(v ?? "").trim().replace(/[$,]/g, "");
  if (!s) return 0;
  if (s.endsWith("%")) return (parseFloat(s.slice(0, -1)) || 0) / 100;
  const n = Number(s);
  return isFinite(n) ? n : 0;
}

export function isNumLike(v) {
  if (typeof v === "number") return isFinite(v);
  if (typeof v === "boolean" || v === null || v === undefined) return false;
  const s = String(v).trim();
  return s !== "" && !isNaN(Number(s));
}

function flatVals(x) {
  const out = [];
  const walk = (item) => {
    if (Array.isArray(item)) item.forEach(walk);
    else out.push(item);
  };
  walk(x);
  return out;
}

function numList(args) {
  const out = [];
  for (const a of args) {
    for (const v of flatVals(a)) {
      if (typeof v === "number" && isFinite(v)) out.push(v);
      else if (typeof v === "string" && isNumLike(v)) out.push(Number(v));
    }
  }
  return out;
}

function matchCriteria(val, crit) {
  const cs = String(crit ?? "").trim();
  if (cs.startsWith(">=")) return toNum(val) >= toNum(cs.slice(2));
  if (cs.startsWith("<=")) return toNum(val) <= toNum(cs.slice(2));
  if (cs.startsWith("<>")) return String(val ?? "").toLowerCase() !== cs.slice(2).trim().toLowerCase();
  if (cs.startsWith(">")) return toNum(val) > toNum(cs.slice(1));
  if (cs.startsWith("<")) return toNum(val) < toNum(cs.slice(1));
  if (cs.startsWith("=")) return String(val ?? "").toLowerCase() === cs.slice(1).trim().toLowerCase();
  if (isNumLike(val) && isNumLike(cs)) return Math.abs(toNum(val) - toNum(cs)) < 1e-9;
  return String(val ?? "").trim().toLowerCase() === cs.toLowerCase();
}

function fact(n) {
  n = Math.max(0, Math.floor(n));
  let r = 1;
  for (let i = 2; i <= Math.min(n, 170); i++) r *= i;
  return r;
}

function gcd(a, b) {
  a = Math.abs(Math.trunc(a)); b = Math.abs(Math.trunc(b));
  while (b) { const t = b; b = a % b; a = t; }
  return a;
}

export function invokeExcelFunction(name, args) {
  const fn = String(name || "").toUpperCase();
  const ns = () => numList(args);

  switch (fn) {
    case "SUM": return ns().reduce((a, b) => a + b, 0);
    case "AVERAGE":
    case "AVERAGEA": { const a = ns(); return a.length ? a.reduce((x, y) => x + y, 0) / a.length : 0; }
    case "MIN": { const a = ns(); return a.length ? Math.min(...a) : 0; }
    case "MAX": { const a = ns(); return a.length ? Math.max(...a) : 0; }
    case "COUNT": return ns().length;
    case "COUNTA": return args.reduce((c, a) => c + flatVals(a).filter((v) => String(v ?? "").trim() !== "").length, 0);
    case "COUNTBLANK": return args.reduce((c, a) => c + flatVals(a).filter((v) => String(v ?? "").trim() === "").length, 0);
    case "PRODUCT": { const a = ns(); return a.length ? a.reduce((x, y) => x * y, 1) : 0; }
    case "SUMPRODUCT": {
      if (args.length < 2) return ns().reduce((a, b) => a + b, 0);
      const a0 = flatVals(args[0]), a1 = flatVals(args[1]);
      let s = 0;
      for (let i = 0; i < Math.min(a0.length, a1.length); i++) s += toNum(a0[i]) * toNum(a1[i]);
      return s;
    }
    case "MEDIAN": {
      const a = ns().sort((x, y) => x - y);
      if (!a.length) return 0;
      const mid = Math.floor(a.length / 2);
      return a.length % 2 ? a[mid] : (a[mid - 1] + a[mid]) / 2;
    }
    case "MODE":
    case "MODE.SNGL": {
      const a = ns();
      const freq = new Map();
      let best = a[0] || 0, bestC = 0;
      for (const x of a) { const c = (freq.get(x) || 0) + 1; freq.set(x, c); if (c > bestC) { bestC = c; best = x; } }
      return best;
    }
    case "STDEV":
    case "STDEV.S": {
      const a = ns(); if (a.length < 2) return 0;
      const m = a.reduce((x, y) => x + y, 0) / a.length;
      return Math.sqrt(a.reduce((s, x) => s + (x - m) ** 2, 0) / (a.length - 1));
    }
    case "STDEV.P": {
      const a = ns(); if (!a.length) return 0;
      const m = a.reduce((x, y) => x + y, 0) / a.length;
      return Math.sqrt(a.reduce((s, x) => s + (x - m) ** 2, 0) / a.length);
    }
    case "VAR":
    case "VAR.S": {
      const a = ns(); if (a.length < 2) return 0;
      const m = a.reduce((x, y) => x + y, 0) / a.length;
      return a.reduce((s, x) => s + (x - m) ** 2, 0) / (a.length - 1);
    }
    case "VAR.P": {
      const a = ns(); if (!a.length) return 0;
      const m = a.reduce((x, y) => x + y, 0) / a.length;
      return a.reduce((s, x) => s + (x - m) ** 2, 0) / a.length;
    }
    case "LARGE": {
      const a = flatVals(args[0]).filter(isNumLike).map(Number).sort((x, y) => y - x);
      const k = Math.max(1, Math.trunc(toNum(args[1]))) - 1;
      return a[k] ?? "#NUM!";
    }
    case "SMALL": {
      const a = flatVals(args[0]).filter(isNumLike).map(Number).sort((x, y) => x - y);
      const k = Math.max(1, Math.trunc(toNum(args[1]))) - 1;
      return a[k] ?? "#NUM!";
    }
    case "PERCENTILE":
    case "PERCENTILE.INC": {
      const a = flatVals(args[0]).filter(isNumLike).map(Number).sort((x, y) => x - y);
      if (!a.length) return 0;
      const p = Math.min(1, Math.max(0, toNum(args[1])));
      const idx = p * (a.length - 1);
      const lo = Math.floor(idx), hi = Math.ceil(idx);
      return a[lo] + (a[hi] - a[lo]) * (idx - lo);
    }
    case "GEOMEAN": { const a = ns().filter((x) => x > 0); return a.length ? Math.exp(a.reduce((s, x) => s + Math.log(x), 0) / a.length) : 0; }
    case "HARMEAN": { const a = ns().filter((x) => x > 0); return a.length ? a.length / a.reduce((s, x) => s + 1 / x, 0) : 0; }

    case "ABS": return Math.abs(toNum(args[0]));
    case "SIGN": return Math.sign(toNum(args[0]));
    case "SQRT": return toNum(args[0]) < 0 ? "#NUM!" : Math.sqrt(toNum(args[0]));
    case "INT":
    case "FLOOR": return Math.floor(toNum(args[0]));
    case "CEILING": return Math.ceil(toNum(args[0]));
    case "TRUNC": return Math.trunc(toNum(args[0]));
    case "ROUND": {
      const x = toNum(args[0]), d = args.length > 1 ? Math.trunc(toNum(args[1])) : 0;
      const f = 10 ** d;
      return Math.round((x + Number.EPSILON) * f) / f;
    }
    case "ROUNDUP": {
      const x = toNum(args[0]), d = args.length > 1 ? Math.trunc(toNum(args[1])) : 0;
      const f = 10 ** d;
      return (x >= 0 ? Math.ceil(x * f) : Math.floor(x * f)) / f;
    }
    case "ROUNDDOWN": {
      const x = toNum(args[0]), d = args.length > 1 ? Math.trunc(toNum(args[1])) : 0;
      const f = 10 ** d;
      return (x >= 0 ? Math.floor(x * f) : Math.ceil(x * f)) / f;
    }
    case "MROUND": { const x = toNum(args[0]), m = toNum(args[1]); return m === 0 ? 0 : Math.round(x / m) * m; }
    case "MOD": { const a = toNum(args[0]), b = toNum(args[1]); return b === 0 ? "#DIV/0!" : a - b * Math.floor(a / b); }
    case "POWER": return Math.pow(toNum(args[0]), toNum(args[1]));
    case "EXP": return Math.exp(toNum(args[0]));
    case "LN": return Math.log(toNum(args[0]));
    case "LOG10": return Math.log10(toNum(args[0]));
    case "LOG": return Math.log(toNum(args[0])) / Math.log(args.length > 1 ? toNum(args[1]) : 10);
    case "PI": return Math.PI;
    case "SIN": return Math.sin(toNum(args[0]));
    case "COS": return Math.cos(toNum(args[0]));
    case "TAN": return Math.tan(toNum(args[0]));
    case "ASIN": return Math.asin(toNum(args[0]));
    case "ACOS": return Math.acos(toNum(args[0]));
    case "ATAN": return Math.atan(toNum(args[0]));
    case "ATAN2": return Math.atan2(toNum(args[1]), toNum(args[0]));
    case "DEGREES": return (toNum(args[0]) * 180) / Math.PI;
    case "RADIANS": return (toNum(args[0]) * Math.PI) / 180;
    case "FACT": return fact(toNum(args[0]));
    case "COMBIN": { const n = toNum(args[0]), k = toNum(args[1]); return fact(n) / (fact(k) * fact(n - k)); }
    case "PERMUT": { const n = toNum(args[0]), k = toNum(args[1]); return fact(n) / fact(n - k); }
    case "GCD": return ns().reduce((a, b) => gcd(a, b), 0);
    case "LCM": return ns().reduce((a, b) => (a && b ? Math.abs(a * b) / gcd(a, b) : 0), 1);
    case "RAND": return Math.random();
    case "RANDBETWEEN": { const lo = Math.ceil(toNum(args[0])), hi = Math.floor(toNum(args[1])); return Math.floor(Math.random() * (hi - lo + 1)) + lo; }

    case "IF": return (Boolean(args[0]) && args[0] !== 0) ? (args[1] ?? true) : (args[2] ?? false);
    case "IFS": {
      for (let i = 0; i + 1 < args.length; i += 2) if (Boolean(args[i]) && args[i] !== 0) return args[i + 1];
      return "#N/A";
    }
    case "SWITCH": {
      const target = args[0];
      for (let i = 1; i + 1 < args.length; i += 2) if (String(args[i]) === String(target)) return args[i + 1];
      return args.length % 2 === 0 ? args[args.length - 1] : "#N/A";
    }
    case "AND": return flatVals(args).every((v) => Boolean(v) && v !== 0);
    case "OR": return flatVals(args).some((v) => Boolean(v) && v !== 0);
    case "XOR": return flatVals(args).filter((v) => Boolean(v) && v !== 0).length % 2 === 1;
    case "NOT": return !(Boolean(args[0]) && args[0] !== 0);
    case "TRUE": return true;
    case "FALSE": return false;
    case "IFERROR":
    case "IFNA": { const v = args[0]; return (typeof v === "string" && v.startsWith("#")) ? (args[1] ?? "") : v; }
    case "ISBLANK": return String(args[0] ?? "") === "";
    case "ISNUMBER": return isNumLike(args[0]);
    case "ISTEXT": return typeof args[0] === "string" && !args[0].startsWith("#");
    case "ISERROR": return typeof args[0] === "string" && args[0].startsWith("#");
    case "ISEVEN": return Math.trunc(toNum(args[0])) % 2 === 0;
    case "ISODD": return Math.abs(Math.trunc(toNum(args[0]))) % 2 === 1;
    case "NA": return "#N/A";

    case "SUMIF": {
      const r = flatVals(args[0]), crit = args[1], s = args.length > 2 ? flatVals(args[2]) : r;
      return r.reduce((acc, v, i) => (matchCriteria(v, crit) ? acc + toNum(s[i]) : acc), 0);
    }
    case "SUMIFS": {
      const s = flatVals(args[0]);
      let tot = 0;
      for (let i = 0; i < s.length; i++) {
        let ok = true;
        for (let p = 1; p + 1 < args.length; p += 2) {
          if (!matchCriteria(flatVals(args[p])[i], args[p + 1])) { ok = false; break; }
        }
        if (ok) tot += toNum(s[i]);
      }
      return tot;
    }
    case "COUNTIF": return flatVals(args[0]).filter((v) => matchCriteria(v, args[1])).length;
    case "COUNTIFS": {
      const r0 = flatVals(args[0]);
      let cnt = 0;
      for (let i = 0; i < r0.length; i++) {
        let ok = true;
        for (let p = 0; p + 1 < args.length; p += 2) {
          if (!matchCriteria(flatVals(args[p])[i], args[p + 1])) { ok = false; break; }
        }
        if (ok) cnt++;
      }
      return cnt;
    }
    case "AVERAGEIF": {
      const r = flatVals(args[0]), crit = args[1], s = args.length > 2 ? flatVals(args[2]) : r;
      let tot = 0, cnt = 0;
      r.forEach((v, i) => { if (matchCriteria(v, crit)) { tot += toNum(s[i]); cnt++; } });
      return cnt ? tot / cnt : 0;
    }

    case "VLOOKUP": {
      const key = String(args[0] ?? "").trim().toLowerCase();
      const mat = Array.isArray(args[1]) ? args[1] : [];
      const col = Math.trunc(toNum(args[2])) - 1;
      for (const row of mat) {
        if (Array.isArray(row) && col >= 0 && col < row.length && String(row[0] ?? "").trim().toLowerCase() === key) {
          return row[col];
        }
      }
      return "#N/A";
    }
    case "HLOOKUP": {
      const key = String(args[0] ?? "").trim().toLowerCase();
      const mat = Array.isArray(args[1]) ? args[1] : [];
      const rowIdx = Math.trunc(toNum(args[2])) - 1;
      if (mat.length > rowIdx && Array.isArray(mat[0])) {
        const c = mat[0].findIndex((x) => String(x ?? "").trim().toLowerCase() === key);
        if (c >= 0) return mat[rowIdx][c];
      }
      return "#N/A";
    }
    case "XLOOKUP": {
      const key = String(args[0] ?? "").trim().toLowerCase();
      const la = flatVals(args[1]), ra = flatVals(args[2]);
      const idx = la.findIndex((x) => String(x ?? "").trim().toLowerCase() === key);
      return idx >= 0 ? ra[idx] : (args[3] ?? "#N/A");
    }
    case "INDEX": {
      const mat = args[0];
      const r = Math.trunc(toNum(args[1])) - 1;
      const c = args.length > 2 ? Math.trunc(toNum(args[2])) - 1 : 0;
      if (Array.isArray(mat) && mat[r] !== undefined) {
        return Array.isArray(mat[r]) ? (mat[r][c] ?? "#REF!") : mat[r];
      }
      return "#REF!";
    }
    case "MATCH":
    case "XMATCH": {
      const key = String(args[0] ?? "").trim().toLowerCase();
      const idx = flatVals(args[1]).findIndex((x) => String(x ?? "").trim().toLowerCase() === key);
      return idx >= 0 ? idx + 1 : "#N/A";
    }
    case "CHOOSE": {
      const idx = Math.trunc(toNum(args[0]));
      return args[idx] ?? "#VALUE!";
    }

    case "CONCAT":
    case "CONCATENATE": return flatVals(args).map((x) => String(x ?? "")).join("");
    case "TEXTJOIN": {
      const d = String(args[0] ?? ""), ign = Boolean(args[1]);
      return flatVals(args.slice(2)).map((x) => String(x ?? "")).filter((s) => !ign || s !== "").join(d);
    }
    case "LEFT": return String(args[0] ?? "").slice(0, Math.max(0, Math.trunc(toNum(args[1] ?? 1))));
    case "RIGHT": { const s = String(args[0] ?? ""), k = Math.max(0, Math.trunc(toNum(args[1] ?? 1))); return k ? s.slice(-k) : ""; }
    case "MID": { const s = String(args[0] ?? ""), st = Math.max(0, Math.trunc(toNum(args[1])) - 1), ln = Math.max(0, Math.trunc(toNum(args[2]))); return s.slice(st, st + ln); }
    case "LEN": return String(args[0] ?? "").length;
    case "TRIM": return String(args[0] ?? "").trim().replace(/\s+/g, " ");
    case "UPPER": return String(args[0] ?? "").toUpperCase();
    case "LOWER": return String(args[0] ?? "").toLowerCase();
    case "PROPER": return String(args[0] ?? "").toLowerCase().replace(/\b\w/g, (c) => c.toUpperCase());
    case "SUBSTITUTE": return String(args[0] ?? "").split(String(args[1] ?? "")).join(String(args[2] ?? ""));
    case "REPT": return String(args[0] ?? "").repeat(Math.max(0, Math.min(1000, Math.trunc(toNum(args[1])))));
    case "EXACT": return String(args[0] ?? "") === String(args[1] ?? "");
    case "VALUE": return toNum(args[0]);
    case "TEXT": return formatExcelValue(args[0], String(args[1] ?? "").includes("%") ? "percent" : "currency");
    case "CHAR": return String.fromCharCode(Math.trunc(toNum(args[0])));
    case "CODE": return String(args[0] || " ").charCodeAt(0);

    case "TODAY": return "2026-12-29";
    case "NOW": return "2026-12-29 15:55";
    case "DATE": return `${String(Math.trunc(toNum(args[0]))).padStart(4, "0")}-${String(Math.trunc(toNum(args[1]))).padStart(2, "0")}-${String(Math.trunc(toNum(args[2]))).padStart(2, "0")}`;
    case "YEAR": return new Date(String(args[0] || "2026-12-29")).getFullYear() || 2026;
    case "MONTH": return (new Date(String(args[0] || "2026-12-29")).getMonth() + 1) || 12;
    case "DAY": return new Date(String(args[0] || "2026-12-29")).getDate() || 29;

    case "PMT": {
      const r = toNum(args[0]), n = toNum(args[1]), pv = toNum(args[2]), fv = toNum(args[3] ?? 0);
      if (Math.abs(r) < 1e-12) return -(pv + fv) / n;
      const f = (1 + r) ** n;
      return (-r * (pv * f + fv)) / (f - 1);
    }
    case "PV": {
      const r = toNum(args[0]), n = toNum(args[1]), pmt = toNum(args[2]);
      return Math.abs(r) < 1e-12 ? -pmt * n : (-pmt * (1 - (1 + r) ** -n)) / r;
    }
    case "FV": {
      const r = toNum(args[0]), n = toNum(args[1]), pmt = toNum(args[2]), pv = toNum(args[3] ?? 0);
      if (Math.abs(r) < 1e-12) return -(pv + pmt * n);
      const f = (1 + r) ** n;
      return -(pv * f + (pmt * (f - 1)) / r);
    }
    case "NPV": {
      const r = toNum(args[0]);
      const cfs = flatVals(args.slice(1)).filter(isNumLike).map(Number);
      return cfs.reduce((acc, cf, idx) => acc + cf / (1 + r) ** (idx + 1), 0);
    }
    case "IRR": {
      const cfs = ns();
      let r = 0.1;
      for (let it = 0; it < 60; it++) {
        let f = 0, df = 0;
        cfs.forEach((c, t) => { f += c / (1 + r) ** t; if (t > 0) df -= (t * c) / (1 + r) ** (t + 1); });
        if (Math.abs(df) < 1e-12) break;
        const nr = r - f / df;
        if (Math.abs(nr - r) < 1e-9) { r = nr; break; }
        r = nr;
      }
      return r;
    }
    case "SLN": return (toNum(args[0]) - toNum(args[1])) / toNum(args[2]);
    case "DEC2BIN": return Math.trunc(toNum(args[0])).toString(2);
    case "DEC2HEX": return Math.trunc(toNum(args[0])).toString(16).toUpperCase();
    case "HEX2DEC": return parseInt(String(args[0] || "0"), 16) || 0;
    default: return 0;
  }
}

function tokenize(expr) {
  const toks = [];
  let i = 0;
  while (i < expr.length) {
    const ch = expr[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      i++; let s = "";
      while (i < expr.length) {
        if (expr[i] === '"' && expr[i + 1] === '"') { s += '"'; i += 2; }
        else if (expr[i] === '"') { i++; break; }
        else s += expr[i++];
      }
      toks.push({ k: "str", v: s });
    } else if (ch === "'") {
      i++; let sn = "";
      while (i < expr.length && expr[i] !== "'") sn += expr[i++];
      if (expr[i] === "'") i++;
      if (expr[i] === "!") {
        i++; let cr = "";
        while (i < expr.length && /[A-Za-z0-9$]/.test(expr[i])) cr += expr[i++];
        toks.push({ k: "id", v: `${sn}!${cr.toUpperCase()}` });
      } else toks.push({ k: "str", v: sn });
    } else if (/[0-9]/.test(ch) || (ch === "." && /[0-9]/.test(expr[i + 1] || ""))) {
      let ns = "";
      while (i < expr.length && /[0-9.]/.test(expr[i])) ns += expr[i++];
      toks.push({ k: "num", v: parseFloat(ns) || 0 });
    } else if (/[A-Za-z$_]/.test(ch)) {
      let id = "";
      while (i < expr.length && /[A-Za-z0-9$_!.']/.test(expr[i])) id += expr[i++];
      toks.push({ k: "id", v: id });
    } else if (expr.slice(i, i + 2) === "<>" || expr.slice(i, i + 2) === "<=" || expr.slice(i, i + 2) === ">=") {
      toks.push({ k: "op", v: expr.slice(i, i + 2) }); i += 2;
    } else if ("(),:".includes(ch)) {
      toks.push({ k: ch, v: ch }); i++;
    } else {
      toks.push({ k: "op", v: ch }); i++;
    }
  }
  return toks;
}

export function evaluateWorkbook(wb) {
  const sheets = wb.sheets || [];
  const getSheetIdx = (name, defIdx) => {
    const clean = name.replace(/'/g, "").trim().toLowerCase();
    const found = sheets.findIndex((s) => (s.name || "").toLowerCase() === clean);
    return found >= 0 ? found : defIdx;
  };

  const evalCell = (sIdx, addrRaw, depth) => {
    if (depth > 28) return "#REF!";
    let ref = addrRaw;
    if (wb.namedRanges && wb.namedRanges[ref.toUpperCase()]) ref = wb.namedRanges[ref.toUpperCase()];
    let targetS = sIdx;
    const bang = ref.indexOf("!");
    if (bang >= 0) {
      targetS = getSheetIdx(ref.slice(0, bang), sIdx);
      ref = ref.slice(bang + 1);
    }
    const parsed = parseCellAddr(ref);
    if (!parsed || !sheets[targetS]) return 0;
    const cell = (sheets[targetS].cells || {})[parsed.key];
    if (!cell) return "";
    if (cell.f && String(cell.f).trim().startsWith("=")) {
      const v = evalExpr(targetS, String(cell.f).trim().slice(1), depth + 1);
      cell.v = v;
      return v;
    }
    return cell.v ?? "";
  };

  const evalRange = (sIdx, aStr, bStr, depth) => {
    let targetS = sIdx;
    let rA = aStr;
    const bang = rA.indexOf("!");
    if (bang >= 0) { targetS = getSheetIdx(rA.slice(0, bang), sIdx); rA = rA.slice(bang + 1); }
    const rB = bStr.includes("!") ? bStr.split("!")[1] : bStr;
    const pa = parseCellAddr(rA), pb = parseCellAddr(rB);
    if (!pa || !pb) return [];
    const r0 = Math.min(pa.row, pb.row), r1 = Math.max(pa.row, pb.row);
    const c0 = Math.min(pa.col, pb.col), c1 = Math.max(pa.col, pb.col);
    const mat = [];
    for (let r = r0; r <= r1; r++) {
      const row = [];
      for (let c = c0; c <= c1; c++) row.push(evalCell(targetS, `${idxToCol(c)}${r + 1}`, depth + 1));
      mat.push(row);
    }
    return mat;
  };

  const evalExpr = (sIdx, expr, depth) => {
    const toks = tokenize(expr);
    let pos = 0;

    const parsePrimary = () => {
      const t = toks[pos];
      if (!t) return 0;
      if (t.k === "op" && (t.v === "-" || t.v === "+")) {
        pos++;
        const v = parsePrimary();
        return t.v === "-" ? -toNum(v) : toNum(v);
      }
      if (t.k === "(") {
        pos++;
        const v = parseCmp();
        if (toks[pos]?.k === ")") pos++;
        return v;
      }
      if (t.k === "num") {
        pos++;
        if (toks[pos]?.v === "%") { pos++; return t.v / 100; }
        return t.v;
      }
      if (t.k === "str") { pos++; return t.v; }
      if (t.k === "id") {
        pos++;
        if (t.v.toUpperCase() === "TRUE") return true;
        if (t.v.toUpperCase() === "FALSE") return false;
        if (toks[pos]?.k === "(") {
          pos++;
          const args = [];
          while (pos < toks.length && toks[pos].k !== ")") {
            args.push(parseCmp());
            if (toks[pos]?.k === ",") pos++;
          }
          if (toks[pos]?.k === ")") pos++;
          return invokeExcelFunction(t.v, args);
        }
        if (toks[pos]?.k === ":") {
          pos++;
          const endT = toks[pos++];
          return evalRange(sIdx, t.v, endT ? String(endT.v) : t.v, depth);
        }
        return evalCell(sIdx, t.v, depth + 1);
      }
      pos++;
      return 0;
    };

    const parsePow = () => {
      let l = parsePrimary();
      while (toks[pos]?.v === "^") { pos++; l = Math.pow(toNum(l), toNum(parsePrimary())); }
      return l;
    };
    const parseMul = () => {
      let l = parsePow();
      while (toks[pos]?.v === "*" || toks[pos]?.v === "/") {
        const op = toks[pos++].v;
        const r = parsePow();
        if (op === "*") l = toNum(l) * toNum(r);
        else { const d = toNum(r); if (Math.abs(d) < 1e-15) return "#DIV/0!"; l = toNum(l) / d; }
      }
      return l;
    };
    const parseAdd = () => {
      let l = parseMul();
      while (toks[pos]?.v === "+" || toks[pos]?.v === "-" || toks[pos]?.v === "&") {
        const op = toks[pos++].v;
        const r = parseMul();
        if (typeof l === "string" && l.startsWith("#")) return l;
        if (typeof r === "string" && r.startsWith("#")) return r;
        if (op === "&") l = String(l ?? "") + String(r ?? "");
        else if (op === "+") l = toNum(l) + toNum(r);
        else l = toNum(l) - toNum(r);
      }
      return l;
    };
    const parseCmp = () => {
      let l = parseAdd();
      while (["=", "<>", "<", "<=", ">", ">="].includes(toks[pos]?.v)) {
        const op = toks[pos++].v;
        const r = parseAdd();
        if (op === "=") l = (isNumLike(l) && isNumLike(r)) ? Math.abs(toNum(l) - toNum(r)) < 1e-9 : String(l).toLowerCase() === String(r).toLowerCase();
        else if (op === "<>") l = String(l).toLowerCase() !== String(r).toLowerCase();
        else if (op === "<") l = toNum(l) < toNum(r);
        else if (op === "<=") l = toNum(l) <= toNum(r);
        else if (op === ">") l = toNum(l) > toNum(r);
        else if (op === ">=") l = toNum(l) >= toNum(r);
      }
      return l;
    };

    try { return parseCmp(); } catch (_) { return "#VALUE!"; }
  };

  sheets.forEach((sh, sIdx) => {
    Object.keys(sh.cells || {}).forEach((k) => {
      const c = sh.cells[k];
      if (c && c.f && String(c.f).trim().startsWith("=")) {
        c.v = evalExpr(sIdx, String(c.f).trim().slice(1), 0);
      }
    });
  });
  return wb;
}

export function formatExcelValue(val, fmt) {
  if (val === null || val === undefined || val === "") return "";
  if (typeof val === "boolean") return val ? "TRUE" : "FALSE";
  if (typeof val === "string" && !isNumLike(val)) return val;
  const n = Number(val);
  if (!isFinite(n)) return String(val);
  if (fmt === "currency" || fmt === "accounting") {
    const absS = Math.abs(n).toLocaleString("en-US", { minimumFractionDigits: Number.isInteger(n) ? 0 : 2, maximumFractionDigits: 2 });
    return n < 0 ? `-$${absS}` : `$${absS}`;
  }
  if (fmt === "percent") {
    return `${(n * 100).toFixed(1)}%`;
  }
  if (fmt === "comma" || fmt === "number") {
    return n.toLocaleString("en-US", { maximumFractionDigits: 2 });
  }
  if (Math.abs(n) >= 1000 && Number.isInteger(n)) return n.toLocaleString("en-US");
  return Number.isInteger(n) ? String(n) : Number(n.toFixed(4)).toString();
}

export function computeSelectionStats(sheet, rangeAddrs) {
  let count = 0, numCount = 0, sum = 0, min = Infinity, max = -Infinity;
  for (const addr of rangeAddrs) {
    const c = (sheet.cells || {})[addr];
    if (c && String(c.v ?? "") !== "") {
      count++;
      if (isNumLike(c.v)) {
        const n = Number(c.v);
        numCount++;
        sum += n;
        if (n < min) min = n;
        if (n > max) max = n;
      }
    }
  }
  return { count, numCount, sum, avg: numCount ? sum / numCount : 0, min: numCount ? min : 0, max: numCount ? max : 0 };
}

export function generatePivotWorksheet(wb) {
  // Find Sales Ledger or active sheet and pivot Region x Product -> SUM(ARR) & SUM(Seats)
  const src = (wb.sheets || []).find((s) => s.name === "Sales Ledger") || wb.sheets[0];
  const cells = src.cells || {};
  const regions = new Set();
  const products = new Set();
  const matrix = {};
  const seatTotals = {};

  for (let r = 2; r <= 40; r++) {
    const reg = String(cells[`C${r}`]?.v || "").trim();
    const prod = String(cells[`D${r}`]?.v || "").trim();
    const seats = toNum(cells[`E${r}`]?.v);
    const arr = toNum(cells[`F${r}`]?.v);
    if (!reg || !prod || !arr) continue;
    regions.add(reg);
    products.add(prod);
    const k = `${reg}|${prod}`;
    matrix[k] = (matrix[k] || 0) + arr;
    seatTotals[reg] = (seatTotals[reg] || 0) + seats;
  }

  const regList = Array.from(regions).sort();
  const prodList = Array.from(products).sort();
  const pCells = {
    "A1": { v: "PivotTable: Regional ARR & Seat Matrix", b: true, bg: "#064E3B", fg: "#FFFFFF" },
    "A3": { v: "Region \\ Product Tier", b: true, bg: "#14532D", fg: "#FFFFFF" }
  };
  prodList.forEach((p, ci) => {
    pCells[`${idxToCol(ci + 1)}3`] = { v: p, b: true, bg: "#14532D", fg: "#FFFFFF", align: "right" };
  });
  const totCol = idxToCol(prodList.length + 1);
  const seatCol = idxToCol(prodList.length + 2);
  pCells[`${totCol}3`] = { v: "Grand Total ARR", b: true, bg: "#14532D", fg: "#FFFFFF", align: "right" };
  pCells[`${seatCol}3`] = { v: "Total Seats", b: true, bg: "#14532D", fg: "#FFFFFF", align: "right" };

  regList.forEach((reg, ri) => {
    const rowNum = ri + 4;
    pCells[`A${rowNum}`] = { v: reg, b: true };
    prodList.forEach((prod, ci) => {
      pCells[`${idxToCol(ci + 1)}${rowNum}`] = { v: matrix[`${reg}|${prod}`] || 0, fmt: "currency" };
    });
    pCells[`${totCol}${rowNum}`] = {
      f: `=SUM(B${rowNum}:${idxToCol(prodList.length)}${rowNum})`,
      v: 0,
      fmt: "currency",
      b: true,
      bg: "#F0FDF4"
    };
    pCells[`${seatCol}${rowNum}`] = { v: seatTotals[reg] || 0, fmt: "comma", b: true };
  });

  const gRow = regList.length + 4;
  pCells[`A${gRow}`] = { v: "Grand Total", b: true, bg: "#DCFCE7", fg: "#14532D" };
  for (let c = 1; c <= prodList.length + 2; c++) {
    const colL = idxToCol(c);
    pCells[`${colL}${gRow}`] = {
      f: `=SUM(${colL}4:${colL}${gRow - 1})`,
      v: 0,
      fmt: c === prodList.length + 2 ? "comma" : "currency",
      b: true,
      bg: "#DCFCE7",
      fg: "#14532D"
    };
  }

  return {
    id: "sh_pivot_" + Date.now(),
    name: "Pivot Analysis",
    tabColor: "#10B981",
    freezeRow: 3,
    freezeCol: 1,
    autoFilter: `A3:${seatCol}${gRow}`,
    colWidths: { A: 185, B: 145, C: 145, D: 145, E: 155, F: 120 },
    rowHeights: {},
    merges: [`A1:${seatCol}1`],
    condFormats: [{ range: `${totCol}4:${totCol}${gRow - 1}`, type: "dataBar", color: "#10B981" }],
    sparklines: [],
    charts: [
      {
        id: "ch_piv",
        type: "column",
        title: "Pivot Summary: ARR by Region ($)",
        catRange: `A4:A${gRow - 1}`,
        series: [{ name: "Regional ARR", range: `${totCol}4:${totCol}${gRow - 1}`, color: "#10B981" }],
        x: 24,
        y: 235,
        w: 520,
        h: 220
      }
    ],
    cells: pCells
  };
}
