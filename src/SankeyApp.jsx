import { useState, useRef, useCallback, useEffect } from "react";
import * as pdfjsLib from "pdfjs-dist";
import * as XLSX from "xlsx";

pdfjsLib.GlobalWorkerOptions.workerSrc = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjsLib.version}/pdf.worker.min.mjs`;

// ─── Design Tokens ───
const T = {
  ink: "#1a1a2e", inkLight: "#2d2d44", inkMuted: "#6b6b8d",
  blue: "#4361ee", blueSoft: "#6c83f7", mint: "#06d6a0", mintDark: "#05b88a",
  amber: "#f4a261", coral: "#ef476f", purple: "#7b2cbf",
  bg: "#0d0d1a", surface: "#14142b", surfaceHover: "#1c1c3a",
  border: "#2a2a4a", text: "#e8e8f0", textMuted: "#8888aa", white: "#fff",
};

const PALETTE = [
  T.blue, T.mint, T.amber, T.coral, T.purple, T.blueSoft, T.mintDark,
  "#e9c46a", "#e76f51", "#9d4edd", "#48bfe3", "#56cfe1", "#72efdd", "#f8961e", "#f3722c",
];

// ─── Sankey Layout ───
function computeSankey(nodes, links, width, height) {
  const pad = 24, nodePad = 14, nodeW = 18;
  const adj = {}; nodes.forEach(n => (adj[n.id] = []));
  links.forEach(l => { if (adj[l.source]) adj[l.source].push(l.target); });
  const depth = {}, visited = new Set(), queue = [];
  const hasIn = new Set(links.map(l => l.target));
  nodes.forEach(n => { if (!hasIn.has(n.id)) { depth[n.id] = 0; queue.push(n.id); visited.add(n.id); } });
  if (!queue.length && nodes.length) { depth[nodes[0].id] = 0; queue.push(nodes[0].id); visited.add(nodes[0].id); }
  while (queue.length) { const c = queue.shift(); (adj[c] || []).forEach(t => { if (!visited.has(t)) { depth[t] = (depth[c] || 0) + 1; visited.add(t); queue.push(t); } }); }
  nodes.forEach(n => { if (depth[n.id] === undefined) depth[n.id] = 0; });
  const maxD = Math.max(...Object.values(depth), 0);
  const nodeVal = {}; nodes.forEach(n => (nodeVal[n.id] = 0));
  links.forEach(l => { nodeVal[l.source] = (nodeVal[l.source] || 0) + l.value; nodeVal[l.target] = (nodeVal[l.target] || 0) + l.value; });
  const colN = {}; nodes.forEach(n => { const c = depth[n.id]; if (!colN[c]) colN[c] = []; colN[c].push(n.id); });
  const uw = width - pad * 2 - nodeW, uh = height - pad * 2;
  const cs = maxD > 0 ? uw / maxD : 0;
  const nodePos = {};
  for (let c = 0; c <= maxD; c++) {
    const col = colN[c] || []; const tv = col.reduce((s, id) => s + (nodeVal[id] || 1), 0);
    const tp = Math.max(0, col.length - 1) * nodePad; const sc = (uh - tp) / Math.max(tv, 1);
    let y = pad;
    col.sort((a, b) => (nodeVal[b] || 0) - (nodeVal[a] || 0)).forEach(id => {
      const h = Math.max((nodeVal[id] || 1) * sc, 4);
      nodePos[id] = { x: pad + c * cs, y, w: nodeW, h, value: nodeVal[id] || 0 }; y += h + nodePad;
    });
  }
  const srcOff = {}, tgtOff = {}; nodes.forEach(n => { srcOff[n.id] = 0; tgtOff[n.id] = 0; });
  const layoutLinks = links.filter(l => nodePos[l.source] && nodePos[l.target]).map(l => {
    const sn = nodePos[l.source], tn = nodePos[l.target];
    const sS = sn.h / Math.max(nodeVal[l.source], 1), tS = tn.h / Math.max(nodeVal[l.target], 1);
    const lh = Math.max(l.value * Math.min(sS, tS), 1.5);
    const sy = sn.y + srcOff[l.source] + lh / 2, ty = tn.y + tgtOff[l.target] + lh / 2;
    srcOff[l.source] += lh; tgtOff[l.target] += lh;
    const sx = sn.x + nodeW, tx = tn.x, mid = (sx + tx) / 2;
    return { ...l, path: `M${sx},${sy} C${mid},${sy} ${mid},${ty} ${tx},${ty}`, thickness: lh };
  });
  return { nodePos, layoutLinks };
}

function formatKRW(v) {
  if (v >= 100000000) return (v / 100000000).toFixed(1) + "억";
  if (v >= 10000) return Math.round(v / 10000).toLocaleString() + "만";
  return v.toLocaleString();
}

function formatInputNum(v) {
  if (!v) return "";
  return Number(v).toLocaleString();
}

// ─── Parse number ───
function parseFinNum(text) {
  if (!text && text !== 0) return 0;
  let s = String(text).replace(/,/g, '').replace(/\s/g, '').replace(/원/g, '');
  const neg = s.includes('(') || s.includes(')') || s.includes('△') || s.startsWith('-');
  s = s.replace(/[()△\-]/g, '');
  const n = parseFloat(s);
  if (isNaN(n)) return 0;
  return neg ? -n : n;
}

// ─── 국세청 표준손익계산서 키워드 매칭 (홈택스 PDF 전용) ───
// 매칭 규칙: 로마숫자/번호 prefix 제거 후 핵심 키워드 매칭
function cleanLabel(text) {
  return text
    .replace(/^[IⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩXx]+\s*[.．·]\s*/, '') // 로마숫자 prefix
    .replace(/^\(\d+\)\s*/, '') // (1) 같은 prefix
    .replace(/^\d+\s*[.．·]\s*/, '') // 번호 prefix: "1.", "2."
    .replace(/^[가나다라마바사]\s*[.．·]\s*/, '') // 가. 나. 등
    .trim();
}

const PL_PATTERNS = [
  // [regex, mapped key, priority] — higher priority = prefer this match
  // 매출
  [/^매출액$/,                    'revenue', 10],
  [/^제품매출/,                   'prodRev', 5],
  [/^상품매출/,                   'goodsRev', 5],
  [/^기타매출|^기타영업수익/,      'otherRev', 5],
  // 매출원가
  [/^매출원가$/,                  'cogs', 10],
  [/^재료비/,                     'rawMat', 5],
  [/^노무비/,                     'labor', 5],
  [/^경비$/,                      'mfgExp', 5],
  [/^제조원가/,                   'mfgTotal', 5],
  // 매출총손익
  [/^매출총(손익|이익)/,           'grossProfit', 10],
  // 판관비
  [/^판매비와\s*관리비|^판관비/,   'sgaTotal', 10],
  [/^급여$/,                      'salary', 3],
  [/^퇴직급여/,                   'retirement', 3],
  [/^복리후생비/,                 'welfare', 3],
  [/^임차료/,                     'rent', 3],
  [/^광고선전비/,                 'advertising', 3],
  [/^지급수수료/,                 'fees', 3],
  [/^운반비/,                     'shipping', 3],
  [/^소모품비/,                   'supplies', 3],
  // 영업손익
  [/^영업(손익|이익)/,             'opIncome', 10],
  // 영업외수익
  [/^영업외수익/,                 'nonOpIncome', 8],
  [/^이자수익/,                   'intIncome', 5],
  [/^외환차익/,                   'fxGain', 3],
  [/^기타잡이익/,                 'miscIncome', 3],
  // 영업외비용
  [/^영업외비용/,                 'nonOpExp', 8],
  [/^이자비용/,                   'intExp', 5],
  [/^외환차손/,                   'fxLoss', 3],
  // 세전/세후
  [/^법인세비용차감전|^법인세차감전/, 'pbt', 10],
  [/^법인세비용$/,                'tax', 10],
  [/^당기순(손익|이익)/,           'netIncome', 10],
];

function matchPL(rawLabel) {
  const label = cleanLabel(rawLabel);
  for (const [rx, key] of PL_PATTERNS) {
    if (rx.test(label)) return key;
  }
  return null;
}

// ─── Extract financials from label-value rows ───
function extractFinancials(rows) {
  const vals = {};
  const sgaItems = [];

  for (const r of rows) {
    const key = matchPL(r.label);
    const v = r.value; // keep sign for now
    if (!key) continue;

    switch (key) {
      case 'revenue': vals._revenue = Math.abs(v); break;
      case 'prodRev': vals['제품매출'] = Math.abs(v); break;
      case 'goodsRev': vals['상품매출'] = Math.abs(v); break;
      case 'otherRev': vals['기타매출'] = Math.abs(v); break;
      case 'cogs': vals._cogs = Math.abs(v); break;
      case 'rawMat': vals['원재료비'] = Math.abs(v); break;
      case 'labor': vals['노무비'] = Math.abs(v); break;
      case 'mfgExp': vals['제조경비'] = Math.abs(v); break;
      case 'mfgTotal': vals._mfgTotal = Math.abs(v); break;
      case 'sgaTotal': vals._sgaTotal = Math.abs(v); break;
      case 'salary': case 'retirement': case 'welfare': case 'rent':
      case 'advertising': case 'fees': case 'shipping': case 'supplies':
        sgaItems.push({ key, label: r.label, value: Math.abs(v) });
        break;
      case 'intIncome': vals['이자수익'] = Math.abs(v); break;
      case 'intExp': vals['이자비용'] = Math.abs(v); break;
      case 'fxGain': case 'miscIncome':
        vals._otherIncome = (vals._otherIncome || 0) + Math.abs(v); break;
      case 'fxLoss':
        vals._otherExp = (vals._otherExp || 0) + Math.abs(v); break;
      case 'tax': vals['법인세'] = Math.abs(v); break;
      default: break;
    }
  }

  // Fill revenue if only total given
  if (vals._revenue && !vals['제품매출'] && !vals['상품매출']) {
    vals['제품매출'] = vals._revenue;
  }

  // Fill cost breakdown: if we have cogs total but no breakdown
  if (vals._cogs && !vals['원재료비'] && !vals['노무비'] && !vals['제조경비']) {
    vals['원재료비'] = vals._cogs;
  }
  // If we have mfg total as the cogs proxy
  if (vals._mfgTotal && !vals._cogs && !vals['원재료비']) {
    vals['원재료비'] = vals._mfgTotal;
  }

  // Fill SGA: if total but no breakdown, use total as 판매비
  if (vals._sgaTotal && sgaItems.length === 0) {
    vals['판매비'] = vals._sgaTotal;
  } else if (vals._sgaTotal) {
    // Split: 급여+퇴직 → 관리비계, 나머지 → 판매비계
    const adminKeys = ['salary', 'retirement', 'welfare', 'rent'];
    let adminTotal = 0, sellTotal = 0;
    sgaItems.forEach(it => {
      if (adminKeys.includes(it.key)) adminTotal += it.value;
      else sellTotal += it.value;
    });
    // If we have decent breakdown, use it; otherwise just split
    if (adminTotal > 0 || sellTotal > 0) {
      vals['관리비'] = adminTotal;
      vals['판매비'] = vals._sgaTotal - adminTotal;
    } else {
      vals['판매비'] = vals._sgaTotal;
    }
  }

  // Aggregate 기타손익
  const otherNonOp = (vals._otherExp || 0);
  if (otherNonOp > 0) vals['기타손익'] = otherNonOp;

  // Clean internal keys
  delete vals._revenue; delete vals._cogs; delete vals._mfgTotal;
  delete vals._sgaTotal; delete vals._otherIncome; delete vals._otherExp;

  // Remove zero entries
  Object.keys(vals).forEach(k => { if (!vals[k]) delete vals[k]; });

  return Object.keys(vals).length > 0 ? vals : null;
}

// ─── Parse CSV ───
function parseCSV(text) {
  const lines = text.trim().split("\n").filter(Boolean);
  if (lines.length < 2) return null;
  const header = lines[0].split(",").map(s => s.trim());

  if (header.length >= 3) {
    const rows = lines.slice(1).map(l => { const p = l.split(",").map(s => s.trim()); return { col1: p[0], col2: p[1], value: parseFinNum(p[2]) }; });
    const ns = new Set(), lks = [];
    rows.forEach(r => { if (!r.value) return; ns.add(r.col1); ns.add(r.col2); lks.push({ source: r.col1, target: r.col2, value: Math.abs(r.value) }); });
    if (ns.size && lks.length) {
      return { type: 'direct', nodes: [...ns].map((id, i) => ({ id, color: PALETTE[i % PALETTE.length] })), links: lks };
    }
  }

  if (header.length >= 2) {
    const rows = lines.slice(1).map(l => {
      const p = l.split(",").map(s => s.trim());
      return { label: p[0], value: parseFinNum(p[1]) };
    }).filter(r => r.value !== 0);
    const vals = extractFinancials(rows);
    if (vals) return { type: 'manual', vals };
  }

  return null;
}

// ─── Parse Excel ───
function parseExcel(arrayBuffer) {
  try {
    const wb = XLSX.read(arrayBuffer, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const data = XLSX.utils.sheet_to_json(ws, { header: 1 });
    if (!data || data.length < 2) return null;

    const rows = [];
    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      if (!row || row.length < 2) continue;
      let label = '', value = 0;
      for (const cell of row) {
        if (typeof cell === 'string' && !label) label = cell.trim();
        if (typeof cell === 'number' && !value) value = cell;
      }
      if (label && value) rows.push({ label, value });
    }

    if (rows.length > 0) {
      const vals = extractFinancials(rows);
      if (vals) return { type: 'manual', vals, rawRows: rows };
    }

    if (data[0] && data[0].length >= 3) {
      const ns = new Set(), lks = [];
      for (let i = 1; i < data.length; i++) {
        const r = data[i];
        if (!r || r.length < 3) continue;
        const col1 = String(r[0] || '').trim();
        const col2 = String(r[1] || '').trim();
        const val = parseFinNum(r[2]);
        if (col1 && col2 && val) {
          ns.add(col1); ns.add(col2);
          lks.push({ source: col1, target: col2, value: Math.abs(val) });
        }
      }
      if (ns.size && lks.length) {
        return { type: 'direct', nodes: [...ns].map((id, i) => ({ id, color: PALETTE[i % PALETTE.length] })), links: lks };
      }
    }

    return null;
  } catch (e) {
    console.error('Excel parse error:', e);
    return null;
  }
}

// ─── Parse PDF — optimized for 국세청 표준재무제표 ───
async function parsePDF(arrayBuffer) {
  try {
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    const allRows = [];
    let isIncomeStatement = false;
    let isMfgStatement = false;

    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i);
      const content = await page.getTextContent();

      // Group text items by Y position
      const lineMap = {};
      for (const item of content.items) {
        const y = Math.round(item.transform[5]);
        if (!lineMap[y]) lineMap[y] = [];
        lineMap[y].push({ x: Math.round(item.transform[4]), text: item.str.trim() });
      }

      const sortedYs = Object.keys(lineMap).map(Number).sort((a, b) => b - a);

      for (const y of sortedYs) {
        const items = lineMap[y].sort((a, b) => a.x - b.x);
        const lineText = items.map(it => it.text).filter(Boolean).join(' ');

        // Detect section headers
        if (/표준\s*손익\s*계산서|손익계산서/.test(lineText)) {
          isIncomeStatement = true;
          isMfgStatement = false;
          continue;
        }
        if (/제조\s*원가\s*명세서|부속\s*명세서/.test(lineText)) {
          isMfgStatement = true;
          isIncomeStatement = false;
          continue;
        }
        if (/표준\s*재무\s*상태표|재무상태표/.test(lineText)) {
          isIncomeStatement = false;
          isMfgStatement = false;
          continue;
        }

        if (!isIncomeStatement && !isMfgStatement) continue;

        // Extract label and numbers from line items
        // 홈택스 format: "계정과목  코드  금액" or items spread across x positions
        // Strategy: find Korean text (label), skip 3-digit codes, grab numbers

        let label = '';
        const numbers = [];

        for (const item of items) {
          const t = item.text;
          // Skip pure code numbers (1-3 digit, no comma)
          if (/^\d{1,3}$/.test(t)) continue;
          // Skip page numbers, dates, headers
          if (/^\(\s*\d+\s*\/\s*\d+\s*\)$/.test(t)) continue;
          if (/단위|사업자|법인명|코드|금\s*액|계\s*정\s*과\s*목/.test(t)) continue;
          if (/^\d{4}년/.test(t)) continue;

          // Number with commas or negative
          const numMatch = t.match(/^[△\-\(]?[\d,]+[.\d]*\)?$/);
          if (numMatch) {
            const n = parseFinNum(t);
            if (n !== 0 || t.match(/^0$/)) numbers.push(n);
            continue;
          }

          // Korean text → label candidate
          if (/[가-힣]/.test(t)) {
            // Concatenate if multi-part label
            if (label && item.x - (items[items.indexOf(item) - 1]?.x || 0) < 100) {
              label += t;
            } else if (!label) {
              label = t;
            }
          }
        }

        if (label && numbers.length > 0) {
          // Take the last number (usually the amount column)
          const value = numbers[numbers.length - 1];
          allRows.push({
            label: label.trim(),
            value,
            section: isIncomeStatement ? 'PL' : 'MFG'
          });
        }
      }
    }

    if (allRows.length > 0) {
      // Merge: prefer PL data, supplement with MFG for cost breakdown
      const plRows = allRows.filter(r => r.section === 'PL');
      const mfgRows = allRows.filter(r => r.section === 'MFG');

      // Try PL first
      let vals = extractFinancials(plRows);

      // If we got PL but missing cost breakdown, supplement from MFG
      if (vals && mfgRows.length > 0) {
        const mfgVals = extractFinancials(mfgRows);
        if (mfgVals) {
          if (mfgVals['원재료비'] && !vals['원재료비']) vals['원재료비'] = mfgVals['원재료비'];
          if (mfgVals['노무비'] && !vals['노무비']) vals['노무비'] = mfgVals['노무비'];
          if (mfgVals['제조경비'] && !vals['제조경비']) vals['제조경비'] = mfgVals['제조경비'];
        }
      }

      // If PL alone didn't work, try all rows
      if (!vals) {
        vals = extractFinancials(allRows);
      }

      if (vals) {
        return { type: 'manual', vals, rawRows: allRows };
      }

      return { type: 'error', rawRows: allRows };
    }

    return null;
  } catch (e) {
    console.error('PDF parse error:', e);
    return null;
  }
}

// ─── Manual Input → Sankey Data ───
const MANUAL_FIELDS = [
  { group: "매출", items: [{ key: "제품매출", label: "제품매출" }, { key: "상품매출", label: "상품매출" }, { key: "기타매출", label: "기타매출" }] },
  { group: "매출원가", items: [{ key: "원재료비", label: "원재료비" }, { key: "노무비", label: "노무비" }, { key: "제조경비", label: "제조경비" }] },
  { group: "판관비", items: [{ key: "판매비", label: "판매비" }, { key: "관리비", label: "관리비" }] },
  { group: "영업외", items: [{ key: "이자수익", label: "이자수익" }, { key: "이자비용", label: "이자비용" }, { key: "기타손익", label: "기타영업외손익" }] },
  { group: "법인세", items: [{ key: "법인세", label: "법인세" }] },
];

function buildManualData(vals) {
  const v = (k) => Math.abs(vals[k] || 0);
  const rev = v("제품매출") + v("상품매출") + v("기타매출");
  const cogs = v("원재료비") + v("노무비") + v("제조경비");
  const gp = rev - cogs;
  const sga = v("판매비") + v("관리비");
  const oi = gp - sga;
  const noi = v("이자수익") - v("이자비용") - v("기타손익");
  const pbt = oi + noi;
  const ni = pbt - v("법인세");

  const nodes = [], links = [];
  const add = (s, t, val) => { if (val > 0) links.push({ source: s, target: t, value: val }); };
  const addN = (id) => { if (!nodes.find(n => n.id === id)) nodes.push({ id, color: PALETTE[nodes.length % PALETTE.length] }); };

  ["제품매출", "상품매출", "기타매출"].forEach(k => { if (v(k)) { addN(k); addN("총매출"); add(k, "총매출", v(k)); } });
  if (cogs > 0) { addN("매출원가"); add("총매출", "매출원가", cogs); }
  ["원재료비", "노무비", "제조경비"].forEach(k => { if (v(k)) { addN(k); add("매출원가", k, v(k)); } });
  if (gp > 0) { addN("매출총이익"); add("총매출", "매출총이익", gp); }
  if (sga > 0) { addN("판관비"); add("매출총이익", "판관비", sga); }
  ["판매비", "관리비"].forEach(k => { if (v(k)) { addN(k); add("판관비", k, v(k)); } });
  if (oi > 0) { addN("영업이익"); add("매출총이익", "영업이익", oi); }
  if (v("이자수익") > 0) { addN("영업외수익"); addN("세전이익"); add("영업외수익", "세전이익", v("이자수익")); }
  if (oi > 0) { addN("세전이익"); add("영업이익", "세전이익", oi); }
  const eob = v("이자비용") + v("기타손익");
  if (eob > 0) { addN("영업외비용"); add("세전이익", "영업외비용", eob); }
  if (v("법인세") > 0) { addN("법인세"); add("세전이익", "법인세", v("법인세")); }
  if (ni > 0) { addN("당기순이익"); add("세전이익", "당기순이익", ni); }

  if (!links.length) return null;
  return { nodes, links, computed: { 매출: rev, 원가: cogs, 매출총이익: gp, 판관비: sga, 영업이익: oi, 세전이익: pbt, 당기순이익: ni } };
}

const SAMPLE_VALS = { 제품매출: 850000000, 상품매출: 320000000, 기타매출: 45000000, 원재료비: 380000000, 노무비: 195000000, 제조경비: 120000000, 판매비: 185000000, 관리비: 142000000, 이자수익: 8500000, 이자비용: 22000000, 기타손익: 3500000, 법인세: 35200000 };

// ─── Download ───
function svgToCanvas(svgEl, w, h, bg) {
  return new Promise(resolve => {
    const clone = svgEl.cloneNode(true);
    clone.setAttribute("xmlns", "http://www.w3.org/2000/svg");
    const st = document.createElementNS("http://www.w3.org/2000/svg", "style");
    st.textContent = `text{font-family:'Noto Sans KR',sans-serif}`;
    clone.insertBefore(st, clone.firstChild);
    const data = new XMLSerializer().serializeToString(clone);
    const img = new Image();
    img.onload = () => {
      const c = document.createElement("canvas"); const s = 2;
      c.width = w * s; c.height = h * s;
      const ctx = c.getContext("2d"); ctx.scale(s, s);
      if (bg) { ctx.fillStyle = bg; ctx.fillRect(0, 0, w, h); }
      ctx.drawImage(img, 0, 0, w, h); resolve(c);
    };
    img.src = "data:image/svg+xml;base64," + btoa(unescape(encodeURIComponent(data)));
  });
}

async function downloadImg(svg, w, h, fmt) {
  const c = await svgToCanvas(svg, w, h, T.surface);
  const a = document.createElement("a");
  a.download = `sankey_chart.${fmt}`; a.href = c.toDataURL(fmt === "jpg" ? "image/jpeg" : "image/png", 0.95); a.click();
}

async function downloadPDF(svg, w, h) {
  const pw = 595.28 * 2, ph = 841.89 * 2;
  const chartCanvas = await svgToCanvas(svg, w, h, T.surface);
  const pdfC = document.createElement("canvas");
  pdfC.width = pw; pdfC.height = ph;
  const ctx = pdfC.getContext("2d");
  ctx.fillStyle = T.bg; ctx.fillRect(0, 0, pw, ph);
  ctx.fillStyle = T.text; ctx.font = "bold 32px sans-serif";
  ctx.fillText("조감도 — Financial Sankey", 60, 70);
  ctx.fillStyle = T.textMuted; ctx.font = "20px sans-serif";
  ctx.fillText(new Date().toLocaleDateString("ko-KR", { year: "numeric", month: "long", day: "numeric" }), 60, 105);
  const scale = Math.min((pw - 120) / w, (ph - 200) / h);
  const iw = w * scale, ih = h * scale;
  ctx.drawImage(chartCanvas, (pw - iw) / 2, 140, iw, ih);
  const a = document.createElement("a");
  a.download = "sankey_chart_a4.png"; a.href = pdfC.toDataURL("image/png"); a.click();
}

// ─── Components ───
function NumInput({ label, value, onChange, accent }) {
  const [focused, setFocused] = useState(false);
  const display = focused ? (value || "") : formatInputNum(value);
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6 }}>
      <div style={{ width: 6, height: 6, borderRadius: 3, background: accent || T.blue, flexShrink: 0 }} />
      <span style={{ fontSize: 12, color: T.textMuted, width: 90, flexShrink: 0 }}>{label}</span>
      <input type="text" value={display}
        onChange={e => { const raw = e.target.value.replace(/[^0-9]/g, ""); onChange(raw ? parseInt(raw) : 0); }}
        onFocus={e => { setFocused(true); e.target.style.borderColor = accent || T.blue; }}
        onBlur={e => { setFocused(false); e.target.style.borderColor = T.border; }}
        placeholder="0"
        style={{
          flex: 1, background: T.bg, border: `1px solid ${T.border}`, borderRadius: 8,
          padding: "7px 10px", color: T.text, fontSize: 13, outline: "none",
          fontFamily: "'JetBrains Mono',monospace", textAlign: "right", transition: "border-color 0.2s",
        }} />
      <span style={{ fontSize: 10, color: T.textMuted, width: 16, flexShrink: 0 }}>원</span>
    </div>
  );
}

function ChartView({ data, layout, dims, hover, setHover, hoverLink, setHoverLink, svgRef, fileName }) {
  const [dlOpen, setDlOpen] = useState(false);
  const colorMap = {}; data.nodes.forEach(n => (colorMap[n.id] = n.color));
  return (
    <>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12, flexWrap: "wrap", gap: 8 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          {fileName && <span style={{ fontSize: 11, color: T.textMuted, background: T.surface, padding: "4px 10px", borderRadius: 6, border: `1px solid ${T.border}` }}>{fileName}</span>}
          <span style={{ fontSize: 11, color: T.textMuted }}>{data.nodes.length}개 항목 · {data.links.length}개 흐름</span>
        </div>
        <div style={{ position: "relative" }}>
          <button onClick={() => setDlOpen(!dlOpen)} style={{
            background: `linear-gradient(135deg,${T.blue},${T.blueSoft})`, border: "none", color: T.white,
            padding: "7px 16px", borderRadius: 8, cursor: "pointer", fontSize: 12, fontWeight: 600,
            boxShadow: `0 2px 12px ${T.blue}40`, display: "flex", alignItems: "center", gap: 6,
          }}>⬇ 다운로드 <span style={{ fontSize: 9, opacity: 0.7 }}>▾</span></button>
          {dlOpen && (
            <div style={{ position: "absolute", top: "110%", right: 0, background: T.surface, border: `1px solid ${T.border}`, borderRadius: 12, padding: 6, minWidth: 170, zIndex: 99, boxShadow: `0 8px 32px ${T.bg}cc` }}>
              {[
                { label: "PNG (고해상도)", fmt: "png", icon: "🖼" },
                { label: "JPG", fmt: "jpg", icon: "📸" },
                { label: "PDF A4", fmt: "pdf", icon: "📄" },
              ].map(o => (
                <button key={o.fmt} onClick={() => {
                  const s = svgRef.current; if (!s) return;
                  o.fmt === "pdf" ? downloadPDF(s, dims.w, dims.h) : downloadImg(s, dims.w, dims.h, o.fmt);
                  setDlOpen(false);
                }} style={{
                  display: "flex", alignItems: "center", gap: 10, width: "100%", padding: "10px 14px",
                  background: "transparent", border: "none", color: T.text, cursor: "pointer", borderRadius: 8, fontSize: 13,
                }}
                  onMouseEnter={e => (e.currentTarget.style.background = T.surfaceHover)}
                  onMouseLeave={e => (e.currentTarget.style.background = "transparent")}
                ><span>{o.icon}</span><span>{o.label}</span></button>
              ))}
            </div>
          )}
        </div>
      </div>
      <div style={{ background: T.surface, borderRadius: 16, border: `1px solid ${T.border}`, overflow: "hidden", boxShadow: `0 8px 32px ${T.bg}80` }} onClick={() => setDlOpen(false)}>
        <svg ref={svgRef} width={dims.w} height={dims.h} viewBox={`0 0 ${dims.w} ${dims.h}`} style={{ display: "block", width: "100%", height: "auto" }}>
          <rect width={dims.w} height={dims.h} fill={T.surface} />
          {layout?.layoutLinks.map((l, i) => (
            <path key={i} d={l.path} fill="none"
              stroke={hoverLink === i ? (colorMap[l.source] || T.blue) : hover === l.source || hover === l.target ? `${colorMap[l.source] || T.blue}90` : `${colorMap[l.source] || T.blue}35`}
              strokeWidth={l.thickness}
              strokeOpacity={hoverLink === i ? 0.85 : hover && hover !== l.source && hover !== l.target ? 0.08 : 0.5}
              style={{ transition: "all 0.25s", cursor: "pointer" }}
              onMouseEnter={() => setHoverLink(i)} onMouseLeave={() => setHoverLink(null)}>
              <title>{`${l.source} → ${l.target}: ${formatKRW(l.value)}`}</title>
            </path>
          ))}
          {layout && data.nodes.map(n => {
            const p = layout.nodePos[n.id]; if (!p) return null;
            const isH = hover === n.id;
            return (
              <g key={n.id} onMouseEnter={() => setHover(n.id)} onMouseLeave={() => setHover(null)} style={{ cursor: "pointer" }}>
                <rect x={p.x} y={p.y} width={p.w} height={p.h} rx={4} fill={n.color} opacity={isH ? 1 : 0.85} />
                {isH && <rect x={p.x - 3} y={p.y - 3} width={p.w + 6} height={p.h + 6} rx={6} fill="none" stroke={n.color} strokeWidth={2} opacity={0.5} />}
                <text x={p.x + p.w + 8} y={p.y + p.h / 2} dominantBaseline="middle" fill={T.text} fontSize={11} fontWeight={isH ? 700 : 500} fontFamily="sans-serif">{n.id}</text>
                <text x={p.x + p.w + 8} y={p.y + p.h / 2 + 15} dominantBaseline="middle" fill={T.textMuted} fontSize={10} fontFamily="sans-serif">{formatKRW(p.value)}</text>
              </g>
            );
          })}
        </svg>
      </div>
      {hoverLink !== null && layout?.layoutLinks[hoverLink] && (
        <div style={{ marginTop: 10, padding: "8px 14px", borderRadius: 10, background: `${T.blue}10`, border: `1px solid ${T.blue}25`, fontSize: 13, color: T.blueSoft, display: "flex", alignItems: "center", gap: 8 }}>
          <span style={{ fontWeight: 600 }}>{layout.layoutLinks[hoverLink].source}</span>
          <span style={{ color: T.textMuted }}>→</span>
          <span style={{ fontWeight: 600 }}>{layout.layoutLinks[hoverLink].target}</span>
          <span style={{ marginLeft: "auto", fontWeight: 700, color: T.mint }}>{formatKRW(layout.layoutLinks[hoverLink].value)}</span>
        </div>
      )}
    </>
  );
}

function ParsedPreview({ rawRows }) {
  if (!rawRows || !rawRows.length) return null;
  const matched = rawRows.filter(r => matchPL(r.label));
  return (
    <div style={{ marginTop: 16, background: T.surface, borderRadius: 12, border: `1px solid ${T.border}`, padding: 16 }}>
      <p style={{ fontSize: 12, fontWeight: 600, color: T.amber, margin: "0 0 10px" }}>📋 PDF에서 추출된 항목 (인식 {matched.length}/{rawRows.length}건)</p>
      <div style={{ maxHeight: 200, overflowY: "auto", marginBottom: 12 }}>
        {rawRows.map((r, i) => {
          const m = matchPL(r.label);
          return (
            <div key={i} style={{ display: "flex", justifyContent: "space-between", padding: "3px 0", fontSize: 12, borderBottom: `1px solid ${T.border}22` }}>
              <span style={{ color: m ? T.mint : T.textMuted }}>{m ? '✓' : '·'} {r.label}</span>
              <span style={{ color: T.blueSoft, fontFamily: "'JetBrains Mono',monospace", fontSize: 11 }}>{formatKRW(Math.abs(r.value))}</span>
            </div>
          );
        })}
      </div>
      <p style={{ fontSize: 11, color: T.textMuted, margin: 0 }}>✓ 항목은 자동 인식 완료. 직접 입력 화면에서 수정 가능합니다.</p>
    </div>
  );
}

// ─── Main App ───
export default function SankeyApp() {
  const [mode, setMode] = useState(null);
  const [data, setData] = useState(null);
  const [computed, setComputed] = useState(null);
  const [hover, setHover] = useState(null);
  const [hoverLink, setHoverLink] = useState(null);
  const [dragOver, setDragOver] = useState(false);
  const [error, setError] = useState(null);
  const [fileName, setFileName] = useState(null);
  const [dims, setDims] = useState({ w: 900, h: 520 });
  const [manualVals, setManualVals] = useState({});
  const [loading, setLoading] = useState(false);
  const [rawRows, setRawRows] = useState(null);
  const fileRef = useRef();
  const containerRef = useRef();
  const svgRef = useRef();

  useEffect(() => {
    const el = containerRef.current; if (!el) return;
    const ro = new ResizeObserver(([e]) => {
      const w = Math.max(e.contentRect.width - 48, 400);
      setDims({ w, h: Math.max(w * 0.55, 380) });
    });
    ro.observe(el); return () => ro.disconnect();
  }, []);

  const applyResult = useCallback((result, name) => {
    if (!result) {
      setError("파일을 인식할 수 없습니다. PDF(국세청 표준재무제표), Excel, CSV 형식을 지원합니다.");
      setLoading(false);
      return;
    }
    if (result.type === 'direct') {
      setData({ nodes: result.nodes, links: result.links });
      setMode("upload");
    } else if (result.type === 'manual') {
      setManualVals(result.vals);
      setRawRows(result.rawRows || null);
      setMode("manual");
    } else if (result.type === 'error') {
      setRawRows(result.rawRows || null);
      setError(`PDF에서 ${result.rawRows?.length || 0}건 추출했으나 재무 항목 자동 인식에 실패했습니다. 아래 목록을 확인해주세요.`);
    }
    setFileName(name);
    setLoading(false);
  }, []);

  const handleFile = useCallback(async (file) => {
    setError(null); setRawRows(null); if (!file) return;
    const ext = file.name.split(".").pop().toLowerCase();

    if (ext === 'csv' || ext === 'txt') {
      const reader = new FileReader();
      reader.onload = e => applyResult(parseCSV(e.target.result), file.name);
      reader.readAsText(file);
    } else if (ext === 'xlsx' || ext === 'xls') {
      setLoading(true);
      const reader = new FileReader();
      reader.onload = e => applyResult(parseExcel(e.target.result), file.name);
      reader.readAsArrayBuffer(file);
    } else if (ext === 'pdf') {
      setLoading(true);
      const reader = new FileReader();
      reader.onload = async e => applyResult(await parsePDF(e.target.result), file.name);
      reader.readAsArrayBuffer(file);
    } else {
      setError("PDF, Excel(.xlsx), CSV 파일만 지원합니다.");
    }
  }, [applyResult]);

  const loadSample = () => { setManualVals({ ...SAMPLE_VALS }); setMode("manual"); setRawRows(null); };

  useEffect(() => {
    if (mode !== "manual") return;
    const result = buildManualData(manualVals);
    if (result) { setData({ nodes: result.nodes, links: result.links }); setComputed(result.computed); setError(null); }
    else { setData(null); setComputed(null); }
  }, [manualVals, mode]);

  const reset = () => { setData(null); setMode(null); setFileName(null); setError(null); setHover(null); setHoverLink(null); setComputed(null); setManualVals({}); setRawRows(null); setLoading(false); };

  const layout = data ? computeSankey(data.nodes, data.links, dims.w, dims.h) : null;
  const groupColors = { "매출": T.blue, "매출원가": T.coral, "판관비": T.amber, "영업외": T.purple, "법인세": T.mintDark };

  return (
    <div ref={containerRef} style={{
      minHeight: "100vh", fontFamily: "'Pretendard','Noto Sans KR',-apple-system,sans-serif", color: T.text,
      background: `radial-gradient(ellipse at 20% 0%,${T.inkLight}44 0%,transparent 50%),radial-gradient(ellipse at 80% 100%,${T.blue}15 0%,transparent 50%),${T.bg}`,
      padding: "24px",
    }}>
      <div style={{ maxWidth: 1060, margin: "0 auto" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 8 }}>
          <div style={{ width: 36, height: 36, borderRadius: 10, background: `linear-gradient(135deg,${T.blue},${T.mint})`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18, fontWeight: 800, color: T.white, boxShadow: `0 4px 20px ${T.blue}40` }}>鳥</div>
          <div>
            <h1 style={{ fontSize: 22, fontWeight: 700, margin: 0, background: `linear-gradient(90deg,${T.text},${T.blueSoft})`, WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent" }}>조감도</h1>
            <p style={{ fontSize: 11, color: T.textMuted, margin: 0, letterSpacing: "0.5px" }}>FINANCIAL SANKEY GENERATOR</p>
          </div>
          {mode && (
            <button onClick={reset} style={{ marginLeft: "auto", background: "none", border: `1px solid ${T.border}`, color: T.textMuted, padding: "6px 14px", borderRadius: 8, cursor: "pointer", fontSize: 12 }}
              onMouseEnter={e => { e.target.style.borderColor = T.coral; e.target.style.color = T.coral; }}
              onMouseLeave={e => { e.target.style.borderColor = T.border; e.target.style.color = T.textMuted; }}
            >← 처음으로</button>
          )}
        </div>

        {!mode && (
          <div style={{ marginTop: 40 }}>
            <p style={{ fontSize: 15, color: T.textMuted, marginBottom: 28, lineHeight: 1.6 }}>
              재무제표를 업로드하거나 직접 수치를 입력하면<br />Sankey 차트로 자동 변환합니다.
            </p>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
              {[
                { id: "upload", icon: "📄", title: "파일 업로드", desc: "PDF · Excel · CSV 지원", accent: T.blue },
                { id: "manual", icon: "✏️", title: "직접 입력", desc: "주요 수치 입력 → 자동 연산", accent: T.mint },
              ].map(c => (
                <div key={c.id} onClick={() => { setMode(c.id); if (c.id === "manual") setManualVals({}); }}
                  style={{ background: T.surface, border: `1px solid ${T.border}`, borderRadius: 16, padding: "36px 24px", cursor: "pointer", textAlign: "center", transition: "all 0.25s" }}
                  onMouseEnter={e => { e.currentTarget.style.borderColor = c.accent; e.currentTarget.style.boxShadow = `0 0 24px ${c.accent}20`; }}
                  onMouseLeave={e => { e.currentTarget.style.borderColor = T.border; e.currentTarget.style.boxShadow = "none"; }}
                >
                  <div style={{ fontSize: 32, marginBottom: 12 }}>{c.icon}</div>
                  <p style={{ fontSize: 15, fontWeight: 600, margin: "0 0 6px" }}>{c.title}</p>
                  <p style={{ fontSize: 12, color: T.textMuted, margin: 0 }}>{c.desc}</p>
                </div>
              ))}
            </div>
            <div style={{ textAlign: "center", marginTop: 20 }}>
              <button onClick={loadSample} style={{ background: "transparent", border: `1px solid ${T.border}`, color: T.blueSoft, padding: "10px 24px", borderRadius: 10, cursor: "pointer", fontSize: 13 }}
                onMouseEnter={e => { e.target.style.borderColor = T.blue; e.target.style.background = `${T.blue}10`; }}
                onMouseLeave={e => { e.target.style.borderColor = T.border; e.target.style.background = "transparent"; }}
              >샘플 데이터로 미리보기</button>
            </div>
          </div>
        )}

        {mode === "upload" && !data && (
          <div style={{ marginTop: 32 }}>
            <div onDragOver={e => { e.preventDefault(); setDragOver(true); }} onDragLeave={() => setDragOver(false)}
              onDrop={e => { e.preventDefault(); setDragOver(false); handleFile(e.dataTransfer.files[0]); }}
              onClick={() => !loading && fileRef.current?.click()}
              style={{ border: `2px dashed ${dragOver ? T.blue : T.border}`, borderRadius: 16, padding: "56px 32px", textAlign: "center", cursor: loading ? "wait" : "pointer", background: dragOver ? `${T.blue}08` : T.surface }}>
              <input ref={fileRef} type="file" accept=".csv,.txt,.pdf,.xlsx,.xls" style={{ display: "none" }} onChange={e => handleFile(e.target.files[0])} />
              <div style={{ fontSize: 32, marginBottom: 16 }}>{loading ? '⏳' : '📊'}</div>
              <p style={{ fontSize: 15, fontWeight: 600, margin: "0 0 8px" }}>
                {loading ? '분석 중...' : '파일을 드래그하거나 클릭'}
              </p>
              <p style={{ fontSize: 12, color: T.textMuted, margin: 0 }}>
                국세청 표준재무제표 PDF · Excel(.xlsx) · CSV
              </p>
            </div>
            {error && <div style={{ marginTop: 12, padding: "10px 14px", borderRadius: 10, background: `${T.coral}15`, border: `1px solid ${T.coral}30`, color: T.coral, fontSize: 13 }}>{error}</div>}
            {rawRows && <ParsedPreview rawRows={rawRows} />}
          </div>
        )}

        {mode === "upload" && data && (
          <div style={{ marginTop: 24 }}>
            <ChartView {...{ data, layout, dims, hover, setHover, hoverLink, setHoverLink, svgRef, fileName }} />
          </div>
        )}

        {mode === "manual" && (
          <div style={{ marginTop: 24, display: "grid", gridTemplateColumns: data ? "280px 1fr" : "1fr", gap: 20, alignItems: "start" }}>
            <div style={{ background: T.surface, borderRadius: 16, border: `1px solid ${T.border}`, padding: "20px", position: "sticky", top: 24, maxHeight: "85vh", overflowY: "auto" }}>
              <p style={{ fontSize: 14, fontWeight: 700, margin: "0 0 16px" }}>
                수치 입력
                {rawRows && <span style={{ fontSize: 11, color: T.amber, fontWeight: 400, marginLeft: 8 }}>PDF 자동 추출</span>}
              </p>
              {MANUAL_FIELDS.map(g => (
                <div key={g.group} style={{ marginBottom: 16 }}>
                  <p style={{ fontSize: 11, fontWeight: 600, color: groupColors[g.group] || T.textMuted, margin: "0 0 8px", letterSpacing: "0.5px" }}>{g.group}</p>
                  {g.items.map(it => (
                    <NumInput key={it.key} label={it.label} accent={groupColors[g.group]}
                      value={manualVals[it.key] || ""}
                      onChange={v => setManualVals(p => ({ ...p, [it.key]: v }))} />
                  ))}
                </div>
              ))}
              {computed && (
                <div style={{ borderTop: `1px solid ${T.border}`, paddingTop: 14, marginTop: 8 }}>
                  <p style={{ fontSize: 11, fontWeight: 600, color: T.mint, margin: "0 0 10px" }}>자동 연산 결과</p>
                  {[["총매출", computed.매출], ["매출원가", computed.원가], ["매출총이익", computed.매출총이익], ["판관비", computed.판관비], ["영업이익", computed.영업이익], ["세전이익", computed.세전이익], ["당기순이익", computed.당기순이익]].map(([l, v]) => (
                    <div key={l} style={{ display: "flex", justifyContent: "space-between", marginBottom: 5, fontSize: 12 }}>
                      <span style={{ color: T.textMuted }}>{l}</span>
                      <span style={{ color: v >= 0 ? T.mint : T.coral, fontWeight: 600, fontFamily: "'JetBrains Mono',monospace" }}>{v < 0 ? "-" : ""}{formatKRW(Math.abs(v))}</span>
                    </div>
                  ))}
                  {computed.매출 > 0 && (
                    <div style={{ marginTop: 10, padding: "8px 10px", borderRadius: 8, background: `${T.blue}08`, border: `1px solid ${T.blue}15` }}>
                      {[["매출총이익률", computed.매출총이익 / computed.매출], ["영업이익률", computed.영업이익 / computed.매출], ["순이익률", computed.당기순이익 / computed.매출]].map(([l, r]) => (
                        <div key={l} style={{ display: "flex", justifyContent: "space-between", fontSize: 11, marginBottom: 3 }}>
                          <span style={{ color: T.textMuted }}>{l}</span>
                          <span style={{ color: T.blueSoft, fontWeight: 600 }}>{(r * 100).toFixed(1)}%</span>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>
            {data ? (
              <div><ChartView {...{ data, layout, dims, hover, setHover, hoverLink, setHoverLink, svgRef, fileName: fileName || "직접입력" }} /></div>
            ) : (
              <div style={{ display: "flex", alignItems: "center", justifyContent: "center", minHeight: 300, color: T.textMuted, fontSize: 14 }}>← 좌측에 수치를 입력하면 차트가 나타납니다</div>
            )}
          </div>
        )}

        <div style={{ marginTop: 40, paddingTop: 20, borderTop: `1px solid ${T.border}`, textAlign: "center" }}>
          <p style={{ fontSize: 11, color: T.textMuted, margin: 0 }}>조감도 · Financial Sankey Generator · PDF(국세청) / Excel / CSV → Sankey 자동 변환</p>
        </div>
      </div>
    </div>
  );
}
