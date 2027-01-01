using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace OKO.Core.Excel.Audit
{
    /// <summary>
    /// Generates a 100%-offline, self-contained HTML5 + interactive SVG dependency graph viewer
    /// (zero CDN links, zero external scripts, zero network requests, strict CSP). Supports pan, zoom,
    /// node dragging, search/filter, curved non-overlapping bidirectional arrows, clickable formula
    /// drill-down, optional hidden-sheet formula redaction, and full-bounds SVG/PNG download.
    /// </summary>
    public static class OfflineDependencyHtmlExporter
    {
        public static string BuildHtml(WorkbookDependencyGraph graph, ColorPalette palette = null, bool redactHiddenFormulas = false)
        {
            var g = graph ?? new WorkbookDependencyGraph { WorkbookName = "Workbook" };
            var pal = palette ?? ColorPalette.CreateNeutralDefault();

            string safeTitle = HtmlEncode(string.IsNullOrWhiteSpace(g.WorkbookName) ? "Workbook Dependency Map" : g.WorkbookName);
            string jsonData = BuildEmbeddedGraphJson(g, redactHiddenFormulas);

            string primaryHex = SafeCssHex(pal.Primary, "#1E3A5F");
            string accentHex = SafeCssHex(pal.Accent, "#2B6CB0");
            string positiveHex = SafeCssHex(pal.Positive, "#166534");
            string negativeHex = SafeCssHex(pal.Negative, "#991B1B");

            var sb = new StringBuilder(20480);
            sb.AppendLine("<!DOCTYPE html>");
            sb.AppendLine("<html lang=\"en\">");
            sb.AppendLine("<head>");
            sb.AppendLine("<meta charset=\"utf-8\" />");
            sb.AppendLine("<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\" />");
            sb.AppendLine("<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; base-uri 'none'; form-action 'none'; object-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; img-src data: blob:;\" />");
            sb.AppendLine($"<title>OKO XL Dependency Map - {safeTitle}</title>");
            sb.AppendLine("<style>");
            sb.AppendLine($":root {{ --primary: {primaryHex}; --accent: {accentHex}; --positive: {positiveHex}; --negative: {negativeHex}; --bg: #F8FAFC; --panel: #FFFFFF; --border: #CBD5E1; --text: #0F172A; --muted: #475569; }}");
            sb.AppendLine("* { box-sizing: border-box; font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; }");
            sb.AppendLine("html, body { margin: 0; padding: 0; height: 100%; background: var(--bg); color: var(--text); overflow: hidden; }");
            sb.AppendLine(".app { display: flex; flex-direction: column; height: 100vh; }");
            sb.AppendLine(".toolbar { display: flex; align-items: center; gap: 10px; padding: 10px 16px; background: var(--primary); color: #fff; flex-wrap: wrap; }");
            sb.AppendLine(".toolbar h1 { margin: 0; font-size: 15px; font-weight: 600; margin-right: auto; }");
            sb.AppendLine(".toolbar input { padding: 5px 10px; border-radius: 4px; border: 1px solid rgba(255,255,255,0.35); background: rgba(255,255,255,0.14); color: #fff; width: 210px; font-size: 13px; }");
            sb.AppendLine(".toolbar input::placeholder { color: rgba(255,255,255,0.75); }");
            sb.AppendLine(".toolbar button { padding: 5px 10px; border-radius: 4px; border: 1px solid rgba(255,255,255,0.35); background: rgba(255,255,255,0.15); color: #fff; cursor: pointer; font-size: 12px; }");
            sb.AppendLine(".toolbar button:hover { background: rgba(255,255,255,0.28); }");
            sb.AppendLine(".legend { display: flex; gap: 14px; padding: 6px 16px; background: #fff; border-bottom: 1px solid var(--border); font-size: 12px; color: var(--muted); flex-wrap: wrap; align-items: center; }");
            sb.AppendLine(".dot { display: inline-block; width: 10px; height: 10px; border-radius: 3px; margin-right: 5px; vertical-align: middle; }");
            sb.AppendLine(".workspace { display: flex; flex: 1; min-height: 0; }");
            sb.AppendLine(".canvas-wrap { flex: 1; position: relative; overflow: hidden; cursor: grab; background-image: radial-gradient(#CBD5E1 1px, transparent 1px); background-size: 20px 20px; }");
            sb.AppendLine(".canvas-wrap:active { cursor: grabbing; }");
            sb.AppendLine("svg { width: 100%; height: 100%; display: block; }");
            sb.AppendLine(".drawer { width: 380px; background: var(--panel); border-left: 1px solid var(--border); display: flex; flex-direction: column; overflow: hidden; }");
            sb.AppendLine(".drawer-head { padding: 10px 14px; border-bottom: 1px solid var(--border); font-weight: 600; font-size: 13px; background: #F1F5F9; display: flex; align-items: center; gap: 8px; }");
            sb.AppendLine(".drawer-back { padding: 2px 8px; border-radius: 4px; border: 1px solid var(--border); background: #fff; color: var(--primary); cursor: pointer; font-size: 11px; font-weight: 600; display: none; }");
            sb.AppendLine(".drawer-back:hover { background: #E2E8F0; }");
            sb.AppendLine(".drawer-body { padding: 12px 14px; overflow-y: auto; flex: 1; font-size: 12px; }");
            sb.AppendLine(".sample-card { border: 1px solid var(--border); border-radius: 6px; padding: 8px 10px; margin-bottom: 8px; background: #F8FAFC; }");
            sb.AppendLine(".sample-loc { font-weight: 600; color: var(--primary); margin-bottom: 3px; }");
            sb.AppendLine(".sample-formula { font-family: Consolas, monospace; font-size: 11px; color: #334155; word-break: break-all; }");
            sb.AppendLine(".note { font-size: 11px; color: var(--muted); margin-bottom: 8px; }");
            sb.AppendLine(".cycle-banner { background: #FEF2F2; color: #991B1B; padding: 6px 16px; border-bottom: 1px solid #FECACA; font-size: 12px; }");
            sb.AppendLine("</style>");
            sb.AppendLine("</head>");
            sb.AppendLine("<body>");
            sb.AppendLine("<div class=\"app\">");
            sb.AppendLine("  <div class=\"toolbar\">");
            sb.AppendLine($"    <h1>OKO XL Dependency Map - {safeTitle}</h1>");
            sb.AppendLine("    <input id=\"searchBox\" type=\"text\" placeholder=\"Filter sheets...\" />");
            sb.AppendLine("    <button id=\"btnFit\">Fit to Screen</button>");
            sb.AppendLine("    <button id=\"btnResetLayout\">Reset Layout</button>");
            sb.AppendLine("    <button id=\"btnSvg\">Download SVG</button>");
            sb.AppendLine("    <button id=\"btnPng\">Download PNG</button>");
            sb.AppendLine("  </div>");
            sb.AppendLine("  <div class=\"legend\">");
            sb.AppendLine("    <span><i class=\"dot\" style=\"background:#166534\"></i>Input</span>");
            sb.AppendLine("    <span><i class=\"dot\" style=\"background:#2B6CB0\"></i>Calculation</span>");
            sb.AppendLine("    <span><i class=\"dot\" style=\"background:#1E3A5F\"></i>Output / Summary</span>");
            sb.AppendLine("    <span><i class=\"dot\" style=\"background:#64748B\"></i>Isolated</span>");
            sb.AppendLine("    <span><i class=\"dot\" style=\"background:#B45309\"></i>External Workbook</span>");
            sb.AppendLine("    <span><i class=\"dot\" style=\"background:#DC2626\"></i>Cycle / High Risk</span>");
            sb.AppendLine("    <span style=\"margin-left:auto;\">Drag nodes · Scroll to zoom · Click sheet/arrow · Esc to reset</span>");
            sb.AppendLine("  </div>");
            if (g.SheetCycles != null && g.SheetCycles.Count > 0)
            {
                sb.AppendLine($"  <div class=\"cycle-banner\"><strong>Sheet-level circular dependency detected:</strong> {HtmlEncode(string.Join(" | ", g.SheetCycles))}</div>");
            }
            sb.AppendLine("  <div class=\"workspace\">");
            sb.AppendLine("    <div class=\"canvas-wrap\" id=\"canvasWrap\"><svg id=\"graphSvg\" xmlns=\"http://www.w3.org/2000/svg\"></svg></div>");
            sb.AppendLine("    <aside class=\"drawer\">");
            sb.AppendLine("      <div class=\"drawer-head\"><button id=\"btnDrawerBack\" class=\"drawer-back\">← Overview</button><span id=\"drawerHead\">Overview</span></div>");
            sb.AppendLine("      <div class=\"drawer-body\" id=\"drawerBody\"></div>");
            sb.AppendLine("    </aside>");
            sb.AppendLine("  </div>");
            sb.AppendLine("</div>");
            sb.AppendLine("<script>");
            sb.Append("const GRAPH_DATA = ").Append(jsonData).AppendLine(";");
            sb.AppendLine(@"
(function() {
  const svg = document.getElementById('graphSvg');
  const wrap = document.getElementById('canvasWrap');
  const drawerHead = document.getElementById('drawerHead');
  const btnDrawerBack = document.getElementById('btnDrawerBack');
  const drawerBody = document.getElementById('drawerBody');
  const searchBox = document.getElementById('searchBox');
  const NS = 'http://www.w3.org/2000/svg';
  const NODE_W = 196, NODE_H = 68;
  const INITIAL_POS = Object.create(null);
  GRAPH_DATA.nodes.forEach(n => { INITIAL_POS[n.id] = { x: n.x, y: n.y }; });
  const ROLE_COLORS = {
    Input: { fill: '#ECFDF5', stroke: '#166534', badge: '#166534' },
    Calculation: { fill: '#EFF6FF', stroke: '#2B6CB0', badge: '#2B6CB0' },
    Output: { fill: '#EEF2FF', stroke: '#1E3A5F', badge: '#1E3A5F' },
    Isolated: { fill: '#F8FAFC', stroke: '#64748B', badge: '#64748B' },
    External: { fill: '#FFFBEB', stroke: '#B45309', badge: '#B45309' }
  };

  let scale = 1, panX = 24, panY = 24;
  let selectedId = null, selectedEdge = null;
  let draggingNode = null, dragOffX = 0, dragOffY = 0;
  let panning = false, panStartX = 0, panStartY = 0;
  let pointerDownX = 0, pointerDownY = 0, movedDuringDrag = false;

  const nodeMap = Object.create(null);
  GRAPH_DATA.nodes.forEach(n => { nodeMap[n.id] = n; });

  const edgeDirSet = Object.create(null);
  GRAPH_DATA.edges.forEach(e => { edgeDirSet[e.sourceId + '->' + e.targetId] = true; });

  function el(tag, attrs, text) {
    const e = document.createElementNS(NS, tag);
    if (attrs) Object.keys(attrs).forEach(k => e.setAttribute(k, attrs[k]));
    if (text !== undefined) e.textContent = text;
    return e;
  }

  function clearEl(node) { while (node.firstChild) node.removeChild(node.firstChild); }

  function computeEdgeGeom(edge) {
    const s = nodeMap[edge.sourceId], t = nodeMap[edge.targetId];
    const hasReverse = !!edgeDirSet[edge.targetId + '->' + edge.sourceId];
    const backward = t.x + NODE_W * 0.5 < s.x + NODE_W * 0.5;
    const sameCol = Math.abs(t.x - s.x) < NODE_W * 0.6;
    const skipLayer = Math.abs(t.x - s.x) > 360 && Math.abs(t.y - s.y) < 30;

    let sx, sy, tx, ty, c1x, c1y, c2x, c2y;
    if (sameCol) {
      sx = s.x + NODE_W; sy = s.y + NODE_H / 2 + (hasReverse ? -10 : 0);
      tx = t.x + NODE_W; ty = t.y + NODE_H / 2 + (hasReverse ? 10 : 0);
      const bulge = 64 + Math.abs(ty - sy) * 0.15;
      c1x = sx + bulge; c1y = sy;
      c2x = tx + bulge; c2y = ty;
    } else if (backward) {
      sx = s.x; sy = s.y + NODE_H / 2 + (hasReverse ? 14 : 0);
      tx = t.x + NODE_W; ty = t.y + NODE_H / 2 + (hasReverse ? 14 : 0);
      const arc = hasReverse ? 54 : 46;
      const dx = Math.max(45, Math.abs(sx - tx) * 0.35);
      c1x = sx - dx; c1y = sy + arc;
      c2x = tx + dx; c2y = ty + arc;
    } else {
      const yOff = hasReverse ? -14 : (skipLayer ? -68 : 0);
      sx = s.x + NODE_W; sy = s.y + NODE_H / 2 + (hasReverse ? -10 : 0);
      tx = t.x; ty = t.y + NODE_H / 2 + (hasReverse ? -10 : 0);
      const dx = Math.max(40, Math.abs(tx - sx) * 0.42);
      c1x = sx + dx; c1y = sy + yOff;
      c2x = tx - dx; c2y = ty + yOff;
    }
    // Exact cubic Bezier midpoint at t = 0.5
    const mx = 0.125 * sx + 0.375 * c1x + 0.375 * c2x + 0.125 * tx;
    const my = 0.125 * sy + 0.375 * c1y + 0.375 * c2y + 0.125 * ty;
    const d = 'M ' + sx + ' ' + sy + ' C ' + c1x + ' ' + c1y + ', ' + c2x + ' ' + c2y + ', ' + tx + ' ' + ty;
    return { d, mx, my };
  }

  function buildGraphContent(targetSvg, transformStr) {
    clearEl(targetSvg);
    const filter = (searchBox.value || '').trim().toLowerCase();
    const defs = el('defs');
    const mk = (id, fill) => {
      const m = el('marker', { id, viewBox: '0 0 10 10', refX: '9', refY: '5', markerWidth: '7', markerHeight: '7', orient: 'auto-start-reverse' });
      m.appendChild(el('path', { d: 'M 0 1 L 10 5 L 0 9 z', fill }));
      return m;
    };
    defs.appendChild(mk('arrow', '#64748B'));
    defs.appendChild(mk('arrowCycle', '#DC2626'));
    defs.appendChild(mk('arrowSel', '#1D4ED8'));
    targetSvg.appendChild(defs);

    const root = el('g', { transform: transformStr, 'font-family': 'Segoe UI, system-ui, -apple-system, sans-serif' });
    targetSvg.appendChild(root);

    const edgeLayer = el('g');
    const nodeLayer = el('g');
    const pillLayer = el('g');
    root.appendChild(edgeLayer);
    root.appendChild(nodeLayer);
    root.appendChild(pillLayer);

    GRAPH_DATA.edges.forEach((edge, idx) => {
      const s = nodeMap[edge.sourceId], t = nodeMap[edge.targetId];
      if (!s || !t) return;
      const geom = computeEdgeGeom(edge);
      const isSel = selectedEdge === idx || (selectedId && (edge.sourceId === selectedId || edge.targetId === selectedId));
      const stroke = edge.isCycle ? '#DC2626' : (isSel ? '#1D4ED8' : '#94A3B8');
      const marker = edge.isCycle ? 'url(#arrowCycle)' : (isSel ? 'url(#arrowSel)' : 'url(#arrow)');
      const width = Math.min(4.5, 1.4 + Math.log10(edge.count + 1) * 1.4);

      const gEdge = el('g', { style: 'cursor:pointer;' });
      gEdge.appendChild(el('path', { d: geom.d, fill: 'none', stroke: 'transparent', 'stroke-width': '12' }));
      gEdge.appendChild(el('path', { d: geom.d, fill: 'none', stroke: stroke, 'stroke-width': isSel ? width + 1 : width, 'marker-end': marker }));
      gEdge.addEventListener('click', ev => { ev.stopPropagation(); if (movedDuringDrag) return; selectedEdge = idx; selectedId = null; render(); showEdgeDetails(edge); });
      edgeLayer.appendChild(gEdge);

      const gPill = el('g', { style: 'cursor:pointer;' });
      const countStr = String(edge.count);
      const pillW = Math.max(30, countStr.length * 7 + 14);
      gPill.appendChild(el('rect', { x: geom.mx - pillW / 2, y: geom.my - 9, width: pillW, height: 17, rx: 8, fill: '#fff', stroke: stroke, 'stroke-width': '1.2' }));
      gPill.appendChild(el('text', { x: geom.mx, y: geom.my + 3, 'text-anchor': 'middle', 'font-size': '10', 'font-weight': '600', fill: stroke }, countStr));
      gPill.addEventListener('click', ev => { ev.stopPropagation(); if (movedDuringDrag) return; selectedEdge = idx; selectedId = null; render(); showEdgeDetails(edge); });
      pillLayer.appendChild(gPill);
    });

    GRAPH_DATA.nodes.forEach(node => {
      const dim = filter && node.label.toLowerCase().indexOf(filter) < 0;
      const style = ROLE_COLORS[node.role] || ROLE_COLORS.Isolated;
      const isSel = selectedId === node.id;
      const gNode = el('g', { transform: 'translate(' + node.x + ',' + node.y + ')', style: 'cursor:pointer; opacity:' + (dim ? '0.25' : '1') });
      gNode.appendChild(el('title', null, node.label + ' (' + node.role + ')'));
      gNode.appendChild(el('rect', {
        width: NODE_W, height: NODE_H, rx: 8,
        fill: style.fill, stroke: isSel ? '#1D4ED8' : style.stroke,
        'stroke-width': isSel ? '3' : (node.highRisk > 0 ? '2.2' : '1.5'),
        'stroke-dasharray': node.visibility !== 'Visible' ? '5,3' : ''
      }));
      const maxTitleChars = node.highRisk > 0 ? 18 : 22;
      const title = node.label.length > maxTitleChars ? node.label.slice(0, maxTitleChars - 1) + '…' : node.label;
      gNode.appendChild(el('text', { x: 10, y: 22, 'font-size': '12.5', 'font-weight': '700', fill: '#0F172A' }, title));
      const metaRaw = node.role + (node.visibility !== 'Visible' ? ' (' + node.visibility + ')' : '');
      const meta = metaRaw.length > 26 ? metaRaw.slice(0, 25) + '…' : metaRaw;
      gNode.appendChild(el('text', { x: 10, y: 40, 'font-size': '11', fill: style.badge, 'font-weight': '600' }, meta));
      const statsRaw = node.role === 'External'
        ? ('Referenced ' + node.outDeg + ' sheet(s)')
        : (node.formulas + ' formulas · ' + node.inDeg + ' in / ' + node.outDeg + ' out');
      const stats = statsRaw.length > 30 ? statsRaw.slice(0, 29) + '…' : statsRaw;
      gNode.appendChild(el('text', { x: 10, y: 56, 'font-size': '10.5', fill: '#475569' }, stats));
      if (node.highRisk > 0) {
        const badgeText = String(node.highRisk);
        const badgeW = Math.max(24, badgeText.length * 7 + 10);
        gNode.appendChild(el('rect', { x: NODE_W - badgeW - 6, y: 8, width: badgeW, height: 18, rx: 9, fill: '#DC2626' }));
        gNode.appendChild(el('text', { x: NODE_W - badgeW / 2 - 6, y: 20.5, 'text-anchor': 'middle', 'font-size': '10', 'font-weight': '700', fill: '#fff' }, badgeText));
      }
      gNode.addEventListener('mousedown', ev => {
        ev.stopPropagation();
        pointerDownX = ev.clientX; pointerDownY = ev.clientY; movedDuringDrag = false;
        draggingNode = node;
        dragOffX = (ev.clientX - panX) / scale - node.x;
        dragOffY = (ev.clientY - panY) / scale - node.y;
      });
      gNode.addEventListener('click', ev => { ev.stopPropagation(); if (movedDuringDrag) return; selectedId = node.id; selectedEdge = null; render(); showNodeDetails(node); });
      nodeLayer.appendChild(gNode);
    });
  }

  function render() {
    buildGraphContent(svg, 'translate(' + panX + ',' + panY + ') scale(' + scale + ')');
  }

  function computeGraphBounds() {
    if (GRAPH_DATA.nodes.length === 0) return { minX: 0, minY: 0, width: 600, height: 400 };
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    GRAPH_DATA.nodes.forEach(n => {
      if (n.x < minX) minX = n.x;
      if (n.y < minY) minY = n.y;
      if (n.x + NODE_W > maxX) maxX = n.x + NODE_W;
      if (n.y + NODE_H > maxY) maxY = n.y + NODE_H;
    });
    const pad = 72;
    return { minX: minX - pad, minY: minY - pad, width: Math.max(320, (maxX - minX) + pad * 2), height: Math.max(220, (maxY - minY) + pad * 2) };
  }

  function fitToViewport() {
    const b = computeGraphBounds();
    const cw = Math.max(200, wrap.clientWidth);
    const ch = Math.max(200, wrap.clientHeight);
    scale = Math.max(0.3, Math.min(1.25, Math.min(cw / b.width, ch / b.height)));
    panX = (cw - b.width * scale) / 2 - b.minX * scale;
    panY = (ch - b.height * scale) / 2 - b.minY * scale;
    render();
  }

  function buildExportSvgString() {
    const b = computeGraphBounds();
    const clone = document.createElementNS(NS, 'svg');
    clone.setAttribute('xmlns', NS);
    clone.setAttribute('width', String(Math.ceil(b.width)));
    clone.setAttribute('height', String(Math.ceil(b.height)));
    clone.setAttribute('viewBox', b.minX + ' ' + b.minY + ' ' + b.width + ' ' + b.height);
    buildGraphContent(clone, 'translate(0,0) scale(1)');
    return { xml: new XMLSerializer().serializeToString(clone), width: Math.ceil(b.width), height: Math.ceil(b.height) };
  }

  function triggerDownload(href, filename, revokeAfter) {
    const a = document.createElement('a');
    a.href = href; a.download = filename; a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    if (revokeAfter) setTimeout(() => URL.revokeObjectURL(href), 1500);
  }

  function showOverview() {
    btnDrawerBack.style.display = 'none';
    drawerHead.textContent = 'Workbook Summary (' + GRAPH_DATA.nodes.length + ' nodes, ' + GRAPH_DATA.edges.length + ' links)';
    clearEl(drawerBody);
    const p = document.createElement('p');
    p.textContent = GRAPH_DATA.edges.length === 0
      ? 'No cross-sheet links found in this workbook. Click any sheet card below to inspect its counts.'
      : 'Click any worksheet node or arrow to inspect cross-sheet references and formulas.';
    drawerBody.appendChild(p);
    GRAPH_DATA.nodes.forEach(n => {
      const card = document.createElement('div'); card.className = 'sample-card'; card.style.cursor = 'pointer';
      const loc = document.createElement('div'); loc.className = 'sample-loc'; loc.textContent = n.label + ' (' + n.role + ')';
      const sub = document.createElement('div'); sub.className = 'sample-formula'; sub.textContent = n.formulas + ' formulas | In: ' + n.inDeg + ' | Out: ' + n.outDeg + (n.highRisk > 0 ? ' | High Risks: ' + n.highRisk : '');
      card.appendChild(loc); card.appendChild(sub);
      card.onclick = () => { selectedId = n.id; selectedEdge = null; render(); showNodeDetails(n); };
      drawerBody.appendChild(card);
    });
  }

  function showNodeDetails(node) {
    btnDrawerBack.style.display = 'inline-block';
    drawerHead.textContent = node.label + ' (' + node.role + ')';
    clearEl(drawerBody);
    const meta = document.createElement('p');
    meta.textContent = 'Visibility: ' + node.visibility + ' | Formulas: ' + node.formulas + ' | Populated cells: ' + node.cells + ' | High Risks: ' + node.highRisk;
    drawerBody.appendChild(meta);
    const rel = GRAPH_DATA.edges.filter(e => e.sourceId === node.id || e.targetId === node.id);
    if (rel.length === 0) {
      const none = document.createElement('p'); none.textContent = 'No cross-sheet links connected to this sheet.'; drawerBody.appendChild(none);
      return;
    }
    rel.forEach(e => {
      const s = nodeMap[e.sourceId], t = nodeMap[e.targetId];
      const h = document.createElement('div'); h.className = 'sample-card'; h.style.cursor = 'pointer';
      const title = document.createElement('div'); title.className = 'sample-loc'; title.textContent = (s ? s.label : e.sourceId) + ' -> ' + (t ? t.label : e.targetId) + ' (' + e.count + ' ref(s))';
      h.appendChild(title);
      h.onclick = () => showEdgeDetails(e);
      drawerBody.appendChild(h);
    });
  }

  function showEdgeDetails(edge) {
    btnDrawerBack.style.display = 'inline-block';
    const s = nodeMap[edge.sourceId], t = nodeMap[edge.targetId];
    drawerHead.textContent = (s ? s.label : edge.sourceId) + ' -> ' + (t ? t.label : edge.targetId) + ' (' + edge.count + ')';
    clearEl(drawerBody);
    if (edge.count > edge.samples.length) {
      const note = document.createElement('div'); note.className = 'note';
      note.textContent = 'Showing first ' + edge.samples.length + ' of ' + edge.count + ' linking formulas.';
      drawerBody.appendChild(note);
    }
    edge.samples.forEach(sm => {
      const card = document.createElement('div'); card.className = 'sample-card';
      const loc = document.createElement('div'); loc.className = 'sample-loc'; loc.textContent = sm.targetSheet + '!' + sm.targetAddress + '  <-  ' + sm.sourceRef;
      const fm = document.createElement('div'); fm.className = 'sample-formula'; fm.textContent = sm.formula;
      card.appendChild(loc); card.appendChild(fm);
      drawerBody.appendChild(card);
    });
  }

  wrap.addEventListener('mousedown', ev => {
    pointerDownX = ev.clientX; pointerDownY = ev.clientY; movedDuringDrag = false;
    panning = true; panStartX = ev.clientX - panX; panStartY = ev.clientY - panY;
  });
  window.addEventListener('mousemove', ev => {
    if (draggingNode || panning) {
      if (Math.hypot(ev.clientX - pointerDownX, ev.clientY - pointerDownY) > 4) movedDuringDrag = true;
    }
    if (draggingNode) {
      draggingNode.x = (ev.clientX - panX) / scale - dragOffX;
      draggingNode.y = (ev.clientY - panY) / scale - dragOffY;
      render();
    } else if (panning) {
      panX = ev.clientX - panStartX; panY = ev.clientY - panStartY; render();
    }
  });
  window.addEventListener('mouseup', () => { draggingNode = null; panning = false; });
  wrap.addEventListener('wheel', ev => {
    ev.preventDefault();
    const rect = wrap.getBoundingClientRect();
    const mx = ev.clientX - rect.left, my = ev.clientY - rect.top;
    const prev = scale;
    const factor = ev.deltaY < 0 ? 1.12 : 0.89;
    scale = Math.max(0.25, Math.min(2.5, scale * factor));
    panX = mx - (mx - panX) * (scale / prev);
    panY = my - (my - panY) * (scale / prev);
    render();
  }, { passive: false });
  wrap.addEventListener('click', () => {
    if (movedDuringDrag) return;
    selectedId = null; selectedEdge = null; render(); showOverview();
  });
  searchBox.addEventListener('input', render);
  btnDrawerBack.onclick = () => { selectedId = null; selectedEdge = null; render(); showOverview(); };
  window.addEventListener('keydown', ev => {
    if (ev.key === 'Escape') {
      if (searchBox.value) { searchBox.value = ''; }
      selectedId = null; selectedEdge = null; render(); showOverview();
    }
  });
  document.getElementById('btnFit').onclick = fitToViewport;
  document.getElementById('btnResetLayout').onclick = () => {
    GRAPH_DATA.nodes.forEach(n => { const p = INITIAL_POS[n.id]; if (p) { n.x = p.x; n.y = p.y; } });
    fitToViewport();
  };
  document.getElementById('btnSvg').onclick = () => {
    const exp = buildExportSvgString();
    const blob = new Blob([exp.xml], { type: 'image/svg+xml;charset=utf-8' });
    triggerDownload(URL.createObjectURL(blob), 'oko-xl-dependency-map.svg', true);
  };
  document.getElementById('btnPng').onclick = () => {
    const exp = buildExportSvgString();
    const img = new Image();
    img.onload = () => {
      const ratio = Math.min(2, Math.max(1, 4096 / Math.max(exp.width, exp.height)));
      const canvas = document.createElement('canvas');
      canvas.width = Math.ceil(exp.width * ratio);
      canvas.height = Math.ceil(exp.height * ratio);
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.scale(ratio, ratio);
      ctx.drawImage(img, 0, 0, exp.width, exp.height);
      triggerDownload(canvas.toDataURL('image/png'), 'oko-xl-dependency-map.png', false);
    };
    img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(exp.xml);
  };

  fitToViewport();
  showOverview();
})();
");
            sb.AppendLine("</script>");
            sb.AppendLine("</body>");
            sb.AppendLine("</html>");
            return sb.ToString();
        }

        private static string BuildEmbeddedGraphJson(WorkbookDependencyGraph graph, bool redactHiddenFormulas)
        {
            var hiddenSheets = new HashSet<string>(
                graph.Nodes.Where(n => n.Visibility != SheetVisibilityKind.Visible).Select(n => n.Label),
                StringComparer.OrdinalIgnoreCase);

            var sb = new StringBuilder();
            sb.Append("{\"nodes\":[");
            for (int i = 0; i < graph.Nodes.Count; i++)
            {
                var n = graph.Nodes[i];
                if (i > 0) sb.Append(',');
                sb.Append('{')
                  .Append("\"id\":").Append(JsString(n.Id)).Append(',')
                  .Append("\"label\":").Append(JsString(n.Label)).Append(',')
                  .Append("\"role\":").Append(JsString(n.Role.ToString())).Append(',')
                  .Append("\"visibility\":").Append(JsString(n.Visibility.ToString())).Append(',')
                  .Append("\"formulas\":").Append(n.FormulaCount).Append(',')
                  .Append("\"cells\":").Append(n.NonEmptyCount).Append(',')
                  .Append("\"highRisk\":").Append(n.HighRiskCount).Append(',')
                  .Append("\"inDeg\":").Append(n.IncomingEdges).Append(',')
                  .Append("\"outDeg\":").Append(n.OutgoingEdges).Append(',')
                  .Append("\"x\":").Append(n.LayoutX.ToString("0.##", CultureInfo.InvariantCulture)).Append(',')
                  .Append("\"y\":").Append(n.LayoutY.ToString("0.##", CultureInfo.InvariantCulture))
                  .Append('}');
            }
            sb.Append("],\"edges\":[");
            for (int i = 0; i < graph.Edges.Count; i++)
            {
                var e = graph.Edges[i];
                if (i > 0) sb.Append(',');
                sb.Append('{')
                  .Append("\"sourceId\":").Append(JsString(e.SourceId)).Append(',')
                  .Append("\"targetId\":").Append(JsString(e.TargetId)).Append(',')
                  .Append("\"count\":").Append(e.ReferenceCount).Append(',')
                  .Append("\"isCycle\":").Append(e.IsPartOfSheetCycle ? "true" : "false").Append(',')
                  .Append("\"samples\":[");
                for (int j = 0; j < e.Samples.Count; j++)
                {
                    var sm = e.Samples[j];
                    bool shouldRedact = redactHiddenFormulas &&
                        (hiddenSheets.Contains(sm.TargetSheet) ||
                         hiddenSheets.Contains(sm.SourceSheet) ||
                         ExcelFormulaReferenceParser.FormulaTouchesAnySheet(sm.Formula, hiddenSheets));
                    if (j > 0) sb.Append(',');
                    sb.Append('{')
                      .Append("\"targetSheet\":").Append(JsString(sm.TargetSheet)).Append(',')
                      .Append("\"targetAddress\":").Append(JsString(sm.TargetAddress)).Append(',')
                      .Append("\"sourceRef\":").Append(JsString(shouldRedact ? "[Hidden sheet reference redacted]" : sm.SourceReference)).Append(',')
                      .Append("\"formula\":").Append(JsString(shouldRedact ? "[Formula redacted — touches hidden/very-hidden sheet]" : sm.Formula))
                      .Append('}');
                }
                sb.Append("]}");
            }
            sb.Append("]}");
            return sb.ToString();
        }

        private static string JsString(string s)
        {
            if (s == null) return "\"\"";
            var sb = new StringBuilder(s.Length + 4);
            sb.Append('"');
            foreach (char c in s)
            {
                switch (c)
                {
                    case '\\': sb.Append("\\\\"); break;
                    case '"': sb.Append("\\\""); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\t': sb.Append("\\t"); break;
                    case '<': sb.Append("\\u003C"); break; // prevents </script> breakout!
                    case '>': sb.Append("\\u003E"); break;
                    case '&': sb.Append("\\u0026"); break;
                    case '\u2028': sb.Append("\\u2028"); break; // JS line separator
                    case '\u2029': sb.Append("\\u2029"); break; // JS paragraph separator
                    default:
                        if (c < 0x20) sb.AppendFormat(CultureInfo.InvariantCulture, "\\u{0:X4}", (int)c);
                        else sb.Append(c);
                        break;
                }
            }
            sb.Append('"');
            return sb.ToString();
        }

        private static string HtmlEncode(string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            return s.Replace("&", "&amp;")
                    .Replace("<", "&lt;")
                    .Replace(">", "&gt;")
                    .Replace("\"", "&quot;")
                    .Replace("'", "&#39;");
        }

        private static string SafeCssHex(string candidate, string fallback)
        {
            return ColorPalette.TryParseHex(candidate, out var c) ? ColorPalette.ToHex(c) : fallback;
        }
    }
}
