/**
 * @fileoverview CellWeave – ChartXmlWriter (Single Responsibility)
 * Generates xl/charts/chartN.xml and xl/drawings/drawingN.xml for chart embeds.
 */

'use strict';

const { el, escapeXml } = require('../utils/xmlBuilder');
const { encodeRange } = require('../utils/addressUtils');

const DML  = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XDR   = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

/**
 * Map CellWeave chart type → OOXML chart element name.
 */
const CHART_TAG = {
  bar:     'barChart',
  column:  'barChart',   // barDir="col"
  line:    'lineChart',
  pie:     'pieChart',
  doughnut:'doughnutChart',
  scatter: 'scatterChart',
  area:    'areaChart',
  radar:   'radarChart',
  bubble:  'bubbleChart',
};

/**
 * Build the XML for a single chart.
 * @param {import('../interfaces').IChartConfig} chart
 * @param {number} chartId
 * @param {string} sheetName - for data ranges
 * @returns {string}
 */
function buildChartXml(chart, chartId, sheetName) {
  const tag  = CHART_TAG[chart.type] || 'lineChart';
  const isBar = chart.type === 'bar' || chart.type === 'column';

  let plotAreaContent = '';

  // ── Series ────────────────────────────────────────────────────────────────
  const seriesXml = (chart.series || []).map((s, idx) => {
    let serXml = el('c:idx', { val: idx }) + el('c:order', { val: idx });

    // Series name — use strRef for range references, strLit for literal values
    if (s.name || s.nameRange) {
      let tx;
      if (s.nameRange) {
        tx = el('c:strRef', {}, el('c:f', {}, _formatSheetRef(sheetName, s.nameRange)));
      } else {
        // Literal string — use c:strLit with a point
        tx = el('c:strLit', {},
          el('c:ptCount', { val: 1 }) +
          el('c:pt', { idx: 0 }, el('c:v', {}, escapeXml(s.name || '')))
        );
      }
      serXml += el('c:tx', {}, tx);
    }

    // Categories
    if (s.categoriesRange) {
      serXml += el('c:cat', {}, el('c:numRef', {}, el('c:f', {}, _formatSheetRef(sheetName, s.categoriesRange))));
    }

    // Values
    if (s.valuesRange) {
      serXml += el('c:val', {}, el('c:numRef', {}, el('c:f', {}, _formatSheetRef(sheetName, s.valuesRange))));
    }

    return el('c:ser', {}, serXml);
  }).join('');

  // ── Chart-specific attributes ─────────────────────────────────────────────
  let chartSpecAttr = {};
  if (isBar)  chartSpecAttr = { barDir: chart.type === 'column' ? 'col' : 'bar', grouping: 'clustered' };
  if (chart.type === 'line') chartSpecAttr = { grouping: 'standard' };
  if (chart.type === 'doughnut') chartSpecAttr = { holeSize: 50 };

  const dataLabels = chart.showDataLabels
    ? el('c:dLbls', {}, el('c:showLegendKey', { val: 0 }) + el('c:showVal', { val: 1 }) + el('c:showCatName', { val: 0 }) + el('c:showSerName', { val: 0 }) + el('c:showPercent', { val: 0 }) + el('c:showBubbleSize', { val: 0 }))
    : el('c:dLbls', {}, el('c:showLegendKey', { val: 0 }) + el('c:showVal', { val: 0 }) + el('c:showCatName', { val: 0 }) + el('c:showSerName', { val: 0 }) + el('c:showPercent', { val: 0 }) + el('c:showBubbleSize', { val: 0 }));

  plotAreaContent = el(`c:${tag}`, chartSpecAttr, seriesXml + dataLabels);

  // Axes (not for pie/doughnut)
  if (!['pie', 'doughnut'].includes(chart.type)) {
    plotAreaContent += el('c:catAx', {},
      el('c:axId', { val: 1 }) + el('c:scaling', {}, el('c:orientation', { val: 'minMax' })) +
      el('c:delete', { val: 0 }) + el('c:axPos', { val: 'b' }) + el('c:crossAx', { val: 2 })
    );
    plotAreaContent += el('c:valAx', {},
      el('c:axId', { val: 2 }) + el('c:scaling', {}, el('c:orientation', { val: 'minMax' })) +
      el('c:delete', { val: 0 }) + el('c:axPos', { val: 'l' }) + el('c:crossAx', { val: 1 })
    );
  }

  // Title — namespace is already declared on the root element, no need for inline xmlns
  const titleXml = chart.title
    ? el('c:title', {},
        el('c:tx', {},
          el('c:rich', {},
            el('a:bodyPr', {}) +
            el('a:lstStyle', {}) +
            el('a:p', {}, el('a:r', {}, el('a:t', {}, escapeXml(chart.title))))
          )
        ) + el('c:overlay', { val: 0 })
      )
    : '';

  const legend = (chart.legend !== false)
    ? el('c:legend', {}, el('c:legendPos', { val: 'b' }) + el('c:overlay', { val: 0 }))
    : '';

  const chartXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${DML}" xmlns:r="${R_NS}">
  <c:date1904 val="0"/>
  <c:lang val="en-US"/>
  <c:roundedCorners val="0"/>
  <c:chart>
    ${titleXml}
    <c:autoTitleDeleted val="${chart.title ? 0 : 1}"/>
    <c:plotArea>${plotAreaContent}</c:plotArea>
    ${legend}
    <c:plotVisOnly val="1"/>
    <c:dispBlanksAs val="gap"/>
    <c:showDLblsOverMax val="0"/>
  </c:chart>
</c:chartSpace>`;

  return chartXml;
}

/**
 * Format and XML-escape an Excel sheet range reference for chart formulas.
 * @param {string} sheetName
 * @param {{startRow:number, startCol:number, endRow:number, endCol:number}} range
 * @returns {string}
 */
function _formatSheetRef(sheetName, range) {
  const safeSheet = String(sheetName).replace(/'/g, "''");
  const addr = encodeRange(range.startRow, range.startCol, range.endRow, range.endCol);
  return escapeXml(`'${safeSheet}'!${addr}`);
}

/**
 * Coerce a coordinate/dimension to a non-negative integer to prevent XML injection.
 * @param {*} val
 * @param {number} fallback
 * @returns {number}
 */
function _safeInt(val, fallback) {
  const n = Number(val);
  if (!Number.isFinite(n) || n < 0) return fallback;
  return Math.trunc(n);
}

/**
 * Build xl/drawings/drawingN.xml with anchors for charts and/or images.
 * @param {Array<{type:'chart'|'image', relId:string, pos:{row:number,col:number,rowSpan:number,colSpan:number}}>} items
 * @returns {string}
 */
function buildDrawingXml(items) {
  const anchors = items.map(item => {
    const pos     = item.pos || {};
    const col     = _safeInt(pos.col, 0);
    const row     = _safeInt(pos.row, 0);
    const colSpan = _safeInt(pos.colSpan, 8) || 8;
    const rowSpan = _safeInt(pos.rowSpan, 15) || 15;
    const itemId  = _safeInt(item.id, 1);
    const relId   = escapeXml(String(item.relId || ''));

    const from = `<xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`;
    const to   = `<xdr:to><xdr:col>${col + colSpan}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + rowSpan}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`;

    let graphic;
    if (item.type === 'chart') {
      graphic = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${itemId}" name="Chart ${itemId}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${relId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
    } else {
      graphic = `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${itemId}" name="Image ${itemId}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;
    }

    return `<xdr:twoCellAnchor editAs="oneCell">${from}${to}${graphic}<xdr:clientData/></xdr:twoCellAnchor>`;
  }).join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${DML}" xmlns:r="${R_NS}">
${anchors}
</xdr:wsDr>`;
}

module.exports = { buildChartXml, buildDrawingXml };
