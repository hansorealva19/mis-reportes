/* Generador de Excel (.xlsx) propio.
   Escribe el archivo con la misma estructura que usa Excel, para que las alturas de fila
   y el logo se vean igual que en los formatos originales. Usa JSZip solo para comprimir. */
(function () {
  'use strict';

  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const colLetra = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const colNumero = s => s.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
  const parseRef = ref => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return { c: colNumero(m[1]), r: +m[2] }; };
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NSPR = 'http://schemas.openxmlformats.org/package/2006/relationships';

  function serialFecha(d) { // Date UTC -> número de serie de Excel
    return (Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()) - Date.UTC(1899, 11, 30)) / 86400000;
  }

  class Celda { constructor() { this.value = null; this.font = null; this.alignment = null; this.fill = null; this.border = null; this.numFmt = null; } }

  class Hoja {
    constructor(libro, nombre, opts = {}) {
      this.libro = libro; this.name = nombre;
      this.celdas = new Map(); this.anchos = {}; this.altos = {}; this.combinadas = [];
      this.imagenes = [];
      this.pageSetup = Object.assign({ paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1,
        margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 } }, opts.pageSetup || {});
      this.properties = Object.assign({ defaultRowHeight: 15 }, opts.properties || {});
      this.mostrarCuadricula = !(opts.views && opts.views[0] && opts.views[0].showGridLines === false);
    }
    getCell(a, b) {
      let r, c;
      if (typeof a === 'string') ({ r, c } = parseRef(a)); else { r = a; c = b; }
      const k = r + ',' + c;
      if (!this.celdas.has(k)) this.celdas.set(k, new Celda());
      return this.celdas.get(k);
    }
    getColumn(i) { const h = this; return { set width(w) { h.anchos[i] = w; } }; }
    getRow(r) { const h = this; return { set height(v) { h.altos[r] = v; } }; }
    mergeCells(ref) { this.combinadas.push(ref); }
    // posición en columna/fila (base 0) y tamaño en píxeles
    addImage(id, o) { this.imagenes.push({ id, col: o.col || 0, row: o.row || 0, width: o.width, height: o.height }); }
  }

  class Libro {
    constructor() { this.hojas = []; this.medios = []; }
    addWorksheet(nombre, opts) { const h = new Hoja(this, nombre, opts); this.hojas.push(h); return h; }
    addImage({ base64, extension = 'png' }) {
      const datos = base64.includes(',') ? base64.split(',')[1] : base64;
      this.medios.push({ datos, extension });
      return this.medios.length - 1;
    }

    _estilos() {
      const fuentes = ['<font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>'];
      const rellenos = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
      const bordes = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
      const formatos = []; // {id, code}
      const xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
      const idx = (lista, xml) => { let i = lista.indexOf(xml); if (i < 0) { lista.push(xml); i = lista.length - 1; } return i; };
      const mapaXf = new Map();
      const lado = (n, b) => b && b.style ? `<${n} style="${b.style}"><color rgb="${(b.color && b.color.argb) || 'FF000000'}"/></${n}>` : `<${n}/>`;
      this._xfDe = celda => {
        if (!celda.font && !celda.fill && !celda.border && !celda.alignment && !celda.numFmt) return 0;
        let fontId = 0, fillId = 0, borderId = 0, numFmtId = 0;
        if (celda.font) {
          const f = celda.font;
          fontId = idx(fuentes, `<font>${f.bold ? '<b/>' : ''}${f.italic ? '<i/>' : ''}<sz val="${f.size || 11}"/><color rgb="FF000000"/><name val="${esc(f.name || 'Calibri')}"/><family val="2"/></font>`);
        }
        if (celda.fill && celda.fill.fgColor) fillId = idx(rellenos, `<fill><patternFill patternType="solid"><fgColor rgb="${celda.fill.fgColor.argb}"/><bgColor indexed="64"/></patternFill></fill>`);
        if (celda.border) { const b = celda.border; borderId = idx(bordes, `<border>${lado('left', b.left)}${lado('right', b.right)}${lado('top', b.top)}${lado('bottom', b.bottom)}<diagonal/></border>`); }
        if (celda.numFmt) {
          let f = formatos.find(x => x.code === celda.numFmt);
          if (!f) { f = { id: 164 + formatos.length, code: celda.numFmt }; formatos.push(f); }
          numFmtId = f.id;
        }
        let al = '';
        if (celda.alignment) {
          const a = celda.alignment;
          const v = a.vertical === 'middle' ? 'center' : a.vertical;
          al = `<alignment${a.horizontal ? ` horizontal="${a.horizontal}"` : ''}${v ? ` vertical="${v}"` : ''}${a.wrapText ? ' wrapText="1"' : ''}/>`;
        }
        const xf = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"` +
          `${numFmtId ? ' applyNumberFormat="1"' : ''}${fontId ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}${borderId ? ' applyBorder="1"' : ''}${al ? ' applyAlignment="1">' + al + '</xf>' : '/>'}`;
        if (!mapaXf.has(xf)) { xfs.push(xf); mapaXf.set(xf, xfs.length - 1); }
        return mapaXf.get(xf);
      };
      return () => XML + `<styleSheet xmlns="${NS}">` +
        (formatos.length ? `<numFmts count="${formatos.length}">${formatos.map(f => `<numFmt numFmtId="${f.id}" formatCode="${esc(f.code)}"/>`).join('')}</numFmts>` : '') +
        `<fonts count="${fuentes.length}">${fuentes.join('')}</fonts>` +
        `<fills count="${rellenos.length}">${rellenos.join('')}</fills>` +
        `<borders count="${bordes.length}">${bordes.join('')}</borders>` +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>` +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/></styleSheet>';
    }

    _hojaXml(h, n, conDibujo) {
      const filas = new Map();
      let maxR = 1, maxC = 1;
      for (const [k, celda] of h.celdas) {
        const [r, c] = k.split(',').map(Number);
        if (!filas.has(r)) filas.set(r, []);
        filas.get(r).push([c, celda]);
        maxR = Math.max(maxR, r); maxC = Math.max(maxC, c);
      }
      Object.keys(h.altos).forEach(r => { r = +r; if (!filas.has(r)) filas.set(r, []); maxR = Math.max(maxR, r); });
      let datos = '';
      [...filas.keys()].sort((a, b) => a - b).forEach(r => {
        const alto = h.altos[r];
        datos += `<row r="${r}"${alto != null ? ` ht="${alto}" customHeight="1"` : ''}>`;
        filas.get(r).sort((a, b) => a[0] - b[0]).forEach(([c, celda]) => {
          const ref = colLetra(c) + r, s = this._xfDe(celda);
          const st = s ? ` s="${s}"` : '';
          let v = celda.value;
          if (v instanceof Date) v = serialFecha(v);
          if (v == null || v === '') datos += `<c r="${ref}"${st}/>`;
          else if (typeof v === 'number') datos += `<c r="${ref}"${st}><v>${v}</v></c>`;
          else datos += `<c r="${ref}"${st} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
        });
        datos += '</row>';
      });
      const cols = Object.keys(h.anchos).map(Number).sort((a, b) => a - b)
        .map(i => `<col min="${i}" max="${i}" width="${h.anchos[i]}" customWidth="1"/>`).join('');
      const ps = h.pageSetup, m = ps.margins;
      return XML + `<worksheet xmlns="${NS}" xmlns:r="${NSR}">` +
        `<sheetPr><pageSetUpPr fitToPage="${ps.fitToPage ? 1 : 0}"/></sheetPr>` +
        `<dimension ref="A1:${colLetra(maxC)}${maxR}"/>` +
        `<sheetViews><sheetView${h.mostrarCuadricula ? '' : ' showGridLines="0"'}${n === 0 ? ' tabSelected="1"' : ''} workbookViewId="0"/></sheetViews>` +
        `<sheetFormatPr baseColWidth="10" defaultRowHeight="${h.properties.defaultRowHeight || 15}"/>` +
        (cols ? `<cols>${cols}</cols>` : '') +
        `<sheetData>${datos}</sheetData>` +
        (h.combinadas.length ? `<mergeCells count="${h.combinadas.length}">${h.combinadas.map(x => `<mergeCell ref="${x}"/>`).join('')}</mergeCells>` : '') +
        (ps.horizontalCentered ? '<printOptions horizontalCentered="1"/>' : '') +
        `<pageMargins left="${m.left}" right="${m.right}" top="${m.top}" bottom="${m.bottom}" header="${m.header}" footer="${m.footer}"/>` +
        `<pageSetup paperSize="${ps.paperSize}" orientation="${ps.orientation}"${ps.fitToPage ? ` fitToWidth="${ps.fitToWidth}" fitToHeight="${ps.fitToHeight}"` : ''}/>` +
        (conDibujo ? '<drawing r:id="rId1"/>' : '') +
        '</worksheet>';
    }

    _dibujoXml(h) {
      const anclas = h.imagenes.map((im, i) => `<xdr:oneCellAnchor><xdr:from><xdr:col>${im.col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${im.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
        `<xdr:ext cx="${Math.round(im.width * 9525)}" cy="${Math.round(im.height * 9525)}"/>` +
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${i + 2}" name="Imagen ${i + 1}" descr="Logo"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
        `<xdr:blipFill><a:blip xmlns:r="${NSR}" r:embed="rId${i + 1}" cstate="print"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
        '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>').join('');
      return XML + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' + anclas + '</xdr:wsDr>';
    }

    async writeBuffer() {
      const zip = new JSZip();
      const estilos = this._estilos();
      const ct = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>', '<Default Extension="png" ContentType="image/png"/>',
        '<Default Extension="jpeg" ContentType="image/jpeg"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'];
      const relsLibro = [];
      let nDibujo = 0;
      const nombres = [];
      this.hojas.forEach((h, i) => {
        const n = i + 1;
        const conDibujo = h.imagenes.length > 0;
        zip.file(`xl/worksheets/sheet${n}.xml`, this._hojaXml(h, i, conDibujo));
        ct.push(`<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
        relsLibro.push(`<Relationship Id="rId${n}" Type="${NSR}/worksheet" Target="worksheets/sheet${n}.xml"/>`);
        nombres.push(h.name);
        if (conDibujo) {
          nDibujo++;
          zip.file(`xl/worksheets/_rels/sheet${n}.xml.rels`, XML + `<Relationships xmlns="${NSPR}"><Relationship Id="rId1" Type="${NSR}/drawing" Target="../drawings/drawing${nDibujo}.xml"/></Relationships>`);
          zip.file(`xl/drawings/drawing${nDibujo}.xml`, this._dibujoXml(h));
          zip.file(`xl/drawings/_rels/drawing${nDibujo}.xml.rels`, XML + `<Relationships xmlns="${NSPR}">` +
            h.imagenes.map((im, j) => `<Relationship Id="rId${j + 1}" Type="${NSR}/image" Target="../media/image${im.id + 1}.${this.medios[im.id].extension}"/>`).join('') + '</Relationships>');
          ct.push(`<Override PartName="/xl/drawings/drawing${nDibujo}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
        }
      });
      this.medios.forEach((m, i) => zip.file(`xl/media/image${i + 1}.${m.extension}`, m.datos, { base64: true }));
      const nh = this.hojas.length;
      relsLibro.push(`<Relationship Id="rId${nh + 1}" Type="${NSR}/styles" Target="styles.xml"/>`);
      const areas = this.hojas.map((h, i) => h.pageSetup.printArea
        ? `<definedName name="_xlnm.Print_Area" localSheetId="${i}">'${esc(h.name.replace(/'/g, "''"))}'!${h.pageSetup.printArea.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}</definedName>` : '').join('');
      zip.file('xl/workbook.xml', XML + `<workbook xmlns="${NS}" xmlns:r="${NSR}"><workbookPr/><bookViews><workbookView activeTab="0"/></bookViews><sheets>` +
        this.hojas.map((h, i) => `<sheet name="${esc(h.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') + '</sheets>' +
        (areas ? `<definedNames>${areas}</definedNames>` : '') + '<calcPr calcId="191029"/></workbook>');
      zip.file('xl/_rels/workbook.xml.rels', XML + `<Relationships xmlns="${NSPR}">${relsLibro.join('')}</Relationships>`);
      zip.file('xl/styles.xml', estilos());
      zip.file('_rels/.rels', XML + `<Relationships xmlns="${NSPR}"><Relationship Id="rId1" Type="${NSR}/officeDocument" Target="xl/workbook.xml"/>` +
        `<Relationship Id="rId2" Type="${NSPR}/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="${NSR}/extended-properties" Target="docProps/app.xml"/></Relationships>`);
      const ahora = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
      zip.file('docProps/core.xml', XML + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
        `<dc:creator>Mis reportes</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${ahora}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${ahora}</dcterms:modified></cp:coreProperties>`);
      zip.file('docProps/app.xml', XML + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>');
      zip.file('[Content_Types].xml', XML + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${ct.join('')}</Types>`);
      return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
    }
  }

  window.XLSXLite = { Libro };
})();
