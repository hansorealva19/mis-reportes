/* Genera los Excel con el mismo formato que los originales */
(function () {
  'use strict';
  const C = window.Core;

  const GRIS = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } };
  const FINO = { style: 'thin', color: { argb: 'FF000000' } };
  const CAJA = { top: FINO, left: FINO, bottom: FINO, right: FINO };
  const fuente = (size, bold) => ({ name: 'Arial', size, bold: !!bold });
  const centro = { horizontal: 'center', vertical: 'middle', wrapText: true };
  const izquierda = { horizontal: 'left', vertical: 'middle', wrapText: true };

  // El logo va dentro de js/logo.js (no necesita descargarse), así funciona aunque se abra el archivo directamente
  async function cargarLogo() { return window.LOGO_MP; }

  const letra = n => String.fromCharCode(64 + n);
  function cajaRango(ws, r1, c1, r2, c2) {
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) ws.getCell(r, c).border = CAJA;
  }
  function poner(ws, ref, valor, opts = {}) {
    const [a] = ref.split(':');
    if (ref.includes(':')) ws.mergeCells(ref);
    const c = ws.getCell(a);
    c.value = valor === '' ? null : valor;
    c.font = fuente(opts.size || 9, opts.bold);
    c.alignment = opts.align || centro;
    if (opts.fill) c.fill = GRIS;
    if (opts.numFmt) c.numFmt = opts.numFmt;
    if (opts.borde !== false) {
      const m = ref.match(/^([A-Z])(\d+)(?::([A-Z])(\d+))?$/);
      const c1 = m[1].charCodeAt(0) - 64, r1 = +m[2];
      const c2 = m[3] ? m[3].charCodeAt(0) - 64 : c1, r2 = m[4] ? +m[4] : r1;
      for (let r = r1; r <= r2; r++) for (let cc = c1; cc <= c2; cc++) {
        const x = ws.getCell(r, cc);
        x.border = CAJA;
        if (opts.fill) x.fill = GRIS;
      }
    }
    return c;
  }

  const fraccionHora = t => { if (!t) return null; const [h, m] = t.split(':').map(Number); return (h * 60 + m) / 1440; };
  const fechaExcel = d => new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));

  /* ---------------- Reporte de asistencia (una hoja por mes) ---------------- */
  function hojaAsistencia(wb, y, m, logoId, nombreHoja) {
    const p = C.estado.perfil;
    const ws = wb.addWorksheet(nombreHoja || `${C.MESES3[m]} ${y}`, {
      pageSetup: {
        paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1,
        margins: { left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, header: 0.5, footer: 0.5 }
      },
      views: [{ showGridLines: true }],
      properties: { defaultRowHeight: 14.25, dyDescent: 0.25 }
    });
    [6, 14, 13, 13, 28, 13, 28, 46].forEach((w, i) => { ws.getColumn(i + 1).width = w; });

    ['PRESIDENCIA DE LA JUNTA DE FISCALES', 'PROVINCIALES DE LIMA CENTRO', `AÑO ${y}`].forEach((t, i) => {
      poner(ws, `D${i + 1}:H${i + 1}`, t, { size: 12, bold: true, borde: false });
      ws.getRow(i + 1).height = 20.1;
    });
    if (logoId != null) ws.addImage(logoId, { col: 0, row: 0, width: 250, height: 80 }); // igual que el formato original

    poner(ws, 'A5:H5', 'REPORTE DE ASISTENCIA', { size: 12, bold: true, fill: true });
    ws.getRow(5).height = 20.1;
    const datos = [['APELLIDOS Y NOMBRES', p.nombreAsistencia], ['CARGO:', p.cargoAsistencia], ['DEPENDENCIA:', p.dependencia]];
    datos.forEach(([k, v], i) => {
      const r = 6 + i;
      poner(ws, `A${r}:C${r}`, k, { size: 10, bold: true, align: izquierda });
      poner(ws, `D${r}:G${r}`, v, { size: 10, align: izquierda });
      poner(ws, `H${r}`, i === 2 ? `${C.MESES3[m]}-${String(y).slice(2)}` : null, { size: 10, bold: true });
      ws.getRow(r).height = 18;
    });
    ['N°', 'DÍA', 'FECHA', 'H.INGRESO', 'FIRMA', 'H.SALIDA', 'FIRMA', 'LCGH, RES. VACACIONES, LSGH, OTROS, OBSERVACIONES']
      .forEach((t, i) => poner(ws, `${letra(i + 1)}9`, t, { size: 9, bold: true, fill: true }));
    ws.getRow(9).height = 30;

    const n = C.diasDelMes(y, m);
    for (let d = 1; d <= n; d++) {
      const r = 9 + d;
      const fecha = new Date(y, m, d);
      const s = C.iso(fecha);
      const dia = C.diaAsistencia(s);
      const conHoras = C.TIPOS[dia.tipo] ? C.TIPOS[dia.tipo].horas : true;
      const obs = C.obsAsistencia(s);
      poner(ws, `A${r}`, d, { size: 10 });
      poner(ws, `B${r}`, C.DIAS[fecha.getDay()], { size: 10 });
      poner(ws, `C${r}`, fechaExcel(fecha), { size: 10, numFmt: 'dd/mm/yyyy' });
      poner(ws, `D${r}`, conHoras ? fraccionHora(dia.entrada) : null, { size: 10, numFmt: 'hh:mm' });
      poner(ws, `E${r}`, null, { size: 10 });
      poner(ws, `F${r}`, conHoras ? fraccionHora(dia.salida) : null, { size: 10, numFmt: 'hh:mm' });
      poner(ws, `G${r}`, null, { size: 10 });
      poner(ws, `H${r}`, obs || null, { size: 8, align: izquierda });
      ws.getRow(r).height = C.altoFila([[obs, 62]], 30);
    }
    const linea = 9 + n + 7;
    ws.mergeCells(`D${linea}:G${linea}`);
    for (let c = 4; c <= 7; c++) ws.getCell(linea, c).border = { top: { style: 'medium', color: { argb: 'FF000000' } } };
    poner(ws, `D${linea + 1}:G${linea + 1}`, 'V° B° JEFE INMEDIATO', { size: 9, bold: true, borde: false });
    ws.pageSetup.printArea = `A1:H${linea + 1}`;
    return ws;
  }

  /* ---------------- Anexo 4 (una hoja por semana) ---------------- */
  function hojaAnexo(wb, semana, nombreHoja) {
    const p = C.estado.perfil;
    const filas = C.filasSemanaFinal(semana);
    const ws = wb.addWorksheet(nombreHoja, {
      pageSetup: {
        paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1,
        horizontalCentered: true,
        margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 }
      },
      properties: { defaultRowHeight: 14.25, dyDescent: 0.25 }
    });
    ws.properties.defaultRowHeight = 15;
    ws.properties.dyDescent = 0.25; // evita que Excel encoja las filas
    [5, 50, 4.43, 4.43, 4.43, 4.43, 4.43, 4.43, 4.43, 10, 14, 12, 12, 11, 42]
      .forEach((w, i) => { ws.getColumn(i + 1).width = w; });

    poner(ws, 'A2:O2', 'ANEXO N° 4', { size: 10, bold: true, borde: false });
    poner(ws, 'A3:O3', 'INFORME DE PRODUCTIVIDAD SEMANAL', { size: 10, bold: true, borde: false });
    const datos = [['ÓRGANO / FISCALÍA:', p.organo], ['UNIDAD ORGÁNICA / DESPACHO:', p.despacho],
      ['NOMBRE Y APELLIDO DEL COLABORADOR', p.nombreAnexo], ['CARGO O FUNCIÓN:', p.cargoAnexo],
      ['Semana del', C.textoSemana(semana, filas)]];
    datos.forEach(([k, v], i) => {
      const r = 5 + i;
      poner(ws, `A${r}:B${r}`, k, { size: 9, bold: true, fill: true, align: izquierda });
      poner(ws, `C${r}:N${r}`, v, { size: 9, bold: true });
      ws.getRow(r).height = 15;
    });
    poner(ws, 'N10:O10', 'A=alta, B=media, C=baja', { size: 8, bold: true, borde: false, align: { horizontal: 'left' } });

    const h = { size: 9, bold: true, fill: true };
    poner(ws, 'A11:A13', 'N°', h);
    poner(ws, 'B11:B13', 'DESCRIPCIÓN DE LA TAREA DESARROLLADA', h);
    poner(ws, 'C11:I12', 'SEMANA (marque X en el día correspondiente a la tarea)', h);
    C.DIAS_CORTO.forEach((d, i) => poner(ws, `${letra(3 + i)}13`, d, h));
    poner(ws, 'J11:J12', 'TIEMPO EMPLEADO EN LA TAREA', h);
    poner(ws, 'J13', 'MIN/HRS', h);
    poner(ws, 'K11:K13', 'INDICADOR', h);
    poner(ws, 'L11:L12', 'CANTIDAD', h);
    poner(ws, 'L13', '(de acuerdo al indicador)', { size: 8, fill: true });
    poner(ws, 'M11:M12', 'N° SECCIÓN-POI 2020', h);
    poner(ws, 'M13', '(cuando sea aplicable)', { size: 8, fill: true });
    poner(ws, 'N11:N13', 'PRIORIDAD DE ATENCIÓN', h);
    poner(ws, 'O11:O13', 'CIRCUNSTANCIAS QUE FAVORECIERON O IMPIDIERON EL LOGRO DE LA TAREA DESARROLLADA U OTRAS OBSERVACIONES', h);
    ws.getRow(11).height = 21.95; ws.getRow(12).height = 21.95; ws.getRow(13).height = 24;

    const num = v => (v === '' || v == null) ? null : (isNaN(Number(v)) ? String(v) : Number(v));
    filas.forEach((f, k) => {
      const r = 14 + k;
      const tiene = (f.desc || '').trim();
      poner(ws, `A${r}`, k + 1, { size: 9 });
      poner(ws, `B${r}`, tiene ? f.desc.trim() : null, { size: 8, align: izquierda });
      for (let j = 0; j < 7; j++) poner(ws, `${letra(3 + j)}${r}`, (tiene && f.marca && j === k) ? 'X' : null, { size: 9 });
      poner(ws, `K${r}`, tiene ? num(f.ind) : null, { size: 9 });
      poner(ws, `L${r}`, tiene ? num(f.cant) : null, { size: 9 });
      poner(ws, `M${r}`, tiene ? (f.poi || null) : null, { size: 9 });
      poner(ws, `N${r}`, tiene ? (f.prio || null) : null, { size: 9 });
      poner(ws, `O${r}`, tiene ? (f.obs || null) : null, { size: 8, align: izquierda });
      ws.getRow(r).height = tiene ? C.altoFila([[f.desc, 66], [f.obs, 56]], 45.95) : 45.95;
    });
    poner(ws, 'J14:J20', C.hayTrabajo(filas) ? 8 : null, { size: 9, bold: true });

    poner(ws, 'B23', 'V°B° del responsable del Despacho/Órgano/Unidad Orgánica', { size: 9, bold: true, fill: true });
    ws.getRow(23).height = 24;
    poner(ws, 'B24:B27', null, { size: 9 });
    ws.pageSetup.printArea = 'A1:O27';
    return ws;
  }

  function nombreUnico(usados, base) {
    let n = base, i = 2;
    while (usados.has(n)) n = `${base} (${i++})`;
    usados.add(n);
    return n.slice(0, 31);
  }

  async function libroAsistencia(meses) { // meses: [[y,m],...]
    const wb = new XLSXLite.Libro();
    const logo = await cargarLogo();
    const logoId = wb.addImage({ base64: logo, extension: 'png' });
    const usados = new Set();
    meses.forEach(([y, m]) => hojaAsistencia(wb, y, m, logoId, nombreUnico(usados, `${C.MESES3[m]} ${y}`)));
    return wb;
  }

  async function libroAnexo(semanas) { // semanas: ['2026-11-09', ...]
    const wb = new XLSXLite.Libro();
    const usados = new Set();
    semanas.forEach(s => {
      const d = C.deIso(s);
      hojaAnexo(wb, s, nombreUnico(usados, `${C.pad(d.getDate())} ${C.MESES3[d.getMonth()]}`));
    });
    return wb;
  }

  async function descargar(wb, nombreArchivo) {
    const buf = await wb.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = nombreArchivo;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }

  // Cierre de mes: un solo libro con la asistencia del mes y el Anexo 4 de cada semana del mes
  async function libroCierre(y, m, semanas) {
    const wb = new XLSXLite.Libro();
    const logoId = wb.addImage({ base64: await cargarLogo(), extension: 'png' });
    const usados = new Set();
    hojaAsistencia(wb, y, m, logoId, nombreUnico(usados, `Asistencia ${C.MESES3[m]} ${y}`));
    semanas.forEach(s => {
      const d = C.deIso(s);
      hojaAnexo(wb, s, nombreUnico(usados, `Anexo ${C.pad(d.getDate())} ${C.MESES3[d.getMonth()]}`));
    });
    return wb;
  }

  // Enviar el Excel por WhatsApp, correo, etc. (menú de compartir del celular). Si no se puede, se descarga.
  async function compartir(wb, nombreArchivo) {
    const buf = await wb.writeBuffer();
    const archivo = new File([buf], nombreArchivo, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    if (navigator.canShare && navigator.canShare({ files: [archivo] })) {
      try { await navigator.share({ files: [archivo], title: nombreArchivo }); return 'compartido'; }
      catch (e) { if (e.name === 'AbortError') return 'cancelado'; }
    }
    const url = URL.createObjectURL(archivo);
    const a = document.createElement('a');
    a.href = url; a.download = nombreArchivo;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
    return 'descargado';
  }

  window.Excel = { libroAsistencia, libroAnexo, libroCierre, descargar, compartir, hojaAsistencia, hojaAnexo, cargarLogo };
})();
