/* Vista para imprimir o guardar como PDF desde el celular, con el mismo diseño del Excel */
(function () {
  'use strict';
  const C = window.Core;
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const px = ch => Math.round(ch * 7 + 5);
  const fmtHora = t => t || '';

  function hojaAsistencia(y, m) {
    const p = C.estado.perfil;
    const cols = [6, 14, 13, 13, 28, 13, 28, 46].map(px);
    const ancho = cols.reduce((a, b) => a + b, 0);
    const n = C.diasDelMes(y, m);
    let filas = '';
    for (let d = 1; d <= n; d++) {
      const f = new Date(y, m, d), s = C.iso(f), dia = C.diaAsistencia(s);
      const horas = C.TIPOS[dia.tipo] ? C.TIPOS[dia.tipo].horas : true;
      const obs = C.obsAsistencia(s);
      const alto = C.altoFila([[obs, 62]], 30);
      filas += `<tr style="height:${alto}pt"><td>${d}</td><td>${C.DIAS[f.getDay()]}</td><td>${C.pad(d)}/${C.pad(m + 1)}/${y}</td>
        <td>${horas ? fmtHora(dia.entrada) : ''}</td><td></td><td>${horas ? fmtHora(dia.salida) : ''}</td><td></td>
        <td class="obs">${esc(obs).replace(/\n/g, '<br>')}</td></tr>`;
    }
    const altoTotal = 3 * 20.1 + 14.25 + 20.1 + 54 + 30 + n * 30 + 8 * 14.25;
    const zoom = Math.min(523 / (ancho * 0.75), 770 / altoTotal);
    return `<section class="hoja vertical" style="zoom:${zoom.toFixed(3)}"><div class="asis" style="width:${ancho}px">
      <div class="cab"><img src="${window.LOGO_MP}" alt="" style="width:250px;height:80px">
        <div class="titulos" style="left:${cols[0] + cols[1] + cols[2]}px"><div>PRESIDENCIA DE LA JUNTA DE FISCALES</div><div>PROVINCIALES DE LIMA CENTRO</div><div>AÑO ${y}</div></div></div>
      <table><colgroup>${cols.map(w => `<col style="width:${w}px">`).join('')}</colgroup>
        <tr style="height:20.1pt"><td colspan="8" class="gris b t12">REPORTE DE ASISTENCIA</td></tr>
        <tr style="height:18pt"><td colspan="3" class="b izq">APELLIDOS Y NOMBRES</td><td colspan="4" class="izq">${esc(p.nombreAsistencia)}</td><td></td></tr>
        <tr style="height:18pt"><td colspan="3" class="b izq">CARGO:</td><td colspan="4" class="izq">${esc(p.cargoAsistencia)}</td><td></td></tr>
        <tr style="height:18pt"><td colspan="3" class="b izq">DEPENDENCIA:</td><td colspan="4" class="izq">${esc(p.dependencia)}</td><td class="b">${C.MESES3[m]}-${String(y).slice(2)}</td></tr>
        <tr style="height:30pt" class="enc"><td>N°</td><td>DÍA</td><td>FECHA</td><td>H.INGRESO</td><td>FIRMA</td><td>H.SALIDA</td><td>FIRMA</td><td>LCGH, RES. VACACIONES, LSGH, OTROS, OBSERVACIONES</td></tr>
        ${filas}
      </table>
      <div class="firma" style="margin-left:${cols[0] + cols[1] + cols[2]}px;width:${cols[3] + cols[4] + cols[5] + cols[6]}px">V° B° JEFE INMEDIATO</div>
    </div></section>`;
  }

  function hojaAnexo(semana) {
    const p = C.estado.perfil;
    const filas = C.filasSemanaFinal(semana);
    const cols = [5, 50, 4.43, 4.43, 4.43, 4.43, 4.43, 4.43, 4.43, 10, 14, 12, 12, 11, 42].map(px);
    const ancho = cols.reduce((a, b) => a + b, 0);
    const datos = [['ÓRGANO / FISCALÍA:', p.organo], ['UNIDAD ORGÁNICA / DESPACHO:', p.despacho],
      ['NOMBRE Y APELLIDO DEL COLABORADOR', p.nombreAnexo], ['CARGO O FUNCIÓN:', p.cargoAnexo], ['Semana del', C.textoSemana(semana, filas)]];
    let cuerpo = '';
    filas.forEach((f, k) => {
      const t = (f.desc || '').trim();
      let xs = '';
      for (let j = 0; j < 7; j++) xs += `<td>${t && f.marca && j === k ? 'X' : ''}</td>`;
      const tiempo = k === 0 ? `<td rowspan="7" class="b">${C.hayTrabajo(filas) ? 8 : ''}</td>` : '';
      cuerpo += `<tr style="height:${t ? C.altoFila([[f.desc, 66], [f.obs, 56]], 45.95) : 45.95}pt"><td>${k + 1}</td><td class="izq p8">${esc(t)}</td>${xs}${tiempo}
        <td>${t ? esc(f.ind) : ''}</td><td>${t ? esc(f.cant) : ''}</td><td>${t ? esc(f.poi) : ''}</td><td>${t ? esc(f.prio) : ''}</td><td class="izq p8">${t ? esc(f.obs) : ''}</td></tr>`;
    });
    const zoom = Math.min(784 / (ancho * 0.75), 523 / 650);
    return `<section class="hoja horizontal" style="zoom:${zoom.toFixed(3)}"><div class="anexo" style="width:${ancho}px">
      <div class="t10" style="height:14.25pt"></div>
      <div class="b t10 c">ANEXO N° 4</div><div class="b t10 c">INFORME DE PRODUCTIVIDAD SEMANAL</div>
      <div style="height:14.25pt"></div>
      <table class="datos"><colgroup>${cols.slice(0, 14).map(w => `<col style="width:${w}px">`).join('')}</colgroup>
        ${datos.map(([a, b]) => `<tr style="height:15pt"><td colspan="2" class="gris b izq">${a}</td><td colspan="12" class="b">${esc(b)}</td></tr>`).join('')}
      </table>
      <div class="leyenda" style="margin-left:${cols.slice(0, 13).reduce((a, b) => a + b, 0)}px">A=alta, B=media, C=baja</div>
      <table><colgroup>${cols.map(w => `<col style="width:${w}px">`).join('')}</colgroup>
        <tr class="enc" style="height:21.95pt"><td rowspan="3">N°</td><td rowspan="3">DESCRIPCIÓN DE LA TAREA DESARROLLADA</td>
          <td colspan="7" rowspan="2">SEMANA (marque X en el día correspondiente a la tarea)</td><td rowspan="2">TIEMPO EMPLEADO EN LA TAREA</td>
          <td rowspan="3">INDICADOR</td><td rowspan="2">CANTIDAD</td><td rowspan="2">N° SECCIÓN-POI 2020</td><td rowspan="3">PRIORIDAD DE ATENCIÓN</td>
          <td rowspan="3">CIRCUNSTANCIAS QUE FAVORECIERON O IMPIDIERON EL LOGRO DE LA TAREA DESARROLLADA U OTRAS OBSERVACIONES</td></tr>
        <tr class="enc" style="height:21.95pt"></tr>
        <tr class="enc" style="height:24pt">${C.DIAS_CORTO.map(d => `<td>${d}</td>`).join('')}<td>MIN/HRS</td><td class="nb p8">(de acuerdo al indicador)</td><td class="nb p8">(cuando sea aplicable)</td></tr>
        ${cuerpo}
      </table>
      <table class="vb" style="margin-left:${cols[0]}px;width:${cols[1]}px"><tr style="height:24pt"><td class="gris b">V°B° del responsable del Despacho/Órgano/Unidad Orgánica</td></tr><tr style="height:57pt"><td></td></tr></table>
    </div></section>`;
  }

  function mostrar(html, orientacion) {
    let estilo = document.getElementById('estilo-pagina');
    if (!estilo) { estilo = document.createElement('style'); estilo.id = 'estilo-pagina'; document.head.appendChild(estilo); }
    estilo.textContent = `@page { size: A4 ${orientacion}; margin: ${orientacion === 'portrait' ? '12.7mm' : '12.7mm 10.2mm'}; }`;
    const zona = document.getElementById('zona-impresion');
    zona.innerHTML = html;
    const imgs = [...zona.querySelectorAll('img')];
    Promise.all(imgs.map(i => i.complete ? 1 : new Promise(r => { i.onload = i.onerror = r; })))
      .then(() => setTimeout(() => window.print(), 150));
  }

  // Hojas verticales (asistencia) y horizontales (Anexo 4) en una sola impresión
  function mostrarMixto(html) {
    let estilo = document.getElementById('estilo-pagina');
    if (!estilo) { estilo = document.createElement('style'); estilo.id = 'estilo-pagina'; document.head.appendChild(estilo); }
    estilo.textContent = `@page vertical { size: A4 portrait; margin: 12.7mm; }
      @page horizontal { size: A4 landscape; margin: 12.7mm 10.2mm; }
      @media print { .hoja.vertical { page: vertical; } .hoja.horizontal { page: horizontal; } }`;
    const zona = document.getElementById('zona-impresion');
    zona.innerHTML = html;
    const imgs = [...zona.querySelectorAll('img')];
    Promise.all(imgs.map(i => i.complete ? 1 : new Promise(r => { i.onload = i.onerror = r; })))
      .then(() => setTimeout(() => window.print(), 150));
  }

  window.Imprimir = {
    cierre: (y, m, semanas) => mostrarMixto(hojaAsistencia(y, m) + semanas.map(hojaAnexo).join('')),
    asistencia: meses => mostrar(meses.map(([y, m]) => hojaAsistencia(y, m)).join(''), 'portrait'),
    anexo: semanas => mostrar(semanas.map(hojaAnexo).join(''), 'landscape')
  };
})();
