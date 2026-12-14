/* Interfaz de la app */
(function () {
  'use strict';
  const C = window.Core;
  const VERSION_APP = '15 (14 dic)';
  C.cargar();
  const E = () => C.estado;
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const app = $('#app');

  /* ---------- utilidades de interfaz ---------- */
  function aviso(msg) {
    const t = $('#aviso');
    t.textContent = msg; t.classList.add('ver');
    clearTimeout(aviso._t); aviso._t = setTimeout(() => t.classList.remove('ver'), 2600);
  }
  function hoja(html, alMontar) {
    const fondo = document.createElement('div');
    fondo.className = 'fondo';
    fondo.innerHTML = `<div class="panel" role="dialog" aria-modal="true"><div class="agarre"></div>${html}</div>`;
    document.body.appendChild(fondo);
    document.body.classList.add('sin-scroll');
    const cerrar = () => { fondo.remove(); document.body.classList.remove('sin-scroll'); };
    fondo.addEventListener('click', e => { if (e.target === fondo) cerrar(); });
    $$('[data-cerrar]', fondo).forEach(b => b.addEventListener('click', cerrar));
    if (alMontar) alMontar($('.panel', fondo), cerrar);
    return cerrar;
  }
  function cabecera(titulo, atras = '#/') {
    return `<header class="barra"><a class="atras" href="${atras}" aria-label="Volver">‹</a><h1>${titulo}</h1>
      <a class="engranaje" href="#/ajustes" aria-label="Ajustes">⚙</a></header>`;
  }
  async function conCarga(boton, fn) {
    const txt = boton.innerHTML; boton.disabled = true; boton.innerHTML = 'Preparando…';
    try { await fn(); } catch (e) { console.error(e); alert('Ocurrió un problema: ' + e.message); }
    finally { boton.disabled = false; boton.innerHTML = txt; }
  }
  // Casillas "Trabajo remoto" / "Trabajo presencial": se marca una o ninguna
  const casillasMod = valor => `<div class="casillas-mod">${[['remoto', 'Trabajo remoto'], ['presencial', 'Trabajo presencial']]
    .map(([v, t]) => `<button type="button" data-mod="${v}" class="casilla ${valor === v ? 'activo' : ''}"><span>${valor === v ? '☑' : '☐'}</span> ${t}</button>`).join('')}</div>`;
  /* ---------- Pendientes ---------- */
  const DIAS3 = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'];
  const fechaCorta = s => { const f = C.deIso(s); return `${DIAS3[f.getDay()]} ${f.getDate()} ${C.MESES3[f.getMonth()].toLowerCase()}`; };
  // Días sin completar entre dos fechas (inclusive). tipo: 'asis' | 'anexo'
  function pendientes(tipo, desde, hasta) {
    const out = [];
    for (let d = C.deIso(desde); C.iso(d) <= hasta; d = C.sumarDias(d, 1)) if (!C.completo(tipo, C.iso(d))) out.push(C.iso(d));
    return out;
  }
  const listaFechas = (l, max = 6) => l.slice(0, max).map(fechaCorta).join(', ') + (l.length > max ? ` y ${l.length - max} más` : '');
  // Pregunta antes de descargar/enviar/imprimir si hay días por completar
  function confirmarPendientes(asis, anexo) {
    const partes = [];
    if (asis.length) partes.push(`Asistencia: ${asis.length} ${asis.length === 1 ? 'día' : 'días'} (${listaFechas(asis)})`);
    if (anexo.length) partes.push(`Anexo 4: ${anexo.length} ${anexo.length === 1 ? 'día' : 'días'} (${listaFechas(anexo)})`);
    if (!partes.length) return true;
    return confirm(`⚠️ Hay días por completar:\n\n${partes.join('\n')}\n\n¿Quieres continuar de todas formas?`);
  }
  const rangoMes = (y, m) => [C.iso(new Date(y, m, 1)), C.iso(new Date(y, m, C.diasDelMes(y, m)))];
  // Solo cuentan los días que ya pasaron (hasta hoy)
  const hastaHoy = h => { const hoyIso = C.iso(C.hoy()); return h < hoyIso ? h : hoyIso; };
  const pendMeses = ms => ms.flatMap(([y, m]) => { const [a, b] = rangoMes(y, m); return pendientes('asis', a, hastaHoy(b)); });
  const pendSemanas = ss => ss.flatMap(sem => pendientes('anexo', sem, hastaHoy(C.iso(C.sumarDias(C.deIso(sem), 6)))));
  async function enviarExcel(wb, nombre) {
    const r = await Excel.compartir(wb, nombre);
    if (r === 'descargado') aviso('Este equipo no permite compartir: el Excel se descargó');
  }

  /* ---------- Tamaño de letra (solo en este equipo) ---------- */
  const K_LETRA = 'registro-fiscal-letra';
  const ESCALAS = { normal: 1, grande: 1.15, 'muy-grande': 1.3 };
  function aplicarLetra() {
    let v = 'normal'; try { v = localStorage.getItem(K_LETRA) || 'normal'; } catch (e) { /* nada */ }
    document.documentElement.style.setProperty('--escala', ESCALAS[v] || 1);
    return v;
  }
  aplicarLetra();

  function pedirClave(reintento) {
    return new Promise(res => {
      let listo = false;
      const cerrarHoja = hoja(`<h2>🔒 Copia protegida con clave</h2>
        <p class="ayuda">${reintento ? '<b class="peligro">Esa clave no es correcta.</b> ' : ''}Escribe la clave con la que se guardó esta copia.</p>
        <input type="password" id="clave-copia" autocomplete="current-password">
        <div class="botones-fin"><button class="btn" data-cerrar>Cancelar</button><button class="btn primario" id="clave-ok">Abrir copia</button></div>`,
      (panel, cerrar) => {
        const fin = v => { if (listo) return; listo = true; cerrar(); res(v); };
        $('#clave-ok', panel).addEventListener('click', () => fin($('#clave-copia', panel).value));
        $('#clave-copia', panel).addEventListener('keydown', e => { if (e.key === 'Enter') fin(e.target.value); });
        $$('[data-cerrar]', panel).forEach(b => b.addEventListener('click', () => fin('')));
        panel.parentElement.addEventListener('click', e => { if (e.target === panel.parentElement) fin(''); });
        setTimeout(() => $('#clave-copia', panel).focus(), 100);
      });
      void cerrarHoja;
    });
  }
  const perfilIncompleto = () => !E().perfil.nombreAsistencia && !E().perfil.nombreAnexo;

  /* ---------- Inicio ---------- */
  function tarjetaPendientes() {
    const hoyIso = C.iso(C.hoy());
    const desde = C.iso(C.sumarDias(C.hoy(), -90));
    const pa = pendientes('asis', desde, hoyIso), pn = pendientes('anexo', desde, hoyIso);
    if (!pa.length && !pn.length) return '<div class="pendientes ok">✔ <b>Todo al día.</b> No tienes días por completar.</div>';
    const enlace = (l, href, nombre) => l.length ? `<a href="${href}" class="pend-item"><span><b>${nombre}: ${l.length} ${l.length === 1 ? 'día' : 'días'}</b>
      <small>${listaFechas(l)}</small></span><span class="ir">›</span></a>` : '';
    const fa = pa.length ? C.deIso(pa[0]) : null;
    return `<div class="pendientes"><p>📋 <b>Por completar</b></p>
      ${enlace(pa, fa ? `#/asistencia/${fa.getFullYear()}-${C.pad(fa.getMonth() + 1)}` : '', 'Reporte de asistencia')}
      ${enlace(pn, pn.length ? `#/anexo/${C.iso(C.lunesDe(C.deIso(pn[0])))}` : '', 'Anexo 4')}</div>`;
  }

  function inicio() {
    const h = C.hoy();
    const lunes = C.iso(C.lunesDe(h));
    app.innerHTML = `
      <header class="barra inicio"><h1>Mis reportes</h1><a class="engranaje" href="#/ajustes" aria-label="Ajustes">⚙</a></header>
      <main class="contenido">
        ${perfilIncompleto() ? `<div class="nota-aviso">👋 Antes de empezar, entra a <a href="#/ajustes">Ajustes</a> y escribe tus datos (nombre, cargo, dependencia) o importa tus Excel anteriores.</div>` : ''}
        ${Respaldo.necesitaRecordatorio() ? `<div class="nota-aviso">💾 ${Respaldo.ultimaCopia() ? 'Hace más de una semana que no guardas' : 'Todavía no guardas'} una copia de seguridad. Si pierdes o cambias de celular, la copia te permite recuperar todo.
          <button class="btn primario chico" id="copia-rapida" style="margin-top:8px;width:100%">📤 Enviar copia ahora</button></div>` : ''}
        ${Respaldo.driveActivo() && Respaldo.estadoDrive().pendiente ? `<div class="nota-aviso">☁️ Hay cambios que aún no se subieron a Google Drive.
          <button class="btn chico" id="subir-drive" style="margin-top:8px;width:100%">Subir ahora</button></div>` : ''}
        ${tarjetaPendientes()}
        <p class="pregunta">¿Qué quieres llenar?</p>
        <a class="opcion grande azul" href="#/asistencia/${h.getFullYear()}-${C.pad(h.getMonth() + 1)}">
          <span class="ico">🗓️</span><span><b>Reporte de asistencia</b><small>Un mes: horarios, turnos, vacaciones, licencias y feriados</small></span></a>
        <a class="opcion grande verde" href="#/anexo/${lunes}">
          <span class="ico">📝</span><span><b>Anexo 4</b><small>Una semana: las tareas que hiciste cada día</small></span></a>
        <a class="opcion chica" href="#/buscar"><span class="ico">🔍</span><span><b>Buscar</b><small>Encuentra en qué día anotaste una carpeta, caso o palabra</small></span></a>
        <a class="opcion chica" href="#/ajustes"><span class="ico">⚙️</span><span><b>Ajustes y copia de seguridad</b><small>Tus datos, frases frecuentes, importar Excel</small></span></a>
      </main>`;
    const cr = $('#copia-rapida');
    if (cr) cr.addEventListener('click', e => conCarga(e.currentTarget, async () => {
      const r = await Respaldo.compartirCopia();
      if (r !== 'cancelada') { aviso(r === 'descargada' ? 'Copia descargada ✔' : 'Copia enviada ✔'); inicio(); }
    }));
    const sd = $('#subir-drive');
    if (sd) sd.addEventListener('click', e => conCarga(e.currentTarget, async () => { await Respaldo.sincronizarAhora(); aviso('Copia subida a Google Drive ✔'); inicio(); }));
  }

  /* ---------- Asistencia ---------- */
  const COLOR = { normal: 'gris', turno: 'azul', posturno: 'indigo', vacaciones: 'verde', licencia: 'naranja', feriado: 'rojo', otro: 'morado' };

  function asistencia(y, m) {
    const n = C.diasDelMes(y, m);
    const ant = new Date(y, m - 1, 1), sig = new Date(y, m + 1, 1);
    const ruta = d => `#/asistencia/${d.getFullYear()}-${C.pad(d.getMonth() + 1)}`;
    const hoyIso = C.iso(C.hoy());
    let lista = '', hechos = 0, pendientesPasados = 0;
    for (let d = 1; d <= n; d++) {
      const f = new Date(y, m, d), s = C.iso(f), dia = C.diaAsistencia(s);
      const t = C.TIPOS[dia.tipo] || C.TIPOS.otro;
      const finde = f.getDay() === 0 || f.getDay() === 6;
      const horas = t.horas && (dia.entrada || dia.salida) ? `${dia.entrada || '--:--'} – ${dia.salida || '--:--'}` : '';
      const comp = C.completo('asis', s);
      if (comp) hechos++; else if (s <= hoyIso) pendientesPasados++;
      lista += `<div class="fila-dia ${finde ? 'finde' : ''} ${hoyIso === s ? 'hoy' : ''} ${comp ? 'completo' : ''}">
        <button type="button" class="fila-main" data-dia="${s}">
          <span class="fecha"><small>${C.DIAS[f.getDay()].slice(0, 3)}</small><b>${d}</b></span>
          <span class="detalle"><span class="etq ${COLOR[dia.tipo] || 'morado'}">${dia.tipo === 'feriado' ? 'Feriado' : t.nombre}</span>
            ${horas ? `<span class="horas">${horas}</span>` : ''}
            ${dia.obs && dia.tipo !== 'normal' ? `<span class="obs">${esc(dia.obs)}</span>` : ''}</span>
          <span class="lapiz">✎</span></button>
        <button type="button" class="marca-comp ${comp ? 'ok' : ''}" data-comp="${s}" aria-label="${comp ? 'Completado' : 'Marcar como completado'}">
          <span>${comp ? '✔' : '○'}</span><small>${comp ? 'Listo' : 'Completar'}</small></button></div>`;
    }
    app.innerHTML = `${cabecera('Reporte de asistencia')}
      <main class="contenido">
        <div class="nav-periodo"><a href="${ruta(ant)}" aria-label="Mes anterior">‹</a>
          <div><b>${C.nombreMes(m)} ${y}</b><small>Toca un día para cambiarlo</small></div>
          <a href="${ruta(sig)}" aria-label="Mes siguiente">›</a></div>
        <div class="acciones">
          <button class="btn primario" id="descargar">⬇️ Descargar Excel del mes</button>
          <button class="btn" id="enviar">📤 Enviar Excel</button>
          <button class="btn" id="imprimir">🖨️ Imprimir / PDF</button>
          <button class="btn" id="rango">🌴 Vacaciones o licencia de varios días</button>
          <button class="btn" id="varios">📚 Descargar varios meses</button>
          <button class="btn cierre" id="cierre">📦 Cerrar el mes: asistencia + Anexo 4 en un solo libro</button>
        </div>
        <div class="resumen-comp ${hechos === n ? 'todo' : ''}"><b>✔ ${hechos} de ${n} días completados</b>
          ${resumenMes(y, m)}
          ${pendientesPasados ? `<button class="btn chico" id="completar-pendientes">${pendientesPasados === 1 ? 'Marcar como completado el día pendiente hasta hoy' : `Marcar como completados los ${pendientesPasados} días pendientes hasta hoy`}</button>` : ''}</div>
        <p class="ayuda">Los días que no cambies salen con horario normal (${E().perfil.entrada} a ${E().perfil.salida}). Cuando revises un día, toca <b>Completar</b>.</p>
        <div class="lista-dias">${lista}</div>
      </main>`;
    const volver = () => { const yy = window.scrollY; asistencia(y, m); window.scrollTo(0, yy); };
    $$('.fila-main').forEach(b => b.addEventListener('click', () => editarDia(b.dataset.dia, volver)));
    $$('[data-comp]').forEach(b => b.addEventListener('click', () => {
      const s = b.dataset.comp, nuevo = !C.completo('asis', s);
      C.marcarCompleto('asis', s, nuevo); C.guardar();
      aviso(nuevo ? 'Día completado ✔' : 'Día marcado como por completar'); volver();
    }));
    const cp = $('#completar-pendientes');
    if (cp) cp.addEventListener('click', () => {
      if (!confirm(pendientesPasados === 1 ? '¿Marcar como completado el día pendiente?' : `¿Marcar como completados los ${pendientesPasados} días pendientes hasta hoy?`)) return;
      for (let d = 1; d <= n; d++) { const s = C.iso(new Date(y, m, d)); if (s <= hoyIso) C.marcarCompleto('asis', s, true); }
      C.guardar(); aviso('Días completados ✔'); volver();
    });
    const nombreXls = `Reporte de asistencia - ${C.nombreMes(m)} ${y}.xlsx`;
    $('#descargar').addEventListener('click', e => { if (!confirmarPendientes(pendMeses([[y, m]]), [])) return; conCarga(e.currentTarget, async () => {
      await Excel.descargar(await Excel.libroAsistencia([[y, m]]), nombreXls);
    }); });
    $('#enviar').addEventListener('click', e => { if (!confirmarPendientes(pendMeses([[y, m]]), [])) return; conCarga(e.currentTarget, async () => {
      await enviarExcel(await Excel.libroAsistencia([[y, m]]), nombreXls);
    }); });
    $('#imprimir').addEventListener('click', () => { if (confirmarPendientes(pendMeses([[y, m]]), [])) Imprimir.asistencia([[y, m]]); });
    $('#rango').addEventListener('click', () => rangoAusencia(y, m, volver));
    $('#varios').addEventListener('click', () => variosMeses(y, m));
    $('#cierre').addEventListener('click', () => cierreMes(y, m));
  }

  // Semanas (lunes) que tienen al menos un día de lunes a viernes dentro del mes
  function semanasDelMes(y, m) {
    const out = [];
    let d = C.lunesDe(new Date(y, m, 1));
    while (d <= new Date(y, m, C.diasDelMes(y, m))) {
      for (let k = 0; k < 5; k++) { const x = C.sumarDias(d, k); if (x.getMonth() === m && x.getFullYear() === y) { out.push(C.iso(d)); break; } }
      d = C.sumarDias(d, 7);
    }
    return out;
  }

  function cierreMes(y, m) {
    const semanas = semanasDelMes(y, m);
    const pa = pendMeses([[y, m]]), pn = pendSemanas(semanas);
    const nombre = `Cierre ${C.nombreMes(m)} ${y} - Asistencia y Anexo 4.xlsx`;
    const lista = (l, ruta) => l.length ? `<ul class="lista-pend">${l.map(s => `<li><a href="${ruta(s)}" data-ir>${fechaCorta(s)}</a></li>`).join('')}</ul>` : '';
    hoja(`<h2>📦 Cerrar ${C.nombreMes(m).toLowerCase()} ${y}</h2>
      <p class="ayuda">Se crea <b>un solo libro de Excel</b> con el reporte de asistencia del mes y el Anexo 4 de ${semanas.length} semanas
        (${semanas.map(s => C.textoSemana(s).toLowerCase()).join('; ')}).</p>
      ${pa.length || pn.length ? `<div class="nota-aviso chica">⚠️ <b>Hay días por completar</b>
          ${pa.length ? `<p><b>Asistencia (${pa.length}):</b></p>${lista(pa, s => `#/asistencia/${s.slice(0, 7)}`)}` : ''}
          ${pn.length ? `<p><b>Anexo 4 (${pn.length}):</b></p>${lista(pn, s => `#/anexo/${C.iso(C.lunesDe(C.deIso(s)))}/${(C.deIso(s).getDay() + 6) % 7}`)}` : ''}
          <p>Toca un día para ir a completarlo, o genera igual: los días sin tocar salen con lo automático.</p></div>`
        : '<div class="pendientes ok">✔ Todos los días del mes están completados.</div>'}
      <button class="btn primario ancho" id="c-descargar">⬇️ Descargar libro</button>
      <button class="btn ancho" id="c-enviar">📤 Enviar por WhatsApp o correo</button>
      <button class="btn ancho" id="c-imprimir">🖨️ Imprimir todo</button>
      <button class="btn ancho" data-cerrar>Cancelar</button>`,
    (panel, cerrar) => {
      $$('[data-ir]', panel).forEach(a => a.addEventListener('click', () => cerrar()));
      $('#c-descargar', panel).addEventListener('click', e => conCarga(e.currentTarget, async () => {
        await Excel.descargar(await Excel.libroCierre(y, m, semanas), nombre); cerrar();
      }));
      $('#c-enviar', panel).addEventListener('click', e => conCarga(e.currentTarget, async () => {
        await enviarExcel(await Excel.libroCierre(y, m, semanas), nombre); cerrar();
      }));
      $('#c-imprimir', panel).addEventListener('click', () => { cerrar(); Imprimir.cierre(y, m, semanas); });
    });
  }

  function editarDia(s, alGuardar) {
    const f = C.deIso(s);
    const actual = C.diaAsistencia(s);
    const p = E().perfil;
    const d = {
      tipo: actual.tipo, entrada: actual.entrada || p.entrada, salida: actual.salida || p.salida,
      res: actual.res || '', feriadoNombre: actual.feriadoNombre || C.feriado(s) || '', nota: actual.nota || '', obs: actual.obs || ''
    };
    let obsEditada = actual.guardado && actual.obs !== C.generarObs(s, d);
    const finde = f.getDay() === 0 || f.getDay() === 6;
    const conTrabajo = t => ['normal', 'turno', 'posturno', 'otro'].includes(t) && !(finde && t === 'normal');
    let mod = C.modalidad(s);
    const sig = C.iso(C.sumarDias(f, 1));
    const botones = Object.entries(C.TIPOS).map(([k, t]) =>
      `<button type="button" class="tipo ${COLOR[k]}" data-tipo="${k}">${t.nombre}</button>`).join('');
    hoja(`<h2>${C.DIAS[f.getDay()].charAt(0) + C.DIAS[f.getDay()].slice(1).toLowerCase()} ${f.getDate()} de ${C.MESES[f.getMonth()].toLowerCase()}</h2>
      <p class="paso">1. ¿Qué tipo de día fue?</p>
      <div class="tipos">${botones}</div>
      <div id="campos"></div>
      <p class="paso">Así saldrá en observaciones</p>
      <div class="obs-caja"><textarea id="obs" rows="2" placeholder="(vacío)"></textarea>
        <p class="obs-mod" id="obs-mod"></p></div>
      <button type="button" class="enlace" id="regenerar">↺ Volver al texto automático</button>
      ${C.completo('asis', s) ? '<p class="nota-aviso chica">✔ Este día está <b>completado</b>. Si tocas "Guardar", volverá a <b>por completar</b>.</p>' : ''}
      <div class="botones-fin">
        <button class="btn" data-cerrar>Cancelar</button>
        <button class="btn" id="guardar">💾 Guardar</button>
      </div>
      <button class="btn verde-btn ancho" id="guardar-comp">✅ Guardar y marcar como completado</button>
      ${actual.guardado ? '<button class="enlace peligro" id="restablecer">Quitar cambios de este día</button>' : ''}`,
    (panel, cerrar) => {
      const campos = $('#campos', panel), obs = $('#obs', panel);
      const pintar = () => {
        $$('.tipo', panel).forEach(b => b.classList.toggle('activo', b.dataset.tipo === d.tipo));
        let h = '';
        if (C.TIPOS[d.tipo].horas) h += `<p class="paso">2. Horario</p><div class="horas-par">
          <label>Entrada<input type="time" id="ent" value="${d.entrada}"></label>
          <label>Salida<input type="time" id="sal" value="${d.salida}"></label></div>`;
        if (d.tipo === 'vacaciones' || d.tipo === 'licencia') h += `<p class="paso">2. Número de resolución</p>
          <input id="res" inputmode="numeric" placeholder="Ej.: 005394-2026" value="${esc(d.res)}">
          <small class="ayuda">Se escribe como "Resolución PJFSL-DFL-<b>número</b>-PJFS-LIMA"</small>
          <p class="paso">3. ¿Hasta qué día? <small class="ayuda">(si fue un solo día, déjalo igual)</small></p>
          <input type="date" id="hasta" min="${s}" value="${d.hasta || s}">
          <small class="ayuda" id="cuantos"></small>`;
        if (d.tipo === 'feriado') h += `<p class="paso">2. Nombre del feriado</p><input id="fer" value="${esc(d.feriadoNombre)}" placeholder="Ej.: NAVIDAD">`;
        if (conTrabajo(d.tipo)) h += `<p class="paso">Opcional: ¿remoto o presencial?</p>${casillasMod(mod)}`;
        if (d.tipo === 'turno') h += `<label class="check"><input type="checkbox" id="post" ${E().dias[sig] ? '' : 'checked'}> Marcar <b>posturno</b> el día siguiente</label>`;
        h += `<p class="paso">${d.tipo === 'otro' ? '2.' : 'Opcional:'} Nota adicional (permiso, motivo, etc.)</p>
          <input id="nota" value="${esc(d.nota)}" placeholder="Ej.: Permiso por cita médica de 10:00 a 13:00">`;
        campos.innerHTML = h;
        $$('input', campos).forEach(i => { i.addEventListener('input', leer); i.addEventListener('change', leer); });
        $$('[data-mod]', campos).forEach(b => b.addEventListener('click', () => { mod = mod === b.dataset.mod ? '' : b.dataset.mod; leer(); pintar(); }));
        contar();
        if (!obsEditada) obs.value = C.generarObs(s, d);
        verMod();
      };
      const verMod = () => { const v = $('#obs-mod', panel); if (v) v.textContent = conTrabajo(d.tipo) && mod ? C.TEXTO_MODALIDAD[mod] : ''; };
      const contar = () => {
        const c = $('#cuantos', panel);
        if (!c) return;
        const n = d.hasta && d.hasta > s ? Math.round((C.deIso(d.hasta) - f) / 86400000) + 1 : 1;
        c.textContent = n > 1 ? `Se marcarán ${n} días seguidos (incluye sábados, domingos y feriados).` : 'Se marcará solo este día.';
      };
      const leer = () => {
        if ($('#ent', panel)) d.entrada = $('#ent', panel).value;
        if ($('#sal', panel)) d.salida = $('#sal', panel).value;
        if ($('#res', panel)) d.res = $('#res', panel).value;
        if ($('#fer', panel)) d.feriadoNombre = $('#fer', panel).value.toUpperCase();
        if ($('#nota', panel)) d.nota = $('#nota', panel).value;
        if ($('#hasta', panel)) d.hasta = $('#hasta', panel).value;
        contar();
        if (!obsEditada) obs.value = C.generarObs(s, d);
      };
      obs.value = obsEditada ? d.obs : C.generarObs(s, d);
      obs.addEventListener('input', () => { obsEditada = true; });
      $('#regenerar', panel).addEventListener('click', () => { obsEditada = false; obs.value = C.generarObs(s, d); });
      $$('.tipo', panel).forEach(b => b.addEventListener('click', () => {
        d.tipo = b.dataset.tipo;
        if (d.tipo === 'normal' || d.tipo === 'otro') { d.entrada = p.entrada; d.salida = p.salida; }
        if (d.tipo === 'turno') { d.entrada = p.entrada; d.salida = '20:00'; }
        if (d.tipo === 'posturno') { d.entrada = p.entrada; d.salida = p.salidaPosturno; }
        if (d.tipo === 'feriado' && !d.feriadoNombre) d.feriadoNombre = C.feriado(s) || '';
        obsEditada = false; pintar();
      }));
      pintar();
      const guardarDia = completar => {
        leer();
        const guardado = { tipo: d.tipo, obs: obs.value.trim(), nota: d.nota };
        if (C.TIPOS[d.tipo].horas) { guardado.entrada = d.entrada; guardado.salida = d.salida; }
        if (d.tipo === 'vacaciones' || d.tipo === 'licencia') guardado.res = d.res;
        if (d.tipo === 'feriado') guardado.feriadoNombre = d.feriadoNombre;
        const esDefecto = d.tipo === 'normal' && d.entrada === p.entrada && d.salida === p.salida && !guardado.obs && !C.feriado(s);
        if (esDefecto) delete E().dias[s]; else E().dias[s] = guardado;
        C.ponerModalidad(s, conTrabajo(d.tipo) ? mod : '');
        // "Guardar y completar" => completado; "Guardar" => por completar
        const estadoNuevo = !!completar; // "Guardar" siempre deja el día por completar
        C.marcarCompleto('asis', s, estadoNuevo);
        let marcados = 1;
        if ((d.tipo === 'vacaciones' || d.tipo === 'licencia') && d.hasta && d.hasta > s) {
          for (let x = C.sumarDias(f, 1); C.iso(x) <= d.hasta; x = C.sumarDias(x, 1)) {
            const sx = C.iso(x);
            E().dias[sx] = { ...guardado, obs: obsEditada ? guardado.obs : C.generarObs(sx, guardado) };
            C.marcarCompleto('asis', sx, estadoNuevo);
            marcados++;
          }
        }
        if (d.tipo === 'turno' && $('#post', panel) && $('#post', panel).checked) {
          const post = { tipo: 'posturno', entrada: p.entrada, salida: p.salidaPosturno, nota: '' };
          post.obs = C.generarObs(sig, post);
          E().dias[sig] = post;
          C.marcarCompleto('asis', sig, false);
        }
        C.guardar(); cerrar();
        aviso((marcados > 1 ? `${marcados} días guardados` : 'Guardado') + (estadoNuevo ? ' y completado ✔' : ' ✔ (por completar)'));
        alGuardar();
      };
      $('#guardar', panel).addEventListener('click', () => guardarDia(false));
      $('#guardar-comp', panel).addEventListener('click', () => guardarDia(true));
      const r = $('#restablecer', panel);
      if (r) r.addEventListener('click', () => {
        if (!confirm('¿Quitar los cambios de este día? Volverá al horario normal.')) return;
        delete E().dias[s]; C.marcarCompleto('asis', s, false); C.guardar(); cerrar(); aviso('Día restablecido (por completar)'); alGuardar();
      });
    });
  }

  function rangoAusencia(y, m, alGuardar) {
    const ini = `${y}-${C.pad(m + 1)}-01`;
    hoja(`<h2>Vacaciones o licencia de varios días</h2>
      <p class="paso">1. ¿Qué fue?</p>
      <div class="tipos dos"><button class="tipo verde activo" data-t="vacaciones">Vacaciones</button><button class="tipo naranja" data-t="licencia">Licencia por enfermedad</button></div>
      <p class="paso">2. ¿Desde qué día hasta qué día? (incluye sábados y domingos)</p>
      <div class="horas-par"><label>Desde<input type="date" id="desde" value="${ini}"></label><label>Hasta<input type="date" id="hasta" value="${ini}"></label></div>
      <p class="paso">3. Número de resolución</p>
      <input id="res" placeholder="Ej.: 005394-2026">
      <div class="botones-fin"><button class="btn" data-cerrar>Cancelar</button><button class="btn primario" id="aplicar">Marcar días</button></div>`,
    (panel, cerrar) => {
      let tipo = 'vacaciones';
      $$('[data-t]', panel).forEach(b => b.addEventListener('click', () => {
        tipo = b.dataset.t; $$('[data-t]', panel).forEach(x => x.classList.toggle('activo', x === b));
      }));
      $('#aplicar', panel).addEventListener('click', () => {
        const a = $('#desde', panel).value, b = $('#hasta', panel).value;
        if (!a || !b || a > b) { alert('Revisa las fechas: "desde" debe ser antes o igual que "hasta".'); return; }
        let d = C.deIso(a), n = 0;
        const res = $('#res', panel).value.trim();
        while (C.iso(d) <= b) {
          const s = C.iso(d);
          const x = { tipo, res, nota: '' };
          x.obs = C.generarObs(s, x);
          E().dias[s] = x; C.marcarCompleto('asis', s, true); n++;
          d = C.sumarDias(d, 1);
        }
        C.guardar(); cerrar(); aviso(`${n} días marcados y completados ✔`); alGuardar();
      });
    });
  }

  function variosMeses(y, m) {
    const val = `${y}-${C.pad(m + 1)}`;
    hoja(`<h2>Descargar varios meses</h2><p class="ayuda">Se crea un solo Excel con una hoja por mes.</p>
      <div class="horas-par"><label>Desde<input type="month" id="desde" value="${val}"></label><label>Hasta<input type="month" id="hasta" value="${val}"></label></div>
      <div class="botones-fin"><button class="btn" id="imp">🖨️ Imprimir</button><button class="btn primario" id="ok">⬇️ Descargar</button></div>
      <button class="btn ancho" id="env">📤 Enviar por WhatsApp o correo</button>`,
    (panel, cerrar) => {
      const meses0 = () => {
        const a = $('#desde', panel).value, b = $('#hasta', panel).value;
        if (!a || !b || a > b) { alert('Revisa los meses.'); return null; }
        const out = []; let [yy, mm] = a.split('-').map(Number); mm--;
        while (`${yy}-${C.pad(mm + 1)}` <= b) { out.push([yy, mm]); mm++; if (mm > 11) { mm = 0; yy++; } }
        return out;
      };
      const meses = () => { const ms = meses0(); return ms && confirmarPendientes(pendMeses(ms), []) ? ms : null; };
      const nombre = ms => { const [a, b] = [ms[0], ms[ms.length - 1]]; return `Reporte de asistencia - ${C.nombreMes(a[1])} ${a[0]} a ${C.nombreMes(b[1])} ${b[0]}.xlsx`; };
      $('#ok', panel).addEventListener('click', e => { const ms = meses(); if (!ms) return; conCarga(e.currentTarget, async () => {
        await Excel.descargar(await Excel.libroAsistencia(ms), nombre(ms)); cerrar();
      }); });
      $('#env', panel).addEventListener('click', e => { const ms = meses(); if (!ms) return; conCarga(e.currentTarget, async () => {
        await enviarExcel(await Excel.libroAsistencia(ms), nombre(ms)); cerrar();
      }); });
      $('#imp', panel).addEventListener('click', () => { const ms = meses(); if (ms) { cerrar(); Imprimir.asistencia(ms); } });
    });
  }

  /* ---------- Anexo 4 ---------- */
  let sucio = false; // hay cambios escritos en un día del Anexo que aún no se guardan

  function guardarDiaAnexo(semana, k, datos) {
    const sem = E().anexo[semana] || (E().anexo[semana] = { dias: {} });
    const limpio = { ...datos }; delete limpio.guardado; delete limpio.auto;
    sem.dias[k] = limpio;
  }
  const textoPlano = d => JSON.stringify(['desc', 'marca', 'cant', 'prio', 'ind', 'poi', 'obs'].map(c => d[c] === undefined ? '' : d[c]));

  function anexo(semana, abierto = -1, editando = false) {
    sucio = false;
    const lunes = C.deIso(semana);
    const filas = C.filasSemana(semana);
    const ruta = d => `#/anexo/${C.iso(d)}`;
    let items = '', hechos = 0;
    for (let k = 0; k < 7; k++) {
      const f = C.sumarDias(lunes, k), s = C.iso(f), a = C.diaAsistencia(s), fila = filas[k];
      const comp = C.completo('anexo', s); if (comp) hechos++;
      const finde = k >= 5;
      const vacio = !(fila.desc || '').trim();
      const etiqueta = a.tipo !== 'normal' ? `<span class="etq ${COLOR[a.tipo]}">${a.tipo === 'feriado' ? 'Feriado' : C.TIPOS[a.tipo].nombre}</span>` : '';
      const nombre = `${C.DIAS[f.getDay()]} ${C.pad(f.getDate())}/${C.pad(f.getMonth() + 1)}`;
      const resumen = vacio ? (finde ? 'Sin actividades (no hubo turno)' : 'En blanco') : esc(fila.desc.length > 80 ? fila.desc.slice(0, 80) + '…' : fila.desc);
      const est = comp ? '<span class="estado ok">✔ Completado</span>'
        : `<span class="estado pend">${fila.guardado ? 'Guardado · por completar' : 'Por completar'}</span>`;
      items += `<div class="dia-anexo ${comp ? 'completo' : ''} ${finde ? 'finde' : ''} ${k === abierto ? 'abierto' : ''}" data-k="${k}">
        <button type="button" class="dia-cab" data-abrir="${k}" aria-expanded="${k === abierto}">
          <span class="num">${comp ? '✔' : k + 1}</span>
          <span class="dia-info"><span class="dia-nombre"><b>${nombre}</b>${etiqueta}</span><small>${resumen}</small>${est}</span>
          <span class="flecha">${k === abierto ? '▴' : '▾'}</span></button>
        ${!comp && k !== abierto ? `<div class="dia-rapido">
          <button type="button" class="btn chico verde-btn" data-completar="${k}">✅ Marcar completado</button>
          <button type="button" class="btn chico" data-abrir="${k}">✎ ${vacio && finde ? 'Llenar' : 'Revisar / editar'}</button></div>` : ''}
        ${k === abierto ? '<div class="dia-cuerpo"></div>' : ''}</div>`;
    }
    app.innerHTML = `${cabecera('Anexo 4')}
      <main class="contenido">
        <div class="nav-periodo"><a href="${ruta(C.sumarDias(lunes, -7))}" aria-label="Semana anterior">‹</a>
          <div><b id="titulo-semana">${C.textoSemana(semana, filas).toLowerCase()}</b><small><label class="ir-fecha">📅 Ir a otra semana<input type="date" id="ir" value="${semana}"></label></small></div>
          <a href="${ruta(C.sumarDias(lunes, 7))}" aria-label="Semana siguiente">›</a></div>
        <div class="acciones">
          <button class="btn primario" id="descargar">⬇️ Descargar Excel de la semana</button>
          <button class="btn" id="enviar">📤 Enviar Excel</button>
          <button class="btn" id="imprimir">🖨️ Imprimir / PDF</button>
          <button class="btn" id="varias">📚 Descargar varias semanas</button>
        </div>
        <div class="resumen-comp ${hechos === 7 ? 'todo' : ''}"><b>✔ ${hechos} de 7 días completados</b></div>
        <p class="ayuda">Toca un día para abrirlo. Lo que escribas <b>solo se guarda al tocar Guardar</b>. Sábados y domingos van en blanco salvo que haya turno o posturno.</p>
        ${items}
      </main>`;

    const volver = (ab = -1) => { const y = window.scrollY; anexo(semana, ab); window.scrollTo(0, y); };
    $$('[data-abrir]').forEach(b => b.addEventListener('click', () => {
      const k = +b.dataset.abrir;
      if (sucio && !confirm('Tienes cambios sin guardar en el día abierto. ¿Descartarlos?')) return;
      const y = window.scrollY;
      anexo(semana, k === abierto ? -1 : k);
      window.scrollTo(0, y);
      const el = $(`.dia-anexo[data-k="${k}"]`); if (el && k !== abierto) el.scrollIntoView({ block: 'start', behavior: 'smooth' });
    }));
    $$('[data-completar]').forEach(b => b.addEventListener('click', () => {
      const k = +b.dataset.completar, s = C.iso(C.sumarDias(lunes, k));
      if (sucio && !confirm('Tienes cambios sin guardar en el día abierto. ¿Descartarlos?')) return;
      // fija lo que se ve (incluida la sugerencia) para que no cambie después
      if (!filas[k].guardado) guardarDiaAnexo(semana, k, filas[k]);
      C.marcarCompleto('anexo', s, true); C.guardar();
      aviso('Día completado ✔'); volver();
    }));
    if (abierto >= 0) cuerpoDiaAnexo(semana, abierto, filas[abierto], editando, volver);

    $('#ir').addEventListener('change', e => {
      if (!e.target.value) return;
      if (sucio && !confirm('Tienes cambios sin guardar. ¿Salir sin guardar?')) { e.target.value = semana; return; }
      sucio = false; location.hash = `#/anexo/${C.iso(C.lunesDe(C.deIso(e.target.value)))}`;
    });
    const nombreXls = `Anexo 4 - Semana del ${C.textoSemana(semana).toLowerCase()}.xlsx`;
    const listo = () => {
      if (sucio && !confirm('Tienes cambios sin guardar; saldrán sin ellos. ¿Continuar?')) return false;
      return confirmarPendientes([], pendSemanas([semana]));
    };
    $('#descargar').addEventListener('click', e => { if (!listo()) return; conCarga(e.currentTarget, async () => {
      await Excel.descargar(await Excel.libroAnexo([semana]), nombreXls);
    }); });
    $('#enviar').addEventListener('click', e => { if (!listo()) return; conCarga(e.currentTarget, async () => {
      await enviarExcel(await Excel.libroAnexo([semana]), nombreXls);
    }); });
    $('#imprimir').addEventListener('click', () => { if (listo()) Imprimir.anexo([semana]); });
    $('#varias').addEventListener('click', () => variasSemanas(semana));
  }

  function cuerpoDiaAnexo(semana, k, fila, editando, volver) {
    const cont = $(`.dia-anexo[data-k="${k}"] .dia-cuerpo`);
    const s = C.iso(C.sumarDias(C.deIso(semana), k));
    const comp = C.completo('anexo', s);

    // Día completado: se muestra para leer; "Editar" lo abre para cambiarlo
    if (comp && !editando) {
      const vacio = !(fila.desc || '').trim();
      cont.innerHTML = `<div class="lectura">
          ${vacio ? '<p class="ayuda">Sin actividades.</p>' : `<p class="texto-dia">${esc(fila.desc).replace(/\n/g, '<br>')}</p>`}
          ${!vacio ? `<p class="ayuda">Cantidad: <b>${esc(fila.cant) || '—'}</b> · Prioridad: <b>${esc(fila.prio) || '—'}</b>${fila.obs ? ` · Obs.: ${esc(fila.obs)}` : ''}${C.textoModalidad(s) ? ` · <b>${C.textoModalidad(s)}</b>` : ''}</p>` : ''}
        </div>
        <button type="button" class="btn ancho" id="editar-dia">✏️ Editar este día</button>
        <p class="ayuda centro">Si tocas <b>Guardar</b>, el día pasará a <b>por completar</b>; para dejarlo listo usa <b>Guardar y marcar como completado</b>.</p>`;
      $('#editar-dia', cont).addEventListener('click', () => { const y = window.scrollY; anexo(semana, k, true); window.scrollTo(0, y); });
      return;
    }

    const conTrab = C.diaConTrabajo(s);
    const modOriginal = conTrab ? C.modalidad(s) : '';
    let mod = modOriginal;
    const original = { ...fila };
    const d = { ...fila }; delete d.guardado; delete d.auto;
    const pintar = () => {
      cont.innerHTML = `
        ${fila.auto ? '<p class="sugerido-nota">Texto sugerido según tu asistencia. Revísalo y toca Guardar.</p>' : ''}
        <label class="campo">¿Qué hiciste este día?<textarea data-c="desc" rows="4">${esc(d.desc)}</textarea></label>
        <div class="chips">${E().frases.map((t, i) => `<button type="button" class="chip" data-frase="${i}">+ ${esc(t.trim())}</button>`).join('')}</div>
        <div class="fila-campos">
          <label class="campo corto">Cantidad<input data-c="cant" inputmode="numeric" value="${esc(d.cant)}"></label>
          <div class="campo">Prioridad<div class="segmento">${['A', 'B', 'C'].map(x => `<button type="button" data-prio="${x}" class="${d.prio === x ? 'activo' : ''}">${x}</button>`).join('')}</div></div>
        </div>
        ${conTrab ? `<div class="campo">Opcional: ¿remoto o presencial?${casillasMod(mod)}</div>` : ''}
        <label class="campo">Observaciones (así saldrán)<div class="obs-caja"><input data-c="obs" value="${esc(d.obs)}" placeholder="Ej.: Caso Ventosilla: 3 h.">
          ${conTrab && mod ? `<p class="obs-mod">${C.TEXTO_MODALIDAD[mod]}</p>` : ''}</div></label>
        <details><summary>Más opciones</summary>
          <label class="check"><input type="checkbox" data-c="marca" ${d.marca ? 'checked' : ''}> Poner la X en ${C.DIAS_CORTO[k]}</label>
          <div class="fila-campos"><label class="campo">Indicador<input data-c="ind" value="${esc(d.ind)}"></label>
          <label class="campo">N° Sección-POI<input data-c="poi" value="${esc(d.poi)}"></label></div>
          <div class="mini-botones">
            ${k > 0 ? '<button type="button" class="btn chico" data-accion="copiar">📋 Copiar del día anterior</button>' : ''}
            <button type="button" class="btn chico" data-accion="sugerido">↺ Volver a lo sugerido</button>
            <button type="button" class="btn chico" data-accion="vaciar">🗑 Dejar en blanco</button>
          </div>
        </details>
        <p class="aviso-sucio" hidden>● Cambios sin guardar</p>
        <div class="botones-fin">
          <button type="button" class="btn" id="cancelar-dia">Cancelar</button>
          <button type="button" class="btn" id="guardar-dia">💾 Guardar</button>
        </div>
        <button type="button" class="btn verde-btn ancho" id="guardar-comp-dia">✅ Guardar y marcar como completado</button>`;
      const ta = $('[data-c=desc]', cont);
      const ajustar = () => { ta.style.height = 'auto'; ta.style.height = (ta.scrollHeight + 2) + 'px'; };
      ajustar(); ta.addEventListener('input', ajustar);
      const marcar = () => { sucio = textoPlano(d) !== textoPlano(original) || mod !== modOriginal; $('.aviso-sucio', cont).hidden = !sucio; };
      $$('[data-mod]', cont).forEach(b => b.addEventListener('click', () => { leer(); mod = mod === b.dataset.mod ? '' : b.dataset.mod; pintar(); marcar(); }));
      const leer = () => {
        const prio = $('.segmento .activo', cont);
        Object.assign(d, {
          desc: ta.value, cant: $('[data-c=cant]', cont).value, obs: $('[data-c=obs]', cont).value,
          ind: $('[data-c=ind]', cont).value, poi: $('[data-c=poi]', cont).value, prio: prio ? prio.dataset.prio : '',
          marca: $('[data-c=marca]', cont).checked
        });
        marcar();
      };
      $$('input, textarea', cont).forEach(i => i.addEventListener('input', leer));
      $$('input[type=checkbox]', cont).forEach(i => i.addEventListener('change', leer));
      $$('[data-prio]', cont).forEach(b => b.addEventListener('click', () => {
        const ya = b.classList.contains('activo');
        $$('[data-prio]', cont).forEach(x => x.classList.remove('activo'));
        if (!ya) b.classList.add('activo');
        leer();
      }));
      $$('[data-frase]', cont).forEach(b => b.addEventListener('click', () => {
        const frase = E().frases[+b.dataset.frase];
        let v = ta.value.trimEnd();
        if (v && !/[.,;:]$/.test(v)) v += ',';
        ta.value = (v ? v + ' ' : '') + frase.trimStart();
        if (!/\s$/.test(frase)) ta.value = ta.value.replace(/[.,]?$/, '.');
        ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length);
        ajustar(); leer();
      }));
      $$('[data-accion]', cont).forEach(b => b.addEventListener('click', () => {
        const acc = b.dataset.accion;
        if (acc === 'copiar') Object.assign(d, C.diaAnexo(semana, k - 1), { marca: true });
        else if (acc === 'sugerido') Object.assign(d, C.sugerenciaAnexo(semana, k));
        else if (acc === 'vaciar') Object.assign(d, { desc: '', marca: false, cant: '', prio: '', ind: '', poi: '', obs: '' });
        delete d.guardado; delete d.auto;
        pintar(); marcar();
      }));
      $('#cancelar-dia', cont).addEventListener('click', () => {
        if (sucio && !confirm('¿Descartar los cambios de este día?')) return;
        sucio = false; volver(-1);
      });
      const guardar = completar => {
        leer();
        guardarDiaAnexo(semana, k, d);
        if (conTrab) C.ponerModalidad(s, mod);
        const nuevo = !!completar; // "Guardar" siempre deja el día por completar
        C.marcarCompleto('anexo', s, nuevo);
        C.guardar(); sucio = false;
        aviso(nuevo ? 'Guardado y completado ✔' : 'Guardado ✔ — falta marcarlo como completado');
        volver(-1);
      };
      $('#guardar-dia', cont).addEventListener('click', () => guardar(false));
      $('#guardar-comp-dia', cont).addEventListener('click', () => guardar(true));
    };
    pintar();
  }

  function variasSemanas(semana) {
    hoja(`<h2>Descargar varias semanas</h2><p class="ayuda">Se crea un solo Excel con una hoja por semana. Elige cualquier día de la primera y de la última semana.</p>
      <div class="horas-par"><label>Desde<input type="date" id="desde" value="${semana}"></label><label>Hasta<input type="date" id="hasta" value="${semana}"></label></div>
      <div class="botones-fin"><button class="btn" id="imp">🖨️ Imprimir</button><button class="btn primario" id="ok">⬇️ Descargar</button></div>
      <button class="btn ancho" id="env">📤 Enviar por WhatsApp o correo</button>`,
    (panel, cerrar) => {
      const semanas0 = () => {
        const a = $('#desde', panel).value, b = $('#hasta', panel).value;
        if (!a || !b || a > b) { alert('Revisa las fechas.'); return null; }
        const out = []; let d = C.lunesDe(C.deIso(a));
        while (C.iso(d) <= b) { out.push(C.iso(d)); d = C.sumarDias(d, 7); }
        return out;
      };
      const semanas = () => { const ss = semanas0(); return ss && confirmarPendientes([], pendSemanas(ss)) ? ss : null; };
      const f = d => { const x = C.deIso(d); return `${C.pad(x.getDate())}-${C.pad(x.getMonth() + 1)}-${x.getFullYear()}`; };
      const nombre = ss => `Anexo 4 - semanas del ${f(ss[0])} al ${f(ss[ss.length - 1])}.xlsx`;
      $('#ok', panel).addEventListener('click', e => { const ss = semanas(); if (!ss) return; conCarga(e.currentTarget, async () => {
        await Excel.descargar(await Excel.libroAnexo(ss), nombre(ss)); cerrar();
      }); });
      $('#env', panel).addEventListener('click', e => { const ss = semanas(); if (!ss) return; conCarga(e.currentTarget, async () => {
        await enviarExcel(await Excel.libroAnexo(ss), nombre(ss)); cerrar();
      }); });
      $('#imp', panel).addEventListener('click', () => { const ss = semanas(); if (ss) { cerrar(); Imprimir.anexo(ss); } });
    });
  }

  /* ---------- Resumen del mes ---------- */
  function resumenMes(y, m) {
    const c = { trabajo: 0, turno: 0, posturno: 0, vacaciones: 0, licencia: 0, feriado: 0, otro: 0, remoto: 0, presencial: 0 };
    for (let d = 1; d <= C.diasDelMes(y, m); d++) {
      const f = new Date(y, m, d), s = C.iso(f), a = C.diaAsistencia(s), finde = f.getDay() === 0 || f.getDay() === 6;
      if (a.tipo === 'normal') { if (!finde) c.trabajo++; }
      else if (c[a.tipo] !== undefined) c[a.tipo]++;
      if (a.tipo === 'turno' || a.tipo === 'posturno' || a.tipo === 'otro') c.trabajo++;
      const mo = C.modalidad(s); if (mo) c[mo]++;
    }
    const item = (n, t) => n ? `<div class="res-item"><b>${n}</b><span>${t}</span></div>` : '';
    return `<details class="resumen-mes"><summary>📊 Resumen de ${C.nombreMes(m).toLowerCase()}</summary><div class="res-grid">
      ${item(c.trabajo, c.trabajo === 1 ? 'día trabajado' : 'días trabajados')}${item(c.turno, c.turno === 1 ? 'turno' : 'turnos')}
      ${item(c.posturno, c.posturno === 1 ? 'posturno' : 'posturnos')}${item(c.vacaciones, 'de vacaciones')}
      ${item(c.licencia, 'de licencia')}${item(c.feriado, c.feriado === 1 ? 'feriado' : 'feriados')}${item(c.otro, 'permiso / otro')}
      ${item(c.remoto, 'remoto')}${item(c.presencial, 'presencial')}</div>
      <p class="ayuda">Días trabajados = lunes a viernes normales, más turnos, posturnos y permisos. Remoto/presencial: solo los días donde marcaste la casilla.</p></details>`;
  }

  /* ---------- Buscador ---------- */
  const normal = t => String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  function buscarEn(q) {
    const nq = normal(q).trim(); if (nq.length < 2) return [];
    const res = [];
    Object.entries(E().anexo).forEach(([sem, v]) => Object.entries((v && v.dias) || {}).forEach(([k, d]) => {
      const texto = [d.desc, d.obs].filter(Boolean).join(' · ');
      if (normal(texto).includes(nq)) res.push({ s: C.iso(C.sumarDias(C.deIso(sem), +k)), donde: 'Anexo 4', texto, href: `#/anexo/${sem}/${k}` });
    }));
    Object.entries(E().dias).forEach(([s, d]) => {
      const texto = [d.obs, d.nota, d.res && `Resolución ${d.res}`].filter(Boolean).join(' · ');
      if (normal(texto).includes(nq)) res.push({ s, donde: 'Asistencia', texto, href: `#/asistencia/${s.slice(0, 7)}` });
    });
    return res.sort((a, b) => b.s.localeCompare(a.s));
  }
  function resaltar(texto, q) {
    const nt = normal(texto), nq = normal(q).trim();
    let i = nt.indexOf(nq), ini = 0;
    if (i < 0) return esc(texto.slice(0, 140));
    ini = Math.max(0, i - 50);
    const fin = Math.min(texto.length, i + nq.length + 80);
    return (ini ? '…' : '') + esc(texto.slice(ini, i)) + '<mark>' + esc(texto.slice(i, i + nq.length)) + '</mark>' + esc(texto.slice(i + nq.length, fin)) + (fin < texto.length ? '…' : '');
  }
  let ultimaBusqueda = '';
  function buscar() {
    app.innerHTML = `${cabecera('Buscar')}
      <main class="contenido">
        <input type="search" id="q" placeholder="Ej.: 506019208-2026-855, Ventosilla, audiencia…" value="${esc(ultimaBusqueda)}" autocomplete="off">
        <p class="ayuda">Busca en lo que escribiste en el Anexo 4 y en las observaciones de asistencia.</p>
        <div id="resultados"></div>
      </main>`;
    const q = $('#q'), out = $('#resultados');
    const pintar = () => {
      ultimaBusqueda = q.value;
      const r = buscarEn(q.value);
      if (normal(q.value).trim().length < 2) { out.innerHTML = ''; return; }
      if (!r.length) { out.innerHTML = '<p class="ayuda centro">No se encontró nada.</p>'; return; }
      out.innerHTML = `<p class="ayuda">${r.length} ${r.length === 1 ? 'resultado' : 'resultados'}${r.length > 100 ? ' (se muestran los 100 más recientes)' : ''}</p>` +
        r.slice(0, 100).map(x => `<a class="resultado" href="${x.href}"><span class="res-fecha">${fechaCorta(x.s)} ${x.s.slice(0, 4)}<span class="etq ${x.donde === 'Anexo 4' ? 'verde' : 'azul'}">${x.donde}</span></span>
          <span class="res-texto">${resaltar(x.texto, q.value)}</span></a>`).join('');
    };
    let t; q.addEventListener('input', () => { clearTimeout(t); t = setTimeout(pintar, 150); });
    pintar(); setTimeout(() => q.focus(), 50);
  }

  /* ---------- Ajustes ---------- */
  function ajustes() {
    const p = E().perfil;
    const campo = (k, t, ph = '') => `<label class="campo">${t}<input data-p="${k}" value="${esc(p[k])}" placeholder="${esc(ph)}"></label>`;
    app.innerHTML = `${cabecera('Ajustes')}
      <main class="contenido">
        <section class="caja"><h2>📥 Importar mis Excel anteriores</h2>
          <p class="ayuda">Elige tus archivos de asistencia o del Anexo 4. La app reconoce cada hoja y copia los datos.</p>
          <label class="btn primario archivo">Elegir archivos Excel<input type="file" id="importar" accept=".xlsx" multiple></label>
          <div id="resultado"></div></section>
        <section class="caja"><h2>🔠 Tamaño de letra</h2>
          <p class="ayuda">Solo cambia en este equipo.</p>
          <div class="segmento tres" id="letra">${[['normal', 'Normal'], ['grande', 'Grande'], ['muy-grande', 'Muy grande']].map(([v, t]) =>
            `<button type="button" data-letra="${v}">${t}</button>`).join('')}</div></section>
        <section class="caja"><h2>🗓️ Datos del reporte de asistencia</h2>
          ${campo('nombreAsistencia', 'Apellidos y nombres', 'APELLIDOS NOMBRES')}
          ${campo('cargoAsistencia', 'Cargo', 'FISCAL ADJUNTA PROVINCIAL (P)')}
          ${campo('dependencia', 'Dependencia')}
          <div class="horas-par"><label>Entrada normal<input type="time" data-p="entrada" value="${p.entrada}"></label>
          <label>Salida normal<input type="time" data-p="salida" value="${p.salida}"></label></div>
          <label class="campo">Salida del posturno<input type="time" data-p="salidaPosturno" value="${p.salidaPosturno}"></label></section>
        <section class="caja"><h2>📝 Datos del Anexo 4</h2>
          ${campo('organo', 'Órgano / Fiscalía')}
          ${campo('despacho', 'Unidad orgánica / Despacho')}
          ${campo('nombreAnexo', 'Nombre y apellido', 'NOMBRES APELLIDOS')}
          ${campo('cargoAnexo', 'Cargo o función')}
          <label class="campo">Texto con el que empieza cada día<textarea data-p="textoInicial" rows="3">${esc(p.textoInicial)}</textarea></label>
          <div class="fila-campos">${campo('cantidad', 'Cantidad por defecto')}${campo('prioridad', 'Prioridad por defecto')}</div>
          <label class="campo">Frases frecuentes (una por línea; aparecen como botones)<textarea id="frases" rows="8">${esc(E().frases.join('\n'))}</textarea></label></section>
        <section class="caja"><h2>💾 Copias de seguridad</h2>
          <p class="ayuda">Tus datos se guardan en este equipo. Guarda una copia para no perderlos si cambias o pierdes el celular.
            <br><b id="ultima-copia"></b></p>
          <button class="btn primario" id="compartir" style="width:100%;margin-bottom:8px">📤 Enviar copia (correo, WhatsApp…)</button>
          <button class="btn" id="respaldo" style="width:100%;margin-bottom:8px">⬇️ Descargar copia</button>
          <label class="btn archivo">⬆️ Recuperar desde un archivo de copia<input type="file" id="restaurar" accept=".json,application/json"></label></section>
        <section class="caja"><h2>☁️ Copia automática en Google Drive</h2><div id="drive"></div></section>
        <section class="caja"><h2>🔒 Proteger las copias con clave</h2><div id="cifrado"></div></section>
        <section class="caja"><button class="enlace peligro" id="borrar">Borrar todos los datos de este equipo</button></section>
        <p class="ayuda centro">Mis reportes · versión ${VERSION_APP} · funciona sin internet una vez instalada</p>
      </main>`;
    $$('[data-p]').forEach(i => i.addEventListener('input', () => {
      p[i.dataset.p] = i.type === 'time' ? i.value : i.value; C.guardar();
    }));
    const marcarLetra = () => { const v = aplicarLetra(); $$('[data-letra]').forEach(b => b.classList.toggle('activo', b.dataset.letra === v)); };
    $$('[data-letra]').forEach(b => b.addEventListener('click', () => { try { localStorage.setItem(K_LETRA, b.dataset.letra); } catch (e) { /* nada */ } marcarLetra(); }));
    marcarLetra();
    $('#frases').addEventListener('input', e => {
      E().frases = e.target.value.split('\n').map(x => x.replace(/\s+$/, ' ').replace(/^\s+/, '')).filter(x => x.trim());
      C.guardar();
    });
    $('#importar').addEventListener('change', async e => {
      const out = $('#resultado'); out.innerHTML = '<p class="ayuda">Leyendo…</p>';
      let msg = '';
      for (const file of e.target.files) {
        try {
          const r = await Importar.importarArchivo(file);
          msg += `<p>✔ <b>${esc(file.name)}</b>: ${r.meses.length} mes(es) de asistencia, ${r.semanas.length} semana(s) del Anexo 4.</p>`;
          r.errores.forEach(x => { msg += `<p class="peligro">⚠ ${esc(x)}</p>`; });
        } catch (err) { console.error(err); msg += `<p class="peligro">✖ ${esc(file.name)}: no se pudo leer.</p>`; }
      }
      out.innerHTML = msg; e.target.value = '';
      $$('[data-p]').forEach(i => { i.value = E().perfil[i.dataset.p] || ''; });
    });
    const fecha = t => new Date(t).toLocaleString('es-PE', { day: 'numeric', month: 'long', hour: '2-digit', minute: '2-digit' });
    const pintarUltima = () => { const u = Respaldo.ultimaCopia(); $('#ultima-copia').textContent = u ? `Última copia: ${fecha(u)}` : 'Todavía no hay ninguna copia.'; };
    pintarUltima();
    $('#compartir').addEventListener('click', e => conCarga(e.currentTarget, async () => {
      const r = await Respaldo.compartirCopia();
      if (r !== 'cancelada') aviso(r === 'descargada' ? 'Copia descargada ✔' : 'Copia enviada ✔');
      pintarUltima();
    }));
    $('#respaldo').addEventListener('click', async () => { await Respaldo.descargarCopia(); aviso('Copia descargada ✔'); pintarUltima(); });
    const restaurarTexto = async texto => {
      const estado = await Respaldo.leerCopia(texto, pedirClave);
      if (!confirm('Esto reemplaza los datos de este equipo por los de la copia. ¿Continuar?')) return;
      Respaldo.aplicarEstado(estado); aviso('Datos recuperados ✔'); ajustes();
    };
    $('#restaurar').addEventListener('change', async e => {
      const f = e.target.files[0]; e.target.value = ''; if (!f) return;
      try { await restaurarTexto(await f.text()); } catch (err) { alert('No se pudo recuperar: ' + err.message); }
    });

    // Google Drive
    const pintarDrive = () => {
      const caja = $('#drive'); if (!caja) return;
      if (!Respaldo.driveConfigurado()) {
        caja.innerHTML = '<p class="ayuda">Todavía no está disponible: falta activarlo en la configuración de la app. Mientras tanto usa "Enviar copia".</p>';
        return;
      }
      const st = Respaldo.estadoDrive();
      if (!st.activo) {
        caja.innerHTML = `<p class="ayuda">Entra una vez con tu cuenta de Google y la app guardará sola una copia en tu Google Drive cada vez que cambies algo.
          Si cambias de celular, entras con la misma cuenta y recuperas todo.</p>
          <button class="btn primario" id="drive-conectar" style="width:100%">Conectar con mi cuenta de Google</button>`;
        $('#drive-conectar').addEventListener('click', e => conCarga(e.currentTarget, async () => {
          const existente = await Respaldo.conectarDrive();
          const vacio = !Object.keys(E().dias).length && !Object.keys(E().anexo).length;
          if (existente && vacio && confirm('Encontré una copia tuya en Google Drive. ¿Quieres recuperarla en este equipo?')) {
            await restaurarTexto(await Respaldo.textoDesdeDrive());
          } else {
            await Respaldo.sincronizarAhora();
            aviso('Conectado a Google Drive ✔');
          }
          pintarDrive(); pintarUltima();
        }));
        return;
      }
      caja.innerHTML = `<p>✔ <b>Conectado</b>${st.email ? ` con <b>${esc(st.email)}</b>` : ''}. ${st.ultima ? `Última copia en Drive: ${fecha(st.ultima)}` : ''}
          ${st.pendiente ? '<br><span class="peligro">Hay cambios sin subir.</span>' : ''} ${st.error ? `<br><span class="peligro">${esc(st.error)}</span>` : ''}</p>
        <p class="ayuda">El archivo se llama "Mis reportes - copia de seguridad.json" y está en tu Google Drive.</p>
        <div class="mini-botones"><button class="btn chico" id="drive-subir">☁️ Subir ahora</button>
          <button class="btn chico" id="drive-recuperar">⬇️ Recuperar desde Drive</button>
          <button class="btn chico" id="drive-salir">Desconectar</button></div>`;
      $('#drive-subir').addEventListener('click', e => conCarga(e.currentTarget, async () => { await Respaldo.sincronizarAhora(); aviso('Copia subida ✔'); pintarDrive(); pintarUltima(); }));
      $('#drive-recuperar').addEventListener('click', e => conCarga(e.currentTarget, async () => { await restaurarTexto(await Respaldo.textoDesdeDrive()); }));
      $('#drive-salir').addEventListener('click', () => { if (confirm('¿Dejar de guardar copias en Google Drive? La copia que ya está en tu Drive no se borra.')) { Respaldo.desconectarDrive(); pintarDrive(); } });
    };
    pintarDrive();
    Respaldo.alActualizar(() => { if (location.hash.startsWith('#/ajustes')) pintarDrive(); });

    // Cifrado
    const pintarCifrado = () => {
      const caja = $('#cifrado');
      if (!Respaldo.clave()) {
        caja.innerHTML = `<p class="ayuda">Opcional. Las copias (las que envías y las de Google Drive) se guardan cifradas: sin la clave nadie puede leerlas.
          <br><b class="peligro">Importante: si olvidas la clave, esas copias no se pueden abrir. Anótala en un lugar seguro.</b></p>
          <label class="campo">Clave<input type="password" id="clave1" autocomplete="new-password"></label>
          <label class="campo">Repite la clave<input type="password" id="clave2" autocomplete="new-password"></label>
          <button class="btn" id="clave-activar" style="width:100%;margin-top:8px">🔒 Activar clave</button>`;
        $('#clave-activar').addEventListener('click', () => {
          const a = $('#clave1').value, b = $('#clave2').value;
          if (a.length < 6) { alert('Usa una clave de al menos 6 caracteres.'); return; }
          if (a !== b) { alert('Las dos claves no coinciden.'); return; }
          Respaldo.ponerClave(a); Respaldo.alCambiar(); aviso('Clave activada 🔒'); pintarCifrado();
        });
      } else {
        caja.innerHTML = `<p>🔒 <b>Activado.</b> Las copias nuevas se guardan cifradas. Para recuperarlas en otro equipo te pedirá esta clave.</p>
          <div class="mini-botones"><button class="btn chico" id="clave-quitar">Quitar la clave</button></div>`;
        $('#clave-quitar').addEventListener('click', () => {
          if (!confirm('Las próximas copias ya no estarán cifradas. ¿Continuar?')) return;
          Respaldo.ponerClave(''); Respaldo.alCambiar(); pintarCifrado();
        });
      }
    };
    pintarCifrado();
    $('#borrar').addEventListener('click', () => {
      if (!confirm('¿Seguro? Se borrarán todos los días y semanas guardados en este equipo.')) return;
      C.estado = C.estadoVacio(); C.guardar(); aviso('Datos borrados'); ajustes();
    });
  }

  /* ---------- Rutas ---------- */
  let hashActual = location.hash;
  function ruta() {
    if (sucio) {
      if (!confirm('Tienes cambios sin guardar en el Anexo 4. ¿Salir sin guardar?')) { history.replaceState(null, '', hashActual || '#/'); return; }
      sucio = false;
    }
    hashActual = location.hash;
    const h = location.hash.replace(/^#\/?/, '').split('/');
    window.scrollTo(0, 0);
    if (h[0] === 'asistencia' && /^\d{4}-\d{2}$/.test(h[1] || '')) { const [y, m] = h[1].split('-').map(Number); return asistencia(y, m - 1); }
    if (h[0] === 'anexo' && /^\d{4}-\d{2}-\d{2}$/.test(h[1] || '')) {
      const k = /^[0-6]$/.test(h[2] || '') ? +h[2] : -1;
      anexo(C.iso(C.lunesDe(C.deIso(h[1]))), k);
      if (k >= 0) { const el = $(`.dia-anexo[data-k="${k}"]`); if (el) el.scrollIntoView({ block: 'start' }); }
      return;
    }
    if (h[0] === 'buscar') return buscar();
    if (h[0] === 'ajustes') return ajustes();
    return inicio();
  }
  window.addEventListener('hashchange', ruta);
  window.addEventListener('beforeunload', e => { if (sucio) { e.preventDefault(); e.returnValue = ''; } });
  ruta();

  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    navigator.serviceWorker.register('sw.js').catch(() => {});
    // Cuando llega una versión nueva de la app, se recarga sola (si no hay nada sin guardar)
    const habiaControl = !!navigator.serviceWorker.controller;
    let recargado = false;
    navigator.serviceWorker.addEventListener('controllerchange', () => {
      if (!habiaControl || recargado || sucio || document.querySelector('.fondo')) return;
      recargado = true; location.reload();
    });
  }
})();
