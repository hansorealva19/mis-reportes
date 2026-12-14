/* Datos, fechas, feriados y reglas de llenado (compartido por toda la app) */
(function () {
  'use strict';

  const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO',
    'SETIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
  const MESES3 = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Set', 'Oct', 'Nov', 'Dic'];
  const DIAS = ['DOMINGO', 'LUNES', 'MARTES', 'MIÉRCOLES', 'JUEVES', 'VIERNES', 'SÁBADO'];
  const DIAS_CORTO = ['LU', 'MT', 'MI', 'JU', 'VI', 'SA', 'DO'];

  const COORDINACION = 'COORDINACIÓN CON MI ASISTENTE DE FUNCIÓN FISCAL RESPECTO A LAS TAREAS MÁS URGENTES DEL DÍA.';

  const FRASES_INICIALES = [
    'REVISIÓN DE LA BANDEJA FISCAL',
    'ACTUALIZACIÓN DE LA BANDEJA FISCAL',
    'OFICIOS VARIOS',
    'COORDINACIÓN CON LOS INSTRUCTORES DE LOS CASOS FISCALES',
    'ARCHIVO DE LA C.F N° ',
    'DECLARACIÓN DEL INVESTIGADO C.F N° ',
    'DECLARACIÓN DE LA DENUNCIANTE C.F N° ',
    'DISPOSICIÓN DE AMPLIACIÓN DE LA C.F N° ',
    'AUDIENCIA EXP. N° ',
    'REVISIÓN DE CARPETAS PARA ARCHIVO'
  ];

  const PERFIL_INICIAL = {
    // Reporte de asistencia
    nombreAsistencia: '',
    cargoAsistencia: '',
    dependencia: '',
    // Anexo 4
    organo: '',
    despacho: '',
    nombreAnexo: '',
    cargoAnexo: '',
    // Valores por defecto
    entrada: '08:00',
    salida: '16:45',
    salidaPosturno: '17:00',
    textoInicial: COORDINACION,
    cantidad: '5',
    prioridad: 'A'
  };

  const CLAVE = 'registro-fiscal-v1';

  /* ---------- Fechas ---------- */
  const pad = n => String(n).padStart(2, '0');
  const iso = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const deIso = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
  const sumarDias = (d, n) => { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); return x; };
  const lunesDe = d => sumarDias(d, -((d.getDay() + 6) % 7));
  const diasDelMes = (y, m) => new Date(y, m + 1, 0).getDate(); // m: 0-11
  const hoy = () => { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); };

  function nombreMes(m) { return MESES[m].charAt(0) + MESES[m].slice(1).toLowerCase(); }

  /* ---------- Feriados oficiales del Perú ---------- */
  function domingoPascua(y) {
    const a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4;
    const f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3);
    const h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4;
    const l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
    const mes = Math.floor((h + l - 7 * m + 114) / 31), dia = ((h + l - 7 * m + 114) % 31) + 1;
    return new Date(y, mes - 1, dia);
  }
  const cacheFeriados = {};
  function feriadosDelAnio(y) {
    if (cacheFeriados[y]) return cacheFeriados[y];
    const f = {};
    const fijo = (m, d, n) => { f[`${y}-${pad(m)}-${pad(d)}`] = n; };
    fijo(1, 1, 'AÑO NUEVO');
    const p = domingoPascua(y);
    f[iso(sumarDias(p, -3))] = 'JUEVES SANTO';
    f[iso(sumarDias(p, -2))] = 'VIERNES SANTO';
    fijo(5, 1, 'DÍA DEL TRABAJO');
    fijo(6, 7, 'BATALLA DE ARICA Y DÍA DE LA BANDERA');
    fijo(6, 29, 'SAN PEDRO Y SAN PABLO');
    fijo(7, 23, 'DÍA DE LA FUERZA AÉREA DEL PERÚ');
    fijo(7, 28, 'FIESTAS PATRIAS');
    fijo(7, 29, 'FIESTAS PATRIAS');
    fijo(8, 6, 'BATALLA DE JUNÍN');
    fijo(8, 30, 'SANTA ROSA DE LIMA');
    fijo(10, 8, 'COMBATE DE ANGAMOS');
    fijo(11, 1, 'DÍA DE TODOS LOS SANTOS');
    fijo(12, 8, 'INMACULADA CONCEPCIÓN');
    fijo(12, 9, 'BATALLA DE AYACUCHO');
    fijo(12, 25, 'NAVIDAD');
    cacheFeriados[y] = f;
    return f;
  }
  const feriado = s => feriadosDelAnio(Number(s.slice(0, 4)))[s] || null;

  /* ---------- Estado guardado en el teléfono ---------- */
  function estadoVacio() {
    return { version: 1, perfil: { ...PERFIL_INICIAL }, frases: FRASES_INICIALES.slice(), dias: {}, anexo: {},
      completos: { asis: {}, anexo: {} }, completoHasta: COMPLETO_HASTA, modalidad: {} };
  }
  // Todo lo anterior a esta fecha (inclusive) ya se considera completado, salvo que se haya vuelto a editar
  const COMPLETO_HASTA = '2026-12-13';
  // ¿El día está completado? tipo: 'asis' | 'anexo'
  function completo(tipo, s) {
    const c = estado.completos && estado.completos[tipo];
    if (c && c[s] !== undefined) return !!c[s];
    // Asistencia: sábados y domingos se dan por completados (salvo que se editen después)
    if (tipo === 'asis') { const g = deIso(s).getDay(); if (g === 0 || g === 6) return true; }
    return !!estado.completoHasta && s <= estado.completoHasta;
  }
  function marcarCompleto(tipo, s, valor) {
    if (!estado.completos) estado.completos = { asis: {}, anexo: {} };
    if (!estado.completos[tipo]) estado.completos[tipo] = {};
    estado.completos[tipo][s] = !!valor;
  }
  let estado = estadoVacio();
  function cargar() {
    try {
      const raw = localStorage.getItem(CLAVE);
      if (raw) {
        const e = JSON.parse(raw);
        estado = { ...estadoVacio(), ...e, perfil: { ...PERFIL_INICIAL, ...(e.perfil || {}) } };
        if (!estado.completos) estado.completos = { asis: {}, anexo: {} };
        if (!estado.modalidad) estado.modalidad = {};
      }
    } catch (err) { console.warn('No se pudo leer los datos guardados', err); }
    return estado;
  }
  function guardar() {
    try {
      localStorage.setItem(CLAVE, JSON.stringify(estado));
      if (window.Respaldo) window.Respaldo.alCambiar();
      return true;
    }
    catch (err) { console.error(err); return false; }
  }

  /* ---------- Asistencia ---------- */
  const TIPOS = {
    normal: { nombre: 'Normal', horas: true },
    turno: { nombre: 'Turno', horas: true },
    posturno: { nombre: 'Posturno', horas: true },
    vacaciones: { nombre: 'Vacaciones', horas: false },
    licencia: { nombre: 'Licencia por enfermedad', horas: false },
    feriado: { nombre: 'Feriado', horas: false },
    otro: { nombre: 'Permiso / otro', horas: true }
  };

  const minutos = t => { if (!t) return null; const [h, m] = t.split(':').map(Number); return h * 60 + m; };

  function textoResolucion(res) {
    res = (res || '').trim();
    if (!res) return '';
    if (/resoluci/i.test(res)) return res;
    if (/^\d{3,7}-\d{4}$/.test(res)) return `Resolución PJFSL-DFL-${res}-PJFS-LIMA`;
    return `Resolución ${res}`;
  }

  // Texto de observaciones que genera cada tipo
  function generarObs(s, d) {
    let base = '';
    if (d.tipo === 'turno') {
      base = `Turno: de ${d.entrada} a ${d.salida}`;
      if (minutos(d.salida) < minutos(d.entrada)) {
        const sig = sumarDias(deIso(s), 1);
        base += ` del ${sig.getDate()} de ${MESES[sig.getMonth()].toLowerCase()}`;
      }
    } else if (d.tipo === 'posturno') base = `Posturno: de ${d.entrada} a ${d.salida}`;
    else if (d.tipo === 'vacaciones') base = ['Vacaciones', textoResolucion(d.res)].filter(Boolean).join(' – ');
    else if (d.tipo === 'licencia') base = ['Licencia por enfermedad', textoResolucion(d.res)].filter(Boolean).join(' – ');
    else if (d.tipo === 'feriado') base = `FERIADO ${(d.feriadoNombre || feriado(s) || '').toUpperCase()}`.trim();
    const nota = (d.nota || '').trim();
    return [nota, base].filter(Boolean).join('\n');
  }

  // Día "efectivo": lo guardado o lo que corresponde por defecto
  function diaAsistencia(s) {
    const g = estado.dias[s];
    if (g) return { ...g, guardado: true };
    const f = feriado(s);
    if (f) return { tipo: 'feriado', feriadoNombre: f, obs: `FERIADO ${f}`, auto: true };
    return { tipo: 'normal', entrada: estado.perfil.entrada, salida: estado.perfil.salida, obs: '', auto: true };
  }

  /* ---------- Trabajo remoto / presencial ---------- */
  const TIPOS_CON_TRABAJO = ['normal', 'turno', 'posturno', 'otro'];
  // ¿Ese día se trabajó? (no vacaciones, licencia, feriado; sábados y domingos solo con turno/posturno)
  function diaConTrabajo(s) {
    const a = diaAsistencia(s);
    if (!TIPOS_CON_TRABAJO.includes(a.tipo)) return false;
    const g = deIso(s).getDay();
    return !((g === 0 || g === 6) && a.tipo === 'normal');
  }
  // 'remoto' | 'presencial' | '' : solo lo que se marcó en ese día
  function modalidad(s) {
    if (!diaConTrabajo(s)) return '';
    return (estado.modalidad || {})[s] || '';
  }
  function ponerModalidad(s, valor) {
    if (!estado.modalidad) estado.modalidad = {};
    if (valor) estado.modalidad[s] = valor; else delete estado.modalidad[s];
  }
  const TEXTO_MODALIDAD = { remoto: 'TRABAJO REMOTO', presencial: 'TRABAJO PRESENCIAL' };
  const textoModalidad = s => TEXTO_MODALIDAD[modalidad(s)] || '';
  const unir = (...t) => t.map(x => (x || '').trim()).filter(Boolean).join('\n');
  // Observaciones finales del reporte de asistencia (con la modalidad al final)
  function obsAsistencia(s) { return unir(diaAsistencia(s).obs, textoModalidad(s)); }
  // Filas del Anexo 4 para el Excel / impresión (observaciones con la modalidad)
  function filasSemanaFinal(semana) {
    return filasSemana(semana).map((f, k) => {
      const s = iso(sumarDias(deIso(semana), k));
      const t = (f.desc || '').trim();
      if (!t || esAusencia(t)) return f;
      return { ...f, obs: unir(f.obs, textoModalidad(s)) };
    });
  }

  /* ---------- Anexo 4 ---------- */
  function diaAnexo(semana, k) {
    const sem = estado.anexo[semana];
    if (sem && sem.dias && sem.dias[k]) return { ...sem.dias[k], guardado: true };
    return sugerenciaAnexo(semana, k);
  }

  function sugerenciaAnexo(semana, k) {
    const fecha = sumarDias(deIso(semana), k);
    const a = diaAsistencia(iso(fecha));
    const p = estado.perfil;
    const vacio = { desc: '', marca: false, cant: '', prio: '', ind: '', poi: '', obs: '', auto: true };
    if (a.tipo === 'vacaciones') return k < 5 ? { ...vacio, desc: 'VACACIONES', marca: true } : vacio;
    if (a.tipo === 'licencia') return k < 5 ? { ...vacio, desc: 'LICENCIA POR ENFERMEDAD', marca: true } : vacio;
    if (a.tipo === 'feriado') return k < 5 ? { ...vacio, desc: `FERIADO – ${(a.feriadoNombre || feriado(iso(fecha)) || '').toUpperCase()}.` } : vacio;
    const esTurno = a.tipo === 'turno', esPost = a.tipo === 'posturno';
    if (k >= 5 && !esTurno && !esPost) return vacio;
    let desc = p.textoInicial || '';
    let obs = '';
    if (esTurno) { desc = 'TURNO. ' + desc; obs = `TURNO DE ${a.entrada} HORAS A ${a.salida} HORAS`; }
    if (esPost) { desc = 'POSTURNO. ' + desc; obs = `POSTURNO DE ${a.entrada} HORAS A ${a.salida} HORAS`; }
    return { ...vacio, desc, marca: true, cant: p.cantidad, prio: p.prioridad, obs };
  }

  const esAusencia = desc => /^(VACACIONES|LICENCIA|FERIADO)/i.test((desc || '').trim());

  function filasSemana(semana) {
    const filas = [];
    for (let k = 0; k < 7; k++) filas.push(diaAnexo(semana, k));
    return filas;
  }

  // "09 AL 13 DE NOVIEMBRE DE 2026"
  function textoSemana(semana, filas) {
    filas = filas || filasSemana(semana);
    let ultimo = 4;
    if ((filas[6].desc || '').trim()) ultimo = 6;
    else if ((filas[5].desc || '').trim()) ultimo = 5;
    const a = deIso(semana), b = sumarDias(a, ultimo);
    const dd = d => pad(d.getDate());
    if (a.getFullYear() !== b.getFullYear())
      return `${dd(a)} DE ${MESES[a.getMonth()]} DE ${a.getFullYear()} AL ${dd(b)} DE ${MESES[b.getMonth()]} DE ${b.getFullYear()}`;
    if (a.getMonth() !== b.getMonth())
      return `${dd(a)} DE ${MESES[a.getMonth()]} AL ${dd(b)} DE ${MESES[b.getMonth()]} DE ${b.getFullYear()}`;
    return `${dd(a)} AL ${dd(b)} DE ${MESES[b.getMonth()]} DE ${b.getFullYear()}`;
  }

  function hayTrabajo(filas) {
    return filas.some(f => f.marca && (f.desc || '').trim() && !esAusencia(f.desc));
  }

  // Alto de fila según el texto (letra Arial 8): nunca menor que el mínimo del formato
  function altoFila(textos, minimo) {
    let lineas = 1;
    textos.forEach(([t, porLinea]) => {
      const n = String(t || '').split('\n').reduce((a, l) => a + Math.max(1, Math.ceil(l.length / porLinea)), 0);
      lineas = Math.max(lineas, n);
    });
    return Math.max(minimo, Math.round((lineas * 10.5 + 6) * 100) / 100);
  }

  window.Core = {
    altoFila,
    MESES, MESES3, DIAS, DIAS_CORTO, COORDINACION, TIPOS, PERFIL_INICIAL,
    pad, iso, deIso, sumarDias, lunesDe, diasDelMes, hoy, nombreMes, minutos,
    feriado, feriadosDelAnio,
    get estado() { return estado; },
    set estado(e) { estado = e; },
    estadoVacio, cargar, guardar, completo, marcarCompleto,
    generarObs, diaAsistencia, textoResolucion,
    diaAnexo, sugerenciaAnexo, filasSemana, filasSemanaFinal,
    diaConTrabajo, modalidad, ponerModalidad, textoModalidad, obsAsistencia, TEXTO_MODALIDAD, textoSemana, hayTrabajo, esAusencia
  };
})();
