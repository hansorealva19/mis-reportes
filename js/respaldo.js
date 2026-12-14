/* Copias de seguridad: archivo para compartir, cifrado opcional y respaldo automático en Google Drive */
(function () {
  'use strict';
  const C = window.Core;
  const K_CLAVE = 'registro-fiscal-clave';      // clave de cifrado (solo en este equipo)
  const K_DRIVE = 'registro-fiscal-drive';      // estado de la conexión con Drive
  const K_ULTIMA = 'registro-fiscal-ultima-copia';
  const NOMBRE_DRIVE = 'Mis reportes - copia de seguridad.json';

  const leerJSON = (k, def) => { try { return JSON.parse(localStorage.getItem(k)) || def; } catch (e) { return def; } };
  const escribirJSON = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* sin espacio */ } };

  /* ---------- Cifrado (AES-GCM con clave derivada por PBKDF2) ---------- */
  const b64 = buf => { let s = ''; const u = new Uint8Array(buf); for (let i = 0; i < u.length; i++) s += String.fromCharCode(u[i]); return btoa(s); };
  const deB64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
  const ITERACIONES = 250000;

  async function derivarClave(clave, sal) {
    const base = await crypto.subtle.importKey('raw', new TextEncoder().encode(clave), 'PBKDF2', false, ['deriveKey']);
    return crypto.subtle.deriveKey({ name: 'PBKDF2', salt: sal, iterations: ITERACIONES, hash: 'SHA-256' },
      base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
  }
  async function cifrar(texto, clave) {
    const sal = crypto.getRandomValues(new Uint8Array(16)), iv = crypto.getRandomValues(new Uint8Array(12));
    const k = await derivarClave(clave, sal);
    const datos = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, k, new TextEncoder().encode(texto));
    return { app: 'mis-reportes', version: 1, cifrado: true, iteraciones: ITERACIONES, sal: b64(sal), iv: b64(iv), datos: b64(datos) };
  }
  async function descifrar(sobre, clave) {
    const k = await derivarClave(clave, deB64(sobre.sal));
    try {
      const plano = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: deB64(sobre.iv) }, k, deB64(sobre.datos));
      return new TextDecoder().decode(plano);
    } catch (e) { throw new Error('La clave no es correcta.'); }
  }

  const clave = () => localStorage.getItem(K_CLAVE) || '';
  function ponerClave(v) { if (v) localStorage.setItem(K_CLAVE, v); else localStorage.removeItem(K_CLAVE); }

  /* ---------- Contenido de la copia ---------- */
  async function contenidoCopia() {
    const texto = JSON.stringify({ app: 'mis-reportes', version: 1, fecha: new Date().toISOString(), estado: C.estado });
    return clave() ? JSON.stringify(await cifrar(texto, clave())) : texto;
  }

  // Lee una copia (cifrada o no). pedirClave: función async que devuelve la clave escrita por la persona
  async function leerCopia(texto, pedirClave) {
    let obj = JSON.parse(texto);
    if (obj.cifrado) {
      let k = clave();
      for (let intento = 0; intento < 3; intento++) {
        if (!k) k = await pedirClave(intento > 0);
        if (!k) throw new Error('Se necesita la clave para abrir esta copia.');
        try { obj = JSON.parse(await descifrar(obj, k)); break; }
        catch (e) { k = ''; if (intento === 2) throw e; }
      }
    }
    const estado = obj.estado || obj; // también acepta copias antiguas (solo el estado)
    if (!estado.dias || !estado.anexo) throw new Error('El archivo no es una copia de esta app.');
    return estado;
  }

  function aplicarEstado(estado) {
    C.estado = { ...C.estadoVacio(), ...estado, perfil: { ...C.PERFIL_INICIAL, ...(estado.perfil || {}) } };
    if (!C.estado.completos) C.estado.completos = { asis: {}, anexo: {} };
    C.guardar();
  }

  function marcarCopia() { escribirJSON(K_ULTIMA, Date.now()); }
  const ultimaCopia = () => leerJSON(K_ULTIMA, 0);
  function necesitaRecordatorio() {
    const hayDatos = Object.keys(C.estado.dias).length || Object.keys(C.estado.anexo).length;
    if (!hayDatos || driveActivo()) return false;
    return Date.now() - ultimaCopia() > 7 * 24 * 3600 * 1000;
  }

  const nombreArchivo = () => `Copia mis reportes ${C.iso(C.hoy())}.json`;

  // Opción 1: enviar la copia por correo, WhatsApp, etc. (o descargarla si el equipo no permite compartir)
  async function compartirCopia() {
    const texto = await contenidoCopia();
    const archivo = new File([texto], nombreArchivo(), { type: 'application/json' });
    if (navigator.canShare && navigator.canShare({ files: [archivo] })) {
      try {
        await navigator.share({ files: [archivo], title: 'Copia de seguridad – Mis reportes', text: 'Copia de seguridad de mis reportes' });
        marcarCopia();
        return 'compartida';
      } catch (e) {
        if (e.name === 'AbortError') return 'cancelada';
      }
    }
    descargarTexto(texto, nombreArchivo());
    marcarCopia();
    return 'descargada';
  }
  async function descargarCopia() { descargarTexto(await contenidoCopia(), nombreArchivo()); marcarCopia(); }
  function descargarTexto(texto, nombre) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([texto], { type: 'application/json' }));
    a.download = nombre; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 30000);
  }

  /* ---------- Opción 2: Google Drive ---------- */
  const CLIENT_ID = () => (window.CONFIG && window.CONFIG.GOOGLE_CLIENT_ID || '').trim();
  const driveConfigurado = () => !!CLIENT_ID();
  const estadoDrive = () => leerJSON(K_DRIVE, { activo: false, archivoId: null, ultima: 0, pendiente: false, error: '' });
  const guardarEstadoDrive = s => escribirJSON(K_DRIVE, s);
  const driveActivo = () => driveConfigurado() && estadoDrive().activo;

  let token = null, tokenVence = 0, clienteToken = null, gisCargando = null;
  const avisos = new Set();
  const notificar = () => avisos.forEach(f => { try { f(estadoDrive()); } catch (e) { /* nada */ } });

  function cargarGIS() {
    if (window.google && google.accounts && google.accounts.oauth2) return Promise.resolve();
    if (gisCargando) return gisCargando;
    gisCargando = new Promise((ok, mal) => {
      const s = document.createElement('script');
      s.src = 'https://accounts.google.com/gsi/client'; s.async = true;
      s.onload = () => ok(); s.onerror = () => { gisCargando = null; mal(new Error('No hay conexión con Google.')); };
      document.head.appendChild(s);
    });
    return gisCargando;
  }

  // Pide permiso a Google. Debe llamarse desde un toque de la persona (si no, el navegador bloquea la ventana)
  async function pedirToken(silencioso) {
    await cargarGIS();
    return new Promise((ok, mal) => {
      const correo = estadoDrive().email;
      clienteToken = google.accounts.oauth2.initTokenClient({
        client_id: CLIENT_ID(),
        scope: 'https://www.googleapis.com/auth/drive.file',
        prompt: '',
        ...(correo ? { login_hint: correo } : {}), // con el correo recordado, Google no pide escoger cuenta
        callback: r => {
          if (r.error) return mal(new Error(r.error_description || r.error));
          token = r.access_token; tokenVence = Date.now() + (Number(r.expires_in || 3600) - 60) * 1000;
          ok(token);
        },
        error_callback: e => mal(new Error(e && e.type === 'popup_closed' ? 'Se cerró la ventana de Google.' : 'Google no respondió.'))
      });
      clienteToken.requestAccessToken({ prompt: silencioso && correo ? '' : 'select_account' });
    });
  }
  const tokenValido = () => token && Date.now() < tokenVence;

  async function api(url, opts = {}) {
    const r = await fetch(url, { ...opts, headers: { ...(opts.headers || {}), Authorization: `Bearer ${token}` } });
    if (r.status === 401) { token = null; throw new Error('sesion'); }
    if (!r.ok) throw new Error(`Google Drive respondió ${r.status}`);
    return r;
  }

  // Correo de la cuenta conectada (se guarda para no pedir escoger cuenta la próxima vez)
  async function recordarCorreo() {
    if (estadoDrive().email) return;
    try {
      const r = await api('https://www.googleapis.com/drive/v3/about?fields=user(emailAddress)');
      const j = await r.json();
      const email = j.user && j.user.emailAddress;
      if (email) guardarEstadoDrive({ ...estadoDrive(), email });
    } catch (e) { /* no es indispensable */ }
  }

  async function buscarArchivo() {
    const q = encodeURIComponent(`name='${NOMBRE_DRIVE}' and trashed=false`);
    const r = await api(`https://www.googleapis.com/drive/v3/files?q=${q}&spaces=drive&fields=files(id,modifiedTime)&orderBy=modifiedTime desc`);
    const j = await r.json();
    return j.files && j.files[0] ? j.files[0] : null;
  }

  async function subir() {
    const s = estadoDrive();
    const cuerpo = await contenidoCopia();
    if (!s.archivoId) { const f = await buscarArchivo(); if (f) s.archivoId = f.id; }
    const limite = 'limite_mis_reportes';
    const meta = s.archivoId ? {} : { name: NOMBRE_DRIVE, mimeType: 'application/json' };
    const multipart = `--${limite}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(meta)}\r\n` +
      `--${limite}\r\nContent-Type: application/json\r\n\r\n${cuerpo}\r\n--${limite}--`;
    const url = s.archivoId
      ? `https://www.googleapis.com/upload/drive/v3/files/${s.archivoId}?uploadType=multipart&fields=id`
      : 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id';
    const r = await api(url, { method: s.archivoId ? 'PATCH' : 'POST', headers: { 'Content-Type': `multipart/related; boundary=${limite}` }, body: multipart });
    const j = await r.json();
    guardarEstadoDrive({ ...s, archivoId: j.id, ultima: Date.now(), pendiente: false, error: '' });
    marcarCopia();
  }

  let temporizador = null, subiendo = false;
  // Se llama cada vez que cambian los datos
  function alCambiar() {
    if (!driveActivo()) return;
    guardarEstadoDrive({ ...estadoDrive(), pendiente: true });
    clearTimeout(temporizador);
    temporizador = setTimeout(sincronizarSiSePuede, 4000);
    notificar();
  }
  async function sincronizarSiSePuede() {
    if (!driveActivo() || subiendo || !navigator.onLine || !tokenValido()) { notificar(); return; }
    subiendo = true;
    try { await subir(); } catch (e) {
      guardarEstadoDrive({ ...estadoDrive(), pendiente: true, error: e.message === 'sesion' ? '' : e.message });
    } finally { subiendo = false; notificar(); }
  }
  // Desde un botón: renueva el permiso si hace falta y sube
  async function sincronizarAhora() {
    if (!tokenValido()) await pedirToken(true);
    await recordarCorreo();
    subiendo = true;
    try { await subir(); } finally { subiendo = false; notificar(); }
  }

  async function conectarDrive() {
    if (!driveConfigurado()) throw new Error('El respaldo en Google Drive todavía no está configurado.');
    await pedirToken(false);
    guardarEstadoDrive({ ...estadoDrive(), activo: true, error: '', email: '' });
    await recordarCorreo();
    const existente = await buscarArchivo();
    if (existente) guardarEstadoDrive({ ...estadoDrive(), archivoId: existente.id });
    notificar();
    return existente; // si ya había una copia en Drive, la app puede ofrecer recuperarla
  }
  function desconectarDrive() {
    if (token && window.google && google.accounts) { try { google.accounts.oauth2.revoke(token, () => {}); } catch (e) { /* nada */ } }
    token = null;
    guardarEstadoDrive({ activo: false, archivoId: null, ultima: 0, pendiente: false, error: '' });
    notificar();
  }
  async function textoDesdeDrive() {
    if (!tokenValido()) await pedirToken(!estadoDrive().activo ? false : true);
    const f = estadoDrive().archivoId ? { id: estadoDrive().archivoId } : await buscarArchivo();
    if (!f) throw new Error('No se encontró ninguna copia en Google Drive.');
    const r = await api(`https://www.googleapis.com/drive/v3/files/${f.id}?alt=media`);
    return r.text();
  }

  window.addEventListener('online', () => { if (driveActivo() && estadoDrive().pendiente) sincronizarSiSePuede(); });

  window.Respaldo = {
    clave, ponerClave, compartirCopia, descargarCopia, leerCopia, aplicarEstado,
    ultimaCopia, necesitaRecordatorio, marcarCopia,
    driveConfigurado, driveActivo, estadoDrive, conectarDrive, desconectarDrive, sincronizarAhora,
    textoDesdeDrive, alCambiar, alActualizar: f => avisos.add(f)
  };
})();
