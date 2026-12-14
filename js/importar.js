/* Lee los Excel que ya existen (asistencia o Anexo 4) y los carga en la app */
(function () {
  'use strict';
  const C = window.Core;

  const texto = v => {
    if (v == null) return '';
    if (typeof v === 'object') {
      if (v.richText) return v.richText.map(t => t.text).join('');
      if (v.text != null) return String(v.text);
      if (v.result != null) return String(v.result);
    }
    return String(v);
  };

  function hora(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date) return `${C.pad(v.getUTCHours())}:${C.pad(v.getUTCMinutes())}`;
    if (typeof v === 'number') {
      const t = Math.round((v % 1) * 1440);
      return `${C.pad(Math.floor(t / 60) % 24)}:${C.pad(t % 60)}`;
    }
    const m = String(v).match(/(\d{1,2}):(\d{2})/);
    return m ? `${C.pad(+m[1])}:${m[2]}` : '';
  }

  function fecha(v) {
    if (v instanceof Date) return new Date(v.getUTCFullYear(), v.getUTCMonth(), v.getUTCDate());
    if (typeof v === 'number') { const d = new Date(Date.UTC(1899, 11, 30) + v * 86400000); return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()); }
    const m = texto(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    return m ? new Date(+m[3], +m[2] - 1, +m[1]) : null;
  }

  function resolucion(t) {
    const m = t.match(/PJFSL-DFL-(\d+-\d{4})-PJFS-LIMA/i);
    if (m) return m[1];
    const r = t.match(/Resoluci[oó]n\s+(.+)$/i);
    return r ? r[1].trim() : '';
  }

  function leerAsistencia(ws, resumen) {
    const p = C.estado.perfil;
    const v = (ref) => texto(ws.getCell(ref).value).trim();
    if (!p.nombreAsistencia && v('D6')) p.nombreAsistencia = v('D6');
    if (!p.cargoAsistencia && v('D7')) p.cargoAsistencia = v('D7');
    if (!p.dependencia && v('D8')) p.dependencia = v('D8');
    for (let r = 10; r <= 40; r++) {
      const f = fecha(ws.getCell(`C${r}`).value);
      if (!f) continue;
      const s = C.iso(f);
      const ent = hora(ws.getCell(`D${r}`).value);
      const sal = hora(ws.getCell(`F${r}`).value);
      const obs = texto(ws.getCell(`H${r}`).value).trim();
      const lineas = obs.split('\n').map(x => x.trim()).filter(Boolean);
      let d = null;
      const busca = re => lineas.find(l => re.test(l));
      if (busca(/^vacaciones/i)) d = { tipo: 'vacaciones', res: resolucion(busca(/^vacaciones/i)) };
      else if (busca(/^licencia/i)) d = { tipo: 'licencia', res: resolucion(busca(/^licencia/i)) };
      else if (busca(/^feriado/i)) d = { tipo: 'feriado', feriadoNombre: busca(/^feriado/i).replace(/^feriado\s*/i, '').replace(/\.$/, '').trim() };
      else if (busca(/^turno/i)) d = { tipo: 'turno', entrada: ent, salida: sal };
      else if (busca(/^posturno/i)) d = { tipo: 'posturno', entrada: ent, salida: sal };
      else if (obs || ent !== p.entrada || sal !== p.salida) d = { tipo: 'otro', entrada: ent, salida: sal };
      else if (C.feriado(s)) d = { tipo: 'normal', entrada: ent, salida: sal }; // trabajó en feriado (p. ej. por licencia o turno)
      if (d) {
        if (d.tipo !== 'vacaciones' && d.tipo !== 'licencia' && d.tipo !== 'feriado') {
          d.entrada = d.entrada || ent; d.salida = d.salida || sal;
        }
        const base = C.generarObs(s, { ...d, nota: '' });
        d.nota = lineas.filter(l => l !== base && !(d.tipo !== 'otro' && /^(turno|posturno|vacaciones|licencia|feriado)/i.test(l))).join('\n');
        d.obs = obs;
        C.estado.dias[s] = d;
      } else {
        delete C.estado.dias[s];
      }
      resumen.dias++;
    }
    resumen.meses.push(ws.name);
  }

  const MESNUM = {};
  C.MESES.forEach((m, i) => { MESNUM[m] = i; });
  MESNUM.SEPTIEMBRE = 8;

  function inicioSemana(t) {
    t = t.toUpperCase().replace(/\s+/g, ' ').replace(/(\d)O/g, '$10').replace(/O(\d)/g, '0$1');
    const m = t.match(/(\d{1,2})\s*(?:DE\s+([A-ZÁÉÍÓÚ]+)\s*)?(?:DE\s+(\d{4})\s*)?AL\s+(\d{1,2})\s+DE\s+([A-ZÁÉÍÓÚ]+)\s+DE\s+(\d{4})/);
    if (m) {
      const m2 = MESNUM[m[5]];
      let m1 = m[2] ? MESNUM[m[2]] : m2;
      let y = m[3] ? +m[3] : +m[6];
      if (!m[3] && m1 > m2) y -= 1;
      if (m1 == null || m2 == null) return null;
      return new Date(y, m1, +m[1]);
    }
    const u = t.match(/(\d{1,2})\s+DE\s+([A-ZÁÉÍÓÚ]+)\s+DE\s+(\d{4})/);
    if (u && MESNUM[u[2]] != null) return new Date(+u[3], MESNUM[u[2]], +u[1]);
    return null;
  }

  function leerAnexo(ws, resumen) {
    const p = C.estado.perfil;
    const v = (ref) => texto(ws.getCell(ref).value).trim();
    if (!p.organo && v('C5')) p.organo = v('C5');
    if (!p.despacho && v('C6')) p.despacho = v('C6');
    if (!p.nombreAnexo && v('C7')) p.nombreAnexo = v('C7');
    if (!p.cargoAnexo && v('C8')) p.cargoAnexo = v('C8');
    const ini = inicioSemana(v('C9'));
    if (!ini) { resumen.errores.push(`No entendí la fecha de la hoja "${ws.name}"`); return; }
    const semana = C.iso(C.lunesDe(ini));
    const dias = {};
    for (let r = 14; r <= 20; r++) {
      const desc = v(`B${r}`);
      let k = -1;
      for (let j = 0; j < 7; j++) if (/x/i.test(texto(ws.getCell(r, 3 + j).value))) { k = j; break; }
      const marca = k >= 0;
      if (k < 0) k = r - 14;
      if (!desc && !marca) continue;
      dias[k] = { desc, marca, cant: v(`L${r}`), prio: v(`N${r}`), ind: v(`K${r}`), poi: v(`M${r}`), obs: v(`O${r}`) };
    }
    for (let k = 0; k < 7; k++) if (!dias[k]) dias[k] = { desc: '', marca: false, cant: '', prio: '', ind: '', poi: '', obs: '' };
    C.estado.anexo[semana] = { dias };
    resumen.semanas.push(ws.name);
  }

  async function importarArchivo(file) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await file.arrayBuffer());
    const resumen = { meses: [], semanas: [], dias: 0, errores: [] };
    wb.eachSheet(ws => {
      const a5 = texto(ws.getCell('A5').value).toUpperCase();
      const a2 = texto(ws.getCell('A2').value).toUpperCase();
      if (a5.includes('REPORTE DE ASISTENCIA')) leerAsistencia(ws, resumen);
      else if (a2.includes('ANEXO')) leerAnexo(ws, resumen);
    });
    C.guardar();
    return resumen;
  }

  window.Importar = { importarArchivo };
})();
