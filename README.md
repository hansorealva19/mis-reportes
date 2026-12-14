# Mis reportes – Asistencia y Anexo 4

App web sencilla (funciona en celular y computadora) para llenar:

- **Reporte de asistencia** (una hoja por mes): horario de entrada y salida, turnos, posturnos, vacaciones, licencias por enfermedad, feriados y permisos.
- **Anexo 4 – Informe de productividad semanal** (una hoja por semana): las tareas de cada día, cantidad, prioridad y observaciones.

Al final descarga los mismos Excel de siempre (mismo diseño, listos para imprimir) o imprime / guarda en PDF directamente desde el celular.

## Cómo se usa

1. Abrir la app y entrar a **Ajustes** (⚙). Ahí se puede **importar los Excel anteriores**: la app lee cada hoja y copia los datos (nombre, cargo, días, semanas).
2. **Reporte de asistencia**: elegir el mes y tocar el día que se quiere cambiar (turno, vacaciones, etc.). Los días que no se tocan salen con el horario normal y los feriados oficiales ya vienen marcados. Para vacaciones o licencias de varios días se usa el botón *Vacaciones o licencia de varios días*.
3. **Anexo 4**: elegir la semana. Cada tarjeta es un día (1 = lunes … 5 = viernes; 6 y 7 solo si hubo turno). La app sugiere el texto inicial y toma las vacaciones, licencias, feriados y turnos del reporte de asistencia. Los botones con **+** agregan frases frecuentes.
4. Tocar **Descargar Excel** o **Imprimir / PDF**.

Todo se guarda automáticamente **en el mismo equipo** (no se envía a ningún servidor). Para no perderlos, en *Ajustes → Copias de seguridad*:

- **Enviar copia**: con un toque se manda el archivo de copia por correo, WhatsApp, etc. Si pasa una semana sin copia, la pantalla de inicio lo recuerda.
- **Copia automática en Google Drive**: se activa una sola vez (ver [GUIA-GOOGLE-DRIVE.md](GUIA-GOOGLE-DRIVE.md)).
- **Clave** (opcional): las copias se guardan cifradas (AES-GCM). Si se olvida la clave, esas copias no se pueden abrir.

## Instalar en el celular

Abrir el enlace de la app en Chrome (Android) o Safari (iPhone) y elegir **“Agregar a pantalla principal”** / **“Instalar app”**. Después funciona incluso sin internet.

## Publicar en GitHub Pages

1. Subir el contenido de esta carpeta a un repositorio de GitHub.
2. En el repositorio: *Settings → Pages → Build and deployment → Deploy from a branch*, elegir la rama `main` y la carpeta `/ (root)`.
3. La app queda disponible en `https://<usuario>.github.io/<repositorio>/`.

No necesita instalar nada ni compilar: son archivos estáticos (HTML, CSS y JavaScript).

## Estructura

| Archivo | Para qué sirve |
|---|---|
| `index.html` | Página principal |
| `css/estilos.css` | Diseño de la app y de la vista de impresión |
| `js/core.js` | Fechas, feriados del Perú, reglas de llenado y guardado |
| `js/app.js` | Pantallas de la app |
| `js/excel.js` | Genera los Excel con el formato original |
| `js/importar.js` | Lee los Excel anteriores |
| `js/imprimir.js` | Vista para imprimir o guardar en PDF |
| `sw.js`, `manifest.webmanifest` | Instalación en el celular y uso sin internet |
| `vendor/exceljs.min.js` | Librería [ExcelJS](https://github.com/exceljs/exceljs) (licencia MIT) |

Los feriados incluidos son los feriados nacionales oficiales (Jueves y Viernes Santo se calculan cada año). Los días no laborables que decrete el Gobierno se marcan a mano como *Feriado* con su nombre.
