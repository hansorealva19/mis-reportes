# Activar la copia automática en Google Drive

Se hace **una sola vez** (unos 10 minutos). Es gratis. Al final solo hay que pegar un texto en `js/config.js`.

> Qué permiso pide la app: `drive.file`. Con ese permiso la app **solo puede ver y modificar los archivos que ella misma creó** en el Drive (la copia de seguridad). No puede leer ningún otro archivo del Drive.

## 1. Crear el proyecto
1. Entra a <https://console.cloud.google.com/> con tu cuenta de Google (puede ser la tuya; no tiene que ser la de tu mamá).
2. Arriba, en el selector de proyectos → **Proyecto nuevo** → nombre: `Mis reportes` → **Crear**. Asegúrate de que quede seleccionado.

## 2. Activar la API de Google Drive
1. Menú ☰ → **APIs y servicios → Biblioteca**.
2. Busca **Google Drive API** → **Habilitar**.

## 3. Pantalla de consentimiento (lo que ve tu mamá al conectar)
1. Menú ☰ → **APIs y servicios → Pantalla de consentimiento de OAuth** (en la consola nueva puede llamarse **Google Auth Platform → Branding / Marca**).
2. Tipo de usuario: **Externo** → Crear.
3. Nombre de la app: `Mis reportes`. Correo de asistencia y correo del desarrollador: tu correo. Guardar.
4. En **Permisos / Data access** → *Agregar permisos* → marca `.../auth/drive.file` → Guardar.
5. En **Público / Audience**:
   - Opción fácil: deja el estado **En prueba** y en **Usuarios de prueba** agrega el correo de Gmail de tu mamá (y el tuyo para probar).
   - O pulsa **Publicar app** para que funcione con cualquier cuenta. Como `drive.file` no es un permiso sensible, no requiere verificación de Google; puede salir un aviso de "app no verificada" la primera vez → *Configuración avanzada → Ir a Mis reportes*.

## 4. Crear el ID de cliente
1. Menú ☰ → **APIs y servicios → Credenciales** (o **Google Auth Platform → Clientes**).
2. **Crear credenciales → ID de cliente de OAuth**.
3. Tipo de aplicación: **Aplicación web**. Nombre: `Mis reportes web`.
4. **Orígenes autorizados de JavaScript** → Agregar URI: `https://hansorealva19.github.io`
   (sin barra al final y sin `/mis-reportes`). Si quieres probar en tu PC, agrega también `http://localhost:8765`.
5. **URIs de redireccionamiento autorizados**: déjalo vacío.
6. **Crear**. Copia el **ID de cliente** (termina en `.apps.googleusercontent.com`). No necesitas el "secreto del cliente".

## 5. Pegarlo en la app
En el repositorio, edita `js/config.js`:

```js
window.CONFIG = {
  GOOGLE_CLIENT_ID: '1234567890-abcdefg.apps.googleusercontent.com'
};
```

Guarda (commit). En 1–2 minutos GitHub Pages se actualiza. El ID de cliente **no es secreto**: está hecho para ir dentro de páginas web, y solo funciona desde el origen que autorizaste.

## 6. En el celular de tu mamá
1. Abre la app (si ya la tenía, ciérrala y ábrela de nuevo para que tome la versión nueva).
2. **Ajustes → Copia automática en Google Drive → Conectar con mi cuenta de Google** → elegir su cuenta → Permitir.
3. Listo: cada vez que cambie algo, la app sube la copia a su Drive (archivo `Mis reportes - copia de seguridad.json`).

**Detalles:**
- Google da permisos que duran ~1 hora. Si la app estuvo cerrada más tiempo, en el inicio aparecerá "Hay cambios que aún no se subieron" con un botón **Subir ahora** (un toque, sin volver a escribir la contraseña).
- **Celular nuevo:** abrir la app → Ajustes → Conectar con la misma cuenta → la app detecta la copia y ofrece recuperarla.
- Si activó la **clave** de las copias, el archivo en Drive va cifrado y para recuperarlo le pedirá esa clave.
