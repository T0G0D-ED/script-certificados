# Generador Mensual de Certificados — Edición Personal (Maxi)

> **Rama `maxi-personal`**: versión personal con interfaz moderna (UI/UX v2 con tema Claro/Oscuro), respaldo automático a **Google Drive + envío por Gmail**, cronómetro de rendimiento y detección automática de actualizaciones desde GitHub.  
> La versión estable para producción de tu papá vive separada en la rama **`main`**.

---

## 1. Cómo descargar e instalar cada versión

### A) Descargar **tu versión personal** (`maxi-personal`) — 1 comando en PowerShell
Instala tu edición en `Escritorio\Generador-Certificados-Maxi`, crea el acceso directo **`Generador de Certificados (Maxi)`** (usando `powershell.exe` firmado por Microsoft para evitar bloqueos de *Smart App Control*) y configura la detección automática de actualizaciones de esta rama:

```powershell
irm https://raw.githubusercontent.com/T0G0D-ED/script-certificados/maxi-personal/instalar.ps1 | iex
```

**Alternativa usando Git (si trabajas con el repositorio local):**
```powershell
git clone -b maxi-personal https://github.com/T0G0D-ED/script-certificados.git
```
*(Si ya tienes el repo clonado, solo ejecuta `git checkout maxi-personal` y abre `Abrir-Generador-Certificados.bat`.)*

### B) Descargar la **versión de tu papá** (`main` — Releases oficiales)
```powershell
irm https://raw.githubusercontent.com/T0G0D-ED/script-certificados/main/instalar.ps1 | iex
```

---

## 2. Novedades exclusivas de esta rama (`maxi-personal`)

### Interfaz Moderna (UI/UX v2)
- **Barra lateral de navegación** con 3 vistas dedicadas:
  1. **Certificados**: dashboard principal con 4 tarjetas KPI (*Mes base*, *Mes a generar*, *Estado actual* y *Último tiempo / Nube*).
  2. **Drive y Correo**: respaldo en `.zip`, subida a Google Drive y envío por Gmail.
  3. **Empresas y Carpetas**: creación de nuevas empresas/sucursales y auditoría de carpetas.
- **Buscador instantáneo y filtro por estado** (`Todos`, `Listos para crear`, `Ya existen`, `Con error`) sobre la tabla de certificados.
- **Selector de Tema Claro / Oscuro** persistente (se recuerda automáticamente entre sesiones).
- **Cronómetro en vivo `[mm:ss]` y duración total** al leer, generar y verificar certificados.

### Respaldo `.ZIP` → Google Drive → Correo Gmail (OAuth 2.0 + PKCE seguro)
Desde la pestaña **Drive y Correo** (o el botón morado del menú lateral):
1. **Copia limpia automática:** duplica toda la carpeta de certificados ignorando archivos temporales de Word (`~$*` y `*.tmp`).
2. **Compresión `.zip`:** comprime la copia limpia en `_herramientas\respaldos\` y elimina la copia temporal al instante.
3. **Subida segura a Google Drive (sin ejecutables de terceros):** sube el `.zip` por bloques de 8 MB (*Resumable Upload*) directo a una carpeta dedicada administrada por la app (`CERTIFICADOS PAPA - Respaldos`) y lo comparte de forma **privada** exclusivamente con el correo destinatario (nunca público para todo internet).
4. **Envío por Gmail API oficial:** envía un correo HTML con botón de descarga (si el `.zip` pesa ≤ 20 MB también lo adjunta).
5. **Seguridad moderna (principio de mínimo privilegio, SIN Contraseñas de Aplicación):**
   - Usa **OAuth 2.0 + PKCE (`S256`)** directamente contra las APIs oficiales de Google con **solo 2 permisos mínimos**:
     - `drive.file`: la app **solo** puede subir/administrar sus propios `.zip`; no puede leer ni borrar otros archivos de tu Google Drive.
     - `gmail.send`: la app **solo** puede enviar correos; no puede leer tu bandeja de entrada ni borrar mensajes.
   - Tus credenciales y tokens quedan cifrados localmente con **Windows DPAPI** en `_herramientas/google-oauth-secure.json` (excluido en `.gitignore`, jamás se sube a GitHub) y puedes **revocarlos en 1 clic** con el botón **`Revocar`**.
   - Viene preseleccionado en **Modo Prueba (`parra2002@gmail.com`)** por defecto para evitar envíos accidentales a `fumiclean@gmail.com`.

#### Configuración inicial (3 minutos, gratis, sin tarjeta — solo la primera vez):
1. En [Google Cloud Console](https://console.cloud.google.com/), crea un proyecto personal (ej. `Certificados-Maxi`).
2. En **APIs y servicios → Biblioteca**, habilita **Google Drive API** y **Gmail API**.
3. En **Google Auth Platform → Público** (Pantalla de consentimiento OAuth), elige **Externo** (en modo *Prueba*, no requiere verificación) y agrega `parra2002@gmail.com` en **Usuarios de prueba**.
4. En **Clientes → Crear cliente OAuth** selecciona **App de escritorio** (*Desktop app*) y descarga el archivo **`client_secret_*.json`**.
5. En la app → pestaña **Drive y Correo** → pulsa **`Cargar client_secret.json`**, luego **`Conectar Google`** y prueba con **`Prueba correo`**. *(Puedes mover la carpeta `CERTIFICADOS PAPA - Respaldos` dentro de tu carpeta `CERTIFICADOS PAPA` en Drive cuando quieras y seguirá funcionando igual.)*

### Detección automática de actualizaciones (Modo A — Banner discreto)
- Al abrir la aplicación, consulta GitHub en segundo plano (sin congelar la ventana ni fallar si no hay internet).
- Si detecta un nuevo commit en `maxi-personal`:
  - Muestra un **banner discreto superior** con el resumen del cambio y los botones **`Actualizar ahora`** y **`Ver cambios`**.
  - Si abres desde un clon de Git, ejecuta `git pull --ff-only origin maxi-personal`; si instalaste con el comando rápido sin Git, descarga los scripts actualizados y actualiza `version.json`.
  - **Nunca sobrescribe** tus certificados, inventarios, logs, `mi-config.json`, `rclone.conf` ni `rclone.exe`.
- También incluye un botón **`Buscar actualizaciones`** en la barra lateral para revisar manualmente.

---

## 3. Flujo mensual de certificados

1. Abre la aplicación y verifica la carpeta seleccionada (puedes cambiarla desde **`Cambiar Carpeta...`**).
2. El programa detecta automáticamente el último mes listo en disco.
3. **Paso 1 — Revisar / Simular**: lee los documentos del mes base en Word y valida los folios (`FOLIO Nº`). Si algún documento tiene folio faltante, ofrece capturarlo manualmente. Tolera folios repetidos en el mes origen garantizando folios nuevos 100% correlativos y únicos.
4. **Paso 2 — Crear Certificados**: copia y actualiza cada `.doc` al mes siguiente (incluyendo cambios de año como diciembre → enero), normaliza fechas sin día (`Desde el 01` / `Hasta el 15`) y etiquetas de mes/año, y verifica cada archivo guardado reabriéndolo en Word.
5. **Deshacer Mes Creado**: requiere doble confirmación (la segunda escribiendo `BORRAR`) y elimina únicamente los archivos creados en ese mes.

---

## 4. Estructura de archivos en esta rama

- **`instalar.ps1`**: instalador de 1 línea para la edición personal (`maxi-personal`).
- **`Abrir-Generador-Certificados.bat`**: lanzador local directo.
- **`_herramientas/`**:
  - `app-certificados.ps1`: interfaz moderna en Windows Forms (Sidebar, KPIs, Claro/Oscuro, Drive y Correo, banner de actualización).
  - `respaldo-drive-correo.ps1`: motor nativo de copia limpia, compresión `.zip`, OAuth 2.0 + PKCE (`drive.file` + `gmail.send`), subida resumible a Drive y envío por Gmail API.
  - `actualizador.ps1`: detector y aplicador híbrido de actualizaciones (`main` vía Releases / `maxi-personal` vía Git o Commit SHA).
  - `version.json`: metadatos locales del canal y commit instalado.
  - `extraer-mes.ps1` / `generar-mes.ps1`: lectura, generación y verificación en Microsoft Word.
  - `nueva-empresa-sucursal.ps1` / `normalizar-carpetas.ps1`: alta de empresas/sucursales y auditoría de carpetas.
  - `icono-maxi.ico`: ícono exclusivo de la edición personal.

---

## 5. Requisitos

- Windows 10/11 con **Microsoft Word** instalado (necesario para editar archivos `.doc` preservando firmas, logos y tablas).
- Cerrar los certificados abiertos en Word antes de ejecutar la generación mensual.
- Conexión a internet solo para subir a Drive, enviar correos o comprobar actualizaciones.
