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

### Respaldo `.ZIP` → Google Drive (`CERTIFICADOS PAPA`) → Correo Gmail
Desde la pestaña **Drive y Correo** (o el botón morado del menú lateral):
1. **Copia limpia automática:** duplica toda la carpeta de certificados ignorando archivos temporales de Word (`~$*` y `*.tmp`).
2. **Compresión `.zip`:** comprime la copia limpia en `_herramientas\respaldos\` y elimina la copia temporal al instante.
3. **Subida a Google Drive:** sube el `.zip` directamente a la carpeta **[CERTIFICADOS PAPA](https://drive.google.com/drive/folders/1q9ntLBVal9W9IBVFAgoF66fr4AbVombK)** mediante `rclone` (instalable en 1 clic) con barra de progreso en vivo.
4. **Envío por Gmail SMTP:** obtiene el enlace directo de Drive y envía un correo HTML con botón de descarga (si el `.zip` pesa ≤ 24 MB también lo adjunta; respaldos de ~500 MB van por enlace de Drive para superar el límite de 25 MB de Gmail).
5. **Seguridad:**
   - Viene preseleccionado en **Modo Prueba (`parra2002@gmail.com`)** por defecto para evitar envíos accidentales a `fumiclean@gmail.com`.
   - La Contraseña de Aplicación de Gmail se almacena cifrada localmente con **Windows DPAPI** en `_herramientas/mi-config.json` (excluido en `.gitignore`, jamás se sube a GitHub).

#### Configuración inicial (solo la primera vez):
1. En **Drive y Correo**, pulsa **`Conectar Google Drive (1 clic)`** y autoriza tu cuenta en el navegador.
2. Pulsa **`Configurar Gmail`**, ingresa `parra2002@gmail.com` y una [Contraseña de Aplicación de Google](https://myaccount.google.com/apppasswords) (16 caracteres).
3. Pulsa **`Enviar Prueba (parra2002)`** para validar el envío.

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
  - `respaldo-drive-correo.ps1`: motor de copia limpia, compresión `.zip`, subida a Google Drive vía `rclone` y envío SMTP Gmail.
  - `actualizador.ps1`: detector y aplicador híbrido de actualizaciones (`main` vía Releases / `maxi-personal` vía Git o Commit SHA).
  - `version.json`: metadatos locales del canal y commit instalado.
  - `extraer-mes.ps1` / `generar-mes.ps1`: lectura, generación y verificación en Microsoft Word.
  - `nueva-empresa-sucursal.ps1` / `normalizar-carpetas.ps1`: alta de empresas/sucursales y auditoría de carpetas.
  - `icono-certificados.ico`: ícono oficial de la aplicación.

---

## 5. Requisitos

- Windows 10/11 con **Microsoft Word** instalado (necesario para editar archivos `.doc` preservando firmas, logos y tablas).
- Cerrar los certificados abiertos en Word antes de ejecutar la generación mensual.
- Conexión a internet solo para subir a Drive, enviar correos o comprobar actualizaciones.
