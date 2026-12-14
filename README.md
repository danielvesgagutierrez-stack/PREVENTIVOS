# Preventivos UDES — prototipo funcional

App multiusuario para el celular que reemplaza el "pintar de colores" en el Excel.

**Flujo:** cada persona entra con su usuario y contraseña → importa su propio Excel → si tiene varias hojas, elige la del mantenimiento → recorre las dependencias escaneando el código de barras → registra qué encontró, horas y observaciones → al terminar genera un **Excel con el mismo formato del original**, listo para entregar.

Todos usan **la misma Web App y el mismo Google Sheet del administrador**, pero cada cuenta solo puede leer y escribir **su propia pestaña**. El administrador crea las cuentas desde la app; al crear cada una se genera una pestaña vacía y el usuario sube su cronograma desde su teléfono.

| Estado | Color | Cuándo |
|---|---|---|
| `OK` | 🟢 verde | Hecho, sin novedades |
| `NOVEDAD` | 🟠 naranja | Pantalla partida, etc. (texto obligatorio y foto opcional) |
| `AUSENTE` | 🔴 rojo | No se encuentra en la dependencia |
| `ALTA` | 🔵 azul | Está en otra dependencia o es equipo nuevo |

## Cuentas, sesiones y privacidad

- Se entra con **alias + contraseña**. La contraseña inicial que asigna el admin es **la cédula**.
- La sesión se guarda en el teléfono hasta por **90 días**; se valida en cada lectura y escritura.
- **5 intentos fallidos** bloquean la cuenta **15 minutos**. El admin puede hacer **Reset** o desactivarla.
- **Recuperación** desde el login con usuario + cédula + fecha de expedición.
- Cada usuario ve únicamente su pestaña. El backend ignora el nombre de hoja que envíe la app y usa siempre la pestaña de la sesión.
- La pestaña `_USUARIOS` (oculta) guarda las cuentas: contraseñas con hash SHA-256, salt y pepper; nunca en texto plano.
- **Acceso rápido:** si el usuario dejó guardados sus datos, al abrir la app solo aparecen **Entrar** y **Usar otra cuenta**; no hay que volver a escribir el alias. El formulario manual ya no muestra huella ni «olvidar»; esas opciones viven en **Mi cuenta**.
- **Instalación o actualización limpia:** si el teléfono no tiene cronograma local pero la pestaña del usuario sí tiene datos, la app los reconstruye sola al iniciar sesión (`accion=datos`). No hay que volver a subir el Excel.
- **Panel del administrador completo:** crear, editar alias/nombre/cédula/fecha, cambiar rol, reset, activar/desactivar y **eliminar** usuarios. El admin no puede eliminarse, desactivarse ni quitarse el rol a sí mismo, y el sistema no permite quedarse sin administrador activo.

## Reglas del informe final

- **Fecha ejecutada (G):** se llena con la fecha actual automáticamente.
- **Fecha seguimiento (K):** queda **en blanco** (la llena otra persona).
- **Tiempo ejecución (J):** se registra por equipo; la app muestra el total en el resumen.
- **Observaciones (L):** "sin novedades", la novedad escrita, "no se encuentra…" o "Reasignado desde…".
- **Cambio de dependencia (ALTA azul):** si escaneas un equipo en un área distinta a la que aparece en la hoja y lo marcas en azul, **la fila original queda intacta** en su área y se **inserta una fila nueva** en el área de destino. En el informe final se ven las dos: la original sin tocar y la copia azul reubicada, cada una con su propia `CLAVE REGISTRO`.
- Se conservan las columnas A-L del archivo original y se colorea el número de inventario según el estado.
- **Número de inventario en negro:** el fondo de la celda toma el color del estado, pero la fuente siempre se fuerza a negro (tanto al subir el cronograma como al guardar).
- **Equipos nuevos en su área:** al dar de alta o reasignar, el equipo se inserta justo después del último registro real de su misma dependencia (por ejemplo junto a *Antiguo Masira*), no al final. El JS calcula el final real de cada área incluso cuando edificio/piso/oficina vienen en celdas combinadas verticalmente, ignora filas vacías de borde y compara los nombres ignorando tildes y espacios dobles. Si el área cambió mucho de nombre, usa una coincidencia única por edificio/oficina o piso/oficina; solo si hay duda lo deja al final para no escribirlo en un área equivocada. El **informe .xlsx** aplica la misma regla: inserta cada alta dentro de su área, conserva las áreas y fechas que estaban en celdas combinadas y deja el resto del cronograma en su sitio.
- **Escritura verificada:** el backend obtiene las combinaciones reales con `getMergedRanges()` y parte **solo la combinación completa** que toca la fila que se va a escribir (A, B, C, F, G y K son columnas combinadas en el cronograma). Después vuelve a unir el resto para conservar el formato, escribe serial, tipo, fecha, horas, observaciones y fondo, y comprueba que el serial **y el color** quedaron grabados. Si algo falla, lo registra y lo muestra en la app.
- **Diagnóstico visible:** en *Datos → Google Sheets* aparecen la **versión del script**, la hora del último envío, cuántas filas se escribieron y los errores reales de Apps Script. Si la versión dice «sin respuesta» o es anterior a `2026-12-11-v46`, el Web App sigue ejecutando código viejo: hay que crear una **nueva versión** en Implementar → Administrar.
- **Descarga real del informe:** dentro de la APK se guarda con *Filesystem* y se abre el menú *Compartir*; en el navegador se usa la hoja de compartir del sistema o la descarga directa. Ya no se queda solo en el aviso «Informe listo».
- **Sin filas dobles:** si un sync anterior dejó una fila en blanco, el siguiente registro la reutiliza en vez de insertar otra. Tampoco se inserta nada al escanear/buscar un serial que ya está registrado.
- **Escanear no depende del "área actual":** al leer un código la app solo consulta si el serial está en el cronograma y muestra a qué área pertenece según la hoja. Ya no muestra el aviso de "márcalo en azul" por comparar con el área desde la que se entró. Si el serial no está, se ofrece darlo de alta eligiendo la dependencia donde se encontró.

## Estadísticas y pendientes reales

- Los seriales borrados, vacíos, "SS" o no numéricos **no cuentan** como equipo: se listan en **Alertas** y se excluyen de totales y porcentajes.
- El porcentaje solo avanza con lo que se grabó con **Guardar y seguir** (o con un cambio real traído del Sheet). Los colores que trae el Excel original son el **cronograma**, no un registro: una celda sin registro cuenta como **pendiente** aunque el Excel venga coloreado o tenga fecha/semestre rellenos.
- En el envío al Sheet, los pendientes viajan como `PENDIENTE` pero el script **no escribe nada en esas filas**: no les cambia fecha, horas, observaciones ni color. Solo se tocan las filas registradas.

## Estructura

| Archivo | Para qué |
|---|---|
| `index.html`, `styles.css`, `app.js` | La app (sin frameworks ni compilación) |
| `data/equipos.json` | Cronograma de ejemplo (ya no se precarga: cada usuario importa el suyo) |
| `tools/normalize_excel.py` | Convierte un Excel nuevo en JSON desde la PC, con selección de hoja |
| `vendor/` | ZXing (barras/QR), SheetJS (XLSX), JsBarcode (etiquetas) y **ExcelJS** (informe final con estilos), locales para funcionar sin internet |
| `apps-script/Code.gs` | Backend multiusuario: login, sesiones, `_USUARIOS`, panel admin, `pull` y escritura aislada por pestaña |
| `sw.js`, `manifest.webmanifest`, `icons/` | Instalable como app y offline |
| `DESPLIEGUE-v46.md` | Pasos exactos para publicar backend + PWA + APK de la versión v46 |
| `README.md` | Esta guía |

## 1) Probar en la PC

```powershell
cd preventivos-app
python -m http.server 8000
```

Abre <http://localhost:8000>. En `localhost` la cámara funciona. Para probar sin cámara usa el campo "Escribe el serial" (ej. `1020010500072`).

## 2) Usarlo en el celular

La cámara exige HTTPS. Publica la carpeta en **GitHub Pages / Netlify / Cloudflare Pages** (gratis) o expón el servidor con HTTPS (ngrok/localtunnel). Luego abre la URL en el celular → menú → **Agregar a pantalla de inicio**.

> No funciona abriendo el `index.html` con doble clic ni por HTTP a la IP de la PC.

## 3) Subir el cronograma

En Inicio o Datos: **Subir cronograma** → selecciona el `.xlsx`.

- La app detecta qué hojas tienen seriales. Si hay **una sola**, la usa directo. Si hay **varias**, muestra un listado y eliges la de tu mantenimiento (por ejemplo `2026-B`).
- El archivo original se guarda en el teléfono para que el informe final conserve su formato.
- Si el archivo no tiene seriales reconocibles, se muestran todas las hojas para que elijas.

Desde la PC también puedes generar el JSON:

```powershell
python tools/normalize_excel.py "CRONOGRAMA.xlsx" "data/equipos.json"
python tools/normalize_excel.py "CRONOGRAMA.xlsx" "data/equipos.json" --hoja=2026-B
```

Sin `--hoja`, si hay varias hojas con seriales, el script pregunta cuál usar.

## 4) Flujo diario

1. Elige la hoja del mantenimiento al subir el archivo.
2. Áreas → elige la dependencia (queda como área actual).
3. Escanear → la app vibra y abre el equipo con edificio, piso, oficina y tipo.
4. Toca el estado. Si es novedad, escribe qué pasó; si es cambio de dependencia, confirma dónde está; si no se encuentra, déjalo en rojo.
5. Ajusta el tiempo ejecutado (botones rápidos o texto libre) y toca **Guardar y seguir**.
6. Si el serial no existe → **Dar de alta** en azul.
7. Al terminar → **Generar informe final (.xlsx)** en Inicio o Datos.

Todo queda guardado en el teléfono; sincroniza cuando tengas internet si configuraste Google Sheets.

## 5) Google Sheets y cuentas (un solo archivo para todos)

### Preparar el backend (lo hace una vez el administrador)

1. Abre **la hoja de Google Sheets donde quieres guardar todo** → **Extensiones → Apps Script**. Eso asocia el script a ese archivo. Si lo creas en <https://script.google.com> como proyecto independiente, `setup()` creará un spreadsheet nuevo.
2. Borra el `myFunction()` que aparece y pega todo `apps-script/Code.gs`. Guarda.
3. En el selector de funciones elige `setup()` y pulsa **Ejecutar**. Autoriza (Revisar permisos → Configuración avanzada → Ir al proyecto). `setup()` crea la hoja oculta `_USUARIOS` y la cuenta **admin**; **no borra** las hojas que ya existan.
4. Abre **Registro de ejecución** (abajo): allí aparece la **clave temporal** del admin:

   ```
   USUARIO: admin
   CLAVE TEMPORAL: UDES-XXXXXXXX
   ```
   Anótala. Si la olvidas, ejecuta `restablecerAdmin()` y copia la nueva (cierra las sesiones abiertas).
5. **Implementar → Nueva implementación → Aplicación web**. Ejecutar como: **Yo**. Acceso: **Cualquier persona con el enlace**. Copia la URL `https://script.google.com/macros/s/.../exec`.
6. Antes de compilar/entregar la APK, abre `app.js` y pega esa URL en la constante `URL_WEBAPP` (arriba del archivo):

   ```js
   const URL_WEBAPP = 'https://script.google.com/macros/s/AQUI_VA_TU_URL/exec';
   ```

   Guarda el archivo y compila la APK. **Con esto los usuarios no escriben ninguna URL**: instalan, abren y entran con su usuario y contraseña. Si `URL_WEBAPP` queda vacía, el flujo de GitHub **no compila la APK** y muestra este mismo paso como error, para que no se entregue una app que pida la URL.

> **Importante:** si la APK ya trae `URL_WEBAPP` configurada, el usuario final solo instala, abre y entra. La URL solo la ve el administrador. Si algún día hay que cambiarla sin compilar otra APK, el admin entra a **Mi cuenta → Datos** y la edita allí. Para evitar tener que hacerlo, cuando actualices Apps Script usa **Implementar → Gestionar implementaciones → Editar (lápiz) → Nueva versión**: así la URL `/exec` no cambia.

> **Si la URL fija quedó mal (solo admin):** en el login toca **5 veces seguidas** el texto de la versión, al pie de la pantalla. Aparece el campo para corregir el servidor. Los usuarios normales nunca ven ese campo.

### Crear las cuentas (panel del administrador)

En la app entra con `admin` → botón de cuenta (arriba a la derecha) → **Administrar usuarios**.

- **Crear usuario**: alias, nombre completo, cédula, fecha de expedición y rol. Al crearlo se crea en el Sheet una **pestaña vacía con el alias** (ej. `daniel`). La contraseña inicial es **la cédula**.
- El usuario la cambia al entrar en **Mi cuenta → Cambiar mi contraseña**.
- **Editar** permite cambiar alias, nombre, cédula, fecha de expedición y rol. Si el admin cambia su propio alias, la app pide entrar de nuevo. Cambiar el alias **no renombra la pestaña** del Sheet: los datos siguen en la pestaña creada originalmente (la columna `HOJA` de `_USUARIOS` manda).
- **Reset** devuelve la contraseña a la cédula y cierra sus sesiones. **Desactivar** impide entrar y anula el token; **Activar** lo habilita de nuevo. **Eliminar** borra la cuenta (la pestaña del Sheet no se borra).
- El admin no puede eliminarse, desactivarse ni quitarse el rol a sí mismo, y tampoco se puede dejar el sistema sin **al menos un administrador activo**.
- Usa alias cortos, sin espacios ni tildes (`daniel`, `maria`, `jorge`).

### Primer uso de cada usuario

1. Instala la APK. Si la URL quedó fija en `app.js`, **no tiene que escribir nada**: abre la app y pasa directo al login.
2. Entra con su alias y su cédula como contraseña → cámbiala.
3. **Subir cronograma** → elige su Excel y la hoja del mantenimiento (ej. `2026-B`). El archivo queda guardado en el teléfono para generar el informe final.
4. Trabaja normal: escanear, registrar, sincronizar e informe. Todo va a **su pestaña** del Sheet del admin.

> **Si la pestaña del usuario ya tiene datos** (por ejemplo, reinstaló la APK o cambió de teléfono), no necesita volver a subir el Excel: al entrar, la app detecta que no hay cronograma local y lo reconstruye desde su pestaña.

> El nombre de la hoja del Excel (`2026-B`) es solo local. En el Sheet, los datos del usuario viven en la pestaña con su alias (`daniel`). Varios usuarios pueden partir del mismo Excel base; cada uno tendrá su pestaña independiente.

### Recuperar la contraseña

Login → **Olvidé mi contraseña** → usuario + cédula + fecha de expedición + nueva contraseña. Después de **5 intentos fallidos** la cuenta se bloquea **15 minutos**. La cuenta `admin` no se recupera desde ahí: se usa `restablecerAdmin()` en Apps Script.

### Al subir el cronograma

Con la URL y la sesión activas, al elegir la hoja del Excel la app:

1. **Borra y vuelve a crear solo la pestaña del usuario autenticado**. `_USUARIOS`, la pestaña del admin y las de los demás usuarios nunca se tocan.
2. Copia la hoja **tal cual**: valores, fechas, colores de fondo, contraste de fuente, celdas combinadas del encabezado, anchos de columna, altos de fila y fila congelada.
3. Aplica encima **únicamente** los equipos que ese usuario registró con *Guardar y seguir* (al subir un cronograma nuevo el progreso se reinicia).

Si no hay internet en ese momento, la carga queda pendiente y se hace automáticamente al volver la señal o al reabrir la app.

> Las filas que no has registrado **no se tocan**: no se les escribe fecha, horas, observaciones ni color. Por eso el diseño deja de cambiar cada vez que entras o se corre el auto-sync. Solo se descombinan las filas que sí se registraron.

### Sincronización automática (bidireccional)

Cada cuenta usa un **token de sesión**; ya no existe la clave global `udes2026`. El token se valida en cada lectura y escritura, y el backend **siempre usa la pestaña de la sesión**, aunque la app envíe otro nombre de hoja.

- **Al dar *Guardar y seguir*** (o dar de alta un equipo) se envía **solo ese registro**, sin bloquear la pantalla, y se consulta el Sheet en segundo plano.
- **Al escanear o buscar un serial** se traen cambios. Si hay registros en cola, se reenvían **todos en un solo envío**. Varios escaneos seguidos se agrupan en una sola lectura.
- **Al abrir la APK**, **al volver la señal**, **al volver del background** y **cada 2 minutos**, la app envía **solo los equipos registrados que cambiaron** y trae los cambios del Sheet. Si no hay cambios, no envía nada: solo consulta.

Esto antes enviaba las 296 filas (casi todas pendientes) y hacía una lectura por escaneo. Ahora el envío con 0 registros pesa ~0.3 KB, el de 1 registro ~0.6 KB y el auto-sync sin cambios no hace POST. El script también agrupa la escritura de cada fila en 2 llamadas en vez de 11 y devuelve solo las filas registradas.

El script busca el número de inventario en la pestaña del usuario y:

- pinta la celda del serial con el color del estado (verde/ámbar/rojo/azul);
- deja el **número en negro**;
- escribe fecha ejecutada, técnico, semestre, horas y observaciones;
- deja `FECHA SEGUIMIENTO` vacío y conserva `FECHA PROGRAMADA`.

Al traer cambios, la app compara el **contenido completo** de la fila (estado, fecha, horas y observaciones), no solo la fecha. Por eso ahora detecta aunque cambies **solo el color** a verde/azul/rojo o edites una observación sin tocar la fecha: el cambio se aplica igual. También se reconoce **cualquier tono de azul** de la paleta de Google Sheets (azul claro, medio, oscuro, azure, personalizados), no solo el azul exacto; lo mismo para verde, rojo y ámbar. Si **quitas el color** (lo dejas en blanco) de un equipo que ya tenía ejecución, la app lo interpreta como “pendiente” y lo desmarca para que no se cuente. Si pintas un **serial nuevo** que no estaba en el cronograma, la app lo agrega en su dependencia. Aunque el envío falle, la app igual consulta el Sheet y trae los cambios nuevos de otros seriales; solo deja intactos los que tú tenías pendientes de subir. Los colores del cronograma original que no son de la app se ignoran.

El botón **Sincronizar ahora** ya no envía toda la jornada: envía **solo los registros que cambiaron**, en lotes de 40 y con un tiempo de espera mayor. Si no hay cambios, solo consulta el Sheet, así que no debería aparecer "Tiempo de espera agotado". La pestaña **Datos** muestra la última sincronización y un diagnóstico tipo *"Sheet leído: 231 con color · 231 con datos"*.

Si no hay internet, el registro queda en cola en el teléfono y se envía solo al volver la señal. La pestaña **Datos** muestra cuántos registros faltan por enviar.

> La app no lee el Sheet con CORS directo: usa JSONP (`<script>`) para login, recuperación, panel admin y `pull`, porque Apps Script no envía cabeceras CORS. Las escrituras van por POST con el token de sesión. Por eso el despliegue debe ser **"Cualquier persona con el enlace"**. Las hojas viejas `Informe`, `Cambios`, `Resumen` y `_estados` ya no se usan.

### Pruebas automáticas del backend

Con el servidor local encendido (`python -m http.server 8016`), desde la consola del navegador se cargan:

- `tools/mock_test_sync.js`: **112 pasos** con un Google Sheets simulado. Cubre `setup()`, login, creación de usuarios, contraseñas con hash, sesiones, recuperación, reset, desactivación, escritura, colores, fechas, combinadas, altas, altas reubicadas sin mover el original, `pull`, `accion=datos`, panel admin completo (editar, rol, eliminar, protección del propio admin) y **aislamiento entre pestañas** (un usuario no lee ni escribe la de otro).
- `tools/mock_areas_reales.js`: **6 pasos** sobre las **76 áreas reales** del cronograma (primera, intermedia, última y dos altas en la misma área).

Ambos deben terminar en **112/112** y **6/6**, sin filas originales perdidas. El informe final se validó además con el Excel real: las altas quedan dentro de su área, con su color, fecha y serial de equipo, y `FECHA SEGUIMIENTO` vacía.

## 6) Etiquetas

Datos → *Imprimir etiquetas* → filtra por edificio → Generar → imprime en papel adhesivo. Son Code128 con el serial exacto.

## 7) Hacer un APK para el celular

GitHub Actions **no tiene un botón mágico** para compilar APK: solo ejecuta flujos que tú defines en `.github/workflows/*.yml`. Ya dejé uno listo en este proyecto.

### Opción A: GitHub Actions (APK con Capacitor)

1. Sube a GitHub **TODOS los archivos de la app**, no solo el workflow: `index.html`, `app.js`, `styles.css`, `manifest.webmanifest`, `sw.js`, `version.js` y las carpetas `vendor/`, `data/`, `icons/`, además de `.github/workflows/build-apk.yml`. Si falta alguno, el workflow falla a propósito con un mensaje claro.
   - Si tu editor no muestra carpetas ocultas, crea el workflow desde la web: **Add file → Create new file** y en el nombre escribe literalmente `.github/workflows/build-apk.yml`.
   - Debe quedar en la **raíz del repositorio** y en la rama por defecto (`main`/`master`). Si subiste toda la app dentro de una carpeta `preventivos-app/`, el workflow también la detecta.
2. En GitHub entra a la pestaña **Actions**.
3. A la izquierda selecciona **Compilar APK** → botón **Run workflow** → **Run workflow**.
4. Espera 3-6 minutos. Al terminar, en la ejecución aparece **Artifacts → preventivos-apk**.
5. Descarga el `.zip`, extráelo y copia `app-debug.apk` al celular. Ábrelo e instala (hay que permitir "instalar aplicaciones desconocidas").

El APK trae la app completa dentro (no depende de internet), usa la cámara y guarda los datos en el teléfono. Si quieres actualizarlo, repite el paso 3 **después de haber subido los archivos modificados**.

### Cómo saber si el APK instalado es realmente el nuevo

El sello aparece en **Inicio**, justo debajo del nombre del archivo, y también en **Datos → Diagnóstico**. Debe aparecer algo como:

```
App instalada: 2026-12-11-v46 · a1b2c3d · 2026-12-11T11:47Z
```

El texto después del `·` es el **commit de GitHub con el que se compiló**. Si dice `local` o un commit anterior, el celular todavía tiene la APK vieja o el navegador sirvió una copia en caché. En ese caso toca **↻ Forzar actualización (borrar caché y recargar)** y reinstala el APK.

> **Android conserva `localStorage` y la caché del WebView al actualizar una APK.** Por eso los cronogramas y registros de pruebas pueden seguir apareciendo aunque el código sea nuevo. En esta versión multiusuario:
> - las claves de guardado cambiaron a `_v6` y van separadas por usuario (los datos viejos de `_v4`/`_v5` quedan ahí, **no se migran**: se empieza limpio). Si la pestaña del usuario ya tenía datos, se restauran solos al entrar;
> - la URL del Web App y la sesión usan `prev_config_v6` y `prev_sesion_v6`;
> - la APK **no registra service worker** (los archivos ya vienen dentro del paquete) y borra cachés antiguas al abrir;
> - cada compilación usa `https://localhost` y recursos con `?v=<commit>`, así Android no puede reutilizar la caché de una APK anterior.
>
> Si aun así ves información vieja, **desinstala la APK y vuelve a instalarla** (no solo "actualizar"), y comprueba el sello en Inicio. Si el sello dice `local` o un commit anterior, estás abriendo otra APK o un artifact viejo de GitHub Actions.

### Nombre de la pestaña vs. nombre del Excel

- En el Sheet, cada usuario escribe en la pestaña que creó el admin con su **alias** (`daniel`, `maria`…). La app no permite cambiarla.
- El nombre de la hoja del Excel (`2026-B`) se usa **solo en el teléfono** para el informe final y para elegir qué hoja importar.
- Al guardar, el backend **no crea hojas nuevas**: usa la pestaña de la sesión. Si esa pestaña fue borrada en el Sheet, el usuario debe pedir al admin que la vuelva a crear (o crearla vacía con el mismo alias y volver a subir su cronograma).
- Si ves una hoja llamada «Preventivo B 2026» u otra hoja espuria, fue creada por una versión vieja; bórrala en Google Sheets. La versión actual nunca escribe en una pestaña que no sea la del usuario autenticado.

> Para subirlo a Google Play hace falta un APK/AAB **firmado** con tu propia llave y una cuenta de desarrollador; este flujo genera un `debug` listo para uso personal.

### Opción B: PWABuilder (sin tocar Actions)

1. Abre <https://www.pwabuilder.com/>, pega la URL HTTPS de tu PWA publicada y haz clic en **Start**.
2. Elige **Package for app stores → Android → Generate Android package**.
3. Descarga el APK y el archivo `assetlinks.json`.
4. Sube `assetlinks.json` a `https://TU-USUARIO.github.io/.well-known/assetlinks.json` (o a la raíz de tu dominio) para que se instale a pantalla completa sin barra del navegador. Con GitHub Pages en una subcarpeta (`/repo/`) ese archivo debe ir al repositorio `TU-USUARIO.github.io`.

## Límites conocidos

- La descarga real del informe dentro de la APK necesita los plugins nativos **Filesystem** y **Share**. La APK construida con el workflow actual ya los incluye; una APK vieja (anterior a v46) solo muestra el aviso y no guarda el archivo.
- Las fotos se guardan solo en el teléfono; no se suben a Sheets.
- El informe final se genera con ExcelJS a partir del archivo original; si el archivo tiene macros o elementos muy especiales, puede perderse algún detalle decorativo (los datos y colores de la hoja se conservan).
- El cronograma original tiene columnas combinadas (por ejemplo `FECHA EJECUTADA` abarca 20 filas). El informe separa esas celdas para poder escribir fecha, horas y observaciones **por equipo**. `FECHA PROGRAMADA` y `FECHA SEGUIMIENTO` se dejan como estaban (esta última, en blanco).
- La sincronización envía **solo los registros registrados que cambiaron**, en lotes de 40; los pendientes no se escriben.
- Pensado para un equipo pequeño (una pestaña por persona). Cada cuenta ve solo su pestaña y no puede leer ni escribir las de los demás.
- El archivo Excel original y las fotos quedan en el teléfono de cada usuario; al Sheet solo viajan los estados de las filas registradas.
- En celulares con cámara débil, la vista **Escanear** también permite **tomar foto al código** o **elegir una foto** de galería. La app intenta leer el código desde la imagen (BarcodeDetector/ZXing). Si la foto sale borrosa o con reflejo, el campo manual sigue disponible.
- Cada equipo puede guardar el **Serial del equipo** (serial de fábrica/service tag) además del **número de inventario**. El campo aparece al registrar el equipo y se sincroniza al Google Sheet en la columna `SERIAL EQUIPO`; si la hoja no la tiene, el script la crea al final sin tocar el formato existente.
