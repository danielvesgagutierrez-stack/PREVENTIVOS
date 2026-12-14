# Actualización 2026-12-11 · v46

Esta versión incluye el panel de usuarios completo, el login simplificado, la
recuperación automática del cronograma desde la pestaña del usuario, la
descarga real del informe y las altas azules que crean una fila nueva sin
mover la fila original.

## 1. Desplegar el backend (obligatorio)

Sin esto, la app v46 no puede crear/editar/eliminar usuarios, recuperar datos
(`accion=datos`) ni guardar las altas reubicadas por `CLAVE REGISTRO`.

1. Abre el Google Sheet del administrador.
2. **Extensiones → Apps Script**.
3. Reemplaza **todo** el contenido de `Code.gs` por el archivo actualizado:
   `preventivos-app/apps-script/Code.gs`.
4. Guarda el proyecto.
5. **Implementar → Administrar implementaciones**.
6. En la implementación que ya usa la app, pulsa el lápiz (**Editar**).
7. En **Versión**, elige **Nueva versión**.
8. Pulsa **Implementar** y autoriza los permisos si Google los pide.
9. Conserva la misma URL `/exec`. Si creas una implementación nueva, copia la
   URL nueva en `app.js` (`const URL_WEBAPP = '...'`) antes de compilar.

Comprobación rápida del servidor:

- Abre en el navegador: `URL_EXEC?accion=ping&callback=probar`
- Debe responder algo como `probar({"ok":true,"version":"2026-12-11-v46"})`.
- En la app: **Datos → Google Sheets** debe mostrar la versión del script
  `2026-12-11-v46`.

## 2. Publicar la app web / PWA

Sube a la raíz del repositorio (o a `preventivos-app/`, según cómo esté
configurado GitHub Pages) estos archivos:

- `app.js`
- `sw.js` (caché `prev-v46`)
- `apps-script/Code.gs`
- `.github/workflows/build-apk.yml` (si vas a compilar la APK en GitHub)

La primera vez que se abra después de publicar, el service worker borra la
caché anterior (`prev-v45`) y toma la nueva. Si el teléfono muestra la versión
vieja, cierra la pestaña, vuelve a abrir la app y revisa la versión al pie del
login.

## 3. APK

### Opción A: compilar en GitHub Actions

1. Sube los archivos del punto 2.
2. Ve a **Actions → Compilar APK → Run workflow**.
3. Descarga el artifact `preventivos-apk` y descomprime `app-debug.apk`.
4. Instálala.

La compilación ya instala `@capacitor/filesystem` y `@capacitor/share`, que son
los que permiten guardar/compartir el informe de verdad dentro de la APK.

> **Firma:** la APK que está instalada actualmente se firmó con una clave local
> distinta a la de GitHub. Si Android responde “app no instalada” o “firma
> incompatible”, desinstala la app vieja e instala la nueva. Los datos se
> recuperan solos desde la pestaña del usuario al entrar (siempre que el
> backend v46 ya esté desplegado). No se pierde el cronograma.

### Opción B: APK compilada localmente

Se puede compilar y firmar con la misma clave `udes.keystore` usada para la APK
actual, de modo que se instale **encima** de la app existente sin desinstalar.
El resultado se entrega como `Preventivos-UDES-v46.apk`.

## 4. Qué probar en el teléfono

1. **Login rápido:** con datos guardados solo aparece **Entrar**; el formulario
   manual ya no muestra huella ni “olvidar”. “Olvidar datos guardados” está en
   **Mi cuenta**.
2. **Administración:** crear usuario, editar alias/nombre/cédula/fecha/rol,
   reset, activar/desactivar y eliminar. El admin no puede eliminarse ni
   quitarse el rol a sí mismo, ni dejar el sistema sin administrador activo.
3. **Instalación limpia:** desinstala/instala la APK, entra con una cuenta que
   ya tenga datos en su pestaña y verifica que el cronograma aparece solo, sin
   volver a subir el Excel.
4. **Alta azul reubicada:** en la sala 8 escanea un equipo, marca **ALTA** y
   elige la sala 2. En el Sheet deben quedar **dos** filas: la original de la
   sala 8 intacta y una nueva azul en la sala 2.
5. **Descarga real:** genera el informe y comprueba que el archivo se guarda o
   se comparte (no solo el aviso “Informe listo”). En la APK nueva se usa
   Filesystem + Share; en el navegador se usa compartir o descarga directa.
6. **Aislamiento:** cada usuario sigue viendo y escribiendo únicamente su
   pestaña, aunque la app envíe otro nombre de hoja.

## 5. Si algo falla

- **“Sesión expirada” en todo:** la implementación nueva no quedó publicada o
  se cambió la URL. Revisa el `ping`.
- **No aparecen las acciones nuevas:** el Web App sigue ejecutando el código
  viejo. Crea una **nueva versión** de la implementación (no basta con
  guardar el proyecto).
- **El informe no se guarda en la APK vieja:** esa APK no trae los plugins
  nativos. Instala la APK v46 compilada con el workflow actualizado.
- **El alta azul no aparece:** confirma que el backend v46 está desplegado y
  que la columna oculta `CLAVE REGISTRO` existe en la pestaña del usuario; la
  app la crea/lee automáticamente al cargar y al sincronizar.
