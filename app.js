/* Preventivos UDES - PWA offline-first
 * El usuario sube el Excel, elige la hoja del mantenimiento y registra por equipo:
 * OK | NOVEDAD | AUSENTE | ALTA (nuevo o reasignado a otra dependencia).
 * El informe final se genera con el formato del archivo original.
 */
(() => {
  'use strict';

  // Las claves cambian con cada versión: Android conserva localStorage al
  // actualizar la APK, así que los datos viejos quedan guardados pero la app
  // nueva arranca limpia y cada usuario carga e importa su propio cronograma.
  const APP_VERSION = '2026-12-11-v46';
  // ══════════ CONFIGURACIÓN DEL ADMINISTRADOR ══════════
  // Pega aquí, entre las comillas, la URL /exec de la Web App de Apps Script.
  // Ejemplo: const URL_WEBAPP = 'https://script.google.com/macros/s/XXXX/exec';
  // Si esta URL está puesta, los usuarios solo abren la app y entran con su
  // usuario y contraseña: nunca ven ni escriben la URL.
  const URL_WEBAPP = 'https://script.google.com/macros/s/AKfycbzdxi22mzMLW9FxFDy2FtvoAXetAKuI-wlpz6YiegE_ETEe-1ZGnH2Mvr8ncMKnNU21EQ/exec';
  const K_BASE = {
    data: 'prev_dataset_v6',
    progress: 'prev_progress_v6',
    config: 'prev_config_v6',
    jornada: 'prev_jornada_v6',
    archivo: 'prev_archivo_v6',
    pendiente: 'prev_pendiente_v6', // claves que no se pudieron enviar (sin internet)
    sync: 'prev_sync_v6',           // resultado de la última sincronización
    cargar: 'prev_cargar_v6',       // cronograma pendiente de subir al Sheet
    firma: 'prev_firma_v6',         // huella de lo ya enviado: evita reenviar lo idéntico
    sesion: 'prev_sesion_v6',       // token de la cuenta que tiene la sesión abierta
  };
  const K_RECORDAR = 'prev_recordar_v5'; // acceso rápido local (usuario/clave recordados)
  const K = { ...K_BASE };
  const K_NS = ['data', 'progress', 'jornada', 'archivo', 'pendiente', 'sync', 'cargar', 'firma'];

  /** Cada cuenta guarda sus datos en su propio espacio dentro del teléfono. */
  function usarNamespace(usuario) {
    const ns = ':' + clave(usuario || 'anon');
    K_NS.forEach((k) => { K[k] = K_BASE[k] + ns; });
  }

  const ESTADOS = {
    OK:        { label: 'Hecho',                    desc: 'Sin novedades',                  argb: 'FF92D050' },
    NOVEDAD:   { label: 'Novedad',                  desc: 'Pantalla partida, etc.',         argb: 'FFFFC000' },
    AUSENTE:   { label: 'No se encuentra',          desc: 'Ya no está en la dependencia',   argb: 'FFFF0000' },
    ALTA:      { label: 'Otra dependencia / nuevo', desc: 'Se reasignó o es equipo nuevo',  argb: 'FF00B0F0' },
    PENDIENTE: { label: 'Pendiente',                desc: 'Sin registrar',                  argb: 'FFE9EEF4' },
  };
  const ORDEN = ['OK', 'NOVEDAD', 'AUSENTE', 'ALTA'];
  const COLUMNAS_POR_DEFECTO = {
    edificio: 0, piso: 1, oficina: 2, serial: 3, tipo: 4, programada: 5,
    ejecutada: 6, tecnico: 7, semestre: 8, duracion: 9, seguimiento: 10,
    observaciones: 11, serialEquipo: 12, clave: 13, headerRow: 0,
  };

  const state = {
    data: null, jornadaId: null, progress: {}, config: {}, archivoMeta: null,
    ruta: '#/inicio', areaActual: null, seleccion: null, seleccionSerial: null,
    horas: '1 hora', filtroEdificio: '', filtroTexto: '', hojas: [],
    ultimoScan: { texto: '', hora: 0 }, filtroTimer: null,
    sesion: null, adminUsuarios: null, adminCargando: false, adminMsg: '',
    adminIntentado: false, adminEdit: '', mostrarUrl: false, loginManual: false,
    restaurando: false,
    bio: { disponible: false, tipo: 'Biometría', nombre: 'huella' },
  };

  const $ = (sel) => document.querySelector(sel);
  const view = $('#view');

  /* ---------------- utilidades ---------------- */

  function esc(v) {
    return String(v ?? '').replace(/[&<>"']/g, (c) =>
      ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }
  function norm(v) { return String(v ?? '').replace(/\s+/g, ' ').trim(); }
  function clave(v) {
    return norm(v).toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/[^A-Z0-9]+/g, '-').replace(/^-|-$/g, '');
  }
  function digitos(v) { return String(v ?? '').replace(/\D/g, ''); }
  function partesFecha(d) {
    const p = new Intl.DateTimeFormat('en-CA', {
      timeZone: 'America/Bogota', year: 'numeric', month: '2-digit', day: '2-digit',
      hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
    }).formatToParts(d || new Date());
    const g = (t) => p.find((x) => x.type === t)?.value || '';
    return { y: g('year'), m: g('month'), d: g('day'), h: g('hour'), min: g('minute') };
  }
  function hoy() { const p = partesFecha(); return `${p.y}-${p.m}-${p.d}`; }
  function hora() { const p = partesFecha(); return `${p.y}-${p.m}-${p.d} ${p.h}:${p.min}`; }
  function leer(k, d) { try { return JSON.parse(localStorage.getItem(k)) ?? d; } catch (_) { return d; } }
  function escribir(k, v) {
    try { localStorage.setItem(k, JSON.stringify(v)); }
    catch (_) { toast('Sin espacio en el teléfono'); }
  }
  let toastTimer;
  function toast(msg) {
    const t = $('#toast'); t.textContent = msg; t.classList.add('show');
    clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('show'), 2800);
  }
  function vibrar(p = 90) { try { navigator.vibrate?.(p); } catch (_) {} }
  function go(hash) { location.hash = hash; }
  function chip(e) { return `<span class="chip ${e}">${ESTADOS[e]?.label || e}</span>`; }
  function horasTexto(h) {
    const n = Number(h);
    if (!n) return 'una hora';
    if (n === 0.5) return '30 minutos';
    if (n === 1) return 'una hora';
    if (n === 1.5) return 'una hora y media';
    if (n === 2) return 'dos horas';
    return n + ' horas';
  }
  /** Convierte texto libre ("media hora", "1,5 horas", etc.) a número. */
  function horasDeTexto(txt) {
    const t = norm(txt);
    if (!t) return 0;
    if (/media hora|30 minutos/i.test(t)) return 0.5;
    if (/hora y media/i.test(t)) return 1.5;
    if (/dos horas/i.test(t)) return 2;
    const m = t.match(/(\d+(?:[.,]\d+)?)/);
    return m ? Number(m[1].replace(',', '.')) : 0;
  }

  /** Identificador único de cada fila de equipo. Normalmente es el serial,
   *  pero un equipo reubicado puede tener una copia con clave propia. */
  function itemKey(it) { return norm(it?.key || it?.serial); }

  /** Completa claves faltantes en cronogramas viejos y evita colisiones. */
  function normalizarClaves() {
    const j = jornada(); if (!j?.items) return;
    const usadas = {};
    for (const it of j.items) {
      let k = norm(it.key) || norm(it.serial);
      if (!k) continue;
      let n = 1;
      while (usadas[k]) { n++; k = k.replace(/#\d+$/, '') + '#' + n; }
      usadas[k] = (usadas[k] || 0) + 1;
      it.key = k;
    }
  }

  /** Clave nueva y única para una fila que se agrega en otra dependencia. */
  function claveNueva(serial, areaId, itemActual) {
    const j = jornada();
    const usadas = new Set((j?.items || []).filter((i) => i !== itemActual).map(itemKey));
    const base = norm(serial) + '#' + String(areaId || 'nueva').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 12);
    let k = base, n = 1;
    while (!k || usadas.has(k)) { n++; k = base + '-' + n; }
    return k;
  }

  function descargar(datos, nombre, mime) {
    const blob = datos instanceof Blob ? datos : new Blob([datos], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = nombre;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 8000);
  }

  function capPlugin(nombre) {
    try { return window.Capacitor?.Plugins?.[nombre] || null; } catch (_) { return null; }
  }
  function blobBase64(blob) {
    return new Promise((res, rej) => {
      const fr = new FileReader();
      fr.onload = () => res(String(fr.result || '').split(',')[1] || '');
      fr.onerror = () => rej(fr.error || new Error('No se pudo leer el archivo'));
      fr.readAsDataURL(blob);
    });
  }

  /** Guarda de verdad en el teléfono: plugin nativo (APK), compartir web o
   *  descarga del navegador. En el WebView de Android el <a download> no basta. */
  async function guardarArchivo(datos, nombre, mime) {
    const blob = datos instanceof Blob ? datos : new Blob([datos], { type: mime });
    const fs = capPlugin('Filesystem');
    const sh = capPlugin('Share');
    if (fs?.writeFile) {
      try {
        const b64 = await blobBase64(blob);
        const w = await fs.writeFile({ path: nombre, data: b64, directory: 'CACHE', recursive: true });
        if (sh?.share) {
          const opt = { title: nombre, dialogTitle: 'Guardar o compartir el informe' };
          if (w?.uri) opt.files = [w.uri];
          await sh.share(opt);
          toast('Informe listo. Elige dónde guardarlo.');
          return true;
        }
        if (w?.uri) { toast('Informe guardado en la app.'); return true; }
      } catch (e) { console.warn('Archivo nativo no disponible:', e); }
    }
    try {
      if (navigator.share && navigator.canShare) {
        const file = new File([blob], nombre, { type: mime });
        if (navigator.canShare({ files: [file] })) {
          await navigator.share({ files: [file], title: nombre });
          return true;
        }
      }
    } catch (e) { console.warn('Compartir no disponible:', e); }
    descargar(blob, nombre, mime);
    toast('Informe listo: revisa las descargas del teléfono.');
    return true;
  }

  /* ---------------- sesión y API ---------------- */

  function tokenSesion() { return state.sesion?.token || ''; }
  function hojaRemota() { return norm(state.sesion?.hoja) || nombreHoja(); }
  function apiUrl() { return norm(state.config.url || URL_WEBAPP); }

  /* ---------------- acceso rápido (recordar / biometría) ---------------- */

  function leerRecordado() {
    const r = leer(K_RECORDAR, null);
    if (!r || !r.usuario) return null;
    return {
      usuario: norm(r.usuario).toLowerCase(),
      passHash: norm(r.passHash),
      bio: !!r.bio,
      nombre: norm(r.nombre),
      credentialId: norm(r.credentialId),
    };
  }
  function guardarRecordado(obj) { escribir(K_RECORDAR, obj); }
  function borrarRecordado() { try { localStorage.removeItem(K_RECORDAR); } catch (_) {} }

  function pluginBiometrico() {
    try { return window.Capacitor?.Plugins?.NativeBiometric || window.NativeBiometric || null; } catch (_) { return null; }
  }
  function bioDisponible() { return !!(state.bio?.disponible || (state.bio?.modo === 'nativo' && pluginBiometrico())); }

  async function detectarBiometria() {
    // APK / Capacitor: usar plugin nativo (huella/Face ID/PIN del dispositivo).
    try {
      const nb = pluginBiometrico();
      if (nb?.isAvailable) {
        const r = await nb.isAvailable();
        if (r?.isAvailable) {
          state.bio.disponible = true;
          state.bio.modo = 'nativo';
          state.bio.tipo = 'Huella o Face ID';
          state.bio.nombre = 'huella o Face ID';
          return;
        }
      }
    } catch (_) { /* seguir con WebAuthn */ }
    // Navegador/PWA: WebAuthn de plataforma.
    try {
      if (!window.PublicKeyCredential?.isUserVerifyingPlatformAuthenticatorAvailable) return;
      const ok = await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable();
      if (!ok) return;
      state.bio.disponible = true;
      state.bio.modo = 'webauthn';
      // Nombre amigable genérico (no podemos detectar huella/face con certeza en web).
      state.bio.tipo = 'Huella o Face ID';
      state.bio.nombre = 'huella o Face ID';
    } catch (_) { /* sin biometría disponible */ }
  }

  function bufB64(buf) {
    const bytes = buf instanceof ArrayBuffer ? new Uint8Array(buf) : new Uint8Array(buf.buffer || []);
    let s = '';
    bytes.forEach((b) => { s += String.fromCharCode(b); });
    return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
  }
  function b64Buf(b64) {
    const s = String(b64 || '').replace(/-/g, '+').replace(/_/g, '/');
    const pad = s.length % 4 ? '='.repeat(4 - (s.length % 4)) : '';
    const bin = atob(s + pad);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out.buffer;
  }
  function randomBuf(n) {
    const b = new Uint8Array(n);
    crypto.getRandomValues(b);
    return b.buffer;
  }

  async function biometriaRegistrar(usuario) {
    if (!bioDisponible()) throw new Error('Este dispositivo no tiene huella o Face ID disponible.');
    if (state.bio?.modo === 'nativo') {
      const nb = pluginBiometrico();
      if (!nb?.verifyIdentity) throw new Error('La biometría nativa no está disponible en esta APK.');
      await nb.verifyIdentity({
        reason: 'Confirma tu huella para activar el acceso rápido',
        title: 'Activar acceso rápido',
        subtitle: 'Preventivos UDES',
        description: 'Usa tu huella o Face ID para entrar más rápido en este teléfono.',
        useFallback: true,
      });
      return { credentialId: 'native' };
    }
    const cred = await navigator.credentials.create({
      publicKey: {
        challenge: randomBuf(32),
        rp: { name: 'Preventivos UDES' },
        user: {
          id: new TextEncoder().encode('prev:' + usuario),
          name: usuario,
          displayName: usuario,
        },
        pubKeyCredParams: [
          { type: 'public-key', alg: -7 },
          { type: 'public-key', alg: -257 },
        ],
        authenticatorSelection: {
          authenticatorAttachment: 'platform',
          userVerification: 'required',
          residentKey: 'preferred',
        },
        timeout: 60000,
        attestation: 'none',
      },
    });
    if (!cred?.rawId) throw new Error('No se pudo activar la huella.');
    return { credentialId: bufB64(cred.rawId) };
  }

  async function biometriaVerificar(credentialId) {
    if (!bioDisponible()) throw new Error('Este dispositivo no tiene huella o Face ID disponible.');
    if (state.bio?.modo === 'nativo' || credentialId === 'native') {
      const nb = pluginBiometrico();
      if (!nb?.verifyIdentity) throw new Error('La biometría nativa no está disponible en esta APK.');
      await nb.verifyIdentity({
        reason: 'Confirma tu huella para entrar',
        title: 'Entrar a Preventivos',
        subtitle: 'Acceso rápido',
        description: 'Usa tu huella o Face ID.',
        useFallback: true,
      });
      return true;
    }
    const opts = {
      publicKey: {
        challenge: randomBuf(32),
        timeout: 60000,
        userVerification: 'required',
      },
    };
    if (credentialId) {
      opts.publicKey.allowCredentials = [{ type: 'public-key', id: b64Buf(credentialId), transports: ['internal'] }];
    }
    const aserto = await navigator.credentials.get(opts);
    if (!aserto) throw new Error('No se confirmó la huella.');
    return true;
  }

  async function activarBiometriaRecordada() {
    const rec = leerRecordado();
    if (!rec?.usuario || !rec?.passHash) return toast('Primero entra con "Recordar mis datos" activado.');
    if (!bioDisponible()) return toast('Este dispositivo no permite huella/Face ID desde la app.');
    try {
      const r = await biometriaRegistrar(rec.usuario);
      guardarRecordado(Object.assign({}, rec, { bio: true, credentialId: r.credentialId }));
      toast('Huella/Face ID activada para entrar más rápido.');
      render();
    } catch (e) {
      const msg = /cancel|abort|not allowed/i.test(e?.message || e?.name || '') ? 'No se activó la huella.' : (e.message || 'No se pudo activar la huella.');
      toast(msg);
    }
  }

  async function entrarConBiometria() {
    const rec = leerRecordado();
    if (!rec?.usuario || !rec?.passHash) return toast('No hay datos guardados. Entra una vez y marca "Recordar mis datos".');
    if (!rec.bio) return toast('La huella no está activada en este teléfono.');
    try {
      await biometriaVerificar(rec.credentialId);
    } catch (e) {
      const msg = /cancel|abort|not allowed/i.test(e?.message || e?.name || '') ? 'Huella cancelada.' : (e.message || 'No se pudo verificar la huella.');
      return toast(msg);
    }
    await hacerLogin(rec.usuario, rec.passHash, true);
  }

  async function entrarRapidoGuardado() {
    const rec = leerRecordado();
    if (!rec?.usuario || !rec?.passHash) return toast('No hay datos guardados.');
    await hacerLogin(rec.usuario, rec.passHash, true);
  }

  /** Texto corto del servidor para mostrarlo al administrador. */
  function hostServidor() {
    const u = apiUrl();
    if (!u) return 'sin configurar';
    try { return new URL(u).host || u; } catch (_) { return u; }
  }

  /** SHA-256 de la contraseña: la clave nunca viaja en texto plano. */
  async function passHash(texto) {
    if (!window.crypto?.subtle) throw new Error('Abre la app por HTTPS para poder iniciar sesión');
    const datos = new TextEncoder().encode(String(texto));
    const buf = await crypto.subtle.digest('SHA-256', datos);
    return Array.from(new Uint8Array(buf)).map((b) => b.toString(16).padStart(2, '0')).join('');
  }

  let apiSeq = 0;
  /** Llamada JSONP con respuesta legible (login, recuperación y panel admin). */
  function jsonpApi(params, timeoutMs) {
    const destino = apiUrl();
    if (!destino) return Promise.reject(new Error('Falta configurar el servidor. Avisa al administrador.'));
    const cb = '__prevApi' + (++apiSeq) + '_' + Date.now();
    return new Promise((res, rej) => {
      const s = document.createElement('script');
      let terminado = false;
      const fin = (ok, valor) => {
        if (terminado) return;
        terminado = true;
        clearTimeout(t);
        try { s.remove(); } catch (_) {}
        try { delete window[cb]; } catch (_) { window[cb] = undefined; }
        if (ok) res(valor); else rej(new Error('No se pudo conectar con el servidor'));
      };
      const t = setTimeout(() => fin(false), timeoutMs || 20000);
      window[cb] = (data) => {
        if (data?.caducada && state.sesion) sesionExpirada('Tu sesión expiró. Entra de nuevo.');
        fin(true, data || { ok: false, error: 'Respuesta vacía' });
      };
      const sep = destino.indexOf('?') >= 0 ? '&' : '?';
      const query = Object.entries(params)
        .filter(([, v]) => v !== undefined && v !== null && v !== '')
        .map(([k, v]) => encodeURIComponent(k) + '=' + encodeURIComponent(v)).join('&');
      s.src = destino + sep + query + '&callback=' + cb + '&t=' + Date.now();
      s.onerror = () => fin(false);
      document.head.appendChild(s);
    });
  }

  function sesionExpirada(msg) {
    if (!state.sesion) return;
    try { localStorage.removeItem(K.sesion); } catch (_) {}
    try { localStorage.setItem('prev_aviso_v5', msg || 'Tu sesión expiró. Entra de nuevo.'); } catch (_) {}
    state.sesion = null;
    location.hash = '#/login';
    setTimeout(() => location.reload(), 250);
  }

  function cerrarSesion(msg, opts) {
    const token = tokenSesion();
    if (token) jsonpApi({ accion: 'logout', token }).catch(() => {});
    state.sesion = null;
    try { localStorage.removeItem(K.sesion); } catch (_) {}
    if (opts?.borrarRecordado) borrarRecordado();
    if (msg) { try { localStorage.setItem('prev_aviso_v5', msg); } catch (_) {} }
    location.hash = '#/login';
    setTimeout(() => location.reload(), 250);
  }

  function entrarSesion(ses) {
    state.sesion = ses;
    escribir(K.sesion, ses);
    try { localStorage.removeItem('prev_aviso_v5'); } catch (_) {}
    usarNamespace(ses.usuario);
  }

  async function hacerLogin(usuarioArg, passHashArg, desdeRapido) {
    const usuario = norm(usuarioArg || $('#loginUsuario')?.value).toLowerCase().replace(/\s+/g, '');
    const passPlano = $('#loginPass')?.value || '';
    const pass = passHashArg || (passPlano ? await passHash(passPlano) : '');
    const recordar = !!$('#loginRecordar')?.checked;
    if (!usuario) return toast('Escribe tu usuario');
    if (!passHashArg && passPlano.length < 4) return toast('Escribe tu contraseña');
    if (!pass) return toast('Escribe tu contraseña');
    toast('Entrando…');
    try {
      const r = await jsonpApi({ accion: 'login', usuario, pass });
      if (!r.ok) {
        if (desdeRapido && /contrase|credencial|bloquead|usuario/i.test(r.error || '')) {
          // Credencial guardada ya no sirve: limpiar para evitar confusión.
          const rec = leerRecordado();
          if (rec?.usuario === usuario) { rec.passHash = ''; rec.bio = false; rec.credentialId = ''; guardarRecordado(rec); render(); }
        }
        return toast(r.error || 'No se pudo entrar');
      }
      entrarSesion({ token: r.token, usuario: r.usuario, nombre: r.nombre,
        rol: r.rol, hoja: r.hoja });
      if (recordar) {
        const previo = leerRecordado() || {};
        const mismo = previo.usuario === r.usuario;
        guardarRecordado({
          usuario: r.usuario,
          nombre: r.nombre || r.usuario,
          passHash: pass,
          bio: mismo ? !!previo.bio : false,
          credentialId: mismo ? (previo.credentialId || '') : '',
        });
      } else if (!passHashArg && !recordar) {
        // Entró manualmente sin guardar: se olvida cualquier acceso rápido previo.
        borrarRecordado();
      }
      location.hash = '#/inicio';
      setTimeout(() => location.reload(), 120);
    } catch (e) { toast(e.message); }
  }

  async function hacerRecuperar() {
    const usuario = norm($('#recUsuario')?.value).toLowerCase().replace(/\s+/g, '');
    const cedula = digitos($('#recCedula')?.value);
    const fecha = $('#recFecha')?.value || '';
    const pass = $('#recPass')?.value || '';
    const pass2 = $('#recPass2')?.value || '';
    if (!usuario) return toast('Escribe tu usuario');
    if (cedula.length < 6) return toast('Escribe tu cédula');
    if (!fecha) return toast('Escribe la fecha de expedición');
    if (pass.length < 4) return toast('La nueva contraseña debe tener al menos 4 caracteres');
    if (pass !== pass2) return toast('Las contraseñas no coinciden');
    try {
      const r = await jsonpApi({ accion: 'recuperar', usuario, cedula, fecha,
        pass: await passHash(pass) });
      if (!r.ok) return toast(r.error || 'No se pudo recuperar la cuenta');
      try { localStorage.setItem('prev_aviso_v5', r.mensaje || 'Contraseña actualizada. Entra de nuevo.'); } catch (_) {}
      location.hash = '#/login';
      setTimeout(() => location.reload(), 120);
    } catch (e) { toast(e.message); }
  }

  async function hacerCambioPass() {
    const actual = $('#passActual')?.value || '';
    const nueva = $('#passNueva')?.value || '';
    const nueva2 = $('#passNueva2')?.value || '';
    if (!actual) return toast('Escribe la contraseña actual');
    if (nueva.length < 4) return toast('La nueva contraseña debe tener al menos 4 caracteres');
    if (nueva !== nueva2) return toast('Las contraseñas no coinciden');
    try {
      const r = await jsonpApi({ accion: 'cambiar', token: tokenSesion(),
        actual: await passHash(actual), pass: await passHash(nueva) });
      if (!r.ok) return toast(r.error || 'No se pudo cambiar la contraseña');
      // La contraseña cambió: el hash guardado ya no sirve.
      const rec = leerRecordado();
      if (rec?.usuario === state.sesion?.usuario) { rec.passHash = ''; rec.bio = false; rec.credentialId = ''; guardarRecordado(rec); }
      cerrarSesion(r.mensaje || 'Contraseña cambiada. Entra de nuevo.');
    } catch (e) { toast(e.message); }
  }

  /** Envía una acción de administración por POST y luego refresca la lista.
   *  Como el POST no-cors no deja leer la respuesta, se comprueba el resultado
   *  en la lista que se vuelve a pedir por JSONP. */
  async function adminEnviar(params, mensaje, verificar) {
    const destino = apiUrl();
    if (!destino) return toast('Falta configurar el servidor. Avisa al administrador.');
    state.adminMsg = '';
    try {
      await postSheet(destino, JSON.stringify(Object.assign({ token: tokenSesion() }, params)));
      state.adminUsuarios = null;
      state.adminIntentado = false;
      // Forzar una consulta nueva: si la lista inicial aún estaba cargando,
      // no se debe validar contra datos viejos y avisar "no se creó".
      const lista = await cargarAdmin(true);
      const aviso = verificar ? verificar(lista || []) : '';
      if (aviso) return toast(aviso);
      if (mensaje) toast(mensaje);
    } catch (e) { toast('No se pudo conectar: ' + e.message); }
  }

  async function cargarAdmin(forzar) {
    if (state.adminCargando && !forzar) return state.adminUsuarios;
    state.adminCargando = true;
    state.adminIntentado = true;
    try {
      const r = await jsonpApi({ accion: 'admin_usuarios', token: tokenSesion() });
      if (r.ok) { state.adminUsuarios = r.usuarios; }
      else if (!r.caducada) toast(r.error || 'No se pudo cargar la lista');
    } catch (e) { toast(e.message); }
    finally { state.adminCargando = false; render(); }
    return state.adminUsuarios;
  }

  /* ---------------- IndexedDB: fotos y archivo original ---------------- */

  function db() {
    return new Promise((res, rej) => {
      const r = indexedDB.open('prev_datos', 2);
      r.onupgradeneeded = () => {
        const d = r.result;
        if (!d.objectStoreNames.contains('fotos')) d.createObjectStore('fotos');
        if (!d.objectStoreNames.contains('archivos')) d.createObjectStore('archivos');
      };
      r.onsuccess = () => res(r.result);
      r.onerror = () => rej(r.error);
    });
  }
  async function idbPoner(tienda, clave, valor) {
    const d = await db();
    return new Promise((res, rej) => {
      const tx = d.transaction(tienda, 'readwrite');
      tx.objectStore(tienda).put(valor, clave);
      tx.oncomplete = res; tx.onerror = () => rej(tx.error);
    });
  }
  async function idbObtener(tienda, clave) {
    try {
      const d = await db();
      return await new Promise((res) => {
        const q = d.transaction(tienda).objectStore(tienda).get(clave);
        q.onsuccess = () => res(q.result || null); q.onerror = () => res(null);
      });
    } catch (_) { return null; }
  }
  function nsDato(valor) {
    return (state.sesion?.usuario ? clave(state.sesion.usuario) + '|' : '') + valor;
  }
  const fotoGuardar = (s, url) => idbPoner('fotos', nsDato(state.jornadaId + '|' + s), url);
  const fotoLeer = (s) => idbObtener('fotos', nsDato(state.jornadaId + '|' + s));
  const archivoGuardar = (blob) => idbPoner('archivos', nsDato('original'), blob);
  const archivoLeer = () => idbObtener('archivos', nsDato('original'));

  /* ---------------- estado ---------------- */

  function guardarProgreso() { escribir(K.progress, state.progress); }
  function guardarDataset() { escribir(K.data, state.data); }
  function jornada() { return state.data?.jornadas?.[0]; }
  // El nombre de la hoja SIEMPRE debe ser explícito. Si se cae al nombre de la
  // jornada ("Preventivo B 2026") el backend crea una hoja nueva y la app
  // parece no ver ningún cambio.
  function nombreHoja() {
    return norm(state.archivoMeta?.hoja) || norm(state.config.hoja) || state.data?.hoja
      || jornada()?.nombre || state.sesion?.hoja || 'Informe';
  }
  function items() { return jornada()?.items || []; }
  function areas() { return state.data?.areas || []; }
  function columnas() {
    // Los cronogramas viejos no traen serialEquipo: se completa con el valor
    // por defecto para no escribir en una columna indefinida.
    return { ...COLUMNAS_POR_DEFECTO, ...(state.data?.columnas || {}) };
  }
  function progreso(jid, serial) { return state.progress[jid]?.[serial] || null; }
  // Solo cuenta lo registrado de verdad (Guardar y seguir / cambio traído del Sheet).
  // Los colores que vienen en el Excel son el cronograma, no un registro real.
  function registradoDe(item) {
    const p = progreso(state.jornadaId, itemKey(item));
    return p && p.registrado ? p.estado : null;
  }
  function estadoDe(item) { return registradoDe(item) || 'PENDIENTE'; }
  function novedadDe(item) { return progreso(state.jornadaId, itemKey(item))?.novedad || item.novedad || ''; }
  function horasDe(item) {
    const p = progreso(state.jornadaId, itemKey(item));
    const porDefecto = Number(String(item.duracion || '').replace(/\D/g, '')) || 1;
    return p?.horas ?? porDefecto;
  }

  function stats() {
    const j = jornada(); const c = { OK: 0, NOVEDAD: 0, AUSENTE: 0, ALTA: 0, PENDIENTE: 0, HORAS: 0 };
    for (const it of j?.items || []) {
      const p = progreso(j.id, itemKey(it)) || {};
      // Un color del Excel NO es un registro: si no se grabó, cuenta como pendiente.
      const e = p.registrado ? p.estado : 'PENDIENTE';
      c[e] = (c[e] || 0) + 1;
      if (e !== 'PENDIENTE') c.HORAS += Number(p.horas || horasDe(it) || 0);
    }
    c.TOTAL = j?.items.length || 0;
    c.HECHOS = c.OK + c.NOVEDAD + c.AUSENTE + c.ALTA;
    return c;
  }
  function statsHtml(s) {
    return `<div class="stats">
      <div class="stat"><b>${s.TOTAL}</b><span>Total</span></div>
      <div class="stat OK"><b>${s.OK}</b><span>Hecho</span></div>
      <div class="stat NOVEDAD"><b>${s.NOVEDAD}</b><span>Novedad</span></div>
      <div class="stat AUSENTE"><b>${s.AUSENTE}</b><span>Ausente</span></div>
      <div class="stat ALTA"><b>${s.ALTA}</b><span>Cambio</span></div>
    </div>`;
  }

  /* ---------------- carga ---------------- */

  async function cargar() {
    // Recupera la sesión guardada y separa los datos por cuenta antes de leer.
    const ses = leer(K.sesion, null);
    state.sesion = ses && ses.token && ses.usuario ? ses : null;
    if (state.sesion) usarNamespace(state.sesion.usuario);
    // La URL del servidor es global; los datos y registros son de cada cuenta.
    // Arranque limpio multiusuario: no se hereda la configuración de la app
    // anterior (URL/token/hoja de un solo usuario). La URL sale de URL_WEBAPP.
    const cfg = leer(K.config, null) || {};
    let url = norm(cfg.url) || URL_WEBAPP;
    // Si se instaló una APK nueva con otra URL fija, esa manda: así un cambio
    // de despliegue no queda tapado por la URL vieja guardada en el teléfono.
    if (URL_WEBAPP && norm(cfg.url) && norm(cfg.urlBase) !== URL_WEBAPP) url = URL_WEBAPP;
    state.config = { url, urlBase: URL_WEBAPP, token: '',
      tecnico: cfg.tecnico || '', hoja: norm(cfg.hoja) || '' };
    if (state.config.url !== norm(cfg.url) || norm(cfg.urlBase) !== URL_WEBAPP) {
      escribir(K.config, state.config);
    }
    state.progress = leer(K.progress, {});
    state.archivoMeta = leer(K.archivo, null);
    const guardado = leer(K.data, null);
    // Arranque limpio: cada usuario importa su propio Excel. Ya no se precarga
    // el cronograma de ejemplo dentro de la APK.
    state.data = guardado?.jornadas?.length ? guardado : null;
    if (state.data?.jornadas?.length) {
      state.jornadaId = state.data.jornadas[0].id;
      normalizarClaves();
    }
    if (!norm(state.config.hoja)) {
      const sugerida = state.archivoMeta?.hoja || state.data?.hoja || '';
      if (sugerida) { state.config.hoja = sugerida; escribir(K.config, state.config); }
    }
  }

  /* ---------------- render ---------------- */

  function rutaActual() { return (location.hash || '#/inicio').split('?')[0]; }
  function partes() { return rutaActual().replace(/^#\/?/, '').split('/'); }
  function areaNombre(id) {
    const a = areas().find((x) => x.id === id);
    return a ? [a.oficina, a.piso, a.edificio].filter(Boolean).join(' · ') : (id || '—');
  }

  function render() {
    detenerEscanner();
    state.ruta = rutaActual();
    const p = partes();
    const publica = p[0] === 'login' || p[0] === 'recuperar';
    if (!state.sesion && !publica) { location.hash = '#/login'; return; }
    if (state.sesion && publica) { location.hash = '#/inicio'; return; }
    const vistas = {
      inicio: viewInicio, areas: viewAreas, area: viewArea, escanear: viewEscanear,
      equipo: viewEquipo, alta: viewAlta, datos: viewDatos, ayuda: viewAyuda,
      etiquetas: viewEtiquetas, 'elegir-hoja': viewElegirHoja,
      login: viewLogin, recuperar: viewRecuperar, cuenta: viewCuenta,
      'cambiar-pass': viewCambiarPass, admin: viewAdmin,
    };
    const fn = vistas[p[0]] || (state.sesion ? viewInicio : viewLogin);
    $('#topbar').hidden = p[0] === 'escanear' || publica;
    const nav = document.getElementById('bottomnav');
    if (nav) nav.hidden = publica;
    const btnCuenta = document.getElementById('btnCuenta');
    if (btnCuenta) btnCuenta.hidden = publica;
    const j = jornada();
    document.getElementById('titulo').textContent = {
      inicio: 'Preventivos', areas: 'Áreas y dependencias', area: p[1] ? areaNombre(decodeURIComponent(p[1])) : 'Área',
      escanear: 'Escanear', equipo: 'Equipo', alta: 'Dar de alta', datos: 'Datos e informe',
      ayuda: 'Cómo se usa', etiquetas: 'Etiquetas', 'elegir-hoja': 'Elegir hoja',
      login: 'Iniciar sesión', recuperar: 'Recuperar contraseña', cuenta: 'Mi cuenta',
      'cambiar-pass': 'Cambiar contraseña', admin: 'Administrar usuarios',
    }[p[0]] || 'Preventivos';
    document.getElementById('subtitulo').textContent = publica
      ? 'Cada persona con su propia hoja'
      : p[0] === 'escanear'
        ? 'Apunta la cámara al código de barras'
        : j ? `${j.nombre} · ${j.tecnico || 'sin técnico'}` : 'Sin cronograma cargado';
    $('#btnBack').hidden = ['inicio', 'areas', 'escanear', 'datos', 'elegir-hoja', 'login', 'recuperar', 'cuenta', 'cambiar-pass', 'admin'].includes(p[0]);
    document.querySelectorAll('#bottomnav button').forEach((b) => {
      b.classList.toggle('active', b.dataset.nav === p[0] || (p[0] === 'equipo' && b.dataset.nav === 'escanear'));
    });
    view.innerHTML = fn(p);
    window.scrollTo(0, 0);
    if (p[0] === 'escanear') setTimeout(iniciarEscanner, 40);
    if (p[0] === 'admin' && state.sesion?.rol === 'admin' && !state.adminUsuarios
      && !state.adminCargando && !state.adminIntentado) {
      setTimeout(() => cargarAdmin(), 30);
    }
    if (p[0] === 'equipo') {
      const id = decodeURIComponent(p[1] || '');
      const it = items().find((i) => itemKey(i) === id) || items().find((i) => i.serial === id);
      fotoLeer(it ? itemKey(it) : id).then((url) => {
        const d = $('#fotoActual');
        if (d && url) d.innerHTML = `<img src="${url}" alt="Foto" style="max-width:100%;border-radius:10px">`;
      });
    }
  }

  /* ---------------- vistas ---------------- */

  function sinDatos() {
    return `<div class="card vacio"><b>No hay cronograma cargado</b>
      Sube tu Excel del mantenimiento para empezar. Cada usuario trabaja en su propia hoja.
      <div class="mt"><button class="btn primary" data-act="subir">⇧ Subir mi cronograma</button></div>
    </div>`;
  }

  function avisoLogin() {
    // Se guarda como texto plano (no JSON), por eso no se usa leer().
    let a = '';
    try { a = localStorage.getItem('prev_aviso_v5') || ''; } catch (_) {}
    // El aviso se conserva hasta que la persona logre entrar, para que no se
    // pierda si la pantalla se vuelve a dibujar o el teléfono recarga.
    return a ? `<div class="aviso-info">${esc(a)}</div>` : '';
  }

  function viewLogin() {
    const sinUrl = !apiUrl();
    const editarUrl = sinUrl || state.mostrarUrl;
    const rec = leerRecordado();
    const puedeRapido = !!(rec?.usuario && rec?.passHash);
    const acceso = puedeRapido && !state.loginManual;
    const mismoUsuario = acceso ? rec.usuario : '';
    return `<div class="login-wrap">
      <div class="login-logo">UDES</div>
      <h1 class="login-title">Preventivos</h1>
      <p class="small muted center">Mantenimiento preventivo de equipos</p>
      ${avisoLogin()}
      <div class="card">
        <h2>Iniciar sesión</h2>
        ${sinUrl ? `<div class="aviso-info">Falta configurar el servidor. Esto lo hace el administrador una sola vez.</div>` : ''}
        ${editarUrl ? `<label class="campo" for="loginUrl">URL del Web App (solo administrador)</label>
          <input class="campo" id="loginUrl" placeholder="https://script.google.com/macros/s/…/exec" value="${esc(state.config.url || URL_WEBAPP || '')}">
          <button class="btn block mt" data-act="guardar-url">Guardar servidor</button>
          ${!sinUrl ? '<button class="btn block mt" data-act="cancelar-url" type="button">Cancelar</button>' : ''}
          <hr class="sep">` : ''}
        ${acceso ? `<div class="aviso-ok">Hola, <b>${esc(rec.nombre || rec.usuario)}</b><br><span class="tiny">@${esc(rec.usuario)}</span></div>
          <button class="btn primary block mt" data-act="entrar-guardado" type="button">Entrar</button>
          <p class="tiny muted center mt">Tus datos ya están guardados en este teléfono.</p>
          <button class="btn as-link block mt" data-act="login-otra" type="button">Usar otra cuenta</button>
        ` : `<label class="campo" for="loginUsuario">Usuario</label>
          <input class="campo" id="loginUsuario" autocapitalize="none" autocomplete="username" placeholder="Ej. daniel" value="${esc(mismoUsuario)}">
          <label class="campo" for="loginPass">Contraseña</label>
          <div class="row">
            <input class="campo grow" id="loginPass" type="password" autocomplete="current-password" placeholder="Tu contraseña">
            <button class="btn sm" data-act="ver-pass" data-target="loginPass" type="button" aria-label="Mostrar contraseña">👁</button>
          </div>
          <label class="check-row mt"><input type="checkbox" id="loginRecordar"> <span>Guardar mis datos para entrar más rápido</span></label>
          <p class="tiny muted mt">Se guarda en este teléfono. No uses esta opción en un teléfono compartido.</p>
          <button class="btn primary block mt" data-act="entrar" type="button">Entrar</button>
          <button class="btn block mt" data-act="go" data-hash="#/recuperar" type="button">Olvidé mi contraseña</button>
          <p class="tiny muted center mt">Si aún no tienes cuenta, pide al administrador que te cree una.</p>`}
      </div>
      <p class="tiny muted center"><span class="version-tap" data-act="version-tap" role="button" tabindex="0" aria-label="Versión de la app">v${esc(APP_VERSION)} · ${esc(window.APP_BUILD || 'local')}</span></p>
    </div>`;
  }

  function viewRecuperar() {
    return `<div class="login-wrap">
      <div class="login-logo">UDES</div>
      <h1 class="login-title">Recuperar contraseña</h1>
      <p class="small muted center">Confirma tu identidad con los datos que registró el administrador.</p>
      <div class="card">
        <h2>Datos de la cuenta</h2>
        <label class="campo" for="recUsuario">Usuario</label>
        <input class="campo" id="recUsuario" autocapitalize="none" autocomplete="username" placeholder="Ej. daniel">
        <label class="campo" for="recCedula">Cédula</label>
        <input class="campo" id="recCedula" inputmode="numeric" autocomplete="off" placeholder="Número de cédula">
        <label class="campo" for="recFecha">Fecha de expedición</label>
        <input class="campo" id="recFecha" type="date">
        <hr class="sep">
        <label class="campo" for="recPass">Nueva contraseña</label>
        <input class="campo" id="recPass" type="password" autocomplete="new-password" placeholder="Mínimo 4 caracteres">
        <label class="campo" for="recPass2">Repite la nueva contraseña</label>
        <input class="campo" id="recPass2" type="password" autocomplete="new-password">
        <button class="btn primary block mt" data-act="recuperar" type="button">Cambiar contraseña</button>
        <button class="btn block mt" data-act="go" data-hash="#/login" type="button">Volver al login</button>
        <p class="tiny muted center mt">Después de varios intentos fallidos la cuenta se bloquea 15 minutos.</p>
      </div>
    </div>`;
  }

  function viewCuenta() {
    const s = state.sesion || {};
    const rec = leerRecordado();
    const mismo = rec?.usuario === s.usuario;
    const bioActiva = !!(mismo && rec?.bio);
    const guardado = !!(mismo && rec?.passHash);
    return `<div class="card"><h2>Mi cuenta</h2>
      <div class="row spread"><div class="grow"><b>${esc(s.nombre || s.usuario || '')}</b>
        <div class="small muted">@${esc(s.usuario || '')} · ${esc(s.rol === 'admin' ? 'Administrador' : 'Usuario')}</div>
        <div class="tiny muted">Hoja asignada: ${esc(s.hoja || '—')}</div></div></div>
      <button class="btn block mt" data-act="go" data-hash="#/cambiar-pass">Cambiar mi contraseña</button>
      ${s.rol === 'admin' ? '<button class="btn primary block mt" data-act="go" data-hash="#/admin">Administrar usuarios</button>' : ''}
      ${s.rol === 'admin' ? `<div class="small muted mt">Servidor: <b>${esc(hostServidor())}</b><br><button class="btn as-link" data-act="go" data-hash="#/datos" type="button">Cambiar URL del servidor (en Datos)</button></div>` : ''}
      <hr class="sep">
      <h3>Acceso rápido en este teléfono</h3>
      <div class="small muted">${guardado ? `Hay datos guardados para <b>@${esc(rec.usuario)}</b>.` : 'No hay datos guardados en este teléfono.'}</div>
      ${bioDisponible() ? `<div class="small muted mt">Huella / Face ID: <b>${bioActiva ? 'activada' : (guardado ? 'disponible, sin activar' : 'actívala después de guardar tus datos')}</b></div>
        ${guardado && !bioActiva ? '<button class="btn block mt" data-act="activar-huella" type="button">Activar huella / Face ID</button>' : ''}
        ${bioActiva ? '<button class="btn block mt" data-act="quitar-huella" type="button">Quitar huella / Face ID</button>' : ''}` : '<div class="tiny muted mt">Este dispositivo/navegador no reporta huella o Face ID disponible.</div>'}
      ${guardado ? '<button class="btn block mt" data-act="olvidar-recordado" type="button">Olvidar datos guardados</button>' : ''}
      <p class="tiny muted mt">La huella solo desbloquea el acceso guardado en este teléfono. Si cambias la contraseña o la cuenta se bloquea, tendrás que entrar con usuario y contraseña.</p>
      <button class="btn block mt" data-act="logout">Cerrar sesión</button>
    </div>`;
  }

  function viewCambiarPass() {
    return `<div class="card"><h2>Cambiar contraseña</h2>
      <label class="campo" for="passActual">Contraseña actual</label>
      <input class="campo" id="passActual" type="password" autocomplete="current-password">
      <label class="campo" for="passNueva">Nueva contraseña</label>
      <input class="campo" id="passNueva" type="password" autocomplete="new-password">
      <label class="campo" for="passNueva2">Repite la nueva contraseña</label>
      <input class="campo" id="passNueva2" type="password" autocomplete="new-password">
      <button class="btn primary block mt" data-act="cambiar-pass" type="button">Guardar contraseña</button>
      <p class="tiny muted center mt">Al cambiarla se cerrará la sesión en este teléfono.</p>
    </div>`;
  }

  function adminEditHtml(usuario) {
    const u = (state.adminUsuarios || []).find((x) => x.usuario === usuario);
    if (!u) return '';
    const esPropia = u.usuario === state.sesion?.usuario;
    return `<div class="card"><div class="row spread"><h2 style="margin:0">Editar @${esc(u.usuario)}</h2>
      <button class="btn sm" data-act="admin-edit-cancel" type="button">Cancelar</button></div>
      <label class="campo" for="edUsuario">Usuario (alias)</label>
      <input class="campo" id="edUsuario" autocapitalize="none" value="${esc(u.usuario)}">
      <label class="campo" for="edNombre">Nombre completo</label>
      <input class="campo" id="edNombre" value="${esc(u.nombre || '')}">
      <label class="campo" for="edCedula">Cédula</label>
      <input class="campo" id="edCedula" inputmode="numeric" autocomplete="off" placeholder="Dejar vacío para conservar la actual (${esc(u.cedula || '—')})">
      <label class="campo" for="edFecha">Fecha de expedición</label>
      <input class="campo" id="edFecha" type="date" value="${esc(u.fecha || '')}">
      ${esPropia ? '<div class="aviso-info mt">Tu propia cuenta no puede perder el rol de administrador ni ser desactivada o eliminada.</div>' : `
        <label class="campo" for="edRol">Rol</label>
        <select class="campo" id="edRol">
          <option value="user" ${u.rol === 'user' ? 'selected' : ''}>Usuario</option>
          <option value="admin" ${u.rol === 'admin' ? 'selected' : ''}>Administrador</option>
        </select>`}
      <button class="btn primary block mt" data-act="admin-edit-save" type="button">Guardar cambios</button>
      ${esPropia && u.usuario ? '<p class="tiny muted mt">Si cambias tu alias, la app pedirá entrar de nuevo.</p>' : ''}
    </div>`;
  }

  function viewAdmin() {
    if (state.sesion?.rol !== 'admin') {
      return `<div class="card vacio"><b>Solo administrador</b>Esta sección es para gestionar las cuentas.</div>`;
    }
    const lista = state.adminUsuarios;
    return `<div class="card"><h2>Crear usuario</h2>
      <p class="small muted">Se crea una pestaña vacía en tu Google Sheet. La contraseña inicial es la cédula; el usuario la cambia al entrar.</p>
      <label class="campo" for="nuUsuario">Usuario (alias)</label>
      <input class="campo" id="nuUsuario" autocapitalize="none" placeholder="Ej. daniel">
      <label class="campo" for="nuNombre">Nombre completo</label>
      <input class="campo" id="nuNombre" placeholder="Ej. Daniel Vélez">
      <label class="campo" for="nuCedula">Cédula</label>
      <input class="campo" id="nuCedula" inputmode="numeric" autocomplete="off">
      <label class="campo" for="nuFecha">Fecha de expedición</label>
      <input class="campo" id="nuFecha" type="date">
      <label class="campo" for="nuRol">Rol</label>
      <select class="campo" id="nuRol"><option value="user">Usuario</option><option value="admin">Administrador</option></select>
      <button class="btn primary block mt" data-act="admin-crear" type="button">Crear usuario y su hoja</button>
      ${state.adminMsg ? `<div class="aviso-ok mt">${esc(state.adminMsg)}</div>` : ''}
    </div>
    ${state.adminEdit ? adminEditHtml(state.adminEdit) : ''}
    <div class="card"><div class="row spread"><h2 style="margin:0">Usuarios (${lista ? lista.length : '…'})</h2>
      <button class="btn sm" data-act="admin-refrescar" type="button">↻</button></div>
      ${!lista ? '<p class="small muted mt">Cargando usuarios…</p>' : `<div class="lista mt">
        ${lista.map((u) => {
          const esPropia = u.usuario === state.sesion?.usuario;
          const otroRol = u.rol === 'admin' ? 'user' : 'admin';
          return `<div class="item admin-item">
          <div class="item-main"><strong>${esc(u.nombre || u.usuario)} ${u.rol === 'admin' ? '<span class="tag">ADMIN</span>' : ''}</strong>
            <small>@${esc(u.usuario)} · hoja ${esc(u.hoja)} · ${esc(u.cedula)}</small>
            <small>${u.activo ? '<span style="color:#16a34a">Activo</span>' : '<span style="color:#b91c1c">Inactivo</span>'}${u.bloqueado ? ' · bloqueado por intentos' : ''}${u.fecha ? ' · exp. ' + esc(u.fecha) : ''}</small></div>
          <div class="admin-actions">
            <button class="btn sm" data-act="admin-editar" data-usuario="${esc(u.usuario)}" type="button">Editar</button>
            ${esPropia ? '<span class="tiny muted">Tu cuenta</span>' : `
              <button class="btn sm" data-act="admin-rol" data-usuario="${esc(u.usuario)}" data-rol="${otroRol}" type="button">${otroRol === 'admin' ? 'Hacer admin' : 'Hacer usuario'}</button>
              <button class="btn sm" data-act="admin-reset" data-usuario="${esc(u.usuario)}" type="button">Reset</button>
              <button class="btn sm" data-act="admin-toggle" data-usuario="${esc(u.usuario)}" data-activo="${u.activo ? '1' : '0'}" type="button">${u.activo ? 'Desactivar' : 'Activar'}</button>
              <button class="btn sm" data-act="admin-eliminar" data-usuario="${esc(u.usuario)}" type="button">Eliminar</button>`}
          </div></div>`;
        }).join('')}
      </div>`}
      <p class="tiny muted mt">Reset deja la contraseña igual a la cédula. Eliminar quita la cuenta; su pestaña queda guardada como respaldo oculto.</p>
    </div>`;
  }

  function viewInicio() {
    if (!state.data) return sinDatos();
    const s = stats(); const j = jornada();
    const totalHoras = Number(s.HORAS.toFixed(1));
    const porEdificio = {};
    for (const it of items()) {
      const e = it.edificio || 'Sin edificio';
      porEdificio[e] ||= { total: 0, hechos: 0 };
      porEdificio[e].total++;
      if (estadoDe(it) !== 'PENDIENTE') porEdificio[e].hechos++;
    }
    const recientes = Object.entries(state.progress[state.jornadaId] || {})
      .sort((a, b) => String(b[1].fecha || '').localeCompare(String(a[1].fecha || ''))).slice(0, 5);
    return `
      <div class="card">
        <h2>Hoja del mantenimiento</h2>
        <div class="row spread"><div class="grow"><b>${esc(j.nombre)}</b>
          <div class="small muted">${esc(state.archivoMeta?.nombre || state.data.fuente || '')} · ${esc(j.tecnico || 'Sin técnico')}</div>
          <div class="tiny muted">${esc(APP_VERSION)} · ${esc(window.APP_BUILD || 'local')}</div></div>
          <button class="btn sm" data-act="subir">Cambiar</button></div>
        <div class="mt">${statsHtml(s)}</div>
        <div class="small muted center mt">${s.HECHOS}/${s.TOTAL} registrados · ${Math.round((s.HECHOS / (s.TOTAL || 1)) * 100)}% · ${totalHoras} h ejecutadas</div>
      </div>
      <div class="btn-grid mb">
        <button class="btn primary" data-act="go" data-hash="#/escanear">◎ Escanear equipo</button>
        <button class="btn" data-act="go" data-hash="#/areas">▤ Ver por área</button>
        <button class="btn" data-act="subir">⇧ Subir cronograma</button>
        <button class="btn primary" data-act="informe">↧ Generar informe final</button>
      </div>
      <div class="card"><h2>Avance por edificio</h2>
        ${Object.entries(porEdificio).sort((a, b) => a[0].localeCompare(b[0])).map(([e, d]) => `
          <div class="item"><div class="item-main"><strong>${esc(e)}</strong>
            <div class="bar mt"><i class="b-OK" style="width:${(d.hechos / d.total) * 100}%"></i></div></div>
            <span class="small muted">${d.hechos}/${d.total}</span></div>`).join('')}
      </div>
      ${recientes.length ? `<div class="card"><h2>Últimos registros</h2><div class="lista">
        ${recientes.map(([serial, r]) => `<div class="item"><div class="item-main">
          <strong class="mono">${esc(serial)}</strong>
          <small>${esc(ESTADOS[r.estado]?.label || r.estado)} · ${esc(r.horasTexto || '')} · ${esc(r.novedad || 'sin novedad')} · ${esc(r.fecha || '')}</small></div>
          ${chip(r.estado)}</div>`).join('')}</div></div>` : ''}`;
  }

  function viewElegirHoja() {
    if (!state.hojas.length) return `<div class="card vacio">No se encontraron hojas con equipos.</div>`;
    return `<div class="card">
      <h2>¿Cuál hoja es la de este mantenimiento?</h2>
      <p class="small muted">El archivo tiene varias hojas. Elige la que corresponda a la jornada que vas a ejecutar; solo se leerá esa.</p>
      <div class="lista">
        ${state.hojas.map((h) => `<div class="item" data-act="elegir-hoja" data-nombre="${esc(h.nombre)}">
          <div class="item-main"><strong>${esc(h.nombre)}</strong>
            <small>${h.filas} filas · seriales: ${esc(h.muestra || '—')}</small></div>
          <span class="chev">›</span></div>`).join('')}
      </div>
    </div>`;
  }

  function viewAreas() {
    if (!state.data) return sinDatos();
    const eds = [...new Set(items().map((i) => i.edificio).filter(Boolean))].sort();
    let lista = items();
    if (state.filtroEdificio) lista = lista.filter((i) => i.edificio === state.filtroEdificio);
    if (state.filtroTexto) {
      const q = clave(state.filtroTexto);
      lista = lista.filter((i) => clave(i.oficina).includes(q) || digitos(i.serial).includes(digitos(state.filtroTexto)));
    }
    const grouped = {};
    for (const it of lista) {
      grouped[it.areaId] ||= { info: it, total: 0, hechos: 0 };
      grouped[it.areaId].total++;
      if (estadoDe(it) !== 'PENDIENTE') grouped[it.areaId].hechos++;
    }
    const arr = Object.values(grouped).sort((a, b) =>
      (a.info.edificio + a.info.piso + a.info.oficina).localeCompare(b.info.edificio + b.info.piso + b.info.oficina));
    return `
      <div class="card tight">
        <select class="filtro" data-act="filtro-ed"><option value="">Todos los edificios</option>
          ${eds.map((e) => `<option ${e === state.filtroEdificio ? 'selected' : ''}>${esc(e)}</option>`).join('')}</select>
        <input class="filtro" data-act="filtro-txt" placeholder="Buscar oficina o serial…" value="${esc(state.filtroTexto)}">
      </div>
      <div class="card"><h2>${arr.length} dependencias · ${lista.length} equipos</h2><div class="lista">
        ${arr.map(({ info, total, hechos }) => `<div class="item" data-act="area" data-id="${esc(info.areaId)}">
          <div class="item-main"><strong>${esc(info.oficina || 'Sin oficina')}</strong>
            <small>${esc(info.piso)} · ${esc(info.edificio)}</small>
            <div class="bar mt"><i class="b-OK" style="width:${(hechos / total) * 100}%"></i></div></div>
          <span class="small muted">${hechos}/${total}</span><span class="chev">›</span></div>`).join('') || '<div class="vacio">Sin resultados</div>'}
      </div></div>`;
  }

  function viewArea(p) {
    const id = decodeURIComponent(p[1] || ''); state.areaActual = id;
    const lista = items().filter((i) => i.areaId === id);
    const s = { TOTAL: lista.length };
    for (const e of ORDEN) s[e] = lista.filter((i) => estadoDe(i) === e).length;
    s.PENDIENTE = s.TOTAL - ORDEN.reduce((a, e) => a + s[e], 0);
    return `
      <div class="card"><h2>${esc(lista[0]?.edificio || '')} · ${esc(lista[0]?.piso || '')}</h2>
        <h3>${esc(lista[0]?.oficina || 'Dependencia')}</h3>
        <div class="mt">${statsHtml(s)}</div>
        <button class="btn primary block mt" data-act="go" data-hash="#/escanear">◎ Escanear en esta área</button></div>
      <div class="card"><h2>Equipos de la dependencia</h2><div class="lista">
        ${lista.map((i) => `<div class="item" data-act="equipo" data-serial="${esc(itemKey(i))}">
          <div class="item-main"><strong class="mono">${esc(i.serial)}</strong>
            <small>${esc(i.tipo)}${novedadDe(i) ? ' · ' + esc(novedadDe(i)) : ''}</small></div>
          ${chip(estadoDe(i))}<span class="chev">›</span></div>`).join('') || '<div class="vacio">Sin equipos</div>'}
      </div></div>`;
  }

  function viewEscanear() {
    return `<div class="card tight"><div class="small muted">Área actual: <b>${esc(state.areaActual ? areaNombre(state.areaActual) : 'ninguna')}</b></div></div>
      <div id="scannerWrap"><video id="video" playsinline muted autoplay></video><div class="mira"></div></div>
      <div class="card mt" id="camControls" hidden>
        <div class="row cam-zoom-row" id="camZoomRow" hidden style="align-items:center;gap:8px">
          <button class="btn small" data-act="cam-zoom" data-dir="-1">−</button>
          <input id="camZoom" type="range" min="1" max="1" step="0.1" value="1" style="flex:1">
          <button class="btn small" data-act="cam-zoom" data-dir="1">+</button>
          <span id="camZoomVal" class="small muted mono" style="min-width:42px;text-align:right">1x</span>
        </div>
        <div class="row mt" style="gap:8px;flex-wrap:wrap">
          <button class="btn small" id="btnTorch" data-act="cam-torch" hidden>🔦 Linterna</button>
        </div>
        <p id="camHint" class="small muted mt">Si el código se ve pequeño, usa el zoom. La linterna ayuda con reflejos o poca luz.</p>
      </div>
      <div class="card mt"><h2>Si la cámara no enfoca bien</h2>
        <p class="small muted">Toma una foto al código con la cámara normal del celular (ahí suele funcionar el macro) o elige una foto de galería.</p>
        <div class="row" style="gap:8px;flex-wrap:wrap">
          <button class="btn primary" data-act="foto-scan" data-source="camera">📷 Tomar foto al código</button>
          <button class="btn" data-act="foto-scan" data-source="gallery">🖼️ Elegir foto</button>
        </div>
        <input id="fotoScanInput" type="file" accept="image/*" capture="environment" hidden>
        <div id="fotoScanStatus" class="small muted mt"></div>
      </div>
      <div class="card mt"><h2>Escribe el serial si falla la lectura</h2>
        <div class="row"><input class="campo grow mono" id="serialManual" inputmode="numeric" placeholder="Ej. 1020010500072" autocomplete="off">
          <button class="btn primary" data-act="buscar-manual">Buscar</button></div>
        <p class="tiny muted mt">Code 128, EAN-13, QR, Code 39 e ITF. Fecha de ejecución se llena sola; fecha de seguimiento queda en blanco.</p>
      </div>`;
  }

  function viewEquipo(p) {
    const id = decodeURIComponent(p[1] || '');
    const item = items().find((i) => itemKey(i) === id) || items().find((i) => i.serial === id);
    const serial = item ? item.serial : id;
    if (!item) return `<div class="card"><h3 class="mono">${esc(serial)}</h3>
      <p class="muted">Este serial no aparece en la hoja cargada.</p>
      <div class="btn-grid"><button class="btn primary" data-act="go" data-hash="#/alta/${encodeURIComponent(serial)}">Dar de alta (azul)</button>
      <button class="btn" data-act="go" data-hash="#/escanear">Volver a escanear</button></div></div>`;

    const actual = estadoDe(item);
    const claveItem = itemKey(item);
    state.seleccion = state.seleccionSerial === claveItem ? state.seleccion : (actual === 'PENDIENTE' ? 'OK' : actual);
    state.seleccionSerial = claveItem;
    const pr = progreso(state.jornadaId, claveItem) || {};
    const nota = pr.novedad || item.novedad || '';
    const h = horasDe(item);
    const extraVisible = ['NOVEDAD', 'AUSENTE', 'ALTA'].includes(state.seleccion);
    return `
      <div class="card">
        <div class="row spread"><div class="serial-grande">${esc(serial)}</div>${chip(actual)}</div>
        <div class="small muted mt">${esc(item.tipo || 'Tipo no indicado')}</div>
        <div class="small"><b>En la hoja:</b> ${esc(item.oficina || '')} · ${esc(item.piso || '')} · ${esc(item.edificio || '')}</div>
        <div class="small mt"><b>Serial del equipo:</b> <span class="mono">${esc(pr.serialEquipo || item.serialEquipo || '—')}</span></div>
        <div class="tiny muted mt">Programada: ${esc(item.programada || '—')} · Técnico: ${esc(item.tecnico || '—')} · Fila ${item.filaExcel || '—'}</div>
      </div>
      <div class="card"><h2>¿Qué encontraste?</h2>
        <div class="btn-grid">
          ${['OK', 'NOVEDAD', 'AUSENTE', 'ALTA'].map((e) => `<button class="estado-btn ${e} ${state.seleccion === e ? 'sel' : ''}" data-act="sel" data-estado="${e}">
            ${ESTADOS[e].label}<small>${ESTADOS[e].desc}</small></button>`).join('')}
        </div>
        <label class="campo mt" for="serialEquipo">Serial del equipo (opcional)</label>
        <input class="campo serial-opcional ${norm(pr.serialEquipo || item.serialEquipo || '') ? '' : 'vacio-ok'}" id="serialEquipo" value="${esc(pr.serialEquipo || item.serialEquipo || '')}" placeholder="Si no está el número de inventario, escribe el serial de fábrica">
        <p class="tiny muted">Si no tienes el serial del equipo, puedes dejarlo vacío y continuar.</p>
        <div id="camposExtra" class="${extraVisible ? '' : 'hidden'}">
          <label class="campo" for="nota">${state.seleccion === 'NOVEDAD' ? '¿Qué novedad? (obligatorio)' : 'Observaciones (opcional)'}</label>
          <textarea class="campo" id="nota" placeholder="${state.seleccion === 'NOVEDAD' ? 'Ej. pantalla partida…' : 'Ej. se lo llevaron a otra dependencia'}">${esc(nota)}</textarea>
          ${state.seleccion === 'ALTA' ? `<label class="campo" for="destinoArea">Dependencia donde está ahora</label>
            <select class="campo" id="destinoArea">${areas().map((a) => `<option value="${esc(a.id)}" ${a.id === (state.areaActual || item.areaId) ? 'selected' : ''}>${esc(a.oficina || a.piso)} · ${esc(a.piso)} · ${esc(a.edificio)}</option>`).join('')}</select>` : ''}
          ${state.seleccion === 'NOVEDAD' ? `<label class="campo" for="foto">Foto (opcional)</label>
            <input class="campo" type="file" id="foto" accept="image/*" capture="environment"><div id="fotoActual" class="mt"></div>` : ''}
        </div>
        <label class="campo" for="horasTxt">Tiempo ejecutado en este equipo</label>
        <div class="row wrap mb">
          ${[0.5, 1, 1.5, 2].map((v) => `<button class="btn sm ${Number(h) === v ? 'primary' : ''}" data-act="horas" data-valor="${v}">${horasTexto(v)}</button>`).join('')}
        </div>
        <input class="campo" id="horasTxt" value="${esc(pr.horasTexto || horasTexto(h))}" placeholder="Ej. una hora">
        <div class="btn-grid mt">
          <button class="btn primary" data-act="guardar" data-serial="${esc(claveItem)}" data-siguiente="1">Guardar y seguir</button>
          <button class="btn" data-act="guardar" data-serial="${esc(claveItem)}">Guardar y salir</button>
        </div>
        <p class="tiny muted mt">Fecha de ejecución: ${hoy()} (automática). Fecha de seguimiento: se deja en blanco.</p>
      </div>`;
  }

  function viewAlta(p) {
    const serial = decodeURIComponent(p[1] || '');
    const eds = [...new Set(areas().map((a) => a.edificio).filter(Boolean))].sort();
    const tipos = [...new Set(state.data?.catalogo.map((e) => e.tipo).filter(Boolean) || [])].sort();
    const actual = areas().find((a) => a.id === state.areaActual);
    const edInicial = actual?.edificio || eds[0];
    return `<div class="card"><h3 class="mono">${esc(serial)}</h3>
      <p class="small muted">Este serial no está en el cronograma. Elige la <b>dependencia donde lo encontraste</b>; se agregará en azul junto a los equipos de esa área.</p>
      <label class="campo" for="altaEd">Edificio</label>
      <select class="campo" id="altaEd" data-act="alta-ed">${eds.map((e) => `<option ${e === edInicial ? 'selected' : ''}>${esc(e)}</option>`).join('')}</select>
      <label class="campo" for="altaArea">Dependencia</label>
      <select class="campo" id="altaArea">${areas().filter((a) => a.edificio === edInicial)
        .map((a) => `<option value="${esc(a.id)}" ${a.id === state.areaActual ? 'selected' : ''}>${esc(a.oficina || a.piso)} · ${esc(a.piso)}</option>`).join('')}</select>
      <label class="campo" for="altaTipo">Tipo de equipo</label>
      <select class="campo" id="altaTipo">${tipos.map((t) => `<option>${esc(t)}</option>`).join('')}<option>OTRO</option></select>
      <label class="campo" for="altaSerialEquipo">Serial del equipo (opcional)</label>
      <input class="campo" id="altaSerialEquipo" placeholder="Serial de fábrica / service tag">
      <label class="campo" for="altaNota">Observaciones (opcional)</label>
      <input class="campo" id="altaNota" placeholder="Ej. equipo nuevo / reasignado desde Rectoría">
      <label class="campo" for="horasTxt">Tiempo ejecutado</label>
      <input class="campo" id="horasTxt" value="una hora">
      <button class="btn primary block mt" data-act="confirmar-alta" data-serial="${esc(serial)}">Agregar en azul</button></div>`;
  }

  function viewDatos() {
    const a = state.data?.alertas || []; const s = stats(); const j = jornada(); const sy = leer(K.sync, null);
    return `
      <div class="card"><h2>Informe final</h2>
        <p class="small muted">Genera un Excel con el mismo formato del archivo que subiste: fecha de ejecución de hoy, seguimiento en blanco, horas, observaciones y colores. ${s.TOTAL - s.HECHOS} equipos aún pendientes.</p>
        <button class="btn primary block" data-act="informe">↧ Generar informe final (.xlsx)</button>
        <button class="btn block mt" data-act="exportar">Exportar planilla de control (auditoría)</button>
        <button class="btn block mt" data-act="subir">⇧ Subir / cambiar cronograma</button>
        <div class="small muted mt">Archivo: ${esc(state.archivoMeta?.nombre || state.data?.fuente || '—')}<br>Hoja: ${esc(state.archivoMeta?.hoja || '—')}</div>
      </div>
      <div class="card"><h2>Google Sheets</h2>
        <p class="small muted">Solo se envían los equipos <b>registrados</b> a tu pestaña <b>${esc(hojaRemota())}</b>, al dar <b>Guardar y seguir</b>. El auto-sync (abrir, señal, background y cada 2 min) manda únicamente lo que cambió y trae lo del Sheet; si no hay cambios, solo consulta. Los escaneos seguidos se agrupan en una sola lectura. Sin internet queda en cola y se reenvía todo junto.</p>
        ${pendientes().length ? `<p class="small" style="color:#b45309">⏳ ${pendientes().length} registro(s) esperando para enviar</p>` : '<p class="small muted">✓ Sin registros pendientes</p>'}
        <p class="small muted">↻ Auto-sync: al abrir, al escanear, al volver la señal y cada 2 min. Última: ${esc(sy?.hora || '—')}${sy?.cambios ? ' · ' + sy.cambios + ' cambio(s) traídos' : ''}${sy?.sinCambios ? ' · sin cambios (solo consulta)' : (sy?.enviadas !== undefined ? ' · ' + sy.enviadas + ' enviadas' : '')}</p>
        ${sy?.coloreadas !== undefined ? `<p class="small muted">Sheet leído: ${sy.coloreadas} con color · ${sy.conDatos} con datos (fecha/horas/observaciones)</p>` : ''}
        <div class="small mt" style="border:1px solid #bbb;border-radius:6px;padding:6px">
          <b>Diagnóstico</b><br>
          App instalada: <span class="mono">${esc(APP_VERSION)} · ${esc(window.APP_BUILD || 'local')}</span><br>
          Versión del script: <span class="mono">${esc(sy?.version || 'sin respuesta')}</span><br>
          Último envío: ${esc(sy?.ultimo?.hora || '—')} · modo ${esc(sy?.ultimo?.modo || '—')} ·
          hoja ${esc(sy?.ultimo?.hoja || '—')} · id ${esc(sy?.ultimo?.id || '—')}<br>
          ${esc(sy?.ultimo?.recibidas ?? '—')} recibidas ·
          ${esc(sy?.ultimo?.escritas ?? sy?.ultimo?.estadosAplicados ?? '—')} escritas
          ${sy?.ultimo?.diag?.fallos?.length ? `<br><span style="color:#b91c1c">Errores: ${esc(sy.ultimo.diag.fallos.slice(0, 4).join(' | '))}</span>` : ''}
          ${sy?.ultimo?.error ? `<br><span style="color:#b91c1c">Error: ${esc(sy.ultimo.error)}</span>` : ''}
        </div>
        <button class="btn block mt" data-act="limpiar-cache">↻ Forzar actualización (borrar caché y recargar)</button>
        ${state.sesion?.rol === 'admin' ? `
          <label class="campo" for="cfgUrl">URL del Web App (solo administrador)</label>
          <input class="campo" id="cfgUrl" placeholder="https://script.google.com/macros/s/…/exec" value="${esc(state.config.url || URL_WEBAPP || '')}">
          <p class="tiny muted">Para que los usuarios no tengan que escribirla, deja esta misma URL fija en <span class="mono">URL_WEBAPP</span> dentro de <span class="mono">app.js</span> antes de compilar la APK. Déjala vacía para volver a la URL del código.</p>
        ` : ''}
        <div class="small muted mt">Cuenta: <b>@${esc(state.sesion?.usuario || '')}</b><br>
          Pestaña asignada en Google Sheets: <b>${esc(state.sesion?.hoja || '—')}</b></div>
        <label class="campo" for="cfgTecnico">Técnico</label>
        <input class="campo" id="cfgTecnico" placeholder="TU NOMBRE" value="${esc(state.config.tecnico || '')}">
        <div class="btn-grid mt"><button class="btn" data-act="guardar-config">Guardar datos</button>
          <button class="btn primary" data-act="sincronizar">Sincronizar ahora</button></div>
        <div id="syncResult" class="small mt"></div>
      </div>
      ${a.length ? `<div class="card"><h2>Incidencias del Excel (${a.length})</h2>
        ${a.slice(0, 30).map((x) => `<div class="alerta">Fila ${esc(x.fila)} · <span class="mono">${esc(x.serial)}</span> · ${esc(x.motivo)}</div>`).join('')}</div>` : ''}
      <div class="card"><h2>Zona de cuidado</h2>
        <button class="btn block" data-act="borrar-progreso">Borrar registros de esta jornada</button>
        <button class="btn block mt" data-act="olvidar">Olvidar cronograma de este teléfono</button></div>`;
  }

  function viewAyuda() {
    return `<div class="card"><h2>Flujo de trabajo</h2><ol class="small">
      <li>Sube el Excel del mantenimiento. Si tiene varias hojas, elige la que te corresponde.</li>
      <li>Entra a Áreas y elige la dependencia por donde vas a empezar.</li>
      <li>Escanea el código de barras. La app muestra edificio, piso, oficina y tipo.</li>
      <li>Toca el estado: hecho, novedad, no se encuentra u otra dependencia/nuevo.</li>
      <li>Si es novedad, escribe qué pasó y opcionalmente toma foto. Si cambió de dependencia, confirma dónde está.</li>
      <li>Ajusta el tiempo ejecutado y toca <b>Guardar y seguir</b>.</li>
      <li>La fecha de ejecución se pone sola; la de seguimiento queda vacía para la otra persona.</li>
      <li>Al terminar, genera el <b>informe final</b> y entrégalo.</li>
    </ol><hr><h2>Colores</h2><div class="lista">
      ${['OK', 'NOVEDAD', 'AUSENTE', 'ALTA'].map((e) => `<div class="item"><div class="item-main"><strong>${ESTADOS[e].label}</strong><small>${ESTADOS[e].desc}</small></div>${chip(e)}</div>`).join('')}
    </div><p class="tiny muted mt">Todo se guarda en el teléfono. Sincroniza cuando tengas internet.</p></div>`;
  }

  function viewEtiquetas() {
    const eds = [...new Set(items().map((i) => i.edificio).filter(Boolean))].sort();
    return `<div class="card"><h2>Generar etiquetas Code 128</h2>
      <p class="small muted">Para equipos que no tengan código legible. Filtra, genera e imprime en papel adhesivo.</p>
      <select class="filtro" id="etiEd"><option value="">Todos los edificios</option>${eds.map((e) => `<option>${esc(e)}</option>`).join('')}</select>
      <button class="btn primary block" data-act="generar-etiquetas">Generar etiquetas</button><div id="etiquetas" class="mt"></div></div>`;
  }

  /* ---------------- acciones de registro ---------------- */

  /** Inserta un equipo justo después del último de su área (no al final). */
  function insertarItemEnArea(item, areaId) {
    const j = jornada(); if (!j) return;
    const viejo = j.items.indexOf(item);
    if (viejo >= 0) j.items.splice(viejo, 1);
    const norm = (v) => String(v || '').replace(/\s+/g, ' ').trim().toUpperCase()
      .replace(/[ÁÀÄÅ]/g, 'A').replace(/[ÉÈË]/g, 'E').replace(/[ÍÌÏ]/g, 'I')
      .replace(/[ÓÒÖ]/g, 'O').replace(/[ÚÙÜ]/g, 'U').replace(/Ñ/g, 'N');
    const esMisma = (i) => i.areaId === areaId || (
      norm(i.oficina) && norm(i.oficina) === norm(item.oficina)
      && norm(i.edificio) === norm(item.edificio)
      && norm(i.piso) === norm(item.piso)
    );
    let ultima = -1;
    j.items.forEach((i, n) => { if (esMisma(i)) ultima = n; });
    j.items.splice(ultima >= 0 ? ultima + 1 : j.items.length, 0, item);
  }

  function setEstado(serial, datos) {
    if (!state.progress[state.jornadaId]) state.progress[state.jornadaId] = {};
    state.progress[state.jornadaId][serial] = {
      estado: datos.estado,
      novedad: datos.novedad || '',
      horas: Number(datos.horas) || 1,
      horasTexto: datos.horasTexto || horasTexto(datos.horas),
      fecha: hoy() + ' ' + hora().slice(11),
      tecnico: datos.tecnico || state.config.tecnico || jornada()?.tecnico || '',
      registrado: true, // solo lo que el usuario grabó con Guardar y seguir
      ...(datos.extra || {}),
    };
    guardarProgreso();
  }

  function leerHoras() {
    const txt = norm($('#horasTxt')?.value || 'una hora');
    return { horas: horasDeTexto(txt) || 1, horasTexto: txt || 'una hora' };
  }

  function observacionFinal(estado, nota, item) {
    if (estado === 'OK') return 'sin novedades';
    if (estado === 'NOVEDAD') return nota;
    if (estado === 'AUSENTE') return /no se encuentra/i.test(nota) ? nota : ('no se encuentra' + (nota ? '. ' + nota : ''));
    if (estado === 'ALTA') return nota || `Ubicado en ${areaNombre(item.areaId)}`;
    return nota;
  }

  async function guardar(id, seguir) {
    let item = items().find((i) => itemKey(i) === id) || items().find((i) => i.serial === id);
    if (!item) { toast('Equipo no encontrado'); return; }
    const serial = item.serial;
    const estado = (state.seleccion && state.seleccion !== 'PENDIENTE') ? state.seleccion : estadoDe(item);
    let nota = $('#nota')?.value || '';
    if (estado === 'NOVEDAD' && !norm(nota)) { toast('Escribe cuál es la novedad'); return; }
    const { horas, horasTexto: ht } = leerHoras();
    const serialEquipo = norm($('#serialEquipo')?.value || '');
    const extra = {};

    if (estado === 'ALTA') {
      const destino = $('#destinoArea')?.value || state.areaActual || item.areaId;
      const area = areas().find((a) => a.id === destino);
      if (area) {
        if (item.areaId !== destino) {
          extra.origen = areaNombre(item.areaId);
          // La fila original del Excel se queda intacta y también sigue en la
          // app. El alta azul es una fila NUEVA en el área de destino, con su
          // propia clave, para que el Sheet no reemplace la ubicación original.
          if (!item.nuevaUbicacion) {
            const copia = Object.assign({}, item, {
              key: claveNueva(serial, destino, item),
              areaId: destino, edificio: area.edificio, piso: area.piso, oficina: area.oficina,
              filaExcel: null, nuevaUbicacion: true,
            });
            delete copia.estado; delete copia.novedad;
            insertarItemEnArea(copia, destino);
            item = copia;
          } else {
            item.areaId = destino; item.edificio = area.edificio; item.piso = area.piso; item.oficina = area.oficina;
            insertarItemEnArea(item, destino); // se agrega junto a los equipos del área nueva
          }
        }
        nota = norm(nota) || (extra.origen ? `Reasignado desde ${extra.origen}` : `Ubicado en ${areaNombre(destino)}`);
        guardarDataset();
      }
    }

    const claveItem = itemKey(item);
    const foto = $('#foto')?.files?.[0];
    if (foto) {
      const dataUrl = await new Promise((res) => {
        const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(foto);
      });
      await fotoGuardar(claveItem, dataUrl);
    }
    if (serialEquipo) item.serialEquipo = serialEquipo;
    setEstado(claveItem, { estado, novedad: observacionFinal(estado, nota, item), horas, horasTexto: ht, serialEquipo, extra });
    vibrar(120);
    state.seleccion = null; state.seleccionSerial = null;
    if (apiUrl() && tokenSesion()) {
      // La pantalla no espera a la red: el registro ya quedó guardado en el
      // teléfono. El envío sigue en segundo plano y se reintenta solo.
      toast(`${ESTADOS[estado].label} · ${serial} · enviando…`);
      enviarFila(claveItem).then((enviado) => {
        if (enviado) {
          if (!pendientes().length) escribir(K.firma, firmaSyncObj());
          solicitarPull(); toast(`${ESTADOS[estado].label} · ${serial} · enviado a Sheets`);
        } else toast(`${ESTADOS[estado].label} · ${serial} · sin internet: se enviará después`);
      });
    } else {
      toast(`${ESTADOS[estado].label} · ${serial}`);
    }
    go(seguir ? '#/escanear' : '#/area/' + encodeURIComponent(item.areaId));
  }

  async function darDeAlta(serial) {
    serial = norm(serial);
    const areaId = $('#altaArea')?.value;
    const area = areas().find((a) => a.id === areaId);
    if (!area) { toast('Elige una dependencia'); return; }
    const tipo = $('#altaTipo')?.value || 'OTRO';
    const { horas, horasTexto: ht } = leerHoras();
    const serialEquipo = norm($('#altaSerialEquipo')?.value || '');
    const nota = norm($('#altaNota')?.value) || `Equipo nuevo / ubicado en ${areaNombre(areaId)}`;
    const j = jornada();
    if (!state.data.catalogo.some((e) => e.serial === serial)) {
      state.data.catalogo.push({ serial, areaId, edificio: area.edificio, piso: area.piso, oficina: area.oficina, tipo, serialValido: /^\d+$/.test(serial), serialEquipo });
    }
    let item = j.items.find((i) => i.serial === serial);
    if (!item) {
      item = { key: serial, serial, serialEquipo, areaId, edificio: area.edificio, piso: area.piso, oficina: area.oficina, tipo,
        programada: '', tecnico: state.config.tecnico || j.tecnico || '',
        duracion: ht, filaExcel: null, serialValido: /^\d+$/.test(serial) };
      insertarItemEnArea(item, areaId); // va donde está su área, no al final
    } else {
      if (item.areaId !== areaId) {
        // Igual que en Guardar: el alta azul es una fila nueva y la original
        // se conserva tanto en el Sheet como en el cronograma de la app.
        if (!item.nuevaUbicacion) {
          const copia = Object.assign({}, item, {
            key: claveNueva(serial, areaId, item),
            areaId, edificio: area.edificio, piso: area.piso, oficina: area.oficina,
            filaExcel: null, nuevaUbicacion: true,
          });
          delete copia.estado; delete copia.novedad;
          insertarItemEnArea(copia, areaId);
          item = copia;
        } else {
          item.areaId = areaId; item.edificio = area.edificio; item.piso = area.piso; item.oficina = area.oficina;
          insertarItemEnArea(item, areaId);
        }
      }
      item.tipo = tipo; if (serialEquipo) item.serialEquipo = serialEquipo;
    }
    state.areaActual = areaId;
    const claveItem = itemKey(item);
    setEstado(claveItem, { estado: 'ALTA', novedad: nota, horas, horasTexto: ht, serialEquipo });
    guardarDataset(); vibrar(120);
    if (apiUrl() && tokenSesion()) {
      toast('Agregado en azul · enviando…');
      enviarFila(claveItem).then((enviado) => {
        if (enviado) {
          if (!pendientes().length) escribir(K.firma, firmaSyncObj());
          solicitarPull(); toast('Agregado en azul · enviado a Sheets');
        } else toast('Agregado en azul · sin internet: se enviará después');
      });
    } else {
      toast('Agregado en azul');
    }
    go('#/equipo/' + encodeURIComponent(claveItem));
  }

  /** Al escanear: solo trae cambios (o reenvía la cola). Nada de POST completo. */
  function actualizarPorScan() {
    if (!apiUrl() || !tokenSesion() || !state.data) return;
    if (pendientes().length) reintentarPendientes().then(() => solicitarPull());
    else solicitarPull();
  }

  function buscarSerial(texto) {
    const t = norm(texto); if (!t) return;
    actualizarPorScan();
    const dt = digitos(t);
    const item = items().find((i) => i.serial === t)
      || (dt.length >= 8 && items().find((i) => digitos(i.serial) === dt))
      || (dt.length >= 8 && items().find((i) => digitos(i.serial).slice(-dt.length) === dt));
    if (item) {
      // El área actual es la dependencia que se está recorriendo, no la del equipo.
      state.seleccion = null; state.seleccionSerial = null;
      go('#/equipo/' + encodeURIComponent(itemKey(item)));
    } else {
      vibrar([60, 60, 60]); toast('Serial no está en la hoja cargada');
      go('#/alta/' + encodeURIComponent(t));
    }
  }

  /* ---------------- escáner ---------------- */

  let codeReader = null, nativeLoop = false, scanTrack = null, scanCaps = {}, torchOn = false;
  function detenerEscanner() {
    try { codeReader?.reset(); } catch (_) {}
    codeReader = null; nativeLoop = false; scanTrack = null; scanCaps = {}; torchOn = false;
    const v = $('#video');
    if (v?.srcObject) { v.srcObject.getTracks().forEach((t) => t.stop()); v.srcObject = null; }
  }

  function aplicarControlesCamara(track) {
    scanTrack = track;
    scanCaps = (track && track.getCapabilities) ? track.getCapabilities() : {};
    const box = $('#camControls'); if (!box) return;
    let visible = false;

    const zoomRow = $('#camZoomRow');
    const zoom = $('#camZoom');
    const zoomVal = $('#camZoomVal');
    if (scanCaps.zoom && zoom && zoomRow) {
      const min = scanCaps.zoom.min ?? 1;
      const max = scanCaps.zoom.max ?? 1;
      const step = scanCaps.zoom.step || 0.1;
      zoom.min = String(min); zoom.max = String(max); zoom.step = String(step);
      const inicial = Math.min(max, Math.max(min, Math.min(2, max)));
      zoom.value = String(inicial);
      if (zoomVal) zoomVal.textContent = Number(inicial).toFixed(1).replace(/\.0$/, '') + 'x';
      zoomRow.hidden = false; visible = true;
      track.applyConstraints({ advanced: [{ zoom: inicial }] }).catch(() => {});
    }

    const btnTorch = $('#btnTorch');
    if (scanCaps.torch && btnTorch) { btnTorch.hidden = false; btnTorch.classList.remove('active'); visible = true; }

    const hint = $('#camHint');
    if (hint) {
      if (scanCaps.zoom) hint.textContent = 'Usa el zoom para acercar el código. Si hay poca luz, prueba la linterna.';
      else hint.textContent = 'Este celular no expone zoom por software. Acerca más el código o usa la linterna si aparece.';
    }
    box.hidden = !visible;
  }

  async function cambiarZoomCamara(valor) {
    if (!scanTrack?.applyConstraints || !scanCaps.zoom) return;
    const min = scanCaps.zoom.min ?? 1; const max = scanCaps.zoom.max ?? 1;
    const z = Math.min(max, Math.max(min, Number(valor)));
    try {
      await scanTrack.applyConstraints({ advanced: [{ zoom: z }] });
      const input = $('#camZoom'); if (input) input.value = String(z);
      const label = $('#camZoomVal'); if (label) label.textContent = Number(z).toFixed(1).replace(/\.0$/, '') + 'x';
    } catch (_) { toast('Este celular no permitió cambiar el zoom'); }
  }

  async function alternarLinterna() {
    if (!scanTrack?.applyConstraints || !scanCaps.torch) return;
    torchOn = !torchOn;
    try {
      await scanTrack.applyConstraints({ advanced: [{ torch: torchOn }] });
      const btn = $('#btnTorch');
      if (btn) { btn.classList.toggle('active', torchOn); btn.textContent = torchOn ? '🔦 Linterna encendida' : '🔦 Linterna'; }
    } catch (_) { torchOn = false; toast('No se pudo activar la linterna'); }
  }
  function iniciarEscanner() {
    const video = $('#video'); if (!video) return;
    if (!navigator.mediaDevices?.getUserMedia) { toast('Este navegador no permite cámara. Usa el campo manual.'); return; }
    if (Date.now() - state.ultimoScan.hora < 2500) return;
    state.ultimoScan = { texto: '', hora: Date.now() };
    const onResult = (texto) => {
      const t = norm(texto); if (!t || t === state.ultimoScan.texto) return;
      if (Date.now() - state.ultimoScan.hora < 2500) return;
      state.ultimoScan = { texto: t, hora: Date.now() }; vibrar(80); buscarSerial(t);
    };
    const constraints = {
      video: {
        facingMode: { ideal: 'environment' },
        width: { ideal: 1920 },
        height: { ideal: 1080 },
        // "continuous" ayuda a que la cámara reajuste foco mientras se acerca el código.
        focusMode: { ideal: 'continuous' },
        advanced: [{ focusMode: 'continuous' }],
      },
      audio: false,
    };
    if (window.ZXing?.BrowserMultiFormatReader) {
      try {
        const hints = new Map([[ZXing.DecodeHintType.POSSIBLE_FORMATS, [
          ZXing.BarcodeFormat.CODE_128, ZXing.BarcodeFormat.CODE_39, ZXing.BarcodeFormat.ITF,
          ZXing.BarcodeFormat.EAN_13, ZXing.BarcodeFormat.QR_CODE,
        ]]]);
        codeReader = new ZXing.BrowserMultiFormatReader(hints);
        const leer = (r) => { if (r) onResult(r.getText()); };
        codeReader.decodeFromConstraints(constraints, video, leer)
          .then(() => { if (video.srcObject?.getVideoTracks) aplicarControlesCamara(video.srcObject.getVideoTracks()[0]); })
          .catch(() => codeReader.decodeFromVideoDevice(null, video, leer)
            .then(() => { if (video.srcObject?.getVideoTracks) aplicarControlesCamara(video.srcObject.getVideoTracks()[0]); }))
          .catch(() => iniciarNativo(video, onResult, constraints));
        return;
      } catch (_) {}
    }
    iniciarNativo(video, onResult, constraints);
  }
  async function iniciarNativo(video, onResult, constraints) {
    if (nativeLoop) return;
    if (!('BarcodeDetector' in window)) { toast('No se pudo abrir el lector. Usa el campo manual.'); return; }
    const detector = new BarcodeDetector({ formats: ['code_128', 'code_39', 'ean_13', 'qr_code', 'itf'] });
    nativeLoop = true;
    const stream = await navigator.mediaDevices.getUserMedia(constraints || { video: { facingMode: 'environment' } });
    video.srcObject = stream; await video.play();
    aplicarControlesCamara(stream.getVideoTracks()[0]);
    const tick = async () => {
      if (!nativeLoop) return;
      try { const c = await detector.detect(video); if (c[0]) onResult(c[0].rawValue); } catch (_) {}
      requestAnimationFrame(tick);
    };
    tick();
  }

  async function detectarCodigoDeImagen(file) {
    if (!file) return '';
    const formatos = ['code_128', 'code_39', 'ean_13', 'qr_code', 'itf'];
    if ('BarcodeDetector' in window) {
      try {
        const detector = new BarcodeDetector({ formats: formatos });
        const bmp = await createImageBitmap(file);
        try {
          const codes = await detector.detect(bmp);
          const val = codes.find((c) => c.rawValue)?.rawValue;
          if (val) return val;
        } finally { bmp.close?.(); }
      } catch (_) {}
    }
    if (window.ZXing?.BrowserMultiFormatReader) {
      const hints = new Map([[ZXing.DecodeHintType.POSSIBLE_FORMATS, [
        ZXing.BarcodeFormat.CODE_128, ZXing.BarcodeFormat.CODE_39, ZXing.BarcodeFormat.ITF,
        ZXing.BarcodeFormat.EAN_13, ZXing.BarcodeFormat.QR_CODE,
      ]]]);
      const reader = new ZXing.BrowserMultiFormatReader(hints);
      const url = URL.createObjectURL(file);
      try {
        const res = await reader.decodeFromImageUrl(url);
        return res?.getText?.() || '';
      } catch (_) { return ''; }
      finally { try { reader.reset(); } catch (_) {} URL.revokeObjectURL(url); }
    }
    return '';
  }

  async function escanearDesdeFoto(file) {
    const status = $('#fotoScanStatus');
    if (status) status.textContent = 'Leyendo foto…';
    try {
      const texto = await detectarCodigoDeImagen(file);
      if (texto) { if (status) status.textContent = 'Código detectado: ' + texto; buscarSerial(texto); return; }
      if (status) status.textContent = 'No se detectó un código claro en la foto. Intenta más cerca, con buena luz y sin reflejo.';
      toast('No se leyó el código en la foto');
    } catch (e) {
      if (status) status.textContent = 'No se pudo leer la foto: ' + e.message;
      toast('No se pudo leer la foto');
    }
  }

  /* ---------------- importar Excel con elección de hoja ---------------- */

  async function importar(tipo) {
    const inp = $('#archivo') || document.createElement('input');
    if (!inp.id) { inp.id = 'archivo'; inp.type = 'file'; inp.className = 'hidden'; document.body.appendChild(inp); }
    inp.accept = tipo === 'xlsx' ? '.xlsx,.xlsm' : '.json';
    inp.value = '';
    inp.onchange = async () => {
      const f = inp.files?.[0]; if (!f) return;
      try {
        if (tipo === 'json') {
          const data = JSON.parse(await f.text());
          if (!data.jornadas?.length) throw new Error('JSON sin jornadas');
          state.data = data; state.archivoMeta = null;
          normalizarClaves();
          localStorage.removeItem(K.archivo); guardarDataset();
          go('#/inicio'); location.reload(); return;
        }
        const buffer = await f.arrayBuffer();
        await archivoGuardar(new Blob([buffer]));
        const wb = XLSX.read(buffer, { type: 'array', cellStyles: true });
        const candidatas = wb.SheetNames.filter((n) => {
          const filas = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, blankrows: false }).slice(0, 12);
          return filas.some((r) => r.some((v) => /serial/i.test(String(v ?? ''))));
        });
        const nombres = candidatas.length ? candidatas : wb.SheetNames;
        state.hojas = nombres.map((n) => {
          const ws = wb.Sheets[n];
          const ref = XLSX.utils.decode_range(ws['!ref'] || 'A1');
          const filas = XLSX.utils.sheet_to_json(ws, { header: 1, blankrows: false }).slice(0, 40);
          const muestra = filas.map((r) => r.find((v) => /^\d{8,}$/.test(String(v ?? '')))).filter(Boolean).slice(0, 2).join(', ');
          return { nombre: n, filas: ref.e.r + 1, columnas: ref.e.c + 1, muestra };
        });
        state.archivoMeta = { nombre: f.name, hoja: '' };
        if (state.hojas.length === 1) await usarHoja(state.hojas[0].nombre);
        else go('#/elegir-hoja');
      } catch (e) { toast('No se pudo leer el archivo: ' + e.message); }
    };
    inp.click();
  }

  async function usarHoja(nombre) {
    try {
      const blob = await archivoLeer();
      if (!blob) throw new Error('Falta el archivo');
      state.data = parseXlsx(await blob.arrayBuffer(), nombre);
      normalizarClaves();
      state.archivoMeta = { nombre: state.archivoMeta?.nombre || 'cronograma.xlsx', hoja: nombre };
      state.config.hoja = nombre;          // la app siempre apuntará a esta hoja
      escribir(K.config, state.config);
      guardarDataset(); escribir(K.archivo, state.archivoMeta);
      state.jornadaId = state.data.jornadas[0].id;
      escribir(K.jornada, state.jornadaId);
      state.progress[state.jornadaId] = {}; // cronograma nuevo: parte sin registros
      guardarProgreso();
      toast(`Hoja "${nombre}": ${state.data.resumen.equiposUnicos} equipos. Subiendo a Sheets...`);
      await subirCronograma(nombre);
      go('#/inicio'); location.reload();
    } catch (e) { toast('No se pudo leer la hoja: ' + e.message); }
  }

  function detectarColumnas(ws, ref, val) {
    const map = { ...COLUMNAS_POR_DEFECTO };
    let fila = -1;
    for (let r = ref.s.r; r <= Math.min(ref.s.r + 15, ref.e.r); r++) {
      for (let c = ref.s.c; c <= ref.e.c; c++) {
        if (/serial/i.test(val(r, c))) { fila = r; break; }
      }
      if (fila >= 0) break;
    }
    if (fila < 0) return map;
    const patrones = {
      edificio: /edificio|sede|bloque/i, piso: /piso|nivel/i, oficina: /oficina|dependencia|area/i,
      serial: /serial\s*(udes|inventario)|numero\s*de\s*inventario|n[ií]mero\s*de\s*inventario/i,
      serialEquipo: /serial\s*del\s*equipo|serial\s*equipo|serial\s*de\s*f[aá]brica|service\s*tag/i,
      clave: /clave\s*registro|clave\s*de\s*registro/i,
      tipo: /tipo.*equipo|equipo/i, programada: /fecha.*programada|programad/i,
      ejecutada: /fecha.*ejecutada|ejecutad/i, tecnico: /tecnico|técnico/i, semestre: /semestre/i,
      duracion: /tiempo|duracion|duración/i, seguimiento: /seguimiento/i, observaciones: /observacion|observación|novedad/i,
    };
    map.headerRow = fila;
    for (let c = ref.s.c; c <= ref.e.c; c++) {
      const h = val(fila, c);
      if (!h) continue;
      for (const [k, re] of Object.entries(patrones)) {
        if (re.test(h) && (k === 'serialEquipo' || k === 'clave' || map[k] === COLUMNAS_POR_DEFECTO[k])) map[k] = c;
      }
    }
    return map;
  }

  function parseXlsx(buffer, nombreHoja) {
    const wb = XLSX.read(buffer, { type: 'array', cellStyles: true, cellDates: true });
    const ws = wb.Sheets[nombreHoja];
    if (!ws) throw new Error('No existe la hoja ' + nombreHoja);
    const merged = {};
    for (const m of (ws['!merges'] || [])) {
      const v = ws[XLSX.utils.encode_cell({ r: m.s.r, c: m.s.c })]?.v;
      if (v == null) continue;
      for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++) merged[r + ':' + c] = v;
    }
    const ref = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    const val = (r, c) => {
      const v = ws[XLSX.utils.encode_cell({ r, c })]?.v ?? merged[r + ':' + c];
      return v instanceof Date ? v.toISOString().slice(0, 10) : norm(v);
    };
    const col = detectarColumnas(ws, ref, val);
    const cat = {}, areas = {}, items = [], alertas = [], vistos = {};
    for (let r = col.headerRow + 1; r <= ref.e.r; r++) {
      const edificio = val(r, col.edificio), piso = val(r, col.piso), oficina = val(r, col.oficina);
      const serial = val(r, col.serial), tipo = val(r, col.tipo);
      const serialEquipo = col.serialEquipo >= 0 ? val(r, col.serialEquipo) : '';
      if (!serial && !tipo && !oficina) continue;
      const valido = /^\d{9,16}$/.test(serial);
      if (!valido) {
        // Sin serial no hay equipo: se reporta en Alertas pero NO cuenta en las estadísticas.
        alertas.push({ jornada: nombreHoja, fila: r + 1, serial, motivo: 'Serial no numérico o vacío' });
        continue;
      }
      if (vistos[serial] !== undefined) alertas.push({ jornada: nombreHoja, fila: r + 1, serial, motivo: 'Serial duplicado (fila ' + (vistos[serial] + 1) + ')' });
      else vistos[serial] = r;
      const areaId = clave([edificio, piso, oficina].join('|')) || 'sin-area';
      areas[areaId] ||= { id: areaId, edificio, piso, oficina };
      const s = serial;
      const obs = val(r, col.observaciones);
      // SheetJS guarda el relleno en s.fgColor (algunas versiones, en s.fill.fgColor).
      // Sin color reconocido el equipo sigue PENDIENTE, aunque tenga fecha o semestre.
      const estilo = ws[XLSX.utils.encode_cell({ r, c: col.serial })]?.s || {};
      let crudo = String(estilo.fgColor?.rgb || estilo.fill?.fgColor?.rgb || '')
        .toUpperCase().replace(/^0X/, '');
      if (crudo.length === 8) crudo = crudo.slice(-6);
      const color = crudo;
      let estado = 'PENDIENTE';
      if (color === '00B0F0') estado = 'ALTA';
      else if (color === 'FF0000' || color === 'FF3300' || /no se encuentra/i.test(obs)) estado = 'AUSENTE';
      else if (color === 'FFC000' || color === 'ED7D31' || (obs && !/^sin novedad/i.test(obs))) estado = 'NOVEDAD';
      else if (color === '92D050' || color === '70AD47') estado = 'OK';
      if (!cat[s]) cat[s] = { serial: s, serialEquipo, areaId, edificio, piso, oficina, tipo, serialValido: valido };
      else if (serialEquipo && !cat[s].serialEquipo) cat[s].serialEquipo = serialEquipo;
      items.push({ key: val(r, col.clave) || s, serial: s, serialEquipo, areaId, edificio, piso, oficina, tipo, estado,
        novedad: estado === 'NOVEDAD' ? obs : '', programada: val(r, col.programada).slice(0, 10),
        ejecutada: val(r, col.ejecutada).slice(0, 10), tecnico: val(r, col.tecnico),
        semestre: val(r, col.semestre), duracion: val(r, col.duracion), filaExcel: r + 1, serialValido: valido });
    }
    if (!items.length) throw new Error('La hoja no tiene equipos');
    const anio = (nombreHoja.match(/\d{4}/) || [new Date().getFullYear()])[0];
    const sem = (nombreHoja.match(/[AB]$/i) || [''])[0].toUpperCase();
    return {
      generado: hora(), fuente: state.archivoMeta?.nombre || nombreHoja, columnas: col,
      areas: Object.values(areas), catalogo: Object.values(cat),
      jornadas: [{ id: clave(nombreHoja), nombre: `Preventivo ${sem} ${anio}`.trim(), semestre: sem, anio,
        tecnico: items.find((i) => i.tecnico)?.tecnico || '',
        items }],
      alertas,
      resumen: { equiposUnicos: Object.keys(cat).length, areas: Object.keys(areas).length, jornadas: 1, registros: items.length, alertas: alertas.length },
    };
  }

  /** Detecta las columnas de una pestaña que llega como matriz de valores. */
  function columnasDesdeValores(valores, dadas) {
    if (dadas && typeof dadas.serial === 'number' && typeof dadas.headerRow === 'number') {
      return { ...COLUMNAS_POR_DEFECTO, ...dadas };
    }
    const map = { ...COLUMNAS_POR_DEFECTO };
    let fila = -1;
    for (let r = 0; r < Math.min(valores.length, 16); r++) {
      if ((valores[r] || []).some((v) => /serial/i.test(String(v ?? '')))) { fila = r; break; }
    }
    if (fila < 0) return map;
    map.headerRow = fila;
    const patrones = {
      edificio: /edificio|sede|bloque/i, piso: /piso|nivel/i, oficina: /oficina|dependencia|area/i,
      serial: /serial\s*(udes|inventario)|numero\s*de\s*inventario|n[ií]mero\s*de\s*inventario/i,
      serialEquipo: /serial\s*del\s*equipo|serial\s*equipo|serial\s*de\s*f[aá]brica|service\s*tag/i,
      clave: /clave\s*registro|clave\s*de\s*registro/i,
      tipo: /tipo.*equipo|equipo/i, programada: /fecha.*programada|programad/i,
      ejecutada: /fecha.*ejecutada|ejecutad/i, tecnico: /tecnico|técnico/i, semestre: /semestre/i,
      duracion: /tiempo|duracion|duración/i, seguimiento: /seguimiento/i,
      observaciones: /observacion|observación|novedad/i,
    };
    (valores[fila] || []).forEach((h, c) => {
      if (!h) return;
      for (const [k, re] of Object.entries(patrones)) {
        if (re.test(String(h)) && (k === 'serialEquipo' || k === 'clave' || map[k] === COLUMNAS_POR_DEFECTO[k])) map[k] = c;
      }
    });
    return map;
  }

  /** Reconstruye el cronograma local desde la pestaña del usuario en Sheets. */
  function dataDesdeSheet(r) {
    const valores = Array.isArray(r?.valores) ? r.valores : [];
    if (!valores.length) return null;
    const hojaNombre = norm(r.hoja) || 'Google Sheet';
    const col = columnasDesdeValores(valores, r.columnas);
    const areas = {}, items = [], alertas = [], cat = {}, vistos = {};
    let ed = '', pi = '', of = '';
    for (let r0 = col.headerRow + 1; r0 < valores.length; r0++) {
      const fila = valores[r0] || [];
      const val = (c) => (c >= 0 && c < fila.length ? norm(fila[c]) : '');
      const rawE = val(col.edificio), rawP = val(col.piso), rawO = val(col.oficina);
      if (rawE) ed = rawE;
      if (rawP) pi = rawP;
      if (rawO) of = rawO;
      const edificio = ed, piso = pi, oficina = of;
      const serial = val(col.serial), tipo = val(col.tipo), serialEquipo = val(col.serialEquipo);
      if (!serial && !tipo && !rawO && !rawE && !rawP) continue;
      const valido = /^\d{9,16}$/.test(serial);
      if (!valido) {
        alertas.push({ jornada: hojaNombre, fila: r0 + 1, serial, motivo: 'Serial no numérico o vacío' });
        continue;
      }
      let key = val(col.clave) || serial;
      if (vistos[key]) key = key + '#' + (r0 + 1);
      vistos[key] = true;
      const reubicado = key !== serial;
      const areaId = clave([edificio, piso, oficina].join('|')) || 'sin-area';
      areas[areaId] ||= { id: areaId, edificio, piso, oficina };
      const obs = val(col.observaciones);
      if (!cat[serial]) {
        cat[serial] = { serial, serialEquipo, areaId, edificio, piso, oficina, tipo, serialValido: valido };
      } else if (serialEquipo && !cat[serial].serialEquipo) cat[serial].serialEquipo = serialEquipo;
      items.push({
        key, serial, serialEquipo, areaId, edificio, piso, oficina, tipo, estado: 'PENDIENTE',
        nuevaUbicacion: reubicado,
        novedad: '', programada: val(col.programada).slice(0, 10),
        ejecutada: val(col.ejecutada).slice(0, 10), tecnico: val(col.tecnico),
        semestre: val(col.semestre), duracion: val(col.duracion),
        filaExcel: r0 + 1, serialValido: valido,
      });
    }
    if (!items.length) return null;
    const anio = (hojaNombre.match(/\d{4}/) || [new Date().getFullYear()])[0];
    const sem = (hojaNombre.match(/[AB]$/i) || [''])[0].toUpperCase();
    return {
      generado: hora(), fuente: hojaNombre + ' · Google Sheet', columnas: col,
      areas: Object.values(areas), catalogo: Object.values(cat),
      jornadas: [{ id: clave(hojaNombre), nombre: `Preventivo ${sem} ${anio}`.trim(), semestre: sem, anio,
        tecnico: items.find((i) => i.tecnico)?.tecnico || '', items }],
      alertas,
      resumen: { equiposUnicos: Object.keys(cat).length, areas: Object.keys(areas).length,
        jornadas: 1, registros: items.length, alertas: alertas.length },
    };
  }

  /** Al entrar en un teléfono sin cronograma, se toma el que ya está en su pestaña. */
  async function restaurarDesdeSheet() {
    if (!state.sesion || !tokenSesion() || state.data || state.restaurando) return false;
    state.restaurando = true;
    render();
    try {
      const r = await jsonpApi({ accion: 'datos', token: tokenSesion() });
      if (!r?.ok) {
        if (!r?.caducada) toast(r?.error || 'No se pudo recuperar tu cronograma');
        return false;
      }
      if (!Array.isArray(r.valores)) {
        toast('Actualiza la parte del servidor para recuperar tu cronograma automáticamente.');
        return false;
      }
      if (r.vacia || !r.valores.length) return false;
      const data = dataDesdeSheet(r);
      if (!data) return false;
      state.data = data;
      state.jornadaId = data.jornadas[0].id;
      state.archivoMeta = null;
      state.config.hoja = norm(r.hoja) || state.config.hoja;
      escribir(K.config, state.config);
      escribir(K.jornada, state.jornadaId);
      state.progress[state.jornadaId] ||= {};
      normalizarClaves();
      guardarDataset();
      aplicarCambiosSheet({ ok: true, version: r.version, hoja: r.hoja,
        filas: r.filas || [], generado: r.generado, columnas: r.columnas });
      toast('Cronograma recuperado de tu pestaña ' + (r.hoja || ''));
      return true;
    } catch (e) {
      console.warn(e);
      if (!/conectar/i.test(e.message || '')) toast('No se pudo recuperar: ' + e.message);
      return false;
    } finally {
      state.restaurando = false;
      render();
      setTimeout(() => sincronizarAuto(), 500);
    }
  }

  /* ---------------- informe final ---------------- */

  async function generarInforme() {
    if (!state.data) { toast('No hay cronograma'); return; }
    const btn = document.querySelector('[data-act=informe]');
    if (btn) { btn.disabled = true; btn.textContent = 'Generando…'; }
    try {
      const j = jornada(); const col = columnas(); const s = stats();
      let wb;
      const blob = await archivoLeer();
      if (blob && window.ExcelJS) {
        wb = new ExcelJS.Workbook(); await wb.xlsx.load(await blob.arrayBuffer());
      } else {
        wb = new ExcelJS.Workbook();
      }
      let ws = wb.getWorksheet(nombreHoja());
      if (!ws) ws = wb.addWorksheet(nombreHoja());

      const headerRow = col.headerRow + 1;
      // Si no hay columna "Serial del equipo", la creamos al final del Excel.
      if (col.serialEquipo == null || col.serialEquipo < 0) {
        col.serialEquipo = Math.max(col.observaciones + 1, 12);
      }
      const encabezados = ['EDIFICIO', 'PISO', 'OFICINA', 'SERIAL UDES', 'TIPO EQUIPO', 'FECHA PROGRAMADA',
        'FECHA EJECUTADA', 'TÉCNICO', 'SEMESTRE', 'TIEMPO EJECUCIÓN', 'FECHA SEGUIMIENTO', 'OBSERVACIONES', 'SERIAL EQUIPO'];

      // 1) Guardar los valores de las celdas combinadas ANTES de separarlas.
      //    Si no, al insertar un alta las filas de abajo pierden su área/fecha.
      const merges = [];
      for (const ref of [...(ws.model.merges || [])]) {
        try { merges.push({ ref, ...XLSX.utils.decode_range(ref) }); } catch (_) {}
      }
      const fechaProgramada = {};
      for (const m of merges) {
        if (m.s.c === m.e.c && m.s.c === col.programada) {
          const master = ws.getRow(m.s.r + 1).getCell(m.s.c + 1);
          const dato = { valor: master.value, estilo: { ...master.style } };
          for (let r = m.s.r; r <= m.e.r; r++) fechaProgramada[r + 1] = dato;
        }
      }

      // 2) Descombinar todas las columnas de la tabla. Sin combinaciones, insertar
      //    una fila dentro de un área no descoloca las áreas ni las fechas de abajo.
      const libres = new Set([col.edificio, col.piso, col.oficina, col.serial, col.tipo, col.programada,
        col.ejecutada, col.tecnico, col.semestre, col.duracion, col.seguimiento, col.observaciones, col.serialEquipo]);
      for (const m of merges) {
        if ([...libres].some((c) => c >= m.s.c && c <= m.e.c)) {
          try { ws.unMergeCells(m.ref); } catch (_) {}
        }
      }

      // 3) Repetir edificio/piso/oficina en cada fila y restaurar la fecha
      //    programada. Así el informe se puede filtrar y ninguna fila queda vacía.
      const texto = (v) => String(v == null ? '' : (v.text != null ? v.text : v)).replace(/\s+/g, ' ').trim();
      const ultima = Math.max(ws.rowCount, headerRow);
      const areaFila = {};
      let ed = '', pi = '', of = '';
      for (let r = headerRow + 1; r <= ultima; r++) {
        const row = ws.getRow(r);
        const cel = (c) => row.getCell(c + 1);
        const vE = texto(cel(col.edificio).value) || ed;
        const vP = texto(cel(col.piso).value) || pi;
        const vO = texto(cel(col.oficina).value) || of;
        if (texto(cel(col.edificio).value) !== vE) cel(col.edificio).value = vE;
        if (texto(cel(col.piso).value) !== vP) cel(col.piso).value = vP;
        if (texto(cel(col.oficina).value) !== vO) cel(col.oficina).value = vO;
        const vF = cel(col.programada).value;
        const datoF = fechaProgramada[r];
        if ((vF == null || texto(vF) === '') && datoF && datoF.valor != null) {
          const cf = cel(col.programada);
          // Copiar también el formato de fecha del bloque combinado: sin esto
          // Excel mostraba la fecha como número (46289) en las filas de abajo.
          cf.style = { ...datoF.estilo };
          cf.value = datoF.valor;
        }
        ed = vE; pi = vP; of = vO;
        areaFila[r] = [norm(vE), norm(vP), norm(vO)].join('|');
      }

      // 4) Encabezados (también cuando el informe se genera sin el archivo original).
      encabezados.forEach((t, i) => {
        const c = i === 12 ? col.serialEquipo : i;
        const cell = ws.getRow(headerRow).getCell(c + 1);
        if (!cell.value) cell.value = t;
      });

      // 5) Fila real de cada serial y última fila con equipo de cada área.
      const filaPorSerial = {};
      const basePorArea = {};
      const lastRow = Math.max(ws.rowCount, headerRow);
      for (let r = headerRow + 1; r <= lastRow; r++) {
        // La última fila del área puede no tener serial (bordes, "S S", notas),
        // pero igual marca dónde termina el área para las altas.
        if (areaFila[r]) basePorArea[areaFila[r]] = r;
        const k = digitos(ws.getRow(r).getCell(col.serial + 1).value);
        if (k) filaPorSerial[k] = r;
      }

      let registrados = 0;
      const escribirFila = (fila, it, pr, est) => {
        fila.getCell(col.edificio + 1).value = it.edificio;
        fila.getCell(col.piso + 1).value = it.piso;
        fila.getCell(col.oficina + 1).value = it.oficina;
        fila.getCell(col.serial + 1).value = it.serial;
        fila.getCell(col.tipo + 1).value = it.tipo;
        fila.getCell(col.ejecutada + 1).value = hoy();
        fila.getCell(col.tecnico + 1).value = pr.tecnico || state.config.tecnico || it.tecnico || j.tecnico || '';
        fila.getCell(col.semestre + 1).value = pr.semestre || it.semestre || j.semestre || '';
        fila.getCell(col.duracion + 1).value = pr.horasTexto || horasTexto(pr.horas || 1);
        fila.getCell(col.seguimiento + 1).value = null;
        fila.getCell(col.observaciones + 1).value = pr.novedad || observacionFinal(est, '', it);
        fila.getCell(col.serialEquipo + 1).value = pr.serialEquipo || it.serialEquipo || '';
        const c = fila.getCell(col.serial + 1);
        // ExcelJS comparte el objeto de estilo entre celdas cargadas del XLSX;
        // sin esta copia, el último color sobrescribe todos los anteriores.
        c.style = { ...c.style };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ESTADOS[est].argb } };
        // Solo cambia el fondo; el número queda en negro y se respeta el resto de la fuente.
        c.font = { ...(c.font || {}), color: { argb: 'FF000000' } };
        registrados++;
      };

      // 6) Escribir los equipos que ya existen y agrupar los nuevos por área.
      const grupos = new Map();
      const usadas = {};
      for (const it of items()) {
        const pr = progreso(j.id, itemKey(it)) || {};
        const est = pr.registrado ? pr.estado : 'PENDIENTE';
        if (est === 'PENDIENTE') continue;
        // Un equipo reubicado conserva su fila original intacta y se escribe
        // como fila nueva dentro del área de destino.
        const fila = it.nuevaUbicacion ? 0 : filaPorSerial[digitos(it.serial)];
        if (fila && !usadas[fila]) {
          usadas[fila] = true;
          escribirFila(ws.getRow(fila), it, pr, est);
        } else {
          const key = [norm(it.edificio), norm(it.piso), norm(it.oficina)].join('|');
          if (!grupos.has(key)) grupos.set(key, { key, base: basePorArea[key] || 0, lista: [] });
          grupos.get(key).lista.push({ it, pr, est });
        }
      }

      // 7) Insertar cada grupo de altas justo después del último equipo de su área.
      //    Se procesan las áreas de abajo hacia arriba y cada grupo se inserta de
      //    una sola vez: así varias altas en la misma área conservan su orden y no
      //    se corren las filas de las áreas siguientes.
      const maxCol = Math.max(ws.columnCount || 0, 13, col.serialEquipo + 1);
      const estiloDesde = (dst, srcRow) => {
        const src = ws.getRow(srcRow);
        for (let c = 1; c <= maxCol; c++) dst.getCell(c).style = { ...src.getCell(c).style };
        dst.height = src.height;
      };
      const alFinalDelMedio = [];
      const alFinal = [];
      for (const g of grupos.values()) {
        if (g.base > 0 && g.base < lastRow) alFinalDelMedio.push(g);
        else alFinal.push(g);
      }
      alFinalDelMedio.sort((a, b) => b.base - a.base);
      for (const g of alFinalDelMedio) {
        // ExcelJS recibe las filas nuevas como argumentos separados, no como arreglo.
        ws.spliceRows(g.base + 1, 0, ...g.lista.map(() => []));
        g.lista.forEach((n, i) => {
          const dst = ws.getRow(g.base + 1 + i);
          estiloDesde(dst, g.base);
          escribirFila(dst, n.it, n.pr, n.est);
        });
      }
      // Sin área en el cronograma (o área final): se agregan al final, en orden.
      let destino = Math.max(ws.rowCount, lastRow) + 1;
      for (const g of alFinal) {
        g.lista.forEach((n) => {
          const dst = ws.getRow(destino++);
          if (g.base > 0) estiloDesde(dst, g.base);
          escribirFila(dst, n.it, n.pr, n.est);
        });
      }

      if (wb.getWorksheet('RESUMEN')) wb.removeWorksheet('RESUMEN');
      const res = wb.addWorksheet('RESUMEN');
      res.addRows([
        ['INFORME DE MANTENIMIENTO PREVENTIVO'],
        ['Hoja', nombreHoja()],
        ['Archivo', state.archivoMeta?.nombre || state.data.fuente || ''],
        ['Técnico', state.config.tecnico || j.tecnico || ''],
        ['Generado', hora()],
        [],
        ['ESTADO', 'CANTIDAD', 'COLOR'],
        ...['OK', 'NOVEDAD', 'AUSENTE', 'ALTA', 'PENDIENTE'].map((e) => [ESTADOS[e].label, s[e] || 0, '']),
        [],
        ['TOTAL EQUIPOS', s.TOTAL],
        ['REGISTRADOS', registrados],
        ['PENDIENTES', s.PENDIENTE || 0],
        ['TOTAL HORAS', Number(s.HORAS.toFixed(1))],
        ['FECHA EJECUCIÓN', 'Automática: ' + hoy()],
        ['FECHA SEGUIMIENTO', 'En blanco (la llena otra persona)'],
      ]);
      res.getColumn(1).width = 30; res.getColumn(2).width = 42; res.getColumn(3).width = 14;
      res.getCell(1, 1).font = { bold: true, size: 14 };
      res.getCell(7, 1).font = { bold: true };

      const buf = await wb.xlsx.writeBuffer();
      await guardarArchivo(buf, `informe_${j.id}_${hoy()}.xlsx`,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      toast(`Informe listo · ${registrados} equipos`);
    } catch (e) {
      toast('No se pudo generar: ' + e.message);
      console.error(e);
    } finally {
      if (btn) { btn.disabled = false; btn.textContent = '↧ Generar informe final (.xlsx)'; }
    }
  }

  async function exportar() {
    const j = jornada(); if (!j) return;
    const filas = items().map((i) => {
      const pr = progreso(j.id, itemKey(i)) || {};
      const est = pr.estado || i.estado || 'PENDIENTE';
      return { Jornada: j.nombre, Serial: i.serial, Edificio: i.edificio, Piso: i.piso, Oficina: i.oficina,
        Tipo: i.tipo, Estado: est, EstadoTexto: ESTADOS[est]?.label || est,
        Novedad: pr.novedad || i.novedad || '', Horas: pr.horas || 1, HorasTexto: pr.horasTexto || '',
        Tecnico: pr.tecnico || state.config.tecnico || i.tecnico || '', FechaEjecucion: est === 'PENDIENTE' ? '' : hoy(),
        FechaSeguimiento: '', FilaExcel: i.filaExcel || '' };
    });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(filas), 'Ejecuciones');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(
      filas.filter((f) => ['ALTA', 'AUSENTE'].includes(f.Estado))), 'Cambios');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(
      (state.data.alertas || []).map((a) => ({ Jornada: a.jornada, Fila: a.fila, Serial: a.serial, Motivo: a.motivo }))), 'Alertas');
    const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    await guardarArchivo(buf, `control_${j.id}_${hoy()}.xlsx`,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    toast('Planilla de control lista');
  }

  function filaPayload(i, pr, j, soloRegistrados) {
    // En los envíos al Sheet solo cuenta lo que se grabó en el teléfono.
    // El color verde del Excel original NO significa que el equipo fue ejecutado.
    const est = soloRegistrados ? (pr?.registrado ? pr.estado : 'PENDIENTE')
      : (pr?.estado || i.estado || 'PENDIENTE');
    return { serial: i.serial, clave: itemKey(i), nuevaUbicacion: !!i.nuevaUbicacion,
      serialEquipo: norm(pr?.serialEquipo || i.serialEquipo || ''), estado: est, edificio: i.edificio, piso: i.piso, oficina: i.oficina,
      tipo: i.tipo, programada: i.programada || '', semestre: i.semestre || j.semestre || '',
      fecha: est === 'PENDIENTE' ? '' : (pr?.fecha || hoy()),
      tecnico: pr?.tecnico || state.config.tecnico || j.tecnico || '',
      horas: pr?.horas || 1, horasTexto: pr?.horasTexto || '', seguimiento: '',
      observaciones: pr?.novedad || observacionFinal(est, '', i), color: ESTADOS[est]?.argb || ESTADOS.PENDIENTE.argb };
  }

  /** POST al Web App con límite de tiempo: si la señal se cuelga, se encola el registro. */
  function postSheet(url, body, ms) {
    return new Promise((res, rej) => {
      const t = setTimeout(() => rej(new Error('Tiempo de espera agotado')), ms || 12000);
      fetch(url, { method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'text/plain;charset=UTF-8' }, body })
        .then(() => { clearTimeout(t); res(); })
        .catch((e) => { clearTimeout(t); rej(e); });
    });
  }

  /**
   * Solo los equipos que el usuario realmente guardó. Antes se enviaban los 296
   * (casi todos PENDIENTE) y el script los descartaba; ahora el payload viaja
   * ligero y Apps Script ni siquiera los procesa.
   */
  function filasActuales() {
    const j = jornada(); if (!j) return [];
    const prs = state.progress[j.id] || {};
    const out = [];
    for (const i of items()) {
      const pr = prs[itemKey(i)];
      if (!pr?.registrado) continue;
      out.push(filaPayload(i, pr, j, true));
    }
    return out;
  }

  /** Huella de una fila leída del Sheet: detecta cambios aunque la fecha sea igual. */
  function firmaFilaSheet(f) {
    return [f.estado, norm(f.fecha), norm(f.horasTexto), norm(f.observaciones), norm(f.serialEquipo)].join('~');
  }

  /** Guardamos la huella POR CLAVE para reenviar solo lo que cambió.
   *  La clave distingue la fila original de un alta reubicada con el mismo serial. */
  function firmaSyncObj() {
    const out = {};
    filasActuales().forEach((f) => { out[f.clave] = firmaFilaSheet(f); });
    return out;
  }

  function filasCambiantes() {
    const actuales = filasActuales();
    const guardada = leer(K.firma, null);
    if (!guardada || typeof guardada !== 'object' || Array.isArray(guardada)) return actuales;
    const firma = {};
    actuales.forEach((f) => { firma[f.clave] = firmaFilaSheet(f); });
    return actuales.filter((f) => guardada[f.clave] !== firma[f.clave]);
  }

  /** Convierte la hoja original del Excel en un payload que Apps Script puede recrear. */
  async function serializarHoja(nombreHoja) {
    const blob = await archivoLeer();
    if (!blob) return null;
    const wb = XLSX.read(await blob.arrayBuffer(), { type: 'array', cellStyles: true, cellDates: true });
    const ws = wb.Sheets[nombreHoja];
    if (!ws) return null;
    const ref = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    const nFil = ref.e.r + 1, nCol = ref.e.c + 1;
    const valores = [], tipos = [], estilos = [];
    for (let r = 0; r < nFil; r++) {
      const vf = [], tf = [], ef = [];
      for (let c = 0; c < nCol; c++) {
        const cel = ws[XLSX.utils.encode_cell({ r, c })];
        if (!cel) { vf.push(''); tf.push(''); ef.push({}); continue; }
        let v = cel.v;
        if (v instanceof Date) v = v.toISOString().slice(0, 10);
        vf.push(v == null ? '' : v);
        tf.push(cel.t === 'd' ? 'd' : '');
        const s = cel.s || {};
        const bg = s.patternType === 'solid' && s.fgColor ? String(s.fgColor.rgb || '') : '';
        const fg = s.font?.color?.rgb ? String(s.font.color.rgb) : '';
        ef.push({ bg: bg.replace(/^0x/, ''), fg: fg.replace(/^0x/, '') });
      }
      valores.push(vf); tipos.push(tf); estilos.push(ef);
    }
    const merges = (ws['!merges'] || []).map((m) => [m.s.r, m.s.c, m.e.r, m.e.c]);
    const cols = (ws['!cols'] || []).slice(0, nCol).map((c) => c ? Math.round(c.wpx || ((c.width || 10) * 7) + 5) : 0);
    const rows = (ws['!rows'] || []).slice(0, nFil).map((h) => h ? Math.round(h.hpx || ((h.hpt || 15) * 1.33)) : 0);
    while (cols.length < nCol) cols.push(0);
    while (rows.length < nFil) rows.push(0);
    const col = columnas();
    return { valores, tipos, estilos, merges, cols, rows, congelar: (col.headerRow || 0) + 1 };
  }

  /** Reemplaza la pestaña remota de ESTA cuenta con la hoja del cronograma cargado. */
  async function subirCronograma(nombre) {
    const url = apiUrl();
    if (!url || !nombre || !tokenSesion()) { escribir(K.cargar, { hoja: nombre }); return false; }
    try {
      const base = await serializarHoja(nombre);
      if (!base) throw new Error('No se pudo leer el Excel original');
      const j = jornada();
      await postSheet(url, JSON.stringify({
        token: tokenSesion(),
        hoja: hojaRemota(), jornada: j ? j.id : nombre, fecha: hora(),
        tecnico: state.config.tecnico || j?.tecnico || '',
        columnas: columnas(),
        total: items().length, modo: 'cargar',
        ...base, filas: filasActuales(),
      }));
      localStorage.removeItem(K.cargar);
      // La carga completa ya incluyó todos los registros: no hace falta volver
      // a enviarlos en el primer auto-sync.
      escribir(K.pendiente, []);
      escribir(K.firma, firmaSyncObj());
      return true;
    } catch (e) {
      escribir(K.cargar, { hoja: nombre, error: e.message });
      return false;
    }
  }

  function pendientes() { return leer(K.pendiente, []); }
  function marcarPendiente(serial) {
    const p = pendientes();
    if (p.indexOf(serial) === -1) { p.push(serial); escribir(K.pendiente, p); }
  }
  function limpiarPendiente(serial) { escribir(K.pendiente, pendientes().filter((s) => s !== serial)); }

  /** Envía UN solo equipo al Google Sheet en cuanto se guarda. Devuelve true si llegó. */
  async function enviarFila(id) {
    const url = apiUrl();
    if (!url || !tokenSesion()) return false;
    const j = jornada();
    const item = items().find((i) => itemKey(i) === id) || items().find((i) => i.serial === id);
    if (!item) return false;
    const claveItem = itemKey(item);
    try {
      await postSheet(url, JSON.stringify({ token: tokenSesion(),
        hoja: hojaRemota(), jornada: j.id, fecha: hora(),
        tecnico: state.config.tecnico || j.tecnico || '', columnas: columnas(),
        total: items().length, modo: 'fila', filas: [filaPayload(item, progreso(j.id, claveItem), j, true)] }));
      limpiarPendiente(claveItem);
      return true;
    } catch (e) { marcarPendiente(claveItem); return false; }
  }

  /** Reenvía toda la cola en UN solo POST en vez de uno por serial. */
  async function reintentarPendientes() {
    const url = apiUrl();
    const lista = pendientes().filter((s) => items().some((i) => itemKey(i) === s || i.serial === s));
    if (!url || !tokenSesion() || !lista.length) return;
    const j = jornada(); if (!j) return;
    const filas = lista.map((s) => {
      const it = items().find((i) => itemKey(i) === s) || items().find((i) => i.serial === s);
      return filaPayload(it, progreso(j.id, itemKey(it)), j, true);
    });
    try {
      await postSheet(url, JSON.stringify({ token: tokenSesion(),
        hoja: hojaRemota(), jornada: j.id, fecha: hora(),
        tecnico: state.config.tecnico || j.tecnico || '', columnas: columnas(),
        total: items().length, modo: 'fila', filas }));
      escribir(K.pendiente, []);
      escribir(K.firma, firmaSyncObj());
    } catch (_) { /* se quedan en cola para el próximo auto-sync */ }
  }

  /* Una sola lectura JSONP a la vez. Varios escaneos seguidos se agrupan y
   * nunca quedan scripts colgados esperando 15 s. */
  let pullEnCurso = false, pullPendiente = false, pullTimer = null, ultimoPull = 0;
  const PULL_MIN = 2000;

  function terminarPull() {
    pullEnCurso = false;
    ultimoPull = Date.now();
    if (pullPendiente) { pullPendiente = false; setTimeout(solicitarPull, 60); }
  }

  /** Pide traer cambios del Sheet, agrupando las solicitudes simultáneas. */
  function solicitarPull() {
    if (!state.data || !apiUrl() || !tokenSesion()) return;
    if (pullEnCurso) { pullPendiente = true; return; }
    const espera = PULL_MIN - (Date.now() - ultimoPull);
    if (espera > 0) {
      clearTimeout(pullTimer);
      pullTimer = setTimeout(() => { ultimoPull = Date.now() - PULL_MIN + 1; solicitarPull(); }, espera);
      return;
    }
    clearTimeout(pullTimer);
    leerDesdeSheets(apiUrl(), tokenSesion());
  }

  /** Lee la pestaña de la cuenta por JSONP (Apps Script no manda cabeceras CORS). */
  function leerDesdeSheets(url, token) {
    const destino = norm(url || apiUrl());
    if (!destino || !token || !state.data) return;
    pullEnCurso = true;
    const cb = '__prevPull';
    let terminado = false;
    const s = document.createElement('script');
    const t = setTimeout(() => fin(false), 20000);
    function fin(ok) {
      if (terminado) return;
      terminado = true;
      clearTimeout(t);
      try { s.remove(); } catch (_) {}
      if (!ok) escribir(K.sync, { hora: hora(), ok: false, error: 'No se pudo leer el Sheet' });
      terminarPull();
    }
    window[cb] = function (data) { try { aplicarCambiosSheet(data); } finally { fin(true); } };
    const sep = destino.indexOf('?') >= 0 ? '&' : '?';
    const src = destino + sep + 'accion=pull&token=' + encodeURIComponent(token)
      + '&callback=' + cb + '&t=' + Date.now();
    s.src = src;
    s.onerror = () => fin(false);
    document.head.appendChild(s);
  }

  /** Aplica al teléfono lo que cambiaron en el Sheet, incluso solo el color. */
  function aplicarCambiosSheet(data) {
    if (data?.caducada) { sesionExpirada('Tu sesión expiró. Entra de nuevo.'); return; }
    if (!data || !data.ok) { if (data?.error) toast('Sheets: ' + data.error); return; }
    const j = jornada(); if (!j) return;
    if (!state.progress[j.id]) state.progress[j.id] = {};
    const todas = data.filas || [];
    const coloreadas = todas.filter((f) => f.estado).length;
    const conDatos = todas.filter((f) => norm(f.fecha) || norm(f.observaciones) || norm(f.horasTexto)).length;
    const baseSync = { hora: hora(), ok: true, coloreadas: coloreadas,
      conDatos: conDatos, version: data.version, ultimo: data.ultimo };

    // No sobrescribimos lo que todavía no se envió, pero SÍ traemos el resto
    // de cambios del Sheet (por ejemplo un azul nuevo en otro serial).
    const locales = new Set((pendientes() || []).concat(filasCambiantes().map((f) => f.clave)));

    const areaPorFila = (f) => {
      const u = (v) => norm(v).toUpperCase();
      const enc = areas().find((a) =>
        (!u(f.edificio) || u(a.edificio) === u(f.edificio)) &&
        (!u(f.piso) || u(a.piso) === u(f.piso)) &&
        (!u(f.oficina) || u(a.oficina) === u(f.oficina)));
      if (enc) return enc;
      if (!u(f.edificio) && !u(f.piso) && !u(f.oficina)) return areas()[0] || null;
      // Un alta pudo crear un área que este teléfono todavía no conoce.
      const areaId = clave([f.edificio, f.piso, f.oficina].join('|')) || 'sin-area';
      let nueva = areas().find((a) => a.id === areaId);
      if (!nueva) {
        nueva = { id: areaId, edificio: f.edificio || '', piso: f.piso || '', oficina: f.oficina || '' };
        (state.data.areas ||= []).push(nueva);
      }
      return nueva;
    };

    // La clave interna distingue una fila original de un alta con el mismo serial.
    const buscarItem = (f) => {
      const k = norm(f.clave) || norm(f.serial);
      const porClave = j.items.find((i) => itemKey(i) === k);
      if (porClave) return porClave;
      if (!k || k === norm(f.serial)) {
        return j.items.find((i) => !i.nuevaUbicacion && itemKey(i) === norm(f.serial)) || null;
      }
      return null;
    };

    let cambios = 0, omitidos = 0;
    todas.forEach((f) => {
      if (!f.estado) return;
      const claveFila = norm(f.clave) || norm(f.serial);
      if (!claveFila) return;
      if (locales.has(claveFila)) { omitidos++; return; }
      if (f.estado === 'PENDIENTE') {
        const item = buscarItem(f);
        const k = item ? itemKey(item) : claveFila;
        const filaSheet = Number(f.fila) || 0;
        if (item && filaSheet && item.filaExcel !== filaSheet) {
          item.filaExcel = filaSheet; cambios++;
        }
        const pr = state.progress[j.id][k];
        if (item && pr?.registrado) {
          delete state.progress[j.id][k];
          delete item.estado;
          item.novedad = '';
          cambios++;
        }
        return;
      }
      let item = buscarItem(f);
      let nuevo = false;
      // Un serial nuevo pintado en el Sheet también debe entrar a la app.
      if (!item && /^\d{6,}$/.test(digitos(f.serial))) {
        const area = areaPorFila(f);
        if (!area) return;
        const areaId = area.id;
        const reubicado = claveFila !== norm(f.serial);
        item = { key: claveFila, serial: f.serial, nuevaUbicacion: reubicado,
          serialEquipo: norm(f.serialEquipo), areaId, edificio: f.edificio || area.edificio || '',
          piso: f.piso || area.piso || '', oficina: f.oficina || area.oficina || '',
          tipo: f.tipo || 'OTRO', programada: '', tecnico: f.tecnico || '',
          duracion: f.horasTexto || '', filaExcel: Number(f.fila) || null, serialValido: true };
        if (!state.data.catalogo.some((c) => c.serial === f.serial)) {
          state.data.catalogo.push({ serial: f.serial, serialEquipo: norm(f.serialEquipo), areaId, edificio: item.edificio,
            piso: item.piso, oficina: item.oficina, tipo: item.tipo, serialValido: true });
        }
        insertarItemEnArea(item, areaId);
        nuevo = true;
      }
      if (!item) return;
      const k = itemKey(item);
      // La fila del Sheet pudo cambiar cuando se insertaron altas arriba:
      // guardarla evita que el informe local escriba en filas viejas.
      const filaSheet = Number(f.fila) || 0;
      if (filaSheet && item.filaExcel !== filaSheet) {
        item.filaExcel = filaSheet; cambios++;
      }
      const pr = state.progress[j.id][k];
      const firma = firmaFilaSheet(f);
      if (!nuevo && pr?.sheetFirma === firma) return; // ya se aplicó esta misma fila
      const cambiaEstado = nuevo || !pr || pr.estado !== f.estado;
      const tieneDatos = !!(norm(f.fecha) || norm(f.observaciones) || norm(f.horasTexto));
      if (!nuevo && !tieneDatos && !cambiaEstado) return; // mismo color que ya tenemos
      const h = horasDeTexto(f.horasTexto);
      const serialEquipo = norm(f.serialEquipo) || norm(pr?.serialEquipo) || norm(item.serialEquipo);
      if (serialEquipo) item.serialEquipo = serialEquipo;
      const novedad = norm(f.observaciones)
        || (cambiaEstado ? observacionFinal(f.estado, '', item) : (pr?.novedad || ''));
      state.progress[j.id][k] = {
        estado: f.estado,
        novedad: novedad,
        horas: h || (pr?.horas || 1),
        horasTexto: norm(f.horasTexto) || (pr?.horasTexto || horasTexto(pr?.horas || 1)),
        fecha: norm(f.fecha) || (pr?.fecha || hoy() + ' ' + hora().slice(11)),
        tecnico: f.tecnico || pr?.tecnico || state.config.tecnico || j.tecnico || '',
        serialEquipo: serialEquipo,
        registrado: true,
        // El Sheet ya tiene este contenido: no lo reenviamos de vuelta.
        sheetFirma: firmaFilaSheet({ estado: f.estado, fecha: norm(f.fecha) || (pr?.fecha || hoy() + ' ' + hora().slice(11)), horasTexto: norm(f.horasTexto) || (pr?.horasTexto || horasTexto(pr?.horas || 1)), observaciones: novedad, serialEquipo: serialEquipo }),
      };
      item.estado = f.estado;
      item.novedad = novedad;
      cambios++;
    });
    if (cambios) {
      guardarProgreso(); guardarDataset();
      escribir(K.firma, firmaSyncObj());
      const activo = document.activeElement;
      const escribiendo = activo && /^(INPUT|TEXTAREA|SELECT)$/.test(activo.tagName);
      if (!escribiendo) render();
      toast(cambios + ' cambio(s) traídos del Sheet');
    }
    const diag = data.ultimo;
    if (diag && diag.ok === false) toast('Sheets rechazó el envío: ' + (diag.error || 'revisa la sesión'));
    else if (diag?.diag?.fallos?.length) toast('Sheets: ' + diag.diag.fallos[0]);
    escribir(K.sync, Object.assign({}, baseSync, { cambios: cambios, omitidos: omitidos }));
  }

  let syncEnCurso = false;
  /** Enviar + traer. Se usa al abrir, cada 2 min, al volver la señal y al pulsar el botón. */
  async function sincronizar(silent) {
    const url = apiUrl();
    const out = $('#syncResult');
    if (!url) { if (!silent) toast('Falta configurar el servidor. Avisa al administrador.'); return false; }
    if (!tokenSesion()) { sesionExpirada('Entra de nuevo para sincronizar.'); return false; }
    if (syncEnCurso) return false;
    syncEnCurso = true;
    try {
      const j = jornada(); if (!j) return false;
      const filas = filasCambiantes();
      const sinCambios = !pendientes().length && !filas.length;

      // Tanto el botón como el auto-sync evitan reenviar lo idéntico: solo consultan.
      if (sinCambios) {
        escribir(K.sync, { hora: hora(), ok: true, cambios: 0, sinCambios: true, enviadas: 0 });
        solicitarPull();
        if (!silent && out) out.textContent = 'Sin cambios nuevos. Consultando ' + hojaRemota() + '…';
        return true;
      }

      let ok = false, msg = '';
      try {
        // Un POST con cientos de equipos puede agotar el tiempo en Apps Script.
        // Se envían solo los que cambiaron y en lotes de 40.
        const LOTE = 40;
        for (let i = 0; i < filas.length; i += LOTE) {
          await postSheet(url, JSON.stringify({ token: tokenSesion(),
            hoja: hojaRemota(), jornada: j.id, fecha: hora(),
            tecnico: state.config.tecnico || j.tecnico || '', columnas: columnas(),
            total: items().length, modo: 'total', filas: filas.slice(i, i + LOTE) }), 15000);
        }
        escribir(K.pendiente, []);
        escribir(K.firma, firmaSyncObj());
        ok = true; msg = 'Enviado y consultado ' + hora();
      } catch (e) {
        msg = 'No se pudo enviar: ' + e.message;
        // Si falla el envío, esos seriales quedan en cola para reintentarlos.
        const p = pendientes();
        filas.forEach((f) => { if (p.indexOf(f.clave) === -1) p.push(f.clave); });
        escribir(K.pendiente, p);
      }
      escribir(K.sync, { hora: hora(), ok: ok, cambios: 0, enviadas: filas.length });
      // Aunque el envío falle, consultamos el Sheet: los cambios hechos allá
      // (como un azul nuevo) no deben depender de que la subida funcione.
      solicitarPull();
      if (!silent) {
        if (out) out.textContent = msg + (ok ? '. Revisa tu pestaña ' + hojaRemota() + '.' : '.');
        if (ok) { toast('Datos enviados y consultados'); vibrar(100); setTimeout(() => render(), 2500); }
      }
      return ok;
    } finally { syncEnCurso = false; }
  }

  let autoEnCurso = false;
  async function sincronizarAuto() {
    if (autoEnCurso || !state.data || !state.sesion) return;
    autoEnCurso = true;
    try {
      const pendiente = leer(K.cargar, null);
      if (pendiente && apiUrl() && tokenSesion()) await subirCronograma(pendiente.hoja);
      if (!apiUrl() || !tokenSesion()) return;
      await sincronizar(true);
    } finally { autoEnCurso = false; }
  }

  function generarEtiquetas() {
    const ed = $('#etiEd')?.value || ''; const dest = $('#etiquetas');
    const lista = items().filter((i) => !ed || i.edificio === ed).slice(0, 300);
    dest.innerHTML = '<div class="small muted">Generando…</div>';
    setTimeout(() => {
      dest.innerHTML = `<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:6px">
        ${lista.map((i) => `<div style="border:1px dashed #bbb;padding:5px;text-align:center">
          <svg class="barcode" data-code="${esc(i.serial)}"></svg>
          <div class="tiny mono">${esc(i.serial)}</div><div class="tiny muted">${esc(i.tipo || '')}</div></div>`).join('')}
      </div><p class="tiny muted mt">${lista.length} etiquetas. Ctrl+P para imprimir.</p>`;
      dest.querySelectorAll('svg.barcode').forEach((svg) => {
        try { JsBarcode(svg, svg.dataset.code, { format: 'CODE128', width: 1.4, height: 34, displayValue: false, margin: 0 }); } catch (_) {}
      });
    }, 30);
  }

  /* ---------------- eventos ---------------- */

  document.addEventListener('click', async (e) => {
    const nav = e.target.closest('#bottomnav button');
    if (nav) { go('#/' + nav.dataset.nav); return; }
    if (e.target.closest('#btnBack')) { history.back(); return; }
    if (e.target.closest('#btnHelp')) { go('#/ayuda'); return; }
    if (e.target.closest('#btnCuenta')) { go('#/cuenta'); return; }
    const b = e.target.closest('[data-act]'); if (!b) return;
    switch (b.dataset.act) {
      case 'go': go(b.dataset.hash); break;
      case 'version-tap': {
        // Gesto oculto para el administrador: 5 toques en la versión del login
        // muestran el campo de URL. Los usuarios normales nunca lo ven.
        const ahora = Date.now();
        if (ahora - (state.ultimoTapVersion || 0) > 1500) state.tapsVersion = 0;
        state.ultimoTapVersion = ahora;
        state.tapsVersion = (state.tapsVersion || 0) + 1;
        if (state.tapsVersion >= 5) {
          state.tapsVersion = 0;
          state.mostrarUrl = true;
          render();
          toast('Configuración del servidor (solo administrador)');
        }
        break;
      }
      case 'cambiar-url': state.mostrarUrl = true; render(); break;
      case 'cancelar-url': state.mostrarUrl = false; render(); break;
      case 'guardar-url': {
        const u = norm($('#loginUrl')?.value);
        if (!u) return toast('Pega la URL del Web App');
        state.config.url = u;
        state.mostrarUrl = false;
        escribir(K.config, Object.assign({}, state.config, { url: u }));
        toast('Servidor guardado. Ya no se volverá a pedir.'); render(); break;
      }
      case 'ver-pass': {
        const inp = document.getElementById(b.dataset.target || '');
        if (inp) inp.type = inp.type === 'password' ? 'text' : 'password';
        break;
      }
      case 'entrar': await hacerLogin(); break;
      case 'login-otra': state.loginManual = true; render(); break;
      case 'entrar-guardado': await entrarRapidoGuardado(); break;
      case 'entrar-huella': await entrarConBiometria(); break;
      case 'activar-huella': await activarBiometriaRecordada(); break;
      case 'quitar-huella': {
        const rec = leerRecordado();
        if (rec) { rec.bio = false; rec.credentialId = ''; guardarRecordado(rec); }
        toast('Huella/Face ID desactivada en este teléfono.');
        render();
        break;
      }
      case 'olvidar-recordado':
        borrarRecordado();
        toast('Datos guardados eliminados de este teléfono.');
        render();
        break;
      case 'recuperar': await hacerRecuperar(); break;
      case 'cambiar-pass': await hacerCambioPass(); break;
      case 'logout': cerrarSesion('Sesión cerrada.'); break;
      case 'admin-refrescar': state.adminUsuarios = null; state.adminIntentado = false; cargarAdmin(); break;
      case 'admin-crear': {
        const usuario = norm($('#nuUsuario')?.value).toLowerCase().replace(/\s+/g, '');
        const nombre = norm($('#nuNombre')?.value);
        const cedula = digitos($('#nuCedula')?.value);
        const fecha = $('#nuFecha')?.value || '';
        if (!usuario) return toast('Escribe el usuario');
        if (!/^[a-z0-9._-]{3,30}$/.test(usuario)) return toast('Usuario: 3 a 30 letras, números, punto, guion o _');
        if (cedula.length < 6) return toast('Escribe una cédula válida');
        if (!fecha) return toast('Escribe la fecha de expedición');
        if ((state.adminUsuarios || []).some((u) => u.usuario === usuario)) {
          return toast('Ese usuario ya existe. Elige otro alias.');
        }
        await adminEnviar({ accion: 'admin_crear', usuario, nombre: nombre || usuario,
          cedula, fecha, rol: $('#nuRol')?.value || 'user' },
        'Usuario creado. Su contraseña inicial es la cédula.',
        (lista) => lista.some((u) => u.usuario === usuario)
          ? '' : 'No se creó la cuenta. Revisa la cédula y la fecha, o si el alias ya existe.');
        break;
      }
      case 'admin-editar': state.adminEdit = b.dataset.usuario; render(); break;
      case 'admin-edit-cancel': state.adminEdit = null; render(); break;
      case 'admin-edit-save': {
        const u = (state.adminUsuarios || []).find((x) => x.usuario === state.adminEdit);
        if (!u) { state.adminEdit = null; render(); return toast('Esa cuenta ya no existe.'); }
        const esPropia = u.usuario === state.sesion?.usuario;
        const nuevoUsuario = norm($('#edUsuario')?.value).toLowerCase().replace(/\s+/g, '');
        const nombre = norm($('#edNombre')?.value);
        const cedula = digitos($('#edCedula')?.value || '');
        const fecha = $('#edFecha')?.value || '';
        const rol = $('#edRol')?.value || u.rol;
        if (!/^[a-z0-9._-]{3,30}$/.test(nuevoUsuario)) return toast('Alias: 3 a 30 letras, números, punto, guion o _');
        if (cedula && cedula.length < 6) return toast('Escribe una cédula válida');
        const params = { accion: 'admin_editar', usuario: u.usuario, nombre, nuevoUsuario };
        if (cedula) params.cedula = cedula;
        if (fecha) params.fecha = fecha;
        if (!esPropia) params.rol = rol;
        const cambiaAliasPropio = esPropia && nuevoUsuario !== u.usuario;
        await adminEnviar(params, 'Cuenta actualizada.', (lista) => {
          const encontrada = lista.find((x) => x.usuario === nuevoUsuario);
          if (!encontrada) return 'No se actualizó la cuenta. Revisa el alias o los datos.';
          const rolEsperado = esPropia ? u.rol : rol;
          if (encontrada.rol !== rolEsperado) return 'El rol no se pudo cambiar: debe quedar al menos un administrador activo.';
          return '';
        });
        state.adminEdit = null;
        if (cambiaAliasPropio) {
          cerrarSesion('Alias actualizado. Entra de nuevo con tu nuevo usuario.');
          return;
        }
        render();
        break;
      }
      case 'admin-rol': {
        const usuario = b.dataset.usuario;
        const rol = b.dataset.rol === 'admin' ? 'admin' : 'user';
        if (!confirm(rol === 'admin'
          ? `¿Dar permisos de administrador a @${usuario}?`
          : `¿Quitar permisos de administrador a @${usuario}?`)) break;
        await adminEnviar({ accion: 'admin_rol', usuario, rol },
          rol === 'admin' ? 'Ahora es administrador.' : 'Ahora es usuario normal.',
          (lista) => {
            const u = lista.find((x) => x.usuario === usuario);
            if (!u) return 'No se pudo cambiar: esa cuenta ya no existe.';
            return u.rol === rol ? '' : 'No se pudo cambiar el rol: debe quedar al menos un administrador activo.';
          });
        break;
      }
      case 'admin-eliminar': {
        const usuario = b.dataset.usuario;
        if (!confirm(`¿Eliminar la cuenta @${usuario}? Su pestaña quedará oculta como respaldo, pero la cuenta dejará de existir.`)) break;
        await adminEnviar({ accion: 'admin_eliminar', usuario }, 'Usuario eliminado.',
          (lista) => lista.some((u) => u.usuario === usuario)
            ? 'No se eliminó la cuenta: puede que sea la tuya o el último administrador activo.' : '');
        if (state.adminEdit === usuario) state.adminEdit = null;
        render();
        break;
      }
      case 'admin-reset':
        if (!confirm('¿Restablecer la contraseña de ' + b.dataset.usuario + ' a su cédula?')) break;
        await adminEnviar({ accion: 'admin_reset', usuario: b.dataset.usuario },
          'Contraseña restablecida a la cédula.',
          (lista) => lista.some((u) => u.usuario === b.dataset.usuario)
            ? '' : 'No se pudo restablecer: esa cuenta ya no existe.');
        break;
      case 'admin-toggle': {
        const activar = b.dataset.activo !== '1';
        await adminEnviar({ accion: 'admin_estado', usuario: b.dataset.usuario,
          activo: activar ? '1' : '0' },
        activar ? 'Usuario activado.' : 'Usuario desactivado.',
        (lista) => {
          const u = lista.find((x) => x.usuario === b.dataset.usuario);
          if (!u) return 'No se pudo cambiar: esa cuenta ya no existe.';
          return !!u.activo === activar ? '' : 'No se pudo cambiar el estado de la cuenta.';
        });
        break;
      }
      case 'area': go('#/area/' + encodeURIComponent(b.dataset.id)); break;
      case 'equipo': state.seleccion = null; state.seleccionSerial = null;
        go('#/equipo/' + encodeURIComponent(b.dataset.serial)); break;
      case 'sel': {
        state.seleccion = b.dataset.estado;
        view.querySelectorAll('.estado-btn').forEach((x) => x.classList.toggle('sel', x === b));
        const extra = $('#camposExtra'); if (!extra) break;
        extra.classList.toggle('hidden', !['NOVEDAD', 'AUSENTE', 'ALTA'].includes(state.seleccion));
        const lbl = extra.querySelector('label.campo');
        if (lbl) lbl.textContent = state.seleccion === 'NOVEDAD' ? '¿Qué novedad? (obligatorio)' : 'Observaciones (opcional)';
        if (state.seleccion === 'NOVEDAD' && !$('#foto')) {
          const l = document.createElement('label'); l.className = 'campo'; l.htmlFor = 'foto'; l.textContent = 'Foto (opcional)';
          const inp = document.createElement('input'); inp.className = 'campo'; inp.type = 'file'; inp.id = 'foto'; inp.accept = 'image/*'; inp.capture = 'environment';
          const d = document.createElement('div'); d.id = 'fotoActual'; d.className = 'mt';
          extra.append(l, inp, d);
          fotoLeer(state.seleccionSerial || '').then((url) => { if (url && $('#fotoActual')) $('#fotoActual').innerHTML = `<img src="${url}" style="max-width:100%;border-radius:10px">`; });
        }
        if (state.seleccion === 'ALTA' && !$('#destinoArea')) {
          const l = document.createElement('label'); l.className = 'campo'; l.htmlFor = 'destinoArea'; l.textContent = 'Dependencia donde está ahora';
          const sel = document.createElement('select'); sel.className = 'campo'; sel.id = 'destinoArea';
          sel.innerHTML = areas().map((a) => `<option value="${esc(a.id)}" ${a.id === state.areaActual ? 'selected' : ''}>${esc(a.oficina || a.piso)} · ${esc(a.piso)} · ${esc(a.edificio)}</option>`).join('');
          extra.insertBefore(sel, extra.querySelector('label.campo'));
          extra.insertBefore(l, sel);
        }
        break;
      }
      case 'horas': {
        const inp = $('#horasTxt'); if (inp) inp.value = horasTexto(Number(b.dataset.valor));
        view.querySelectorAll('[data-act=horas]').forEach((x) => x.classList.toggle('primary', x === b));
        break;
      }
      case 'guardar': await guardar(b.dataset.serial, b.dataset.siguiente === '1'); break;
      case 'confirmar-alta': darDeAlta(b.dataset.serial); break;
      case 'buscar-manual': buscarSerial($('#serialManual')?.value); break;
      case 'cam-zoom': {
        const input = $('#camZoom'); if (!input) break;
        const dir = Number(b.dataset.dir || 0);
        const step = Number(input.step || 0.1);
        cambiarZoomCamara(Number(input.value) + dir * step * 5);
        break;
      }
      case 'cam-torch': alternarLinterna(); break;
      case 'foto-scan': {
        const inp = $('#fotoScanInput'); if (!inp) break;
        inp.value = '';
        if (b.dataset.source === 'gallery') inp.removeAttribute('capture');
        else inp.setAttribute('capture', 'environment');
        inp.click();
        break;
      }
      case 'subir': importar('xlsx'); break;
      case 'elegir-hoja': await usarHoja(b.dataset.nombre); break;
      case 'informe': await generarInforme(); break;
      case 'exportar': await exportar(); break;
      case 'sincronizar': await sincronizar(); break;
      case 'limpiar-cache': {
        try { const rs = await navigator.serviceWorker?.getRegistrations?.() || [];
          await Promise.all(rs.map((r) => r.unregister())); } catch (_) {}
        try { const ks = await caches.keys(); await Promise.all(ks.map((k) => caches.delete(k))); } catch (_) {}
        toast('Caché borrado. Reabriendo…');
        setTimeout(() => location.reload(), 800);
        break;
      }
      case 'etiquetas': go('#/etiquetas'); break;
      case 'generar-etiquetas': generarEtiquetas(); break;
      case 'guardar-config': {
        // La URL es global del teléfono: solo el admin puede cambiarla.
        const cfgUrlEl = $('#cfgUrl');
        let url = state.config.url;
        if (cfgUrlEl && state.sesion?.rol === 'admin') url = norm(cfgUrlEl.value) || URL_WEBAPP;
        state.config = Object.assign({}, state.config, {
          url,
          tecnico: $('#cfgTecnico')?.value ?? state.config.tecnico,
        });
        escribir(K.config, state.config); toast('Configuración guardada');
        await sincronizarAuto(); render(); break;
      }
      case 'borrar-progreso':
        if (confirm('¿Borrar todos los registros de esta jornada en el teléfono?')) {
          delete state.progress[state.jornadaId]; guardarProgreso(); toast('Registros borrados'); render();
        } break;
      case 'olvidar':
        if (confirm('¿Olvidar el cronograma cargado?')) {
          [K.data, K.jornada, K.archivo].forEach((k) => localStorage.removeItem(k));
          location.reload();
        } break;
      case 'alta-ed': {
        const ed = b.value; const sel = $('#altaArea');
        if (sel) sel.innerHTML = areas().filter((a) => a.edificio === ed)
          .map((a) => `<option value="${esc(a.id)}">${esc(a.oficina || a.piso)} · ${esc(a.piso)}</option>`).join('');
        break;
      }
    }
  });

  view.addEventListener('input', (e) => {
    if (e.target.id === 'serialEquipo') e.target.classList.toggle('vacio-ok', !norm(e.target.value));
    if (e.target.id === 'camZoom') cambiarZoomCamara(e.target.value);
    if (e.target.dataset.act === 'filtro-txt') {
      state.filtroTexto = e.target.value;
      clearTimeout(state.filtroTimer);
      state.filtroTimer = setTimeout(() => {
        const pos = e.target.selectionStart; render();
        const n = $('[data-act=filtro-txt]'); n?.focus(); n?.setSelectionRange(pos, pos);
      }, 350);
    }
  });
  view.addEventListener('change', (e) => {
    if (e.target.dataset.act === 'filtro-ed') { state.filtroEdificio = e.target.value; render(); }
    if (e.target.dataset.act === 'alta-ed') {
      // Al cambiar de edificio hay que refrescar las dependencias de ese edificio.
      const ed = e.target.value; const sel = $('#altaArea');
      if (sel) sel.innerHTML = areas().filter((a) => a.edificio === ed)
        .map((a) => `<option value="${esc(a.id)}">${esc(a.oficina || a.piso)} · ${esc(a.piso)}</option>`).join('');
    }
    if (e.target.id === 'fotoScanInput') {
      const f = e.target.files?.[0];
      if (f) escanearDesdeFoto(f);
      e.target.value = '';
    }
  });
  window.addEventListener('hashchange', render);
  window.addEventListener('online', () => sincronizarAuto());
  document.addEventListener('visibilitychange', () => { if (!document.hidden) sincronizarAuto(); });
  setInterval(() => { if (!document.hidden) sincronizarAuto(); }, 2 * 60 * 1000);

  // En la APK los archivos ya vienen dentro del paquete: el service worker
  // solo puede servir copias viejas desde la caché del WebView de Android.
  const esApk = () => !!window.APP_BUILD && window.APP_BUILD !== 'local';
  async function limpiarCacheApk() {
    if (!esApk()) return;
    try { const rs = await navigator.serviceWorker?.getRegistrations?.() || [];
      await Promise.all(rs.map((r) => r.unregister())); } catch (_) {}
    try { const ks = await caches.keys(); await Promise.all(ks.map((k) => caches.delete(k))); } catch (_) {}
  }

  (async () => {
    await limpiarCacheApk();
    await cargar(); render();
    // Si es un teléfono nuevo (o se limpiaron los datos) pero la cuenta ya
    // tiene su cronograma en la pestaña del Sheet, se recupera solo.
    if (state.sesion && tokenSesion() && !state.data) await restaurarDesdeSheet();
    detectarBiometria().then(() => { if (state.ruta === '#/login' || partes()[0] === 'cuenta') render(); }).catch(() => {});
    setTimeout(() => sincronizarAuto(), 1500); // sincroniza al abrir la APK
    if ('serviceWorker' in navigator && !esApk()) {
      window.addEventListener('load', () => navigator.serviceWorker.register('sw.js').catch(() => {}));
    }
  })();
})();
