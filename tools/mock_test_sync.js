/* Prueba local del backend multiusuario con un Google Sheets simulado.
 * No se sube a la APK. Cubre login, sesiones, creación de usuarios, escritura,
 * colores, altas, pull y aislamiento entre pestañas. */
(function () {
  const RESULT = { pasos: [], fallos: [], metrics: {} };
  function ok(nombre, cond, detalle) {
    RESULT.pasos.push({ nombre, ok: !!cond, detalle: detalle || '' });
    if (!cond) RESULT.fallos.push(nombre + (detalle ? ': ' + detalle : ''));
  }
  let setValueCount = 0, setValuesCalls = 0, getMergedCalls = 0, inserts = 0;

  /* SHA-256 síncrono: Apps Script lo usa dentro de login y sesiones. */
  function sha256hex(ascii) {
    function rr(v, a) { return (v >>> a) | (v << (32 - a)); }
    const maxWord = Math.pow(2, 32);
    let result = '', i, j, words = [];
    const asciiBitLength = ascii.length * 8;
    let hash = sha256hex.h = sha256hex.h || [];
    const k = sha256hex.k = sha256hex.k || [];
    let primeCounter = k.length;
    const isComposite = {};
    for (let candidate = 2; primeCounter < 64; candidate++) {
      if (!isComposite[candidate]) {
        for (i = 0; i < 313; i += candidate) isComposite[i] = candidate;
        hash[primeCounter] = (Math.pow(candidate, .5) * maxWord) | 0;
        k[primeCounter++] = (Math.pow(candidate, 1 / 3) * maxWord) | 0;
      }
    }
    ascii += '\x80';
    while (ascii.length % 64 - 56) ascii += '\x00';
    for (i = 0; i < ascii.length; i++) {
      j = ascii.charCodeAt(i);
      if (j >> 8) return '';
      words[i >> 2] |= j << ((3 - i) % 4) * 8;
    }
    words[words.length] = (asciiBitLength / maxWord) | 0;
    words[words.length] = asciiBitLength;
    for (j = 0; j < words.length;) {
      const w = words.slice(j, j += 16);
      const oldHash = hash;
      hash = hash.slice(0, 8);
      for (i = 0; i < 64; i++) {
        const w15 = w[i - 15], w2 = w[i - 2], a = hash[0], e = hash[4];
        const temp1 = hash[7]
          + (rr(e, 6) ^ rr(e, 11) ^ rr(e, 25))
          + ((e & hash[5]) ^ ((~e) & hash[6]))
          + k[i]
          + (w[i] = (i < 16) ? w[i] : (
            w[i - 16]
            + (rr(w15, 7) ^ rr(w15, 18) ^ (w15 >>> 3))
            + w[i - 7]
            + (rr(w2, 17) ^ rr(w2, 19) ^ (w2 >>> 10))
          ) | 0);
        const temp2 = (rr(a, 2) ^ rr(a, 13) ^ rr(a, 22))
          + ((a & hash[1]) ^ (a & hash[2]) ^ (hash[1] & hash[2]));
        hash = [(temp1 + temp2) | 0].concat(hash);
        hash[4] = (hash[4] + temp1) | 0;
      }
      for (i = 0; i < 8; i++) hash[i] = (hash[i] + oldHash[i]) | 0;
    }
    for (i = 0; i < 8; i++) {
      for (j = 3; j + 1; j--) {
        const b = (hash[i] >> (j * 8)) & 255;
        result += ((b < 16) ? '0' : '') + b.toString(16);
      }
    }
    return result;
  }

  /* ---- Google Sheets simulado ---- */
  let sheetSeq = 0;
  function Sheet(nombre, filas, merges) {
    this.nombre = nombre;
    this.id = ++sheetSeq;
    this.vals = (filas || []).map((r) => r.slice());
    this.bg = this.vals.map((r) => r.map(() => '#ffffff'));
    this.font = this.vals.map((r) => r.map(() => '#000000'));
    this.merges = (merges || []).map((m) => ({
      r0: m[0] - 1, c0: m[1] - 1, r1: m[2] - 1, c1: m[3] - 1,
      valor: (filas[m[0] - 1] || [])[m[1] - 1] || '',
    }));
    this.oculta = false;
  }
  Sheet.prototype.ensure = function (r, c) {
    while (this.vals.length <= r) { this.vals.push([]); this.bg.push([]); this.font.push([]); }
    const row = this.vals[r];
    while (row.length <= c) { row.push(''); this.bg[r].push('#ffffff'); this.font[r].push('#000000'); }
  };
  Sheet.prototype.getName = function () { return this.nombre; };
  Sheet.prototype.setName = function (n) { this.nombre = n; return this; };
  Sheet.prototype.getSheetId = function () { return this.id; };
  Sheet.prototype.hideSheet = function () { this.oculta = true; return this; };
  Sheet.prototype.getLastRow = function () { return this.vals.length; };
  Sheet.prototype.getLastColumn = function () { return Math.max(1, ...this.vals.map((r) => r.length)); };
  Sheet.prototype.appendRow = function (fila) {
    const i = this.vals.length;
    this.vals.push(fila.slice());
    this.bg.push(fila.map(() => '#ffffff'));
    this.font.push(fila.map(() => '#000000'));
    return this;
  };
  Sheet.prototype.getValues = function (r, c, nr, nc) {
    const out = [];
    for (let i = 0; i < nr; i++) {
      const fila = [];
      for (let j = 0; j < nc; j++) fila.push((this.vals[r - 1 + i] || [])[c - 1 + j] ?? '');
      out.push(fila);
    }
    return out;
  };
  Sheet.prototype.setValues = function (r, c, vals) {
    vals.forEach((fila, i) => fila.forEach((v, j) => { this.ensure(r - 1 + i, c - 1 + j); this.vals[r - 1 + i][c - 1 + j] = v; }));
  };
  Sheet.prototype.getRange = function (r, c, nr, nc) {
    const self = this;
    nr = nr || 1; nc = nc || 1;
    const api = {
      getValues: () => self.getValues(r, c, nr, nc),
      getValue: () => self.getValues(r, c, 1, 1)[0][0],
      setValues: (vals) => { setValuesCalls++; self.setValues(r, c, vals); return api; },
      setValue: (v) => { setValueCount++; self.setValues(r, c, [[v]]); return api; },
      getBackground: () => (self.bg[r - 1] || [])[c - 1] || '#ffffff',
      getBackgrounds: () => {
        const out = [];
        for (let i = 0; i < nr; i++) { const f = []; for (let j = 0; j < nc; j++) f.push((self.bg[r - 1 + i] || [])[c - 1 + j] || '#ffffff'); out.push(f); }
        return out;
      },
      setBackground: (v) => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) { self.ensure(r - 1 + i, c - 1 + j); self.bg[r - 1 + i][c - 1 + j] = v; } return api; },
      setBackgrounds: (vals) => { vals.forEach((fila, i) => fila.forEach((v, j) => { self.ensure(r - 1 + i, c - 1 + j); self.bg[r - 1 + i][c - 1 + j] = v; })); return api; },
      setFontColor: (v) => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) { self.ensure(r - 1 + i, c - 1 + j); self.font[r - 1 + i][c - 1 + j] = v; } return api; },
      setFontColors: (vals) => { vals.forEach((fila, i) => fila.forEach((v, j) => { self.ensure(r - 1 + i, c - 1 + j); self.font[r - 1 + i][c - 1 + j] = v; })); return api; },
      setFontWeight: () => api, setFontWeights: () => api,
      setFontSize: () => api, setFontSizes: () => api,
      setHorizontalAlignment: () => api, setHorizontalAlignments: () => api,
      setNumberFormat: () => api, setWrap: () => api,
      getMergedRanges: () => {
        getMergedCalls++;
        return self.merges.filter((m) => m.r0 <= r + nr - 2 && m.r1 >= r - 1 && m.c0 <= c + nc - 2 && m.c1 >= c - 1).map((m) => ({
          getRow: () => m.r0 + 1, getNumRows: () => m.r1 - m.r0 + 1,
          getColumn: () => m.c0 + 1, getNumColumns: () => m.c1 - m.c0 + 1,
          getValue: () => m.valor,
          breakApart: () => { self.merges = self.merges.filter((x) => x !== m); },
        }));
      },
      breakApart: () => { self.merges = self.merges.filter((m) => !(m.r0 <= r + nr - 2 && m.r1 >= r - 1 && m.c0 <= c + nc - 2 && m.c1 >= c - 1)); return api; },
      merge: () => { self.merges.push({ r0: r - 1, c0: c - 1, r1: r + nr - 2, c1: c + nc - 2, valor: (self.vals[r - 1] || [])[c - 1] || '' }); return api; },
    };
    return api;
  };
  Sheet.prototype.insertRowsAfter = function (fila, n) {
    inserts++;
    for (let i = 0; i < n; i++) {
      this.vals.splice(fila, 0, new Array(this.getLastColumn()).fill(''));
      this.bg.splice(fila, 0, new Array(this.getLastColumn()).fill('#ffffff'));
      this.font.splice(fila, 0, new Array(this.getLastColumn()).fill('#000000'));
    }
    this.merges.forEach((m) => { if (m.r0 >= fila) { m.r0 += n; m.r1 += n; } });
  };
  Sheet.prototype.setFrozenRows = function () { return this; };
  Sheet.prototype.setColumnWidth = function () { return this; };
  Sheet.prototype.setRowHeight = function () { return this; };
  Sheet.prototype.deleteRow = function (fila) {
    this.vals.splice(fila - 1, 1);
    this.bg.splice(fila - 1, 1);
    this.font.splice(fila - 1, 1);
    this.merges.forEach((m) => {
      if (m.r0 >= fila) { m.r0--; m.r1--; }
      else if (m.r1 >= fila) m.r1--;
    });
    return this;
  };

  function SS(id) { this.id = id; this.sheets = []; }
  SS.prototype.getId = function () { return this.id; };
  SS.prototype.getUrl = function () { return 'https://fake.sheet/' + this.id; };
  SS.prototype.getSheets = function () { return this.sheets.slice(); };
  SS.prototype.getSheetByName = function (n) { return this.sheets.find((s) => s.nombre === n) || null; };
  SS.prototype.insertSheet = function (n) {
    if (this.getSheetByName(n)) throw new Error('Ya existe la hoja ' + n);
    const s = new Sheet(n, []);
    this.sheets.push(s);
    return s;
  };
  SS.prototype.deleteSheet = function (s) { this.sheets = this.sheets.filter((x) => x !== s); };

  const cab = ['EDIFICIO', 'PISO', 'OFICINA', 'SERIAL UDES', 'TIPO EQUIPO', 'FECHA PROGRAMADA', 'FECHA EJECUTADA', 'TÉCNICO', 'SEMESTRE', 'TIEMPO EJECUCIÓN', 'FECHA SEGUIMIENTO', 'OBSERVACIONES', 'SERIAL EQUIPO'];
  const filaZona = (ed, pi, of, serial) => [ed, pi, of, serial, 'PC', '2026-09-15', '', '', 'B', '', '', '', ''];
  const filasBase = [
    cab,
    filaZona('A1', '', 'Of1', '11111111'),
    filaZona('A1', '', 'Of1', '22222222'),
    // Nombre con espacios dobles, como dos áreas reales del cronograma.
    filaZona('A2', '', 'Of  2', '33333333'),
    filaZona('A2', '', 'Of  2', '44444444'),
    filaZona('B1', '', 'Of3', '55555555'),
  ];
  const mergesBase = [[2, 1, 3, 1], [4, 1, 5, 1], [2, 2, 3, 2], [4, 2, 5, 2], [2, 3, 3, 3], [4, 3, 5, 3]];
  // La app envía las combinaciones en índice 0; el Sheet simulado viejo usa 1.
  const mergesCarga = mergesBase.map((m) => [m[0] - 1, m[1] - 1, m[2] - 1, m[3] - 1]);
  const COL = { edificio: 0, piso: 1, oficina: 2, serial: 3, tipo: 4, programada: 5,
    ejecutada: 6, tecnico: 7, semestre: 8, duracion: 9, seguimiento: 10,
    observaciones: 11, serialEquipo: 12, headerRow: 0 };

  const ss = new SS('IDDEPRUEBA1234');
  // Datos que ya existían antes de setup(): no deben borrarse.
  ss.sheets.push(new Sheet('2026-B', filasBase, mergesBase));
  ss.sheets.push(new Sheet('otro', [['SENTINEL-OTRO']]));

  const props = { SHEET_ID: ss.id };
  let uuidSeq = 0;
  window.SpreadsheetApp = {
    getActiveSpreadsheet: () => ss,
    openById: () => ss,
    create: () => ss,
  };
  window.PropertiesService = { getScriptProperties: () => ({
    getProperty: (k) => (k in props ? props[k] : null),
    setProperty: (k, v) => { props[k] = String(v); },
  }) };
  window.Utilities = {
    DigestAlgorithm: { SHA_256: 'SHA_256' },
    Charset: { UTF_8: 'UTF_8' },
    computeDigest: (alg, texto) => {
      const hex = sha256hex(String(texto));
      const out = [];
      for (let i = 0; i < hex.length; i += 2) {
        const b = parseInt(hex.slice(i, i + 2), 16);
        out.push(b > 127 ? b - 256 : b);
      }
      return out;
    },
    getUuid: () => {
      uuidSeq++;
      let s = '';
      for (let i = 0; i < 4; i++) s += ((uuidSeq * 2654435761 + i * 97) >>> 0).toString(16).padStart(8, '0');
      return s.slice(0, 8) + '-' + s.slice(8, 12) + '-4' + s.slice(13, 16) + '-a'
        + s.slice(17, 20) + '-' + s.slice(20, 32);
    },
    formatDate: (d, tz, fmt) => {
      const p = (n) => String(n).padStart(2, '0');
      return String(fmt).replace('yyyy', d.getFullYear())
        .replace('MM', p(d.getMonth() + 1)).replace('dd', p(d.getDate()))
        .replace('HH', p(d.getHours())).replace('mm', p(d.getMinutes()));
    },
  };
  window.LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
  window.ContentService = { MimeType: { JSON: 'json', JAVASCRIPT: 'js' }, createTextOutput: (s) => ({ setMimeType() { return this; }, toString() { return s; } }) };
  window.Logger = { log: function () {} };

  fetch('apps-script/Code.gs?cb=' + Date.now()).then((r) => r.text()).then((code) => {
    new Function(code + ';window.__api={doGet,doPost,setup,restablecerAdmin,escribirEstados,cargarCronograma};')();
    const api = window.__api;
    const jsonp = (res) => JSON.parse(res.toString().replace(/^[^(]*\(|\);?$/g, ''));
    const get = (p) => jsonp(api.doGet({ parameter: Object.assign({ callback: '__cb' }, p) }));
    const post = (obj) => JSON.parse(api.doPost({ postData: { contents: JSON.stringify(obj) } }).toString());
    const sha = (s) => sha256hex(String(s));

    /* 1. setup crea admin y _USUARIOS sin tocar las hojas existentes. */
    const setupTxt = api.setup();
    const claveAdmin = (setupTxt.match(/CLAVE TEMPORAL:\s*(\S+)/) || [])[1];
    ok('setup crea admin y clave temporal', /USUARIO: admin/.test(setupTxt) && !!claveAdmin, setupTxt.slice(0, 120));
    ok('setup no borra hojas existentes', !!ss.getSheetByName('2026-B') && !!ss.getSheetByName('otro') && !!ss.getSheetByName('_USUARIOS'),
      ss.sheets.map((s) => s.nombre).join(','));
    ok('_USUARIOS queda oculta', ss.getSheetByName('_USUARIOS').oculta === true);

    let r = get({ accion: 'login', usuario: 'admin', pass: sha(claveAdmin) });
    ok('login admin', r.ok && r.token && r.rol === 'admin' && r.usuario === 'admin', JSON.stringify(r));
    let adminToken = r.token;
    r = get({ accion: 'login', usuario: 'admin', pass: sha('clave-mala') });
    ok('login con clave mala falla', !r.ok && /incorrectos/i.test(r.error || ''), JSON.stringify(r));

    /* 2. El admin crea dos usuarios, cada uno con su pestaña vacía. */
    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'daniel', nombre: 'Daniel Vélez',
      cedula: '12345678', fecha: '2020-05-01', rol: 'user' });
    ok('admin crea usuario y pestaña', r.ok && r.usuario === 'daniel' && r.hoja === 'daniel'
      && !!ss.getSheetByName('daniel') && ss.getSheetByName('daniel').getLastRow() === 0, JSON.stringify(r));
    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'pedro', nombre: 'Pedro',
      cedula: '87654321', fecha: '2019-08-20', rol: 'user' });
    ok('segundo usuario creado', r.ok && !!ss.getSheetByName('pedro'), JSON.stringify(r));
    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'daniel', nombre: 'Repetido',
      cedula: '1', fecha: '2020-01-01', rol: 'user' });
    ok('no permite usuario repetido', !r.ok && /ya existe/i.test(r.error || ''), JSON.stringify(r));
    r = get({ accion: 'admin_usuarios', token: adminToken });
    ok('admin lista las cuentas', r.ok && r.usuarios.length === 3
      && r.usuarios.some((u) => u.usuario === 'daniel' && u.hoja === 'daniel'), JSON.stringify(r.usuarios));

    /* 3. Login de cada usuario con su cédula como clave inicial. */
    r = get({ accion: 'login', usuario: 'daniel', pass: sha('12345678') });
    ok('login usuario con cédula', r.ok && r.token && r.rol === 'user' && r.hoja === 'daniel', JSON.stringify(r));
    let danielToken = r.token;
    r = get({ accion: 'login', usuario: 'pedro', pass: sha('87654321') });
    ok('login segundo usuario', r.ok && r.token, JSON.stringify(r));
    const pedroToken = r.token;

    /* 4. Daniel sube SU cronograma: solo se reemplaza su pestaña. */
    const antesVieja = JSON.stringify(ss.getSheetByName('2026-B').vals);
    const antesOtro = JSON.stringify(ss.getSheetByName('otro').vals);
    r = post({ token: danielToken, modo: 'cargar', hoja: '2026-B',
      columnas: COL, valores: filasBase, tipos: filasBase.map((f) => f.map(() => '')),
      estilos: filasBase.map((f) => f.map(() => ({}))), merges: mergesCarga,
      cols: [], rows: [], congelar: 1, filas: [] });
    const danielHoja = ss.getSheetByName('daniel');
    ok('cargar reemplaza solo la pestaña del usuario', r.ok && r.hoja === 'daniel'
      && danielHoja.getLastRow() === 6 && danielHoja.vals[1][3] === '11111111', JSON.stringify(r));
    ok('cargar no toca las otras pestañas', JSON.stringify(ss.getSheetByName('2026-B').vals) === antesVieja
      && JSON.stringify(ss.getSheetByName('otro').vals) === antesOtro
      && !!ss.getSheetByName('_USUARIOS'));

    /* 5. Escritura normal, colores, fechas y altas en la hoja de Daniel. */
    const base = { token: danielToken, modo: 'total', total: 5, fecha: '2026-11-20 10:00' };

    setValueCount = 0; setValuesCalls = 0; getMergedCalls = 0; inserts = 0;
    r = post(Object.assign({}, base, { filas: [] }));
    ok('sync vacío no escribe', r.ok && r.escritas === 0 && setValueCount === 0 && setValuesCalls === 0 && getMergedCalls === 0,
      JSON.stringify({ setValueCount, setValuesCalls, getMergedCalls }));

    r = post(Object.assign({}, base, { filas: [{ serial: '11111111', serialEquipo: 'SN-A1', estado: 'OK', edificio: 'A1', piso: '', oficina: 'Of1', tipo: 'PC', fecha: '2026-11-20 10:00', tecnico: 'DANIEL', semestre: 'B', horasTexto: 'una hora', observaciones: 'sin novedades', seguimiento: '' }] }));
    ok('existente escrito', r.ok && r.escritas === 1, JSON.stringify(r));
    ok('serial con color correcto', danielHoja.bg[1][3].toLowerCase() === '#92d050', danielHoja.bg[1][3]);
    ok('serial en negro', danielHoja.font[1][3].toLowerCase() === '#000000', danielHoja.font[1][3]);
    ok('serial equipo guardado', danielHoja.vals[1][12] === 'SN-A1', String(danielHoja.vals[1][12]));
    ok('FECHA PROGRAMADA intacta', danielHoja.vals[1][5] === '2026-09-15', String(danielHoja.vals[1][5]));
    ok('FECHA SEGUIMIENTO vacía', danielHoja.vals[1][10] === '', String(danielHoja.vals[1][10]));
    ok('combinaciones separadas solo en la fila escrita',
      danielHoja.vals[1][0] === 'A1' && danielHoja.vals[2][0] === 'A1' &&
      danielHoja.merges.some((m) => m.r0 === 2 && m.r1 === 2 && m.c0 === 0),
      JSON.stringify({ fila2: danielHoja.vals[1][0], fila3: danielHoja.vals[2][0], merges: danielHoja.merges }));
    ok('pocas llamadas de escritura', setValuesCalls <= 2 && setValueCount <= 4,
      JSON.stringify({ setValuesCalls, setValueCount, getMergedCalls }));

    setValueCount = 0; setValuesCalls = 0; getMergedCalls = 0;
    const alta = { serial: '99999999', serialEquipo: 'SN-NUEVO', estado: 'ALTA', edificio: 'A1', piso: '', oficina: 'Of1', tipo: 'PC', fecha: '2026-11-20 11:00', tecnico: 'DANIEL', semestre: 'B', horasTexto: 'una hora', observaciones: 'nuevo', seguimiento: '' };
    r = post(Object.assign({}, base, { filas: [alta] }));
    ok('alta insertada', r.ok && inserts === 1 && danielHoja.vals[3][3] === '99999999', JSON.stringify({ r, inserts, row4: danielHoja.vals[3] }));
    ok('alta en su área (no al final)', danielHoja.vals[4][3] === '33333333', String(danielHoja.vals[4][3]));
    const antesAlta = danielHoja.getLastRow();
    r = post(Object.assign({}, base, { filas: [alta] }));
    ok('alta repetida no duplica', danielHoja.getLastRow() === antesAlta && inserts === 1, JSON.stringify({ filas: danielHoja.getLastRow(), inserts }));

    // Un matiz de azul sin fecha/observaciones también debe llegar a la app.
    danielHoja.bg[2][3] = '#0070c0';
    const pull = get({ accion: 'pull', token: danielToken });
    const soloColor = pull.filas.find((f) => f.serial === '22222222');
    ok('pull trae registrados y cambios de solo color',
      pull.ok && pull.filas.length === 3 && soloColor && soloColor.estado === 'ALTA' &&
      !soloColor.fecha && !soloColor.horasTexto && !soloColor.observaciones &&
      soloColor.edificio === 'A1' && soloColor.oficina === 'Of1' && soloColor.fila === 3,
      JSON.stringify(pull.filas.map((f) => [f.serial, f.estado, f.edificio, f.oficina, f.fila])));

    danielHoja.bg[1][3] = '#ffffff';
    const pull2 = get({ accion: 'pull', token: danielToken });
    const sinColor = pull2.filas.find((f) => f.serial === '11111111');
    ok('color quitado llega como pendiente', pull2.ok && sinColor && sinColor.estado === 'PENDIENTE', JSON.stringify(sinColor));

    // El nombre del área desde la app trae un espacio, en el Sheet hay dos.
    const altaEspacios = { serial: '88888888', serialEquipo: 'SN-ESP', estado: 'ALTA',
      edificio: 'A2', piso: '', oficina: 'Of 2', tipo: 'PC', fecha: '2026-11-20 12:00',
      tecnico: 'DANIEL', semestre: 'B', horasTexto: 'una hora', observaciones: 'nuevo', seguimiento: '' };
    r = post(Object.assign({}, base, { filas: [altaEspacios] }));
    ok('alta en área con espacios dobles no se va al final',
      r.ok && inserts === 2 && danielHoja.vals[6][3] === '88888888' && danielHoja.vals[7][3] === '55555555',
      JSON.stringify({ r, inserts, filas: danielHoja.vals.map((f) => f[3]) }));

    /* 5b. Alta azul de un equipo que ya existía en otra dependencia: se inserta
     * una fila nueva con clave propia y la fila original queda intacta. */
    const filaOriginal = danielHoja.vals.findIndex((f) => String(f[3]) === '11111111');
    const valsOriginal = JSON.stringify(danielHoja.vals[filaOriginal]);
    const fondoOriginal = JSON.stringify(danielHoja.bg[filaOriginal]);
    const insertsAntesReubicar = inserts;
    const reubicada = { serial: '11111111', clave: '11111111#NUEVA', nuevaUbicacion: true,
      estado: 'ALTA', edificio: 'B1', piso: '', oficina: 'Of3', tipo: 'PC',
      fecha: '2026-11-20 12:30', tecnico: 'DANIEL', semestre: 'B',
      horasTexto: 'una hora', observaciones: 'Reasignado desde A1 · Of1', seguimiento: '' };
    r = post(Object.assign({}, base, { filas: [reubicada] }));
    const filaNueva = danielHoja.vals.findIndex((f, i) => i !== filaOriginal
      && String(f[3]) === '11111111' && String(f[13]) === '11111111#NUEVA');
    ok('alta reubicada inserta fila nueva sin mover la original',
      r.ok && inserts === insertsAntesReubicar + 1 && filaNueva > 0
      && JSON.stringify(danielHoja.vals[filaOriginal]) === valsOriginal
      && JSON.stringify(danielHoja.bg[filaOriginal]) === fondoOriginal,
      JSON.stringify({ r, filaOriginal, filaNueva, inserts,
        original: danielHoja.vals[filaOriginal], nueva: danielHoja.vals[filaNueva] }));
    ok('la fila original conserva su color y la nueva queda azul',
      danielHoja.bg[filaOriginal][3].toLowerCase() === JSON.parse(fondoOriginal)[3].toLowerCase()
      && danielHoja.bg[filaNueva][3].toLowerCase() === '#00b0f0',
      JSON.stringify({ original: danielHoja.bg[filaOriginal][3], nueva: danielHoja.bg[filaNueva][3] }));
    const antesRepetir = danielHoja.getLastRow();
    r = post(Object.assign({}, base, { filas: [Object.assign({}, reubicada, { observaciones: 'Actualizado' })] }));
    ok('reenviar la fila reubicada la actualiza sin duplicar',
      r.ok && danielHoja.getLastRow() === antesRepetir && inserts === insertsAntesReubicar + 1
      && JSON.stringify(danielHoja.vals[filaOriginal]) === valsOriginal,
      JSON.stringify({ filas: danielHoja.getLastRow(), inserts,
        original: danielHoja.vals[filaOriginal] }));

    /* 5c. La pestaña completa se puede recuperar al instalar en un teléfono nuevo. */
    r = get({ accion: 'datos', token: danielToken });
    const filaDatos = (r.valores || []).find((f) => String(f[3]) === '11111111');
    ok('accion=datos devuelve valores completos y columnas de la app',
      r.ok && Array.isArray(r.valores) && r.valores.length >= 6 && r.columnas
      && r.columnas.serial === 3 && r.columnas.headerRow === 0 && !!filaDatos,
      JSON.stringify({ ok: r.ok, filas: (r.valores || []).length, columnas: r.columnas }));
    ok('accion=datos incluye la clave de la fila nueva',
      (r.valores || []).some((f) => String(f[13]) === '11111111#NUEVA'),
      JSON.stringify((r.valores || []).map((f) => f[13])));

    /* 6. Aislamiento: el token manda, no la hoja que pida la app. */
    const antesOtra = JSON.stringify(ss.getSheetByName('otro').vals);
    r = post(Object.assign({}, base, { hoja: 'otro', filas: [{ serial: '77777777', estado: 'OK',
      edificio: 'A1', piso: '', oficina: 'Of1', tipo: 'PC', fecha: '2026-11-20 13:00',
      tecnico: 'DANIEL', semestre: 'B', horasTexto: 'una hora', observaciones: '', seguimiento: '' }] }));
    ok('la app no puede escribir en la pestaña de otro',
      r.ok && r.hoja === 'daniel' && JSON.stringify(ss.getSheetByName('otro').vals) === antesOtra
      && danielHoja.vals.some((f) => f[3] === '77777777'), JSON.stringify({ r, hoja: r.hoja }));

    const pullAdmin = get({ accion: 'pull', token: adminToken });
    ok('el admin no ve los datos de Daniel', pullAdmin.ok && (pullAdmin.vacia || !(pullAdmin.filas || []).some((f) => f.serial === '11111111')),
      JSON.stringify({ hoja: pullAdmin.hoja, filas: (pullAdmin.filas || []).length, vacia: pullAdmin.vacia }));
    const pullPedro = get({ accion: 'pull', token: pedroToken });
    ok('Pedro no ve la pestaña de Daniel', pullPedro.ok && (pullPedro.vacia || !(pullPedro.filas || []).length)
      && pullPedro.hoja === 'pedro', JSON.stringify({ hoja: pullPedro.hoja, filas: (pullPedro.filas || []).length }));
    r = post(Object.assign({}, base, { token: 'token-inventado', filas: [] }));
    ok('token inválido no lee ni escribe', r.ok === false && r.caducada === true, JSON.stringify(r));

    /* 7. Recuperación, reset del admin y desactivación. */
    r = get({ accion: 'recuperar', usuario: 'daniel', cedula: '12345678', fecha: '2020-05-01', pass: sha('nueva-123') });
    ok('recuperar con cédula y fecha', r.ok, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'daniel', pass: sha('12345678') });
    ok('la clave vieja deja de servir', !r.ok, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'daniel', pass: sha('nueva-123') });
    ok('entra con la clave recuperada', r.ok && !!r.token, JSON.stringify(r));
    danielToken = r.token;

    r = post({ accion: 'admin_reset', token: adminToken, usuario: 'daniel' });
    ok('reset del admin vuelve a la cédula', r.ok && r.claveInicial === '12345678', JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'daniel', pass: sha('12345678') });
    ok('entra después del reset', r.ok && !!r.token, JSON.stringify(r));
    danielToken = r.token;

    r = post({ accion: 'admin_estado', token: adminToken, usuario: 'daniel', activo: '0' });
    ok('admin desactiva la cuenta', r.ok && r.activo === false, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'daniel', pass: sha('12345678') });
    ok('cuenta desactivada no entra', !r.ok && /desactivada/i.test(r.error || ''), JSON.stringify(r));
    r = get({ accion: 'pull', token: danielToken });
    ok('token de cuenta desactivada queda inválido', r.caducada === true, JSON.stringify(r));
    r = post({ accion: 'admin_estado', token: adminToken, usuario: 'daniel', activo: '1' });
    ok('admin reactiva la cuenta', r.ok && r.activo === true, JSON.stringify(r));
    r = post({ accion: 'admin_estado', token: adminToken, usuario: 'admin', activo: '0' });
    ok('el admin no puede desactivarse a sí mismo', !r.ok && /propia cuenta/i.test(r.error || ''), JSON.stringify(r));

    /* 8. Casos límite de cuentas, sesiones y pestañas. */
    const setupOtraVez = api.setup();
    ok('setup es idempotente y no cambia la clave', /Ya existe la cuenta admin/i.test(setupOtraVez),
      setupOtraVez.slice(0, 100));
    r = get({ accion: 'login', usuario: 'admin', pass: sha(claveAdmin) });
    ok('la clave del admin sigue sirviendo tras segundo setup', r.ok && !!r.token, JSON.stringify(r));
    adminToken = r.token;

    const hU = ss.getSheetByName('_USUARIOS');
    const filaUsuario = (alias) => {
      const vals = hU.getValues(1, 1, hU.getLastRow(), 15);
      for (let i = 0; i < vals.length; i++) {
        if (String(vals[i][0]).toLowerCase() === alias) return i + 1;
      }
      return 0;
    };
    const celdaUsuario = (alias, col) => hU.getValues(filaUsuario(alias), col, 1, 1)[0][0];

    // Bloqueo por 5 intentos y desbloqueo manual.
    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'bruno', nombre: 'Bruno',
      cedula: '11112222', fecha: '2021-03-04', rol: 'user' });
    ok('usuario para probar bloqueo', r.ok && !!ss.getSheetByName('bruno'), JSON.stringify(r));
    let ultimoFallo = null;
    for (let i = 1; i <= 5; i++) {
      r = get({ accion: 'login', usuario: 'bruno', pass: sha('mala-' + i) });
      ultimoFallo = r;
      ok('intento fallido ' + i + ' no entra', !r.ok, JSON.stringify(r));
    }
    ok('el quinto intento bloquea la cuenta', /Demasiados intentos/i.test(ultimoFallo.error || ''),
      JSON.stringify(ultimoFallo));
    r = get({ accion: 'login', usuario: 'bruno', pass: sha('11112222') });
    ok('bloqueada no entra ni con la clave correcta', !r.ok && /bloqueada/i.test(r.error || ''), JSON.stringify(r));
    hU.getRange(filaUsuario('bruno'), 13).setValue(0);
    r = get({ accion: 'login', usuario: 'bruno', pass: sha('11112222') });
    ok('tras desbloquear entra y reinicia intentos', r.ok && Number(celdaUsuario('bruno', 12)) === 0,
      JSON.stringify({ r, intentos: celdaUsuario('bruno', 12) }));
    const brunoToken = r.token;

    // Recuperación: datos incorrectos, formatos alternativos y token anulado.
    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'carla', nombre: 'Carla',
      cedula: '22223333', fecha: '2022-06-07', rol: 'user' });
    ok('usuario para probar recuperación', r.ok && !!ss.getSheetByName('carla'), JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'carla', pass: sha('22223333') });
    const carlaTokenViejo = r.token;
    r = get({ accion: 'recuperar', usuario: 'carla', cedula: '99999999', fecha: '2022-06-07', pass: sha('carla-1') });
    ok('recuperar con cédula equivocada falla', !r.ok && /no coinciden/i.test(r.error || ''), JSON.stringify(r));
    r = get({ accion: 'recuperar', usuario: 'carla', cedula: '22223333', fecha: '2022-06-08', pass: sha('carla-1') });
    ok('recuperar con fecha equivocada falla', !r.ok && /no coinciden/i.test(r.error || ''), JSON.stringify(r));
    r = get({ accion: 'recuperar', usuario: 'carla', cedula: '22.223.333', fecha: '07/06/2022', pass: sha('carla-1') });
    ok('recuperar acepta cédula con puntos y fecha dd/MM/yyyy', r.ok, JSON.stringify(r));
    r = get({ accion: 'pull', token: carlaTokenViejo });
    ok('recuperar cierra la sesión anterior', r.caducada === true, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'carla', pass: sha('22223333') });
    ok('la cédula deja de servir tras recuperar', !r.ok, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'carla', pass: sha('carla-1') });
    ok('entra con la clave recuperada de Carla', r.ok && !!r.token, JSON.stringify(r));
    let carlaToken = r.token;

    r = get({ accion: 'recuperar', usuario: 'admin', cedula: '1', fecha: '2020-01-01', pass: sha('x-1234') });
    ok('el admin no se recupera desde el login', !r.ok && /restablece/i.test(r.error || ''), JSON.stringify(r));

    // Cambio de contraseña desde la sesión.
    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'elena', nombre: 'Elena',
      cedula: '33334444', fecha: '2023-09-10', rol: 'user' });
    ok('usuario para probar cambio de clave', r.ok && !!ss.getSheetByName('elena'), JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'elena', pass: sha('33334444') });
    let elenaToken = r.token;
    r = get({ accion: 'cambiar', token: elenaToken, actual: sha('incorrecta'), pass: sha('elena-1') });
    ok('cambiar clave exige la actual correcta', !r.ok && /actual no es correcta/i.test(r.error || ''), JSON.stringify(r));
    r = get({ accion: 'cambiar', token: elenaToken, actual: sha('33334444'), pass: sha('elena-1') });
    ok('cambiar clave correctamente', r.ok && r.relogin === true, JSON.stringify(r));
    r = get({ accion: 'pull', token: elenaToken });
    ok('cambiar clave invalida el token usado', r.caducada === true, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'elena', pass: sha('33334444') });
    ok('la clave vieja de Elena ya no sirve', !r.ok, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'elena', pass: sha('elena-1') });
    ok('Elena entra con su clave nueva', r.ok && !!r.token, JSON.stringify(r));
    elenaToken = r.token;
    r = get({ accion: 'login', usuario: 'elena', pass: sha('elena-1') });
    const elenaToken2 = r.token;
    r = get({ accion: 'pull', token: elenaToken });
    ok('un nuevo login invalida el token anterior', r.caducada === true, JSON.stringify(r));
    r = get({ accion: 'pull', token: elenaToken2 });
    ok('el token más reciente sí funciona', r.ok === true, JSON.stringify(r));

    // Permisos del panel admin.
    r = post({ accion: 'admin_reset', token: elenaToken2, usuario: 'carla' });
    ok('un usuario no puede resetear a otro', !r.ok && /Solo el administrador/i.test(r.error || ''), JSON.stringify(r));
    r = get({ accion: 'admin_usuarios', token: elenaToken2 });
    ok('un usuario no puede listar las cuentas', !r.ok && /Solo el administrador/i.test(r.error || ''), JSON.stringify(r));
    r = get({ accion: 'admin_usuarios', token: adminToken });
    const textoLista = JSON.stringify(r.usuarios || []);
    ok('la lista no expone hash ni salt', !/"(pass|salt)"/.test(textoLista), textoLista.slice(0, 160));
    ok('la cédula se muestra enmascarada', (r.usuarios || []).some((u) => u.usuario === 'carla' && /^••••3333$/.test(u.cedula || '')),
      JSON.stringify((r.usuarios || []).find((u) => u.usuario === 'carla')));

    // Alias con mayúsculas/espacios, fecha dd/MM/yyyy y colisión de pestaña.
    r = post({ accion: 'admin_crear', token: adminToken, usuario: '  MARIA2 ', nombre: 'María Dos',
      cedula: '12.345.678', fecha: '01/05/2020', rol: 'user' });
    ok('el alias se normaliza a minúsculas y sin espacios', r.ok && r.usuario === 'maria2' && r.hoja === 'maria2',
      JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'Maria2', pass: sha('12345678') });
    ok('el login también normaliza mayúsculas', r.ok && r.usuario === 'maria2' && r.hoja === 'maria2', JSON.stringify(r));
    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'DANIEL', nombre: 'Repetido',
      cedula: '55556666', fecha: '2020-01-01', rol: 'user' });
    ok('el alias repetido se detecta sin importar mayúsculas', !r.ok && /ya existe/i.test(r.error || ''), JSON.stringify(r));
    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'otro', nombre: 'Otro',
      cedula: '44445555', fecha: '2020-01-01', rol: 'user' });
    ok('si la pestaña existe, crea otra con sufijo', r.ok && r.hoja === 'otro-2'
      && ss.getSheetByName('otro').vals[0][0] === 'SENTINEL-OTRO', JSON.stringify({ r, otra: ss.getSheetByName('otro')?.vals }));
    r = get({ accion: 'login', usuario: 'otro', pass: sha('44445555') });
    ok('el usuario entra a su pestaña con sufijo', r.ok && r.hoja === 'otro-2', JSON.stringify(r));

    /* 9. Panel admin completo: editar datos, cambiar rol y eliminar. */
    r = post({ accion: 'admin_editar', token: adminToken, usuario: 'carla', nuevoUsuario: 'carla2',
      nombre: 'Carla Editada', cedula: '99998888', fecha: '2024-02-03' });
    ok('admin edita nombre, cédula, fecha y alias', r.ok && r.usuario === 'carla2'
      && r.nombre === 'Carla Editada', JSON.stringify(r));
    ok('la pestaña del usuario editado no se pierde', !!ss.getSheetByName('carla'),
      JSON.stringify(ss.sheets.map((s) => s.nombre)));
    r = get({ accion: 'login', usuario: 'carla2', pass: sha('carla-1') });
    ok('el nuevo alias entra con la misma contraseña', r.ok && r.usuario === 'carla2', JSON.stringify(r));
    r = post({ accion: 'admin_reset', token: adminToken, usuario: 'carla2' });
    ok('reset usa la cédula nueva', r.ok && r.claveInicial === '99998888', JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'carla2', pass: sha('99998888') });
    ok('entra con la cédula nueva después del reset', r.ok && r.usuario === 'carla2', JSON.stringify(r));

    r = post({ accion: 'admin_rol', token: adminToken, usuario: 'maria2', rol: 'admin' });
    ok('admin cambia el rol a administrador', r.ok && r.rol === 'admin', JSON.stringify(r));
    r = get({ accion: 'admin_usuarios', token: adminToken });
    ok('la lista refleja el nuevo rol',
      (r.usuarios || []).some((u) => u.usuario === 'maria2' && u.rol === 'admin'),
      JSON.stringify((r.usuarios || []).find((u) => u.usuario === 'maria2')));
    r = post({ accion: 'admin_rol', token: adminToken, usuario: 'maria2', rol: 'user' });
    ok('admin vuelve a quitar el rol', r.ok && r.rol === 'user', JSON.stringify(r));
    r = post({ accion: 'admin_rol', token: adminToken, usuario: 'admin', rol: 'user' });
    ok('el admin no puede quitarse su propio rol', !r.ok && /ti mismo|propio/i.test(r.error || ''), JSON.stringify(r));
    r = post({ accion: 'admin_eliminar', token: adminToken, usuario: 'admin' });
    ok('el admin no puede eliminar su propia cuenta', !r.ok && /propia/i.test(r.error || ''), JSON.stringify(r));
    r = post({ accion: 'admin_eliminar', token: adminToken, usuario: 'otro' });
    ok('admin elimina la cuenta y respalda su pestaña', r.ok && !!r.respaldo
      && !(get({ accion: 'admin_usuarios', token: adminToken }).usuarios || []).some((u) => u.usuario === 'otro')
      && !!ss.getSheetByName(r.respaldo),
      JSON.stringify(r));
    ok('eliminar no toca una pestaña con el nombre del alias', ss.getSheetByName('otro')
      && ss.getSheetByName('otro').vals[0][0] === 'SENTINEL-OTRO',
      JSON.stringify(ss.getSheetByName('otro')?.vals));

    // Un Excel vacío o una pestaña borrada no deben destruir datos.
    r = get({ accion: 'login', usuario: 'daniel', pass: sha('12345678') });
    danielToken = r.token;
    const antesVacio = danielHoja.getLastRow();
    r = post({ token: danielToken, modo: 'cargar', valores: [], filas: [], columnas: {} });
    ok('cargar sin filas falla sin borrar la pestaña', !r.ok && /no trae filas/i.test(r.error || '')
      && ss.getSheetByName('daniel') === danielHoja && danielHoja.getLastRow() === antesVacio,
      JSON.stringify({ r, filas: danielHoja.getLastRow() }));

    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'sinhoja', nombre: 'Sin Hoja',
      cedula: '66667777', fecha: '2020-01-01', rol: 'user' });
    ok('usuario sinhoja creado', r.ok && !!ss.getSheetByName('sinhoja'), JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'sinhoja', pass: sha('66667777') });
    const sinhojaToken = r.token;
    ss.deleteSheet(ss.getSheetByName('sinhoja'));
    r = post({ token: sinhojaToken, modo: 'fila', filas: [{ serial: '11111111', estado: 'OK' }] });
    ok('sin pestaña no escribe ni la crea', !r.ok && /no existe/i.test(r.error || '')
      && !ss.getSheetByName('sinhoja'), JSON.stringify(r));
    r = get({ accion: 'pull', token: sinhojaToken });
    ok('sin pestaña el pull informa el problema', !r.ok && /no existe/i.test(r.error || ''), JSON.stringify(r));

    // Pestaña vacía, token vencido y cuenta desactivada.
    r = post({ accion: 'admin_crear', token: adminToken, usuario: 'vacio', nombre: 'Vacío',
      cedula: '77778888', fecha: '2020-01-01', rol: 'user' });
    ok('usuario vacio creado', r.ok && ss.getSheetByName('vacio').getLastRow() === 0, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'vacio', pass: sha('77778888') });
    let vacioToken = r.token;
    r = get({ accion: 'pull', token: vacioToken });
    ok('pull de pestaña vacía devuelve vacia=true', r.ok && r.vacia === true && (r.filas || []).length === 0, JSON.stringify(r));
    hU.getRange(filaUsuario('vacio'), 10).setValue(1);
    r = get({ accion: 'pull', token: vacioToken });
    ok('token vencido devuelve caducada', r.caducada === true, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'vacio', pass: sha('77778888') });
    vacioToken = r.token;
    ok('tras vencer puede volver a entrar', r.ok && !!r.token, JSON.stringify(r));

    r = post({ accion: 'admin_estado', token: adminToken, usuario: 'bruno', activo: '0' });
    ok('desactivar a Bruno', r.ok && r.activo === false, JSON.stringify(r));
    r = get({ accion: 'recuperar', usuario: 'bruno', cedula: '11112222', fecha: '2021-03-04', pass: sha('bruno-1') });
    ok('una cuenta desactivada no se recupera', !r.ok && /desactivada/i.test(r.error || ''), JSON.stringify(r));
    r = post({ accion: 'admin_estado', token: adminToken, usuario: 'bruno', activo: '1' });
    ok('reactivar a Bruno', r.ok && r.activo === true, JSON.stringify(r));

    // restablecerAdmin cambia la clave, cierra sesiones y conserva los datos.
    const antesResetAdmin = JSON.stringify(ss.getSheetByName('daniel').vals);
    const resetTxt = api.restablecerAdmin();
    const claveNuevaAdmin = (resetTxt.match(/CLAVE TEMPORAL:\s*(\S+)/) || [])[1];
    ok('restablecerAdmin entrega una clave nueva', !!claveNuevaAdmin && claveNuevaAdmin !== claveAdmin,
      resetTxt.slice(0, 120));
    r = get({ accion: 'pull', token: adminToken });
    ok('restablecerAdmin cierra la sesión del admin', r.caducada === true, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'admin', pass: sha(claveAdmin) });
    ok('la clave temporal vieja del admin ya no sirve', !r.ok, JSON.stringify(r));
    r = get({ accion: 'login', usuario: 'admin', pass: sha(claveNuevaAdmin) });
    ok('el admin entra con la clave restablecida', r.ok && r.rol === 'admin', JSON.stringify(r));
    adminToken = r.token;
    ok('restablecerAdmin no toca los datos', JSON.stringify(ss.getSheetByName('daniel').vals) === antesResetAdmin);

    const usuarios = props['DIAG_daniel'] ? JSON.parse(props['DIAG_daniel']) : null;
    ok('diagnóstico separado por usuario', usuarios && usuarios.hoja === 'daniel'
      && !props['DIAG_admin'], JSON.stringify(usuarios && usuarios.hoja));

    RESULT.metrics = { setValueCount, setValuesCalls, getMergedCalls, inserts,
      hojas: ss.sheets.map((s) => s.nombre), filasDaniel: danielHoja.getLastRow() };
    window.__RESULTADO_MOCK = RESULT;
  }).catch((e) => {
    RESULT.fallos.push('Error al cargar Code.gs: ' + (e && e.message ? e.message : e));
    window.__RESULTADO_MOCK = RESULT;
  });
})();
