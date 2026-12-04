/* Prueba de altas sobre las áreas reales del cronograma. No se sube a la APK. */
(function () {
  const RESULT = { pasos: [], fallos: [], metrics: {} };
  function ok(nombre, cond, detalle) {
    RESULT.pasos.push({ nombre, ok: !!cond, detalle: detalle || '' });
    if (!cond) RESULT.fallos.push(nombre + (detalle ? ': ' + detalle : ''));
  }

  function Sheet(nombre, filas, merges) {
    this.nombre = nombre;
    this.vals = filas.map((r) => r.slice());
    this.bg = filas.map((r) => r.map(() => '#ffffff'));
    this.font = filas.map((r) => r.map(() => '#000000'));
    this.merges = (merges || []).map((m) => ({
      r0: m[0] - 1, c0: m[1] - 1, r1: m[2] - 1, c1: m[3] - 1,
      valor: (filas[m[0] - 1] || [])[m[1] - 1] || '',
    }));
  }
  Sheet.prototype.ensure = function (r, c) {
    while (this.vals.length <= r) { this.vals.push([]); this.bg.push([]); this.font.push([]); }
    const row = this.vals[r];
    while (row.length <= c) { row.push(''); this.bg[r].push('#ffffff'); this.font[r].push('#000000'); }
  };
  Sheet.prototype.getName = function () { return this.nombre; };
  Sheet.prototype.getSheetId = function () { return 1; };
  Sheet.prototype.getLastRow = function () { return this.vals.length; };
  Sheet.prototype.getLastColumn = function () { return Math.max(1, ...this.vals.map((r) => r.length)); };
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
      setValues: (vals) => { self.setValues(r, c, vals); return api; },
      setValue: (v) => { self.setValues(r, c, [[v]]); return api; },
      getBackground: () => self.bg[r - 1][c - 1],
      getBackgrounds: () => {
        const out = [];
        for (let i = 0; i < nr; i++) { const f = []; for (let j = 0; j < nc; j++) f.push((self.bg[r - 1 + i] || [])[c - 1 + j] || '#ffffff'); out.push(f); }
        return out;
      },
      setBackground: (v) => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) { self.ensure(r - 1 + i, c - 1 + j); self.bg[r - 1 + i][c - 1 + j] = v; } return api; },
      setFontColor: (v) => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) { self.ensure(r - 1 + i, c - 1 + j); self.font[r - 1 + i][c - 1 + j] = v; } return api; },
      getMergedRanges: () => {
        return self.merges.filter((m) => m.r0 <= r + nr - 2 && m.r1 >= r - 1 && m.c0 <= c + nc - 2 && m.c1 >= c - 1).map((m) => ({
          getRow: () => m.r0 + 1, getNumRows: () => m.r1 - m.r0 + 1,
          getColumn: () => m.c0 + 1, getNumColumns: () => m.c1 - m.c0 + 1,
          getValue: () => m.valor,
          breakApart: () => { self.merges = self.merges.filter((x) => x !== m); },
        }));
      },
      breakApart: () => { self.merges = self.merges.filter((m) => !(m.r0 <= r + nr - 2 && m.r1 >= r - 1 && m.c0 <= c + nc - 2 && m.c1 >= c - 1)); return api; },
      merge: () => { self.merges.push({ r0: r - 1, c0: c - 1, r1: r + nr - 2, c1: c + nc - 2, valor: self.vals[r - 1][c - 1] }); return api; },
    };
    return api;
  };
  Sheet.prototype.insertRowsAfter = function (fila, n) {
    const ancho = this.getLastColumn();
    for (let i = 0; i < n; i++) {
      this.vals.splice(fila, 0, new Array(ancho).fill(''));
      this.bg.splice(fila, 0, new Array(ancho).fill('#ffffff'));
      this.font.splice(fila, 0, new Array(ancho).fill('#000000'));
    }
    this.merges.forEach((m) => { if (m.r0 >= fila) { m.r0 += n; m.r1 += n; } });
  };

  const cab = ['EDIFICIO', 'PISO', 'OFICINA', 'SERIAL UDES', 'TIPO EQUIPO', 'FECHA PROGRAMADA',
    'FECHA EJECUTADA', 'TÉCNICO', 'SEMESTRE', 'TIEMPO EJECUCIÓN', 'FECHA SEGUIMIENTO', 'OBSERVACIONES', 'SERIAL EQUIPO'];

  Promise.all([
    fetch('data/equipos.json?cb=' + Date.now()).then((r) => r.json()),
    fetch('apps-script/Code.gs?cb=' + Date.now()).then((r) => r.text()),
  ]).then(function (par) {
    const datos = par[0], code = par[1];
    const items = datos.jornadas[0].items;
    const maxFila = Math.max(...items.map((i) => i.filaExcel || 0));
    const filas = [cab];
    for (let r = 2; r <= maxFila; r++) filas.push(new Array(13).fill(''));
    items.forEach((it) => {
      if (!it.filaExcel) return;
      filas[it.filaExcel - 1] = [it.edificio, it.piso, it.oficina, it.serial, it.tipo,
        it.programada || '', '', it.tecnico || '', it.semestre || '', it.duracion || '', '', '', ''];
    });

    // Combinar edificio/piso/oficina por área, como el cronograma real.
    const merges = [];
    const porArea = new Map();
    items.forEach((it) => {
      if (!it.filaExcel) return;
      if (!porArea.has(it.areaId)) porArea.set(it.areaId, []);
      porArea.get(it.areaId).push(it.filaExcel);
    });
    porArea.forEach((filasArea) => {
      const ini = Math.min(...filasArea), fin = Math.max(...filasArea);
      if (fin > ini) [[1, 1], [2, 2], [3, 3]].forEach(([c]) => merges.push([ini, c, fin, c]));
    });

    const hoja = new Sheet('2026-B', filas, merges);
    const ss = {
      getId: () => 'IDDEPRUEBA1234',
      getSheets: () => [hoja],
      getSheetByName: (n) => n === hoja.nombre ? hoja : null,
    };
    window.SpreadsheetApp = {
      getActiveSpreadsheet: () => ss,
      openById: () => ss,
      create: () => ss,
    };
    const props = { SHEET_ID: 'IDDEPRUEBA1234' };
    window.PropertiesService = { getScriptProperties: () => ({ getProperty: (k) => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) };
    window.Utilities = {
      DigestAlgorithm: { SHA_256: 'SHA_256' }, Charset: { UTF_8: 'UTF_8' },
      computeDigest: () => [], getUuid: () => 'uuid-' + Date.now(),
      formatDate: (d, tz, fmt) => String(fmt).replace('yyyy', d.getFullYear())
        .replace('MM', String(d.getMonth() + 1).padStart(2, '0'))
        .replace('dd', String(d.getDate()).padStart(2, '0'))
        .replace('HH', String(d.getHours()).padStart(2, '0'))
        .replace('mm', String(d.getMinutes()).padStart(2, '0')),
    };
    window.LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
    window.ContentService = { MimeType: { JSON: 'json', JAVASCRIPT: 'js' }, createTextOutput: (s) => ({ setMimeType() { return this; }, toString() { return s; } }) };
    window.Logger = { log: function () {} };

    new Function(code + ';window.__api={doPost,doGet,escribirEstados};')();
    const ses = { datos: { hoja: '2026-B', usuario: 'daniel', rol: 'user' } };
    const post = (obj) => window.__api.escribirEstados(ss, obj, ses);
    const base = { token: 'udes2026', hoja: '2026-B', jornada: '2026-B', modo: 'total', total: items.length, fecha: '2026-12-02 10:00' };
    const serialesOriginales = new Set(items.map((i) => String(i.serial)));
    const serialesEnHoja = () => hoja.vals.map((f) => String(f[3] || ''));
    const indice = (serial) => serialesEnHoja().indexOf(String(serial));
    const postAlta = (serial, areaId, nota) => {
      const it = items.find((i) => i.areaId === areaId);
      const r = post(Object.assign({}, base, { filas: [{
        serial, serialEquipo: 'SN-' + serial, estado: 'ALTA',
        edificio: it.edificio, piso: it.piso, oficina: it.oficina, tipo: 'PC',
        fecha: '2026-12-02 10:00', tecnico: 'DANIEL', semestre: 'B',
        horasTexto: 'una hora', observaciones: nota, seguimiento: '',
      }] }));
      return { r, it };
    };
    const ultimoDeArea = (areaId) => {
      const seriales = new Set(items.filter((i) => i.areaId === areaId).map((i) => String(i.serial)));
      const vals = serialesEnHoja();
      let pos = -1;
      vals.forEach((s, i) => { if (seriales.has(s)) pos = i; });
      return pos;
    };

    const primera = items[0].areaId;
    const ultima = items[items.length - 1].areaId;
    const media = items[Math.floor(items.length / 2)].areaId;

    let x = postAlta('900000001', primera, 'alta primera área');
    ok('alta en la primera área', x.r.ok && x.r.escritas === 1 && indice('900000001') === ultimoDeArea(primera) + 1,
      JSON.stringify({ r: x.r, fila: indice('900000001'), ultimo: ultimoDeArea(primera) }));

    x = postAlta('900000002', media, 'alta área intermedia 1');
    const a1 = postAlta('900000003', media, 'alta área intermedia 2');
    ok('dos altas seguidas en la misma área',
      x.r.ok && a1.r.ok && indice('900000002') === ultimoDeArea(media) + 1 && indice('900000003') === indice('900000002') + 1,
      JSON.stringify({ fila2: indice('900000002'), fila3: indice('900000003'), ultimo: ultimoDeArea(media) }));

    x = postAlta('900000004', ultima, 'alta última área');
    const vals = serialesEnHoja();
    ok('alta en la última área queda al final', x.r.ok && indice('900000004') === vals.length - 1,
      JSON.stringify({ fila: indice('900000004'), total: vals.length }));

    const perdidos = [...serialesOriginales].filter((s) => !serialesEnHoja().includes(s));
    ok('ninguna fila original se pierde', perdidos.length === 0, JSON.stringify(perdidos.slice(0, 5)));
    ok('filas aumentan solo por las altas', hoja.getLastRow() === maxFila + 4, JSON.stringify({ filas: hoja.getLastRow(), esperado: maxFila + 4 }));

    // El alta debe quedar pegada a su área y antes de la siguiente área.
    const siguiente = vals[indice('900000002') + 3];
    const areaSiguiente = items.find((i) => String(i.serial) === siguiente);
    ok('el alta no invade el área siguiente', !areaSiguiente || areaSiguiente.areaId !== media,
      JSON.stringify({ siguiente, area: areaSiguiente && areaSiguiente.areaId, media }));

    RESULT.metrics = { areas: porArea.size, items: items.length, filas: hoja.getLastRow() };
    window.__RESULTADO_AREAS = RESULT;
  }).catch((e) => { RESULT.fallos.push('Error: ' + (e && e.message ? e.message : e)); window.__RESULTADO_AREAS = RESULT; });
})();
