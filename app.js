"use strict";

window.APP_VERSION = "3";

(function () {
  const C = window.CONFIG;
  const CARPETA_VIAJES = C.CARPETA_PENDIENTES || "DB/pendientes";
  const CARPETA_VACACIONES = C.CARPETA_PENDIENTES_VACACIONES || "DB/pendientes_vacaciones";
  const SCOPES = ["Files.ReadWrite"];
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const MAX_COMENTARIO = 20;
  const MAX_COMENTARIO_VAC = 100;

  const $ = (s, r = document) => r.querySelector(s);

  // ------------------------------------------------------------------
  // Utilidades
  // ------------------------------------------------------------------
  function h(tag, attrs, ...kids) {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (v == null || v === false) continue;
      if (k === "class") el.className = v;
      else if (k.startsWith("on")) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? "" : v);
    }
    for (const kid of kids.flat()) {
      if (kid == null || kid === false) continue;
      el.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
    }
    return el;
  }

  const almacen = {
    get(k, def) {
      try {
        const v = JSON.parse(localStorage.getItem(k));
        return v === null || v === undefined ? def : v;
      } catch (e) {
        return def;
      }
    },
    set(k, v) {
      try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* lleno o bloqueado */ }
    },
  };

  const nf2 = new Intl.NumberFormat("es-ES", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const nfDias = new Intl.NumberFormat("es-ES", { maximumFractionDigits: 2 });

  function hoyISO() {
    const d = new Date();
    return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
  }

  function fmtFecha(iso) {
    const [y, m, d] = String(iso).split("-").map(Number);
    if (!y || !m || !d) return String(iso ?? "");
    return new Date(y, m - 1, d)
      .toLocaleDateString("es-ES", { weekday: "short", day: "2-digit", month: "2-digit", year: "2-digit" })
      .replace(",", "");
  }

  function fmtMarca(ms) {
    return new Date(ms).toLocaleString("es-ES", {
      day: "2-digit", month: "2-digit", hour: "2-digit", minute: "2-digit",
    });
  }

  function fmtTamano(bytes) {
    if (bytes < 1024 * 1024) return Math.max(1, Math.round(bytes / 1024)) + " KB";
    return (bytes / 1024 / 1024).toFixed(1).replace(".", ",") + " MB";
  }

  let temporizadorToast;
  function toast(msg, tipo) {
    const t = $("#toast");
    t.textContent = msg;
    t.className = "visible " + (tipo || "");
    clearTimeout(temporizadorToast);
    temporizadorToast = setTimeout(() => { t.className = ""; }, 3500);
  }

  // ------------------------------------------------------------------
  // Estado
  // ------------------------------------------------------------------
  const S = {
    msalApp: null,
    cuenta: null,
    autenticando: true,
    necesitaLogin: false,
    errorEnvio: null,
    errorAuth: null,
    tab: "apuntar",
    listas: almacen.get("listas", null), // {viajes:[...], ots:[{nombre, profitsharing}], actualizadas}
    hist: almacen.get("hist", []),       // registros apuntados desde este móvil
    SQL: null,
    db: null,
    dbMeta: null,
    vistaConsulta: almacen.get("vistaConsulta", "vacaciones"),
  };

  const esVacaciones = (it) => it.tipo === "vacaciones";
  const carpetaDe = (it) => (esVacaciones(it) ? CARPETA_VACACIONES : CARPETA_VIAJES);

  function guardarHist() {
    const cola = S.hist.filter((x) => x.estado === "cola");
    const resto = S.hist.filter((x) => x.estado !== "cola").slice(0, 60);
    S.hist = [...cola, ...resto].sort((a, b) => b.creado - a.creado);
    almacen.set("hist", S.hist);
  }

  class ErrSesion extends Error {
    constructor() { super("Sesión caducada"); this.name = "ErrSesion"; }
  }

  function describir(e) {
    if (e instanceof ErrSesion) return "Sesión caducada: inicia sesión de nuevo.";
    if (e && e.status === 401) return "Microsoft ha rechazado la sesión. Inicia sesión de nuevo.";
    if (e && e.status === 403) return "Sin permiso para esa carpeta de OneDrive.";
    if (e instanceof TypeError || !navigator.onLine) return "Sin conexión.";
    return (e && e.message) || String(e);
  }

  // ------------------------------------------------------------------
  // Inicio de sesión (Microsoft Entra, flujo de página)
  // ------------------------------------------------------------------
  function urlRedireccion() {
    return location.origin + location.pathname.replace(/index\.html$/, "");
  }

  async function iniciarAuth() {
    if (!window.msal) {
      S.errorAuth = "No se ha cargado la librería de inicio de sesión.";
      return;
    }
    if (!C.CLIENT_ID || C.CLIENT_ID.startsWith("PEGA")) {
      S.errorAuth = "Falta el Id. de cliente en config.js.";
      return;
    }
    S.msalApp = new msal.PublicClientApplication({
      auth: {
        clientId: C.CLIENT_ID,
        authority: "https://login.microsoftonline.com/consumers",
        redirectUri: urlRedireccion(),
        navigateToLoginRequestUrl: false,
      },
      cache: { cacheLocation: "localStorage" },
    });
    await S.msalApp.initialize();
    try {
      const r = await S.msalApp.handleRedirectPromise();
      if (r && r.account) S.msalApp.setActiveAccount(r.account);
    } catch (e) {
      S.errorAuth = "Inicio de sesión: " + (e.errorMessage || e.message);
    }
    if (!S.msalApp.getActiveAccount()) {
      const cuentas = S.msalApp.getAllAccounts();
      if (cuentas.length) S.msalApp.setActiveAccount(cuentas[0]);
    }
    S.cuenta = S.msalApp.getActiveAccount();
  }

  // Borra restos de un inicio de sesión que quedó a medias (solo estado temporal)
  function limpiarInicioATrozos() {
    for (const k of Object.keys(sessionStorage)) {
      if (k.startsWith("msal.")) sessionStorage.removeItem(k);
    }
  }

  async function iniciarSesion() {
    if (!S.msalApp) {
      toast(S.errorAuth || "El inicio de sesión no está disponible.", "error");
      return;
    }
    try {
      await S.msalApp.loginRedirect({
        scopes: SCOPES,
        loginHint: S.cuenta ? S.cuenta.username : undefined,
      });
    } catch (e) {
      const codigo = e.errorCode || e.name || "error";
      if (codigo === "interaction_in_progress") {
        limpiarInicioATrozos();
        toast("Había un inicio de sesión a medias. Vuelve a pulsar «Iniciar sesión».", "error");
        return;
      }
      S.errorAuth = `Inicio de sesión (${codigo}): ${e.errorMessage || e.message}`;
      pintarEstado();
      toast(S.errorAuth, "error");
    }
  }

  function cerrarSesion() {
    if (!S.msalApp || !S.cuenta) return;
    if (!confirm("¿Cerrar sesión? Lo que esté en cola no se enviará hasta que vuelvas a entrar.")) return;
    S.msalApp.logoutRedirect({ account: S.cuenta, postLogoutRedirectUri: urlRedireccion() });
  }

  async function token() {
    if (!S.cuenta) throw new ErrSesion();
    try {
      const r = await S.msalApp.acquireTokenSilent({ scopes: SCOPES, account: S.cuenta });
      if (S.necesitaLogin) { S.necesitaLogin = false; pintarEstado(); }
      return r.accessToken;
    } catch (e) {
      const pideLogin =
        (window.msal && e instanceof msal.InteractionRequiredAuthError) ||
        /interaction_required|login_required|consent_required|no_account/.test(e.errorCode || "");
      if (pideLogin) {
        S.necesitaLogin = true;
        pintarEstado();
        throw new ErrSesion();
      }
      throw e;
    }
  }

  // ------------------------------------------------------------------
  // OneDrive (Microsoft Graph)
  // ------------------------------------------------------------------
  const rutaDrive = (p) =>
    "/me/drive/root:/" + p.split("/").map(encodeURIComponent).join("/");

  async function graph(path, opts) {
    const t = await token();
    const o = opts || {};
    return fetch(GRAPH + path, {
      ...o,
      headers: { Authorization: "Bearer " + t, ...(o.headers || {}) },
    });
  }

  async function errHttp(r) {
    let detalle = "";
    try { detalle = (await r.json()).error.message; } catch (e) { /* sin cuerpo */ }
    const err = new Error(`OneDrive respondió ${r.status}${detalle ? ": " + detalle : ""}`);
    err.status = r.status;
    return err;
  }

  // Descarga un fichero. Devuelve null si no existe, {igual:true} si el eTag coincide.
  async function descargar(path, eTagActual) {
    const rm = await graph(rutaDrive(path));
    if (rm.status === 404) return null;
    if (!rm.ok) throw await errHttp(rm);
    const meta = await rm.json();
    if (eTagActual && meta.eTag === eTagActual) return { igual: true, meta };
    let r = null;
    const url = meta["@microsoft.graph.downloadUrl"];
    if (url) {
      try {
        r = await fetch(url);
        if (!r.ok) r = null;
      } catch (e) { r = null; }
    }
    if (!r) {
      r = await graph(rutaDrive(path) + ":/content");
      if (!r.ok) throw await errHttp(r);
    }
    return { buf: await r.arrayBuffer(), meta };
  }

  async function listarNombres(carpeta) {
    const r = await graph(rutaDrive(carpeta) + ":/children?$select=name&$top=500");
    if (r.status === 404) return new Set();
    if (!r.ok) throw await errHttp(r);
    return new Set(((await r.json()).value || []).map((x) => x.name));
  }

  // ------------------------------------------------------------------
  // Almacén local grande (copia de la base de datos)
  // ------------------------------------------------------------------
  const idb = {
    abrir() {
      return new Promise((ok, mal) => {
        const r = indexedDB.open("gestiones", 1);
        r.onupgradeneeded = () => r.result.createObjectStore("kv");
        r.onsuccess = () => ok(r.result);
        r.onerror = () => mal(r.error);
      });
    },
    async get(k) {
      const db = await this.abrir();
      return new Promise((ok, mal) => {
        const q = db.transaction("kv").objectStore("kv").get(k);
        q.onsuccess = () => ok(q.result);
        q.onerror = () => mal(q.error);
      });
    },
    async set(k, v) {
      const db = await this.abrir();
      return new Promise((ok, mal) => {
        const t = db.transaction("kv", "readwrite");
        t.objectStore("kv").put(v, k);
        t.oncomplete = () => ok();
        t.onerror = () => mal(t.error);
      });
    },
  };

  // ------------------------------------------------------------------
  // Pantalla de acceso, cabecera y avisos
  // ------------------------------------------------------------------
  function pintarAcceso() {
    const dentro = !S.autenticando && !!S.cuenta && !S.necesitaLogin;
    $("#pantalla-login").hidden = dentro;
    $("#app").hidden = !dentro;
    $("#tabs").hidden = !dentro;

    const b = $("#btn-login");
    const msg = $("#login-msg");
    if (S.autenticando) {
      b.disabled = true;
      b.textContent = "Comprobando sesión…";
      msg.textContent = "";
      msg.className = "login-msg";
    } else {
      b.disabled = false;
      b.textContent = "Iniciar sesión con Microsoft";
      if (S.errorAuth) {
        msg.textContent = S.errorAuth;
        msg.className = "login-msg error";
      } else if (S.necesitaLogin) {
        msg.textContent = "La sesión ha caducado. Lo que tengas en cola se enviará al entrar.";
        msg.className = "login-msg";
      } else {
        msg.textContent = "";
        msg.className = "login-msg";
      }
    }

    const pill = $("#btn-sesion");
    pill.hidden = !dentro;
    if (dentro) pill.textContent = S.cuenta.username || "Sesión iniciada";
  }

  function pintarAvisos() {
    const caja = $("#avisos");
    caja.replaceChildren();

    const enCola = S.hist.filter((x) => x.estado === "cola").length;
    if (enCola && S.cuenta && !S.necesitaLogin) {
      caja.append(
        h("div", { class: "aviso" + (S.errorEnvio ? " error" : ""), role: "alert" },
          h("span", {}, `${enCola} sin enviar${S.errorEnvio ? ": " + S.errorEnvio : "."}`),
          h("button", { type: "button", class: "chico", onclick: () => vaciarCola(true) }, "Reintentar"))
      );
    }

    const cont = $("#contador");
    cont.hidden = !enCola;
    cont.textContent = enCola;
  }

  function pintarEstado() {
    pintarAcceso();
    pintarAvisos();
  }

  // ------------------------------------------------------------------
  // Listas (viajes y OT que exporta el PC)
  // ------------------------------------------------------------------
  function pintarListas() {
    const selV = $("#f-viaje");
    const viajeActual = selV.value || almacen.get("ultimoViaje", "");
    selV.replaceChildren();
    const viajes = (S.listas && S.listas.viajes) || [];
    if (!viajes.length) selV.append(h("option", { value: "" }, "Sin viajes: actualiza las listas"));
    for (const v of viajes) selV.append(h("option", { value: v }, v));
    if (viajes.includes(viajeActual)) selV.value = viajeActual;

    const dl = $("#lista-ots");
    dl.replaceChildren();
    for (const o of (S.listas && S.listas.ots) || []) dl.append(h("option", { value: o.nombre }));

    $("#estado-listas").textContent = S.listas
      ? `Listas del ${fmtMarca(S.listas.actualizadas)} (${viajes.length} viajes, ${S.listas.ots.length} OT)`
      : "Listas sin cargar";
    actualizarTipoOT();
  }

  async function cargarListas(avisar) {
    try {
      const r = await descargar(C.FICHERO_LISTAS);
      if (!r) {
        if (avisar) toast("En OneDrive no está listas.json. Abre el programa de viajes en el PC.", "error");
        return;
      }
      const datos = JSON.parse(new TextDecoder().decode(r.buf));
      S.listas = { viajes: datos.viajes || [], ots: datos.ots || [], actualizadas: Date.now() };
      almacen.set("listas", S.listas);
      pintarListas();
      if (avisar) toast("Listas actualizadas");
    } catch (e) {
      if (avisar) toast("No se pudieron actualizar las listas: " + describir(e), "error");
    }
  }

  function buscarOT(texto) {
    const t = (texto || "").trim().toLowerCase();
    if (!t || !S.listas) return null;
    return S.listas.ots.find((o) => o.nombre.toLowerCase() === t) || null;
  }

  function actualizarTipoOT() {
    const ot = buscarOT($("#f-ot").value);
    const nota = $("#nota-ot");
    const ord = $("#f-ord");
    if (ot && ot.profitsharing) {
      nota.hidden = false;
      nota.textContent = "OT de Profitsharing: solo se apuntan horas extras.";
      ord.value = "0";
      ord.disabled = true;
    } else {
      nota.hidden = true;
      if (ord.disabled) ord.value = "";
      ord.disabled = false;
    }
  }

  // ------------------------------------------------------------------
  // Formularios y cola de envío
  // ------------------------------------------------------------------
  function parsearHoras(texto, nombre) {
    const t = String(texto || "").trim().replace(",", ".");
    if (!t) return 0;
    const n = Number(t);
    if (!Number.isFinite(n)) throw new Error(`${nombre}: valor no válido.`);
    if (n < 0) throw new Error(`${nombre}: no puede ser negativo.`);
    if (n >= 1e8) throw new Error(`${nombre}: número demasiado grande.`);
    return Math.round(n * 100) / 100;
  }

  function nuevoId() {
    const azar = Math.random().toString(36).slice(2, 6);
    return "m" + Date.now().toString(36) + azar;
  }

  async function encolarYEnviar(registro, textoOk) {
    S.hist.unshift(registro);
    guardarHist();
    pintarAvisos();
    const ok = await vaciarCola(false);
    if (ok) toast(textoOk);
    else toast("Guardado en la cola: se enviará cuando haya conexión y sesión.");
  }

  async function enviarViaje(ev) {
    ev.preventDefault();
    try {
      const viaje = $("#f-viaje").value;
      if (!viaje) throw new Error("Elige un viaje (si no hay ninguno, actualiza las listas).");

      const ot = buscarOT($("#f-ot").value);
      if (!ot) throw new Error("La OT no está en la lista. Elígela de las sugerencias.");

      const fecha = $("#f-fecha").value;
      if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error("Elige una fecha.");

      let ho = parsearHoras($("#f-ord").value, "Horas ordinarias");
      const he = parsearHoras($("#f-ext").value, "Horas extras");
      if (ot.profitsharing) ho = 0;
      if (ho + he <= 0) throw new Error("Introduce horas ordinarias y/o extras.");

      const comentario = $("#f-coment").value.trim();
      if (comentario.length > MAX_COMENTARIO) throw new Error(`El comentario no puede superar ${MAX_COMENTARIO} caracteres.`);

      const id = nuevoId();
      almacen.set("ultimoViaje", viaje);

      // Se vacían horas y comentario; viaje, OT y fecha se mantienen
      $("#f-ord").value = ot.profitsharing ? "0" : "";
      $("#f-ext").value = "";
      $("#f-coment").value = "";
      $("#cuenta-coment").textContent = `(0/${MAX_COMENTARIO})`;
      $("#f-ext").focus();

      await encolarYEnviar({
        id, creado: Date.now(), estado: "cola", tipo: "viaje",
        datos: { id, viaje, ot: ot.nombre, fecha, horas_ordinarias: ho, horas_extras: he, comentario },
      }, "Horas de viaje enviadas");
    } catch (e) {
      toast(e.message, "error");
    }
  }

  function vacacionesYaApuntadas(fecha) {
    // Apuntado desde el móvil y aún sin importar
    if (S.hist.some((x) => esVacaciones(x) && (x.estado === "cola" || x.estado === "subido") && x.datos.fecha === fecha)) {
      return "Ese día ya lo has apuntado desde el móvil y está pendiente de importar.";
    }
    // Ya figura en la copia de la base de datos
    if (S.db) {
      try {
        if (consulta("SELECT 1 AS x FROM almacen_vacaciones WHERE fecha = ?", [fecha]).length) {
          return "Ese día ya figura como vacaciones en la base de datos.";
        }
      } catch (e) { /* sin copia útil */ }
    }
    return null;
  }

  async function enviarVacaciones(ev) {
    ev.preventDefault();
    try {
      const fecha = $("#v-fecha").value;
      if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error("Elige el día de vacaciones.");

      const comentario = $("#v-coment").value.trim();
      if (!comentario) throw new Error("Escribe un comentario.");
      if (comentario.length > MAX_COMENTARIO_VAC) throw new Error(`El comentario no puede superar ${MAX_COMENTARIO_VAC} caracteres.`);

      const repetido = vacacionesYaApuntadas(fecha);
      if (repetido) throw new Error(repetido);

      if (!confirm(`¿Apuntar un día de VACACIONES el ${fmtFecha(fecha)}?\n\nComentario: ${comentario}`)) return;

      const id = nuevoId();
      $("#v-coment").value = "";
      $("#cuenta-vac").textContent = `(0/${MAX_COMENTARIO_VAC})`;

      await encolarYEnviar({
        id, creado: Date.now(), estado: "cola", tipo: "vacaciones",
        datos: { id, tipo: "vacaciones", fecha, comentario },
      }, "Día de vacaciones enviado");
    } catch (e) {
      toast(e.message, "error");
    }
  }

  let enviando = false;
  async function vaciarCola(avisar) {
    if (enviando) return false;
    const pendientes = S.hist.filter((x) => x.estado === "cola");
    if (!pendientes.length) return true;
    if (!S.cuenta) return false;
    enviando = true;
    let todo = true;
    try {
      for (const it of pendientes.slice().reverse()) {
        const r = await graph(rutaDrive(`${carpetaDe(it)}/${it.id}.json`) + ":/content", {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(it.datos),
        });
        if (!r.ok) throw await errHttp(r);
        it.estado = "subido";
        it.subido = Date.now();
        guardarHist();
      }
      S.errorEnvio = null;
    } catch (e) {
      todo = false;
      S.errorEnvio = describir(e);
      if (avisar) toast("No se pudo enviar: " + S.errorEnvio, "error");
    } finally {
      enviando = false;
      pintarAvisos();
      pintarEnviados();
    }
    return todo;
  }

  // ------------------------------------------------------------------
  // Enviados
  // ------------------------------------------------------------------
  const ETIQUETAS = {
    cola: ["Sin enviar", "mal"],
    subido: ["En OneDrive, pendiente de importar en el PC", "pend"],
    importado: ["Importado", "ok"],
    rechazado: ["Rechazado por el PC", "mal"],
    anulado: ["Anulado", ""],
  };

  function pintarEnviados() {
    const caja = $("#lista-enviados");
    caja.replaceChildren();
    $("#btn-borrar-imp").disabled = !S.hist.some((x) => x.estado === "importado");

    const visibles = S.hist.filter((x) => x.estado !== "anulado");
    if (!visibles.length) {
      caja.append(h("p", { class: "vacio" }, "Aún no has apuntado nada desde este móvil."));
      return;
    }
    for (const it of visibles) {
      const d = it.datos;
      const vac = esVacaciones(it);
      const [txt, cls] = ETIQUETAS[it.estado] || [it.estado, ""];

      let titulo, sub;
      if (vac) {
        titulo = [h("span", { class: "insignia vac" }, "Vacaciones"), " ", fmtFecha(d.fecha)];
        sub = d.comentario;
      } else {
        const horas = [];
        if (d.horas_ordinarias) horas.push(`${nf2.format(d.horas_ordinarias)} h ord.`);
        if (d.horas_extras) horas.push(`${nf2.format(d.horas_extras)} h extra`);
        titulo = [h("span", { class: "insignia" }, "Viaje"), ` ${d.viaje} · OT ${d.ot}`];
        sub = `${fmtFecha(d.fecha)} · ${horas.join(" + ")}${d.comentario ? " · " + d.comentario : ""}`;
      }

      caja.append(
        h("div", { class: "tarjeta" },
          h("div", { class: "cab" },
            h("span", { class: "titulo" }, titulo),
            h("span", { class: "etiqueta " + cls }, txt)),
          h("div", { class: "sub" }, sub),
          it.estado === "rechazado" && h("div", { class: "motivo" },
            it.motivo || "El PC no ha podido importarlo. Revisa la carpeta errores."),
          (it.estado === "cola" || it.estado === "subido" || it.estado === "rechazado") &&
            h("div", { class: "acciones" },
              h("button", { type: "button", class: "peligro chico", onclick: () => anular(it.id) },
                it.estado === "rechazado" ? "Quitar de la lista" : "Anular"))
        )
      );
    }
  }

  function borrarImportados() {
    const n = S.hist.filter((x) => x.estado === "importado").length;
    if (!n) { toast("No hay registros importados."); return; }
    if (!confirm(`¿Quitar de esta lista los ${n} registros ya importados?\n\nNo se borra nada de la base de datos: solo desaparecen de la lista del móvil.`)) return;
    S.hist = S.hist.filter((x) => x.estado !== "importado" && x.estado !== "anulado");
    guardarHist();
    pintarEnviados();
    toast(n === 1 ? "1 registro quitado de la lista" : `${n} registros quitados de la lista`);
  }

  async function anular(id) {
    const it = S.hist.find((x) => x.id === id);
    if (!it) return;
    if (!confirm("¿Anular este registro?")) return;
    try {
      if (it.estado === "subido") {
        const r = await graph(rutaDrive(`${carpetaDe(it)}/${id}.json`), { method: "DELETE" });
        if (r.status === 404) {
          toast("Ya no está en pendientes: el PC lo habrá importado. Corrígelo en el PC.", "error");
          await refrescarEstados(false);
          return;
        }
        if (!r.ok) throw await errHttp(r);
      }
      it.estado = "anulado";
      guardarHist();
      pintarEnviados();
      pintarAvisos();
      toast("Anulado");
    } catch (e) {
      toast("No se pudo anular: " + describir(e), "error");
    }
  }

  async function refrescarEstados(avisar) {
    if (!S.cuenta) return;
    const subidos = S.hist.filter((x) => x.estado === "subido");
    if (!subidos.length) { if (avisar) toast("No hay nada pendiente de importar."); return; }
    try {
      for (const carpeta of new Set(subidos.map(carpetaDe))) {
        const delGrupo = subidos.filter((x) => carpetaDe(x) === carpeta);
        const enPend = await listarNombres(carpeta);
        let enErr = null;
        for (const it of delGrupo) {
          const f = it.id + ".json";
          if (enPend.has(f)) continue;
          if (enErr === null) enErr = await listarNombres(carpeta + "/errores");
          if (enErr.has(f)) {
            it.estado = "rechazado";
            try {
              const m = await descargar(`${carpeta}/errores/${f}.txt`);
              if (m) it.motivo = new TextDecoder().decode(m.buf);
            } catch (e) { /* sin motivo */ }
          } else {
            it.estado = "importado";
          }
        }
      }
      guardarHist();
      pintarEnviados();
      if (avisar) toast("Estados actualizados");
    } catch (e) {
      if (avisar) toast("No se pudo comprobar: " + describir(e), "error");
    }
  }

  // ------------------------------------------------------------------
  // Consultas a la base de datos
  // ------------------------------------------------------------------
  async function cargarSQL() {
    if (S.SQL) return S.SQL;
    if (typeof initSqlJs !== "function") throw new Error("No se ha cargado la librería SQLite.");
    S.SQL = await initSqlJs({ locateFile: (f) => "lib/" + f });
    return S.SQL;
  }

  async function abrirBD(buf) {
    const SQL = await cargarSQL();
    if (S.db) S.db.close();
    S.db = new SQL.Database(new Uint8Array(buf));
  }

  function consulta(sql, params) {
    const st = S.db.prepare(sql);
    try {
      st.bind(params || []);
      const filas = [];
      while (st.step()) filas.push(st.getAsObject());
      return filas;
    } finally {
      st.free();
    }
  }

  function pintarEstadoBD() {
    const e = $("#estado-bd");
    if (!S.dbMeta) { e.textContent = "Datos sin cargar"; return; }
    const m = S.dbMeta;
    const cuando = m.lastModifiedDateTime ? fmtMarca(Date.parse(m.lastModifiedDateTime)) : "?";
    e.textContent = `Copia del PC del ${cuando} (${fmtTamano(m.size || 0)})`;
  }

  function pintarSaldoVacaciones() {
    const e = $("#saldo-vac");
    if (!S.db) { e.textContent = "Para ver tu saldo, descarga los datos en Consultar."; return; }
    try {
      const fila =
        consulta("SELECT total FROM vacaciones WHERE fecha <= ? ORDER BY n DESC LIMIT 1", [hoyISO()])[0] ||
        consulta("SELECT total FROM vacaciones ORDER BY n DESC LIMIT 1")[0];
      e.textContent = fila ? `Saldo a hoy según la copia del PC: ${nfDias.format(fila.total)} días` : "";
    } catch (err) {
      e.textContent = "";
    }
  }

  async function cargarBDLocal() {
    if (S.db) return true;
    try {
      const g = await idb.get("bd");
      if (!g) return false;
      await abrirBD(g.buf);
      S.dbMeta = g.meta;
      return true;
    } catch (e) {
      return false;
    }
  }

  async function actualizarBD(forzar) {
    if (!S.cuenta) { toast("Inicia sesión para descargar los datos.", "error"); return; }
    const boton = $("#btn-bd");
    boton.disabled = true;
    $("#estado-bd").textContent = "Descargando…";
    try {
      const r = await descargar(C.RUTA_BD, forzar || !S.db ? null : S.dbMeta && S.dbMeta.eTag);
      if (!r) throw new Error("No se encuentra " + C.RUTA_BD + " en OneDrive.");
      if (r.igual) {
        toast("Ya tienes la última versión.");
      } else {
        await abrirBD(r.buf);
        S.dbMeta = {
          eTag: r.meta.eTag,
          lastModifiedDateTime: r.meta.lastModifiedDateTime,
          size: r.meta.size,
          guardado: Date.now(),
        };
        try { await idb.set("bd", { buf: r.buf, meta: S.dbMeta }); } catch (e) { /* sin copia local */ }
        toast("Datos actualizados");
      }
    } catch (e) {
      toast("No se pudieron descargar los datos: " + describir(e), "error");
    } finally {
      boton.disabled = false;
      pintarEstadoBD();
      pintarConsulta();
      pintarSaldoVacaciones();
    }
  }

  // ---- componentes de las vistas ----
  function tabla(columnas, filas, clasesFila) {
    return h("div", { class: "contenedor-tabla" },
      h("table", {},
        h("thead", {}, h("tr", {}, columnas.map((c) => h("th", { class: c.num ? "num" : "" }, c.t)))),
        h("tbody", {}, filas.map((f, i) =>
          h("tr", { class: clasesFila ? clasesFila(f) : "" },
            columnas.map((c) => h("td", { class: c.num ? "num" : "" }, c.v(f, i))))))));
  }

  function saldo(valor, unidad, detalle) {
    return h("div", { class: "saldo" },
      h("div", { class: "valor" }, valor, " ", h("small", {}, unidad)),
      detalle && h("div", { class: "detalle" }, detalle));
  }

  const vacio = (t) => h("p", { class: "vacio" }, t);

  function conceptoVacaciones(f) {
    const t = String(f.tipo || "");
    let base = t === "dia" ? "Día de vacaciones" : t === "inicio" ? "Inicio de año" : t.startsWith("reg") ? "Regularización" : t;
    if (f.comentario && f.comentario !== "Inicio de año") base += " · " + f.comentario;
    return base;
  }

  function vistaVacaciones() {
    const hoy = hoyISO();
    const aHoy = consulta("SELECT total, fecha FROM vacaciones WHERE fecha <= ? ORDER BY n DESC LIMIT 1", [hoy])[0];
    const final = consulta("SELECT total FROM vacaciones ORDER BY n DESC LIMIT 1")[0];
    const filas = consulta("SELECT fecha, tipo, comentario, total FROM vacaciones ORDER BY n DESC LIMIT 15");
    if (!final) return vacio("No hay datos de vacaciones.");

    const partes = [];
    if (aHoy && aHoy.total !== final.total) partes.push(`Con lo ya planificado: ${nfDias.format(final.total)} días`);
    const pend = S.hist.filter((x) => esVacaciones(x) && (x.estado === "cola" || x.estado === "subido")).length;
    if (pend) partes.push(`${pend} día(s) apuntados desde el móvil, pendientes de importar y no incluidos en el saldo`);

    return h("div", {},
      saldo(nfDias.format(aHoy ? aHoy.total : final.total), "días disponibles hoy", partes.join(" · ") || null),
      h("h3", {}, "Últimos movimientos"),
      tabla([
        { t: "Fecha", v: (f) => fmtFecha(f.fecha) },
        { t: "Concepto", v: (f) => conceptoVacaciones(f) },
        { t: "Saldo", num: true, v: (f) => nfDias.format(f.total) },
      ], filas, (f) => (f.fecha > hoy ? "pendiente" : "")));
  }

  function vistaHoras(vista, etiquetas, unidadTexto, conOT) {
    const hoy = hoyISO();
    const aHoy = consulta(`SELECT total FROM ${vista} WHERE fecha <= ? ORDER BY n DESC LIMIT 1`, [hoy])[0];
    const final = consulta(`SELECT total FROM ${vista} ORDER BY n DESC LIMIT 1`)[0];
    const filas = consulta(
      `SELECT fecha, tipo, comentario, horas, total${conOT ? ", ot" : ""} FROM ${vista} ORDER BY n DESC LIMIT 15`);
    if (!final) return vacio("No hay datos.");
    const detalle = aHoy && aHoy.total !== final.total
      ? `Con lo ya planificado: ${nf2.format(final.total)} h` : null;
    const cols = [
      { t: "Fecha", v: (f) => fmtFecha(f.fecha) },
      { t: "Concepto", v: (f) => {
          let c = etiquetas[f.tipo] || f.tipo || "";
          if (conOT && f.ot) c += " · OT " + f.ot;
          if (f.comentario) c += " · " + f.comentario;
          return c;
        } },
      { t: "Horas", num: true, v: (f) => (f.horas == null ? "" : nf2.format(f.horas)) },
      { t: "Saldo", num: true, v: (f) => nf2.format(f.total) },
    ];
    return h("div", {},
      saldo(nf2.format(aHoy ? aHoy.total : final.total), unidadTexto, detalle),
      h("h3", {}, "Últimos movimientos"),
      tabla(cols, filas, (f) => (f.fecha > hoy ? "pendiente" : "")));
  }

  function vistaViajes() {
    const viajes = consulta("SELECT id, nombre FROM viajes ORDER BY nombre COLLATE NOCASE");
    if (!viajes.length) return vacio("No hay viajes en la base de datos.");

    let actual = almacen.get("viajeConsulta", null);
    if (!viajes.some((v) => v.id === actual)) {
      const ult = consulta("SELECT viaje_id FROM almacen_viajes ORDER BY fecha DESC, id DESC LIMIT 1")[0];
      actual = ult ? ult.viaje_id : viajes[0].id;
    }
    const nombreActual = viajes.find((v) => v.id === actual).nombre;

    const sel = h("select", {
      "aria-label": "Viaje",
      onchange: (e) => { almacen.set("viajeConsulta", Number(e.target.value)); pintarConsulta(); },
    }, viajes.map((v) => h("option", { value: v.id, selected: v.id === actual }, v.nombre)));

    const totales = consulta(
      `SELECT o.nombre AS ot, SUM(a.horas_ordinarias) AS ho, SUM(a.horas_extras) AS he
       FROM almacen_viajes a JOIN ot o ON o.id = a.ot_id
       WHERE a.viaje_id = ? GROUP BY o.id ORDER BY o.nombre COLLATE NOCASE`, [actual]);
    const imput = consulta(
      `SELECT a.fecha, o.nombre AS ot, a.horas_ordinarias AS ho, a.horas_extras AS he, a.comentario
       FROM almacen_viajes a JOIN ot o ON o.id = a.ot_id
       WHERE a.viaje_id = ? ORDER BY a.fecha DESC, a.id DESC LIMIT 200`, [actual]);

    // Lo apuntado en este móvil que el PC aún no ha importado
    const pend = S.hist
      .filter((x) => !esVacaciones(x) && (x.estado === "cola" || x.estado === "subido") &&
        String(x.datos.viaje).toLowerCase() === nombreActual.toLowerCase())
      .map((x) => ({
        fecha: x.datos.fecha, ot: x.datos.ot, ho: x.datos.horas_ordinarias,
        he: x.datos.horas_extras, comentario: x.datos.comentario, pendiente: true,
      }));
    const filas = [...pend, ...imput].sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : 0));

    const sumaO = totales.reduce((s, t) => s + (t.ho || 0), 0);
    const sumaE = totales.reduce((s, t) => s + (t.he || 0), 0);

    return h("div", {},
      h("label", {}, "Viaje", sel),
      saldo(nf2.format(sumaO + sumaE), "horas en total",
        `${nf2.format(sumaO)} ordinarias · ${nf2.format(sumaE)} extras`),
      totales.length > 0 && h("h3", {}, "Por OT"),
      totales.length > 0 && tabla([
        { t: "OT", v: (f) => f.ot },
        { t: "Ordinarias", num: true, v: (f) => nf2.format(f.ho || 0) },
        { t: "Extras", num: true, v: (f) => nf2.format(f.he || 0) },
      ], totales),
      h("h3", {}, "Imputaciones"),
      filas.length
        ? tabla([
            { t: "Fecha", v: (f) => fmtFecha(f.fecha) },
            { t: "OT", v: (f) => f.pendiente ? [f.ot, " ", h("span", { class: "etiqueta pend" }, "pendiente")] : f.ot },
            { t: "Ord.", num: true, v: (f) => nf2.format(f.ho || 0) },
            { t: "Extra", num: true, v: (f) => nf2.format(f.he || 0) },
            { t: "Comentario", v: (f) => f.comentario || "" },
          ], filas, (f) => (f.pendiente ? "pendiente" : ""))
        : vacio("Este viaje aún no tiene imputaciones."));
  }

  const VISTAS = {
    vacaciones: () => vistaVacaciones(),
    compensacion: () => vistaHoras("compensacion",
      { trabajar: "Trabajado", gastar: "Gastado", reg: "Regularización" }, "horas de compensación hoy", false),
    profitsharing: () => vistaHoras("profitsharing",
      { trabajar: "Trabajado", cobrar: "Cobrado", reg: "Regularización" }, "horas de profitsharing hoy", true),
    viajes: () => vistaViajes(),
  };

  function pintarConsulta() {
    if (!VISTAS[S.vistaConsulta]) S.vistaConsulta = "vacaciones";
    for (const b of document.querySelectorAll("#chips button")) {
      b.setAttribute("aria-pressed", String(b.dataset.v === S.vistaConsulta));
    }
    const caja = $("#resultado");
    caja.replaceChildren();
    if (!S.db) {
      caja.append(vacio(S.cuenta
        ? "Todavía no hay datos en este móvil. Pulsa «Actualizar datos»."
        : "Inicia sesión para descargar los datos."));
      return;
    }
    try {
      caja.append(VISTAS[S.vistaConsulta]());
    } catch (e) {
      caja.append(vacio("No se pudo consultar: " + e.message));
    }
  }

  // ------------------------------------------------------------------
  // Pestañas
  // ------------------------------------------------------------------
  async function irA(nombre) {
    S.tab = nombre;
    for (const b of document.querySelectorAll(".tabs button")) {
      b.setAttribute("aria-selected", String(b.dataset.t === nombre));
    }
    for (const t of ["apuntar", "vacaciones", "consultar", "enviados"]) {
      $("#vista-" + t).hidden = t !== nombre;
    }
    window.scrollTo(0, 0);
    if (nombre === "vacaciones") {
      if (!S.db) await cargarBDLocal();
      pintarSaldoVacaciones();
    } else if (nombre === "consultar") {
      if (!S.db) await cargarBDLocal();
      pintarEstadoBD();
      pintarConsulta();
      if (!S.db && S.cuenta && navigator.onLine) await actualizarBD(true);
    } else if (nombre === "enviados") {
      pintarEnviados();
      refrescarEstados(false);
    }
  }

  // ------------------------------------------------------------------
  // Arranque
  // ------------------------------------------------------------------
  function enlazar() {
    $("#f-fecha").value = hoyISO();
    $("#v-fecha").value = hoyISO();
    $("#form").addEventListener("submit", enviarViaje);
    $("#form-vac").addEventListener("submit", enviarVacaciones);
    $("#f-ot").addEventListener("input", actualizarTipoOT);
    $("#f-viaje").addEventListener("change", (e) => almacen.set("ultimoViaje", e.target.value));
    $("#f-coment").addEventListener("input", (e) => {
      $("#cuenta-coment").textContent = `(${e.target.value.length}/${MAX_COMENTARIO})`;
    });
    $("#v-coment").addEventListener("input", (e) => {
      $("#cuenta-vac").textContent = `(${e.target.value.length}/${MAX_COMENTARIO_VAC})`;
    });
    $("#btn-login").addEventListener("click", () => iniciarSesion());
    $("#btn-listas").addEventListener("click", () => cargarListas(true));
    $("#btn-bd").addEventListener("click", () => actualizarBD(false));
    $("#btn-estados").addEventListener("click", () => refrescarEstados(true));
    $("#btn-borrar-imp").addEventListener("click", borrarImportados);
    $("#btn-salir").addEventListener("click", cerrarSesion);
    for (const b of document.querySelectorAll(".tabs button")) b.addEventListener("click", () => irA(b.dataset.t));
    for (const b of document.querySelectorAll("#chips button")) {
      b.addEventListener("click", () => {
        S.vistaConsulta = b.dataset.v;
        almacen.set("vistaConsulta", S.vistaConsulta);
        pintarConsulta();
      });
    }
    window.addEventListener("online", () => vaciarCola(false));
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible") vaciarCola(false);
    });
  }

  // Evita que la pantalla se quede esperando para siempre
  function conTiempo(promesa, ms, mensaje) {
    return new Promise((ok, mal) => {
      const t = setTimeout(() => mal(new Error(mensaje)), ms);
      promesa.then((v) => { clearTimeout(t); ok(v); }, (e) => { clearTimeout(t); mal(e); });
    });
  }

  async function arrancar() {
    try {
      enlazar();
      pintarListas();
      pintarEnviados();
      pintarEstado();
    } catch (e) {
      S.errorAuth = "Error al preparar la página: " + (e.message || e);
    }

    try {
      await conTiempo(
        iniciarAuth(),
        C.ESPERA_SESION_MS || 10000,
        "La comprobación de la sesión tarda demasiado. Revisa la conexión y recarga la página."
      );
    } catch (e) {
      S.errorAuth = S.errorAuth || ("No se pudo iniciar la sesión: " + (e.message || e));
    }

    S.autenticando = false;
    pintarEstado();

    if (S.cuenta) {
      try {
        irA(S.tab);
        await vaciarCola(false);
        if (navigator.onLine) cargarListas(false);
      } catch (e) {
        toast("Error al arrancar: " + (e.message || e), "error");
      }
    }
  }

  if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => navigator.serviceWorker.register("sw.js").catch(() => {}));
  }

  arrancar().catch((e) => {
    S.autenticando = false;
    S.errorAuth = "Error al arrancar: " + (e.message || e);
    try { pintarEstado(); } catch (e2) { /* sin más */ }
  });
})();
