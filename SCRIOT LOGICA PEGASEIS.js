/**
 * CÓDIGO CONSOLIDADO Y OPTIMIZADO - SISTEMA PEGASEIS HÍPICO
 * Pestañas: Usuarios, Carreras, Tickets, Resultados, Caja_Vendedores, Historial_Metricas, Ajustes_Banca, Pote_Hipodromos, Historial_Potes
 * Reglas: Eliminación inmediata al 2do fallo en cualquier válida, premio 100% pote con 6 aciertos,
 * o 30% del pote acumulado repartido entre ganadores con 5 aciertos SOLO si no hay ganadores con 6.
 * Remanente tras 30%: 60% sugerido para próxima base y resto para admin (oculto en vistas públicas/vendedores).
 */

const COMISION_QUEDA = 0.30;
const COMISION_VENDEDOR_PEGASEIS = 0.15;
const COMISION_ADMIN_PEGASEIS = 0.15;
const APORTE_POTE_PEGASEIS = 0.70;
const MONTO_TICKET_PEGASEIS = 5000;
const PORCENTAJE_PREMIO_CINCO = 0.30;
const PORCENTAJE_BASE_SIGUIENTE_REMANENTE = 0.60;

function parsearFechaHoraCarrera(fechaRaw, horaRaw) {
  if (!horaRaw) return null;

  var fechaActual = new Date();
  var anio = fechaActual.getFullYear();
  var mes = fechaActual.getMonth();
  var dia = fechaActual.getDate();

  if (fechaRaw) {
    if (fechaRaw instanceof Date && !isNaN(fechaRaw.getTime())) {
      anio = fechaRaw.getFullYear();
      mes = fechaRaw.getMonth();
      dia = fechaRaw.getDate();
    } else {
      var fStr = String(fechaRaw).trim();
      if (fStr.indexOf("T") !== -1) fStr = fStr.split("T")[0];
      var partesFecha = fStr.split("-");
      if (partesFecha.length === 3) {
        anio = parseInt(partesFecha[0], 10);
        mes = parseInt(partesFecha[1], 10) - 1;
        dia = parseInt(partesFecha[2], 10);
      }
    }
  }

  var dt = new Date(anio, mes, dia);
  if (horaRaw instanceof Date && !isNaN(horaRaw.getTime())) {
    dt.setHours(horaRaw.getHours(), horaRaw.getMinutes(), 0, 0);
    return dt;
  }

  var horaLimpia = String(horaRaw).trim().toLowerCase().replace(/\./g, ":").replace(/\s+/g, " ");
  var match = horaLimpia.match(/^(\d{1,2})(?::(\d{1,2}))?\s*(am|pm|a\.m\.|p\.m\.)?$/i);
  if (!match) return null;

  var h = parseInt(match[1], 10);
  var m = match[2] ? parseInt(match[2], 10) : 0;
  var meridiano = (match[3] || "").replace(/\./g, "").toLowerCase();

  if (meridiano === "pm" && h < 12) h += 12;
  if (meridiano === "am" && h === 12) h = 0;

  dt.setHours(h, m, 0, 0);
  return isNaN(dt.getTime()) ? null : dt;
}

// Evalúa la primera hora del hipódromo seleccionado y cierra 5 minutos antes de comenzar
function validarHoraCierreApuestas(hipodromoObjetivo) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaCarreras = ss.getSheetByName("Carreras");
    if (!hojaCarreras || hojaCarreras.getLastRow() < 2) return { permitido: true };

    var dataCar = hojaCarreras.getDataRange().getValues();
    var hipoFiltro = String(hipodromoObjetivo || "").trim().toLowerCase();
    var primeraHora = null;
    var textoHoraOrig = "";
    var hipoDetectado = String(hipodromoObjetivo || "").trim();

    for (var i = 1; i < dataCar.length; i++) {
      var hipoFila = String(dataCar[i][4] || "").trim();
      var fechaFila = dataCar[i][5];
      var horaFila = dataCar[i][6];

      if (!horaFila) continue;
      if (hipoFiltro && hipoFila.toLowerCase() !== hipoFiltro) continue;

      var dtCarrera = parsearFechaHoraCarrera(fechaFila, horaFila);
      if (dtCarrera && !isNaN(dtCarrera.getTime())) {
        if (!primeraHora || dtCarrera.getTime() < primeraHora.getTime()) {
          primeraHora = dtCarrera;
          textoHoraOrig = String(horaFila).trim();
          if (hipoFila) hipoDetectado = hipoFila;
        }
      }
    }

    if (!primeraHora) return { permitido: true };

    var ahora = new Date();
    var horaCierreLimite = new Date(primeraHora.getTime() - (5 * 60 * 1000));

    if (ahora.getTime() >= horaCierreLimite.getTime()) {
      var etiquetaHipo = hipoDetectado ? " para " + hipoDetectado : "";
      return {
        permitido: false,
        mensaje: "Apuestas cerradas" + etiquetaHipo + ". La primera carrera inicia a las " + textoHoraOrig + " (cierre 5 min antes)."
      };
    }
  } catch (e) {
    // Continuidad por defecto ante errores menores
  }
  return { permitido: true };
}

function obtenerHojaPoteHipodromos(crearSiNoExiste) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaPote = ss.getSheetByName("Pote_Hipodromos");
  if (!hojaPote && crearSiNoExiste) {
    hojaPote = ss.insertSheet("Pote_Hipodromos");
    hojaPote.appendRow([
      "Hipodromo", "Pote_Base", "Aporte_Tickets", "Pote_Acumulado",
      "Actualizado", "Base_Sugerida_60", "Ganancia_Admin_Oculta"
    ]);
  }
  return hojaPote;
}

function obtenerHojaHistorialPotes(crearSiNoExiste) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaHist = ss.getSheetByName("Historial_Potes");
  if (!hojaHist && crearSiNoExiste) {
    hojaHist = ss.insertSheet("Historial_Potes");
    hojaHist.appendRow([
      "Fecha", "Hipodromo", "Pote_Base", "Aporte_Tickets",
      "Pote_Acumulado", "Base_Sugerida_60", "Ganancia_Admin_Oculta"
    ]);
  }
  return hojaHist;
}

function leerRegistroPoteHipodromo(hipodromoNombre) {
  var hipoLimpio = String(hipodromoNombre || "La Rinconada").trim() || "La Rinconada";
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaPote = ss.getSheetByName("Pote_Hipodromos");

  var poteBase = 0;
  var aporteTickets = 0;
  var poteAcumulado = 0;
  var baseSugerida60 = 0;
  var gananciaAdminOculta = 0;
  var filaEncontrada = -1;

  if (hojaPote && hojaPote.getLastRow() > 1) {
    var dataPote = hojaPote.getDataRange().getValues();
    for (var i = 1; i < dataPote.length; i++) {
      if (String(dataPote[i][0] || "").trim().toLowerCase() === hipoLimpio.toLowerCase()) {
        filaEncontrada = i + 1;
        if (dataPote[i].length >= 4 && dataPote[i][3] !== "") {
          poteBase = parseFloat(dataPote[i][1]) || 0;
          aporteTickets = parseFloat(dataPote[i][2]) || 0;
          poteAcumulado = parseFloat(dataPote[i][3]);
          if (isNaN(poteAcumulado)) poteAcumulado = poteBase + aporteTickets;
        } else {
          poteAcumulado = parseFloat(dataPote[i][1]) || 0;
        }
        baseSugerida60 = parseFloat(dataPote[i][5]) || 0;
        gananciaAdminOculta = parseFloat(dataPote[i][6]) || 0;
        break;
      }
    }
  }

  if (filaEncontrada === -1) {
    var hojaTickets = ss.getSheetByName("Tickets");
    if (hojaTickets && hojaTickets.getLastRow() > 1) {
      var ticketsData = hojaTickets.getDataRange().getValues();
      for (var t = 1; t < ticketsData.length; t++) {
        var estT = String(ticketsData[t][6] || "").trim().toLowerCase();
        if (estT === "anulado") continue;
        var montoT = parseFloat(ticketsData[t][4]) || MONTO_TICKET_PEGASEIS;
        var hipoT = String(ticketsData[t][11] || "La Rinconada").trim() || "La Rinconada";
        if (hipoT.toLowerCase() === hipoLimpio.toLowerCase()) {
          aporteTickets += montoT * APORTE_POTE_PEGASEIS;
        }
      }
    }
    poteAcumulado = poteBase + aporteTickets;
  }

  return {
    fila: filaEncontrada,
    hipodromo: hipoLimpio,
    poteBase: poteBase,
    aporteTickets: aporteTickets,
    poteAcumulado: poteAcumulado,
    baseSugerida60: baseSugerida60,
    gananciaAdminOculta: gananciaAdminOculta
  };
}

function guardarPoteBaseHipodromo(hipodromoNombre, nuevoPoteBase) {
  var hipoLimpio = String(hipodromoNombre || "La Rinconada").trim() || "La Rinconada";
  var baseNum = parseFloat(nuevoPoteBase);
  if (isNaN(baseNum) || baseNum < 0) baseNum = 0;

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { success: false, message: "El sistema está ocupado. Intente de nuevo." };
  }

  try {
    var infoActual = leerRegistroPoteHipodromo(hipoLimpio);
    var hojaPote = obtenerHojaPoteHipodromos(true);
    var totalAcumulado = baseNum + infoActual.aporteTickets;
    var ahoraStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

    if (infoActual.fila > -1) {
      hojaPote.getRange(infoActual.fila, 1, 1, 7).setValues([[
        hipoLimpio, baseNum, infoActual.aporteTickets, totalAcumulado, ahoraStr,
        infoActual.baseSugerida60, infoActual.gananciaAdminOculta
      ]]);
    } else {
      hojaPote.appendRow([hipoLimpio, baseNum, infoActual.aporteTickets, totalAcumulado, ahoraStr, 0, 0]);
    }

    return {
      success: true,
      message: "Pote base guardado para " + hipoLimpio + ".",
      hipodromo: hipoLimpio,
      poteBase: baseNum,
      aporteTickets: infoActual.aporteTickets,
      poteAcumuladoVivo: totalAcumulado
    };
  } finally {
    lock.releaseLock();
  }
}

function obtenerPoteHipodromo(hipodromoNombre) {
  return leerRegistroPoteHipodromo(hipodromoNombre).poteAcumulado;
}

function acumularPoteHipodromo(hipodromoNombre, aporteNeto) {
  var hipoLimpio = String(hipodromoNombre || "La Rinconada").trim() || "La Rinconada";
  var aporteNum = parseFloat(aporteNeto) || 0;
  var hojaPote = obtenerHojaPoteHipodromos(true);
  var infoActual = leerRegistroPoteHipodromo(hipoLimpio);

  var nuevoAporte = infoActual.aporteTickets + aporteNum;
  var nuevoTotal = infoActual.poteBase + nuevoAporte;
  var ahoraStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

  if (infoActual.fila > -1) {
    hojaPote.getRange(infoActual.fila, 1, 1, 7).setValues([[
      hipoLimpio, infoActual.poteBase, nuevoAporte, nuevoTotal, ahoraStr,
      infoActual.baseSugerida60, infoActual.gananciaAdminOculta
    ]]);
  } else {
    hojaPote.appendRow([hipoLimpio, infoActual.poteBase, nuevoAporte, nuevoTotal, ahoraStr, 0, 0]);
  }

  return nuevoTotal;
}

function guardarRepartoCincoEnPote(hipodromoNombre, poteTotalJornada, baseSugerida60, gananciaAdminOculta) {
  var hipoLimpio = String(hipodromoNombre || "La Rinconada").trim() || "La Rinconada";
  var hojaPote = obtenerHojaPoteHipodromos(true);
  var infoActual = leerRegistroPoteHipodromo(hipoLimpio);
  var ahoraStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  var totalVal = parseFloat(poteTotalJornada) || infoActual.poteAcumulado;

  if (infoActual.fila > -1) {
    hojaPote.getRange(infoActual.fila, 1, 1, 7).setValues([[
      hipoLimpio, infoActual.poteBase, infoActual.aporteTickets, totalVal, ahoraStr,
      baseSugerida60, gananciaAdminOculta
    ]]);
  } else {
    hojaPote.appendRow([
      hipoLimpio, 0, totalVal, totalVal, ahoraStr,
      baseSugerida60, gananciaAdminOculta
    ]);
  }
}

function listarPotesHipodromos() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaPote = ss.getSheetByName("Pote_Hipodromos");
  var hojaTickets = ss.getSheetByName("Tickets");
  var mapa = {};

  if (hojaPote && hojaPote.getLastRow() > 1) {
    var dataPote = hojaPote.getDataRange().getValues();
    for (var i = 1; i < dataPote.length; i++) {
      var hName = String(dataPote[i][0] || "").trim();
      if (!hName) continue;
      var pBase = (dataPote[i].length >= 4 && dataPote[i][3] !== "") ? (parseFloat(dataPote[i][1]) || 0) : 0;
      var pAp = (dataPote[i].length >= 4 && dataPote[i][3] !== "") ? (parseFloat(dataPote[i][2]) || 0) : 0;
      var pAc = (dataPote[i].length >= 4 && dataPote[i][3] !== "") ? (parseFloat(dataPote[i][3]) || (pBase + pAp)) : (parseFloat(dataPote[i][1]) || 0);

      mapa[hName.toLowerCase()] = {
        hipodromo: hName,
        poteBase: pBase,
        aporteTickets: pAp,
        poteAcumuladoVivo: pAc
      };
    }
  }

  if (hojaTickets && hojaTickets.getLastRow() > 1) {
    var dataTk = hojaTickets.getDataRange().getValues();
    for (var t = 1; t < dataTk.length; t++) {
      var estT = String(dataTk[t][6] || "").trim().toLowerCase();
      if (estT === "anulado") continue;
      var hTk = String(dataTk[t][11] || "La Rinconada").trim() || "La Rinconada";
      var key = hTk.toLowerCase();
      var montoT = parseFloat(dataTk[t][4]) || MONTO_TICKET_PEGASEIS;
      var apT = montoT * APORTE_POTE_PEGASEIS;

      if (!mapa[key]) {
        mapa[key] = {
          hipodromo: hTk,
          poteBase: 0,
          aporteTickets: 0,
          poteAcumuladoVivo: 0
        };
      }
      if (mapa[key].aporteTickets === 0 && mapa[key].poteAcumuladoVivo === mapa[key].poteBase) {
        mapa[key].aporteTickets += apT;
        mapa[key].poteAcumuladoVivo = mapa[key].poteBase + mapa[key].aporteTickets;
      }
    }
  }

  return Object.values(mapa);
}

// GENERADOR DINÁMICO DE ENLACES DE ACCESO PARA EL JUGADOR
function generarTokenAccesoJugador(ticketId, referenciaPago) {
  var tokenUnico = "ACCESO-" + Utilities.getUuid().substring(0, 10).toUpperCase();
  var urlBaseWebApp = ScriptApp.getService().getUrl();
  var enlaceUnico = urlBaseWebApp + "?action=verTicket&token=" + tokenUnico + "&ticket=" + ticketId + "&ref=" + encodeURIComponent(referenciaPago);

  return {
    token: tokenUnico,
    enlace: enlaceUnico
  };
}

// Obtener nombre del usuario activo
function obtenerUsuarioLogueadoBackend(nombreUsuario) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetUsr = ss.getSheetByName("Usuarios");
  var dataUsr = sheetUsr.getDataRange().getValues();

  for (var u = 1; u < dataUsr.length; u++) {
    if (String(dataUsr[u][1]).trim() === String(nombreUsuario).trim()) {
      return { success: true, usuario: dataUsr[u][1], rol: dataUsr[u][3] };
    }
  }
  return { success: true, usuario: nombreUsuario || "Taquilla Principal", rol: "Vendedor" };
}

// REGISTRAR MÉTRICAS Y REPORTAR PAGO
function registrarMetrica(params) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { success: false, mensaje: "El sistema está ocupado procesando otra solicitud. Intente de nuevo." };
  }

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Caja_Vendedores");
    if (!sheet) {
      return { success: false, mensaje: "No se encontró la hoja Caja_Vendedores" };
    }

    var taquilla = params.taquilla || "";
    var ventas = parseFloat(params.ventas) || 0;
    var premios = parseFloat(params.premios) || 0;

    var laQueda = ventas - premios;
    var comision = 0;
    var neto = 0;

    if (laQueda < 0) {
      comision = 0;
      neto = laQueda;
    } else {
      comision = laQueda * COMISION_QUEDA;
      neto = laQueda - comision;
    }

    var referencia = params.referencia || "";
    var estatus = params.estatus || "PENDIENTE";

    var data = sheet.getDataRange().getValues();
    var filaEncontrada = -1;

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toLowerCase() === String(taquilla).trim().toLowerCase()) {
        filaEncontrada = i + 1;
        break;
      }
    }

    if (filaEncontrada > -1) {
      sheet.getRange(filaEncontrada, 2, 1, 7).setValues([[
        ventas, premios, laQueda, comision, neto, referencia, estatus
      ]]);
    } else {
      sheet.appendRow([taquilla, ventas, premios, laQueda, comision, neto, referencia, estatus]);
    }

    return { success: true, mensaje: "Métrica y pago reportados correctamente" };
  } catch (error) {
    return { success: false, mensaje: error.toString() };
  } finally {
    lock.releaseLock();
  }
}

// APROBAR PAGO DESDE EL ADMIN
function aprobarPagoMetrica(params) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    return { success: false, mensaje: "Sistema ocupado. Intente de nuevo." };
  }

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Caja_Vendedores");
    if (!sheet) {
      return { success: false, mensaje: "No se encontró la hoja Caja_Vendedores" };
    }

    var taquilla = String(params.taquilla || "").trim().toLowerCase();
    var data = sheet.getDataRange().getValues();
    var cabeceras = data[0];

    var colVendedor = -1;
    var colEstatus = -1;

    for (var j = 0; j < cabeceras.length; j++) {
      var head = String(cabeceras[j]).trim().toLowerCase();
      if (head === "vendedor" || head === "taquilla") colVendedor = j;
      if (head === "estatus" || head === "status") colEstatus = j;
    }

    if (colVendedor === -1) colVendedor = 0;
    if (colEstatus === -1) colEstatus = 7;

    var filaEncontrada = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][colVendedor]).trim().toLowerCase() === taquilla) {
        filaEncontrada = i + 1;
        break;
      }
    }

    if (filaEncontrada > -1) {
      sheet.getRange(filaEncontrada, colEstatus + 1).setValue("VERIFICADO");
      if (params.referencia) {
        sheet.getRange(filaEncontrada, 7).setValue(String(params.referencia).trim());
      }
      return { success: true, mensaje: "¡Pago verificado con éxito!" };
    } else {
      return { success: false, mensaje: "No se encontró la taquilla '" + params.taquilla + "'." };
    }
  } catch (error) {
    return { success: false, mensaje: error.toString() };
  } finally {
    lock.releaseLock();
  }
}

// CONTROLADOR PRINCIPAL doGet
function doGet(e) {
  var params = e && e.parameter ? e.parameter : {};
  var action = params.action;
  var callback = params.callback;
  var resultado = { success: false };

  if (action === "login") {
    resultado = verificarLogin(params.usuario, params.password);
  } else if (action === "getPote") {
    var hipoPote = String(params.hipodromo || "La Rinconada").trim() || "La Rinconada";
    var regPote = leerRegistroPoteHipodromo(hipoPote);
    resultado = {
      success: true,
      hipodromo: regPote.hipodromo,
      poteBase: regPote.poteBase,
      aporteTickets: regPote.aporteTickets,
      poteAcumuladoVivo: regPote.poteAcumulado,
      potesPorHipodromo: listarPotesHipodromos()
    };
  } else if (action === "guardarPote") {
    var hipoSave = String(params.hipodromo || "La Rinconada").trim() || "La Rinconada";
    var resSave = guardarPoteBaseHipodromo(hipoSave, params.poteBase);
    resSave.potesPorHipodromo = listarPotesHipodromos();
    resultado = resSave;
  } else if (action === "obtenerUsuario") {
    resultado = obtenerUsuarioLogueadoBackend(params.usuario);
  } else if (action === "registrarMetrica") {
    resultado = registrarMetrica(params);
  } else if (action === "aprobarPagoMetrica" || action === "aprobarBalance") {
    resultado = aprobarPagoMetrica(params);
  } else if (action === "verTicket") {
    var tokenAcceso = params.token;
    var idBoleto = params.ticket;
    var refPago = params.ref;

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetTickets = ss.getSheetByName("Tickets");
    var dataTickets = sheetTickets.getDataRange().getValues();
    var ticketInfo = null;

    for (var i = 1; i < dataTickets.length; i++) {
      if (String(dataTickets[i][0]).trim() === String(idBoleto).trim()) {
        var hipoTkVer = String(dataTickets[i][11] || "La Rinconada").trim();
        var poteVivoVer = obtenerPoteHipodromo(hipoTkVer);
        var estVer = String(dataTickets[i][6] || "Pendiente").trim();
        var estVerL = estVer.toLowerCase();
        var premioNumVer = estVerL.indexOf("ganad") !== -1 || estVerL === "pagado"
          ? (parseFloat(dataTickets[i][5]) || poteVivoVer)
          : poteVivoVer;

        ticketInfo = {
          ID_Ticket: dataTickets[i][0],
          Vendedor: dataTickets[i][1],
          Jugador: dataTickets[i][2],
          Seleccion6: dataTickets[i][3],
          Monto: dataTickets[i][4],
          PremioPotencial: premioNumVer,
          Estatus: estVer,
          Referencia: dataTickets[i][10] || refPago,
          Hipodromo: hipoTkVer,
          PoteAcumuladoVivo: poteVivoVer
        };
        break;
      }
    }

    if (ticketInfo) {
      resultado = { success: true, mensaje: "Token verificado correctamente.", token: tokenAcceso, data: ticketInfo };
    } else {
      resultado = { success: false, mensaje: "El ticket asociado no fue encontrado." };
    }
  } else if (action === "generarEnlaceToken") {
    var datosGeneracion = generarTokenAccesoJugador(params.ticketId, params.referencia || "");
    resultado = { success: true, token: datosGeneracion.token, enlace: datosGeneracion.enlace };
  } else if (action === "guardarResultados") {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetRes = ss.getSheetByName("Resultados");
    var sheetCar = ss.getSheetByName("Carreras");
    var hipoGuardado = String(params.hipodromo || "La Rinconada").trim() || "La Rinconada";

    if (sheetRes.getLastColumn() < 6) {
      sheetRes.getRange(1, 6).setValue("Hipodromo");
    } else if (!String(sheetRes.getRange(1, 6).getValue() || "").trim()) {
      sheetRes.getRange(1, 6).setValue("Hipodromo");
    }

    var dataCar = sheetCar.getDataRange().getValues();
    var carrerasMap = {};
    for (var r = 1; r < dataCar.length; r++) {
      var hipoCar = String(dataCar[r][4] || "La Rinconada").trim() || "La Rinconada";
      if (hipoCar.toLowerCase() !== hipoGuardado.toLowerCase()) continue;

      var val = String(dataCar[r][0]).trim();
      var numCab = dataCar[r][1];
      var estCab = String(dataCar[r][3]).trim().toLowerCase();

      if (val && numCab !== "" && estCab !== "retirado") {
        if (!carrerasMap[val]) carrerasMap[val] = [];
        carrerasMap[val].push(Number(numCab));
      }
    }

    var ajustesSheet = ss.getSheetByName("Ajustes_Banca");
    var ajustesData = ajustesSheet ? ajustesSheet.getDataRange().getValues() : [];
    var reglasPuestos = [];

    for (var a = 1; a < ajustesData.length; a++) {
      var minInc = parseInt(ajustesData[a][1]);
      var maxInc = parseInt(ajustesData[a][2]);
      var puestosOt = parseInt(ajustesData[a][3]);
      if (!isNaN(minInc) && !isNaN(maxInc) && !isNaN(puestosOt)) {
        reglasPuestos.push({ min: minInc, max: maxInc, puestos: puestosOt });
      }
    }

    var puestosValidaCalc = {};
    for (var vKey in carrerasMap) {
      var totalInscritos = carrerasMap[vKey].length;
      var puestosAsignados = 1;

      if (reglasPuestos.length > 0) {
        for (var rp = 0; rp < reglasPuestos.length; rp++) {
          if (totalInscritos >= reglasPuestos[rp].min && totalInscritos <= reglasPuestos[rp].max) {
            puestosAsignados = reglasPuestos[rp].puestos;
            break;
          }
        }
      } else {
        puestosAsignados = totalInscritos >= 12 ? 3 : (totalInscritos >= 10 ? 2 : 1);
      }
      puestosValidaCalc[vKey] = puestosAsignados;
    }

    var v1Data = params.v1 ? params.v1.split(",") : [];
    var v2Data = params.v2 ? params.v2.split(",") : [];
    var v3Data = params.v3 ? params.v3.split(",") : [];
    var v4Data = params.v4 ? params.v4.split(",") : [];
    var v5Data = params.v5 ? params.v5.split(",") : [];
    var v6Data = params.v6 ? params.v6.split(",") : [];

    var matrizResultados = [
      ["Valida 1", v1Data[0] || "", v1Data[1] || "", v1Data[2] || "", v1Data[0] ? (params.p1 || puestosValidaCalc["Valida 1"] || 1) : "", hipoGuardado],
      ["Valida 2", v2Data[0] || "", v2Data[1] || "", v2Data[2] || "", v2Data[0] ? (params.p2 || puestosValidaCalc["Valida 2"] || 1) : "", hipoGuardado],
      ["Valida 3", v3Data[0] || "", v3Data[1] || "", v3Data[2] || "", v3Data[0] ? (params.p3 || puestosValidaCalc["Valida 3"] || 1) : "", hipoGuardado],
      ["Valida 4", v4Data[0] || "", v4Data[1] || "", v4Data[2] || "", v4Data[0] ? (params.p4 || puestosValidaCalc["Valida 4"] || 1) : "", hipoGuardado],
      ["Valida 5", v5Data[0] || "", v5Data[1] || "", v5Data[2] || "", v5Data[0] ? (params.p5 || puestosValidaCalc["Valida 5"] || 1) : "", hipoGuardado],
      ["Valida 6", v6Data[0] || "", v6Data[1] || "", v6Data[2] || "", v6Data[0] ? (params.p6 || puestosValidaCalc["Valida 6"] || 1) : "", hipoGuardado]
    ];

    var dataResExistente = sheetRes.getDataRange().getValues();
    var filasOtrasSedes = [];
    for (var rx = 1; rx < dataResExistente.length; rx++) {
      var valExistente = String(dataResExistente[rx][0] || "").trim();
      var hipoExistente = String(dataResExistente[rx][5] || "").trim();
      if (!valExistente && !dataResExistente[rx][1]) continue;

      var hipoEfectivo = hipoExistente || "La Rinconada";
      if (hipoEfectivo.toLowerCase() !== hipoGuardado.toLowerCase()) {
        filasOtrasSedes.push([
          valExistente,
          dataResExistente[rx][1] || "",
          dataResExistente[rx][2] || "",
          dataResExistente[rx][3] || "",
          dataResExistente[rx][4] || "",
          hipoEfectivo
        ]);
      }
    }

    var filasFinales = filasOtrasSedes.concat(matrizResultados);
    if (sheetRes.getLastRow() > 1) {
      sheetRes.getRange(2, 1, sheetRes.getLastRow() - 1, Math.max(6, sheetRes.getLastColumn())).clearContent();
    }
    sheetRes.getRange(2, 1, filasFinales.length, 6).setValues(filasFinales);

    procesarResultadosYCalcularGanadores();
    resultado = { success: true, message: "¡Resultados de " + hipoGuardado + " guardados y estados actualizados!" };
  } else if (action === "guardarCarrera") {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetCar = ss.getSheetByName("Carreras");
    var dataCar = sheetCar.getDataRange().getValues();
    var filaDestino = -1;

    for (var i = 1; i < dataCar.length; i++) {
      if (String(dataCar[i][0]).trim() === String(params.valida).trim() && (!dataCar[i][1] || dataCar[i][1] === "")) {
        filaDestino = i + 1;
        break;
      }
    }
    if (filaDestino === -1) filaDestino = dataCar.length + 1;

    sheetCar.getRange(filaDestino, 1, 1, 9).setValues([[
      params.valida, params.numero, params.ejemplar, params.estado || "CORRIO",
      params.hipodromo || "", params.fecha || "", params.hora || "", params.distancia || "", params.reunion || ""
    ]]);
    resultado = { success: true, message: "¡Ejemplar registrado con éxito!" };
  } else if (action === "retirarEjemplar") {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetCar = ss.getSheetByName("Carreras");
    var dataCar = sheetCar.getDataRange().getValues();
    var encontrado = false;
    var hipoRet = String(params.hipodromo || "").trim().toLowerCase();

    for (var j = 1; j < dataCar.length; j++) {
      var hipoFilaRet = String(dataCar[j][4] || "").trim().toLowerCase();
      var coincideHipo = !hipoRet || !hipoFilaRet || hipoFilaRet === hipoRet;
      if (coincideHipo && String(dataCar[j][0]).trim() === String(params.carrera).trim() && String(dataCar[j][1]).trim() === String(params.numero).trim()) {
        sheetCar.getRange(j + 1, 4).setValue("Retirado");
        encontrado = true;
        break;
      }
    }
    resultado = encontrado ? { success: true, message: "¡Ejemplar retirado!" } : { success: false, message: "Ejemplar no encontrado." };
  } else if (action === "pagarTicket" || action === "marcarPagado") {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetTickets = ss.getSheetByName("Tickets");
    var dataTickets = sheetTickets.getDataRange().getValues();
    var codigoTicket = String(params.idTicket || params.codigo || "").trim();
    var referencia = String(params.referencia || "").trim();
    var encontrado = false;

    for (var t = 1; t < dataTickets.length; t++) {
      if (String(dataTickets[t][0]).trim() === codigoTicket) {
        var estTicketActual = String(dataTickets[t][6]).trim().toLowerCase();
        if (estTicketActual.indexOf("ganad") !== -1) {
          sheetTickets.getRange(t + 1, 7).setValue("Pagado");
          sheetTickets.getRange(t + 1, 11).setValue(referencia);
          encontrado = true;
          break;
        } else {
          return ContentService.createTextOutput(JSON.stringify({ success: false, message: "El ticket no está en estatus Ganador o ya fue pagado." })).setMimeType(ContentService.MimeType.JSON);
        }
      }
    }
    if (encontrado) {
      recalcularCajasVendedores();
      resultado = { success: true, message: "¡Ticket pagado y caja actualizada!" };
    } else {
      resultado = { success: false, message: "No se encontró el ticket." };
    }
  } else if (action === "getTickets") {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Tickets");
    var lastRow = sheet.getLastRow();
    var listTickets = [];
    var potesCache = {};

    if (lastRow > 1) {
      var startRow = Math.max(2, lastRow - 300);
      var numRows = lastRow - startRow + 1;
      var dataTickets = sheet.getRange(startRow, 1, numRows, sheet.getLastColumn()).getValues();

      for (var t = 0; t < dataTickets.length; t++) {
        var row = dataTickets[t];
        if (row[0] || row[1]) {
          var hipoTk = String(row[11] || "La Rinconada").trim();
          if (potesCache[hipoTk] === undefined) {
            potesCache[hipoTk] = obtenerPoteHipodromo(hipoTk);
          }

          var poteHip = potesCache[hipoTk];
          var estTk = String(row[6] || "Pendiente").trim();
          var estLower = estTk.toLowerCase();
          var premioAsignadoFila = parseFloat(row[5]);
          var esGanador = (estLower.indexOf("ganad") !== -1 || estLower === "pagado");
          var montoPremioMostrar = (esGanador && !isNaN(premioAsignadoFila) && premioAsignadoFila > 0)
            ? premioAsignadoFila
            : poteHip;

          var premioTexto = esGanador
            ? "Bs " + montoPremioMostrar.toLocaleString('es-VE', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) +
              (estLower.indexOf("5") !== -1 ? " (Premio 5/6 - 30%)" : " (Pote 6/6)")
            : "Pote: Bs " + poteHip.toLocaleString('es-VE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

          listTickets.push({
            ID_Ticket: row[0],
            Vendedor: row[1],
            Jugador: row[2],
            Seleccion6: row[3],
            Monto: row[4] || MONTO_TICKET_PEGASEIS,
            PremioPotencial: premioTexto,
            MontoPremio: montoPremioMostrar,
            Estatus: estTk,
            Banco_PagoMovil: row[7],
            Telefono_PagoMovil: row[8],
            Cedula_PagoMovil: row[9],
            Referencia_PagoMovil: row[10] || "",
            Hipodromo: hipoTk,
            PoteAcumuladoVivo: poteHip
          });
        }
      }
    }
    resultado = { success: true, data: listTickets.reverse(), potesPorHipodromo: listarPotesHipodromos() };
  } else if (action === "registrarTicketControlado") {
    var hipoSolicitado = String(params.hipodromo || "La Rinconada").trim();
    var chequeoHora = validarHoraCierreApuestas(hipoSolicitado);
    if (!chequeoHora.permitido) {
      return ContentService.createTextOutput(JSON.stringify({ success: false, mensaje: chequeoHora.mensaje })).setMimeType(ContentService.MimeType.JSON);
    }

    var montoReg = parseFloat(params.monto) || MONTO_TICKET_PEGASEIS;
    if (montoReg <= 0) {
      return ContentService.createTextOutput(JSON.stringify({ success: false, mensaje: "Monto inválido." })).setMimeType(ContentService.MimeType.JSON);
    }

    var combinacionJugada = String(params.combinacion || "").trim();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaTickets = ss.getSheetByName("Tickets");

    var ticketId = "TICK-" + Utilities.getUuid().substring(0, 6).toUpperCase();
    var estadoPago = params.pagado === "true" ? "Pagado" : "Pendiente";
    var referenciaPago = params.referencia || "";

    var aportePoteNuevo = montoReg * APORTE_POTE_PEGASEIS;
    var poteVivoActualizado = acumularPoteHipodromo(hipoSolicitado, aportePoteNuevo);

    hojaTickets.appendRow([
      ticketId, params.vendedorId, params.jugador || "", combinacionJugada,
      montoReg, poteVivoActualizado, estadoPago, params.banco || "",
      params.telefono || "", params.cedulaPago || params.cedula || "", referenciaPago, hipoSolicitado
    ]);

    var datosToken = generarTokenAccesoJugador(ticketId, referenciaPago);
    recalcularCajasVendedores();

    resultado = {
      success: true,
      ticketId: ticketId,
      tokenAcceso: datosToken.token,
      enlaceAcceso: datosToken.enlace,
      poteAcumuladoVivo: poteVivoActualizado,
      mensaje: "Boleto registrado con éxito."
    };
  } else if (action === "reiniciarJornada") {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var zonaHoraria = Session.getScriptTimeZone();
    var fechaCorta = Utilities.formatDate(new Date(), zonaHoraria, "yyyy-MM-dd");

    var sheetCarreras = ss.getSheetByName("Carreras");
    var sheetTickets = ss.getSheetByName("Tickets");
    var sheetCaja = ss.getSheetByName("Caja_Vendedores");
    var sheetMetricas = ss.getSheetByName("Historial_Metricas");
    var sheetResultados = ss.getSheetByName("Resultados");
    var sheetPotes = obtenerHojaPoteHipodromos(false);
    var sheetHistPotes = obtenerHojaHistorialPotes(true);

    var potesActuales = listarPotesHipodromos();
    for (var pIdx = 0; pIdx < potesActuales.length; pIdx++) {
      var itemPote = potesActuales[pIdx];
      if (itemPote && itemPote.hipodromo) {
        var regDet = leerRegistroPoteHipodromo(itemPote.hipodromo);
        sheetHistPotes.appendRow([
          fechaCorta,
          itemPote.hipodromo,
          itemPote.poteBase || 0,
          itemPote.aporteTickets || 0,
          itemPote.poteAcumuladoVivo || 0,
          regDet.baseSugerida60 || 0,
          regDet.gananciaAdminOculta || 0
        ]);
      }
    }

    if (sheetCaja && sheetCaja.getLastRow() > 1) {
      var dataCajaHist = sheetCaja.getDataRange().getValues();
      for (var cIdx = 1; cIdx < dataCajaHist.length; cIdx++) {
        var taquillaVal = dataCajaHist[cIdx][0];
        if (taquillaVal) {
          sheetMetricas.appendRow([
            fechaCorta, taquillaVal, dataCajaHist[cIdx][1] || 0, dataCajaHist[cIdx][2] || 0,
            dataCajaHist[cIdx][3] || 0, dataCajaHist[cIdx][4] || 0, dataCajaHist[cIdx][5] || 0,
            dataCajaHist[cIdx][6] || "", dataCajaHist[cIdx][7] || "Cerrado"
          ]);
        }
      }
    }

    if (sheetCarreras && sheetCarreras.getLastRow() > 1) sheetCarreras.getRange(2, 1, sheetCarreras.getLastRow() - 1, sheetCarreras.getLastColumn()).clearContent();
    if (sheetTickets && sheetTickets.getLastRow() > 1) sheetTickets.getRange(2, 1, sheetTickets.getLastRow() - 1, sheetTickets.getLastColumn()).clearContent();
    if (sheetCaja && sheetCaja.getLastRow() > 1) sheetCaja.getRange(2, 1, sheetCaja.getLastRow() - 1, sheetCaja.getLastColumn()).clearContent();
    if (sheetResultados && sheetResultados.getLastRow() > 1) sheetResultados.getRange(2, 1, sheetResultados.getLastRow() - 1, sheetResultados.getLastColumn()).clearContent();
    if (sheetPotes && sheetPotes.getLastRow() > 1) sheetPotes.getRange(2, 1, sheetPotes.getLastRow() - 1, sheetPotes.getLastColumn()).clearContent();

    resultado = { success: true, message: "¡Jornada reiniciada, potes respaldados en Historial_Potes y métricas archivadas!" };
  } else if (action === "getMetricas") {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetMetricas = ss.getSheetByName("Historial_Metricas");
    var sheetCaja = ss.getSheetByName("Caja_Vendedores");
    var listMetricas = [];
    var zonaHoraria = Session.getScriptTimeZone();
    var hoyStr = Utilities.formatDate(new Date(), zonaHoraria, "dd/MM/yyyy");

    var globalTotalVentas = 0;
    var globalTotalPremios = 0;
    var globalComisiones = 0;
    var globalGananciaNeta = 0;

    if (sheetMetricas) {
      globalTotalVentas = parseFloat(sheetMetricas.getRange("K2").getValue()) || 0;
      globalTotalPremios = parseFloat(sheetMetricas.getRange("L2").getValue()) || 0;
      globalComisiones = parseFloat(sheetMetricas.getRange("M2").getValue()) || 0;
      globalGananciaNeta = parseFloat(sheetMetricas.getRange("N2").getValue()) || 0;
    }

    function formatearAVisualRobusto(fechaRaw) {
      if (!fechaRaw) return hoyStr;
      if (fechaRaw instanceof Date) return Utilities.formatDate(fechaRaw, zonaHoraria, "dd/MM/yyyy");
      var fStr = String(fechaRaw).trim();
      if (!fStr || fStr.toLowerCase() === "n/d") return hoyStr;
      if (fStr.indexOf('T') !== -1) fStr = fStr.split('T')[0];
      if (fStr.indexOf('-') !== -1) {
        var p = fStr.split('-');
        if (p.length === 3) {
          if (p[0].length === 4) return p[2] + "/" + p[1] + "/" + p[0];
          else if (p[2].length === 4) return p[0] + "/" + p[1] + "/" + p[2];
        }
      }
      return fStr;
    }

    if (sheetMetricas && sheetMetricas.getLastRow() > 1) {
      var dataMet = sheetMetricas.getDataRange().getValues();
      for (var mIdx = 1; mIdx < dataMet.length; mIdx++) {
        if (dataMet[mIdx][0] || dataMet[mIdx][1]) {
          var valVentas = parseFloat(dataMet[mIdx][2]) || 0;
          var valPremios = parseFloat(dataMet[mIdx][3]) || 0;
          var valQueda = parseFloat(dataMet[mIdx][4]) || 0;
          var valComision = parseFloat(dataMet[mIdx][5]) || 0;
          var valNeto = parseFloat(dataMet[mIdx][6]) || 0;

          listMetricas.push({
            fecha: formatearAVisualRobusto(dataMet[mIdx][0]),
            taquilla: dataMet[mIdx][1], vendedor: dataMet[mIdx][1],
            ventas: valVentas, total_ventas: valVentas,
            premios: valPremios, total_premios: valPremios,
            laQueda: valQueda, la_queda: valQueda,
            comision: valComision, neto: valNeto, neto_sistema: valNeto,
            referencia: dataMet[mIdx][7] || "", estatus: dataMet[mIdx][8] || "Cerrado"
          });
        }
      }
    }

    if (sheetCaja && sheetCaja.getLastRow() > 1) {
      var dataCaja = sheetCaja.getDataRange().getValues();
      for (var cIdx = 1; cIdx < dataCaja.length; cIdx++) {
        if (dataCaja[cIdx][0]) {
          var valVentasV = parseFloat(dataCaja[cIdx][1]) || 0;
          var valPremiosV = parseFloat(dataCaja[cIdx][2]) || 0;
          var valQuedaV = parseFloat(dataCaja[cIdx][3]) || 0;
          var valComisionV = parseFloat(dataCaja[cIdx][4]) || 0;
          var valNetoV = parseFloat(dataCaja[cIdx][5]) || 0;

          listMetricas.push({
            fecha: hoyStr,
            taquilla: dataCaja[cIdx][0], vendedor: dataCaja[cIdx][0],
            ventas: valVentasV, total_ventas: valVentasV,
            premios: valPremiosV, total_premios: valPremiosV,
            laQueda: valQuedaV, la_queda: valQuedaV,
            comision: valComisionV, neto: valNetoV, neto_sistema: valNetoV,
            referencia: dataCaja[cIdx][6] || "", estatus: dataCaja[cIdx][7] || "PENDIENTE"
          });
        }
      }
    }

    resultado = {
      success: true,
      data: listMetricas,
      global: {
        totalVentas: globalTotalVentas,
        totalPremios: globalTotalPremios,
        comisiones: globalComisiones,
        gananciaNeta: globalGananciaNeta
      }
    };
  } else if (action === "getUsuarios") {
    var dataUsr = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Usuarios").getDataRange().getValues();
    var listUsuarios = [];
    for (var u = 1; u < dataUsr.length; u++) {
      if (dataUsr[u][1]) {
        listUsuarios.push({ id: dataUsr[u][0], usuario: dataUsr[u][1], password: dataUsr[u][2], rol: dataUsr[u][3], estado: dataUsr[u][5] || "Activo" });
      }
    }
    resultado = { success: true, data: listUsuarios };
  } else if (action === "guardarUsuario") {
    var sheetUsr = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Usuarios");
    var dataUsr = sheetUsr.getDataRange().getValues();
    var encontradaFila = -1;
    for (var f = 1; f < dataUsr.length; f++) {
      if (String(dataUsr[f][0]).trim() === String(params.editId).trim()) {
        encontradaFila = f + 1;
        break;
      }
    }
    if (encontradaFila !== -1) {
      sheetUsr.getRange(encontradaFila, 2, 1, 4).setValues([[params.usuario, params.password, params.rol, params.estado || "Activo"]]);
      resultado = { success: true, message: "¡Usuario actualizado!" };
    } else {
      sheetUsr.appendRow(["MAFRAS-" + String(dataUsr.length).padStart(2, '0'), params.usuario, params.password, params.rol, "", params.estado || "Activo"]);
      resultado = { success: true, message: "¡Usuario creado!" };
    }
  } else if (action === "cambiarEstadoUsuario") {
    var sheetUsr = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Usuarios");
    var dataUsr = sheetUsr.getDataRange().getValues();
    var encontrado = false;
    for (var e = 1; e < dataUsr.length; e++) {
      if (String(dataUsr[e][0]).trim() === String(params.id).trim()) {
        sheetUsr.getRange(e + 1, 6).setValue(params.estado);
        encontrado = true;
        break;
      }
    }
    resultado = encontrado ? { success: true, message: "¡Estatus actualizado!" } : { success: false, message: "Usuario no encontrado." };
  } else if (action === "getCarreras") {
    var dataCar = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Carreras").getDataRange().getValues();
    var listCarreras = [];
    var zonaHorariaCar = Session.getScriptTimeZone();
    for (var k = 1; k < dataCar.length; k++) {
      if (dataCar[k][0] || dataCar[k][1]) {
        var fechaRaw = dataCar[k][5];
        var fechaStr = "";
        if (fechaRaw instanceof Date) {
          fechaStr = Utilities.formatDate(fechaRaw, zonaHorariaCar, "yyyy-MM-dd");
        } else {
          var fVal = String(fechaRaw || "").trim();
          if (fVal.indexOf('T') !== -1) fVal = fVal.split('T')[0];
          fechaStr = fVal;
        }

        listCarreras.push({
          carrera: dataCar[k][0], numero: dataCar[k][1], ejemplar: dataCar[k][2],
          estado: dataCar[k][3], hipodromo: dataCar[k][4], fecha: fechaStr,
          hora: String(dataCar[k][6] || ""), distancia: dataCar[k][7], reunion: String(dataCar[k][8] || "")
        });
      }
    }
    resultado = { success: true, data: listCarreras };
  } else if (action === "getResultados") {
    var dataRes = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Resultados").getDataRange().getValues();
    var hipoFiltroRes = String(params.hipodromo || "").trim().toLowerCase();
    var listRes = [];
    for (var r = 1; r < dataRes.length; r++) {
      if (dataRes[r][0]) {
        var hipoFilaRes = String(dataRes[r][5] || "La Rinconada").trim() || "La Rinconada";
        if (hipoFiltroRes && hipoFilaRes.toLowerCase() !== hipoFiltroRes) continue;
        listRes.push({
          Valida: dataRes[r][0],
          CaballoGanador: dataRes[r][1],
          '2do lugar': dataRes[r][2],
          '3er lugar': dataRes[r][3],
          puestosValidos: dataRes[r][4] || "",
          Hipodromo: hipoFilaRes
        });
      }
    }
    resultado = { success: true, data: listRes };
  } else if (action === "getCajas") {
    recalcularCajasVendedores();
    var dataCaja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Caja_Vendedores").getDataRange().getValues();
    var listCajas = [];
    for (var m = 1; m < dataCaja.length; m++) {
      if (dataCaja[m][0]) {
        listCajas.push({
          taquilla: dataCaja[m][0], ventas: dataCaja[m][1], premios: dataCaja[m][2],
          laQueda: dataCaja[m][3], comision: dataCaja[m][4], neto: dataCaja[m][5],
          referencia: dataCaja[m][6] || "", estatus: dataCaja[m][7] || "PENDIENTE"
        });
      }
    }
    resultado = { success: true, data: listCajas };
  } else {
    resultado = { status: "API Activa y sincronizada" };
  }

  var jsonString = JSON.stringify(resultado);
  if (callback) {
    jsonString = callback + "(" + jsonString + ");";
    return ContentService.createTextOutput(jsonString).setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(jsonString).setMimeType(ContentService.MimeType.JSON);
}

function verificarLogin(usuario, password) {
  var data = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Usuarios").getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][1]).trim() === String(usuario).trim() && String(data[i][2]).trim() === String(password).trim()) {
      if (String(data[i][5] || "Activo").trim().toLowerCase() === "suspendido") {
        return { success: false, message: "Su cuenta se encuentra suspendida." };
      }
      return { success: true, rol: data[i][3], usuario: data[i][1] };
    }
  }
  return { success: false, message: "Usuario o contraseña incorrectos." };
}

// =========================================================================
// EVALUACIÓN CARRERA A CARRERA + REGLA 6 ACIERTOS (100%) / 5 ACIERTOS (30% SIN 6)
// =========================================================================
function procesarResultadosYCalcularGanadores() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetResultados = ss.getSheetByName("Resultados");
  var sheetTickets = ss.getSheetByName("Tickets");
  var sheetCarreras = ss.getSheetByName("Carreras");

  if (!sheetResultados || !sheetTickets || !sheetCarreras) return;

  var resultadosData = sheetResultados.getDataRange().getValues();
  var ticketsData = sheetTickets.getDataRange().getValues();
  var carrerasData = sheetCarreras.getDataRange().getValues();

  var mapaResultadosPorHipo = {};
  var carrerasOficialesPorHipo = {};

  for (var r = 1; r < resultadosData.length; r++) {
    if (resultadosData[r][0]) {
      var hipoRes = (String(resultadosData[r][5] || "La Rinconada").trim() || "La Rinconada").toLowerCase();
      if (!mapaResultadosPorHipo[hipoRes]) mapaResultadosPorHipo[hipoRes] = {};
      if (!carrerasOficialesPorHipo[hipoRes]) carrerasOficialesPorHipo[hipoRes] = {};

      var nombreValida = String(resultadosData[r][0]).trim();
      var match = nombreValida.match(/(\d+)/);
      if (match) {
        var idx = parseInt(match[1], 10);
        if (idx >= 1 && idx <= 6) {
          var c1 = String(resultadosData[r][1] || "").trim();
          var c2 = String(resultadosData[r][2] || "").trim();
          var c3 = String(resultadosData[r][3] || "").trim();
          var puestosValidos = parseInt(resultadosData[r][4] || '1', 10) || 1;

          var ganadoresArr = [c1, c2, c3].filter(function(c) { return c !== ""; });
          if (ganadoresArr.length > 0) {
            mapaResultadosPorHipo[hipoRes][idx] = {
              ganadores: ganadoresArr,
              puestos: puestosValidos
            };
            carrerasOficialesPorHipo[hipoRes][idx] = true;
          } else {
            carrerasOficialesPorHipo[hipoRes][idx] = false;
          }
        }
      }
    }
  }

  var caballosRetiradosPorHipo = {};
  var caballosActivosPorHipo = {};
  for (var c = 1; c < carrerasData.length; c++) {
    var hipoCar = (String(carrerasData[c][4] || "La Rinconada").trim() || "La Rinconada").toLowerCase();
    var valCar = String(carrerasData[c][0]).trim();
    var matchV = valCar.match(/(\d+)/);
    var numCar = parseInt(carrerasData[c][1], 10);
    var estCar = String(carrerasData[c][3]).trim().toLowerCase();

    if (matchV && !isNaN(numCar)) {
      var idxVal = parseInt(matchV[1], 10);
      if (!caballosRetiradosPorHipo[hipoCar]) caballosRetiradosPorHipo[hipoCar] = {};
      if (!caballosActivosPorHipo[hipoCar]) caballosActivosPorHipo[hipoCar] = {};

      if (estCar === "retirado") {
        if (!caballosRetiradosPorHipo[hipoCar][idxVal]) caballosRetiradosPorHipo[hipoCar][idxVal] = {};
        caballosRetiradosPorHipo[hipoCar][idxVal][numCar] = true;
      } else {
        if (!caballosActivosPorHipo[hipoCar][idxVal]) caballosActivosPorHipo[hipoCar][idxVal] = [];
        caballosActivosPorHipo[hipoCar][idxVal].push(numCar);
      }
    }
  }

  for (var c = 1; c < carrerasData.length; c++) {
    var hipoCarFila = (String(carrerasData[c][4] || "La Rinconada").trim() || "La Rinconada").toLowerCase();
    var valCarFila = String(carrerasData[c][0]).trim();
    var matchCar = valCarFila.match(/(\d+)/);
    if (matchCar) {
      var idxValFila = parseInt(matchCar[1], 10);
      var resHipoMap = mapaResultadosPorHipo[hipoCarFila] || {};
      var resultadoInfoFila = resHipoMap[idxValFila];
      var tieneGanadorReal = resultadoInfoFila && resultadoInfoFila.ganadores && resultadoInfoFila.ganadores.length > 0;
      var ganadoresVal = tieneGanadorReal ? resultadoInfoFila.ganadores : [];
      var puestosValidosFila = tieneGanadorReal ? resultadoInfoFila.puestos : 1;

      var estCarFila = String(carrerasData[c][3]).trim().toLowerCase();
      if (estCarFila !== "retirado") {
        var numCarreraStr = String(carrerasData[c][1]).trim();
        if (tieneGanadorReal) {
          var ganadoresPremiados = ganadoresVal.slice(0, puestosValidosFila);
          var esGanadorPuesto = ganadoresPremiados.indexOf(numCarreraStr) !== -1;
          sheetCarreras.getRange(c + 1, 4).setValue(esGanadorPuesto ? "GANO" : "CORRIO");
        } else {
          sheetCarreras.getRange(c + 1, 4).setValue("PENDIENTE");
        }
      }
    }
  }

  function resolverArrastreValida(hipoLower, validaIdx, numJugado) {
    if (isNaN(numJugado)) return "";
    var efectivoNum = numJugado;
    var maxIter = 30;
    var maxValidaNum = 14;

    var retVal = (caballosRetiradosPorHipo[hipoLower] && caballosRetiradosPorHipo[hipoLower][validaIdx]) || {};
    var activos = (caballosActivosPorHipo[hipoLower] && caballosActivosPorHipo[hipoLower][validaIdx]) || [];
    var retiradosObj = Object.keys(retVal).map(Number);
    var allNums = activos.concat(retiradosObj);
    if (allNums.length > 0) maxValidaNum = Math.max.apply(null, allNums);

    while (maxIter > 0 && retVal[efectivoNum]) {
      efectivoNum++;
      if (efectivoNum > maxValidaNum) {
        efectivoNum = 1;
      }
      maxIter--;
    }
    return String(efectivoNum);
  }

  function parsearCandidatosPorValida(seleccionStr) {
    var mapa = { 1: [], 2: [], 3: [], 4: [], 5: [], 6: [] };
    var str = String(seleccionStr || "").trim();
    if (!str) return mapa;

    if (str.indexOf(")") !== -1 && str.indexOf("|") !== -1) {
      var bloques = str.split("|");
      bloques.forEach(function(b) {
        var partes = b.split(")");
        if (partes.length === 2) {
          var vIdx = parseInt(partes[0].trim(), 10);
          if (vIdx >= 1 && vIdx <= 6) {
            mapa[vIdx] = partes[1].split("-").map(function(x) { return parseInt(x.trim(), 10); }).filter(function(n) { return !isNaN(n); });
          }
        }
      });
    } else {
      var simples = str.split("-").map(function(x) { return parseInt(x.trim(), 10); }).filter(function(n) { return !isNaN(n); });
      for (var i = 0; i < Math.min(6, simples.length); i++) {
        mapa[i + 1] = [simples[i]];
      }
    }
    return mapa;
  }

  var evaluaciones = [];
  var ganadores6PorHipo = {};
  var ganadores5PorHipo = {};

  for (var t = 1; t < ticketsData.length; t++) {
    var estatusActual = String(ticketsData[t][6] || "").trim().toLowerCase();
    var hipoTk = String(ticketsData[t][11] || "La Rinconada").trim() || "La Rinconada";
    var hipoKey = hipoTk.toLowerCase();

    if (estatusActual === "pagado" || estatusActual === "anulado") {
      evaluaciones.push({ fila: t + 1, saltar: true, hipoKey: hipoKey });
      continue;
    }

    var seleccionStr = String(ticketsData[t][3] || "").trim();
    if (!seleccionStr) {
      evaluaciones.push({ fila: t + 1, saltar: true, hipoKey: hipoKey });
      continue;
    }

    var resMapTk = mapaResultadosPorHipo[hipoKey] || {};
    var corridasMapTk = carrerasOficialesPorHipo[hipoKey] || {};

    var candidatosPorValida = parsearCandidatosPorValida(seleccionStr);
    var fallosAcumulados = 0;
    var aciertosEnCorridas = 0;
    var validasCorridasCount = 0;

    for (var validaIdx = 1; validaIdx <= 6; validaIdx++) {
      if (!corridasMapTk[validaIdx] || !resMapTk[validaIdx]) continue;
      validasCorridasCount++;

      var elegidos = candidatosPorValida[validaIdx] || [];
      var resultadoInfo = resMapTk[validaIdx];
      var ganadoresValidos = resultadoInfo.ganadores.slice(0, resultadoInfo.puestos);

      var acertoEnEstaValida = false;
      for (var eIdx = 0; eIdx < elegidos.length; eIdx++) {
        var cabEfectivo = resolverArrastreValida(hipoKey, validaIdx, elegidos[eIdx]);
        if (ganadoresValidos.indexOf(cabEfectivo) !== -1) {
          acertoEnEstaValida = true;
          break;
        }
      }

      if (acertoEnEstaValida) {
        aciertosEnCorridas++;
      } else {
        fallosAcumulados++;
      }
    }

    var todasLasSeisOficiales = (validasCorridasCount === 6);
    var eliminadoCarreraACarrera = (fallosAcumulados >= 2);
    var esSeis = (!eliminadoCarreraACarrera && todasLasSeisOficiales && aciertosEnCorridas === 6);
    var esCinco = (!eliminadoCarreraACarrera && todasLasSeisOficiales && aciertosEnCorridas === 5);

    if (esSeis) {
      if (!ganadores6PorHipo[hipoKey]) ganadores6PorHipo[hipoKey] = [];
      ganadores6PorHipo[hipoKey].push(t + 1);
    } else if (esCinco) {
      if (!ganadores5PorHipo[hipoKey]) ganadores5PorHipo[hipoKey] = [];
      ganadores5PorHipo[hipoKey].push(t + 1);
    }

    evaluaciones.push({
      fila: t + 1,
      saltar: false,
      hipoTk: hipoTk,
      hipoKey: hipoKey,
      eliminado: eliminadoCarreraACarrera,
      todasOficiales: todasLasSeisOficiales,
      esSeis: esSeis,
      esCinco: esCinco
    });
  }

  var potesProcesados = {};

  for (var evIdx = 0; evIdx < evaluaciones.length; evIdx++) {
    var ev = evaluaciones[evIdx];
    if (ev.saltar) continue;

    var hKey = ev.hipoKey;
    var hNom = ev.hipoTk;
    var cant6 = (ganadores6PorHipo[hKey] && ganadores6PorHipo[hKey].length) || 0;
    var cant5 = (ganadores5PorHipo[hKey] && ganadores5PorHipo[hKey].length) || 0;
    var poteVivoHipo = obtenerPoteHipodromo(hNom);

    if (!potesProcesados[hKey]) {
      potesProcesados[hKey] = true;
      if (ev.todasOficiales && cant6 === 0 && cant5 > 0) {
        var fondoCinco = poteVivoHipo * PORCENTAJE_PREMIO_CINCO;
        var remanenteTrasCinco = poteVivoHipo - fondoCinco;
        var baseSugerida60 = remanenteTrasCinco * PORCENTAJE_BASE_SIGUIENTE_REMANENTE;
        var gananciaAdminOculta = remanenteTrasCinco - baseSugerida60;
        guardarRepartoCincoEnPote(hNom, poteVivoHipo, baseSugerida60, gananciaAdminOculta);
      }
    }

    var celdaEstatus = sheetTickets.getRange(ev.fila, 7);
    var celdaPremio = sheetTickets.getRange(ev.fila, 6);

    if (ev.eliminado) {
      celdaEstatus.setValue("Perdedor");
      celdaPremio.setValue(0);
    } else if (ev.esSeis) {
      celdaEstatus.setValue("Ganador");
      celdaPremio.setValue(cant6 > 0 ? (poteVivoHipo / cant6) : poteVivoHipo);
    } else if (ev.todasOficiales && cant6 === 0 && ev.esCinco && cant5 > 0) {
      var fondoCincoTicket = poteVivoHipo * PORCENTAJE_PREMIO_CINCO;
      celdaEstatus.setValue("Ganador (5/6)");
      celdaPremio.setValue(fondoCincoTicket / cant5);
    } else if (ev.todasOficiales) {
      celdaEstatus.setValue("Perdedor");
      celdaPremio.setValue(0);
    } else {
      celdaEstatus.setValue("Pendiente");
      celdaPremio.setValue(poteVivoHipo);
    }
  }

  recalcularCajasVendedores();
}

function recalcularCajasVendedores() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetTickets = ss.getSheetByName("Tickets");
  var sheetCaja = ss.getSheetByName("Caja_Vendedores");

  if (!sheetTickets || !sheetCaja) return;

  var ticketsData = sheetTickets.getDataRange().getValues();
  var cajaData = sheetCaja.getDataRange().getValues();

  var estadosPrevios = {};
  for (var c = 1; c < cajaData.length; c++) {
    var taqKey = String(cajaData[c][0]).trim().toLowerCase();
    if (taqKey) {
      estadosPrevios[taqKey] = {
        premiosReportados: parseFloat(cajaData[c][2]) || 0,
        referencia: cajaData[c][6] || "",
        estatus: cajaData[c][7] || "PENDIENTE"
      };
    }
  }

  if (cajaData.length > 1) {
    sheetCaja.getRange(2, 1, cajaData.length - 1, sheetCaja.getLastColumn()).clearContent();
  }

  if (ticketsData.length <= 1) return;

  var resumenVendedores = {};
  for (var i = 1; i < ticketsData.length; i++) {
    var vendedor = ticketsData[i][1];
    var estLower = String(ticketsData[i][6]).trim().toLowerCase();
    if (estLower === "anulado") continue;

    var montoVenta = parseFloat(ticketsData[i][4]) || MONTO_TICKET_PEGASEIS;
    if (!vendedor) continue;

    if (!resumenVendedores[vendedor]) {
      resumenVendedores[vendedor] = { ventas: 0, premiosPagados: 0 };
    }
    resumenVendedores[vendedor].ventas += montoVenta;
  }

  var filasAEscribir = [];
  for (var v in resumenVendedores) {
    var totalVentas = resumenVendedores[v].ventas;
    var vKeyNormalized = String(v).trim().toLowerCase();
    var totalPremios = (estadosPrevios[vKeyNormalized] && estadosPrevios[vKeyNormalized].premiosReportados)
      ? estadosPrevios[vKeyNormalized].premiosReportados
      : 0;

    var laQueda = totalVentas - totalPremios;
    var comision = 0;
    var netoEntregar = 0;

    if (laQueda < 0) {
      comision = 0;
      netoEntregar = laQueda;
    } else {
      comision = laQueda * COMISION_QUEDA;
      netoEntregar = laQueda - comision;
    }

    var refAnterior = (estadosPrevios[vKeyNormalized] && estadosPrevios[vKeyNormalized].referencia) ? estadosPrevios[vKeyNormalized].referencia : "";
    var estAnterior = (estadosPrevios[vKeyNormalized] && estadosPrevios[vKeyNormalized].estatus) ? estadosPrevios[vKeyNormalized].estatus : "PENDIENTE";

    filasAEscribir.push([v, totalVentas, totalPremios, laQueda, comision, netoEntregar, refAnterior, estAnterior]);
  }

  if (filasAEscribir.length > 0) {
    sheetCaja.getRange(2, 1, filasAEscribir.length, filasAEscribir[0].length).setValues(filasAEscribir);
  }
}