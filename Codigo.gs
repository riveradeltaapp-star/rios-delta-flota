/**
 * SISTEMA DE TRAZABILIDAD FLUVIAL Y TERRESTRE
 * Riveras del Delta C.A. - Backend Google Apps Script (Free Tier)
 * ShalomJair Engineering System - Ing. Jairo Carreño
 */

const APP_CONFIG = {
  EMPRESA: 'RIVERAS DEL DELTA C.A.',
  COLOR_PRIMARIO: '#E85D04',
  COLOR_OSCURO: '#022326',
  COLOR_FONDO: '#F4F6F6',
  CARPETA_EVIDENCIAS: 'Evidencias_Riveras_Delta'
};

function inicializarBaseDeDatos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const esquema = [
    {
      nombre: 'Servicios_Viajes',
      headers: [
        'Folio', 'Fecha_Hora_Servidor', 'ONG', 'Modalidad',
        'Unidad_o_Lancha', 'Matricula_Lancha', 'Modelo_Vehiculo', 'Placa_Vehiculo',
        'Responsable_Chofer_Logista', 'Cedula', 'Telefono',
        'Origen', 'Destino', 'Pax_o_Carga',
        'GPS_Salida', 'Hora_Llegada', 'GPS_Llegada', 'Estado', 'Novedad_Obs',
        'Evidencias_Drive',
        'Monto_USD', 'Tasa_BCV', 'Total_Bs'
      ],
      ejemplo: [
        'RD-2026-0001', new Date(), 'UNICEF', 'FLUVIAL',
        'Lancha RD-01', 'AJZL-001', '', '',
        'Carlos Pérez', 'V-14.000.001', '0414-0000000',
        'Tucupita (Muelle)', 'Pedernales', '6 pax + insumos médicos',
        '9.0600,-62.0500', '', '', 'EN_RUTA', 'Sin novedad', '',
        0, 0, 0
      ]
    },
    {
      nombre: 'ONGs',
      headers: ['ONG_ID', 'Nombre_Organizacion', 'Codigo_Proyecto', 'Estado'],
      datos: [
        ['ONG-01', 'UNICEF', 'UNI-DELTA', 'ACTIVO'],
        ['ONG-02', 'IMC', 'IMC-DELTA', 'ACTIVO'],
        ['ONG-03', 'FEDERACIÓN LUTERANA', 'FL-DELTA', 'ACTIVO'],
        ['ONG-04', 'WORLD VISION', 'WV-DELTA', 'ACTIVO']
      ]
    },
    {
      nombre: 'Unidades',
      headers: ['Unidad_ID', 'Tipo', 'Nombre_Placa_Matricula', 'Capacidad', 'Estado'],
      datos: [
        ['U-01', 'FLUVIAL', 'Lancha RD-01 (Mat. AJZL-001)', '12 Pax', 'DISPONIBLE'],
        ['U-02', 'FLUVIAL', 'Lancha RD-02 (Mat. AJZL-002)', '8 Pax', 'DISPONIBLE'],
        ['U-03', 'TERRESTRE', 'Toyota Land Cruiser 4x4', '5 Pax', 'DISPONIBLE'],
        ['U-04', 'TERRESTRE', 'Hilux Doble Cabina', '4 Pax + Carga', 'DISPONIBLE']
      ]
    },
    {
      nombre: 'Config_Tasas',
      headers: ['Fecha_Hora', 'Tasa_BCV', 'Fuente'],
      ejemplo: [new Date(), 0, 'INICIALIZACION']
    },
    {
      nombre: 'Bitacora_Audit',
      headers: ['Timestamp', 'Folio', 'Accion', 'Detalle'],
      ejemplo: [new Date(), 'SISTEMA', 'INICIALIZACION', 'Base de datos creada para Riveras del Delta C.A.']
    }
  ];

  esquema.forEach(item => {
    let sheet = ss.getSheetByName(item.nombre);
    if (!sheet) {
      sheet = ss.insertSheet(item.nombre);
    } else {
      sheet.clear();
    }

    sheet.getRange(1, 1, 1, item.headers.length).setValues([item.headers]);
    sheet.getRange(1, 1, 1, item.headers.length)
      .setBackground(APP_CONFIG.COLOR_OSCURO)
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');

    sheet.setFrozenRows(1);

    if (item.ejemplo) sheet.appendRow(item.ejemplo);
    if (item.datos) sheet.getRange(2, 1, item.datos.length, item.headers.length).setValues(item.datos);
    sheet.autoResizeColumns(1, item.headers.length);
  });

  const hoja1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (hoja1 && ss.getSheets().length > 1) {
    ss.deleteSheet(hoja1);
  }

  obtenerOrCrearCarpetaEvidencias('GENERAL');
}

function asegurarColumnasFinancieras(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const requeridas = ['Matricula_Lancha', 'Monto_USD', 'Tasa_BCV', 'Total_Bs'];
  let colActual = headers.length;
  requeridas.forEach(col => {
    if (headers.indexOf(col) === -1) {
      colActual++;
      sheet.getRange(1, colActual).setValue(col);
    }
  });
}

function obtenerTasaBCV(forzarManual) {
  const cache = CacheService.getScriptCache();
  if (!forzarManual) {
    const cached = cache.get('TASA_BCV_ACTUAL');
    if (cached) return JSON.parse(cached);
  }

  let tasa = null;
  let fuente = 'MANUAL / RESPALDO';
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'America/Caracas';
  const fechaHora = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy hh:mm a');

  try {
    const resp = UrlFetchApp.fetch('https://ve.dolarapi.com/v1/dolares/oficial', { muteHttpExceptions: true });
    if (resp.getResponseCode() === 200) {
      const data = JSON.parse(resp.getContentText());
      if (data && data.promedio && !isNaN(Number(data.promedio)) && Number(data.promedio) > 0) {
        tasa = Number(Number(data.promedio).toFixed(4));
        fuente = 'BCV OFICIAL (AUTO)';
      }
    }
  } catch (e) {
    // Respaldo en Config_Tasas
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let hojaTasa = ss.getSheetByName('Config_Tasas');
  if (!hojaTasa) {
    hojaTasa = ss.insertSheet('Config_Tasas');
    hojaTasa.appendRow(['Fecha_Hora', 'Tasa_BCV', 'Fuente']);
  }

  if (tasa !== null) {
    hojaTasa.appendRow([fechaHora, tasa, fuente]);
  } else {
    const lastRow = hojaTasa.getLastRow();
    if (lastRow >= 2) {
      tasa = Number(hojaTasa.getRange(lastRow, 2).getValue()) || 0;
      fuente = String(hojaTasa.getRange(lastRow, 3).getValue()) + ' (RESPALDO)';
    } else {
      tasa = 0;
      fuente = 'PENDIENTE DE INGRESO MANUAL';
    }
  }

  const resultado = { ok: true, tasa: tasa, fuente: fuente, fecha: fechaHora };
  cache.put('TASA_BCV_ACTUAL', JSON.stringify(resultado), 7200);
  return resultado;
}

function guardarTasaManualBCV(nuevaTasa) {
  const num = Number(nuevaTasa);
  if (!num || num <= 0) return { ok: false, mensaje: 'Ingrese una tasa válida mayor a 0.' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let hojaTasa = ss.getSheetByName('Config_Tasas');
  if (!hojaTasa) {
    hojaTasa = ss.insertSheet('Config_Tasas');
    hojaTasa.appendRow(['Fecha_Hora', 'Tasa_BCV', 'Fuente']);
  }

  const tz = ss.getSpreadsheetTimeZone() || 'America/Caracas';
  const fechaHora = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy hh:mm a');
  const tasaRedondeada = Number(num.toFixed(4));
  hojaTasa.appendRow([fechaHora, tasaRedondeada, 'MANUAL (ADMIN)']);

  const resultado = { ok: true, tasa: tasaRedondeada, fuente: 'MANUAL (ADMIN)', fecha: fechaHora };
  CacheService.getScriptCache().put('TASA_BCV_ACTUAL', JSON.stringify(resultado), 7200);

  const audit = ss.getSheetByName('Bitacora_Audit');
  if (audit) {
    audit.appendRow([new Date(), 'CONFIG', 'ACTUALIZAR_TASA', `Tasa BCV fijada manualmente: ${tasaRedondeada} Bs/USD (${fechaHora})`]);
  }
  return resultado;
}

function obtenerOrCrearCarpetaEvidencias(ongNombre) {
  const raizIter = DriveApp.getFoldersByName(APP_CONFIG.CARPETA_EVIDENCIAS);
  const raiz = raizIter.hasNext() ? raizIter.next() : DriveApp.createFolder(APP_CONFIG.CARPETA_EVIDENCIAS);

  const subNombre = String(ongNombre || 'GENERAL').replace(/[\\/:*?"<>|]/g, '_').trim() || 'GENERAL';
  const subIter = raiz.getFoldersByName(subNombre);
  return subIter.hasNext() ? subIter.next() : raiz.createFolder(subNombre);
}

function guardarEvidenciasEnDrive(folio, ongNombre, archivos, contexto) {
  if (!archivos || !archivos.length) return [];
  const carpeta = obtenerOrCrearCarpetaEvidencias(ongNombre);
  const enlaces = [];

  archivos.forEach((arc, idx) => {
    const bytes = Utilities.base64Decode(arc.base64);
    const mime = arc.mimeType || 'application/octet-stream';
    const ext = (arc.nombre || `evidencia_${idx + 1}`).split('.').pop();
    const prefijo = mime.startsWith('video/') ? 'VIDEO' : 'FOTO';
    const nombreFinal = `${folio}_${contexto}_${prefijo}_${idx + 1}.${ext}`;
    const blob = Utilities.newBlob(bytes, mime, nombreFinal);
    const file = carpeta.createFile(blob);
    enlaces.push(file.getUrl());
  });

  return enlaces;
}

function extraerDriveFileId_(url) {
  const txt = String(url || '').trim();
  if (!txt) return '';
  const m1 = txt.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (m1 && m1[1]) return m1[1];
  const m2 = txt.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (m2 && m2[1]) return m2[1];
  return '';
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Riveras del Delta C.A. | Control de Flota')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function obtenerCatalogos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ongsSheet = ss.getSheetByName('ONGs');
  const ongs = ongsSheet
    ? ongsSheet.getDataRange().getValues().slice(1).map(r => String(r[1] || '').trim()).filter(Boolean)
    : [];

  const unidadesSheet = ss.getSheetByName('Unidades');
  const unidades = unidadesSheet
    ? unidadesSheet.getDataRange().getValues().slice(1).map(r => ({
        tipo: String(r[1] || '').trim(),
        nombre: String(r[2] || '').trim()
      })).filter(u => u.nombre)
    : [];

  return { ongs, unidades };
}

function asegurarONGEnCatalogo(nombreOng) {
  const limpio = String(nombreOng || '').trim();
  if (!limpio) return '';

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('ONGs');
  if (!sheet) return limpio;

  const data = sheet.getDataRange().getValues();
  const existe = data.slice(1).some(r => String(r[1] || '').trim().toLowerCase() === limpio.toLowerCase());
  if (!existe) {
    const nextIdx = data.length;
    const id = 'ONG-' + String(nextIdx).padStart(2, '0');
    const codigo = limpio.replace(/[^A-Za-z0-9]/g, '').toUpperCase().slice(0, 8) || 'OTRO';
    sheet.appendRow([id, limpio, codigo, 'ACTIVO']);
  }
  return limpio;
}

function registrarViaje(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Servicios_Viajes');
  const audit = ss.getSheetByName('Bitacora_Audit');
  asegurarColumnasFinancieras(sheet);

  const ongFinal = payload.ong === 'OTROS'
    ? asegurarONGEnCatalogo(payload.ongOtra)
    : asegurarONGEnCatalogo(payload.ong);

  const esTerrestre = payload.modalidad === 'TERRESTRE';
  const nombreLancha = !esTerrestre ? String(payload.nombreLancha || '').trim() : '';
  const matriculaLancha = !esTerrestre ? String(payload.matriculaLancha || '').trim().toUpperCase() : '';
  const modeloVehiculo = esTerrestre ? String(payload.modeloVehiculo || '').trim() : '';
  const placaVehiculo = esTerrestre ? String(payload.placaVehiculo || '').trim().toUpperCase() : '';
  const responsable = esTerrestre
    ? String(payload.choferTerrestre || '').trim()
    : String(payload.nombreLogista || '').trim();
  const cedula = !esTerrestre ? String(payload.cedulaLogista || '').trim().toUpperCase() : '';
  const telefono = String(payload.telefono || '').trim();

  const montoUsd = Number(payload.montoUsd) || 0;
  let tasaBcv = Number(payload.tasaBcv) || 0;
  if (!tasaBcv) {
    const infoTasa = obtenerTasaBCV(false);
    tasaBcv = Number(infoTasa.tasa) || 0;
  }

  const totalBs = Number((montoUsd * tasaBcv).toFixed(2));

  const nextNum = sheet.getLastRow();
  const folio = 'RD-' + new Date().getFullYear() + '-' + String(nextNum).padStart(4, '0');
  const ahora = new Date();

  const links = guardarEvidenciasEnDrive(folio, ongFinal, payload.evidencias || [], 'SALIDA');
  const linksTexto = links.join(' | ');

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const mapaValores = {
    'Folio': folio,
    'Fecha_Hora_Servidor': ahora,
    'ONG': ongFinal || 'NO ESPECIFICADA',
    'Modalidad': payload.modalidad,
    'Unidad_o_Lancha': nombreLancha,
    'Matricula_Lancha': matriculaLancha,
    'Modelo_Vehiculo': modeloVehiculo,
    'Placa_Vehiculo': placaVehiculo,
    'Responsable_Chofer_Logista': responsable,
    'Cedula': cedula,
    'Telefono': telefono,
    'Origen': payload.origen,
    'Destino': payload.destino,
    'Pax_o_Carga': payload.paxCarga,
    'GPS_Salida': payload.gps || 'GPS no compartido',
    'Hora_Llegada': '',
    'GPS_Llegada': '',
    'Estado': 'EN_RUTA',
    'Novedad_Obs': payload.novedad || 'Sin novedad',
    'Evidencias_Drive': linksTexto,
    'Monto_USD': montoUsd,
    'Tasa_BCV': tasaBcv,
    'Total_Bs': totalBs
  };
  const fila = headers.map(h => (h in mapaValores ? mapaValores[h] : ''));

  sheet.appendRow(fila);
  if (audit) {
    audit.appendRow([
      ahora,
      folio,
      'REGISTRO_SALIDA',
      `ONG: ${ongFinal} | ${payload.modalidad} | Unidad: ${nombreLancha || modeloVehiculo} | Mat./Placa: ${matriculaLancha || placaVehiculo || 'N/A'} | Destino: ${payload.destino} | Resp: ${responsable} | USD: ${montoUsd.toFixed(2)} | Tasa: ${tasaBcv.toFixed(4)} | Total Bs: ${totalBs.toFixed(2)} | Evidencias: ${links.length}`
    ]);
  }

  return { ok: true, folio: folio, hora: ahora.toLocaleString('es-VE'), evidenciasSubidas: links.length };
}

function obtenerResumenYActivos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Servicios_Viajes');
  if (!sheet || sheet.getLastRow() < 2) {
    return { enRutaCount: 0, completadosCount: 0, activos: [] };
  }

  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idxFolio = headers.indexOf('Folio');
  const idxOng = headers.indexOf('ONG');
  const idxMod = headers.indexOf('Modalidad');
  const idxUnidad = headers.indexOf('Unidad_o_Lancha');
  const idxMatricula = headers.indexOf('Matricula_Lancha');
  const idxModelo = headers.indexOf('Modelo_Vehiculo');
  const idxPlaca = headers.indexOf('Placa_Vehiculo');
  const idxResp = headers.indexOf('Responsable_Chofer_Logista');
  const idxDestino = headers.indexOf('Destino');
  const idxEstado = headers.indexOf('Estado');

  let enRutaCount = 0;
  let completadosCount = 0;
  const activos = [];

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    const estado = String(r[idxEstado] || '').trim().toUpperCase();
    const mod = String(r[idxMod] || '').trim().toUpperCase();
    if (estado === 'EN_RUTA') {
      enRutaCount++;
      activos.push({
        folio: String(r[idxFolio] || ''),
        ong: String(r[idxOng] || ''),
        modalidad: mod,
        unidad: String(r[idxUnidad] || r[idxModelo] || ''),
        placa: mod === 'TERRESTRE'
          ? String(r[idxPlaca] || '')
          : (idxMatricula >= 0 ? String(r[idxMatricula] || '') : ''),
        responsable: String(r[idxResp] || ''),
        destino: String(r[idxDestino] || '')
      });
    } else if (estado === 'COMPLETADO' || estado === 'INCIDENCIA') {
      completadosCount++;
    }
  }

  return { enRutaCount, completadosCount, activos: activos.reverse() };
}

function cerrarViaje(payload) {
  const folioBuscado = String(payload.folio || '').trim().toUpperCase();
  if (!folioBuscado) return { ok: false, mensaje: 'Indique un folio válido.' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Servicios_Viajes');
  const audit = ss.getSheetByName('Bitacora_Audit');
  const values = sheet.getDataRange().getValues();
  const headers = values[0];

  const idxFolio = headers.indexOf('Folio');
  const idxOng = headers.indexOf('ONG');
  const idxHoraLlegada = headers.indexOf('Hora_Llegada');
  const idxGpsLlegada = headers.indexOf('GPS_Llegada');
  const idxEstado = headers.indexOf('Estado');
  const idxObs = headers.indexOf('Novedad_Obs');
  const idxEvid = headers.indexOf('Evidencias_Drive');

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idxFolio] || '').trim().toUpperCase() === folioBuscado) {
      const filaSheet = i + 1;
      const ahora = new Date();
      const ongNombre = String(values[i][idxOng] || 'GENERAL');
      const nuevoEstado = payload.estado === 'INCIDENCIA' ? 'INCIDENCIA' : 'COMPLETADO';

      const obsPrevia = String(values[i][idxObs] || '').trim();
      const obsCierre = String(payload.obsCierre || '').trim();
      const obsFinal = obsCierre
        ? (obsPrevia && obsPrevia !== 'Sin novedad' ? `${obsPrevia} | Cierre: ${obsCierre}` : `Cierre: ${obsCierre}`)
        : obsPrevia;

      const linksNuevos = guardarEvidenciasEnDrive(folioBuscado, ongNombre, payload.evidencias || [], 'CIERRE');
      const evidPrevia = idxEvid >= 0 ? String(values[i][idxEvid] || '').trim() : '';
      const evidFinal = [evidPrevia, ...linksNuevos].filter(Boolean).join(' | ');

      sheet.getRange(filaSheet, idxHoraLlegada + 1).setValue(ahora);
      sheet.getRange(filaSheet, idxGpsLlegada + 1).setValue(payload.gps || 'GPS no compartido');
      sheet.getRange(filaSheet, idxEstado + 1).setValue(nuevoEstado);
      sheet.getRange(filaSheet, idxObs + 1).setValue(obsFinal);
      if (idxEvid >= 0) sheet.getRange(filaSheet, idxEvid + 1).setValue(evidFinal);

      if (audit) {
        audit.appendRow([
          ahora,
          folioBuscado,
          'CIERRE_VIAJE',
          `Estado: ${nuevoEstado} | GPS: ${payload.gps || 'N/A'} | Evidencias cierre: ${linksNuevos.length}`
        ]);
      }

      return { ok: true, folio: folioBuscado, estado: nuevoEstado, hora: ahora.toLocaleString('es-VE'), evidenciasSubidas: linksNuevos.length };
    }
  }

  return { ok: false, mensaje: `No se encontró el folio ${folioBuscado}.` };
}

function eliminarViajePorFolio(folioBuscado, borrarArchivosDrive) {
  const folio = String(folioBuscado || '').trim().toUpperCase();
  if (!folio) return { ok: false, mensaje: 'Indique un folio válido para eliminar.' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Servicios_Viajes');
  const audit = ss.getSheetByName('Bitacora_Audit');
  if (!sheet || sheet.getLastRow() < 2) {
    return { ok: false, mensaje: 'No hay registros en Servicios_Viajes.' };
  }

  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const idxFolio = headers.indexOf('Folio');
  const idxOng = headers.indexOf('ONG');
  const idxEvid = headers.indexOf('Evidencias_Drive');
  const idxMontoUsd = headers.indexOf('Monto_USD');
  const idxTotalBs = headers.indexOf('Total_Bs');

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idxFolio] || '').trim().toUpperCase() === folio) {
      const filaSheet = i + 1;
      const ong = String(values[i][idxOng] || 'GENERAL');
      const montoUsd = idxMontoUsd >= 0 ? (Number(values[i][idxMontoUsd]) || 0) : 0;
      const totalBs = idxTotalBs >= 0 ? (Number(values[i][idxTotalBs]) || 0) : 0;
      const rawEvid = idxEvid >= 0 ? String(values[i][idxEvid] || '') : '';

      let archivosEliminados = 0;
      let erroresDrive = 0;

      if (borrarArchivosDrive && rawEvid) {
        const urls = rawEvid.split('|').map(u => u.trim()).filter(Boolean);
        urls.forEach(u => {
          const fileId = extraerDriveFileId_(u);
          if (!fileId) return;
          try {
            DriveApp.getFileById(fileId).setTrashed(true);
            archivosEliminados++;
          } catch (e) {
            erroresDrive++;
          }
        });
      }

      sheet.deleteRow(filaSheet);

      if (audit) {
        audit.appendRow([
          new Date(),
          folio,
          'ELIMINAR_REGISTRO',
          `ONG: ${ong} | USD: ${montoUsd.toFixed(2)} | Bs: ${totalBs.toFixed(2)} | Drive papelera: ${archivosEliminados} (errores: ${erroresDrive})`
        ]);
      }

      return {
        ok: true,
        folio,
        archivosEliminados,
        erroresDrive,
        mensaje: `Folio ${folio} eliminado. Evidencias enviadas a papelera Drive: ${archivosEliminados}.`
      };
    }
  }

  return { ok: false, mensaje: `No se encontró el folio ${folio}.` };
}

function obtenerReporteONG(mesYYYYMM, ongFiltro) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Servicios_Viajes');
  if (!sheet || sheet.getLastRow() < 2) {
    return { total: 0, fluvial: 0, terrestre: 0, diasActivos: 0, totalUsd: 0, totalBs: 0, filas: [] };
  }

  const values = sheet.getDataRange().getValues();
  const headers = values[0];

  const idxFolio = headers.indexOf('Folio');
  const idxFecha = headers.indexOf('Fecha_Hora_Servidor');
  const idxOng = headers.indexOf('ONG');
  const idxMod = headers.indexOf('Modalidad');
  const idxUnidad = headers.indexOf('Unidad_o_Lancha');
  const idxMatricula = headers.indexOf('Matricula_Lancha');
  const idxModelo = headers.indexOf('Modelo_Vehiculo');
  const idxPlaca = headers.indexOf('Placa_Vehiculo');
  const idxResp = headers.indexOf('Responsable_Chofer_Logista');
  const idxCedula = headers.indexOf('Cedula');
  const idxTel = headers.indexOf('Telefono');
  const idxOrigen = headers.indexOf('Origen');
  const idxDestino = headers.indexOf('Destino');
  const idxPax = headers.indexOf('Pax_o_Carga');
  const idxEstado = headers.indexOf('Estado');
  const idxEvid = headers.indexOf('Evidencias_Drive');
  const idxMontoUsd = headers.indexOf('Monto_USD');
  const idxTasa = headers.indexOf('Tasa_BCV');
  const idxTotalBs = headers.indexOf('Total_Bs');

  const tz = ss.getSpreadsheetTimeZone() || 'America/Caracas';
  const diasSet = new Set();
  let fluvial = 0;
  let terrestre = 0;
  let totalUsd = 0;
  let totalBs = 0;
  const filas = [];

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    const fechaRaw = r[idxFecha];
    const fechaObj = fechaRaw instanceof Date ? fechaRaw : new Date(fechaRaw);
    const esFechaValida = !isNaN(fechaObj.getTime());

    const ym = esFechaValida ? Utilities.formatDate(fechaObj, tz, 'yyyy-MM') : '';
    const fechaStr = esFechaValida ? Utilities.formatDate(fechaObj, tz, 'dd/MM/yyyy HH:mm') : String(fechaRaw || '');
    const diaKey = esFechaValida ? Utilities.formatDate(fechaObj, tz, 'yyyy-MM-dd') : '';

    const ong = String(r[idxOng] || '').trim();
    const mod = String(r[idxMod] || '').trim().toUpperCase();

    if (mesYYYYMM && ym !== mesYYYYMM) continue;
    if (ongFiltro && ongFiltro !== 'TODAS' && ong.toLowerCase() !== String(ongFiltro).toLowerCase()) continue;

    if (diaKey) diasSet.add(diaKey);
    if (mod === 'FLUVIAL') fluvial++;
    if (mod === 'TERRESTRE') terrestre++;

    const montoUsd = idxMontoUsd >= 0 ? (Number(r[idxMontoUsd]) || 0) : 0;
    const tasa = idxTasa >= 0 ? (Number(r[idxTasa]) || 0) : 0;
    const tBs = idxTotalBs >= 0 && r[idxTotalBs] !== '' ? (Number(r[idxTotalBs]) || 0) : Number((montoUsd * tasa).toFixed(2));

    totalUsd += montoUsd;
    totalBs += tBs;

    const origenTxt = String(r[idxOrigen] || '').trim();
    const destinoTxt = String(r[idxDestino] || '').trim();
    const matriculaTxt = idxMatricula >= 0 ? String(r[idxMatricula] || '').trim() : '';

    filas.push({
      folio: String(r[idxFolio] || ''),
      fecha: fechaStr,
      ong,
      modalidad: mod,
      unidad: mod === 'TERRESTRE'
        ? `${r[idxModelo] || ''} (${r[idxPlaca] || 'S/P'})`.trim()
        : `${r[idxUnidad] || ''}${matriculaTxt ? ' · Mat. ' + matriculaTxt : ''}`.trim(),
      responsable: String(r[idxResp] || ''),
      cedula: String(r[idxCedula] || ''),
      telefono: String(r[idxTel] || ''),
      origen: origenTxt,
      destino: destinoTxt,
      ruta: `${origenTxt} → ${destinoTxt}`,
      pax: String(r[idxPax] || ''),
      estado: String(r[idxEstado] || ''),
      evidencias: idxEvid >= 0 ? String(r[idxEvid] || '') : '',
      montoUsd,
      tasaBcv: tasa,
      totalBs: tBs
    });
  }

  return {
    total: filas.length,
    fluvial,
    terrestre,
    diasActivos: diasSet.size,
    totalUsd: Number(totalUsd.toFixed(2)),
    totalBs: Number(totalBs.toFixed(2)),
    filas
  };
}