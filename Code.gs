const SHEET_ID = "1fL20SF-hwnCfX-tILrLAczjR4xAeBz0-A_UFzekbE94";
const SHEET_NAME = "hoja 1";

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile("index")
    .setTitle("Monitoreo de Edificio AFEC")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    throw new Error('No existe la hoja "' + SHEET_NAME + '". Revisa el nombre exacto de la pestana.');
  }

  return sheet;
}

function obtenerDatosEdificio() {
  const datos = obtenerDatos();
  const edificio = {};

  datos.forEach(function(d) {
    const departamento = String(d.departamento || d.numero || "").trim();
    if (!departamento) return;

    edificio[departamento] = {
      numero: d.numero,
      departamento: departamento,
      inquilino: d.inquilino,
      whatsapp: d.whatsapp,
      alquiler: d.alquiler,
      mantenimiento: d.mantenimiento,
      limpieza: d.limpieza,
      seguridad: d.seguridad,
      agua: d.agua,
      electricidad: d.electricidad,
      totalMora: d.total,
      montoRecibido: d.montoRecibido,
      diferencia: Math.max(d.diferencia, 0),
      estadoSheet: normalizarEstado(d.estado, d.diferencia),
      qr: d.qr
    };
  });

  return edificio;
}

function obtenerDatos() {
  const sheet = getSheet();
  const valores = sheet.getDataRange().getValues();

  if (valores.length <= 1) return [];

  return valores.slice(1).map(function(fila) {
    return {
      numero: fila[0] || "",
      departamento: fila[1] || "",
      inquilino: fila[2] || "",
      carnet: fila[3] || "",
      whatsapp: fila[4] || "",
      alquiler: numeroSeguro(fila[5]),
      mantenimiento: numeroSeguro(fila[6]),
      limpieza: numeroSeguro(fila[7]),
      seguridad: numeroSeguro(fila[8]),
      agua: numeroSeguro(fila[9]),
      electricidad: numeroSeguro(fila[10]),
      total: numeroSeguro(fila[11]),
      baucher: fila[12] || "",
      montoRecibido: numeroSeguro(fila[13]),
      diferencia: numeroSeguro(fila[14]),
      estado: fila[15] || "",
      urlWap: fila[16] || "",
      qr: fila[17] || ""
    };
  });
}

function numeroSeguro(valor) {
  if (typeof valor === "number") return valor;
  const limpio = String(valor || "").replace(/\./g, "").replace(",", ".");
  return Number(limpio) || 0;
}

function normalizarEstado(estado, diferencia) {
  const texto = String(estado || "").trim().toLowerCase();

  if (texto === "libre") return "Libre";
  if (texto === "al dia" || texto === "al día" || texto === "pagado") return "Al dia";
  if (texto === "con deuda" || texto === "monto pendiente" || texto === "pago enviado") return "Con deuda";

  return Number(diferencia || 0) <= 0 ? "Al dia" : "Con deuda";
}

function registrarPago(departamento, monto, baucher) {
  try {
    const sheet = getSheet();
    const datos = sheet.getDataRange().getValues();
    const montoNuevo = numeroSeguro(monto);

    if (montoNuevo <= 0) {
      return {
        success: false,
        message: "El monto debe ser mayor a 0"
      };
    }

    for (let i = 1; i < datos.length; i++) {
      if (coincideDepartamento(datos[i], departamento)) {
        const total = numeroSeguro(datos[i][11]);
        const recibidoAnterior = numeroSeguro(datos[i][13]);
        const recibidoNuevo = recibidoAnterior + montoNuevo;
        const diferencia = Math.max(total - recibidoNuevo, 0);
        const estado = diferencia <= 0 ? "Al dia" : "Monto pendiente";

        sheet.getRange(i + 1, 13).setValue(baucher || "");
        sheet.getRange(i + 1, 14).setValue(recibidoNuevo);
        sheet.getRange(i + 1, 15).setValue(diferencia);
        sheet.getRange(i + 1, 16).setValue(estado);

        return {
          success: true,
          message: "Pago registrado correctamente"
        };
      }
    }

    return {
      success: false,
      message: "Departamento no encontrado"
    };
  } catch (error) {
    return {
      success: false,
      message: error.message || error.toString()
    };
  }
}

function coincideDepartamento(fila, departamento) {
  const buscado = String(departamento).trim();
  const numero = String(fila[0] || "").trim();
  const depto = String(fila[1] || "").trim();

  return buscado === numero || buscado === depto;
}

function pruebaConexion() {
  Logger.log(JSON.stringify(obtenerDatosEdificio(), null, 2));
}

function verHojas() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  ss.getSheets().forEach(function(hoja) {
    Logger.log(hoja.getName());
  });
}
