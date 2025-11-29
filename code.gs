/**
 * ==========================================
 * SISTEMA DE GESTIÓN DE CITAS - FINAL
 * ==========================================
 */

const CONFIG = {
  SHEET_NAME: "Registros",
  ADMIN_EMAIL: "pandicorniaxneo@gmail.com", 
  FECHA_APERTURA: "2025-11-28T20:30:00", // Formato ISO
  
  // AFOROS REALES (Sin trucos)
  LIMITES: {
    "C.S. SAN FERNANDO": 18,
    "C.S. 09 DE OCTUBRE": 17, 
    "C.S. JOSÉ OLAYA": 3,
    "C.S. CENTRO AMÉRICA": 2,
    "P.S. BELLAVISTA DE YARINACOCHA": 2,
    "C.S. HÚSARES DEL PERÚ": 6,
    "P.S. SHIRAMBARI": 10,
    "C.S. TÚPAC AMARU": 3,
    "P.S. SAN PABLO DE TUSHMO": 1,
    "C.S. MENTAL BENA MANATÍ": 5,
    "C.S. MENTAL MAYUSHIN": 2
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Seleccion de sedes - Facultad de Enfermeria')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function obtenerDatosIniciales() {
  const conteos = obtenerConteosActuales();
  const sedesDisponibles = [];
  
  const ahora = new Date();
  const apertura = new Date(CONFIG.FECHA_APERTURA);
  const sistemaAbierto = ahora >= apertura;
  const tiempoRestante = apertura.getTime() - ahora.getTime();

  for (const [sede, limiteTotal] of Object.entries(CONFIG.LIMITES)) {
    const ocupados = conteos[sede] || 0;
    const restantes = limiteTotal - ocupados;
    
    sedesDisponibles.push({
      nombre: sede,
      restantes: restantes > 0 ? restantes : 0,
      limite: limiteTotal,
      estado: restantes > 0 ? 'DISPONIBLE' : 'AGOTADO'
    });
  }

  return { 
    sedes: sedesDisponibles,
    abierto: sistemaAbierto,
    tiempoRestante: tiempoRestante 
  };
}

function procesarReserva(sedeSeleccionada, nombreUsuario, emailManual) {
  // LockService evita que dos personas tomen el mismo cupo al mismo milisegundo
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return { exito: false, mensaje: "Servidor ocupado. Intente de nuevo en 5 segundos." }; }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
    
    // Usamos estrictamente el email que el usuario escribió
    let email = emailManual ? emailManual.trim() : "";
    let nombre = nombreUsuario ? nombreUsuario.trim().toUpperCase() : "";

    // Validaciones básicas
    if (!email || !email.includes("@") || email.length < 5) {
      return { exito: false, mensaje: "Por favor ingrese un correo válido." };
    }
    if (!nombre || nombre.length < 3) {
      return { exito: false, mensaje: "Por favor ingrese su nombre completo." };
    }

    const ahora = new Date();
    const apertura = new Date(CONFIG.FECHA_APERTURA);
    
    // Validar hora de apertura (Permitimos bypass solo al Admin exacto para pruebas)
    if (email !== CONFIG.ADMIN_EMAIL && ahora < apertura) {
      return { exito: false, mensaje: "⛔ El sistema aún no acepta registros." };
    }

    // Validación de Doble Reserva (Unicidad)
    // Obtenemos todos los emails de la columna B
    const emailsRegistrados = sheet.getRange("B2:B" + sheet.getLastRow()).getValues().flat();
    if (emailsRegistrados.includes(email)) {
      return { exito: false, mensaje: "⚠️ Este correo ya tiene una reserva registrada." };
    }

    // --- VERIFICACIÓN DE CUPO ---
    const limiteOficial = CONFIG.LIMITES[sedeSeleccionada];
    
    // Contamos cuántos hay en la sede destino actualmente
    const sedesRegistradas = sheet.getRange("D2:D" + sheet.getLastRow()).getValues().flat();
    const ocupados = sedesRegistradas.filter(s => s === sedeSeleccionada).length;
    
    if (ocupados >= limiteOficial) {
      return { exito: false, mensaje: "⛔ Lo sentimos, los cupos para esta sede se agotaron." };
    }

    // 4. Guardado Exitoso
    sheet.appendRow([new Date(), email, nombre, sedeSeleccionada]);
    return { exito: true, mensaje: "✅ ¡Reserva confirmada exitosamente!" };

  } catch (error) {
    return { exito: false, mensaje: "Error del sistema: " + error.toString() };
  } finally {
    lock.releaseLock();
  }
}

function obtenerConteosActuales() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return {};
  const datos = sheet.getRange("D2:D" + sheet.getLastRow()).getValues().flat();
  const conteo = {};
  datos.forEach(s => { if(s) conteo[s] = (conteo[s] || 0) + 1; });
  return conteo;
}
