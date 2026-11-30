const NOMBRE_HOJA = "CREDITOS_ACADEMICOS"; // Nombre de la hoja proporcionado
const BASE_COLUMNA_CREDITOS = 6; // Cat. A está en la columna 6 según indicación
const COLUMNA_A_INDEX = 65; // Código ASCII para 'A'
// ID de la carpeta padre donde se crearán las carpetas de alumnos
const PARENT_FOLDER_ID = '0Bzqt2WWKxRzAMG90aGlNWUNoYzg';
// Columna fija para auditoría de subidas (P = 16)
const AUDIT_COL_SUBIDAS = 16;
// Columna L: Aprobación de Pasantía (AP)
const COL_APROBACION_AP = 12;

const DRIVE_RETRY_ATTEMPTS = 3;
const DRIVE_RETRY_BASE_MS = 300;

function driveCall_(label, fn) {
  let lastErr = null;
  for (let attempt = 1; attempt <= DRIVE_RETRY_ATTEMPTS; attempt++) {
    try {
      return fn();
    } catch (err) {
      lastErr = err;
      const msg = String((err && err.message) || err || '');
      const isRetryable =
        msg.indexOf('Error de servicio: Drive') !== -1 ||
        msg.indexOf('Service invoked too many times') !== -1 ||
        msg.indexOf('Internal error') !== -1 ||
        msg.indexOf('Exception: Service error: Drive') !== -1;
      console.warn(`[Drive] fallo (${attempt}/${DRIVE_RETRY_ATTEMPTS}) en ${label}: ${msg}`);
      if (!isRetryable || attempt === DRIVE_RETRY_ATTEMPTS) break;
      Utilities.sleep(DRIVE_RETRY_BASE_MS * attempt);
    }
  }
  throw lastErr || new Error(`Fallo inesperado en Drive: ${label}`);
}

function assertFolderId_(folderId, label) {
  const id = String(folderId || '').trim();
  if (!id || id.length < 10) {
    throw new Error(`FolderId invÃƒÂ¡lido${label ? ' (' + label + ')' : ''}.`);
  }
  return id;
}

// Límites máximos de créditos por categoría
const LIMITES_CATEGORIA = {
  'A': 12,  // Cursos Optativos
  'B': 4,   // Conferencias/Congresos/Seminarios
  'C': 10,  // Ayudantías de Cátedra
  'D': 2,   // Extensión Universitaria
  'E': 10,  // Pasantías Supervisadas (Obligatorio)
  'F': 4,   // Otros
  'SI': 0,  // No aplica
  'AP': 0   // No aplica
};

/**
 * Función para crear el menú personalizado al abrir la hoja.
 */
function onOpen() {
  SpreadsheetApp.getUi()
      .createMenu('Gestión de Créditos')
    .addItem('Abrir Formulario de Carga', 'mostrarFormulario')
    .addSeparator()
    .addItem('Actualizar Enlaces de Carpetas', 'actualizarEnlacesAlumnos')
      .addToUi();
}

/**
 * Muestra el diálogo modal o la barra lateral con la Interfaz.html.
 */
function mostrarFormulario() {
    // Abrir el HTML llamado `index` (archivo `index.html`) como template para evaluar scriptlets
    const template = HtmlService.createTemplateFromFile('index');
    const html = template.evaluate().setWidth(980).setHeight(920);
    SpreadsheetApp.getUi().showModalDialog(html, 'Carga de créditos DEI');
}

/**
 * Permite desplegar la misma interfaz como Web App (opcional).
 */
function doGet(e) {
        const template = HtmlService.createTemplateFromFile('index');
        return template.evaluate().setTitle('Carga de créditos DEI');
}

/**
 * Helper para incluir archivos HTML desde plantillas: <?!= include('styles') ?>
 */
function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// =========================================================================================
// FUNCIÓN DE LIBRERÍA (La estoy incluyendo aquí solo como ejemplo de cómo la usaría)
// La versión real debe estar en tu biblioteca o script principal.
// =========================================================================================

/**
 * Busca al alumno en Sheets. En un entorno real, esto llamaría a tu biblioteca.
 * La implementación aquí es simulada.
 * @param {string} matricula - Matrícula del alumno.
 * @returns {Object} {fila: number, folderId: string} o un objeto de error.
 */
function buscarInfoAlumno(matricula) {
    try {
        const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
        if (!sheet) return { error: true, mensaje: `Hoja ${NOMBRE_HOJA} no encontrada.` };

        const lastRow = sheet.getLastRow();
        if (lastRow < 5) return { error: true, mensaje: 'La hoja no contiene datos (esperado desde fila 5).' };

        // Preferir usar la librería gestionCreditosDEI si está disponible
        if (typeof gestionCreditosDEI !== 'undefined' && typeof gestionCreditosDEI.buscarCreditos === 'function') {
            try {
                const resultado = gestionCreditosDEI.buscarCreditos(matricula);
                if (!resultado) return { error: true, mensaje: 'La librería no devolvió datos.' };

                // obtener enlace de la librería (enlaceAlumno) y normalizar
                const link = String(resultado.enlaceAlumno || '').trim();
                // allow missing link (we can create folder later)
                // if (!link) return { error: true, mensaje: 'La librería no devolvió enlace del alumno.' };

                // Extraer folderId del enlace
                let folderId = null;
                let m = link.match(/folders\/([a-zA-Z0-9_-]+)/);
                if (m && m[1]) folderId = m[1];
                if (!folderId) {
                    m = link.match(/[?&]id=([a-zA-Z0-9_-]+)/);
                    if (m && m[1]) folderId = m[1];
                }
                if (!folderId) {
                    m = link.match(/[-\w]{20,}/);
                    if (m && m[0]) folderId = m[0];
                }

                // Buscar la fila en la hoja (los datos comienzan en la fila 5 según la librería)
                const COLUMNA_MATRICULA = 2; // Columna B en la hoja
                const matriculas = sheet.getRange(5, COLUMNA_MATRICULA, lastRow - 4, 1).getValues();
                const buscado = String(matricula || '').replace(/^0+/, '').toUpperCase();
                for (let i = 0; i < matriculas.length; i++) {
                    const mat = String(matriculas[i][0] || '').replace(/^0+/, '').toUpperCase();
                    if (mat === buscado) {
                        const filaSheet = i + 5;
                        // It's acceptable that folderId is null; we return fila and possible null folderId
                        return { error: false, fila: filaSheet, folderId: folderId || null };
                    }
                }
                return { error: true, mensaje: `Matrícula ${matricula} no encontrada en la hoja.` };
            } catch (libErr) {
                // Si la librería lanzó error, seguimos con fallback local
                console.warn('gestionCreditosDEI.buscarCreditos falló:', libErr.message || libErr);
            }
        }

        // Fallback: búsqueda local directa (por si la librería no está disponible)
        const COLUMNA_MATRICULA = 2; // Columna B
        const COLUMNA_ENLACE_CARPETA = 13; // Columna M
        const matriculas = sheet.getRange(5, COLUMNA_MATRICULA, lastRow - 4, 1).getValues();
        const enlaces = sheet.getRange(5, COLUMNA_ENLACE_CARPETA, lastRow - 4, 1).getValues();

        const buscado2 = String(matricula || '').replace(/^0+/, '').toUpperCase();
        for (let i = 0; i < matriculas.length; i++) {
            if (String(matriculas[i][0] || '').replace(/^0+/, '').toUpperCase() === buscado2) {
                const filaSheet = i + 5;
                const link = String(enlaces[i][0] || '').trim();
                // allow missing link: continue and return fila with null folderId
                // if (!link) return { error: true, mensaje: 'No hay enlace de carpeta para el alumno.' };

                let folderId = null;
                let m = link.match(/folders\/([a-zA-Z0-9_-]+)/);
                if (m && m[1]) folderId = m[1];
                if (!folderId) {
                    m = link.match(/[?&]id=([a-zA-Z0-9_-]+)/);
                    if (m && m[1]) folderId = m[1];
                }
                if (!folderId) {
                    m = link.match(/[-\w]{20,}/);
                    if (m && m[0]) folderId = m[0];
                }
                // folderId may be null; return fila and folderId (or null)
                return { error: false, fila: filaSheet, folderId: folderId || null };
            }
        }
        return { error: true, mensaje: `Matrícula ${matricula} no encontrada.` };

    } catch (e) {
        console.error("Error al buscar info del alumno:", e);
        throw new Error(`Error de sistema al buscar alumno: ${e.message}`);
    }
}

/**
 * Devuelve todos los alumnos (matrícula, nombre, folderUrl, carrera) para preload en la UI.
 * Devuelve un array de objetos: { matricula, nombre, folderUrl, carrera }
 */
function getAllStudents() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
    if (!sheet) return [];
    const lastRow = sheet.getLastRow();
    if (lastRow < 5) return [];

    const data = sheet.getRange(5, 1, lastRow - 4, 13).getValues(); // A..M
    const out = [];
    for (let i = 0; i < data.length; i++) {
        out.push({
            matricula: String(data[i][1] || '').trim(),
            nombre: String(data[i][0] || '').trim(),
            folderUrl: String(data[i][12] || '').trim(),
            si: String(data[i][4] || '').trim(),   // Col E: Aprobación de SI
            ap: String(data[i][11] || '').trim(),  // Col L: Aprobación de Pasantía
            carrera: String(data[i][2] || '').trim(),
            creditos: { 'A': parseFloat(data[i][5]) || 0, 'B': parseFloat(data[i][6]) || 0, 'C': parseFloat(data[i][7]) || 0, 'D': parseFloat(data[i][8]) || 0, 'E': parseFloat(data[i][9]) || 0, 'F': parseFloat(data[i][10]) || 0 }
        });
    }
    return out;
}
/**
 * Crea un nuevo alumno en la hoja y su carpeta en Drive.
 * Devuelve { error:false, fila, folderId }
 */
function crearAlumnoNuevo(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
  if (!sheet) throw new Error('Hoja de datos no encontrada.');

  const nombre = String(data.newStudentName || '').trim();
  const matricula = String(data.matricula || '').trim();
  const carrera = String(data.newStudentCareer || '').trim();
  const carreraMap = {
    'Ingeniería Informática': 'IF',
    'Ingenieria Informatica': 'IF',
    'Ingenieria Informática': 'IF',
    'Ingeniería Electronica': 'IE',
    'Ingeniería Electrónica': 'IE',
    'Ingenieria Electronica': 'IE',
    'Ingenieria Electrónica': 'IE'
  };
  const carreraValor = carreraMap[carrera] || carrera;
  if (!nombre || !matricula || !carrera) {
    throw new Error('Faltan datos del nuevo estudiante.');
  }

  const lastRow = sheet.getLastRow();
  const nuevaFila = Math.max(lastRow + 1, 5); // asegurar no pisa encabezados

  // Crear carpeta del alumno
  const folderName = `${matricula}-${nombre}`;
  let newFolder = null;
  try {
    const parent = driveCall_(`getFolderById(PARENT_FOLDER_ID=${PARENT_FOLDER_ID})`, () => DriveApp.getFolderById(PARENT_FOLDER_ID));
    newFolder = driveCall_(`createFolder(${folderName}) en PARENT_FOLDER_ID`, () => parent.createFolder(folderName));
  } catch (e) {
    console.warn('No se pudo usar la carpeta padre, creando en raíz:', e.message);
    const root = driveCall_('getRootFolder()', () => DriveApp.getRootFolder());
    newFolder = driveCall_(`createFolder(${folderName}) en root`, () => root.createFolder(folderName));
  }
  const folderUrl = `https://drive.google.com/drive/folders/${newFolder.getId()}`;

  // Escribir datos básicos en columnas A..M (13 columnas)
  // A, B, C + 9 columnas vacías (D..L) + enlace (M)
  const rowValues = [
    nombre,        // A: Nombre
    matricula,     // B: Matrícula
    carreraValor,  // C: Carrera (codificada IF/IE)
    '', '', '', '', '', '', '', '', '', // D..L (9 vacíos)
    folderUrl      // M: enlace de carpeta
  ];
  sheet.getRange(nuevaFila, 1, 1, rowValues.length).setValues([rowValues]);

  return { error: false, fila: nuevaFila, folderId: newFolder.getId(), folderUrl: folderUrl };
}
// =========================================================================================

/**
 * PROCESAMIENTO PRINCIPAL: Recibe los datos del formulario, busca al alumno,
 * actualiza Sheets y mueve el archivo a Drive.
 * @param {Object} data - Datos enviados desde Interfaz.html.
 * @returns {string} Mensaje de confirmación.
 */
function procesarDatos(data) {
    try {
    // 1. Convertir la cadena Base64 recibida en Blob
    // Se espera que client envíe `fileData` como base64 (sin el prefijo 'data:...base64,')
    const decoded = Utilities.base64Decode(data.fileData);
    const fileBlob = Utilities.newBlob(decoded, data.mimeType, data.fileName);
  
    // 2. DETERMINAR ALUMNO: si el cliente ya envió folderUrl (selección por autocompletado),
    // intentar usarla y buscar la fila localmente (evita doble lookup librería).
        let alumnoInfo = null;
        if (data.folderUrl) {
            // extraer folderId
            const link = String(data.folderUrl || '').trim();
            let folderId = null;
            let m = link.match(/folders\/([a-zA-Z0-9_-]+)/);
            if (m && m[1]) folderId = m[1];
            if (!folderId) {
                m = link.match(/[?&]id=([a-zA-Z0-9_-]+)/);
                if (m && m[1]) folderId = m[1];
            }
            if (!folderId) {
                m = link.match(/[-\w]{20,}/);
                if (m && m[0]) folderId = m[0];
            }

            if (folderId) {
                // buscar fila por matrícula en la hoja (datos desde fila 5, columna B)
                const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
                const lastRow = sheet.getLastRow();
                if (lastRow >= 5) {
                    const matriculas = sheet.getRange(5, 2, lastRow - 4, 1).getValues();
                    const buscado = String(data.matricula || '').replace(/^0+/, '').toUpperCase();
                    for (let i = 0; i < matriculas.length; i++) {
                        const mat = String(matriculas[i][0] || '').replace(/^0+/, '').toUpperCase();
                        if (mat === buscado) {
                            alumnoInfo = { error: false, fila: i + 5, folderId: folderId };
                            break;
                        }
                    }
                }
            }
        }

        // si no quedó resuelto por folderUrl, usar la función existente que integra la librería
        if (!alumnoInfo) {
            alumnoInfo = buscarInfoAlumno(data.matricula);
        }
        if (alumnoInfo.error) {
          // Crear alumno si el cliente envió datos de registro
          if (data.newStudentName && data.newStudentCareer) {
            alumnoInfo = crearAlumnoNuevo(data);
          } else {
            throw new Error(alumnoInfo.mensaje);
          }
        }
  
    const filaAlumno = alumnoInfo.fila;
    let folderId = alumnoInfo.folderId;
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);

    // Si no hay folderId, crear carpeta (solo cuando se está subiendo un archivo)
    if (!folderId) {
        // obtener nombre desde la hoja (filaAlumno, columna A)
        const nombre = String(sheet.getRange(filaAlumno, 1).getValue() || '').trim();
        const matriculaClean = String(data.matricula || '').trim();
        const folderName = `${matriculaClean}-${nombre}`;
            // Crear carpeta dentro de la carpeta padre especificada, si es accesible
            let newFolder = null;
            try {
                const parent = driveCall_(`getFolderById(PARENT_FOLDER_ID=${PARENT_FOLDER_ID})`, () => DriveApp.getFolderById(PARENT_FOLDER_ID));
                newFolder = driveCall_(`createFolder(${folderName}) en PARENT_FOLDER_ID`, () => parent.createFolder(folderName));
            } catch (e) {
                console.warn('No se pudo acceder a la carpeta padre, creando en root:', e.message);
                const parentFolder = driveCall_('getRootFolder()', () => DriveApp.getRootFolder());
                newFolder = driveCall_(`createFolder(${folderName}) en root`, () => parentFolder.createFolder(folderName));
            }
        folderId = newFolder.getId();
        
        // Actualizar el enlace en la columna M
        try {
            const folderUrl = `https://drive.google.com/drive/folders/${folderId}`;
            sheet.getRange(filaAlumno, 13).setValue(folderUrl);
        } catch (e) {
            console.warn('No se pudo actualizar enlace en hoja:', e.message);
        }
    }
  
  // 3. Determinar la columna de créditos a actualizar (A=3, B=4, C=5, etc.)
  const offset = data.categoria.charCodeAt(0) - COLUMNA_A_INDEX;
  const columnaCreditos = BASE_COLUMNA_CREDITOS + offset;

  // 4. Actualizar los créditos en la hoja
    // Inicializar variables que se usarán en el mensaje final
    let creditosAAsignar = parseFloat(data.creditos) || 0;
    let mensajeAdicional = '';
    let nroPasantia = 0; // 1 o 2 cuando la categoría es AP
    
    // Special categories handling
    if (data.categoria === 'SI') {
        // Escribir 'Aprobado' en la columna 5 (E)
        sheet.getRange(filaAlumno, 5).setValue('Aprobado');
        creditosAAsignar = 0; // No se asignan créditos para SI
    } else if (data.categoria === 'AP') {
        // Registrar la aprobación de pasantía en la columna L (12).
        // Un alumno puede tener hasta 2 pasantías: "Aprobado" y luego "Aprobado (2)".
        const apActual = String(sheet.getRange(filaAlumno, COL_APROBACION_AP).getValue() || '').trim();
        if (!/aprobad/i.test(apActual)) {
            nroPasantia = 1;
        } else if (/\(\s*2\s*\)/.test(apActual)) {
            throw new Error(`El alumno ya tiene 2 pasantías aprobadas (columna L: "${apActual}"). No se puede registrar otra.`);
        } else {
            nroPasantia = 2;
        }
        sheet.getRange(filaAlumno, COL_APROBACION_AP).setValue(nroPasantia === 2 ? 'Aprobado (2)' : 'Aprobado');
        creditosAAsignar = 0; // No se asignan créditos para AP
    } else {
        const creditosActuales = parseFloat(sheet.getRange(filaAlumno, columnaCreditos).getValue() || 0);
        const creditosSolicitados = parseFloat(data.creditos);
        if (isNaN(creditosSolicitados)) throw new Error('Créditos inválidos.');
        
        // Verificar límite de la categoría
        const limiteCategoria = LIMITES_CATEGORIA[data.categoria] || 20;
        const nuevosCreditos = creditosActuales + creditosSolicitados;
        
        creditosAAsignar = creditosSolicitados;
        
        // Si supera el límite, asignar solo hasta el límite
        if (nuevosCreditos > limiteCategoria) {
            creditosAAsignar = limiteCategoria - creditosActuales;
            if (creditosAAsignar <= 0) {
                throw new Error(`El alumno ya tiene ${creditosActuales} créditos en esta categoría (límite: ${limiteCategoria}). No se pueden agregar más.`);
            }
            mensajeAdicional = ` ⚠️ LÍMITE ALCANZADO: Se solicitaron ${creditosSolicitados} créditos pero solo se asignaron ${creditosAAsignar} (límite categoría: ${limiteCategoria})`;
            
            // Registrar el exceso en la columna de auditoría
            registrarExcesoCreditos(filaAlumno, data.categoria, creditosSolicitados, creditosAAsignar, limiteCategoria);
        }
        
        const creditosFinales = creditosActuales + creditosAAsignar;
        sheet.getRange(filaAlumno, columnaCreditos).setValue(creditosFinales);
    }
  
  // 5. Copiar el PDF a la carpeta de Drive del alumno
        // RENOMBRAR ARCHIVO: formato "<NOMBRE_EN_PALABRAS> (<MATRICULA>) <COD> - <original>
        const categoriaCodeMap = {
            'A': 'C',
            'B': 'Co',
            'C': 'AY',
            'D': 'E',
            'E': 'Ps',
            'F': 'Ot'
        };
                const originalName = String(data.fileName || 'archivo.pdf');
                const matriculaPart = String(data.matricula || '');
                // Handle SI and AP specially: no credits to show
                let newFileName = '';
                if (data.categoria === 'SI') {
                    // Aprobación de suficiencia inglés
                    newFileName = `SI-${matriculaPart}${ (originalName.match(/\.[^.]+$/) || ['.pdf'])[0] }`;
                } else if (data.categoria === 'AP') {
                    // Aprobación de Pasantía
                    // 1ª pasantía: AP-<matrícula>.pdf · 2ª pasantía: AP2-<matrícula>.pdf
                    const prefijoAP = nroPasantia === 2 ? 'AP2' : 'AP';
                    newFileName = `${prefijoAP}-${matriculaPart}${ (originalName.match(/\.[^.]+$/) || ['.pdf'])[0] }`;
                } else {
                    const numWords = numberToWordsES(parseFloat(data.creditos) || 0);
                    const catCode = categoriaCodeMap[String(data.categoria) || ''] || String(data.categoria || '');
                    // construir nuevo nombre: "5 (cinco) C-Y08376.pdf"
                    const extMatch = originalName.match(/\.([^.]+)$/);
                    const ext = extMatch ? extMatch[0] : '.pdf';
                    const nuevosPrefijos = `${data.creditos} (${numWords}) ${catCode}-${matriculaPart}`;
                    newFileName = `${nuevosPrefijos}${ext}`;
                }

        folderId = assertFolderId_(folderId, 'alumno');
        const targetFolder = driveCall_(`getFolderById(${folderId})`, () => DriveApp.getFolderById(folderId));
        const uploadedFile = driveCall_(`createFile(${newFileName}) en folder ${folderId}`, () => targetFolder.createFile(fileBlob)).setName(newFileName);

    // Opcional: registrar el nombre del archivo subido en una columna de auditoría (última columna)
    try {
      sheet.getRange(filaAlumno, AUDIT_COL_SUBIDAS).setValue('Último archivo: ' + uploadedFile.getName() + ' @ ' + new Date());
    } catch (e) {
        // No crítico: si falla la auditoría, seguimos adelante
        console.warn('No se pudo escribir auditoría en hoja:', e.message);
    }
  
        // Return message adapted for special categories
        // Actualizar la solicitud vinculada en la Mesa de Entrada DEI (si se eligió una)
        let mensajeMesa = '';
        if (data.mesaId) {
          try {
            const resMesa = marcarSolicitudMesaListo_(String(data.mesaId), data.matricula, data.categoria, creditosAAsignar);
            mensajeMesa = ' Mesa de Entrada actualizada: solicitud ' + resMesa.id + ' en Listo (' + resMesa.dictamen + ').';
          } catch (e) {
            console.warn('No se pudo actualizar la Mesa de Entrada:', e && e.message);
            mensajeMesa = ' ATENCIÓN: el crédito se guardó, pero no se pudo actualizar la Mesa de Entrada (' + (e && e.message ? e.message : e) + ').';
          }
        }
        
        let msg = `Archivo guardado como: ${uploadedFile.getName()}.`;
        if (data.categoria === 'SI') {
            msg = `Aprobación registrada (SI) para Matrícula ${data.matricula}. ` + msg;
        } else if (data.categoria === 'AP') {
            const ordinalAP = nroPasantia === 2 ? ' (2ª pasantía)' : '';
            msg = `Aprobación de Pasantía (AP)${ordinalAP} para Matrícula ${data.matricula}. ` + msg;
        } else {
            msg = `${creditosAAsignar || data.creditos} Créditos (${data.categoria}) asignados a Matrícula ${data.matricula}. ` + msg;
        }
        return `¡Carga exitosa! ${msg}${mensajeAdicional || ''}${mensajeMesa}`;
  
    } catch (err) {
        console.error('Error en procesarDatos:', err);
        const originalMsg = String((err && err.message) || err || '');
        const extra =
          originalMsg.indexOf('Error de servicio: Drive') !== -1
            ? ' (Drive: verificÃ¡ permisos de la cuenta que desplegÃ³ el WebApp sobre la carpeta, y reautorizÃ¡/republicÃ¡ el despliegue si cambiaron los scopes.)'
            : '';
        throw new Error('Error al procesar la carga: ' + originalMsg + extra);
    }
}

/**
 * Registra cuando se solicitan más créditos de los permitidos por categoría
 */
function registrarExcesoCreditos(fila, categoria, solicitados, asignados, limite) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
    const timestamp = new Date().toLocaleString('es-ES');
    const mensaje = `${timestamp}: Categoría ${categoria} - Solicitados: ${solicitados}, Asignados: ${asignados}, Límite: ${limite}`;
    
    // Buscar una columna libre al final para registrar el exceso
    // Usar la última columna + 1, o una columna específica para auditoría de límites
    const lastCol = sheet.getLastColumn();
    const auditCol = Math.max(lastCol + 1, 15); // Mínimo columna O (15)
    
    // Escribir encabezado si es la primera vez
    const header = sheet.getRange(4, auditCol).getValue();
    if (!header) {
      sheet.getRange(4, auditCol).setValue('Excesos de Límite');
    }
    
    // Agregar el registro al final de lo que ya existe en esa celda
    const currentValue = sheet.getRange(fila, auditCol).getValue() || '';
    const newValue = currentValue ? `${currentValue}; ${mensaje}` : mensaje;
    sheet.getRange(fila, auditCol).setValue(newValue);
    
  } catch (e) {
    console.warn('Error registrando exceso de créditos:', e.message);
  }
}

// Helper: convierte números (enteros hasta 999) a palabras en español básicas
function numberToWordsES(n) {
    n = Math.floor(Math.abs(Number(n) || 0));
    const unidades = ['cero','uno','dos','tres','cuatro','cinco','seis','siete','ocho','nueve','diez','once','doce','trece','catorce','quince','dieciseis','diecisiete','dieciocho','diecinueve'];
    const decenas = ['','','veinte','treinta','cuarenta','cincuenta','sesenta','setenta','ochenta','noventa'];
    const centenas = ['','cien','doscientos','trescientos','cuatrocientos','quinientos','seiscientos','setecientos','ochocientos','novecientos'];

    if (n < 20) return unidades[n];
    if (n < 100) {
        const d = Math.floor(n/10);
        const u = n % 10;
        if (d === 2 && u > 0) return 'veinti' + unidades[u];
        return decenas[d] + (u ? ' y ' + unidades[u] : '');
    }
    if (n < 1000) {
        const c = Math.floor(n/100);
        const resto = n % 100;
        if (c === 1 && resto === 0) return 'cien';
        return (centenas[c] || '') + (resto ? ' ' + numberToWordsES(resto) : '');
    }
    return String(n);
}

/**
 * Actualiza/repara todos los enlaces de carpetas de alumnos en la columna M
 * Verifica enlaces rotos, crea carpetas faltantes y actualiza URLs
 */
function actualizarEnlacesAlumnos() {
  try {
    const ui = SpreadsheetApp.getUi();
    const respuesta = ui.alert(
      'Actualizar Enlaces',
      '¿Desea verificar y actualizar los enlaces de carpetas? Esta versión es más rápida y no elimina carpetas vacías.',
      ui.ButtonSet.YES_NO
    );
    if (respuesta !== ui.Button.YES) return;

    const respuestaVerificar = ui.alert(
      '¿Verificar enlaces existentes?',
      'Si eliges Sí, se validarán en Drive incluso los enlaces ya presentes (más lento, pero detecta rotos).',
      ui.ButtonSet.YES_NO
    );
    const verificarEnlacesExistentes = respuestaVerificar === ui.Button.YES;

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
    if (!sheet) {
      ui.alert('Error', `No se encontró la hoja ${NOMBRE_HOJA}`, ui.ButtonSet.OK);
      return;
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 5) {
      ui.alert('Información', 'No hay alumnos para procesar.', ui.ButtonSet.OK);
      return;
    }

    // Leer datos A..M una sola vez
    const data = sheet.getRange(5, 1, lastRow - 4, 13).getValues();
    const enlacesNuevos = data.map(r => String(r[12] || ''));

    const contadores = {
      total: 0,
      actualizados: 0,
      rotos: 0,
      noEncontradas: 0,
      errores: 0
    };
    const reporteDetallado = [];

    // Cache simple de folderId ya verificados para evitar llamadas repetidas
    const cacheFolderOk = new Map();

    for (let i = 0; i < data.length; i++) {
      const filaSheet = i + 5;
      const nombre = String(data[i][0] || '').trim();
      const matricula = String(data[i][1] || '').trim();
      const enlaceActual = String(data[i][12] || '').trim();

      if (!nombre && !matricula) continue;
      contadores.total++;

      try {
        let folderId = null;
        let estadoEnlace = 'OK';

        // 1) Intentar extraer folderId del enlace actual
        if (enlaceActual) {
          let m = enlaceActual.match(/folders\/([a-zA-Z0-9_-]+)/);
          if (m && m[1]) folderId = m[1];
          if (!folderId) {
            m = enlaceActual.match(/[?&]id=([a-zA-Z0-9_-]+)/);
            if (m && m[1]) folderId = m[1];
          }
          if (!folderId) {
            m = enlaceActual.match(/[-\w]{20,}/);
            if (m && m[0]) folderId = m[0];
          }

          // En modo rápido: si ya hay folderId y enlace no está vacío, no validamos en Drive (evita tiempo y rate limits)
          if (folderId && !verificarEnlacesExistentes) {
            reporteDetallado.push({
              fila: filaSheet,
              matricula: matricula,
              nombre: nombre,
              estado: 'Omitido',
              accion: 'Enlace existente, no verificado'
            });
            continue;
          }
        } else {
          estadoEnlace = 'Vacío';
        }

        // 2) Si hay folderId (caso sin enlace pero detectado por regex) o si se solicitó verificación completa, validar acceso SOLO una vez (cache)
        if (folderId) {
          if (cacheFolderOk.has(folderId)) {
            estadoEnlace = cacheFolderOk.get(folderId) ? 'Verificado' : 'Roto';
            if (estadoEnlace === 'Roto') folderId = null;
          } else {
            try {
              folderId = assertFolderId_(folderId, 'enlace existente');
              const folder = driveCall_(`getFolderById(${folderId})`, () => DriveApp.getFolderById(folderId));
              folder.getName(); // simple acceso
              cacheFolderOk.set(folderId, true);
              estadoEnlace = 'Verificado';
            } catch (e) {
              cacheFolderOk.set(folderId, false);
              folderId = null;
              estadoEnlace = 'Roto';
              contadores.rotos++;
            }
          }
        }

        // 3) Si no hay folderId válido, buscar por nombre en carpeta padre (sin crear)
        if (!folderId) {
          const folderName = `${matricula}-${nombre}`;
          try {
            const parentFolder = driveCall_(`getFolderById(PARENT_FOLDER_ID=${PARENT_FOLDER_ID})`, () => DriveApp.getFolderById(PARENT_FOLDER_ID));
            const folders = parentFolder.getFoldersByName(folderName);
            if (folders.hasNext()) {
              const carpetaEncontrada = folders.next();
              folderId = carpetaEncontrada.getId();
              estadoEnlace = 'Encontrada';
              cacheFolderOk.set(folderId, true);
            } else {
              estadoEnlace = 'No encontrada';
              contadores.noEncontradas++;
              reporteDetallado.push({
                fila: filaSheet,
                matricula: matricula,
                nombre: nombre,
                estado: estadoEnlace,
                accion: 'No se halló carpeta; crear/manual'
              });
              continue;
            }
          } catch (e) {
            estadoEnlace = 'Error acceso parent';
            contadores.errores++;
            reporteDetallado.push({
              fila: filaSheet,
              matricula: matricula,
              nombre: nombre,
              estado: estadoEnlace,
              accion: e.message
            });
            continue;
          }
        }

        // 4) Actualizar enlace en memoria si cambió
        if (folderId) {
          const nuevoEnlace = `https://drive.google.com/drive/folders/${folderId}`;
          if (enlaceActual !== nuevoEnlace) {
            enlacesNuevos[i] = nuevoEnlace;
            contadores.actualizados++;
            reporteDetallado.push({
              fila: filaSheet,
              matricula: matricula,
              nombre: nombre,
              estado: estadoEnlace,
              accion: 'Actualizado'
            });
          } else {
            reporteDetallado.push({
              fila: filaSheet,
              matricula: matricula,
              nombre: nombre,
              estado: estadoEnlace,
              accion: 'Sin cambios'
            });
          }
        }
      } catch (error) {
        contadores.errores++;
        reporteDetallado.push({
          fila: filaSheet,
          matricula: matricula,
          nombre: nombre,
          estado: 'Error',
          accion: error.message
        });
        console.error(`Error procesando fila ${filaSheet} (${matricula}):`, error);
      }
    }

    // 5) Escribir solo las filas que cambiaron en la columna M
    if (contadores.actualizados > 0) {
      const updates = [];
      for (let i = 0; i < enlacesNuevos.length; i++) {
        if (enlacesNuevos[i] !== data[i][12]) {
          updates.push({ row: 5 + i, value: enlacesNuevos[i] });
        }
      }
      updates.forEach(u => sheet.getRange(u.row, 13).setValue(u.value));
    }

    // 6) Reporte
    let mensaje = `✅ ACTUALIZACIÓN COMPLETADA\n\n`;
    mensaje += `📊 Resumen:\n`;
    mensaje += `• Total de alumnos procesados: ${contadores.total}\n`;
    mensaje += `• Enlaces actualizados: ${contadores.actualizados}\n`;
    mensaje += `• Enlaces rotos: ${contadores.rotos}\n`;
    if (contadores.noEncontradas > 0) {
      mensaje += `• ⚠️ Carpetas no encontradas: ${contadores.noEncontradas}\n`;
    }
    if (contadores.errores > 0) {
      mensaje += `• ⚠️ Errores: ${contadores.errores}\n`;
    }

    console.log('\n=== REPORTE DETALLADO DE ACTUALIZACIÓN DE ENLACES ===');
    console.log(mensaje);
    console.log('\nDetalle por alumno:');
    reporteDetallado.forEach(item => {
      console.log(`Fila ${item.fila}: ${item.matricula} - ${item.nombre} | Estado: ${item.estado} | Acción: ${item.accion}`);
    });

    ui.alert('Actualización Completada', mensaje, ui.ButtonSet.OK);

  } catch (error) {
    console.error('Error en actualizarEnlacesAlumnos:', error);
    SpreadsheetApp.getUi().alert('Error', 'Error al actualizar enlaces: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}


// ===================== MESA DE ENTRADA DEI =====================
// Vincula cada carga de crédito con la solicitud correspondiente en la
// planilla MesaEntradaDEI2026 y la marca como Listo con el dictamen final.
const MESA_SPREADSHEET_ID = '1KM061lZj1pk7BpXmGERAt8YQWsFEoDDCgtvjoxCbmE8';
const MESA_SHEET_NAME = 'MesaEntrada_DEI';
const MESA_COL = { FECHA: 1, MATRICULA: 4, ESTADO: 15, OBSERVACIONES: 16, ID: 22, DICTAMEN: 23, DETALLES: 24 };
// Columna marcada con X en la Mesa de Entrada para cada categoría de la app
const MESA_COL_CATEGORIA = { SI: 7, AP: 8, A: 9, B: 10, C: 11, D: 12, E: 13, F: 14 };

function normalizarMatriculaMesa_(valor) {
  return String(valor || '').toUpperCase().replace(/[^A-Z0-9]/g, '').replace(/^Y/, '').replace(/^0+/, '');
}

function leerMesa_() {
  const sheet = SpreadsheetApp.openById(MESA_SPREADSHEET_ID).getSheetByName(MESA_SHEET_NAME);
  if (!sheet) throw new Error('No se encontró la hoja "' + MESA_SHEET_NAME + '" en la Mesa de Entrada.');
  const values = sheet.getDataRange().getDisplayValues();
  let start = values.findIndex(r => String(r[0]).trim() === 'Fecha') + 1;
  if (start <= 0) start = 5;
  return { sheet: sheet, values: values, start: start };
}

/**
 * Devuelve las solicitudes abiertas (Estado distinto de Listo) del alumno.
 * Primero las de la categoría elegida y después las de otras categorías de
 * créditos (por si el alumno envió la solicitud en una categoría equivocada).
 */
const MESA_CODIGO_CATEGORIA = { SI: 'Si', AP: 'AP', A: 'C', B: 'Co', C: 'AY', D: 'E', E: 'Ps', F: 'Ot' };
const MESA_CATEGORIAS_CREDITO = ['A', 'B', 'C', 'D', 'E', 'F'];

function buscarSolicitudesMesa(matricula, categoria) {
  try {
    const buscada = normalizarMatriculaMesa_(matricula);
    if (!MESA_COL_CATEGORIA[categoria] || !buscada) return { ok: true, solicitudes: [] };
    const candidatas = MESA_CATEGORIAS_CREDITO.indexOf(categoria) !== -1 ? MESA_CATEGORIAS_CREDITO : [categoria];
    const mesa = leerMesa_();
    const solicitudes = [];
    for (let i = mesa.start; i < mesa.values.length; i++) {
      const r = mesa.values[i];
      if (normalizarMatriculaMesa_(r[MESA_COL.MATRICULA - 1]) !== buscada) continue;
      if (String(r[MESA_COL.ESTADO - 1]).trim().toLowerCase() === 'listo') continue;
      const catMesa = candidatas.find(k => String(r[MESA_COL_CATEGORIA[k] - 1]).trim().toUpperCase() === 'X');
      if (!catMesa) continue;
      const id = String(r[MESA_COL.ID - 1]).trim();
      solicitudes.push({
        clave: id || ('fila:' + (i + 1)),
        id: id || ('fila ' + (i + 1)),
        fecha: String(r[MESA_COL.FECHA - 1]).split(' ')[0],
        estado: String(r[MESA_COL.ESTADO - 1]).trim(),
        dictamen: String(r[MESA_COL.DICTAMEN - 1]).trim(),
        detalles: String(r[MESA_COL.DETALLES - 1]).trim(),
        categoriaMesa: catMesa,
        codigoMesa: MESA_CODIGO_CATEGORIA[catMesa],
        mismaCategoria: catMesa === categoria
      });
    }
    solicitudes.sort((x, y) => (y.mismaCategoria ? 1 : 0) - (x.mismaCategoria ? 1 : 0));
    return { ok: true, solicitudes: solicitudes };
  } catch (e) {
    console.warn('buscarSolicitudesMesa:', e && e.message);
    return { ok: false, mensaje: String(e && e.message ? e.message : e) };
  }
}

function textoDictamenMesa_(categoria, creditos) {
  if (categoria === 'SI' || categoria === 'AP') return 'Aprobado';
  const n = Number(creditos) || 0;
  return 'Aprobado ' + String(n).replace('.', ',') + (n === 1 ? ' crédito' : ' créditos');
}

/**
 * Marca la solicitud como Listo y escribe el dictamen. Busca la fila por
 * ID (columna V) + matrícula en el momento de guardar, por si la planilla
 * se reordenó.
 */
function marcarSolicitudMesaListo_(clave, matricula, categoria, creditos) {
  const mesa = leerMesa_();
  const buscada = normalizarMatriculaMesa_(matricula);
  const porFila = clave.indexOf('fila:') === 0 ? Number(clave.slice(5)) : null;
  let fila = -1;
  for (let i = mesa.start; i < mesa.values.length; i++) {
    const r = mesa.values[i];
    if (normalizarMatriculaMesa_(r[MESA_COL.MATRICULA - 1]) !== buscada) continue;
    const coincide = porFila ? (i + 1) === porFila : String(r[MESA_COL.ID - 1]).trim() === clave;
    if (coincide) { fila = i + 1; break; }
  }
  if (fila < 0) throw new Error('no se encontró la solicitud ' + clave + ' de la matrícula ' + matricula);
  const dictamen = textoDictamenMesa_(categoria, creditos);
  mesa.sheet.getRange(fila, MESA_COL.ESTADO).setValue('Listo');
  mesa.sheet.getRange(fila, MESA_COL.DICTAMEN).setValue(dictamen);
  return { id: porFila ? ('fila ' + fila) : clave, dictamen: dictamen };
}





// ===================== RELLENO HISTÓRICO DE AP (columna L) =====================
// Busca en Drive los archivos "AP-<matrícula>" ya subidos y marca "Aprobado" en la
// columna L del alumno cuya carpeta (columna M) los contiene. Solo escribe en
// celdas vacías. Se ejecuta una vez desde el editor.
function revisarAprobacionesAP() { return rellenarAprobacionesAP_(true); }   // solo informa
function rellenarAprobacionesAP() { return rellenarAprobacionesAP_(false); } // escribe

function rellenarAprobacionesAP_(soloPrueba) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
  const lastRow = sheet.getLastRow();
  const datos = sheet.getRange(5, 1, lastRow - 4, 13).getDisplayValues(); // A..M
  const filaPorCarpeta = {};
  const filaPorMatricula = {};
  datos.forEach((r, i) => {
    const m = String(r[12] || '').match(/folders\/([a-zA-Z0-9_-]+)/);
    if (m) filaPorCarpeta[m[1]] = i;
    const mat = normalizarMatriculaMesa_(r[1]);
    if (mat) filaPorMatricula[mat] = i;
  });

  const encontrados = {}; // índice de fila -> nombre de archivo
  const sinAlumno = [];
  const it = DriveApp.searchFiles('title contains "AP-" and trashed = false');
  let revisados = 0;
  while (it.hasNext()) {
    const f = it.next();
    const nombre = f.getName();
    if (!/^AP-/i.test(nombre)) continue;
    revisados++;
    let idx = null;
    const padres = f.getParents();
    while (padres.hasNext() && idx === null) {
      const pid = padres.next().getId();
      if (filaPorCarpeta[pid] !== undefined) idx = filaPorCarpeta[pid];
    }
    if (idx === null) {
      const mat = normalizarMatriculaMesa_(nombre.replace(/^AP-/i, '').replace(/\.[^.]+$/, ''));
      if (filaPorMatricula[mat] !== undefined) idx = filaPorMatricula[mat];
    }
    if (idx === null) { sinAlumno.push(nombre); continue; }
    encontrados[idx] = nombre;
  }

  const aMarcar = [], yaAprobados = [], conOtroTexto = [];
  Object.keys(encontrados).forEach(k => {
    const i = Number(k);
    const actual = String(datos[i][11] || '').trim();
    const ref = datos[i][1] + ' (' + datos[i][0] + ')';
    if (!actual) aMarcar.push(i);
    else if (/aprobad/i.test(actual)) yaAprobados.push(ref);
    else conOtroTexto.push(ref + ' -> L dice "' + actual + '"');
  });

  if (!soloPrueba) {
    aMarcar.forEach(i => sheet.getRange(i + 5, COL_APROBACION_AP).setValue('Aprobado'));
  }
  console.log((soloPrueba ? '[PRUEBA] ' : '') + 'Archivos AP- revisados: ' + revisados +
    ' | alumnos con AP: ' + Object.keys(encontrados).length +
    ' | ' + (soloPrueba ? 'se marcarían' : 'marcados') + ': ' + aMarcar.length +
    ' | ya tenían Aprobado: ' + yaAprobados.length);
  console.log('Marcar: ' + aMarcar.map(i => datos[i][1]).join(', '));
  if (conOtroTexto.length) console.log('No se tocaron (L tiene otro texto): ' + conOtroTexto.join(' ; '));
  if (sinAlumno.length) console.log('Archivos AP- sin alumno en la hoja: ' + sinAlumno.join(', '));
}
