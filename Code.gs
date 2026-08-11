/**
 * APLICACIÓN WEB
 * CONSOLIDADOS DE EVALUACIÓN DEL DESEMPEÑO DOCENTE
 * Universidad Continental
 * Periodo académico 2026-10
 *
 * Modalidades:
 * - Presencial
 * - Semipresencial
 * - A Distancia
 */

const MIME_XLSX =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';


const CONFIG = Object.freeze({

  // ========================================================================
  // MODALIDAD PRESENCIAL
  // ========================================================================

  PRESENCIAL: Object.freeze({
    FOLDER_ID:
      '1Cu-kAfchVXwRFiJF0nMEnB4qiWuHIspY',

    ZIP_NAME:
      'Consolidados-2026-10-Presencial-TODOS.zip',

    FILES: Object.freeze({
      AREQUIPA:
        'Consolidado-2026-10-AREQUIPA-Presencial.xlsx',

      AYACUCHO:
        'Consolidado-2026-10-AYACUCHO-Presencial.xlsx',

      CUSCO:
        'Consolidado-2026-10-CUSCO-Presencial.xlsx',

      HUANCAYO:
        'Consolidado-2026-10-HUANCAYO-Presencial.xlsx',

      ICA:
        'Consolidado-2026-10-ICA-Presencial.xlsx',

      LIMA:
        'Consolidado-2026-10-LIMA-Presencial.xlsx'
    })
  }),


  // ========================================================================
  // MODALIDAD SEMIPRESENCIAL
  // ========================================================================

  SEMIPRESENCIAL: Object.freeze({

    BLOQUE_A: Object.freeze({
      FOLDER_ID:
        '1M8eGHMyNRAUcO8tr8Hy--qZgwXyJfu8_',

      ZIP_NAME:
        'Consolidados-2026-10-Semipresencial-Bloque-A.zip',

      FILE_IDS: Object.freeze({
        AREQUIPA:
          '1WbarW0fNEpwuoeyLsH_TCV3q3cL0tHGD',

        CUSCO:
          '1xP82ZjxPuZnBdqJBGQtiW4H2ydgStd7q',

        HUANCAYO:
          '1zTc7PCVx_D5MoLUFnG-lybxccMFatGjx',

        LIMA:
          '1Oafv9GcAcNRdyhP-sd0b1O2xQulDK5pj'
      })
    }),


    BLOQUE_B: Object.freeze({
      FOLDER_ID:
        '1qlb5_i3rGihTl9LnCkX8xFw2CnDLOl4G',

      ZIP_NAME:
        'Consolidados-2026-10-Semipresencial-Bloque-B.zip',

      FILE_IDS: Object.freeze({
        AREQUIPA:
          '15T5zExCIOdj8oOhG9XMe_HCuiqJuoH5r',

        CUSCO:
          '1fnZOOZ8Xo-SX9gMMQGgD88X6u8qvPHyv',

        HUANCAYO:
          '1S0bua6XJS7jWVxQ7OU8dYNRxQm59LWhp',

        LIMA:
          '1Oa7X3mzK1AuYGgkiJi5ZGV8JVY_AqTdm'
      })
    })
  }),


  // ========================================================================
  // MODALIDAD A DISTANCIA
  // ========================================================================

  DISTANCIA: Object.freeze({
    FOLDER_ID:
      '1PmaT5fDQOBk8OPCrlzL18bJqcFb_LpoR',

    FILE_IDS: Object.freeze({
      BLOQUE_A:
        '1DFlNW1k6T2L4ACkm31HSSdwhVZXzaFly',

      BLOQUE_B:
        '1_xUyMN8pRmvDXSknotZmItaW0JzIKN32'
    })
  })
});


// ============================================================================
// APLICACIÓN WEB
// ============================================================================

/**
 * Muestra la interfaz de la aplicación.
 *
 * No consulta Google Drive durante la carga inicial.
 *
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle(
      'Consolidado final de evaluación docente'
    )
    .addMetaTag(
      'viewport',
      'width=device-width, initial-scale=1'
    );
}


// ============================================================================
// MODALIDAD PRESENCIAL
// ============================================================================

/**
 * Obtiene el consolidado de un campus presencial.
 *
 * @param {string} campus Campus seleccionado.
 * @return {Object} Archivo preparado para descargar.
 */
function obtenerConsolidado(campus) {
  const campusNormalizado = validarClave_(
    campus,
    CONFIG.PRESENCIAL.FILES,
    'campus'
  );

  const carpeta = obtenerCarpeta_(
    CONFIG.PRESENCIAL.FOLDER_ID
  );

  const nombreArchivo =
    CONFIG.PRESENCIAL.FILES[campusNormalizado];

  const archivo = buscarArchivoPorNombre_(
    carpeta,
    nombreArchivo
  );

  const blob = obtenerBlobExcel_(
    archivo
  );

  return convertirBlobParaDescarga_(
    blob
  );
}


/**
 * Genera un ZIP con los seis campus presenciales.
 *
 * @return {Object} Archivo ZIP.
 */
function obtenerTodosLosConsolidados() {
  const carpeta = obtenerCarpeta_(
    CONFIG.PRESENCIAL.FOLDER_ID
  );

  const blobs = Object
    .keys(CONFIG.PRESENCIAL.FILES)
    .map(function(campus) {
      const nombreArchivo =
        CONFIG.PRESENCIAL.FILES[campus];

      const archivo =
        buscarArchivoPorNombre_(
          carpeta,
          nombreArchivo
        );

      return obtenerBlobExcel_(
        archivo
      );
    });

  return crearRespuestaZip_(
    blobs,
    CONFIG.PRESENCIAL.ZIP_NAME
  );
}


// ============================================================================
// MODALIDAD SEMIPRESENCIAL
// ============================================================================

/**
 * Obtiene un archivo de la modalidad Semipresencial.
 *
 * @param {string} bloque BLOQUE_A o BLOQUE_B.
 * @param {string} campus Campus seleccionado.
 * @return {Object} Archivo preparado para descargar.
 */
function obtenerConsolidadoSemipresencial(
  bloque,
  campus
) {
  const bloqueNormalizado = validarClave_(
    bloque,
    CONFIG.SEMIPRESENCIAL,
    'bloque'
  );

  const configuracionBloque =
    CONFIG.SEMIPRESENCIAL[bloqueNormalizado];

  const campusNormalizado = validarClave_(
    campus,
    configuracionBloque.FILE_IDS,
    'campus'
  );

  const fileId =
    configuracionBloque
      .FILE_IDS[campusNormalizado];

  validarIdConfigurado_(
    fileId,
    'Semipresencial ' +
      nombreBloque_(bloqueNormalizado) +
      ' - ' +
      capitalizar_(campusNormalizado)
  );

  const archivo = obtenerArchivoPorId_(
    fileId
  );

  const blob = obtenerBlobExcel_(
    archivo
  );

  return convertirBlobParaDescarga_(
    blob
  );
}


/**
 * Genera un ZIP con los cuatro campus de un bloque semipresencial.
 *
 * @param {string} bloque BLOQUE_A o BLOQUE_B.
 * @return {Object} Archivo ZIP.
 */
function obtenerTodosSemipresencial(bloque) {
  const bloqueNormalizado = validarClave_(
    bloque,
    CONFIG.SEMIPRESENCIAL,
    'bloque'
  );

  const configuracionBloque =
    CONFIG.SEMIPRESENCIAL[bloqueNormalizado];

  const archivosPendientes = Object
    .keys(configuracionBloque.FILE_IDS)
    .filter(function(campus) {
      return !String(
        configuracionBloque.FILE_IDS[campus] || ''
      ).trim();
    });

  if (archivosPendientes.length > 0) {
    throw new Error(
      'Faltan configurar archivos del ' +
      nombreBloque_(bloqueNormalizado) +
      ': ' +
      archivosPendientes
        .map(capitalizar_)
        .join(', ') +
      '.'
    );
  }

  const blobs = Object
    .keys(configuracionBloque.FILE_IDS)
    .map(function(campus) {
      const fileId =
        configuracionBloque.FILE_IDS[campus];

      const archivo =
        obtenerArchivoPorId_(fileId);

      return obtenerBlobExcel_(
        archivo
      );
    });

  return crearRespuestaZip_(
    blobs,
    configuracionBloque.ZIP_NAME
  );
}


// ============================================================================
// MODALIDAD A DISTANCIA
// ============================================================================

/**
 * Obtiene el consolidado de un bloque de A Distancia.
 *
 * @param {string} bloque BLOQUE_A o BLOQUE_B.
 * @return {Object} Archivo preparado para descargar.
 */
function obtenerConsolidadoDistancia(bloque) {
  const bloqueNormalizado = validarClave_(
    bloque,
    CONFIG.DISTANCIA.FILE_IDS,
    'bloque'
  );

  const fileId =
    CONFIG.DISTANCIA
      .FILE_IDS[bloqueNormalizado];

  validarIdConfigurado_(
    fileId,
    'A Distancia - ' +
      nombreBloque_(bloqueNormalizado)
  );

  const archivo = obtenerArchivoPorId_(
    fileId
  );

  const blob = obtenerBlobExcel_(
    archivo
  );

  return convertirBlobParaDescarga_(
    blob
  );
}


// ============================================================================
// DISPONIBILIDAD DE BOTONES
// ============================================================================

/**
 * Indica qué botones deben estar habilitados.
 *
 * No consulta Google Drive. Solo verifica que los IDs estén configurados.
 *
 * @return {Object}
 */
function obtenerDisponibilidad() {
  const disponibilidad = {};


  // Presencial

  Object
    .keys(CONFIG.PRESENCIAL.FILES)
    .forEach(function(campus) {
      disponibilidad[
        'PRESENCIAL.' + campus
      ] = true;
    });

  disponibilidad[
    'PRESENCIAL.TODOS'
  ] = true;


  // Semipresencial

  Object
    .keys(CONFIG.SEMIPRESENCIAL)
    .forEach(function(bloque) {
      const fileIds =
        CONFIG.SEMIPRESENCIAL[bloque]
          .FILE_IDS;

      Object
        .keys(fileIds)
        .forEach(function(campus) {
          disponibilidad[
            'SEMIPRESENCIAL.' +
            bloque +
            '.' +
            campus
          ] = Boolean(
            String(
              fileIds[campus] || ''
            ).trim()
          );
        });

      disponibilidad[
        'SEMIPRESENCIAL.' +
        bloque +
        '.TODOS'
      ] = Object
        .keys(fileIds)
        .every(function(campus) {
          return Boolean(
            String(
              fileIds[campus] || ''
            ).trim()
          );
        });
    });


  // A Distancia

  Object
    .keys(CONFIG.DISTANCIA.FILE_IDS)
    .forEach(function(bloque) {
      disponibilidad[
        'DISTANCIA.' + bloque
      ] = Boolean(
        String(
          CONFIG.DISTANCIA
            .FILE_IDS[bloque] || ''
        ).trim()
      );
    });

  return disponibilidad;
}


// ============================================================================
// VERIFICACIÓN
// ============================================================================

/**
 * Verifica que los archivos y carpetas configurados sean accesibles.
 *
 * Ejecuta esta función manualmente desde Apps Script.
 *
 * @return {string}
 */
function verificarArchivos() {
  const resultados = [];


  // ------------------------------------------------------------------------
  // Presencial
  // ------------------------------------------------------------------------

  resultados.push(
    'MODALIDAD PRESENCIAL'
  );

  const carpetaPresencial =
    obtenerCarpeta_(
      CONFIG.PRESENCIAL.FOLDER_ID
    );

  Object
    .keys(CONFIG.PRESENCIAL.FILES)
    .forEach(function(campus) {
      const nombreArchivo =
        CONFIG.PRESENCIAL.FILES[campus];

      const archivo =
        buscarArchivoPorNombre_(
          carpetaPresencial,
          nombreArchivo
        );

      resultados.push(
        '✓ ' +
        campus +
        ': ' +
        archivo.getName()
      );
    });


  // ------------------------------------------------------------------------
  // Semipresencial
  // ------------------------------------------------------------------------

  resultados.push('');
  resultados.push(
    'MODALIDAD SEMIPRESENCIAL'
  );

  Object
    .keys(CONFIG.SEMIPRESENCIAL)
    .forEach(function(bloque) {
      const configuracion =
        CONFIG.SEMIPRESENCIAL[bloque];

      obtenerCarpeta_(
        configuracion.FOLDER_ID
      );

      resultados.push(
        nombreBloque_(bloque)
      );

      Object
        .keys(configuracion.FILE_IDS)
        .forEach(function(campus) {
          const fileId =
            configuracion.FILE_IDS[campus];

          validarIdConfigurado_(
            fileId,
            nombreBloque_(bloque) +
              ' - ' +
              capitalizar_(campus)
          );

          const archivo =
            obtenerArchivoPorId_(
              fileId
            );

          resultados.push(
            '✓ ' +
            campus +
            ': ' +
            archivo.getName()
          );
        });
    });


  // ------------------------------------------------------------------------
  // A Distancia
  // ------------------------------------------------------------------------

  resultados.push('');
  resultados.push(
    'MODALIDAD A DISTANCIA'
  );

  obtenerCarpeta_(
    CONFIG.DISTANCIA.FOLDER_ID
  );

  Object
    .keys(CONFIG.DISTANCIA.FILE_IDS)
    .forEach(function(bloque) {
      const fileId =
        CONFIG.DISTANCIA
          .FILE_IDS[bloque];

      validarIdConfigurado_(
        fileId,
        'A Distancia - ' +
          nombreBloque_(bloque)
      );

      const archivo =
        obtenerArchivoPorId_(
          fileId
        );

      resultados.push(
        '✓ ' +
        nombreBloque_(bloque) +
        ': ' +
        archivo.getName()
      );
    });


  const mensaje =
    resultados.join('\n');

  Logger.log(mensaje);

  return mensaje;
}


/**
 * Comprueba que Index.html pueda leerse.
 *
 * @return {string}
 */
function probarCargaInicial() {
  const html = HtmlService
    .createHtmlOutputFromFile('Index')
    .getContent();

  const mensaje =
    'Index.html cargado correctamente. Caracteres: ' +
    html.length;

  Logger.log(mensaje);

  return mensaje;
}


// ============================================================================
// FUNCIONES INTERNAS
// ============================================================================

/**
 * Obtiene una carpeta de Google Drive.
 *
 * @param {string} folderId ID de la carpeta.
 * @return {GoogleAppsScript.Drive.Folder}
 */
function obtenerCarpeta_(folderId) {
  try {
    return DriveApp.getFolderById(
      String(folderId).trim()
    );

  } catch (error) {
    throw new Error(
      'No se pudo acceder a una de las carpetas configuradas. ' +
      'Verifica su ID y los permisos de acceso.'
    );
  }
}


/**
 * Obtiene un archivo mediante su ID.
 *
 * @param {string} fileId ID del archivo.
 * @return {GoogleAppsScript.Drive.File}
 */
function obtenerArchivoPorId_(fileId) {
  try {
    return DriveApp.getFileById(
      String(fileId).trim()
    );

  } catch (error) {
    throw new Error(
      'No se pudo acceder a uno de los archivos configurados. ' +
      'Verifica su ID y los permisos de acceso.'
    );
  }
}


/**
 * Busca un archivo mediante su nombre exacto.
 *
 * @param {GoogleAppsScript.Drive.Folder} carpeta Carpeta.
 * @param {string} nombreArchivo Nombre exacto.
 * @return {GoogleAppsScript.Drive.File}
 */
function buscarArchivoPorNombre_(
  carpeta,
  nombreArchivo
) {
  const archivos =
    carpeta.getFilesByName(
      nombreArchivo
    );

  if (!archivos.hasNext()) {
    throw new Error(
      'No se encontró el archivo: ' +
      nombreArchivo
    );
  }

  const archivo =
    archivos.next();

  if (archivos.hasNext()) {
    throw new Error(
      'Se encontró más de un archivo con el nombre: ' +
      nombreArchivo +
      '. Conserva únicamente un archivo.'
    );
  }

  return archivo;
}


/**
 * Obtiene un Blob en formato Excel.
 *
 * Si el archivo es una hoja nativa de Google, se exporta como XLSX.
 * Si ya es un Excel, se descarga directamente.
 *
 * @param {GoogleAppsScript.Drive.File} archivo Archivo.
 * @return {GoogleAppsScript.Base.Blob}
 */
function obtenerBlobExcel_(archivo) {
  const mimeType =
    archivo.getMimeType();

  const nombreOriginal =
    archivo.getName();


  // Hoja nativa de Google

  if (
    mimeType ===
    MimeType.GOOGLE_SHEETS
  ) {
    const exportUrl =
      'https://www.googleapis.com/drive/v3/files/' +
      encodeURIComponent(
        archivo.getId()
      ) +
      '/export?mimeType=' +
      encodeURIComponent(
        MIME_XLSX
      );

    const respuesta =
      UrlFetchApp.fetch(
        exportUrl,
        {
          method: 'get',

          headers: {
            Authorization:
              'Bearer ' +
              ScriptApp.getOAuthToken()
          },

          muteHttpExceptions: true
        }
      );

    if (
      respuesta.getResponseCode() !== 200
    ) {
      throw new Error(
        'No se pudo exportar como Excel el archivo: ' +
        nombreOriginal
      );
    }

    return respuesta
      .getBlob()
      .setContentType(
        MIME_XLSX
      )
      .setName(
        asegurarExtensionXlsx_(
          nombreOriginal
        )
      );
  }


  // Archivo Excel almacenado en Drive

  const blob =
    archivo.getBlob();

  return blob.setName(
    asegurarExtensionXlsx_(
      nombreOriginal
    )
  );
}


/**
 * Genera un archivo ZIP.
 *
 * @param {GoogleAppsScript.Base.Blob[]} blobs Archivos.
 * @param {string} zipName Nombre del ZIP.
 * @return {Object}
 */
function crearRespuestaZip_(
  blobs,
  zipName
) {
  if (
    !Array.isArray(blobs) ||
    blobs.length === 0
  ) {
    throw new Error(
      'No se encontraron archivos para generar el ZIP.'
    );
  }

  const zip =
    Utilities.zip(
      blobs,
      zipName
    );

  return convertirBlobParaDescarga_(
    zip
  );
}


/**
 * Convierte un Blob en información que puede enviarse al navegador.
 *
 * @param {GoogleAppsScript.Base.Blob} blob Archivo.
 * @return {Object}
 */
function convertirBlobParaDescarga_(blob) {
  const bytes =
    blob.getBytes();

  return {
    nombre:
      blob.getName(),

    mimeType:
      blob.getContentType() ||
      'application/octet-stream',

    base64:
      Utilities.base64Encode(
        bytes
      ),

    tamano:
      bytes.length
  };
}


/**
 * Valida una clave.
 *
 * @param {string} valor Valor recibido.
 * @param {Object} opciones Opciones permitidas.
 * @param {string} etiqueta Nombre del campo.
 * @return {string}
 */
function validarClave_(
  valor,
  opciones,
  etiqueta
) {
  const clave = String(
    valor || ''
  )
    .trim()
    .toUpperCase();

  if (
    !Object.prototype.hasOwnProperty.call(
      opciones,
      clave
    )
  ) {
    throw new Error(
      'El ' +
      etiqueta +
      ' seleccionado no es válido.'
    );
  }

  return clave;
}


/**
 * Verifica que un ID se encuentre configurado.
 *
 * @param {string} fileId ID del archivo.
 * @param {string} descripcion Descripción.
 */
function validarIdConfigurado_(
  fileId,
  descripcion
) {
  if (
    !String(
      fileId || ''
    ).trim()
  ) {
    throw new Error(
      'El archivo de ' +
      descripcion +
      ' todavía no está configurado.'
    );
  }
}


/**
 * Asegura que el archivo termine en .xlsx.
 *
 * @param {string} nombre Nombre original.
 * @return {string}
 */
function asegurarExtensionXlsx_(nombre) {
  const nombreLimpio = String(
    nombre || 'Consolidado'
  ).replace(
    /\.(xlsx|xls|ods|csv)$/i,
    ''
  );

  return nombreLimpio + '.xlsx';
}


/**
 * Convierte BLOQUE_A en Bloque A.
 *
 * @param {string} bloque Bloque.
 * @return {string}
 */
function nombreBloque_(bloque) {
  return String(
    bloque || ''
  )
    .replace(
      /^BLOQUE_/,
      'Bloque '
    )
    .replace(
      /_/g,
      ' '
    );
}


/**
 * Convierte un texto en nombre propio.
 *
 * @param {string} texto Texto.
 * @return {string}
 */
function capitalizar_(texto) {
  const contenido = String(
    texto || ''
  ).toLowerCase();

  return (
    contenido.charAt(0).toUpperCase() +
    contenido.slice(1)
  );
}