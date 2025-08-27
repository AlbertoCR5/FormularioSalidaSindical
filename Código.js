/**
 * @fileoverview Script para automatizar la generación y envío de documentos de
 * "Salida Sindical" a partir de un formulario de Google Forms.
 * @author AlbertoCR5
 */

/**
 * Define un objeto que actúa como un servicio para manejar todo el proceso
 * de generación y envío de documentos.
 */
const DocumentGenerator = {
    /**
     * Mapeo de los IDs de las plantillas de Google Docs según el tipo de jornada y la fecha.
     * @const
     * @type {Object}
     */
    TEMPLATE_IDS: {
        NORMAL: {
            "Completa": "108j8tMLkZ2WXlvO1kpGYdO55vqQZAC7ZbtZwAtrzFow",
            "Parcial": "1In4XnS-qMgxEj9oQxpEqOOIyUbfS1dCwHhdMTmJHggM",
            "Jornadas Consecutivas (Cursos)": "1xZ5XwsjQGQ2WS_Jrm_JexlwHie-0EjrKtL0GEpk3vHY"
        },
        PASADA: {
            "Completa": "1tXmcEMiF3i0_kj1Ubq8m4luB3DUGMpJFxDa0L10_5pU",
            "Parcial": "1zSjDXQ7OPnQYhejcGKJNfcntn3gxkN4locF-BUE6F-g",
            "Jornadas Consecutivas (Cursos)": "1xZ5XwsjQGQ2WS_Jrm_JexlwHie-0EjrKtL0GEpk3vHY"
        }
    },

    /**
     * Extrae y procesa los datos de la respuesta del formulario.
     * @param {Object} e Objeto de evento del formulario.
     * @returns {Object} Un objeto con los datos del formulario.
     */
    processFormData: function(e) {
        const respuestas = e.response.getItemResponses();
        const fechaSalidaDate = new Date(respuestas[4].getResponse());

        const listaCorreosAdicionales = [];
        for (let i = 8; i < respuestas.length; i++) {
            const respuesta = respuestas[i].getResponse();
            respuesta.split(",").forEach(email => {
                if (isValidEmail(email.trim())) {
                    listaCorreosAdicionales.push(email.trim());
                }
            });
        }

        return {
            fechaEnvio: e.response.getTimestamp(),
            emailEncuestado: e.response.getRespondentEmail(),
            empresa: respuestas[0].getResponse(),
            nombre: respuestas[1].getResponse(),
            apellidos: respuestas[2].getResponse(),
            jornada: respuestas[3].getResponse(),
            fechaSalida: respuestas[4].getResponse(),
            fechaSalidaDate: fechaSalidaDate,
            fechaFin: respuestas.length > 5 ? respuestas[5].getResponse() : "",
            horaInicio: respuestas.length > 6 ? respuestas[6].getResponse() : "",
            horaFin: respuestas.length > 7 ? respuestas[7].getResponse() : "",
            listaCorreosAdicionales: listaCorreosAdicionales
        };
    },

    /**
     * Crea un documento a partir de una plantilla, lo rellena con los datos
     * y lo guarda como PDF en Google Drive.
     * @param {Object} data Los datos del formulario.
     * @returns {GoogleAppsScript.Drive.File} El archivo PDF creado.
     */
    createAndSaveDocument: function(data) {
        const esFechaPasada = data.fechaSalidaDate.getTime() < data.fechaEnvio.getTime();
        const tipoPlantilla = esFechaPasada ? this.TEMPLATE_IDS.PASADA : this.TEMPLATE_IDS.NORMAL;
        const idPlantilla = tipoPlantilla[data.jornada];
        
        if (!idPlantilla) {
            throw new Error(`No se encontró una plantilla para la jornada: ${data.jornada}`);
        }

        const driveFolderId = "1LKmEVCi0CiVjQIvIcLtCH5qmFSKOLWrH";
        const anio = data.fechaSalidaDate.getFullYear();
        const carpetaAnio = obtenerOCrearCarpeta(driveFolderId, `Salidas Sindicales ${anio}`);
        const carpetaEmpresa = obtenerOCrearCarpeta(carpetaAnio.getId(), data.empresa);
        
        const plantilla = DriveApp.getFileById(idPlantilla);
        const doc = plantilla.makeCopy(carpetaEmpresa);
        const documento = DocumentApp.openById(doc.getId());
        const contenido = documento.getBody();

        const placeholders = {
            "{{FechaActual}}": formatearFecha(data.fechaEnvio),
            "{{Nombre}}": data.nombre,
            "{{Apellidos}}": data.apellidos,
            "{{Empresa}}": data.empresa,
            "{{Fecha}}": formatearFecha(data.fechaSalidaDate),
            "{{FechaFin}}": data.fechaFin ? formatearFecha(new Date(data.fechaFin)) : "",
            "{{HoraInicio}}": data.horaInicio,
            "{{HoraFin}}": data.horaFin
        };
        
        for (const key in placeholders) {
            contenido.replaceText(key, placeholders[key]);
        }
        documento.saveAndClose();

        const pdf = doc.getAs("application/pdf");
        const nombreArchivo = `${data.nombre} ${data.apellidos}-${formatearFecha(data.fechaSalidaDate)}.pdf`;
        return carpetaEmpresa.createFile(pdf).setName(nombreArchivo);
    },

    /**
     * Envía correos electrónicos con el documento adjunto.
     * @param {Object} data Los datos del formulario.
     * @param {GoogleAppsScript.Drive.File} archivoPDF El archivo PDF a adjuntar.
     */
    sendEmails: function(data, archivoPDF) {
        const horaActual = new Date().getHours();
        const saludo = horaActual < 12 ? "Buenos días," : "Buenas tardes,";
        const mensajeHtml = `${saludo}
    
    Adjunto encontrarás la salida sindical.
    
    Reciba un cordial saludo.<br><br>`;
        
        const imageLogo = DriveApp.getFileById("10UBKu5GzKaWu5dtFFQXhZI1NRTwX-ZaP").getAs("image/png");
        const logoInline = {"logo" : imageLogo};
        
        const destinatarios = [data.emailEncuestado, ...data.listaCorreosAdicionales];
        destinatarios.forEach(email => {
          MailApp.sendEmail({
            to: email,
            subject: "Salida Sindical",
            htmlBody: mensajeHtml,
            inlineImages: logoInline,
            attachments: [archivoPDF]
          });
        });

        MailApp.sendEmail({
          to: "alberto.fica.sevilla@gmail.com",
          subject: "Copia Salida Sindical",
          body: `Se ha generado una nueva salida sindical para: ${data.nombre} ${data.apellidos}`,
          attachments: [archivoPDF]
        });
    }
};

/**
 * Función principal que se activa al enviar un formulario de Google Forms.
 *
 * @param {Object} e Objeto de evento que contiene la respuesta del formulario.
 */
function generarSalidaSindical(e) {
  try {
    Logger.log("--- Inicio del proceso de generación de Salida Sindical ---");

    if (!e || !e.response || e.response.getItemResponses().length < 5) {
      Logger.log('ERROR: No se ha recibido una respuesta válida o suficiente del formulario.');
      return;
    }
    
    const formData = DocumentGenerator.processFormData(e);
    if (!formData.emailEncuestado || !formData.empresa || !formData.nombre || !formData.apellidos || !formData.jornada || !formData.fechaSalida) {
      Logger.log('ERROR: Faltan campos obligatorios en el formulario.');
      return;
    }

    const archivoPDF = DocumentGenerator.createAndSaveDocument(formData);
    DocumentGenerator.sendEmails(formData, archivoPDF);

    Logger.log("--- Proceso completado con éxito. ---");
  } catch (error) {
    Logger.log(`ERROR: Se produjo un error al procesar el formulario: ${error.message}`);
  }
}

/**
 * Busca una carpeta en Google Drive por nombre dentro de una carpeta padre.
 * Si no la encuentra, la crea.
 *
 * @param {string} parentId ID de la carpeta padre.
 * @param {string} nombre Nombre de la carpeta a buscar o crear.
 * @returns {GoogleAppsScript.Drive.Folder} El objeto de la carpeta encontrada o creada.
 */
function obtenerOCrearCarpeta(parentId, nombre) {
  const parentFolder = DriveApp.getFolderById(parentId);
  const carpetas = parentFolder.getFoldersByName(nombre);
  return carpetas.hasNext() ? carpetas.next() : parentFolder.createFolder(nombre);
}

/**
 * Formatea un objeto Date en una cadena de texto en español.
 *
 * @param {Date} fecha Objeto Date a formatear.
 * @returns {string} La fecha formateada en el formato "dd de mes de yyyy".
 */
function formatearFecha(fecha) {
  const meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
  const dia = fecha.getDate();
  const mes = meses[fecha.getMonth()];
  const anio = fecha.getFullYear();
  const diaFormateado = dia < 10 ? `0${dia}` : dia;
  return `${diaFormateado} de ${mes} de ${anio}`;
}

/**
 * Valida si una cadena de texto tiene un formato de correo electrónico válido.
 *
 * @param {string} email La cadena a validar.
 * @returns {boolean} Verdadero si es un email válido, falso en caso contrario.
 */
function isValidEmail(email) {
  return email && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}
