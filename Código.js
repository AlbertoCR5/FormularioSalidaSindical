/**
 * Función principal que se activa al enviar un formulario de "Salida Sindical".
 * Genera un documento a partir de una plantilla según los datos del formulario,
 * lo guarda como PDF en Google Drive y lo envía por correo.
 */
function generarSalidaSindical(e) {
  try {
    Logger.log("Inicio de la función");

    if (!e || !e.response) {
      Logger.log('No se ha recibido una respuesta válida del formulario.');
      return;
    }

    var respuestas = e.response.getItemResponses();
    Logger.log("Respuestas del formulario: " + respuestas.map(r => r.getResponse()));

    if (respuestas.length < 5) {
      Logger.log('Error: No se recibieron suficientes respuestas.');
      return;
    }

    // Obtener la fecha de envío del formulario
    var fechaEnvio = e.response.getTimestamp();
    var fechaActual = formatearFecha(fechaEnvio);

    var emailUsuario = "alberto.fica.sevilla@gmail.com";
    var emailEncuestado = e.response.getRespondentEmail();
    var empresa = respuestas[0].getResponse();
    var nombre = respuestas[1].getResponse();
    var apellidos = respuestas[2].getResponse();
    var jornada = respuestas[3].getResponse();
    
    var fechaSalida = respuestas[4].getResponse();
    var fechaSalidaDate = new Date(fechaSalida); // Convertir a Date
    var fechaSalidaFormateada = formatearFecha(fechaSalidaDate);

    var fechaFin = respuestas.length > 5 ? respuestas[5].getResponse() : "";
    var fechaFinFormateada = fechaFin ? formatearFecha(new Date(fechaFin)) : "";
    
    var horaInicio = respuestas.length > 5 ? respuestas[5].getResponse() : "";
    var horaFin = respuestas.length > 6 ? respuestas[6].getResponse() : "";

    // Buscar emails adicionales en las posiciones 5, 6 y 7
    
    var listaCorreosAdicionales = [];

    for (var i = 5; i <= 7 && i < respuestas.length; i++) {
      var respuesta = respuestas[i].getResponse();
      
      // Separar por comas en caso de múltiples correos
      var posiblesCorreos = respuesta.split(",").map(email => email.trim());

      posiblesCorreos.forEach(function(email) {
        if (isValidEmail(email)) {
          listaCorreosAdicionales.push(email);
        }
      });
    }


    if (!emailEncuestado || !empresa || !nombre || !apellidos || !jornada || !fechaSalida) {
      Logger.log('Error: Campos obligatorios vacíos.');
      return;
    }

    Logger.log("Procesando plantilla...");
    var idPlantilla;
    
    // Selección de plantilla según la fecha de salida
    if (fechaSalidaDate.getTime() < fechaEnvio.getTime()) {
      // Plantillas para fechas pasadas
      if (jornada === "Completa") {
        idPlantilla = "1tXmcEMiF3i0_kj1Ubq8m4luB3DUGMpJFxDa0L10_5pU";
      } else if (jornada === "Parcial") {
        idPlantilla = "1zSjDXQ7OPnQYhejcGKJNfcntn3gxkN4locF-BUE6F-g";
      } else if (jornada === "Jornadas Consecutivas (Cursos)") {
      idPlantilla = "1xZ5XwsjQGQ2WS_Jrm_JexlwHie-0EjrKtL0GEpk3vHY";
      } else {
        Logger.log('Error: Tipo de jornada no válido.');
        return;
      }
    } else {
      // Plantillas normales
      if (jornada === "Completa") {
        idPlantilla = "108j8tMLkZ2WXlvO1kpGYdO55vqQZAC7ZbtZwAtrzFow";
      } else if (jornada === "Parcial") {
        idPlantilla = "1In4XnS-qMgxEj9oQxpEqOOIyUbfS1dCwHhdMTmJHggM";
      } else if (jornada === "Jornadas Consecutivas (Cursos)") {
        idPlantilla = "1xZ5XwsjQGQ2WS_Jrm_JexlwHie-0EjrKtL0GEpk3vHY";
      } else {
        Logger.log('Error: Tipo de jornada no válido.');
        return;
      }
    }

    var driveFolderId = "1LKmEVCi0CiVjQIvIcLtCH5qmFSKOLWrH";
    var anio = fechaSalidaDate.getFullYear();
    var carpetaAnio = obtenerOCrearCarpeta(driveFolderId, "Salidas Sindicales " + anio);
    var carpetaEmpresa = obtenerOCrearCarpeta(carpetaAnio.getId(), empresa);

    Logger.log("Creando documento...");
    var plantilla;
    try {
      plantilla = DriveApp.getFileById(idPlantilla);
    } catch (error) {
      Logger.log("Error: No se pudo obtener la plantilla con ID: " + idPlantilla);
      return;
    }

    var doc = plantilla.makeCopy(carpetaEmpresa);
    var docId = doc.getId();
    var documento = DocumentApp.openById(docId);
    var contenido = documento.getBody();
    
    contenido.replaceText("{{FechaActual}}", fechaActual);
    contenido.replaceText("{{Nombre}}", nombre);
    contenido.replaceText("{{Apellidos}}", apellidos);
    contenido.replaceText("{{Empresa}}", empresa);
    contenido.replaceText("{{Fecha}}", fechaSalidaFormateada);
    contenido.replaceText("{{FechaFin}}", fechaFinFormateada);
    contenido.replaceText("{{HoraInicio}}", horaInicio);
    contenido.replaceText("{{HoraFin}}", horaFin);

    documento.saveAndClose();

    Logger.log("Generando PDF...");
    var pdf = doc.getAs("application/pdf");
    var nombreArchivo = nombre + " " + apellidos + "-" + fechaSalidaFormateada + ".pdf";
    var archivoPDF = carpetaEmpresa.createFile(pdf).setName(nombreArchivo);

    // Determinar si es "Buenos días" o "Buenas tardes"
    var horaActual = new Date().getHours();
    var saludo = horaActual < 12 ? "Buenos días," : "Buenas tardes,";

    // Crear el cuerpo del mensaje personalizado
    var mensaje = saludo + "\n\n\nAdjunto encontrarás la salida sindical,\n\n\nReciba un cordial saludo.<br><br>";

    // Obtener la imagen del logo
    var image = DriveApp.getFileById("10UBKu5GzKaWu5dtFFQXhZI1NRTwX-ZaP").getAs("image/png");
    var logo = {"logo" : image};

    Logger.log("Enviando correos...");
    var destinatarios = [emailEncuestado].concat(listaCorreosAdicionales);

    destinatarios.forEach(function (email) {
      MailApp.sendEmail({
        to: email,
        subject: "Salida Sindical",
        htmlBody: mensaje,
        inlineImages: logo,
        attachments: [archivoPDF]
      });
    });

    MailApp.sendEmail({
      to: emailUsuario,
      subject: "Copia Salida Sindical",
      body: "Se ha generado una nueva salida sindical.",
      attachments: [archivoPDF]
    });

    Logger.log("Función completada con éxito.");
  } catch (error) {
    Logger.log('Error al procesar la respuesta del formulario: ' + error.message);
  }
}

function obtenerOCrearCarpeta(parentId, nombre) {
  var parentFolder = DriveApp.getFolderById(parentId);
  var carpetas = parentFolder.getFoldersByName(nombre);
  return carpetas.hasNext() ? carpetas.next() : parentFolder.createFolder(nombre);
}

// Función para formatear fechas en "dd de mes en castellano de yyyy"
function formatearFecha(fecha) {
  var meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
  var dia = fecha.getDate();
  var mes = meses[fecha.getMonth()];
  var anio = fecha.getFullYear();

  // Asegurar que el día tenga dos dígitos
  var diaFormateado = dia < 10 ? "0" + dia : dia;

  return diaFormateado + " de " + mes + " de " + anio;
}

function isValidEmail(email) {
  return email && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}