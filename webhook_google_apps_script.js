/**
 * Google Apps Script — Webhook receptor para ElevenLabs Conversational AI
 * Recibe datos post-conversación, extrae datos del lead de la transcripción
 * y los guarda en columnas separadas.
 *
 * ACTUALIZACIÓN: Reemplaza el código anterior en Apps Script.
 * Luego ve a "Implementar" > "Administrar implementaciones" > edita la existente
 * y selecciona "Nueva versión". Clic en "Implementar".
 * (La URL se mantiene igual, no necesitas cambiarla en ElevenLabs)
 */

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.openById('1xS6pzL07ybuSrEdAQGTpL3qBlDcIpBm5TbLN8OZ9lXc').getActiveSheet();

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "Fecha/Hora",
        "ID Conversación",
        "Duración (seg)",
        "Nombre",
        "Teléfono/WhatsApp",
        "Correo",
        "Idioma de Interés",
        "Nivel Actual",
        "Horario Preferido",
        "Modalidad",
        "Motivo",
        "Sede",
        "Resumen",
        "Transcripción"
      ]);
      sheet.getRange(1, 1, 1, 14).setFontWeight("bold");
    }

    var payload = JSON.parse(e.postData.contents);
    var data = payload.data || payload;

    var conversationId = data.conversation_id || data.id || "N/A";

    var duration = "N/A";
    if (data.metadata && data.metadata.call_duration_secs) {
      duration = data.metadata.call_duration_secs;
    } else if (data.call_duration_secs) {
      duration = data.call_duration_secs;
    }

    var transcript = "";
    var clientMessages = [];
    if (data.transcript && Array.isArray(data.transcript)) {
      transcript = data.transcript.map(function(msg) {
        var role = msg.role === "agent" ? "Sofía" : "Cliente";
        var text = msg.message || msg.text || "";
        if (msg.role !== "agent") clientMessages.push(text);
        return role + ": " + text;
      }).join("\n");
    } else if (typeof data.transcript === "string") {
      transcript = data.transcript;
    }

    var summary = "";
    if (data.analysis && data.analysis.summary) {
      summary = data.analysis.summary;
    } else if (data.summary) {
      summary = data.summary;
    }

    var allClientText = clientMessages.join(" ");
    var fullTranscript = transcript;

    var nombre = extractData(fullTranscript, allClientText, "nombre");
    var telefono = extractData(fullTranscript, allClientText, "telefono");
    var correo = extractData(fullTranscript, allClientText, "correo");
    var idioma = extractData(fullTranscript, allClientText, "idioma");
    var nivel = extractData(fullTranscript, allClientText, "nivel");
    var horario = extractData(fullTranscript, allClientText, "horario");
    var modalidad = extractData(fullTranscript, allClientText, "modalidad");
    var motivo = extractData(fullTranscript, allClientText, "motivo");
    var sede = extractData(fullTranscript, allClientText, "sede");

    var now = new Date();
    var fecha = Utilities.formatDate(now, "America/Bogota", "yyyy-MM-dd HH:mm:ss");

    sheet.appendRow([
      fecha,
      conversationId,
      duration,
      nombre,
      telefono,
      correo,
      idioma,
      nivel,
      horario,
      modalidad,
      motivo,
      sede,
      summary,
      transcript
    ]);

    if (telefono) {
      try { sendWhatsApp(telefono, nombre, idioma, sede, summary); } catch (waErr) {}
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function sendWhatsApp(telefono, nombre, idioma, sede, resumen) {
  var props = PropertiesService.getScriptProperties();
  var sid = props.getProperty("TWILIO_SID");
  var token = props.getProperty("TWILIO_TOKEN");
  var fromNumber = props.getProperty("TWILIO_WHATSAPP_FROM") || "+14155238886";

  if (!sid || !token) return;

  var to = telefono.replace(/[\s\-]/g, "");
  if (to.indexOf("+") !== 0) {
    to = "+57" + to;
  }

  var saludo = nombre ? ("Hola " + nombre + "!") : "Hola!";
  var msg = saludo + " Gracias por comunicarte con Cambridge Academy of Languages.\n\n";

  if (resumen) {
    msg += "Resumen de tu consulta:\n" + resumen + "\n\n";
  }

  if (idioma) {
    msg += "Idioma de interés: " + idioma + "\n";
  }
  if (sede) {
    msg += "Sede: " + sede + "\n";
  }

  msg += "\nUn asesor se pondrá en contacto contigo pronto. Si tienes más preguntas, responde a este mensaje.\n";
  msg += "\nCambridge Academy of Languages - Pasto";

  var url = "https://api.twilio.com/2010-04-01/Accounts/" + sid + "/Messages.json";

  var options = {
    method: "post",
    headers: {
      "Authorization": "Basic " + Utilities.base64Encode(sid + ":" + token)
    },
    payload: {
      "From": "whatsapp:" + fromNumber,
      "To": "whatsapp:" + to,
      "Body": msg
    },
    muteHttpExceptions: true
  };

  UrlFetchApp.fetch(url, options);
}

function setupTwilio(accountSid, authToken, whatsappFrom) {
  var props = PropertiesService.getScriptProperties();
  props.setProperty("TWILIO_SID", accountSid);
  props.setProperty("TWILIO_TOKEN", authToken);
  if (whatsappFrom) {
    props.setProperty("TWILIO_WHATSAPP_FROM", whatsappFrom);
  }
  return "Twilio configurado correctamente";
}

function extractData(fullTranscript, clientText, field) {
  var value = "";
  try {
    switch (field) {
      case "nombre":
        var nameMatch = clientText.match(/(?:me llamo|mi nombre es|soy)\s+([A-ZÁÉÍÓÚÑ][a-záéíóúñ]+(?:\s+[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+)*)/i);
        if (nameMatch) {
          value = nameMatch[1];
        } else {
          var ctxMatch = fullTranscript.match(/Cliente:\s*(?:hola[,.]?\s*)?(?:me llamo|mi nombre es|soy)\s+([A-ZÁÉÍÓÚÑ][a-záéíóúñ]+(?:\s+[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+)*)/i);
          if (ctxMatch) {
            value = ctxMatch[1];
          } else {
            var simpleMatch = clientText.match(/^([A-ZÁÉÍÓÚÑ][a-záéíóúñ]+(?:\s+[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+)?)$/m);
            if (simpleMatch) value = simpleMatch[1];
          }
        }
        break;

      case "telefono":
        var phoneMatch = clientText.match(/(\+?\d[\d\s\-]{7,14}\d)/);
        if (phoneMatch) value = phoneMatch[1].replace(/\s+/g, "");
        break;

      case "correo":
        var emailMatch = clientText.match(/([a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,})/);
        if (emailMatch) value = emailMatch[1];
        break;

      case "idioma":
        var idiomas = ["inglés", "francés", "alemán", "italiano", "portugués", "español"];
        for (var j = 0; j < idiomas.length; j++) {
          if (clientText.toLowerCase().indexOf(idiomas[j]) !== -1) {
            value = idiomas[j].charAt(0).toUpperCase() + idiomas[j].slice(1);
            break;
          }
        }
        break;

      case "nivel":
        var niveles = ["cero", "nada", "básico", "principiante", "intermedio", "avanzado", "algo", "poco"];
        for (var k = 0; k < niveles.length; k++) {
          if (clientText.toLowerCase().indexOf(niveles[k]) !== -1) {
            value = niveles[k].charAt(0).toUpperCase() + niveles[k].slice(1);
            break;
          }
        }
        break;

      case "horario":
        var horarios = ["mañana", "tarde", "noche", "sábado", "sábados", "fin de semana", "entre semana"];
        var found = [];
        for (var l = 0; l < horarios.length; l++) {
          if (clientText.toLowerCase().indexOf(horarios[l]) !== -1) {
            found.push(horarios[l]);
          }
        }
        value = found.join(", ");
        break;

      case "modalidad":
        var mods = ["presencial", "virtual", "personalizado", "personalizada", "grupal", "grupo"];
        for (var n = 0; n < mods.length; n++) {
          if (clientText.toLowerCase().indexOf(mods[n]) !== -1) {
            value = mods[n].charAt(0).toUpperCase() + mods[n].slice(1);
            break;
          }
        }
        break;

      case "motivo":
        var motivos = ["trabajo", "viaje", "estudiar", "estudio", "beca", "certificación", "certificado", "examen", "migrar", "emigrar"];
        for (var p = 0; p < motivos.length; p++) {
          if (clientText.toLowerCase().indexOf(motivos[p]) !== -1) {
            value = motivos[p].charAt(0).toUpperCase() + motivos[p].slice(1);
            break;
          }
        }
        break;

      case "sede":
        var sedes = ["principal", "bolívar", "bolivar", "kids", "ipiales"];
        for (var q = 0; q < sedes.length; q++) {
          if (clientText.toLowerCase().indexOf(sedes[q]) !== -1) {
            value = sedes[q].charAt(0).toUpperCase() + sedes[q].slice(1);
            break;
          }
        }
        break;
    }
  } catch (err) {
    value = "";
  }
  return value;
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "health";

  if (action === "lookup") {
    return lookupCliente(e.parameter.phone || "");
  }

  return ContentService
    .createTextOutput(JSON.stringify({ status: "ok", message: "Webhook activo" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function lookupCliente(phone) {
  try {
    if (!phone || phone.length < 7) {
      return ContentService
        .createTextOutput(JSON.stringify({ found: false, reason: "Número no proporcionado o muy corto" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var sheet = SpreadsheetApp.openById('1xS6pzL07ybuSrEdAQGTpL3qBlDcIpBm5TbLN8OZ9lXc').getActiveSheet();
    var data = sheet.getDataRange().getValues();

    if (data.length <= 1) {
      return ContentService
        .createTextOutput(JSON.stringify({ found: false, reason: "Sin registros" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var phoneLimpio = phone.replace(/[\s\-\+]/g, "");
    var llamadasPrevias = [];

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var telRegistrado = String(row[4]).replace(/[\s\-\+]/g, "");
      if (telRegistrado && (telRegistrado === phoneLimpio || telRegistrado.indexOf(phoneLimpio) !== -1 || phoneLimpio.indexOf(telRegistrado) !== -1)) {
        llamadasPrevias.push({
          fecha: String(row[0]),
          nombre: String(row[3]),
          idioma: String(row[6]),
          nivel: String(row[7]),
          horario: String(row[8]),
          modalidad: String(row[9]),
          motivo: String(row[10]),
          sede: String(row[11]),
          resumen: String(row[12])
        });
      }
    }

    if (llamadasPrevias.length === 0) {
      return ContentService
        .createTextOutput(JSON.stringify({ found: false, total_llamadas: 0 }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var ultima = llamadasPrevias[llamadasPrevias.length - 1];

    return ContentService
      .createTextOutput(JSON.stringify({
        found: true,
        total_llamadas: llamadasPrevias.length,
        nombre: ultima.nombre,
        idioma_interes: ultima.idioma,
        nivel: ultima.nivel,
        horario_preferido: ultima.horario,
        modalidad: ultima.modalidad,
        motivo: ultima.motivo,
        sede: ultima.sede,
        ultima_fecha: ultima.fecha,
        resumen_ultima: ultima.resumen
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ found: false, error: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
