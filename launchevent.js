/*
 * Aviso de desconexión laboral - complemento de Outlook (Smart Alerts / OnMessageSend)
 *
 * Versión 2.0: ALERTA ANTES DE ENVIAR.
 * Si el correo se envía fuera del horario laboral, Outlook muestra una alerta
 * con el mensaje y dos botones:
 *   - "Enviar de todos modos"  -> el correo se envía (sin modificar el contenido)
 *   - "No enviar"              -> el correo vuelve al borrador
 * Dentro del horario, el correo se envía normal sin ninguna alerta.
 *
 * Fuera de horario = antes de HORA_INICIO, después de HORA_FIN, o sábado/domingo.
 * Se usa la hora del equipo del usuario.
 *
 * Requiere en el manifiesto: SendMode="PromptUser".
 */

// ====== CONFIGURACIÓN ======
var HORA_INICIO = { h: 7, m: 45 };   // 7:45 a.m.
var HORA_FIN = { h: 17, m: 15 };     // 5:15 p.m.

// Texto de la alerta (máximo 500 caracteres). {HORARIO} se reemplaza por el horario configurado.
var MENSAJE_ALERTA =
  "La empresa respeta tu jornada laboral y tu derecho a la desconexión. " +
  "Estás enviando este correo fuera del horario laboral ({HORARIO}, lunes a viernes). " +
  "Si decides enviarlo, el envío es voluntario y bajo tu responsabilidad.";

var TIEMPO_LIMITE_MS = 8000; // red de seguridad: si algo falla, se deja enviar
// ===========================

function log(msg) {
  try { console.log("[AvisoDesconexion] " + msg); } catch (e) {}
}

function formatoHora(h, m) {
  var sufijo = h < 12 ? "a.m." : "p.m.";
  var h12 = h % 12;
  if (h12 === 0) { h12 = 12; }
  return h12 + ":" + (m < 10 ? "0" + m : m) + " " + sufijo;
}

var TEXTO_HORARIO = formatoHora(HORA_INICIO.h, HORA_INICIO.m) + " a " + formatoHora(HORA_FIN.h, HORA_FIN.m);

log("script cargado v2.0 (alerta) | horario " + TEXTO_HORARIO);

// Obligatorio: indica a Outlook que el complemento terminó de inicializarse.
Office.onReady(function (info) {
  log("onReady OK | host: " + (info && info.host) + " | plataforma: " + (info && info.platform));
});

function esFueraDeHorario(fecha) {
  var dia = fecha.getDay(); // 0 = domingo, 6 = sábado
  if (dia === 0 || dia === 6) {
    return true;
  }
  var minutos = fecha.getHours() * 60 + fecha.getMinutes();
  var inicio = HORA_INICIO.h * 60 + HORA_INICIO.m;
  var fin = HORA_FIN.h * 60 + HORA_FIN.m;
  return minutos < inicio || minutos > fin;
}

function onMessageSendHandler(event) {
  var terminado = false;

  function terminar(opciones, motivo) {
    if (terminado) { return; }
    terminado = true;
    log("fin: " + motivo);
    event.completed(opciones);
  }

  setTimeout(function () {
    terminar({ allowEvent: true }, "tiempo limite alcanzado");
  }, TIEMPO_LIMITE_MS);

  try {
    var ahora = new Date();
    var fuera = esFueraDeHorario(ahora);
    log("handler llamado " + ahora.toString() + " | fuera de horario: " + fuera);

    if (!fuera) {
      terminar({ allowEvent: true }, "dentro del horario, se envia sin alerta");
      return;
    }

    // allowEvent:false + SendMode PromptUser = Outlook muestra la alerta con
    // "Enviar de todos modos" y "No enviar". La decisión la toma el usuario.
    terminar(
      {
        allowEvent: false,
        errorMessage: MENSAJE_ALERTA.replace("{HORARIO}", TEXTO_HORARIO)
      },
      "fuera del horario, se muestra la alerta"
    );
  } catch (e) {
    terminar({ allowEvent: true }, "error: " + e);
  }
}

// Conecta el nombre declarado en el manifiesto con la función.
try {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
  log("associate OK");
} catch (e) {
  log("associate FALLO: " + e);
}
