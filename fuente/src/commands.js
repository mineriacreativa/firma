/*
 * Firma corporativa de Minería Creativa.
 * Complemento de Outlook con activación por eventos (OnNewMessageCompose).
 * Inserta la firma al abrir un correo nuevo, una respuesta o un reenvío.
 *
 * Los datos de cada persona (nombre, cargo y teléfono móvil) se leen de su perfil en
 * Microsoft Entra ID, con Microsoft Graph y el permiso delegado User.Read. Aquí NO van
 * datos personales. Para cambiar un cargo o un teléfono se edita el perfil en Entra ID.
 *
 * Este es el código fuente. El archivo que se publica es dist/commands.js, que genera
 * build.py con la librería de autenticación (MSAL) incluida: Outlook clásico para Windows
 * exige un solo archivo, sin imports.
 */

import { createNestablePublicClientApplication } from "@azure/msal-browser";

/* ---------- Configuración ---------- */

var CONFIG = {
  // Dirección pública donde están las imágenes. La reemplaza build.py.
  baseUrl: "{{BASE_URL}}",
  // Colores y tipografía de la firma.
  colorNombre: "#db4d42",
  colorLinea: "#fcdd3a",
  colorTexto: "#000000",
  fuente: "Helvetica, Arial, sans-serif",
  // Tamaños de las imágenes en pantalla, en píxeles. build.py calcula el alto del logo.
  logoAncho: {{LOGO_W}},
  logoAlto: {{LOGO_H}},
  // Ancho mínimo del logo en celulares, en píxeles.
  logoMinimo: 130,
  iconoLado: 20,
  // Sitio web que se muestra y a dónde apunta el enlace.
  webTexto: "www.mineriacreativa.cl",
  webUrl: "https://mineriacreativa.cl",
  // Aplicación "Firma corporativa Outlook" en Entra ID. Estos Id. no son secretos.
  idAplicacion: "511ed8a5-27b9-4235-9cab-8559a3e4f5fb",
  idDirectorio: "6edd2d8e-5161-49a7-a9f7-d37af6687871",
  // Si Entra ID no responde en este tiempo, sale la firma sin cargo ni teléfono.
  esperaMaxima: 15000,
  // true solo durante la prueba: agrega una línea gris con el resultado de la lectura.
  modoPrueba: false
};

/* ---------- Construcción de la firma ---------- */

function escaparHtml(texto) {
  return String(texto)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// Acepta "+56 9 1234 5678", "56912345678" o "912345678". Otros formatos se muestran tal cual.
function formatearTelefono(texto) {
  var original = String(texto || "").trim();
  var digitos = original.replace(/[^0-9]/g, "");
  if (!digitos) {
    return null;
  }
  var local = digitos.length === 11 && digitos.indexOf("56") === 0 ? digitos.slice(2) : digitos;
  if (local.length === 9) {
    return {
      visible: "+56 " + local.slice(0, 1) + " " + local.slice(1, 5) + " " + local.slice(5),
      enlace: "tel:+56" + local
    };
  }
  return { visible: original, enlace: "tel:" + (original.charAt(0) === "+" ? "+" : "") + digitos };
}

// Si el correo no cabe en una línea, se corta después de la arroba y no en medio de una palabra.
function correoPartido(correo) {
  var corte = correo.indexOf("@") + 1;
  return sinCortes(correo.slice(0, corte)) + "<wbr>" + sinCortes(correo.slice(corte));
}

function sinCortes(texto) {
  return '<span style="display:inline-block;white-space:nowrap;">' + escaparHtml(texto) + "</span>";
}

// "html" ya debe venir escapado.
function filaContacto(icono, html, href) {
  var lado = CONFIG.iconoLado;
  var estiloEnlace = "color:" + CONFIG.colorTexto + ";text-decoration:none;";
  return (
    "<tr>" +
    '<td valign="middle" style="padding:0 8px 6px 0;width:' + lado + 'px;min-width:' + lado + 'px;">' +
    '<img src="' + CONFIG.baseUrl + "/assets/" + icono + '.png" alt="" width="' + lado + '" height="' + lado +
    '" style="display:block;border:0;width:' + lado + "px;min-width:" + lado + "px;height:" + lado + 'px;">' +
    "</td>" +
    '<td valign="middle" style="padding:0 0 6px 0;font-family:' + CONFIG.fuente +
    ";font-size:14px;line-height:20px;color:" + CONFIG.colorTexto + ';">' +
    '<a href="' + escaparHtml(href) + '" style="' + estiloEnlace + '">' + html + "</a>" +
    "</td>" +
    "</tr>"
  );
}

function construirFirma(usuario, correo) {
  var fuente = "font-family:" + CONFIG.fuente + ";";
  var telefono = formatearTelefono(usuario.celular);

  var tabla = 'cellpadding="0" cellspacing="0" border="0" role="presentation" style="border-collapse:collapse;';

  // Logo y datos siempre lado a lado. En pantallas angostas el logo se achica, pero nunca
  // por debajo de logoMinimo. El min-width va en la celda y en la imagen porque las
  // aplicaciones móviles agregan max-width:100% a las imágenes.
  return (
    "<table " + tabla + fuente + '">' +
    "<tr>" +
    // Columna del logo
    '<td valign="middle" style="padding:0 10px 0 0;min-width:' + CONFIG.logoMinimo + 'px;">' +
    '<img src="' + CONFIG.baseUrl + '/assets/logo.gif" alt="Minería Creativa, TSF Earthworks Solutions" width="' +
    CONFIG.logoAncho + '" height="' + CONFIG.logoAlto + '" style="display:block;border:0;width:' +
    CONFIG.logoAncho + "px;max-width:100%;min-width:" + CONFIG.logoMinimo + 'px;height:auto;">' +
    "</td>" +
    // Columna de datos, con la línea amarilla a la izquierda
    '<td valign="middle" style="border-left:2px solid ' + CONFIG.colorLinea + ';padding:6px 0 0 12px;">' +
    '<div style="' + fuente + "font-size:20px;line-height:24px;color:" + CONFIG.colorNombre + ';">' +
    escaparHtml(usuario.nombre) + "</div>" +
    '<div style="' + fuente + "font-size:15px;line-height:20px;font-style:italic;color:" + CONFIG.colorTexto +
    ';padding:2px 0 10px 0;">' + escaparHtml(usuario.cargo || "") + "</div>" +
    "<table " + tabla + '">' +
    (telefono ? filaContacto("ico-wa", sinCortes(telefono.visible), telefono.enlace) : "") +
    filaContacto("ico-mail", correoPartido(correo), "mailto:" + correo) +
    filaContacto("ico-web", sinCortes(CONFIG.webTexto), CONFIG.webUrl) +
    "</table>" +
    "</td>" +
    "</tr>" +
    "</table>"
  );
}

/* ---------- Datos desde Entra ID ---------- */

var clienteMsal = null;

function obtenerCliente() {
  if (!clienteMsal) {
    clienteMsal = createNestablePublicClientApplication({
      auth: {
        clientId: CONFIG.idAplicacion,
        authority: "https://login.microsoftonline.com/" + CONFIG.idDirectorio
      }
    });
    // Si falla, el próximo correo vuelve a intentarlo.
    clienteMsal.catch(function () { clienteMsal = null; });
  }
  return clienteMsal;
}

async function leerPerfil() {
  var paso = "inicio";
  try {
    var cliente = await obtenerCliente();
    paso = "token";
    var token = await cliente.acquireTokenSilent({ scopes: ["User.Read", "openid", "profile"] });
    paso = "graph";
    var respuesta = await fetch(
      "https://graph.microsoft.com/v1.0/me?$select=displayName,givenName,surname,jobTitle,mobilePhone",
      { headers: { Authorization: "Bearer " + token.accessToken } }
    );
    if (!respuesta.ok) {
      throw new Error("HTTP " + respuesta.status);
    }
    return await respuesta.json();
  } catch (error) {
    var detalle = (error && (error.errorCode || error.code || error.status || error.message)) || String(error);
    throw new Error(paso + ": " + detalle);
  }
}

function conLimite(promesa, milisegundos) {
  return new Promise(function (resolver, rechazar) {
    var reloj = setTimeout(function () { rechazar(new Error("tiempo agotado")); }, milisegundos);
    promesa.then(
      function (valor) { clearTimeout(reloj); resolver(valor); },
      function (error) { clearTimeout(reloj); rechazar(error); }
    );
  });
}

function lineaDePrueba(texto) {
  return CONFIG.modoPrueba
    ? '<div style="font-family:Arial,sans-serif;font-size:11px;color:#888888;padding-top:8px;">[PRUEBA] ' +
      escaparHtml(String(texto).slice(0, 200)) + "</div>"
    : "";
}

/* ---------- Evento de Outlook ---------- */

async function insertarFirma(event) {
  // Nunca dejar el evento sin cerrar: Outlook queda esperando.
  try {
    var cuenta = Office.context.mailbox.userProfile;
    var correo = String(cuenta.emailAddress || "").toLowerCase();
    var usuario = { nombre: cuenta.displayName || correo };
    var resultado;

    try {
      var perfil = await conLimite(leerPerfil(), CONFIG.esperaMaxima);
      usuario = {
        nombre: perfil.givenName && perfil.surname
          ? perfil.givenName + " " + perfil.surname
          : perfil.displayName || usuario.nombre,
        cargo: perfil.jobTitle,
        celular: perfil.mobilePhone
      };
      resultado = "Datos desde Entra ID" +
        (perfil.jobTitle ? "" : " | falta cargo") + (perfil.mobilePhone ? "" : " | falta teléfono");
    } catch (error) {
      resultado = "No se leyó Entra ID (" + error.message + ")";
    }

    Office.context.mailbox.item.body.setSignatureAsync(
      construirFirma(usuario, correo) + lineaDePrueba(resultado),
      { coercionType: "html" },
      function () { event.completed(); }
    );
  } catch (error) {
    event.completed();
  }
}

function onNewMessageComposeHandler(event) {
  insertarFirma(event);
}

Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
