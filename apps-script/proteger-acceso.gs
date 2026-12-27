/**
 * Protege la hoja de gastos con una clave.
 *
 * La URL del Apps Script es accesible para cualquiera que la tenga. Este
 * archivo comprueba la clave antes de leer o escribir nada; sin ella (o si
 * todavía no se ha creado ninguna) no se devuelve ningún dato.
 *
 * Instalación, en el proyecto de Apps Script de la hoja:
 *   1. En tu código actual, cambia el nombre de las funciones:
 *        function doGet(   →  function doGetGastos_(
 *        function doPost(  →  function doPostGastos_(   (solo si existe)
 *   2. Crea un archivo nuevo (+ → Secuencia de comandos), pega esto y guarda.
 *   3. Elige «crearClave» arriba, pulsa Ejecutar y copia la clave del registro.
 *   4. Implementar → Gestionar implementaciones → lápiz → Versión: Nueva
 *      versión → Implementar. La URL no cambia. Archiva las demás
 *      implementaciones activas: seguirían funcionando sin clave.
 *
 * La clave vive en las propiedades del script. No la escribas en el código.
 */

var PROPIEDAD_CLAVE_ = 'CLAVE_GASTOS';

function doGet(e) {
  if (!claveCorrecta_(e)) return sinPermiso_();
  return doGetGastos_(e);
}

function doPost(e) {
  if (!claveCorrecta_(e)) return sinPermiso_();
  if (typeof doPostGastos_ !== 'function') {
    return respuestaJson_({ status: 'error', message: 'Este script no admite envíos POST' });
  }
  return doPostGastos_(e);
}

/**
 * Crea la clave y la muestra en el registro. Si ya existe, muestra la misma.
 * Para cambiarla: borra CLAVE_GASTOS en Configuración del proyecto →
 * Propiedades de la secuencia de comandos, y ejecuta esto otra vez.
 */
function crearClave() {
  var propiedades = PropertiesService.getScriptProperties();
  var clave = propiedades.getProperty(PROPIEDAD_CLAVE_);
  if (!clave) {
    clave = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    propiedades.setProperty(PROPIEDAD_CLAVE_, clave);
  }
  console.log('Tu clave: ' + clave);
}

function claveCorrecta_(e) {
  var esperada = PropertiesService.getScriptProperties().getProperty(PROPIEDAD_CLAVE_);
  var recibida = e && e.parameter && e.parameter.clave;
  return Boolean(esperada) && recibida === esperada;
}

function sinPermiso_() {
  return respuestaJson_({ status: 'unauthorized' });
}

function respuestaJson_(datos) {
  return ContentService.createTextOutput(JSON.stringify(datos))
    .setMimeType(ContentService.MimeType.JSON);
}
