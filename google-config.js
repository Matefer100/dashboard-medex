// Configuración de la página. El mismo archivo sirve para los dos entornos:
//   pruebas    → matefer100.github.io/dashboard-medex   (Google personal)
//   producción → medexpert-ec.github.io/dashboard-medexpert (Google de MedExpert)
const ENTORNO = /^matefer100\./i.test(location.hostname) ? 'pruebas' : 'produccion';

// Acceso seguro (inicio de sesión con Google). Si SERVICIO_URL o GOOGLE_CLIENT_ID quedan vacíos,
// la página funciona en modo abierto y lee las hojas compartidas "con el enlace".
const SERVICIO_URL = {
  pruebas: '',      // URL de la aplicación web de Apps Script (termina en /exec)
  produccion: '',
}[ENTORNO];
const GOOGLE_CLIENT_ID = {
  pruebas: '',      // ID de cliente OAuth (termina en .apps.googleusercontent.com)
  produccion: '',
}[ENTORNO];

// Modo abierto (el de hoy en producción):
// hoja "Clientes_Dashboard (no editar)" en GESTION DISPENSARIOS, compartida "Cualquier persona con el enlace: Lector".
const CLIENTES_URL='https://docs.google.com/spreadsheets/d/1YiPzgKtM-0rIbpkIpWBgCUAWmmI8rLXSI7xD2ssdUfw/export?format=csv&gid=0';
// Respaldo para Confiteca si la lista no carga
const DATA_URL='https://docs.google.com/spreadsheets/d/1QljIBf_9G8miItezOvtoUwhFHutzZ8Tfg28FawcazTs/export?format=csv&gid=0';
