// Configuración de la página. El mismo archivo sirve para los dos entornos:
//   pruebas    → matefer100.github.io/dashboard-medex   (Google personal)
//   producción → medexpert-ec.github.io/dashboard-medexpert (Google de MedExpert)
const ENTORNO = /^matefer100\./i.test(location.hostname) ? 'pruebas' : 'produccion';

// Acceso con clave por dispensario. Si SERVICIO_URL queda vacío, la página funciona en modo
// abierto y lee las hojas compartidas "con el enlace".
const SERVICIO_URL = {
  pruebas: 'https://script.google.com/macros/s/AKfycbwwUbc77mNdaG-3OxyuH1koo4oBE5QILIS48Uo0WxAV43s8P2QVH2ebnm7QZzx9JMVGpA/exec',
  produccion:'https://script.google.com/macros/s/AKfycbxZnG9w5kernKtUgYRvoxP6n7uBeF64HT0oL_G52pP4B4ZgXHQMY7ooGRlo3URcDVxJ/exec',
}[ENTORNO];

// Modo abierto (el de hoy en producción):
// hoja "Clientes_Dashboard (no editar)" en GESTION DISPENSARIOS, compartida "Cualquier persona con el enlace: Lector".
const CLIENTES_URL='https://docs.google.com/spreadsheets/d/1YiPzgKtM-0rIbpkIpWBgCUAWmmI8rLXSI7xD2ssdUfw/export?format=csv&gid=0';
// Respaldo para Confiteca si la lista no carga
const DATA_URL='https://docs.google.com/spreadsheets/d/1QljIBf_9G8miItezOvtoUwhFHutzZ8Tfg28FawcazTs/export?format=csv&gid=0';
