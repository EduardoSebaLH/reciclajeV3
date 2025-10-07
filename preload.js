const { contextBridge, ipcRenderer } = require("electron");
/*
- contextBridge: permite exponer funciones al window del renderer de forma segura.
- ipcRenderer: canal de comunicación desde el renderer hacia el proceso principal.
*/


contextBridge.exposeInMainWorld("api", {
  // Compras
  guardarCompra: (compra) => ipcRenderer.invoke("guardar-compra", compra),
  obtenerCompras: () => ipcRenderer.invoke("obtener-compras"),
  eliminarCompra: (id) => ipcRenderer.invoke("eliminar-compra", id),
  exportarExcel: () => ipcRenderer.invoke("exportar-compras"),

  // Ventas
  guardarVenta: (venta) => ipcRenderer.invoke("guardar-venta", venta),
  obtenerVentas: () => ipcRenderer.invoke("obtener-ventas"),
  eliminarVenta: (id) => ipcRenderer.invoke("eliminar-venta", id),
  exportarVentas: () => ipcRenderer.invoke("exportar-ventas")
});
/*
- Se crea un objeto api accesible desde window.api en el frontend.
- Esto evita que el renderer tenga acceso directo a Node.js, lo que mejora la seguridad.
*/
