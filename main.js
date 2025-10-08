const { app, BrowserWindow, ipcMain } = require("electron");
/*require("electron") importa el módulo principal de Electron.
- app: controla el ciclo de vida de la aplicación.
- BrowserWindow: crea ventanas con contenido web.
- ipcMain: canal de comunicación entre procesos (main ↔ renderer).*/
const path = require("path");
/*- Importa el módulo path de Node.js.
- Sirve para construir rutas de archivos de forma segura y multiplataforma (Windows/Linux/macOS).*/
const Database = require("better-sqlite3");
// better-sqlite3: base de datos SQLite rápida y sin promesas.

// Inicializar bases de datos con rutas seguras
const dbCompras = new Database(path.join(__dirname, "data/compras.db"));
const dbVentas = new Database(path.join(__dirname, "data/ventas.db"));
/*- Se crean dos conexiones SQLite: una para compras y otra para ventas.
  - __dirname asegura que la ruta sea relativa al archivo actual, evitando errores por ubicación.*/

// Crear tabla de compras
dbCompras.prepare(`
  CREATE TABLE IF NOT EXISTS compras (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre TEXT,
    rut TEXT,
    direccion TEXT,
    fecha TEXT,
    fechaIngreso TEXT,
    facturada INTEGER,
    materiales TEXT,
    total INTEGER
  );
`).run();

// Crear tabla de ventas
dbVentas.prepare(`
  CREATE TABLE IF NOT EXISTS ventas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre TEXT,
    rut TEXT,
    direccion TEXT,
    fecha TEXT,
    folio TEXT,
    facturada INTEGER,
    materiales TEXT,
    total INTEGER
  );
`).run();

// Manejador para guardar compras
ipcMain.handle("guardar-compra", async (event, datos) => {
  /* - ipcMain.handle define un manejador asíncrono que espera una solicitud desde el frontend.
     - "guardar-compra"nombre del canal que debe coincidir con el que se usa en el renderer.
     - event: información del canal (no se usa aquí).
     - datos: objeto que contiene toda la información de la compra enviada desde el frontend.
  */
  try {
    const insert = dbCompras.prepare(`
      INSERT INTO compras (nombre, rut, direccion, fecha, fechaIngreso, materiales, total, facturada)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `);
    /* - dbCompras.prepare crea una consulta SQL parametrizada para insertar una compra.
       - Los signos ? son placeholders que se reemplazan con los valores reales.
       - Esto evita inyecciones SQL y mejora la seguridad.
    */
   // Ejecutar la inserción con los datos proporcionados
    const result = insert.run( //ejecuta la consulta con los valores reales.
      datos.nombre, //datos que vienen del frontend
      datos.rut, //datos que vienen del frontend
      datos.direccion,
      datos.fecha,
      datos.fechaIngreso || new Date().toISOString(), //si no viene fechaIngreso, usa la fecha actual en formato ISO
      JSON.stringify(datos.materiales), //convierte el array de materiales a una cadena JSON para almacenarlo en la base de datos
      datos.total,
      datos.facturada ? 1 : 0 //Convierte el booleano en entero (SQLite no tiene tipo booleano nativo).
    );
    return { ok: true, id: result.lastInsertRowid }; //retorna un objeto indicando éxito
  } catch (err) {
    console.error("❌ Error al guardar en compras.db:", err.message);
    return { ok: false, error: err.message };
  }
});

ipcMain.handle("guardar-venta", (event, venta) => {
  /* - ipcMain.handle("guardar-venta"): define un manejador asíncrono que responde a una solicitud desde el frontend.
     - "guardar-venta": nombre del canal que debe coincidir con el que se usa en el renderer.
     - event: información del canal (no se usa aquí).
     - venta: objeto que c
     
     
     ontiene toda la información de la venta enviada desde el frontend.    
  */
  try {
    const stmt = dbVentas.prepare(`
      INSERT INTO ventas (nombre, rut, direccion, fecha, fechaIngreso, folio, facturada, materiales, total)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);
    /* - dbVentas.prepare crea una consulta SQL parametrizada para insertar una venta.
       - Los signos ? son placeholders que se reemplazan con los valores reales.
       - Esto evita inyecciones SQL y mejora la seguridad.
    */ 
    const result = stmt.run(
      venta.nombre,
      venta.rut,
      venta.direccion,
      venta.fecha,
      venta.fechaIngreso || new Date().toISOString(),
      venta.folio,
      venta.facturada ? 1 : 0,
      JSON.stringify(venta.materiales),
      venta.total
    );

    return { ok: true, id: result.lastInsertRowid };
    /*  - Si la inserción fue exitosa, se devuelve:
        - ok: true: confirmación de éxito.
        - id: el ID autogenerado por SQLite (lastInsertRowid), útil para mostrar en el frontend o vincular.
    */
  } catch (error) {
    console.error("❌ Error al guardar venta:", error.message);
    return { ok: false, error: error.message };
  }
  /*- Captura cualquier error durante la inserción.
    - Imprime el mensaje en consola para depuración.
    - Devuelve { ok: false, error: ... } al frontend para mostrar el error.
  */
});

// Crear ventana principal
function createWindow() {
  const win = new BrowserWindow({
    width: 1000,
    height: 700,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true
    }
  });

  win.loadFile(path.join(__dirname, "renderer/index.html"));
}
/*
- Crea una ventana de 1000x700 px.
- Usa preload.js para exponer funciones seguras.
- Carga el archivo HTML desde renderer.
*/

// Iniciar aplicación
app.whenReady().then(() => {
  createWindow();

  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

// Cerrar completamente en sistemas que no sean Mac
app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});

ipcMain.handle("obtener-compras", async () => {
  try {
    const fila = dbCompras.prepare("SELECT * FROM compras ORDER BY fechaIngreso DESC LIMIT 10").all();
    return { ok: true, compras: fila };
  } catch (err) {
    console.error("Error al obtener historial:", err.message);
    return { ok: false, error: err.message };
  }
});

const ExcelJS = require("exceljs");
const fs = require("fs");

ipcMain.handle("exportar-compras", async () => {
  try {
    const registros = dbCompras.prepare("SELECT * FROM compras").all();
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Compras");

    // Determinar el máximo de materiales por compra
    let maxMateriales = 0;
    const comprasConMateriales = registros.map(c => {
      const mats = JSON.parse(c.materiales || "[]");
      maxMateriales = Math.max(maxMateriales, mats.length);
      return { ...c, materiales: mats };
    });

    // Cabecera base
    const baseHeaders = [
      "ID", "Fecha", "Fecha/Hora Ingreso", "Cliente", "RUT", "Dirección", "Facturada", "Total"
    ];

    // Cabeceras dinámicas para materiales
    const headerMateriales = [];
    for (let i = 1; i <= maxMateriales; i++) {
      headerMateriales.push(
        `Material ${i}`,
        `Peso ${i}`,
        `Precio ${i}`,
        `Subtotal ${i}`
      );
    }

    sheet.addRow([...baseHeaders, ...headerMateriales]);

    // Agregar cada compra en una fila
    comprasConMateriales.forEach(c => {
      const row = [
        c.id,
        c.fecha,
        c.fechaIngreso
          ? new Date(c.fechaIngreso).toLocaleString("es-CL", {
              year: "numeric",
              month: "2-digit",
              day: "2-digit",
              hour: "2-digit",
              minute: "2-digit",
              second: "2-digit"
            })
          : "",
        c.nombre,
        c.rut,
        c.direccion,
        c.facturada ? "Sí" : "No",
        c.total
      ];

      c.materiales.forEach(m => {
        row.push(
          m.material || "",
          m.peso || "",
          m.precio || "",
          m.subtotal || ""
        );
      });

      // Si tiene menos materiales, completa con celdas vacías
      const celdasFaltantes = (maxMateriales - c.materiales.length) * 4;
      row.push(...Array(celdasFaltantes).fill(""));

      sheet.addRow(row);
    });

    const exportDir = path.join(__dirname, "exportaciones");
    if (!fs.existsSync(exportDir)) fs.mkdirSync(exportDir);

    const filePath = path.join(exportDir, "compras.xlsx");
    await workbook.xlsx.writeFile(filePath);
    return { ok: true, path: filePath };

  } catch (err) {
    console.error("❌ Error al exportar compras:", err.message);
    return { ok: false, error: err.message };
  }
});

ipcMain.handle("eliminar-compra", async (event, id) => {
  try {
    dbCompras.prepare("DELETE FROM compras WHERE id = ?").run(id);
    return { ok: true };
  } catch (err) {
    console.error("❌ Error al eliminar compra:", err.message);
    return { ok: false, error: err.message };
  }
});

ipcMain.handle("obtener-ventas", () => {
  try {
    const ventas = dbVentas.prepare("SELECT * FROM ventas ORDER BY fechaIngreso DESC LIMIT 10").all();
    return { ok: true, ventas };
  } catch (error) {
    console.error("❌ Error al obtener historial:", error.message);
    return { ok: false, error: error.message };
  }
});

ipcMain.handle("exportar-ventas", async () => {
  try {
    const ventas = dbVentas.prepare("SELECT * FROM ventas ORDER BY fecha DESC").all();
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Ventas");

    // Determinar el máximo de materiales por venta
    let maxMateriales = 0;
    const ventasConMateriales = ventas.map(v => {
      const mats = JSON.parse(v.materiales || "[]");
      maxMateriales = Math.max(maxMateriales, mats.length);
      return { ...v, materiales: mats };
    });

    // Cabecera base
    const baseHeaders = [
      "ID", "Folio", "Fecha", "Fecha/Hora Ingreso", "Cliente", "RUT", "Dirección", "Facturada", "Total"
    ];

    // Cabeceras dinámicas para materiales
    const headerMateriales = [];
    for (let i = 1; i <= maxMateriales; i++) {
      headerMateriales.push(
        `Material ${i}`,
        `Peso ${i}`,
        `Precio ${i}`,
        `Subtotal ${i}`
      );
    }

    sheet.addRow([...baseHeaders, ...headerMateriales]);

    // Agregar cada venta en una fila
    ventasConMateriales.forEach(v => {
      const row = [
        v.id,
        v.folio,
        v.fecha,
        v.fechaIngreso
          ? new Date(v.fechaIngreso).toLocaleString("es-CL", {
              year: "numeric",
              month: "2-digit",
              day: "2-digit",
              hour: "2-digit",
              minute: "2-digit",
              second: "2-digit"
            })
          : "",
        v.nombre,
        v.rut,
        v.direccion,
        v.facturada ? "Sí" : "No",
        v.total
      ];

      v.materiales.forEach(m => {
        row.push(
          m.material || "",
          m.peso || "",
          m.precio || "",
          m.subtotal || ""
        );
      });

      // Si tiene menos materiales, completa con celdas vacías
      const celdasFaltantes = (maxMateriales - v.materiales.length) * 4;
      row.push(...Array(celdasFaltantes).fill(""));

      sheet.addRow(row);
    });

    const exportDir = path.join(__dirname, "exportaciones");
    if (!fs.existsSync(exportDir)) fs.mkdirSync(exportDir);

    const filePath = path.join(exportDir, "ventas.xlsx");
    await workbook.xlsx.writeFile(filePath);
    return { ok: true, path: filePath };

  } catch (error) {
    console.error("❌ Error al exportar ventas:", error.message);
    return { ok: false, error: error.message };
  }
});

ipcMain.handle("eliminar-venta", (event, id) => {
  try {
    const result = dbVentas.prepare("DELETE FROM ventas WHERE id = ?").run(id);

    if (result.changes > 0) {
      return { ok: true };
    } else {
      return { ok: false, error: "ID no encontrado" };
    }
  } catch (error) {
    console.error("❌ Error al eliminar venta:", error.message);
    return { ok: false, error: error.message };
  }
});
