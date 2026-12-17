/* =========================================================
   PUNTO DE ENTRADA WEB
========================================================= */

function doGet() {
  return HtmlService.createTemplateFromFile("index")
    .evaluate()
    .setTitle("Sistema de Inventario");
}

function include(nombreArchivo) {
  return HtmlService.createHtmlOutputFromFile(nombreArchivo).getContent();
}

/* =========================================================
   FUNCIONES AUXILIARES PRIVADAS (_)
========================================================= */

function crearRespuesta_(ok, mensaje, datos = null) {
  return { ok, mensaje, datos };
}

function obtenerHoja_(nombreHoja) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = libro.getSheetByName(nombreHoja);
  if (!hoja) {
    throw new Error(`No existe la hoja "${nombreHoja}".`);
  }
  return hoja;
}

function normalizarIdValido_(valor) {
  if (valor === null || valor === undefined || typeof valor === "boolean") {
    return null;
  }
  if (typeof valor === "number") {
    return Number.isFinite(valor) ? String(valor) : null;
  }
  if (typeof valor === "string") {
    const limpio = valor.trim();
    return limpio.length > 0 ? limpio : null;
  }
  return null;
}

function esEnteroSeguro_(valor, permitirCero = false) {
  if (valor === null || valor === undefined || typeof valor === "boolean") {
    return false;
  }
  if (typeof valor === "string" && valor.trim() === "") {
    return false;
  }
  const numero = Number(valor);
  if (!Number.isSafeInteger(numero)) {
    return false;
  }
  return permitirCero ? numero >= 0 : numero > 0;
}

function esNumeroNoNegativo_(valor) {
  if (valor === null || valor === undefined || typeof valor === "boolean") {
    return false;
  }
  if (typeof valor === "string" && valor.trim() === "") {
    return false;
  }
  const numero = Number(valor);
  return Number.isFinite(numero) && numero >= 0;
}


function validarYMapearFilaProducto_(fila, numeroFilaSheet, idsRegistrados) {
  // Desestructuración limpia: extrae columnas A, B, C, D y E sin usar corchetes con índices
  const [id, nombreRaw, stockRaw, stockMinimoRaw, precioRaw] = fila;
  const nombre = String(nombreRaw ?? "").trim();

  const idTexto = normalizarIdValido_(id);
  if (!idTexto) {
    throw new Error(`Fila ${numeroFilaSheet}: El ID del producto es inválido o está vacío.`);
  }

  if (idsRegistrados.has(idTexto)) {
    throw new Error(`Fila ${numeroFilaSheet}: ID duplicado "${idTexto}".`);
  }
  idsRegistrados.add(idTexto);

  if (!nombre) {
    throw new Error(`Fila ${numeroFilaSheet} (ID ${idTexto}): El nombre está vacío.`);
  }

  if (!esEnteroSeguro_(stockRaw, true)) {
    throw new Error(`Fila ${numeroFilaSheet} (ID ${idTexto}): Stock inválido ("${stockRaw}").`);
  }

  if (!esEnteroSeguro_(stockMinimoRaw, true)) {
    throw new Error(`Fila ${numeroFilaSheet} (ID ${idTexto}): Stock mínimo inválido ("${stockMinimoRaw}").`);
  }

  if (!esNumeroNoNegativo_(precioRaw)) {
    throw new Error(`Fila ${numeroFilaSheet} (ID ${idTexto}): Precio inválido ("${precioRaw}").`);
  }

  return {
    id: id,
    nombre: nombre,
    stock: Number(stockRaw),
    stockMinimo: Number(stockMinimoRaw),
    precio: Number(precioRaw)
  };
}

function buscarProductoConFila_(idProducto) {
  const hoja = obtenerHoja_("Productos");
  const datos = hoja.getDataRange().getValues();
  const idsRegistrados = new Set();
  let registroEncontrado = null;

  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    const filaVacia = fila.every(celda => celda === "" || celda === null);
    if (filaVacia) continue;

    const numeroFilaSheet = i + 1;
    const producto = validarYMapearFilaProducto_(fila, numeroFilaSheet, idsRegistrados);

    if (String(producto.id).trim() === String(idProducto).trim()) {
      registroEncontrado = {
        producto,
        filaSheet: numeroFilaSheet,
        hoja
      };
    }
  }

  return registroEncontrado;
}

function actualizarStockEnFila_(hoja, filaSheet, nuevoStock) {
  if (!esEnteroSeguro_(nuevoStock, true)) {
    return false;
  }
  hoja.getRange(filaSheet, 3).setValue(Number(nuevoStock));
  return true;
}

/* =========================================================
   API PÚBLICA (Consumida por google.script.run)
========================================================= */

function obtenerProductos() {
  try {
    const hoja = obtenerHoja_("Productos");
    const datos = hoja.getDataRange().getValues();

    if (datos.length <= 1) {
      return crearRespuesta_(true, "Inventario vacío.", []);
    }

    const productos = [];
    const idsRegistrados = new Set();

    for (let i = 1; i < datos.length; i++) {
      const fila = datos[i];
      const filaVacia = fila.every(celda => celda === "" || celda === null);
      if (filaVacia) continue;

      const productoValido = validarYMapearFilaProducto_(fila, i + 1, idsRegistrados);
      productos.push(productoValido);
    }

    return crearRespuesta_(true, "Productos cargados correctamente.", productos);
  } catch (error) {
    console.error("Error en obtenerProductos:", error);
    return crearRespuesta_(false, "Error al leer productos: " + error.message, []);
  }
}

function buscarProducto(idProducto) {
  try {
    const idNormalizado = normalizarIdValido_(idProducto);
    if (!idNormalizado) {
    return crearRespuesta_(false, "Debe proporcionar un ID de producto válido.");
    }

    const resultado = buscarProductoConFila_(idProducto);
    if (!resultado) {
      return crearRespuesta_(false, `Producto con ID ${idProducto} no encontrado.`);
    }

    return crearRespuesta_(true, "Producto encontrado.", resultado.producto);
  } catch (error) {
    console.error("Error en buscarProducto:", error);
    return crearRespuesta_(false, "Error al buscar el producto: " + error.message);
  }
}

function registrarMovimiento(idProducto, tipo, cantidad) {
  // 1. Validaciones previas de entrada (antes de solicitar el bloqueo)
  const idNormalizado = normalizarIdValido_(idProducto);
  if (!idNormalizado) {
    return crearRespuesta_(false, "Debe proporcionar un ID de producto válido.");
  }

  const tipoNormalizado = String(tipo ?? "").trim().toUpperCase();
  if (tipoNormalizado !== "ENTRADA" && tipoNormalizado !== "SALIDA") {
    return crearRespuesta_(false, "El tipo de movimiento debe ser ENTRADA o SALIDA.");
  }

  if (!esEnteroSeguro_(cantidad, false)) {
    return crearRespuesta_(false, "La cantidad debe ser un número entero seguro mayor que cero.");
  }
  const cantidadNumerica = Number(cantidad);

  // 2. Adquisición aislada del bloqueo de concurrencia
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (errorLock) {
    console.warn("Timeout de concurrencia en registrarMovimiento:", errorLock.message);
    return crearRespuesta_(false, "El sistema está ocupado procesando otro movimiento. Intenta nuevamente en unos segundos.");
  }

  // 3. Ejecución protegida de la operación de inventario
  try {
    const hojaMovimientos = obtenerHoja_("Movimientos");

    // Lectura única: obtiene el producto y su fila exacta en Sheets
    const registro = buscarProductoConFila_(idProducto);
    if (!registro) {
      return crearRespuesta_(false, `Producto con ID ${idProducto} no encontrado.`);
    }

    const { producto, filaSheet, hoja } = registro;
    const stockAnterior = producto.stock;
    let stockNuevo;

    if (tipoNormalizado === "ENTRADA") {
      stockNuevo = stockAnterior + cantidadNumerica;
      if (!Number.isSafeInteger(stockNuevo)) {
        return crearRespuesta_(false, "El stock resultante supera el límite numérico permitido.");
      }
    } else {
      if (cantidadNumerica > stockAnterior) {
        return crearRespuesta_(
          false,
          `Stock insuficiente para "${producto.nombre}". Disponible: ${stockAnterior}.`
        );
      }
      stockNuevo = stockAnterior - cantidadNumerica;
    }

    // 4. Actualización y registro con rollback compensatorio
    let stockActualizado = false;

    try {
      stockActualizado = actualizarStockEnFila_(hoja, filaSheet, stockNuevo);
      if (!stockActualizado) {
        return crearRespuesta_(false, "No se pudo actualizar el stock en la hoja.");
      }

      const idMovimiento = Utilities.getUuid();
      const fecha = new Date();

      hojaMovimientos.appendRow([
        idMovimiento,
        fecha,
        producto.id,
        tipoNormalizado,
        cantidadNumerica,
        stockAnterior,
        stockNuevo
      ]);

      return crearRespuesta_(
        true,
        `Movimiento registrado: ${tipoNormalizado} de ${cantidadNumerica} unidad(es) en "${producto.nombre}".`,
        { idProducto: producto.id, stockAnterior, stockNuevo }
      );

    } catch (errorOperacion) {
      console.error("Error durante la escritura del movimiento:", errorOperacion);
      let mensajeError = "Error al registrar el movimiento: " + errorOperacion.message;

      if (stockActualizado) {
        let recuperacionExitosa = false;

        try {
          recuperacionExitosa = actualizarStockEnFila_(hoja, filaSheet, stockAnterior);
        } catch (errorRecuperacion) {
          console.error(`Excepción crítica en recuperación (ID ${producto.id}):`, errorRecuperacion);
        }

        if (!recuperacionExitosa) {
          console.error(`Fallo de recuperación en ID ${producto.id}. Esperado: ${stockAnterior}.`);
          mensajeError += " ATENCIÓN: No se pudo confirmar la restauración. El estado del stock debe verificarse manualmente.";
        }
      }

      return crearRespuesta_(false, mensajeError);
    }

  } catch (errorGeneral) {
    console.error("Error interno en registrarMovimiento:", errorGeneral);
    return crearRespuesta_(false, "Error interno del sistema: " + errorGeneral.message);
  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

function obtenerDashboardResumen() {
  try {
    const respuesta = obtenerProductos();
    if (!respuesta.ok) {
      return respuesta;
    }

    const productos = respuesta.datos;
    const cantidadStockBajo = productos.filter(p => p.stock <= p.stockMinimo).length;
    const valorTotal = productos.reduce((total, p) => total + (p.stock * p.precio), 0);

    if (!Number.isFinite(valorTotal)) {
      return crearRespuesta_(false, "El valor total calculado del inventario no es válido.");
    }

    return crearRespuesta_(true, "Resumen calculado.", {
      totalProductos: productos.length,
      cantidadStockBajo: cantidadStockBajo,
      valorInventario: valorTotal
    });
  } catch (error) {
    console.error("Error en obtenerDashboardResumen:", error);
    return crearRespuesta_(false, "Error al calcular el resumen: " + error.message);
  }
}

function crearProducto(datosProducto) {
  // 1. Validaciones previas de entrada (antes de solicitar el bloqueo)
  if (!datosProducto || typeof datosProducto !== "object") {
    return crearRespuesta_(false, "Datos del producto no recibidos.");
  }

  const idNormalizado = normalizarIdValido_(datosProducto.id);
  if (!idNormalizado) {
    return crearRespuesta_(false, "El ID del producto es obligatorio y debe ser válido.");
  }

  const nombreLimpio = String(datosProducto.nombre ?? "").trim();
  if (!nombreLimpio) {
    return crearRespuesta_(false, "El nombre del producto es obligatorio.");
  }

  if (!esEnteroSeguro_(datosProducto.stock, true)) {
    return crearRespuesta_(false, "El stock inicial debe ser un número entero mayor o igual a 0.");
  }
  const stockInicial = Number(datosProducto.stock);

  if (!esEnteroSeguro_(datosProducto.stockMinimo, true)) {
    return crearRespuesta_(false, "El stock mínimo debe ser un número entero mayor o igual a 0.");
  }
  const stockMinimo = Number(datosProducto.stockMinimo);

  if (!esNumeroNoNegativo_(datosProducto.precio)) {
    return crearRespuesta_(false, "El precio debe ser un número válido mayor o igual a 0.");
  }
  const precio = Number(datosProducto.precio);

  // 2. Adquisición aislada del bloqueo de concurrencia
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (errorLock) {
    console.warn("Timeout de concurrencia en crearProducto:", errorLock.message);
    return crearRespuesta_(false, "El sistema está ocupado procesando otra operación. Intenta nuevamente en unos segundos.");
  }

  // 3. Verificación de unicidad y escritura protegida
  try {
    const hoja = obtenerHoja_("Productos");
    const datos = hoja.getDataRange().getValues();
    const idsRegistrados = new Set();

    // Recorrer toda la hoja para auditar integridad y comprobar que el ID no exista
    for (let i = 1; i < datos.length; i++) {
      const fila = datos.at(i);
      const filaVacia = fila.every(celda => celda === "" || celda === null);
      if (filaVacia) continue;

      validarYMapearFilaProducto_(fila, i + 1, idsRegistrados);
    }

    if (idsRegistrados.has(idNormalizado)) {
      return crearRespuesta_(false, `Ya existe un producto registrado con el ID "${idNormalizado}".`);
    }

    // Conservar tipo numérico si el ID es un número entero limpio, o texto si es alfanumérico (ej. "P-01")
    const idParaGuardar = /^\d+$/.test(idNormalizado) && Number.isSafeInteger(Number(idNormalizado))
      ? Number(idNormalizado)
      : idNormalizado;

    hoja.appendRow([
      idParaGuardar,
      nombreLimpio,
      stockInicial,
      stockMinimo,
      precio
    ]);

    return crearRespuesta_(
      true,
      `Producto "${nombreLimpio}" (ID: ${idNormalizado}) registrado correctamente.`,
      { id: idParaGuardar, nombre: nombreLimpio, stock: stockInicial, stockMinimo, precio }
    );

  } catch (error) {
    console.error("Error en crearProducto:", error);
    return crearRespuesta_(false, "Error al registrar el producto: " + error.message);
  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

function obtenerMovimientos(limite = 50) {
  try {
    const hojaMovimientos = obtenerHoja_("Movimientos");
    const datosMov = hojaMovimientos.getDataRange().getValues();

    if (datosMov.length <= 1) {
      return crearRespuesta_(true, "No hay movimientos registrados.", []);
    }

    // Obtener mapa de ID -> Nombre desde Productos para mostrar nombres legibles en el historial
    const mapaNombres = new Map();
    const resProductos = obtenerProductos();
    if (resProductos.ok) {
      resProductos.datos.forEach(p => {
        mapaNombres.set(String(p.id).trim(), p.nombre);
      });
    }

    const movimientos = [];
    const zonaHoraria = Session.getScriptTimeZone() || "America/Bogota";

    // Recorrer desde la última fila hacia arriba para mostrar los más recientes primero
    for (let i = datosMov.length - 1; i >= 1; i--) {
      if (movimientos.length >= limite) break;

      const fila = datosMov.at(i);
      const filaVacia = fila.every(celda => celda === "" || celda === null);
      if (filaVacia) continue;

      const [idMovimiento, fechaRaw, idProducto, tipo, cantidad, stockAnterior, stockNuevo] = fila;

      let fechaFormateada = String(fechaRaw ?? "");
      if (fechaRaw instanceof Date && !isNaN(fechaRaw.getTime())) {
        fechaFormateada = Utilities.formatDate(fechaRaw, zonaHoraria, "dd/MM/yyyy HH:mm");
      }

      const idProdTexto = String(idProducto ?? "").trim();
      const nombreProducto = mapaNombres.get(idProdTexto) || `Producto ID ${idProdTexto}`;

      movimientos.push({
        idMovimiento: String(idMovimiento ?? ""),
        fecha: fechaFormateada,
        idProducto: idProdTexto,
        nombreProducto: nombreProducto,
        tipo: String(tipo ?? "").trim().toUpperCase(),
        cantidad: Number(cantidad ?? 0),
        stockAnterior: Number(stockAnterior ?? 0),
        stockNuevo: Number(stockNuevo ?? 0)
      });
    }

    return crearRespuesta_(true, "Historial cargado correctamente.", movimientos);
  } catch (error) {
    console.error("Error en obtenerMovimientos:", error);
    return crearRespuesta_(false, "Error al leer el historial de movimientos: " + error.message, []);
  }
}

