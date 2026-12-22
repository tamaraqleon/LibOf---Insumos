function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('LibOf - Insumos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function obtenerDatosIniciales() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Personal
  const shPersonal = ss.getSheetByName('Personal');
  let personal = [];

  if (shPersonal) {
    const lastRowPersonal = shPersonal.getLastRow();

    if (lastRowPersonal > 1) {
      const personalData = shPersonal.getRange(2, 1, lastRowPersonal - 1, 3).getValues();

      personal = personalData
        .filter(r => String(r[0]).trim() !== '')
        .map(r => ({
          nombre: String(r[0]).trim(),
          entidad: String(r[1]).trim(),
          departamento: String(r[2]).trim()
        }));
    }
  }

  // 2. Insumos
  const shInsumos = ss.getSheetByName('Insumos');
  let insumos = [];

  if (shInsumos) {
    const lastRowInsumos = shInsumos.getLastRow();

    if (lastRowInsumos > 1) {
      // A:K para obtener también el stock actual de la columna K.
      const insumosData = shInsumos.getRange(2, 1, lastRowInsumos - 1, 11).getValues();

      insumos = insumosData
        .filter(r => String(r[1]).trim() !== '')
        .map(r => ({
          id: String(r[0]).trim(),
          nombre: String(r[1]).trim(),
          categoria: String(r[2]).trim(),
          precio: Number(r[5]) || 0,
          stockDisponible: Math.max(0, Number(r[10]) || 0)
        }));
    }
  }

  return {
    personal: personal,
    insumos: insumos
  };
}

function registrarPedido(datos) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Registro_Pedidos');
    const sheetDetalle = ss.getSheetByName('Detalle_Pedidos');
    const shInsumos = ss.getSheetByName('Insumos');

    if (!sheet || !sheetDetalle || !shInsumos) {
      return { error: 'No se encontraron todas las hojas necesarias para registrar el pedido.' };
    }

    if (!datos || !Array.isArray(datos.items) || datos.items.length === 0) {
      return { error: 'El pedido no contiene insumos.' };
    }

    // Leer stock actual directamente desde la columna K.
    SpreadsheetApp.flush();

    const lastRowInsumos = shInsumos.getLastRow();

    if (lastRowInsumos <= 1) {
      return { error: 'No hay insumos registrados en el inventario.' };
    }

    const insumosData = shInsumos
      .getRange(2, 1, lastRowInsumos - 1, 11)
      .getValues();

    const inventario = new Map();

    insumosData.forEach(r => {
      const id = String(r[0]).trim();

      if (id !== '') {
        inventario.set(id, {
          nombre: String(r[1]).trim(),
          precio: Number(r[5]) || 0,
          stock: Math.max(0, Number(r[10]) || 0)
        });
      }
    });

    // Agrupar cantidades para evitar duplicados del mismo insumo.
    const cantidadesSolicitadas = new Map();

    datos.items.forEach(it => {
      const id = String(it.id || '').trim();
      const cantidad = Number(it.cantidad);

      if (!id || !Number.isInteger(cantidad) || cantidad <= 0) {
        throw new Error('El pedido contiene un insumo o una cantidad inválida.');
      }

      cantidadesSolicitadas.set(
        id,
        (cantidadesSolicitadas.get(id) || 0) + cantidad
      );
    });

    // Validar disponibilidad de todos los insumos.
    for (const [id, cantidad] of cantidadesSolicitadas) {
      const insumo = inventario.get(id);

      if (!insumo) {
        return { error: 'Uno de los insumos solicitados ya no existe en el inventario. Actualiza la página.' };
      }

      if (cantidad > insumo.stock) {
        return {
          error: 'Stock insuficiente de "' + insumo.nombre +
            '". Disponible: ' + insumo.stock +
            ' unidades. Solicitado: ' + cantidad + '.'
        };
      }
    }

    // Preparar pedido con datos oficiales del inventario.
    const fecha = new Date();
    const pedidoId = 'PED-' + Date.now().toString().slice(-6);

    let totalEstimado = 0;
    const filasDetalle = [];
    const itemsGuardar = [];

    cantidadesSolicitadas.forEach((cantidad, id) => {
      const insumo = inventario.get(id);
      const subtotal = cantidad * insumo.precio;

      totalEstimado += subtotal;

      filasDetalle.push([
        pedidoId,
        fecha,
        datos.nombre,
        datos.entidad,
        datos.departamento,
        insumo.nombre,
        cantidad,
        insumo.precio,
        subtotal,
        'Aprobado'
      ]);

      itemsGuardar.push({
        id: id,
        nombre: insumo.nombre,
        cantidad: cantidad,
        precioUnitario: insumo.precio
      });
    });

    let lineasTexto = itemsGuardar
      .map(it => `${it.cantidad}x ${it.nombre}`)
      .join(' | ');

    if (datos.comentario) {
      lineasTexto += ` (Nota: ${datos.comentario})`;
    }

    const detalleCompleto =
      `${lineasTexto} [[JSON:${JSON.stringify({
        items: itemsGuardar,
        comentario: datos.comentario || ''
      })}]]`;

    // Registrar pedido.
    sheet.appendRow([
      pedidoId,
      fecha,
      datos.nombre,
      datos.entidad,
      datos.departamento,
      detalleCompleto,
      totalEstimado
    ]);

    // Registrar detalle.
    sheetDetalle
      .getRange(sheetDetalle.getLastRow() + 1, 1, filasDetalle.length, 10)
      .setValues(filasDetalle);

    SpreadsheetApp.flush();

    descontarStockInsumos(itemsGuardar);

    return {
      exito: true,
      pedidoId: pedidoId,
      appUrl: ScriptApp.getService().getUrl()
    };

  } catch (error) {
    return {
      error: error.message || 'No fue posible registrar el pedido.'
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


/**
 * Cancela un pedido desde el modal del usuario, antes de enviar WhatsApp.
 * Elimina el registro y sus detalles; el inventario se recalcula mediante
 * las fórmulas existentes en la hoja Insumos.
 */
function cancelarPedidoAntesDeNotificar(pedidoId, nombre, entidad, departamento) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const idBuscado = String(pedidoId || '').trim();
    const normalizar = valor => String(valor || '').trim().toLowerCase();

    if (!idBuscado || !nombre || !entidad || !departamento) {
      return { error: 'Faltan datos para identificar el pedido y a su solicitante.' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetRegistro = ss.getSheetByName('Registro_Pedidos');
    const sheetDetalle = ss.getSheetByName('Detalle_Pedidos');

    if (!sheetRegistro || !sheetDetalle) {
      return { error: 'No se encontraron las hojas necesarias para cancelar el pedido.' };
    }

    const ultimaFilaRegistro = sheetRegistro.getLastRow();
    if (ultimaFilaRegistro <= 1) {
      return { error: 'El pedido ya no existe o ya fue cancelado.' };
    }

    const registros = sheetRegistro
      .getRange(2, 1, ultimaFilaRegistro - 1, 7)
      .getValues();

    const coincidencias = [];
    for (let i = 0; i < registros.length; i++) {
      if (String(registros[i][0]).trim() === idBuscado) {
        coincidencias.push({
          fila: i + 2,
          datos: registros[i]
        });
      }
    }

    if (coincidencias.length !== 1) {
      return {
        error: coincidencias.length === 0
          ? 'El pedido ya no existe o ya fue cancelado.'
          : 'Se encontró más de un registro con este ID. Contacta al encargado.'
      };
    }

    const registro = coincidencias[0];
    const datosRegistro = registro.datos;

    // Verificar que quien solicita la cancelación sea el mismo solicitante
    // asociado al pedido registrado.
    if (
      normalizar(datosRegistro[2]) !== normalizar(nombre) ||
      normalizar(datosRegistro[3]) !== normalizar(entidad) ||
      normalizar(datosRegistro[4]) !== normalizar(departamento)
    ) {
      return { error: 'No tienes autorización para cancelar este pedido.' };
    }

    // Comprobar que el detalle JSON esté íntegro antes de borrar información.
    const detalleTexto = String(datosRegistro[5] || '');
    const coincidenciaJson = detalleTexto.match(/\[\[JSON:(.*?)\]\]/);

    if (!coincidenciaJson || !coincidenciaJson[1]) {
      return { error: 'No se pudo validar el detalle del pedido. Contacta al encargado.' };
    }

    let detallePedido;
    try {
      detallePedido = JSON.parse(coincidenciaJson[1]);
    } catch (error) {
      return { error: 'El detalle del pedido está dañado y no se puede cancelar automáticamente.' };
    }

    if (
      !detallePedido ||
      !Array.isArray(detallePedido.items) ||
      detallePedido.items.length === 0 ||
      detallePedido.items.some(item =>
        !item ||
        !String(item.id || '').trim() ||
        !Number.isInteger(Number(item.cantidad)) ||
        Number(item.cantidad) <= 0
      )
    ) {
      return { error: 'El detalle del pedido no es válido. Contacta al encargado.' };
    }

    const ultimaFilaDetalle = sheetDetalle.getLastRow();
    if (ultimaFilaDetalle <= 1) {
      return { error: 'No se encontraron los artículos del pedido. No se realizó ningún cambio.' };
    }

    const idsDetalle = sheetDetalle
      .getRange(2, 1, ultimaFilaDetalle - 1, 1)
      .getValues();

    const filasDetallePedido = [];
    for (let i = 0; i < idsDetalle.length; i++) {
      if (String(idsDetalle[i][0]).trim() === idBuscado) {
        filasDetallePedido.push(i + 2);
      }
    }

    if (filasDetallePedido.length === 0) {
      return { error: 'No se encontraron los artículos asociados al pedido. No se realizó ningún cambio.' };
    }

    // Eliminar de abajo hacia arriba para no alterar los índices pendientes.
    filasDetallePedido.sort((a, b) => b - a).forEach(fila => {
      sheetDetalle.deleteRow(fila);
    });

    // Eliminar el registro principal después de borrar sus detalles.
    sheetRegistro.deleteRow(registro.fila);

    SpreadsheetApp.flush();

    return { exito: true };

  } catch (error) {
    return {
      error: error.message || 'No fue posible cancelar el pedido.'
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


function obtenerDetallePedido(pedidoId, pinIngresado) {
  const PIN_CORRECTO = 'XXXX';
  if (String(pinIngresado) !== PIN_CORRECTO) {
    return { error: 'PIN incorrecto' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Registro_Pedidos');
  const sheetDetalle = ss.getSheetByName('Detalle_Pedidos');
  const shInsumos = ss.getSheetByName('Insumos');

  if (!sheet || !sheetDetalle || !shInsumos) {
    return { error: 'No se encontraron todas las hojas necesarias.' };
  }

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { error: 'No hay pedidos registrados' };

  const data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  let registro = null;
  let filaPedido = 0;

  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(pedidoId).trim()) {
      registro = data[i];
      filaPedido = i + 2;
      break;
    }
  }

  if (!registro) return { error: 'No se encontró el pedido.' };

  const detalleRaw = String(registro[5] || '');
  let items = [];
  let comentario = '';
  const match = detalleRaw.match(/\[\[JSON:(.*?)\]\]/);

  if (match && match[1]) {
    try {
      const parsed = JSON.parse(match[1]);
      items = Array.isArray(parsed.items) ? parsed.items : [];
      comentario = parsed.comentario || '';
    } catch (e) {
      return { error: 'El detalle del pedido no se pudo leer. Contacta al encargado.' };
    }
  } else {
    // Compatibilidad con pedidos antiguos que no guardaban JSON ni ID de insumo.
    const partes = detalleRaw.split('|');
    items = partes.map(p => {
      const limpio = p.trim().replace(/\(Nota:.*?\)/, '').trim();
      const matchCant = limpio.match(/^(\d+)x\s*(.*)$/);
      if (matchCant) {
        return {
          nombre: matchCant[2],
          cantidad: parseInt(matchCant[1], 10),
          precioUnitario: 0
        };
      }
      return { nombre: limpio, cantidad: 1, precioUnitario: 0 };
    }).filter(it => it.nombre);
  }

  // Leer inventario y stock calculado en la columna K.
  SpreadsheetApp.flush();
  const ultimaFilaInsumos = shInsumos.getLastRow();
  const inventario = [];
  const inventarioPorId = new Map();
  const inventarioPorNombre = new Map();

  if (ultimaFilaInsumos > 1) {
    const datosInsumos = shInsumos.getRange(2, 1, ultimaFilaInsumos - 1, 11).getValues();

    datosInsumos.forEach(r => {
      const id = String(r[0] || '').trim();
      const nombre = String(r[1] || '').trim();

      const insumo = {
        id: id,
        nombre: nombre,
        categoria: String(r[2] || '').trim(),
        precio: Number(r[5]) || 0,
        stockDisponible: Math.max(0, Number(r[10]) || 0)
      };

      if (id && nombre) {
        inventarioPorId.set(id, insumo);
        inventarioPorNombre.set(nombre.toLowerCase(), insumo);

        // El catálogo para añadir solo muestra materiales con stock disponible.
        if (insumo.stockDisponible > 0) {
          inventario.push(insumo);
        }
      }
    });
  }

  // Calcular cuánto stock está actualmente reservado por este pedido.
  const cantidadesReservadas = new Map();
  const ultimaFilaDetalle = sheetDetalle.getLastRow();

  if (ultimaFilaDetalle > 1) {
    const detalles = sheetDetalle.getRange(2, 1, ultimaFilaDetalle - 1, 10).getValues();

    detalles.forEach(r => {
      if (
        String(r[0]).trim() === String(registro[0]).trim() &&
        String(r[9]).trim().toLowerCase() === 'aprobado'
      ) {
        const nombre = String(r[5] || '').trim().toLowerCase();

        cantidadesReservadas.set(
          nombre,
          (cantidadesReservadas.get(nombre) || 0) + (Number(r[6]) || 0)
        );
      }
    });
  }

  // Stock libre + cantidad ya reservada por este mismo pedido.
  items = items.map(it => {
    const nombre = String(it.nombre || '').trim();

    const insumo =
      (it.id && inventarioPorId.get(String(it.id))) ||
      inventarioPorNombre.get(nombre.toLowerCase());

    const reservado = cantidadesReservadas.get(nombre.toLowerCase()) || 0;
    const itemPreparado = Object.assign({}, it);

    if (insumo) {
      itemPreparado.id = insumo.id;
      itemPreparado.nombre = insumo.nombre;
      itemPreparado.stockMaximo = insumo.stockDisponible + reservado;

      if (
        itemPreparado.precioUnitario === undefined ||
        itemPreparado.precioUnitario === null
      ) {
        itemPreparado.precioUnitario = 0;
      }
    } else {
      itemPreparado.stockMaximo = reservado;
    }

    itemPreparado.cantidad = Number(itemPreparado.cantidad) || 0;
    return itemPreparado;
  });

  return {
    fila: filaPedido,
    pedidoId: registro[0],
    solicitante: registro[2],
    entidad: registro[3],
    departamento: registro[4],
    comentario: comentario,
    items: items,
    insumos: inventario
  };
}

function actualizarDetalleEncargado(fila, itemsActualizados, comentario, pinIngresado) {
  const PIN_CORRECTO = '1982';

  if (String(pinIngresado) !== PIN_CORRECTO) {
    return { error: 'PIN incorrecto' };
  }

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Registro_Pedidos');
    const sheetDetalle = ss.getSheetByName('Detalle_Pedidos');
    const shInsumos = ss.getSheetByName('Insumos');

    if (!sheet || !sheetDetalle || !shInsumos) {
      return { error: 'No se encontraron todas las hojas necesarias.' };
    }

    const filaNumero = Number(fila);

    if (
      !Number.isInteger(filaNumero) ||
      filaNumero < 2 ||
      filaNumero > sheet.getLastRow()
    ) {
      return { error: 'La fila del pedido no es válida. Vuelve a abrir el enlace.' };
    }

    if (!Array.isArray(itemsActualizados)) {
      return { error: 'La lista de materiales recibida no es válida.' };
    }

    const registro = sheet.getRange(filaNumero, 1, 1, 7).getValues()[0];
    const pedidoId = String(registro[0] || '').trim();

    if (!pedidoId) {
      return { error: 'No se pudo identificar el pedido.' };
    }

    const detallePrevio = String(registro[5] || '');
    let itemsViejos = [];

    const match = detallePrevio.match(/\[\[JSON:(.*?)\]\]/);

    if (match && match[1]) {
      try {
        const parsed = JSON.parse(match[1]);
        itemsViejos = Array.isArray(parsed.items) ? parsed.items : [];
      } catch (e) {
        return {
          error: 'El detalle actual del pedido está dañado. No se guardaron cambios.'
        };
      }
    }

    // Cargar inventario vigente desde la hoja.
    SpreadsheetApp.flush();

    const ultimaFilaInsumos = shInsumos.getLastRow();

    if (ultimaFilaInsumos <= 1) {
      return { error: 'No hay insumos registrados en el inventario.' };
    }

    const datosInsumos = shInsumos
      .getRange(2, 1, ultimaFilaInsumos - 1, 11)
      .getValues();

    const inventarioPorId = new Map();
    const inventarioPorNombre = new Map();

    datosInsumos.forEach(r => {
      const id = String(r[0] || '').trim();
      const nombre = String(r[1] || '').trim();

      if (!id || !nombre) return;

      const insumo = {
        id: id,
        nombre: nombre,
        precio: Number(r[5]) || 0,
        stock: Math.max(0, Number(r[10]) || 0)
      };

      inventarioPorId.set(id, insumo);
      inventarioPorNombre.set(nombre.toLowerCase(), insumo);
    });

    // Leer los detalles actuales del pedido y calcular unidades reservadas.
    const ultimaFilaDetalle = sheetDetalle.getLastRow();

    const datosDetalle = ultimaFilaDetalle > 1
      ? sheetDetalle.getRange(2, 1, ultimaFilaDetalle - 1, 10).getValues()
      : [];

    const filasPedido = [];
    const reservadoPorNombre = new Map();

    datosDetalle.forEach((r, i) => {
      if (String(r[0]).trim() !== pedidoId) return;

      const nombreClave = String(r[5] || '').trim().toLowerCase();

      filasPedido.push({
        fila: i + 2,
        datos: r,
        nombreClave: nombreClave
      });

      if (String(r[9]).trim().toLowerCase() === 'aprobado') {
        reservadoPorNombre.set(
          nombreClave,
          (reservadoPorNombre.get(nombreClave) || 0) + (Number(r[6]) || 0)
        );
      }
    });

    if (filasPedido.length === 0 && itemsViejos.length > 0) {
      return {
        error: 'No se encontraron los detalles actuales del pedido. No se guardaron cambios.'
      };
    }

    // Recuperar precios históricos de los artículos que ya pertenecían al pedido.
    const precioHistoricoPorId = new Map();
    const precioHistoricoPorNombre = new Map();

    itemsViejos.forEach(it => {
      const precio = Number(it.precioUnitario) || 0;

      if (it.id) {
        precioHistoricoPorId.set(String(it.id), precio);
      }

      if (it.nombre) {
        precioHistoricoPorNombre.set(
          String(it.nombre).trim().toLowerCase(),
          precio
        );
      }
    });

    // Validar y normalizar los artículos recibidos.
    const idsIncluidos = new Set();
    const nombresIncluidos = new Set();
    const itemsFinales = [];

    for (const item of itemsActualizados) {
      if (
        !item ||
        !Number.isInteger(Number(item.cantidad)) ||
        Number(item.cantidad) < 0
      ) {
        return {
          error: 'Se recibió una cantidad inválida. No se guardaron cambios.'
        };
      }

      const cantidad = Number(item.cantidad);
      const idRecibido = String(item.id || '').trim();
      const nombreRecibido = String(item.nombre || '').trim();

      const insumo =
        (idRecibido && inventarioPorId.get(idRecibido)) ||
        (!idRecibido && inventarioPorNombre.get(nombreRecibido.toLowerCase()));

      if (!insumo) {
        return {
          error: 'Uno de los materiales ya no existe en el inventario o su ID no es válido. Actualiza el pedido.'
        };
      }

      const id = insumo.id;
      const nombreClave = insumo.nombre.toLowerCase();

      if (idsIncluidos.has(id) || nombresIncluidos.has(nombreClave)) {
        return {
          error: 'El pedido contiene un material repetido: ' + insumo.nombre + '.'
        };
      }

      idsIncluidos.add(id);
      nombresIncluidos.add(nombreClave);

      const reservado = reservadoPorNombre.get(nombreClave) || 0;
      const maximoPermitido = insumo.stock + reservado;

      if (cantidad > maximoPermitido) {
        return {
          error: 'Stock insuficiente de "' + insumo.nombre +
            '". Disponible para este pedido: ' + maximoPermitido +
            ' unidades. Solicitado: ' + cantidad + '.'
        };
      }

      // Los artículos originales conservan su precio histórico.
      // Los materiales nuevos usan el precio actual del inventario.
      const precio = precioHistoricoPorId.has(id)
        ? precioHistoricoPorId.get(id)
        : (
            precioHistoricoPorNombre.has(nombreClave)
              ? precioHistoricoPorNombre.get(nombreClave)
              : insumo.precio
          );

      if (cantidad > 0) {
        itemsFinales.push({
          id: id,
          nombre: insumo.nombre,
          cantidad: cantidad,
          precioUnitario: precio
        });
      }
    }

    // Preparar cambios por nombre.
    // Detalle_Pedidos no almacena ID, por eso se vincula mediante el nombre oficial.
    const filasPorNombre = new Map();

    filasPedido.forEach(reg => {
      if (!filasPorNombre.has(reg.nombreClave)) {
        filasPorNombre.set(reg.nombreClave, []);
      }

      filasPorNombre.get(reg.nombreClave).push(reg);
    });

    const nombresFinales = new Set(
      itemsFinales.map(it => it.nombre.toLowerCase())
    );

    const fecha = new Date();
    const filasNuevas = [];
    const filasActualizar = [];

    // Cancelar cantidades anteriores que ya no están en el pedido.
    filasPedido.forEach(reg => {
      if (!nombresFinales.has(reg.nombreClave)) {
        filasActualizar.push({
          fila: reg.fila,
          cantidad: 0,
          subtotal: 0,
          estado: 'Cancelado'
        });
      }
    });

    // Actualizar materiales existentes o incorporar materiales nuevos.
    itemsFinales.forEach(item => {
      const clave = item.nombre.toLowerCase();
      const existentes = filasPorNombre.get(clave) || [];

      const filaReutilizable = existentes.length
        ? (
            existentes.find(reg =>
              String(reg.datos[9]).trim().toLowerCase() !== 'aprobado'
            ) || existentes[0]
          )
        : null;

      const subtotal = item.cantidad * item.precioUnitario;

      if (filaReutilizable) {
        filasActualizar.push({
          fila: filaReutilizable.fila,
          nombre: item.nombre,
          cantidad: item.cantidad,
          precio: item.precioUnitario,
          subtotal: subtotal,
          estado: 'Aprobado'
        });

        // Si había filas duplicadas, dejar solo una activa.
        existentes.forEach(reg => {
          if (reg.fila !== filaReutilizable.fila) {
            filasActualizar.push({
              fila: reg.fila,
              cantidad: 0,
              subtotal: 0,
              estado: 'Cancelado'
            });
          }
        });

      } else {
        // Incorporar un material que no estaba en el pedido original.
        filasNuevas.push([
          pedidoId,
          fecha,
          registro[2],
          registro[3],
          registro[4],
          item.nombre,
          item.cantidad,
          item.precioUnitario,
          subtotal,
          'Aprobado'
        ]);
      }
    });

    // Calcular el nuevo total.
    const totalEstimado = itemsFinales.reduce(
      (total, it) => total + it.cantidad * it.precioUnitario,
      0
    );

    let lineasTexto = itemsFinales
      .map(it => `${it.cantidad}x ${it.nombre}`)
      .join(' | ');

    if (comentario) {
      lineasTexto += ` (Nota: ${comentario})`;
    }

    const detalleCompleto = `${lineasTexto} [[JSON:${JSON.stringify({
      items: itemsFinales,
      comentario: comentario || ''
    })}]]`;

    // Aplicar cambios después de validar todos los artículos.
    filasActualizar.forEach(cambio => {
      if (cambio.nombre !== undefined) {
        sheetDetalle.getRange(cambio.fila, 6).setValue(cambio.nombre);
      }

      sheetDetalle.getRange(cambio.fila, 7).setValue(cambio.cantidad);

      if (cambio.precio !== undefined) {
        sheetDetalle.getRange(cambio.fila, 8).setValue(cambio.precio);
      }

      sheetDetalle.getRange(cambio.fila, 9).setValue(cambio.subtotal);
      sheetDetalle.getRange(cambio.fila, 10).setValue(cambio.estado);
    });

    if (filasNuevas.length > 0) {
      sheetDetalle
        .getRange(
          sheetDetalle.getLastRow() + 1,
          1,
          filasNuevas.length,
          10
        )
        .setValues(filasNuevas);
    }

    sheet.getRange(filaNumero, 6).setValue(detalleCompleto);
    sheet.getRange(filaNumero, 7).setValue(totalEstimado);

    SpreadsheetApp.flush();
    ajustarDiferenciaStock(itemsViejos, itemsFinales);

    return {
      exito: true,
      total: totalEstimado,
      items: itemsFinales
    };

  } catch (error) {
    return {
      error: error.message || 'No fue posible actualizar el pedido.'
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


function anularPedidoEncargado(fila, pedidoId, solicitante, motivo, pinIngresado) {
  const PIN_CORRECTO = '1982';
  if (pinIngresado !== PIN_CORRECTO) {
    return { error: 'PIN incorrecto' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Registro_Pedidos');
  const sheetDetalle = ss.getSheetByName('Detalle_Pedidos');

  const detallePrevio = String(sheet.getRange(fila, 6).getValue());

  let detalleAnulado = `PEDIDO CANCELADO`;
  if (motivo && motivo.trim() !== '') {
    detalleAnulado += ` (Motivo: ${motivo.trim()})`;
  }

  sheet.getRange(fila, 6).setValue(detalleAnulado);
  sheet.getRange(fila, 7).setValue(0);

  if (sheetDetalle) {
    const lastRowD = sheetDetalle.getLastRow();
    if (lastRowD > 1) {
      const dataIds = sheetDetalle.getRange(2, 1, lastRowD - 1, 1).getValues();
      for (let i = 0; i < dataIds.length; i++) {
        if (String(dataIds[i][0]).trim() === String(pedidoId).trim()) {
          sheetDetalle.getRange(i + 2, 10).setValue('Cancelado');
        }
      }
    }
  }

  const match = detallePrevio.match(/\[\[JSON:(.*?)\]\]/);
  if (match && match[1]) {
    try {
      const parsed = JSON.parse(match[1]);
      if (parsed.items) {
        devolverStockInsumos(parsed.items);
      }
    } catch(e) {}
  }
  return { exito: true };
}

function inicializarRegistroIDs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shInsumos = ss.getSheetByName('Insumos');
  const shRegistro = ss.getSheetByName('Registro_ID_Insumos');

  if (!shInsumos || !shRegistro) {
    throw new Error('No se encontraron las hojas necesarias.');
  }

  const ultimaFila = shInsumos.getLastRow();

  if (ultimaFila <= 1) {
    return 'No hay identificadores para registrar.';
  }

  const ids = shInsumos
    .getRange(2, 1, ultimaFila - 1, 1)
    .getValues()
    .flat()
    .map(id => String(id).trim())
    .filter(id => /^INS-\d+$/.test(id));

  const ultimaFilaRegistro = shRegistro.getLastRow();

  const existentes = ultimaFilaRegistro > 1
    ? shRegistro.getRange(2, 1, ultimaFilaRegistro - 1, 1)
        .getValues()
        .flat()
        .map(id => String(id).trim())
    : [];

  const registrados = new Set(existentes);
  const nuevos = [];
  const fecha = new Date();

  ids.forEach(id => {
    if (!registrados.has(id)) {
      nuevos.push([id, '', fecha, 'RESERVADO']);
      registrados.add(id);
    }
  });

  if (nuevos.length > 0) {
    shRegistro
      .getRange(shRegistro.getLastRow() + 1, 1, nuevos.length, 4)
      .setValues(nuevos);
  }
}

function prepararCatalogoParaAltaAutomatica() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shInsumos = ss.getSheetByName('Insumos');
  const shRegistro = ss.getSheetByName('Registro_ID_Insumos');

  if (!shInsumos || !shRegistro) {
    throw new Error('No se encontraron las hojas necesarias.');
  }

  const ultimaFila = shInsumos.getLastRow();

  if (ultimaFila <= 1) {
    return 'No hay filas que preparar.';
  }

  const datos = shInsumos
    .getRange(2, 1, ultimaFila - 1, 2)
    .getValues();

  const idsRegistro = shRegistro.getLastRow() > 1
    ? shRegistro.getRange(2, 1, shRegistro.getLastRow() - 1, 1)
        .getValues()
        .flat()
        .map(id => String(id).trim())
    : [];

  const registrados = new Set(idsRegistro);

  let maximo = 0;
  const filasConID = [];

  datos.forEach((fila, i) => {
    const id = String(fila[0]).trim();
    const nombre = String(fila[1]).trim();

    if (id && /^INS-\d+$/.test(id)) {
      if (nombre) {
        throw new Error(
          'La fila ' + (i + 2) + ' todavía tiene un producto. No se modificó nada.'
        );
      }

      if (!registrados.has(id)) {
        throw new Error(
          'El ID ' + id + ' no está en el registro permanente.'
        );
      }

      maximo = Math.max(maximo, Number(id.split('-')[1]));
      filasConID.push(i + 2);
    }
  });

  if (filasConID.length === 0) {
    throw new Error('No se encontraron ID para preparar.');
  }

  filasConID.forEach(fila => {
    shInsumos.getRange(fila, 1).clearContent();
  });

  PropertiesService.getScriptProperties()
    .setProperty('ULTIMO_ID_INSUMO', String(maximo));

  return filasConID.length +
    ' identificadores liberados del catálogo. El próximo será INS-' +
    String(maximo + 1).padStart(2, '0') + '.';
}


function procesarEdicionInsumos(e) {
  if (!e || !e.range) return;

  const hoja = e.range.getSheet();

  if (hoja.getName() !== 'Insumos') return;

  const primeraColumna = e.range.getColumn();
  const ultimaColumna = primeraColumna + e.range.getNumColumns() - 1;

  // Solo actuar si la edición incluye la columna B (nombre).
  if (primeraColumna > 2 || ultimaColumna < 2) return;

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    const ss = e.source;
    const shRegistro = ss.getSheetByName('Registro_ID_Insumos');

    if (!shRegistro) {
      throw new Error('No existe la hoja Registro_ID_Insumos.');
    }

    const propiedades = PropertiesService.getScriptProperties();

    const ultimaFilaRegistro = shRegistro.getLastRow();

    const registros = ultimaFilaRegistro > 1
      ? shRegistro.getRange(2, 1, ultimaFilaRegistro - 1, 4).getValues()
      : [];

    let maximo = Number(
      propiedades.getProperty('ULTIMO_ID_INSUMO') || 0
    );

    const idsRegistrados = new Set();

    registros.forEach(r => {
      const id = String(r[0]).trim();

      if (/^INS-\d+$/.test(id)) {
        idsRegistrados.add(id);
        maximo = Math.max(maximo, Number(id.split('-')[1]));
      }
    });

    const primeraFila = e.range.getRow();
    const cantidadFilas = e.range.getNumRows();

    for (let i = 0; i < cantidadFilas; i++) {
      const fila = primeraFila + i;

      if (fila < 2) continue;

      const datos = hoja.getRange(fila, 1, 1, 2).getValues()[0];

      const idActual = String(datos[0]).trim();
      const nombre = String(datos[1]).trim();

      if (!nombre || idActual) continue;

      maximo++;

      const nuevoID = 'INS-' + String(maximo).padStart(2, '0');

      if (idsRegistrados.has(nuevoID)) {
        throw new Error('El identificador ' + nuevoID + ' ya existe.');
      }

      hoja.getRange(fila, 1).setValue(nuevoID);

      shRegistro.appendRow([
        nuevoID,
        nombre,
        new Date(),
        'ACTIVO'
      ]);

      idsRegistrados.add(nuevoID);

      propiedades.setProperty(
        'ULTIMO_ID_INSUMO',
        String(maximo)
      );
    }

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

function instalarGeneradorAutomaticoIDs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Evitar instalar el mismo disparador varias veces.
  const disparadores = ScriptApp.getProjectTriggers();

  disparadores.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'procesarEdicionInsumos') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('procesarEdicionInsumos')
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  return 'Generador automático de ID instalado correctamente.';
}

function reiniciarContadorIDs() {
  PropertiesService.getScriptProperties()
    .deleteProperty('ULTIMO_ID_INSUMO');

  return 'Contador de IDs reiniciado correctamente.';
}




