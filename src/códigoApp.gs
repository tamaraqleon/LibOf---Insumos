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

function obtenerDetallePedido(pedidoId, pinIngresado) {
  const PIN_CORRECTO = '----';
  if (pinIngresado !== PIN_CORRECTO) {
    return { error: 'PIN incorrecto' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Registro_Pedidos');
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { error: 'No hay pedidos registrados' };

  const data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();

  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(pedidoId).trim()) {
      const detalleRaw = String(data[i][5]);
      let items = [];
      let comentario = '';

      const match = detalleRaw.match(/\[\[JSON:(.*?)\]\]/);
      if (match && match[1]) {
        try {
          const parsed = JSON.parse(match[1]);
          items = parsed.items || [];
          comentario = parsed.comentario || '';
        } catch(e) {}
      } else {
        const partes = detalleRaw.split('|');
        items = partes.map(p => {
          const limpio = p.trim().replace(/\(Nota:.*?\)/, '').trim();
          const matchCant = limpio.match(/^(\d+)x\s*(.*)$/);
          if (matchCant) {
            return {
              nombre: matchCant[2],
              cantidad: parseInt(matchCant[1]),
              precioUnitario: 0
            };
          }
          return { nombre: limpio, cantidad: 1, precioUnitario: 0 };
        });
      }

      return {
        fila: i + 2,
        pedidoId: data[i][0],
        solicitante: data[i][2],
        entidad: data[i][3],
        departamento: data[i][4],
        comentario: comentario,
        items: items
      };
    }
  }

  return { error: 'No se encontró el pedido.' };
}

function actualizarDetalleEncargado(fila, itemsActualizados, comentario, pinIngresado) {
  const PIN_CORRECTO = '1234';
  if (pinIngresado !== PIN_CORRECTO) {
    return { error: 'PIN incorrecto' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Registro_Pedidos');
  const sheetDetalle = ss.getSheetByName('Detalle_Pedidos');

  const detallePrevio = String(sheet.getRange(fila, 6).getValue());
  const pedidoId = sheet.getRange(fila, 1).getValue();
  let itemsViejos = [];
  const match = detallePrevio.match(/\[\[JSON:(.*?)\]\]/);
  if (match && match[1]) {
    try {
      const parsed = JSON.parse(match[1]);
      itemsViejos = parsed.items || [];
    } catch(e) {}
  }

  const itemsFinales = itemsActualizados.filter(it => it.cantidad > 0);

  let totalEstimado = 0;
  itemsFinales.forEach(it => {
    totalEstimado += it.cantidad * (it.precioUnitario || 0);
  });

  let lineasTexto = itemsFinales.map(it => `${it.cantidad}x ${it.nombre}`).join(' | ');
  if (comentario) {
    lineasTexto += ` (Nota: ${comentario})`;
  }

  const detalleCompleto = `${lineasTexto} [[JSON:${JSON.stringify({ items: itemsFinales, comentario: comentario || '' })}]]`;

  sheet.getRange(fila, 6).setValue(detalleCompleto);
  sheet.getRange(fila, 7).setValue(totalEstimado);

  if (sheetDetalle) {
    const lastRowD = sheetDetalle.getLastRow();
    if (lastRowD > 1) {
      const dataDetalle = sheetDetalle.getRange(2, 1, lastRowD - 1, 9).getValues();
      for (let i = 0; i < dataDetalle.length; i++) {
        if (String(dataDetalle[i][0]).trim() === String(pedidoId).trim()) {
          const nombreInsumo = String(dataDetalle[i][5]).trim().toLowerCase();
          const itemNuevo = itemsFinales.find(it => String(it.nombre).trim().toLowerCase() === nombreInsumo);
          
          if (itemNuevo) {
            sheetDetalle.getRange(i + 2, 7).setValue(itemNuevo.cantidad);
            sheetDetalle.getRange(i + 2, 9).setValue(itemNuevo.cantidad * Number(dataDetalle[i][7] || 0));
          } else {
            sheetDetalle.getRange(i + 2, 7).setValue(0);
            sheetDetalle.getRange(i + 2, 9).setValue(0);
            sheetDetalle.getRange(i + 2, 10).setValue('Cancelado');
          }
        }
      }
    }
  }

  ajustarDiferenciaStock(itemsViejos, itemsFinales);

  return { exito: true };
}

function anularPedidoEncargado(fila, pedidoId, solicitante, motivo, pinIngresado) {
  const PIN_CORRECTO = '1234';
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





























