/**
 * ARCHIVO: Postit.gs
 *
 * Módulo de negocio para la gestión de Notas / Post-its.
 *
 * Responsabilidad:
 * - Persistencia de notas en la hoja POSTITS.
 * - Auto-creación de la hoja POSTITS si no existe.
 * - Generación de IDs seguros (ej. POST-2026-0001).
 * - Búsqueda, filtrado y ordenamiento (más recientes primero).
 * - Crear, actualizar, archivar, desarchivar y eliminar notas.
 */

const Postit = {

  NOMBRE_HOJA: 'POSTITS',

  /**
   * Obtiene la hoja POSTITS. Si no existe, la crea con sus encabezados.
   *
   * @returns {GoogleAppsScript.Spreadsheet.Sheet}
   */
  obtenerHoja() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hoja = ss.getSheetByName(this.NOMBRE_HOJA);

    if (!hoja) {
      hoja = ss.insertSheet(this.NOMBRE_HOJA);
      hoja.appendRow(['ID_Postit', 'ID_Cliente', 'Fecha', 'Descripción', 'Archivado']);
    }

    return hoja;
  },

  /**
   * Genera el siguiente ID único secuencial.
   *
   * @param {GoogleAppsScript.Spreadsheet.Sheet} hoja
   * @returns {string} ID generado (ej: POST-2026-0001).
   */
  _generarNuevoId(hoja) {
    const anio = new Date().getFullYear();
    const prefijo = (typeof CONFIG !== 'undefined' && CONFIG.IDS && CONFIG.IDS.POSTIT ? CONFIG.IDS.POSTIT : 'POST-') + anio + '-';

    const data = hoja.getDataRange().getValues();
    let maxNum = 0;

    for (let i = 1; i < data.length; i++) {
      const id = String(data[i][0] || '').trim();
      if (id.startsWith(prefijo)) {
        const numPart = parseInt(id.substring(prefijo.length), 10);
        if (!isNaN(numPart) && numPart > maxNum) {
          maxNum = numPart;
        }
      } else if (id.startsWith('POST-')) {
        const parts = id.split('-');
        const lastPart = parseInt(parts[parts.length - 1], 10);
        if (!isNaN(lastPart) && lastPart > maxNum) {
          maxNum = lastPart;
        }
      }
    }

    return prefijo + String(maxNum + 1).padStart(4, '0');
  },

  /**
   * Obtiene un mapa de ID -> Nombre de clientes leyendo la hoja CLIENTES una sola vez.
   *
   * @returns {Object<string, string>} Mapa de { idCliente: nombreCliente }
   */
  _obtenerMapaClientes() {
    const mapa = {};
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const hojaClientes = ss.getSheetByName(
        typeof CONFIG !== 'undefined' && CONFIG.HOJAS && CONFIG.HOJAS.CLIENTES ? CONFIG.HOJAS.CLIENTES : 'CLIENTES'
      );
      if (!hojaClientes) return mapa;

      const ultimaFila = hojaClientes.getLastRow();
      if (ultimaFila < 2) return mapa;

      // Columna 1 (A) es ID_Cliente, Columna 4 (D) primerNombre, Columna 5 (E) nombreCompleto
      const valores = hojaClientes.getRange(2, 1, ultimaFila - 1, 5).getValues();
      for (let i = 0; i < valores.length; i++) {
        const id = String(valores[i][0] || '').trim();
        if (id) {
          const primerNombre = String(valores[i][3] || '').trim();
          const nombreCompleto = String(valores[i][4] || '').trim();
          mapa[id] = nombreCompleto || primerNombre || id;
        }
      }
    } catch (e) {
      Logger.log('Error en Postit._obtenerMapaClientes: ' + e.message);
    }
    return mapa;
  },

  /**
   * Obtiene todas las notas no archivadas (activas).
   *
   * @returns {{ success: boolean, notas: Array<Object> }}
   */
  obtenerActivos(offset, limit) {
    try {
      const hoja = this.obtenerHoja();
      const datos = hoja.getDataRange().getValues();
      const notas = [];
      const mapaClientes = this._obtenerMapaClientes();

      for (let i = 1; i < datos.length; i++) {
        const fila = datos[i];
        if (!fila[0] && !fila[3]) continue;

        const archivado = fila[4] === true || String(fila[4]).toLowerCase() === 'true';
        if (archivado) {
          continue;
        }

        let fecha = fila[2];
        if (fecha instanceof Date) {
          fecha = fecha.toISOString();
        } else {
          fecha = String(fecha || '');
        }

        const idCliente = String(fila[1] || '').trim();

        notas.push({
          idPostit: String(fila[0] || ''),
          idCliente: idCliente,
          nombreCliente: idCliente ? (mapaClientes[idCliente] || '') : '',
          fecha: fecha,
          descripcion: String(fila[3] || ''),
          archivado: false
        });
      }

      // Ordenar por fecha descendente (más recientes primero)
      notas.sort((a, b) => new Date(b.fecha) - new Date(a.fecha));

      return {
        success: true,
        notas: notas
      };
    } catch (e) {
      Logger.log('Error en Postit.obtenerActivos: ' + e.message);
      return {
        success: false,
        error: e.message
      };
    }
  },

  /**
   * Obtiene todas las notas incluyendo las archivadas.
   *
   * @returns {{ success: boolean, notas: Array<Object> }}
   */
  obtenerTodas() {
    try {
      const hoja = this.obtenerHoja();
      const datos = hoja.getDataRange().getValues();
      const notas = [];
      const mapaClientes = this._obtenerMapaClientes();

      for (let i = 1; i < datos.length; i++) {
        const fila = datos[i];
        if (!fila[0] && !fila[3]) continue;

        const archivado = fila[4] === true || String(fila[4]).toLowerCase() === 'true';

        let fecha = fila[2];
        if (fecha instanceof Date) {
          fecha = fecha.toISOString();
        } else {
          fecha = String(fecha || '');
        }

        const idCliente = String(fila[1] || '').trim();

        notas.push({
          idPostit: String(fila[0] || ''),
          idCliente: idCliente,
          nombreCliente: idCliente ? (mapaClientes[idCliente] || '') : '',
          fecha: fecha,
          descripcion: String(fila[3] || ''),
          archivado: archivado
        });
      }

      notas.sort((a, b) => new Date(b.fecha) - new Date(a.fecha));

      return {
        success: true,
        notas: notas
      };
    } catch (e) {
      Logger.log('Error en Postit.obtenerTodas: ' + e.message);
      return {
        success: false,
        error: e.message
      };
    }
  },

  /**
   * Obtiene una nota por su ID.
   *
   * @param {string} idPostit
   * @returns {Object|null}
   */
  obtenerPorId(idPostit) {
    if (!idPostit) return null;
    const hoja = this.obtenerHoja();
    const datos = hoja.getDataRange().getValues();

    for (let i = 1; i < datos.length; i++) {
      if (String(datos[i][0]).trim() === String(idPostit).trim()) {
        return {
          idPostit: String(datos[i][0]),
          idCliente: String(datos[i][1] || ''),
          fecha: datos[i][2],
          descripcion: String(datos[i][3] || ''),
          archivado: datos[i][4] === true || String(datos[i][4]).toLowerCase() === 'true'
        };
      }
    }
    return null;
  },

  /**
   * Guarda una nota (crea nueva o actualiza existente).
   *
   * @param {Object} datos
   * @returns {{ success: boolean, idPostit?: string, mensaje?: string, error?: string }}
   */
  guardar(datos) {
    try {
      const hoja = this.obtenerHoja();

      if (!datos || !datos.descripcion || String(datos.descripcion).trim() === '') {
        return {
          success: false,
          error: 'La descripción de la nota es obligatoria.'
        };
      }

      const idCliente = datos.idCliente ? String(datos.idCliente).trim() : '';
      const descripcion = String(datos.descripcion).trim();

      // Si viene con idPostit, actualizar
      if (datos.idPostit) {
        const idBuscado = String(datos.idPostit).trim();
        const filas = hoja.getDataRange().getValues();

        for (let i = 1; i < filas.length; i++) {
          if (String(filas[i][0]).trim() === idBuscado) {
            hoja.getRange(i + 1, 2).setValue(idCliente);
            hoja.getRange(i + 1, 3).setValue(new Date());
            hoja.getRange(i + 1, 4).setValue(descripcion);

            return {
              success: true,
              idPostit: idBuscado,
              mensaje: 'Nota actualizada correctamente.'
            };
          }
        }

        return {
          success: false,
          error: 'Nota no encontrada para actualizar.'
        };
      }

      // Crear nueva nota
      const idPostit = this._generarNuevoId(hoja);
      hoja.appendRow([
        idPostit,
        idCliente,
        new Date(),
        descripcion,
        false
      ]);

      return {
        success: true,
        idPostit: idPostit,
        mensaje: 'Nota creada correctamente.'
      };

    } catch (e) {
      Logger.log('Error en Postit.guardar: ' + e.message);
      return {
        success: false,
        error: e.message
      };
    }
  },

  /**
   * Archiva una nota.
   *
   * @param {string|Object} params
   * @returns {{ success: boolean, mensaje?: string, error?: string }}
   */
  archivar(params) {
    try {
      const idPostit = typeof params === 'object' && params !== null ? params.idPostit : params;
      if (!idPostit) {
        return { success: false, error: 'ID de nota obligatorio.' };
      }

      const hoja = this.obtenerHoja();
      const idBuscado = String(idPostit).trim();
      const filas = hoja.getDataRange().getValues();

      for (let i = 1; i < filas.length; i++) {
        if (String(filas[i][0]).trim() === idBuscado) {
          hoja.getRange(i + 1, 5).setValue(true);
          return {
            success: true,
            mensaje: 'Nota archivada correctamente.'
          };
        }
      }

      return { success: false, error: 'Nota no encontrada.' };
    } catch (e) {
      Logger.log('Error en Postit.archivar: ' + e.message);
      return { success: false, error: e.message };
    }
  },

  /**
   * Desarchiva una nota.
   *
   * @param {string|Object} params
   * @returns {{ success: boolean, mensaje?: string, error?: string }}
   */
  desarchivar(params) {
    try {
      const idPostit = typeof params === 'object' && params !== null ? params.idPostit : params;
      if (!idPostit) {
        return { success: false, error: 'ID de nota obligatorio.' };
      }

      const hoja = this.obtenerHoja();
      const idBuscado = String(idPostit).trim();
      const filas = hoja.getDataRange().getValues();

      for (let i = 1; i < filas.length; i++) {
        if (String(filas[i][0]).trim() === idBuscado) {
          hoja.getRange(i + 1, 5).setValue(false);
          return {
            success: true,
            mensaje: 'Nota restaurada correctamente.'
          };
        }
      }

      return { success: false, error: 'Nota no encontrada.' };
    } catch (e) {
      Logger.log('Error en Postit.desarchivar: ' + e.message);
      return { success: false, error: e.message };
    }
  },

  /**
   * Elimina una nota permanentemente.
   *
   * @param {string|Object} params
   * @returns {{ success: boolean, mensaje?: string, error?: string }}
   */
  eliminar(params) {
    try {
      const idPostit = typeof params === 'object' && params !== null ? params.idPostit : params;
      if (!idPostit) {
        return { success: false, error: 'ID de nota obligatorio.' };
      }

      const hoja = this.obtenerHoja();
      const idBuscado = String(idPostit).trim();
      const filas = hoja.getDataRange().getValues();

      for (let i = 1; i < filas.length; i++) {
        if (String(filas[i][0]).trim() === idBuscado) {
          hoja.deleteRow(i + 1);
          return {
            success: true,
            mensaje: 'Nota eliminada correctamente.'
          };
        }
      }

      return { success: false, error: 'Nota no encontrada.' };
    } catch (e) {
      Logger.log('Error en Postit.eliminar: ' + e.message);
      return { success: false, error: e.message };
    }
  }
};


// ============================================================================
// FUNCIONES GLOBALES / COMPATIBILIDAD CON FRONTEND
// ============================================================================

function apiObtenerNotas() {
  return Postit.obtenerActivos();
}

function apiObtenerTodasLasNotas() {
  return Postit.obtenerTodas();
}

function apiGuardarNota(datos) {
  return Postit.guardar(datos);
}

function apiCrearNota(datos) {
  return Postit.guardar(datos);
}

function apiActualizarNota(datos) {
  return Postit.guardar(datos);
}

function apiArchivarNota(params) {
  return Postit.archivar(params);
}

function apiDesarchivarNota(params) {
  return Postit.desarchivar(params);
}

function apiEliminarNota(params) {
  return Postit.eliminar(params);
}
