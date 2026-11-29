/**
 * ARCHIVO: Cliente.gs
 * Lógica de negocio relacionada con clientes.
 *
 * Responsabilidad:
 * - Leer clientes desde la hoja CLIENTES.
 * - Convertir filas de Sheets en objetos de cliente.
 * - Buscar clientes por ID.
 * - Buscar clientes por nombre o celular.
 * - Validar y crear nuevos clientes.
 * - Actualizar clientes existentes.
 * - Generar IDs de cliente de forma segura.
 *
 * No debe contener:
 * - HTML.
 * - lógica de navegación.
 * - lógica de interfaz.
 * - código de google.script.run.
 * - lógica relacionada con eventos.
 */

const Cliente = {

  /**
   * Obtiene los clientes existentes con paginación.
   *
   * Los clientes se devuelven ordenados desde el
   * más reciente hasta el más antiguo según
   * la fecha de registro.
   *
   * @param {number} [offset] Índice desde el cual comenzar (por defecto 0).
   * @param {number} [limit] Número máximo de clientes a devolver (por defecto 5).
   * @returns {{clientes: Array<Object>, total: number, offset: number, limit: number}}
   */
  obtenerTodos(offset, limit) {

    offset = offset || 0;
    limit = limit || 5;

    const hoja =
      Spreadsheet.obtenerHoja(
        CONFIG.HOJAS.CLIENTES
      );

    const valores =
      hoja.getDataRange().getValues();

    if (valores.length <= 1) {
      return {
        clientes: [],
        total: 0,
        offset: offset,
        limit: limit
      };
    }

    const filas = valores
      .slice(1)
      .filter(fila =>
        fila.some(valor => valor !== '')
      );

    filas.sort((a, b) => {

      const fechaA =
        this._valorFechaOrdenamiento(a[1]);

      const fechaB =
        this._valorFechaOrdenamiento(b[1]);

      return fechaB - fechaA;
    });

    // Aplicar paginación
    const total = filas.length;
    const filasPaginadas = filas.slice(offset, offset + limit);

    const clientes = filasPaginadas.map(
      fila => this._filaAObjeto(fila)
    );

    // Adjuntar a cada cliente su próximo evento (fecha futura más
    // cercana). Se lee la hoja EVENTOS una sola vez.
    this._adjuntarProximoEvento(clientes);

    // Adjuntar el estado calculado (Cliente/Perdido/Seguimiento).
    this._adjuntarEstado(clientes);

    return {
      clientes: clientes,
      total: total,
      offset: offset,
      limit: limit
    };
  },


  /**
   * Adjunta a cada cliente su próximo evento en el campo proximoEvento.
   * Si no tiene, queda como null.
   *
   * @param {Array<Object>} clientes
   */
  _adjuntarProximoEvento(clientes) {

    if (!clientes || !clientes.length) {
      return;
    }

    const ids = clientes.map(c => c.idCliente);

    const proximos =
      Evento.obtenerProximosPorClientes(ids);

    clientes.forEach(cliente => {
      cliente.proximoEvento =
        proximos[cliente.idCliente] || null;
    });
  },


  /**
   * Adjunta a cada cliente su estado calculado (campo estadoCalculado),
   * según reglas de negocio que cruzan VENTAS y EVENTOS:
   *
   *   - 'Cliente'     : tiene al menos una venta.
   *   - 'Perdido'     : (sin venta) tiene un evento "Desiste del negocio".
   *   - 'Seguimiento' : (sin venta ni desistir) tiene eventos en curso,
   *                     o es un cliente sin eventos aún (por defecto).
   *
   * No modifica el campo tipoCliente ni ninguna otra lógica.
   *
   * @param {Array<Object>} clientes
   */
  _adjuntarEstado(clientes) {

    if (!clientes || !clientes.length) {
      return;
    }

    const ids = clientes.map(c => c.idCliente);

    // Clientes con al menos una venta.
    const conVenta = Venta.clientesConVenta();

    // Estado por eventos (desistió / tiene seguimiento).
    const porEventos = Evento.analizarEstadoPorClientes(ids);

    clientes.forEach(cliente => {

      const id = cliente.idCliente;

      // 1) Con venta => Cliente.
      if (conVenta[id]) {
        cliente.estadoCalculado = 'Cliente';
        return;
      }

      const info = porEventos[id];

      // 2) Desistió => Perdido.
      if (info && info.desistio) {
        cliente.estadoCalculado = 'Perdido';
        return;
      }

      // 3) En cualquier otro caso => Seguimiento (incluye clientes
      //    nuevos sin eventos, según la regla acordada).
      cliente.estadoCalculado = 'Seguimiento';
    });
  },


  /**
   * Busca clientes por nombre completo
   * o celular.
   *
   * La búsqueda se realiza directamente
   * sobre todos los registros de Sheets.
   *
   * @param {string} termino
   * @returns {Array<Object>}
   */
  buscar(termino) {

    const textoBuscado =
      Utils.texto(termino).toLowerCase();

    if (!textoBuscado) {
      return [];
    }

    const hoja =
      Spreadsheet.obtenerHoja(
        CONFIG.HOJAS.CLIENTES
      );

    const ultimaFila =
      hoja.getLastRow();

    if (ultimaFila < 2) {
      return [];
    }

    const valores =
      hoja
        .getRange(
          2,
          1,
          ultimaFila - 1,
          13
        )
        .getValues();

    const resultados =
      valores.filter(fila => {

        const id =
          Utils.texto(
            fila[0]
          ).toLowerCase();

        const primerNombre =
          Utils.texto(
            fila[3]
          ).toLowerCase();

        const nombre =
          Utils.texto(
            fila[4]
          ).toLowerCase();

        const celular =
          Utils.texto(
            fila[5]
          ).toLowerCase();

        return (
          id.includes(textoBuscado) ||
          primerNombre.includes(textoBuscado) ||
          nombre.includes(textoBuscado) ||
          celular.includes(textoBuscado)
        );
      });

    resultados.sort((a, b) => {

      const fechaA =
        this._valorFechaOrdenamiento(a[1]);

      const fechaB =
        this._valorFechaOrdenamiento(b[1]);

      return fechaB - fechaA;
    });

    const clientes = resultados.map(
      fila => this._filaAObjeto(fila)
    );

    this._adjuntarProximoEvento(clientes);
    this._adjuntarEstado(clientes);

    return clientes;
  },


  /**
   * Obtiene un cliente por su ID.
   *
   * Esta función NO utiliza obtenerTodos().
   *
   * De esta forma, abrir una ficha individual
   * no obliga a construir y enviar todos los
   * clientes al frontend.
   *
   * @param {string} idCliente
   * @returns {Object|null}
   */
  obtenerPorId(idCliente) {

    const idBuscado =
      Utils.texto(idCliente);

    if (!idBuscado) {
      return null;
    }

    const hoja =
      Spreadsheet.obtenerHoja(
        CONFIG.HOJAS.CLIENTES
      );

    const ultimaFila =
      hoja.getLastRow();

    if (ultimaFila < 2) {
      return null;
    }

    const valores =
      hoja
        .getRange(
          2,
          1,
          ultimaFila - 1,
          13
        )
        .getValues();

    for (let i = 0; i < valores.length; i++) {

      const idFila =
        Utils.texto(
          valores[i][0]
        );

      if (idFila === idBuscado) {

        const cliente = this._filaAObjeto(
          valores[i]
        );

        // Adjuntar el estado calculado también en la ficha individual.
        this._adjuntarEstado([cliente]);

        return cliente;
      }
    }

    return null;
  },


  /**
   * Crea un nuevo cliente.
   *
   * @param {Object} datos
   * @returns {Object}
   */
  crear(datos) {

    const datosNormalizados =
      this._normalizarDatos(datos);

    this._validarDatosCrear(
      datosNormalizados
    );

    const lock =
      LockService.getScriptLock();

    lock.waitLock(30000);

    try {

      const hoja =
        Spreadsheet.obtenerHoja(
          CONFIG.HOJAS.CLIENTES
        );

      const ultimaFila =
        hoja.getLastRow();

      const idsExistentes =
        ultimaFila > 1
          ? hoja
              .getRange(
                2,
                1,
                ultimaFila - 1,
                1
              )
              .getValues()
              .map(fila => fila[0])
          : [];

      const idCliente =
        Utils.generarSiguienteId(
          idsExistentes,
          CONFIG.IDS.CLIENTE
        );

      const fechaRegistro =
        new Date();

      const fila = [

        idCliente,

        fechaRegistro,

        'Lead',

        datosNormalizados.primerNombre,

        datosNormalizados.nombreCompleto,

        datosNormalizados.celular,

        datosNormalizados.email,

        datosNormalizados.fechaNacimiento,

        datosNormalizados.primerVehiculoInteres,

        datosNormalizados.segundoVehiculoInteres,

        datosNormalizados.primerVehiculoRetoma,

        datosNormalizados.segundoVehiculoRetoma,

        datosNormalizados.infoAdicional
      ];

      hoja.appendRow(fila);

      const clienteNuevo = this._filaAObjeto(fila);

      // Generar evento de seguimiento inicial automáticamente
      Evento.crearSeguimientoInicial(
        clienteNuevo
      );

      // Si tiene fecha de nacimiento, generar evento de cumpleaños
      if (clienteNuevo.fechaNacimiento) {
        Evento.crearEventoCumpleanos(
          clienteNuevo
        );
      }

      return clienteNuevo;

    } finally {

      lock.releaseLock();
    }
  },


  /**
   * Actualiza un cliente existente.
   *
   * @param {Object} datos
   * @returns {Object}
   */
  actualizar(datos) {

    if (
      !datos ||
      typeof datos !== 'object'
    ) {
      throw new Error(
        'Los datos del cliente son obligatorios.'
      );
    }

    const idCliente =
      Utils.texto(datos.idCliente);

    if (!idCliente) {
      throw new Error(
        'El ID del cliente es obligatorio.'
      );
    }

    const datosNormalizados =
      this._normalizarDatos(datos);

    this._validarDatosCrear(
      datosNormalizados
    );

    const lock =
      LockService.getScriptLock();

    lock.waitLock(30000);

    try {

      const hoja =
        Spreadsheet.obtenerHoja(
          CONFIG.HOJAS.CLIENTES
        );

      const ultimaFila =
        hoja.getLastRow();

      if (ultimaFila < 2) {
        throw new Error(
          'No existen clientes registrados.'
        );
      }

      const ids =
        hoja
          .getRange(
            2,
            1,
            ultimaFila - 1,
            1
          )
          .getValues();

      let numeroFila = -1;

      for (
        let i = 0;
        i < ids.length;
        i++
      ) {

        const idFila =
          Utils.texto(
            ids[i][0]
          );

        if (idFila === idCliente) {

          numeroFila = i + 2;
          break;
        }
      }

      if (numeroFila === -1) {
        throw new Error(
          'No se encontró el cliente indicado.'
        );
      }

      const datosFila = [

        datosNormalizados.primerNombre,

        datosNormalizados.nombreCompleto,

        datosNormalizados.celular,

        datosNormalizados.email,

        datosNormalizados.fechaNacimiento,

        datosNormalizados.primerVehiculoInteres,

        datosNormalizados.segundoVehiculoInteres,

        datosNormalizados.primerVehiculoRetoma,

        datosNormalizados.segundoVehiculoRetoma,

        datosNormalizados.infoAdicional
      ];

      hoja
        .getRange(
          numeroFila,
          4,
          1,
          10
        )
        .setValues([
          datosFila
        ]);

      const filaActualizada =
        hoja
          .getRange(
            numeroFila,
            1,
            1,
            13
          )
          .getValues()[0];

      const clienteActualizado = this._filaAObjeto(
        filaActualizada
      );

      // Actualizar eventos automáticos si hay cambios
      this.actualizarEventosAutomaticos(clienteActualizado);

      return clienteActualizado;

    } finally {

      lock.releaseLock();
    }
  },

  /**
   * Actualiza los eventos automáticos cuando un cliente cambia.
   *
   * @param {Object} cliente
   */
  actualizarEventosAutomaticos(cliente) {

    // Si cambió la fecha de nacimiento, actualizar evento de cumpleaños
    if (cliente.fechaNacimiento) {
      Evento.actualizarEventoCumpleanos(cliente);
    }

    // NOTA: La generación automática de eventos de postventa se ha
    // DESACTIVADO temporalmente. Estaba ligada a la fecha de REGISTRO
    // del cliente y se disparaba en cada edición, creando eventos de
    // postventa (3/6/12 meses) para clientes que no han comprado ningún
    // vehículo. La postventa debe generarse a partir de una VENTA real
    // (fecha de venta), lo cual se implementará cuando exista el flujo
    // de ventas. Hasta entonces NO se generan eventos de postventa.
    //
    // if (cliente.fechaRegistro) {
    //   Evento.actualizarEventosPostventa(cliente);
    // }
  },

  /**
   * Genera un link de WhatsApp con el mensaje formateado.
   *
   * @param {Object} datos
   * @returns {string}
   */
  generarLinkWhatsApp(datos) {

    if (!datos || typeof datos !== 'object') {
      return '';
    }

    // Reemplazar las variables de plantilla en el mensaje y luego
    // construir el enlace de WhatsApp con el texto ya codificado.
    // Toda la lógica de plantilla y URL-encode vive en Utils.
    const mensajeFormateado = Utils.aplicarPlantilla(datos.mensaje, {
      primerNombre: datos.primerNombre,
      nombreCompleto: datos.nombreCompleto,
      celular: datos.celular
    });

    return Utils.generarUrlWhatsApp(datos.celular, mensajeFormateado);
  },


  /**
   * Normaliza los datos recibidos.
   *
   * @param {Object} datos
   * @returns {Object}
   */
  _normalizarDatos(datos) {

    datos = datos || {};

    return {

      primerNombre:
        Utils.texto(
          datos.primerNombre
        ),

      nombreCompleto:
        Utils.texto(
          datos.nombreCompleto
        ),

      celular:
        Utils.texto(
          datos.celular
        ),

      email:
        Utils.texto(
          datos.email
        ),

      fechaNacimiento:
        this._normalizarFecha(
          datos.fechaNacimiento
        ),

      primerVehiculoInteres:
        Utils.texto(
          datos.primerVehiculoInteres
        ),

      segundoVehiculoInteres:
        Utils.texto(
          datos.segundoVehiculoInteres
        ),

      primerVehiculoRetoma:
        Utils.texto(
          datos.primerVehiculoRetoma
        ),

      segundoVehiculoRetoma:
        Utils.texto(
          datos.segundoVehiculoRetoma
        ),

      infoAdicional:
        Utils.texto(
          datos.infoAdicional
        )
    };
  },


  /**
   * Convierte una fecha recibida desde frontend o desde Sheets.
   *
   * @param {*} valor
   * @returns {Date|string}
   */
  _normalizarFecha(valor) {

    if (
      valor instanceof Date &&
      !isNaN(valor.getTime())
    ) {
      return valor;
    }

    const texto =
      Utils.texto(valor);

    if (!texto) {
      return '';
    }

    // Parsear como YYYY-MM-DD (formato de <input type="date">)
    // Se construye manualmente en hora LOCAL para evitar
    // el desfase de zona horaria que produce new Date("YYYY-MM-DD")
    // (que interpreta la cadena como UTC).
    const partes = texto.split('-');
    if (partes.length !== 3) {
      return '';
    }

    const anio = Number(partes[0]);
    const mes = Number(partes[1]);
    const dia = Number(partes[2].substring(0, 2));

    if (
      !Number.isInteger(anio) ||
      !Number.isInteger(mes) ||
      !Number.isInteger(dia)
    ) {
      return '';
    }

    // Crear fecha en hora LOCAL (mediodía para evitar cualquier
    // ambigüedad de zona horaria al leerla posteriormente).
    const fecha = new Date(anio, mes - 1, dia, 12, 0, 0, 0);

    // Validar que la fecha es válida (detecta fechas imposibles como 31/02)
    if (
      fecha.getFullYear() !== anio ||
      fecha.getMonth() !== mes - 1 ||
      fecha.getDate() !== dia
    ) {
      return '';
    }

    return fecha;
  },


  /**
   * Valida los datos necesarios.
   *
   * @param {Object} datos
   */
  _validarDatosCrear(datos) {

    const errores = [];

    if (!datos.primerNombre) {

      errores.push(
        'El primer nombre es obligatorio.'
      );
    }

    if (!datos.nombreCompleto) {

      errores.push(
        'El nombre completo es obligatorio.'
      );
    }

    if (!datos.celular) {

      errores.push(
        'El celular es obligatorio.'
      );
    }

    if (!datos.primerVehiculoInteres) {

      errores.push(
        'El primer vehículo de interés es obligatorio.'
      );
    }

    if (
      datos.fechaNacimiento &&
      !this._esFechaValida(
        datos.fechaNacimiento
      )
    ) {

      errores.push(
        'La fecha de nacimiento no es válida.'
      );
    }

    if (errores.length > 0) {

      throw new Error(
        errores.join(' ')
      );
    }
  },


  /**
   * Comprueba si una fecha es válida.
   *
   * @param {*} valor
   * @returns {boolean}
   */
  _esFechaValida(valor) {

    return (
      valor instanceof Date &&
      !isNaN(valor.getTime())
    );
  },


  /**
   * Convierte una fila de CLIENTES
   * en un objeto cliente.
   *
   * @param {Array} fila
   * @returns {Object}
   */
  _filaAObjeto(fila) {

    return {

      idCliente:
        Utils.texto(fila[0]),

      fechaRegistro:
        Utils.fecha(fila[1]),

      tipoCliente:
        Utils.texto(fila[2]),

      primerNombre:
        Utils.texto(fila[3]),

      nombreCompleto:
        Utils.texto(fila[4]),

      celular:
        Utils.texto(fila[5]),

      email:
        Utils.texto(fila[6]),

      // La fecha de nacimiento se devuelve como texto (yyyy-MM-dd o '')
      // para que el objeto sea serializable sin problemas al frontend.
      // La conversión a Date se hace internamente donde se necesite
      // (por ejemplo al crear el evento de cumpleaños).
      fechaNacimiento:
        Utils.fecha(fila[7]),

      primerVehiculoInteres:
        Utils.texto(fila[8]),

      segundoVehiculoInteres:
        Utils.texto(fila[9]),

      primerVehiculoRetoma:
        Utils.texto(fila[10]),

      segundoVehiculoRetoma:
        Utils.texto(fila[11]),

      infoAdicional:
        Utils.texto(fila[12])
    };
  },


  /**
   * Obtiene un valor numérico para ordenar
   * las filas por fecha de registro.
   *
   * @param {*} valor
   * @returns {number}
   */
  _valorFechaOrdenamiento(valor) {

    if (this._esFechaValida(valor)) {
      return valor.getTime();
    }

    const fecha =
      new Date(valor);

    if (!isNaN(fecha.getTime())) {
      return fecha.getTime();
    }

    return 0;
  }

};



/**
 * FUNCIÓN DE DIAGNÓSTICO (ejecutar manualmente desde el editor de Apps Script).
 *
 * Ayuda a averiguar por qué "No hay clientes para mostrar".
 * Ejecuta esta función y revisa "Ver > Registros" (Ctrl+Enter).
 */
function diagnosticarClientes() {

  // 1. ¿El script está vinculado a una hoja de cálculo?
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    Logger.log('ERROR: getActiveSpreadsheet() devolvió null.');
    Logger.log('El script NO está vinculado a una hoja de cálculo (es standalone).');
    return;
  }
  Logger.log('Spreadsheet activo: ' + ss.getName() + ' (id: ' + ss.getId() + ')');

  // 2. Listar todas las hojas disponibles.
  const hojas = ss.getSheets().map(function (h) { return h.getName(); });
  Logger.log('Hojas disponibles: ' + JSON.stringify(hojas));

  // 3. ¿Existe la hoja CLIENTES con el nombre exacto configurado?
  Logger.log('Nombre esperado (CONFIG.HOJAS.CLIENTES): "' + CONFIG.HOJAS.CLIENTES + '"');
  const hojaClientes = ss.getSheetByName(CONFIG.HOJAS.CLIENTES);
  if (!hojaClientes) {
    Logger.log('ERROR: No se encontró una hoja con ese nombre exacto.');
    return;
  }

  // 4. ¿Cuántas filas tiene?
  const valores = hojaClientes.getDataRange().getValues();
  Logger.log('Filas totales en CLIENTES (incluye encabezado): ' + valores.length);
  if (valores.length > 0) {
    Logger.log('Fila 1 (encabezados): ' + JSON.stringify(valores[0]));
  }
  if (valores.length > 1) {
    Logger.log('Fila 2 (primer cliente): ' + JSON.stringify(valores[1]));
  }

  // 5. ¿Qué devuelve obtenerTodos()?
  try {
    const clientes = Cliente.obtenerTodos();
    Logger.log('Cliente.obtenerTodos() devolvió ' + clientes.length + ' clientes.');
    if (clientes.length > 0) {
      Logger.log('Primer cliente: ' + JSON.stringify(clientes[0]));
    }
  } catch (e) {
    Logger.log('ERROR en obtenerTodos(): ' + e.message);
  }
}
