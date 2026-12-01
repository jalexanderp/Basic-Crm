/**
 * ARCHIVO: CalendarTrabajo.gs
 *
 * Integración con Google Calendar.
 *
 * Responsabilidad:
 * - Obtener el calendario "Trabajo".
 * - Validar disponibilidad.
 * - Aplicar una holgura de 1 hora.
 * - Crear seguimientos de 1 hora.
 * - Configurar recordatorios.
 * - Eliminar un evento de Calendar si es necesario revertirlo.
 *
 * No debe contener:
 * - lógica de clientes.
 * - lógica de eventos de Sheets.
 * - HTML.
 * - lógica de interfaz.
 */

const CalendarTrabajo = {

  /*
   * Nombre utilizado únicamente como referencia
   * y para mensajes de error.
   */
  NOMBRE_CALENDARIO:
    'Trabajo',

  /*
   * Los seguimientos siempre duran una hora.
   */
  DURACION_MINUTOS:
    60,

  /*
   * Debe existir una hora libre antes y después
   * del seguimiento.
   */
  HOLGURA_MINUTOS:
    60,

  /*
   * Por ahora dejamos el recordatorio fijo.
   *
   * Posteriormente podremos volver a leerlo
   * desde CONFIGURACION.
   */
  HORAS_RECORDATORIO:
    24,

  /**
   * Obtiene las horas de anticipación del recordatorio
   * desde la hoja CONFIGURACION.
   *
   * @returns {number}
   */
  obtenerHorasRecordatorio() {
    return Config.obtenerParametro('Horas de anticipación del recordatorio', this.HORAS_RECORDATORIO);
  },


  /**
   * Obtiene el ID del calendario "Trabajo" desde la hoja CONFIGURACION.
   * Busca por el nombre configurado, por variantes comunes y por la columna K (11) como fallback.
   *
   * @returns {string} ID del calendario.
   */
  obtenerIdCalendario() {
    // 1. Búsqueda por la clave oficial configurada
    let id = Config.obtenerParametro(
      CONFIG.CALENDARIO.ID,
      ''
    );

    // 2. Si no lo encuentra, buscar por variantes comunes
    if (!id) {
      const variantes = [
        'ID del calendario de Trabajo',
        'ID del calendario de trabajo',
        'ID Calendario Trabajo',
        'ID Calendario de Trabajo',
        'ID Calendario',
        'ID del calendario',
        'Calendario Trabajo',
        'Calendario'
      ];
      for (let i = 0; i < variantes.length; i++) {
        id = Config.obtenerParametro(variantes[i], '');
        if (id) {
          break;
        }
      }
    }

    // 3. Fallback: buscar directamente en la Columna K (columna 11, fila 2) de CONFIGURACION
    if (!id) {
      try {
        const hoja = Spreadsheet.obtenerHoja(CONFIG.HOJAS.CONFIGURACION);
        const valorK = hoja.getRange(2, 11).getValue();
        if (valorK != null && String(valorK).trim() !== '') {
          id = String(valorK).trim();
        }
      } catch (e) {
        // Fallback silencioso si no se puede leer la celda
      }
    }

    return String(id || '').trim();
  },


  /**
   * Crea una cita de seguimiento en Calendar.
   *
   * Este método solamente debe llamarse cuando
   * el evento requiere seguimiento.
   *
   * @param {Object} datos Datos del evento (incluye duracionMinutos opcional).
   * @param {boolean} [permitirCruce] Si es true, crea la cita aunque se
   *   cruce con otro evento. Si es false y hay cruce, lanza un error con
   *   prefijo CONFLICTO_HORARIO::
   * @returns {Object}
   */
  crearEvento(datos, permitirCruce) {

    if (!datos || typeof datos !== 'object') {

      throw new Error(
        'Los datos del calendario son obligatorios.'
      );
    }

    const calendario =
      this._obtenerCalendario();

    const fechaInicio =
      this._crearFechaHora(
        datos.fechaEvento,
        datos.horaEvento
      );

    // Duración indicada por el usuario (o el valor por defecto).
    const duracionMinutos =
      this._duracionMinutos(datos.duracionMinutos);

    const fechaFin =
      new Date(
        fechaInicio.getTime() +
        duracionMinutos *
        60 *
        1000
      );

    /*
     * Validamos el CRUCE REAL con otros eventos (solapamiento de
     * inicio/fin), SIN holgura. Solo cuando NO se ha autorizado el
     * cruce. Si permitirCruce es true, se omite la validación y la
     * cita puede crearse en paralelo a otras.
     */
    if (permitirCruce !== true) {
      this._validarDisponibilidad(
        calendario,
        fechaInicio,
        fechaFin
      );
    }

    /*
     * Determinamos el tipo de evento y su duración.
     *
     * Un evento se considera "corto" si:
     * - Su tipo es "Llamada"
     * - O su duración es corta (<= 15 minutos)
     *
     * Para eventos cortos, la notificación debe ser un PUSH en la agenda
     * exactamente en el instante en que inicia el evento (0 minutos).
     *
     * Para eventos regulares (seguimientos largos, citas):
     * - Se envía notificación push a la agenda y recordatorio por correo
     *   según las horas configuradas en CONFIGURACION (por defecto 24h).
     */
    const tipoEvento =
      String(datos.tipoEvento || '').trim();

    const esLlamada =
      tipoEvento.toLowerCase() === 'llamada';

    const esCorto =
      esLlamada || duracionMinutos <= 15;

    const minutosRecordatorio =
      esCorto
        ? 0 // Notificación en el instante del evento
        : this.obtenerHorasRecordatorio() * 60;

    const titulo =
      this._crearTitulo(datos);

    const descripcion =
      this._crearDescripcion(datos);

    /*
     * Creamos el evento.
     */
    const evento =
      calendario.createEvent(
        titulo,
        fechaInicio,
        fechaFin,
        {
          description:
            descripcion
        }
      );

    /*
     * Eliminamos los recordatorios automáticos por defecto
     * para asegurar exactamente la configuración deseada.
     */
    evento.removeAllReminders();

    /*
     * Configuramos los recordatorios:
     * SIEMPRE se debe garantizar notificación por correo electrónico (addEmailReminder)
     * para no depender únicamente de notificaciones en el dispositivo/navegador.
     * En Google Calendar, addEmailReminder soporta un mínimo estricto de 5 minutos.
     */
    try {
      if (esCorto) {
        // EVENTOS CORTOS (Llamadas, citas breves <= 15 min):
        // 1. Notificación push en la agenda en el instante del evento (0 min con fallback a 1 y 5 min).
        try {
          evento.addPopupReminder(0);
        } catch (errPush0) {
          try {
            evento.addPopupReminder(1);
          } catch (errPush1) {
            evento.addPopupReminder(5);
          }
        }

        // 2. Notificación por correo electrónico SIEMPRE: 5 minutos antes (mínimo absoluto de Calendar).
        try {
          evento.addEmailReminder(5);
        } catch (eEmailCorto) {
          console.warn('No se pudo agregar email reminder para evento corto: ' + eEmailCorto.message);
        }

      } else {
        // EVENTOS GENERALES / LARGOS (Pruebas de manejo, citas, seguimientos):
        // 1. Notificación push en la agenda
        try {
          evento.addPopupReminder(minutosRecordatorio);
        } catch (ePush) {
          console.warn('No se pudo agregar popup reminder: ' + ePush.message);
        }

        // 2. Notificación por correo electrónico con anticipación configurada (ej. 24 horas)
        if (minutosRecordatorio >= 5) {
          try {
            evento.addEmailReminder(minutosRecordatorio);
          } catch (eEmail) {
            console.warn('No se pudo agregar email reminder anticipado: ' + eEmail.message);
          }
        }

        // 3. Notificación por correo electrónico de último aviso: 5 minutos antes del evento
        if (minutosRecordatorio > 5) {
          try {
            evento.addEmailReminder(5);
          } catch (eEmail5) {
            console.warn('No se pudo agregar email reminder de 5 min: ' + eEmail5.message);
          }
        }
      }
    } catch (errorRecordatorio) {
      console.warn(
        'No fue posible configurar recordatorio en el evento: ' +
        errorRecordatorio.message
      );
    }

    return {

      id:
        evento.getId(),

      titulo:
        titulo,

      fechaInicio:
        fechaInicio,

      fechaFin:
        fechaFin,

      minutosRecordatorio:
        minutosRecordatorio
    };
  },

  /**
   * Crea un evento rápido de 1 minuto sin recordatorio.
   *
   * Se usa para eventos automáticos que deben ser breves.
   *
   * @param {Object} datos
   * @returns {Object}
   */
  crearEventoRapido(datos) {

    if (!datos || typeof datos !== 'object') {
      throw new Error('Los datos del calendario son obligatorios.');
    }

    const calendario = this._obtenerCalendario();

    const fechaInicio = this._crearFechaHora(
      datos.fechaEvento,
      datos.horaEvento
    );

    const fechaFin = new Date(
      fechaInicio.getTime() +
      1 * 60 * 1000
    );

    /*
     * Los eventos automáticos (cumpleaños, postventa, seguimiento
     * inicial) son recordatorios de 1 minuto a las 7:00 AM. NO son
     * citas reales, por lo que NO validamos disponibilidad ni holgura:
     * pueden coincidir varios el mismo día (p. ej. dos clientes que
     * cumplen años la misma fecha).
     */

    const minutosRecordatorio = 0;

    const titulo = this._crearTitulo(datos);

    const descripcion = this._crearDescripcion(datos);

    const evento = calendario.createEvent(
      titulo,
      fechaInicio,
      fechaFin,
      {
        description: descripcion
      }
    );

    evento.removeAllReminders();

    // 1. Push en la agenda en el instante del evento
    try {
      evento.addPopupReminder(0);
    } catch (e0) {
      try {
        evento.addPopupReminder(1);
      } catch (e1) {
        evento.addPopupReminder(5);
      }
    }

    // 2. Notificación por correo electrónico SIEMPRE: 5 minutos antes (mínimo de Google Calendar)
    try {
      evento.addEmailReminder(5);
    } catch (eEmailRapido) {
      console.warn('No se pudo agregar email reminder en evento rápido: ' + eEmailRapido.message);
    }

    return {
      id: evento.getId(),
      titulo: titulo,
      fechaInicio: fechaInicio,
      fechaFin: fechaFin,
      minutosRecordatorio: minutosRecordatorio
    };
  },

  /**
   * Elimina un evento de Calendar.
   *
   * Se utiliza para revertir una operación
   * si posteriormente falla el guardado
   * en Sheets.
   *
   * @param {string} idEventoCalendar
   */
  eliminarEvento(
    idEventoCalendar
  ) {

    if (!idEventoCalendar) {
      return;
    }

    const calendario =
      this._obtenerCalendario();

    const evento =
      calendario.getEventById(
        idEventoCalendar
      );

    if (evento) {

      evento.deleteEvent();
    }
  },


  /**
   * Obtiene el calendario Trabajo
   * utilizando su ID único.
   *
   * @returns {GoogleAppsScript.Calendar.Calendar}
   */
  _obtenerCalendario() {

    const idCalendario =
      this.obtenerIdCalendario();

    if (!idCalendario) {
      throw new Error(
        'El ID del calendario "' +
        this.NOMBRE_CALENDARIO +
        '" no está configurado en la hoja CONFIGURACION.\n' +
        'Por favor, agrega un parámetro con el nombre: "' +
        CONFIG.CALENDARIO.ID +
        '"'
      );
    }

    const calendario =
      CalendarApp.getCalendarById(
        idCalendario
      );

    if (!calendario) {

      throw new Error(
        'No se pudo acceder al calendario "' +
        this.NOMBRE_CALENDARIO +
        '" con el ID: [' + idCalendario + ']. ' +
        'Verifica que el ID sea correcto en CONFIGURACION (columna K) y que tu cuenta tenga permisos de acceso.'
      );
    }

    return calendario;
  },


  /**
   * Valida disponibilidad.
   *
   * Para un seguimiento de:
   *
   * 10:15 - 11:15
   *
   * la ventana protegida será:
   *
   * 09:15 - 12:15
   *
   * Por lo tanto:
   *
   * 09:15 - 10:15
   * genera conflicto.
   *
   * 08:00 - 09:15
   * no genera conflicto.
   *
   * 11:15 - 12:15
   * genera conflicto.
   *
   * 12:15 en adelante
   * no genera conflicto.
   *
   * @param {GoogleAppsScript.Calendar.Calendar} calendario
   * @param {Date} fechaInicio
   * @param {Date} fechaFin
   */
  _validarDisponibilidad(
    calendario,
    fechaInicio,
    fechaFin
  ) {

    // Detección de CRUCE REAL: solapamiento del intervalo del evento
    // [fechaInicio, fechaFin) con eventos existentes. SIN holgura.
    const eventos =
      calendario.getEvents(
        fechaInicio,
        fechaFin
      );

    if (
      !eventos ||
      eventos.length === 0
    ) {

      return;
    }

    const conflicto =
      eventos.find(
        evento => {

          const inicioExistente =
            evento.getStartTime();

          const finExistente =
            evento.getEndTime();

          return (
            inicioExistente < fechaFin &&
            finExistente > fechaInicio
          );
        }
      );

    if (!conflicto) {

      return;
    }

    const inicio =
      Utilities.formatDate(
        conflicto.getStartTime(),
        Session.getScriptTimeZone(),
        'dd/MM/yyyy h:mm a'
      );

    const fin =
      Utilities.formatDate(
        conflicto.getEndTime(),
        Session.getScriptTimeZone(),
        'h:mm a'
      );

    /*
     * Prefijo CONFLICTO_HORARIO:: para que el frontend reconozca que
     * es un cruce de horario (y ofrezca crear el evento en paralelo),
     * en lugar de tratarlo como un error genérico.
     */
    throw new Error(
      'CONFLICTO_HORARIO::' +
      'Ya existe un evento en la misma fecha/hora (' +
      inicio + ' - ' + fin + ').'
    );
  },


  /**
   * Normaliza la duración en minutos (usa DURACION_MINUTOS por defecto).
   *
   * @param {*} valor
   * @returns {number}
   */
  _duracionMinutos(valor) {

    const n = parseInt(valor, 10);

    if (isNaN(n) || n < 1) {
      return this.DURACION_MINUTOS;
    }

    return n;
  },

  /**
   * Convierte fecha y hora en un objeto Date.
   *
   * Acepta:
   *
   * - Date
   * - YYYY-MM-DD
   * - DD/MM/YYYY
   *
   * La hora puede recibirse como:
   *
   * - HH:mm
   * - HH:mm:ss
   *
   * @param {string|Date} fecha
   * @param {string|Date} hora
   * @returns {Date}
   */
  _crearFechaHora(
    fecha,
    hora
  ) {

    if (!fecha) {

      throw new Error(
        'La fecha del seguimiento es obligatoria.'
      );
    }

    if (!hora) {

      throw new Error(
        'La hora del seguimiento es obligatoria.'
      );
    }

    let anio;
    let mes;
    let dia;

    /*
    * CASO 1:
    * La fecha ya viene como Date.
    */
    if (
      Object.prototype.toString.call(fecha) ===
      '[object Date]'
    ) {

      if (isNaN(fecha.getTime())) {

        throw new Error(
          'La fecha del seguimiento no es válida.'
        );
      }

      anio =
        fecha.getFullYear();

      mes =
        fecha.getMonth() + 1;

      dia =
        fecha.getDate();

    } else {

      const fechaTexto =
        String(fecha).trim();

      /*
      * CASO 2:
      * YYYY-MM-DD
      */
      let coincidencia =
        fechaTexto.match(
          /^(\d{4})-(\d{1,2})-(\d{1,2})$/
        );

      if (coincidencia) {

        anio =
          Number(
            coincidencia[1]
          );

        mes =
          Number(
            coincidencia[2]
          );

        dia =
          Number(
            coincidencia[3]
          );

      } else {

        /*
        * CASO 3:
        * DD/MM/YYYY
        */
        coincidencia =
          fechaTexto.match(
            /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/
          );

        if (coincidencia) {

          dia =
            Number(
              coincidencia[1]
            );

          mes =
            Number(
              coincidencia[2]
            );

          anio =
            Number(
              coincidencia[3]
            );

        } else {

          throw new Error(
            'La fecha del seguimiento no es válida.'
          );
        }
      }
    }

    /*
    * Obtenemos hora y minutos.
    */
    let horas;
    let minutos;

    /*
    * Si la hora llega como Date.
    */
    if (
      Object.prototype.toString.call(hora) ===
      '[object Date]'
    ) {

      if (isNaN(hora.getTime())) {

        throw new Error(
          'La hora del seguimiento no es válida.'
        );
      }

      horas =
        hora.getHours();

      minutos =
        hora.getMinutes();

    } else {

      const horaTexto =
        String(hora).trim();

      const coincidenciaHora =
        horaTexto.match(
          /^(\d{1,2}):(\d{2})(?::\d{2})?$/
        );

      if (!coincidenciaHora) {

        throw new Error(
          'La hora del seguimiento no es válida.'
        );
      }

      horas =
        Number(
          coincidenciaHora[1]
        );

      minutos =
        Number(
          coincidenciaHora[2]
        );
    }

    /*
    * Validaciones.
    */
    if (
      !Number.isInteger(anio) ||
      !Number.isInteger(mes) ||
      !Number.isInteger(dia) ||
      !Number.isInteger(horas) ||
      !Number.isInteger(minutos)
    ) {

      throw new Error(
        'La fecha y hora del seguimiento no son válidas.'
      );
    }

    if (
      mes < 1 ||
      mes > 12 ||
      dia < 1 ||
      dia > 31 ||
      horas < 0 ||
      horas > 23 ||
      minutos < 0 ||
      minutos > 59
    ) {

      throw new Error(
        'La fecha y hora del seguimiento no son válidas.'
      );
    }

    /*
    * Creamos la fecha usando la zona horaria
    * del proyecto de Apps Script.
    */
    const resultado =
      new Date(
        anio,
        mes - 1,
        dia,
        horas,
        minutos,
        0,
        0
      );

    /*
    * Evitamos que JavaScript normalice
    * fechas imposibles.
    *
    * Ejemplo:
    * 31/02/2026
    */
    if (
      resultado.getFullYear() !== anio ||
      resultado.getMonth() !== mes - 1 ||
      resultado.getDate() !== dia ||
      resultado.getHours() !== horas ||
      resultado.getMinutes() !== minutos
    ) {

      throw new Error(
        'La fecha y hora del seguimiento no son válidas.'
      );
    }

    return resultado;
  },



  /**
   * Genera el título del seguimiento.
   *
   * @param {Object} datos
   * @returns {string}
   */
  _crearTitulo(datos) {

    const tipo =
      String(
        datos.tipoEvento ||
        'Seguimiento'
      ).trim();

    const nombre =
      String(
        datos.nombreCliente ||
        'Cliente'
      ).trim();

    return (
      'Seguimiento - ' +
      tipo +
      ' - ' +
      nombre
    );
  },


  /**
   * Genera la descripción del evento que aparecerá en Google Calendar.
   *
   * Incluye de forma destacada el enlace directo para enviar mensaje de WhatsApp,
   * permitiendo que tanto en el correo de notificación como en la ventana
   * emergente del evento se pueda hacer clic directamente para abrir WhatsApp Web o App.
   *
   * @param {Object} datos
   * @returns {string}
   */
  _crearDescripcion(datos) {

    const comentarioTexto = String(datos.comentario || '').trim();

    // 1. Extraer si el comentario ya contiene un link directo de WhatsApp
    let linkWhatsApp = '';
    const matchUrl = comentarioTexto.match(/https?:\/\/(?:api\.whatsapp\.com|wa\.me)\/\S+/i);
    if (matchUrl) {
      linkWhatsApp = matchUrl[0];
    }

    // 2. Si no tiene link en el comentario pero tenemos el celular del cliente, generarlo automáticamente
    if (!linkWhatsApp && datos.celularCliente) {
      const mensajeWhatsApp = 'Hola ' + String(datos.nombreCliente || '').trim() + ', te saludo respecto a: ' + String(datos.tipoEvento || 'tu seguimiento') + '.';
      linkWhatsApp = Utils.generarUrlWhatsApp(datos.celularCliente, mensajeWhatsApp);
    }

    const lineas = [];

    // ENLACE DIRECTO DESTACADO AL INICIO DE LA DESCRIPCIÓN:
    // Al estar arriba, es inmediatamente visible y clickeable en emails y alertas emergentes.
    if (linkWhatsApp) {
      lineas.push('📲 ENVIAR WHATSAPP:');
      lineas.push(linkWhatsApp);
      lineas.push('----------------------------------------');
      lineas.push('');
    }

    lineas.push('Cliente: ' + String(datos.nombreCliente || ''));
    lineas.push('ID Cliente: ' + String(datos.idCliente || ''));
    if (datos.celularCliente) {
      lineas.push('Celular: ' + String(datos.celularCliente));
    }
    lineas.push('Tipo de evento: ' + String(datos.tipoEvento || ''));
    lineas.push('');
    lineas.push('Motivo del seguimiento:');
    lineas.push(String(datos.motivoSeguimiento || ''));
    lineas.push('');
    lineas.push('Comentario del evento:');
    lineas.push(comentarioTexto);
    lineas.push('');
    lineas.push('Resultado:');
    lineas.push(String(datos.resultadoEvento || ''));
    lineas.push('');
    lineas.push('ID Evento CRM: ' + String(datos.idEvento || ''));

    return lineas.join('\n');
  },

  /**
   * Obtiene el ID del calendario predeterminado.
   * Usa esta función para obtener el ID correcto de tu calendario.
   *
   * @returns {string}
   */
  getCalendarId() {
    const calendar = CalendarApp.getDefaultCalendar();
    return calendar.getId();
  },

  /**
   * Lista los calendarios disponibles.
   * Usa esta función para encontrar el ID de tu calendario "Trabajo".
   *
   * @returns {Array<string>}
   */
  listCalendars() {
    const calendars = CalendarApp.getAllCalendars();
    return calendars.map(cal => ({
      name: cal.getName(),
      id: cal.getId()
    }));
  }

};

/**
 * FUNCIÓN DE DIAGNÓSTICO DEL CALENDARIO
 */
CalendarTrabajo.probarConexion = function() {
  Logger.log('====================================================');
  Logger.log('      DIAGNÓSTICO DE GOOGLE CALENDAR (CRM V3)       ');
  Logger.log('====================================================');

  // 1. Lectura del ID
  const idConfigurado = CalendarTrabajo.obtenerIdCalendario();
  Logger.log('1. ID leído desde CONFIGURACION: [' + idConfigurado + ']');

  if (!idConfigurado) {
    Logger.log('❌ ERROR: No se encontró ningún valor para el ID del calendario en la hoja CONFIGURACION.');
    Logger.log('   Asegúrate de que la Fila 1 tenga "ID del calendario Trabajo" y la Fila 2 tenga el ID.');
    Logger.log('   O colócalo en la Columna K (fila 2).');
    _imprimirCalendariosDisponibles();
    return;
  }

  // 2. Prueba de acceso a CalendarApp
  try {
    const calendario = CalendarApp.getCalendarById(idConfigurado);

    if (!calendario) {
      Logger.log('❌ ERROR: Google Calendar no encontró ningún calendario con el ID: [' + idConfigurado + ']');
      Logger.log('   Posibles causas:');
      Logger.log('   a) Pusiste el nombre del calendario (ej. "Trabajo") en vez del ID largo.');
      Logger.log('   b) El calendario fue creado con otra cuenta y no está compartido con esta cuenta.');
      Logger.log('   c) El ID tiene caracteres erróneos o espacios.');
      _imprimirCalendariosDisponibles();
      return;
    }

    Logger.log('✅ CONEXIÓN EXITOSA con el calendario:');
    Logger.log('   - Nombre: ' + calendario.getName());
    Logger.log('   - Zona Horaria: ' + calendario.getTimeZone());
    Logger.log('   - ID: ' + calendario.getId());

    // 3. Prueba de creación y eliminación de evento de prueba
    try {
      const ahora = new Date();
      const inicioPrueba = new Date(ahora.getTime() + 10 * 60 * 1000);
      const finPrueba = new Date(inicioPrueba.getTime() + 30 * 60 * 1000);

      const eventoPrueba = calendario.createEvent(
        '[PRUEBA CRM] Test de conexión',
        inicioPrueba,
        finPrueba,
        { description: 'Evento temporal de diagnóstico generado por CRM' }
      );

      Logger.log('✅ Permisos de ESCRITURA correctos (evento de prueba creado: ' + eventoPrueba.getId() + ')');

      // Prueba de notificación push inmediata (0 minutos)
      eventoPrueba.removeAllReminders();
      try {
        eventoPrueba.addPopupReminder(0);
        Logger.log('✅ Notificación PUSH (0 minutos / instante del evento): SOPORTADA (Popups: ' + JSON.stringify(eventoPrueba.getPopupReminders()) + ')');
      } catch (errPush0) {
        Logger.log('⚠️ Notificación push a 0 min falló (' + errPush0.message + '), probando fallback a 1 min...');
        try {
          eventoPrueba.addPopupReminder(1);
          Logger.log('✅ Fallback push a 1 minuto soportado');
        } catch (errPush1) {
          eventoPrueba.addPopupReminder(5);
          Logger.log('✅ Fallback push a 5 minutos soportado');
        }
      }

      // Eliminar el evento de prueba inmediatamente
      eventoPrueba.deleteEvent();
      Logger.log('✅ Evento de prueba eliminado correctamente.');
      Logger.log('🎉 ¡TODO ESTÁ CONFIGURADO Y FUNCIONANDO CORRECTAMENTE!');

    } catch (errorEscritura) {
      Logger.log('⚠️ Error al intentar crear evento de prueba: ' + errorEscritura.message);
      Logger.log('   Verifica que tu cuenta tenga permisos de "Hacer cambios en eventos" en este calendario.');
    }

  } catch (errorGeneral) {
    Logger.log('❌ Excepción al acceder a CalendarApp: ' + errorGeneral.message);
  }
}

/**
 * Función auxiliar para listar calendarios disponibles en los logs.
 */
function _imprimirCalendariosDisponibles() {
  Logger.log('\n--- CALENDARIOS DISPONIBLES EN TU CUENTA DE GOOGLE ---');
  try {
    const predeterminado = CalendarApp.getDefaultCalendar();
    Logger.log('⭐ Calendario Predeterminado:');
    Logger.log('   Nombre: ' + predeterminado.getName());
    Logger.log('   ID: ' + predeterminado.getId());
    Logger.log('');

    const todos = CalendarApp.getAllCalendars();
    Logger.log('📅 Todos los calendarios (' + todos.length + ' encontrados):');
    todos.forEach((cal, index) => {
      Logger.log('   [' + (index + 1) + '] Nombre: "' + cal.getName() + '" | ID: ' + cal.getId());
    });
    Logger.log('----------------------------------------------------');
    Logger.log('👉 Copia el ID del calendario que deseas usar y pégalo en la Fila 2 de la columna K en CONFIGURACION.');
  } catch (e) {
    Logger.log('No se pudieron listar los calendarios: ' + e.message);
  }
}
