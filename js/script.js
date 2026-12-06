(function () {
    // --- CONSTANTES ---
    function createScopedStorageKeys(keys, namespace) {
        return Object.fromEntries(Object.entries(keys).map(([name, legacyKey]) => {
            const scopedKey = `${namespace}${legacyKey}`;
            try {
                if (localStorage.getItem(scopedKey) === null) {
                    const legacyValue = localStorage.getItem(legacyKey);
                    if (legacyValue !== null) localStorage.setItem(scopedKey, legacyValue);
                }
            } catch (error) {
                console.error(`No se pudo migrar la clave de almacenamiento "${legacyKey}".`, error);
            }
            return [name, scopedKey];
        }));
    }

    const STORAGE_NAMESPACE = 'cronograma-servicio:';
    const KEYS = createScopedStorageKeys({
        CONDUCTORES: 'conductores_v1',
        LUGARES: 'lugares_v1',
        GRUPOS: 'grupos_v1',
        MAPA: 'mapa_coherencia_v1',
        MANUALES: 'manuales_v5',
        BLOQUEADOS: 'bloqueados_v1',
        HORARIO: 'horario_v2',
        CONFIG_COLS: 'config_cols_v1',
        CONFIG_ORDER: 'config_order_v3',
        CONFIG_DIAS: 'config_dias_v1',
        EXTRAS: 'filas_extras_v2',
        ASIGNACIONES: 'asignaciones_v1',
        COMENTARIOS: 'comentarios_v1',
        START_WEEK: 'start_week_v1',
        THEME: 'theme_v1',
        CONFIG_TERRITORIOS: 'config_ter_v1',
        SEMANAS_CUSTOM: 'semanas_custom_v1', // Nueva llave para semanas personalizadas
        HORARIOS_CUSTOM: 'horarios_custom_v1', // Nueva llave para horarios personalizados por día
        REGLAS_GENERACION: 'reglas_generacion_v1',
        RANGO_FECHAS: 'rango_fechas_v1'
    }, STORAGE_NAMESPACE);

    const COL_DEFS = {
        lug: "Lugar de salida",
        ter: "Territorio",
        cond: "Conductor",
        gru: "Grupo"
    };
    const MIN_TERRITORY_GAP_DAYS = 5;
    const MIN_TERRITORY_PART_GAP_DAYS = 2;
    const getParteTerritorio = (territorio) => {
        const match = territorio.trim().match(/^(.*?)[\s-]+([AB])$/i);
        return match ? { base: match[1].trim().toLocaleLowerCase(), parte: match[2].toLocaleUpperCase() } : null;
    };
    const getFamiliaTerritorio = (territorio) =>
        getParteTerritorio(territorio)?.base || territorio.trim().toLocaleLowerCase();
    const esTerritorioRotacionFinDeSemana = (territorio) =>
        !getParteTerritorio(territorio) && !territorio.toLocaleLowerCase().includes('cartas');

    const INITIAL_LUGARES = [];
    const INITIAL_MAPA = {};

    const getRangoTerritorios = () => {
        const todos = Object.values(state.mapaCoherencia).flatMap(m => m.ter || []);
        return [...new Set(todos)].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    };

    const obtenerUsoTerritorios = () => {
        const uso = new Map();
        const agregarUso = (fecha, territorio) => {
            if (!territorio) return;
            const registro = uso.get(territorio) || { porMes: {}, diasPorMes: {}, ultimaFecha: '' };
            const mes = fecha.slice(0, 7);
            registro.porMes[mes] = (registro.porMes[mes] || 0) + 1;
            if (!registro.diasPorMes[mes]) registro.diasPorMes[mes] = new Set();
            registro.diasPorMes[mes].add(fecha);
            if (fecha > registro.ultimaFecha) registro.ultimaFecha = fecha;
            uso.set(territorio, registro);
        };

        const fechas = new Set([
            ...Object.keys(state.manuales),
            ...Object.keys(state.asignaciones),
            ...Object.keys(state.filasExtras)
        ]);
        fechas.forEach(fecha => {
            const datos = obtenerDatosDia(fecha);
            ['M', 'T'].forEach(turno => agregarUso(fecha, datos[`ter${turno}`]));
            (state.filasExtras[fecha] || []).forEach(extra => agregarUso(fecha, extra.ter));
        });
        return uso;
    };

    const crearTooltipUsoTerritorio = (territorio, mes, usoTerritorios) => {
        const fechas = [...(usoTerritorios.get(territorio)?.diasPorMes[mes] || [])].sort();
        if (fechas.length === 0) return '';
        const nombreMes = stringToDate(`${mes}-01`).toLocaleDateString('es-ES', { month: 'long', year: 'numeric' });
        const dias = fechas.map(fecha => stringToDate(fecha).getDate()).join(', ');
        return `Agregado en ${nombreMes} los días: ${dias}`;
    };

    // --- FORMATEO DE GRUPOS ---
    const formatearGruposParaPDF = (val) => {
        if (!val || val === "-" || val === "") return "";
        const listaRaw = val.split(' + ');
        const listaLimpia = listaRaw
            .map(g => g.replace(/Grupo\s+/gi, '').trim())
            .filter(g => g !== "");

        if (listaLimpia.length === 0) return "";
        if (listaLimpia.length === 1) return "Grupo " + listaLimpia[0];
        const ultimo = listaLimpia.pop();
        return "Grupos " + listaLimpia.join(", ") + " y " + ultimo;
    };

    const DIAS_SEMANA = ['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'];

    // --- ASIGNACIONES FIJAS (editables en Configuración > Reglas de generación) ---
    const crearIdFijo = () => `fijo_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
    const FIJOS_POR_DEFECTO = () => [
        { id: crearIdFijo(), conductor: 'Manuel Leal', dia: 1, turno: 'M', ocurrencia: 'todos' },
        { id: crearIdFijo(), conductor: 'Arquímedes Rodríguez', dia: 2, turno: 'M', ocurrencia: 'todos' },
        { id: crearIdFijo(), conductor: 'Jorge Espinoza', dia: 4, turno: 'T', ocurrencia: 'todos' },
        { id: crearIdFijo(), conductor: 'Randy Useche (P)', dia: 5, turno: 'T', ocurrencia: 'ultimo' }
    ];

    // --- ESTADO ---
    let state = {
        conductores: [],
        lugares: [],
        grupos: [],
        mapaCoherencia: {},
        manuales: {},
        bloqueados: {},
        asignaciones: {},
        horario: { m: '', t: '', mFin: '', tFin: '' },
        filasExtras: {},
        colOrder: ['lug', 'ter', 'cond'],
        configDias: {},
        comentarios: {},
        startOfWeek: 1,
        configTerritorios: {},
        semanasCustom: {}, // Nuevo estado para semanas custom
        horariosCustom: {}, // Nuevo estado para horarios custom por día
        reglasGeneracion: {
            visita: { activa: true, plantilla: 'Visita del superintendente de servicio al {grupo}', gruposPorMes: {} },
            cartas: { activa: true, semanas: [1, 3], dias: [3, 5] },
            finDeSemana: { activa: true, territorios: [] },
            ministerialesFinDeSemana: { activa: true, dia: 'ultimo', cantidad: 1 },
            fijos: { activa: true, items: FIJOS_POR_DEFECTO() },
            eventos: []
        },
        uiState: { openGroups: {} }
    };
    let conductoresStorageInvalido = false;

    // --- ELEMENTOS DOM ---
    const els = {
        fInicio: document.getElementById('fechaInicio'),
        fFinal: document.getElementById('fechaFinal'),
        cantFechas: document.getElementById('cantidadFechas'),
        nuevoCond: document.getElementById('nuevoConductorNombre'),
        listaCond: document.getElementById('listaConductores'),
        nuevoLugar: document.getElementById('nuevoLugarNombre'),
        listaLugares: document.getElementById('listaLugares'),
        nuevoGrupo: document.getElementById('nuevoGrupoNombre'),
        listaGrupos: document.getElementById('listaGrupos'),
        tablaBody: document.getElementById('cuerpoTabla'),
        headerRow: document.getElementById('headerRow'),
        btnBloquear: document.getElementById('btnBloquearTodo'),
        hManana: document.getElementById('hMananaInput'),
        hTarde: document.getElementById('hTardeInput'),
        hMananaFin: document.getElementById('hMananaFindeInput'),
        hTardeFin: document.getElementById('hTardeFindeInput'),
        diasContainer: document.getElementById('selectorDiasContainer'),

        // Elementos del Modal
        btnConfigTer: document.getElementById('btnConfigTerritorios'),
        modalTer: document.getElementById('modalTerritorios'),
        btnCerrarModalTer: document.getElementById('btnCerrarModalTer'),
        listaConfigTer: document.getElementById('listaConfigTerritorios'),
        btnGenerarCronograma: document.getElementById('btnGenerarCronograma')
    };

    // --- UTILIDADES ---
    const stringToDate = (d) => {
        if (!d) return new Date();
        const [y, m, day] = d.split('-').map(Number);
        return new Date(y, m - 1, day);
    };

    const obtenerNombreArchivoPrograma = () => {
        const fecha = stringToDate(els.fInicio.value);
        const mes = fecha.toLocaleString('es-ES', { month: 'long' });
        const mesCapitalizado = mes.charAt(0).toUpperCase() + mes.slice(1);
        return `Programa de servicio de ${mesCapitalizado} ${fecha.getFullYear()}`;
    };

    const esFechaISOValida = (valor) => {
        if (typeof valor !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(valor)) return false;
        const [year, month, day] = valor.split('-').map(Number);
        const fecha = new Date(year, month - 1, day);
        return fecha.getFullYear() === year && fecha.getMonth() === month - 1 && fecha.getDate() === day;
    };

    const obtenerFechasEvento = (evento) => {
        if (!esFechaISOValida(evento.inicio) || !esFechaISOValida(evento.fin) || evento.inicio > evento.fin) return [];
        const fechas = [];
        const fecha = stringToDate(evento.inicio);
        const final = stringToDate(evento.fin);
        while (fecha <= final) {
            fechas.push(fecha.toISOString().split('T')[0]);
            fecha.setDate(fecha.getDate() + 1);
        }
        return fechas;
    };

    const obtenerEventosParaFecha = (fechaId) =>
        state.reglasGeneracion.eventos.filter(evento =>
            esFechaISOValida(evento.inicio) &&
            esFechaISOValida(evento.fin) &&
            evento.inicio <= evento.fin &&
            fechaId >= evento.inicio &&
            fechaId <= evento.fin
        );

    const esDiaSinServicioPorEvento = (fechaId) => {
        const eventos = obtenerEventosParaFecha(fechaId);
        return eventos.length > 0 && eventos.some(evento =>
            !Array.isArray(evento.diasConServicio) || !evento.diasConServicio.includes(fechaId)
        );
    };

    const obtenerNotasDeEventos = (fechas) => {
        const notas = new Map();
        fechas.forEach(fecha => {
            const fechaId = fecha.toISOString().split('T')[0];
            const nombres = obtenerEventosParaFecha(fechaId)
                .map(evento => evento.nombre.trim() || 'Evento');
            if (nombres.length > 0) notas.set(fechaId, nombres.join(' · '));
        });
        return notas;
    };

    const generarFechasDiarias = () => {
        const inicio = els.fInicio.value;
        const final = els.fFinal.value;
        if (!inicio || !final) return [];
        const lista = [];
        let f = stringToDate(inicio);
        const fEnd = stringToDate(final);
        while (f <= fEnd) {
            const diaIndex = f.getDay();
            const fechaId = f.toISOString().split('T')[0];
            if (state.configDias[diaIndex]?.m || state.configDias[diaIndex]?.t ||
                esDomingoVisitaConGrupo(f) || obtenerEventosParaFecha(fechaId).length > 0) {
                lista.push(new Date(f));
            }
            f.setDate(f.getDate() + 1);
        }
        return lista;
    };

    const obtenerDatosDia = (id) => {
        const man = state.manuales[id] || {};
        const asig = state.asignaciones[id] || {};
        return {
            lugM: man.lugM || asig.lugM, lugT: man.lugT || asig.lugT,
            terM: man.terM || asig.terM, terT: man.terT || asig.terT,
            condM: man.condM || asig.condM, condT: man.condT || asig.condT,
            gruM: man.gruM || "", gruT: man.gruT || ""
        };
    };

    const createDefaultDisp = () => {
        let d = {};
        for (let i = 0; i < 7; i++) d[i] = { m: false, t: false, pM: false, pT: false };
        return d;
    };

    const createDefaultTerDisp = () => {
        let d = {};
        for (let i = 0; i < 7; i++) d[i] = { m: true, t: true };
        return d;
    };

    const obtenerSemanaDelMes = (fecha) => {
        const primerDia = new Date(fecha.getFullYear(), fecha.getMonth(), 1);
        const desplazamiento = (primerDia.getDay() - state.startOfWeek + 7) % 7;
        return Math.floor((fecha.getDate() - 1 + desplazamiento) / 7) + 1;
    };

    const normalizarDisponibilidadCartas = (cartas) => {
        const semanas = cartas?.semanas;
        const dias = cartas?.dias;
        if (!Array.isArray(semanas) || !Array.isArray(dias)) return { semanas: [1, 3], dias: [3, 5] };
        const disponibilidad = [];
        for (let i = 0; i < Math.min(semanas.length, dias.length); i++) {
            if (Number.isInteger(semanas[i]) && semanas[i] >= 0 && semanas[i] <= 5 &&
                Number.isInteger(dias[i]) && dias[i] >= 0 && dias[i] <= 6) {
                disponibilidad.push({ semana: semanas[i], dia: dias[i] });
            }
        }
        return {
            semanas: disponibilidad.map(item => item.semana),
            dias: disponibilidad.map(item => item.dia)
        };
    };

    const esTerritorioCartas = (territorio) => territorio.toLocaleLowerCase().includes('cartas');
    const esFechaCartas = (fecha) => {
        const semana = obtenerSemanaDelMes(fecha);
        const dia = fecha.getDay();
        return state.reglasGeneracion.cartas.semanas.some((semanaConfigurada, index) =>
            (semanaConfigurada === 0 || semanaConfigurada === semana) && state.reglasGeneracion.cartas.dias[index] === dia
        );
    };
    const VISITA_EXTRA_MARKER = 'visita-mensual';
    const esDomingoVisitaConGrupo = (fecha) => {
        const mesId = `${fecha.getFullYear()}-${String(fecha.getMonth() + 1).padStart(2, '0')}`;
        return state.reglasGeneracion.visita.activa &&
            fecha.getDay() === 0 &&
            fecha.getDate() <= 7 &&
            Boolean(state.reglasGeneracion.visita.gruposPorMes[mesId]) &&
            (state.filasExtras[fecha.toISOString().split('T')[0]] || [])
                .some(fila => fila.regla === VISITA_EXTRA_MARKER);
    };

    function sincronizarFilaExtraVisita() {
        const inicio = els.fInicio.value;
        const final = els.fFinal.value;
        if (!inicio || !final) return '';

        const inicioFecha = stringToDate(inicio);
        const finalFecha = stringToDate(final);
        const esperadas = new Map();
        const mes = new Date(inicioFecha.getFullYear(), inicioFecha.getMonth(), 1);
        const ultimoMes = new Date(finalFecha.getFullYear(), finalFecha.getMonth(), 1);

        while (mes <= ultimoMes) {
            const mesId = `${mes.getFullYear()}-${String(mes.getMonth() + 1).padStart(2, '0')}`;
            const grupo = state.reglasGeneracion.visita.gruposPorMes[mesId];
            if (state.reglasGeneracion.visita.activa && grupo) {
                const domingo = new Date(mes);
                while (domingo.getMonth() === mes.getMonth() && domingo.getDay() !== 0) {
                    domingo.setDate(domingo.getDate() + 1);
                }
                if (domingo.getMonth() === mes.getMonth() && domingo >= inicioFecha && domingo <= finalFecha) {
                    esperadas.set(domingo.toISOString().split('T')[0], grupo);
                }
            }
            mes.setMonth(mes.getMonth() + 1);
        }

        [...esperadas.keys()].forEach(fecha => {
            if (esDiaSinServicioPorEvento(fecha)) esperadas.delete(fecha);
        });

        if (esperadas.size === 0) {
            Object.keys(state.filasExtras).forEach(fecha => {
                if (fecha < inicio || fecha > final || state.bloqueados[fecha]) return;
                state.filasExtras[fecha] = (state.filasExtras[fecha] || []).filter(fila => fila.regla !== VISITA_EXTRA_MARKER);
            });
            return '';
        }

        const territorio = getRangoTerritorios().find(nombre => nombre.trim().toLocaleLowerCase() === '2-a');
        if (!territorio) return 'No se encontró el territorio “2-A”.';
        const lugar = state.lugares.find(nombre => (state.mapaCoherencia[nombre]?.ter || []).includes(territorio));
        if (!lugar) return 'El territorio “2-A” no está vinculado a ningún lugar.';
        const conductor = state.conductores.find(item => item.name.trim() === 'Argenis Fermín');
        if (!conductor) return 'No se encontró el conductor “Argenis Fermín”.';

        for (const fecha of esperadas.keys()) {
            if (state.bloqueados[fecha]) {
                esperadas.delete(fecha);
                continue;
            }
            const horarioManana = state.horariosCustom[fecha]?.m !== undefined && state.horariosCustom[fecha].m !== ''
                ? state.horariosCustom[fecha].m
                : (state.horario.mFin || state.horario.m);
            if (!horarioManana) return `Configura un horario de mañana para domingo antes de asignar la visita (${fecha}).`;
        }

        Object.keys(state.filasExtras).forEach(fecha => {
            if (fecha < inicio || fecha > final || state.bloqueados[fecha]) return;
            if (!esperadas.has(fecha)) {
                state.filasExtras[fecha] = (state.filasExtras[fecha] || []).filter(fila => fila.regla !== VISITA_EXTRA_MARKER);
            }
        });

        esperadas.forEach((grupo, fecha) => {
            if (!state.filasExtras[fecha]) state.filasExtras[fecha] = [];
            let fila = state.filasExtras[fecha].find(item => item.regla === VISITA_EXTRA_MARKER);
            if (!fila) {
                fila = { id: Date.now() + Math.random(), turno: 'M', regla: VISITA_EXTRA_MARKER };
                state.filasExtras[fecha].push(fila);
            }
            Object.assign(fila, { turno: 'M', lug: lugar, ter: territorio, cond: conductor.name, gru: grupo });
        });
        return '';
    }

    function obtenerNotasDeVisita(fechas) {
        const notas = new Map();
        if (!state.reglasGeneracion.visita.activa) return notas;

        fechas.forEach(fecha => {
            const fechaId = fecha.toISOString().split('T')[0];
            if (esDiaSinServicioPorEvento(fechaId)) return;
            if (obtenerSemanaDelMes(fecha) !== 1) return;
            const mesId = `${fecha.getFullYear()}-${String(fecha.getMonth() + 1).padStart(2, '0')}`;
            const grupo = state.reglasGeneracion.visita.gruposPorMes[mesId];
            const nota = state.reglasGeneracion.visita.plantilla.trim();
            if (!grupo || !nota || notas.has(mesId)) return;
            notas.set(mesId, { fechaId, texto: nota.replace(/\{grupo\}/gi, grupo) });
        });

        return new Map([...notas.values()].map(nota => [nota.fechaId, nota.texto]));
    }

    // --- PERSISTENCIA ---
    function readStoredJSON(key, fallback) {
        try {
            const value = localStorage.getItem(key);
            return value === null ? fallback : JSON.parse(value);
        } catch (error) {
            if (key === KEYS.CONDUCTORES) conductoresStorageInvalido = true;
            console.error(`No se pudo leer la clave de almacenamiento "${key}".`, error);
            return fallback;
        }
    }

    function loadFromStorage() {
        try {
            const rawCond = readStoredJSON(KEYS.CONDUCTORES, []);
            if (!Array.isArray(rawCond)) conductoresStorageInvalido = true;
            state.conductores = (Array.isArray(rawCond) ? rawCond : []).flatMap(c => {
                if (typeof c === 'string') return [{ name: c, disponibilidad: createDefaultDisp(), cartas: false }];
                if (!c || typeof c !== 'object' || Array.isArray(c)) {
                    conductoresStorageInvalido = true;
                    return [];
                }

                let disp = c.disponibilidad;
                if (!disp) {
                    disp = createDefaultDisp();
                    if (Array.isArray(c.tags)) {
                        c.tags.forEach(t => {
                            disp[Number(t)] = { m: true, t: true, pM: false, pT: false };
                        });
                    }
                }
                if (typeof c.name !== 'string' || !c.name.trim()) {
                    conductoresStorageInvalido = true;
                    return [];
                }
                return [{
                    name: c.name,
                    disponibilidad: disp,
                    cartas: c.cartas || false,
                    designacion: ['anciano', 'ministerial'].includes(c.designacion) ? c.designacion : ''
                }];
            });

            state.lugares = readStoredJSON(KEYS.LUGARES, INITIAL_LUGARES) || INITIAL_LUGARES;
            state.grupos = readStoredJSON(KEYS.GRUPOS, []) || [];
            state.mapaCoherencia = readStoredJSON(KEYS.MAPA, INITIAL_MAPA) || INITIAL_MAPA;
            state.manuales = readStoredJSON(KEYS.MANUALES, {}) || {};
            state.bloqueados = readStoredJSON(KEYS.BLOQUEADOS, {}) || {};
            state.horario = readStoredJSON(KEYS.HORARIO, { m: '', t: '', mFin: '', tFin: '' }) || { m: '', t: '', mFin: '', tFin: '' };
            state.filasExtras = readStoredJSON(KEYS.EXTRAS, {}) || {};
            state.asignaciones = readStoredJSON(KEYS.ASIGNACIONES, {}) || {};
            state.comentarios = readStoredJSON(KEYS.COMENTARIOS, {}) || {};
            state.configTerritorios = readStoredJSON(KEYS.CONFIG_TERRITORIOS, {}) || {};
            state.semanasCustom = readStoredJSON(KEYS.SEMANAS_CUSTOM, {}) || {};
            state.horariosCustom = readStoredJSON(KEYS.HORARIOS_CUSTOM, {}) || {};
            state.reglasGeneracion.finDeSemana.territorios = getRangoTerritorios().filter(esTerritorioRotacionFinDeSemana);
            const reglasGuardadas = readStoredJSON(KEYS.REGLAS_GENERACION, null);
            if (reglasGuardadas) {
                state.reglasGeneracion = {
                    visita: {
                        ...state.reglasGeneracion.visita,
                        ...(reglasGuardadas.visita || {}),
                        plantilla: typeof reglasGuardadas.visita?.plantilla === 'string'
                            ? reglasGuardadas.visita.plantilla
                            : state.reglasGeneracion.visita.plantilla,
                        gruposPorMes: reglasGuardadas.visita?.gruposPorMes || {}
                    },
                    cartas: {
                        ...state.reglasGeneracion.cartas,
                        ...(reglasGuardadas.cartas || {}),
                        ...normalizarDisponibilidadCartas(reglasGuardadas.cartas)
                    },
                    finDeSemana: {
                        ...state.reglasGeneracion.finDeSemana,
                        ...(reglasGuardadas.finDeSemana || {}),
                        territorios: Array.isArray(reglasGuardadas.finDeSemana?.territorios)
                            ? getRangoTerritorios().filter(territorio => reglasGuardadas.finDeSemana.territorios.includes(territorio))
                            : state.reglasGeneracion.finDeSemana.territorios
                    },
                    ministerialesFinDeSemana: (() => {
                        const regla = reglasGuardadas.ministerialesFinDeSemana || {};
                        const dia = ['ultimo', 'sabado', 'domingo', 'cualquier'].includes(regla.dia)
                            ? regla.dia
                            : state.reglasGeneracion.ministerialesFinDeSemana.dia;
                        const cantidad = Number.isInteger(regla.cantidad) && regla.cantidad >= 1 && regla.cantidad <= 10
                            ? regla.cantidad
                            : state.reglasGeneracion.ministerialesFinDeSemana.cantidad;
                        return {
                            activa: regla.activa !== false,
                            dia,
                            cantidad: dia === 'ultimo' ? 1 : cantidad
                        };
                    })(),
                    fijos: {
                        activa: reglasGuardadas.fijos?.activa !== false,
                        items: Array.isArray(reglasGuardadas.fijos?.items)
                            ? reglasGuardadas.fijos.items
                                .filter(item => item && typeof item === 'object')
                                .map(item => ({
                                    id: typeof item.id === 'string' && item.id ? item.id : crearIdFijo(),
                                    conductor: typeof item.conductor === 'string' ? item.conductor : '',
                                    dia: Number.isInteger(item.dia) && item.dia >= 0 && item.dia <= 6 ? item.dia : 1,
                                    turno: item.turno === 'T' ? 'T' : 'M',
                                    ocurrencia: ['todos', 'primero', 'ultimo'].includes(item.ocurrencia) ? item.ocurrencia : 'todos'
                                }))
                            : FIJOS_POR_DEFECTO()
                    },
                    eventos: Array.isArray(reglasGuardadas.eventos)
                        ? reglasGuardadas.eventos
                            .filter(evento => evento && typeof evento === 'object' && !Array.isArray(evento))
                            .map(evento => ({
                                nombre: typeof evento.nombre === 'string' ? evento.nombre : 'Asamblea',
                                inicio: esFechaISOValida(evento.inicio) ? evento.inicio : '',
                                fin: esFechaISOValida(evento.fin) ? evento.fin : '',
                                diasConServicio: Array.isArray(evento.diasConServicio)
                                    ? [...new Set(evento.diasConServicio.filter(esFechaISOValida))]
                                    : []
                            }))
                        : []
                };
            }

            const storedOrder = readStoredJSON(KEYS.CONFIG_ORDER, null);
            if (storedOrder) {
                state.colOrder = storedOrder.filter(c => COL_DEFS[c]);
            } else {
                state.colOrder = ['lug', 'ter', 'cond'];
            }

            const storedDias = readStoredJSON(KEYS.CONFIG_DIAS, null);
            state.configDias = storedDias || {};
            if (!storedDias) { for (let i = 0; i < 7; i++) state.configDias[i] = { m: true, t: (i !== 0) }; }

            const savedStart = localStorage.getItem(KEYS.START_WEEK);
            state.startOfWeek = savedStart !== null ? parseInt(savedStart) : 1;
            const rangoFechasGuardado = readStoredJSON(KEYS.RANGO_FECHAS, null);
            if (rangoFechasGuardado) {
                if (typeof rangoFechasGuardado.inicio === 'string') els.fInicio.value = rangoFechasGuardado.inicio;
                if (typeof rangoFechasGuardado.final === 'string') els.fFinal.value = rangoFechasGuardado.final;
                if (['custom', '7', '15', '30'].includes(rangoFechasGuardado.cantidad)) {
                    els.cantFechas.value = rangoFechasGuardado.cantidad;
                }
            }
        } catch (e) { console.error("Error loading storage", e); }
    }

    function saveToStorage() {
        if (!conductoresStorageInvalido || state.conductores.length > 0) {
            localStorage.setItem(KEYS.CONDUCTORES, JSON.stringify(state.conductores));
            conductoresStorageInvalido = false;
        }
        localStorage.setItem(KEYS.LUGARES, JSON.stringify(state.lugares));
        localStorage.setItem(KEYS.GRUPOS, JSON.stringify(state.grupos));
        localStorage.setItem(KEYS.MAPA, JSON.stringify(state.mapaCoherencia));
        localStorage.setItem(KEYS.MANUALES, JSON.stringify(state.manuales));
        localStorage.setItem(KEYS.BLOQUEADOS, JSON.stringify(state.bloqueados));
        localStorage.setItem(KEYS.HORARIO, JSON.stringify(state.horario));
        localStorage.setItem(KEYS.CONFIG_ORDER, JSON.stringify(state.colOrder));
        localStorage.setItem(KEYS.CONFIG_DIAS, JSON.stringify(state.configDias));
        localStorage.setItem(KEYS.EXTRAS, JSON.stringify(state.filasExtras));
        localStorage.setItem(KEYS.ASIGNACIONES, JSON.stringify(state.asignaciones));
        localStorage.setItem(KEYS.COMENTARIOS, JSON.stringify(state.comentarios));
        localStorage.setItem(KEYS.START_WEEK, state.startOfWeek);
        localStorage.setItem(KEYS.CONFIG_TERRITORIOS, JSON.stringify(state.configTerritorios));
        localStorage.setItem(KEYS.SEMANAS_CUSTOM, JSON.stringify(state.semanasCustom));
        localStorage.setItem(KEYS.HORARIOS_CUSTOM, JSON.stringify(state.horariosCustom));
        localStorage.setItem(KEYS.REGLAS_GENERACION, JSON.stringify(state.reglasGeneracion));
        localStorage.setItem(KEYS.RANGO_FECHAS, JSON.stringify({
            inicio: els.fInicio.value,
            final: els.fFinal.value,
            cantidad: els.cantFechas.value
        }));
    }

    const SAVE_FORMAT = 'cronograma-servicio-save';

    function exportarGuardado() {
        saveToStorage();
        const datos = Object.fromEntries(
            Object.values(KEYS).map(key => [key, localStorage.getItem(key)])
        );
        const guardado = {
            format: SAVE_FORMAT,
            version: 1,
            exportedAt: new Date().toISOString(),
            data: datos
        };
        const archivo = new Blob([JSON.stringify(guardado, null, 2)], { type: 'application/json' });
        const url = URL.createObjectURL(archivo);
        const enlace = document.createElement('a');
        enlace.href = url;
        enlace.download = `cronograma-servicio-${new Date().toISOString().slice(0, 10)}.json`;
        document.body.appendChild(enlace);
        enlace.click();
        enlace.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    async function importarGuardado(evento) {
        const input = evento.target;
        const archivo = input.files[0];
        if (!archivo) return;

        try {
            const guardado = JSON.parse(await archivo.text());
            const claves = Object.values(KEYS);
            const clavesLegadas = claves.map(key => key.slice(STORAGE_NAMESPACE.length));
            const datosGuardados = guardado?.data;
            if (
                guardado?.format !== SAVE_FORMAT ||
                guardado?.version !== 1 ||
                !datosGuardados ||
                !claves.every((key, index) => {
                    const claveGuardada = Object.hasOwn(datosGuardados, key) ? key : clavesLegadas[index];
                    return Object.hasOwn(datosGuardados, claveGuardada) &&
                        (typeof datosGuardados[claveGuardada] === 'string' || datosGuardados[claveGuardada] === null);
                })
            ) {
                throw new Error('El archivo no tiene un formato de guardado válido o está incompleto.');
            }

            if (!confirm('Cargar este guardado reemplazará los datos actuales de esta computadora. ¿Deseas continuar?')) {
                return;
            }

            const valoresAnteriores = Object.fromEntries(
                claves.map(key => [key, localStorage.getItem(key)])
            );
            try {
                claves.forEach((key, index) => {
                    const claveGuardada = Object.hasOwn(datosGuardados, key) ? key : clavesLegadas[index];
                    const valor = datosGuardados[claveGuardada];
                    if (valor === null) localStorage.removeItem(key);
                    else localStorage.setItem(key, valor);
                });
            } catch (error) {
                try {
                    claves.forEach(key => {
                        const valor = valoresAnteriores[key];
                        if (valor === null) localStorage.removeItem(key);
                        else localStorage.setItem(key, valor);
                    });
                } catch (errorRestauracion) {
                    console.error('No se pudieron restaurar todos los datos anteriores.', errorRestauracion);
                }
                throw new Error(`No se pudo cargar el guardado: ${error.message}`);
            }

            window.location.reload();
        } catch (error) {
            console.error('Error al cargar el archivo de guardado.', error);
            alert(`No se pudo cargar el archivo de guardado. ${error.message}`);
        } finally {
            input.value = '';
        }
    }

    // --- IMPORTACIÓN ---
    function importarDesdeArchivo(evento, tipo) {
        const archivo = evento.target.files[0];
        if (!archivo) return;
        const lector = new FileReader();
        lector.onload = function (e) {
            const contenido = e.target.result;
            const lineas = contenido.split(/\r?\n/);
            let agregados = 0;
            lineas.forEach(linea => {
                const lineaLimpia = linea.trim();
                if (lineaLimpia === "") return;
                const partes = lineaLimpia.split(',').map(p => p.trim()).filter(p => p !== "");
                if (tipo === 'conductor') {
                    const nombre = partes[0];
                    if (nombre && !state.conductores.some(c => c.name === nombre)) {
                        state.conductores.push({ name: nombre, disponibilidad: createDefaultDisp(), cartas: false, designacion: '' });
                        agregados++;
                    }
                } else if (tipo === 'lugar') {
                    const nombre = partes[0];
                    if (nombre) {
                        if (!state.lugares.includes(nombre)) { state.lugares.push(nombre); agregados++; }
                        const territorios = partes.slice(1);
                        state.mapaCoherencia[nombre] = { ter: territorios };
                    }
                }
            });
            if (agregados > 0) {
                state.conductores.sort((a, b) => a.name.localeCompare(b.name));
                state.lugares.sort((a, b) => a.localeCompare(b));
                actualizarTodo();
                alert(`¡Éxito! Se procesaron ${agregados} elementos.`);
            } else alert("No se añadieron elementos nuevos.");
            evento.target.value = "";
        };
        lector.readAsText(archivo);
    }

    function generarCronograma(targetId = null) {
        if (state.conductores.length === 0) return alert("Faltan conductores configurados.");
        if (state.lugares.length === 0) return alert("Faltan lugares configurados.");

        const errorVisita = sincronizarFilaExtraVisita();
        if (errorVisita) return alert(errorVisita);
        const fechas = generarFechasDiarias();
        const normalizarNombre = nombre => nombre.normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLocaleLowerCase();
        const esUltimoDiaFinDeSemanaMes = fecha => {
            const ultimoDia = new Date(fecha.getFullYear(), fecha.getMonth() + 1, 0);
            while (ultimoDia.getDay() !== 0 && ultimoDia.getDay() !== 6) ultimoDia.setDate(ultimoDia.getDate() - 1);
            return fecha.getDate() === ultimoDia.getDate();
        };
        const reglaMinisteriales = state.reglasGeneracion.ministerialesFinDeSemana;
        const esDiaMinisterialFinDeSemana = fecha => {
            if (fecha.getDay() !== 0 && fecha.getDay() !== 6) return false;
            if (reglaMinisteriales.dia === 'sabado') return fecha.getDay() === 6;
            if (reglaMinisteriales.dia === 'domingo') return fecha.getDay() === 0;
            if (reglaMinisteriales.dia === 'cualquier') return true;
            return esUltimoDiaFinDeSemanaMes(fecha);
        };
        const esPrimeraOcurrenciaEnMes = fecha => fecha.getDate() <= 7;
        const esUltimaOcurrenciaEnMes = fecha => {
            const siguiente = new Date(fecha);
            siguiente.setDate(siguiente.getDate() + 7);
            return siguiente.getMonth() !== fecha.getMonth();
        };
        // Devuelve el conductor fijo configurado para ese día y turno ('' si no hay).
        // Las reglas específicas (primero/último del mes) tienen prioridad sobre las de "todos".
        const conductorFijoPara = (fecha, turno) => {
            const reglaFijos = state.reglasGeneracion.fijos;
            if (!reglaFijos?.activa) return '';
            const dia = fecha.getDay();
            const candidatas = reglaFijos.items.filter(item => item.conductor && item.dia === dia && item.turno === turno);
            const especifica = candidatas.find(item =>
                (item.ocurrencia === 'ultimo' && esUltimaOcurrenciaEnMes(fecha)) ||
                (item.ocurrencia === 'primero' && esPrimeraOcurrenciaEnMes(fecha)));
            const general = candidatas.find(item => item.ocurrencia === 'todos');
            return (especifica || general)?.conductor || '';
        };
        const conductoresFijosFaltantes = new Set();
        let requiereAncianoFinDeSemana = false;
        let requiereMinisterial = false;
        fechas.forEach(fecha => {
            const id = fecha.toISOString().split('T')[0];
            if (esDiaSinServicioPorEvento(id)) return;
            if ((targetId && targetId !== id) || state.bloqueados[id]) return;
            ['M', 'T'].forEach(turno => {
                const customH = state.horariosCustom[id] || {};
                const horaTarde = customH.t !== undefined && customH.t !== ''
                    ? customH.t
                    : ((fecha.getDay() === 0 || fecha.getDay() === 6) ? (state.horario.tFin || state.horario.t) : state.horario.t);
                const turnoActivo = turno === 'M'
                    ? state.configDias[fecha.getDay()].m
                    : state.configDias[fecha.getDay()].t && horaTarde !== '';
                if (turnoActivo && !state.manuales[id]?.[`cond${turno}`]) {
                    if (fecha.getDay() === 0 || fecha.getDay() === 6) {
                        requiereAncianoFinDeSemana = true;
                        if (reglaMinisteriales.activa && reglaMinisteriales.cantidad > 0 &&
                            esDiaMinisterialFinDeSemana(fecha)) requiereMinisterial = true;
                    }
                }
                const nombre = turnoActivo && !state.manuales[id]?.[`cond${turno}`]
                    ? conductorFijoPara(fecha, turno)
                    : '';
                if (nombre && !state.conductores.some(conductor => normalizarNombre(conductor.name) === normalizarNombre(nombre))) {
                    conductoresFijosFaltantes.add(nombre);
                }
            });
        });
        if (conductoresFijosFaltantes.size > 0) {
            return alert(`Añade estos conductores para aplicar las asignaciones fijas: ${[...conductoresFijosFaltantes].join(', ')}.`);
        }
        if (requiereAncianoFinDeSemana && !state.conductores.some(conductor => conductor.designacion === 'anciano')) {
            return alert('Designa al menos un conductor como anciano de congregación para asignar los fines de semana.');
        }
        if (requiereMinisterial && !state.conductores.some(conductor => conductor.designacion === 'ministerial')) {
            return alert('Designa al menos un conductor como ministerial para la última fecha de fin de semana del mes.');
        }
        const conteoMensual = new Map();
        const registrarUsoMensual = (territorio, fecha) => {
            if (!territorio) return;
            const mes = fecha.slice(0, 7);
            if (!conteoMensual.has(mes)) conteoMensual.set(mes, new Map());
            const conteos = conteoMensual.get(mes);
            conteos.set(territorio, (conteos.get(territorio) || 0) + 1);
        };
        const obtenerUsoMensual = (territorio, fecha) =>
            conteoMensual.get(fecha.slice(0, 7))?.get(territorio) || 0;
        const todosTer = getRangoTerritorios();
        const reglaCartasActiva = state.reglasGeneracion.cartas.activa;
        const reglaFinDeSemana = state.reglasGeneracion.finDeSemana;
        const territoriosRotativos = reglaFinDeSemana.activa
            ? reglaFinDeSemana.territorios.filter(territorio => todosTer.includes(territorio))
            : [];
        const fechasCartas = fechas.filter(fecha =>
            !esDiaSinServicioPorEvento(fecha.toISOString().split('T')[0]) && esFechaCartas(fecha)
        );
        const fechaCartasSinTarde = reglaCartasActiva && fechasCartas.some(fecha => {
            const customH = state.horariosCustom[fecha.toISOString().split('T')[0]] || {};
            const horaTarde = customH.t !== undefined && customH.t !== ''
                ? customH.t
                : ((fecha.getDay() === 0 || fecha.getDay() === 6) ? (state.horario.tFin || state.horario.t) : state.horario.t);
            return !state.configDias[fecha.getDay()].t || horaTarde === '';
        });
        if (reglaCartasActiva && fechaCartasSinTarde) {
            return alert("La regla de Cartas requiere activar el turno de tarde para los días seleccionados en “Días y Turnos para la tabla” y establecer un horario de tarde.");
        }
        const tieneTurnoCartas = reglaCartasActiva && fechasCartas.length > 0;
        const cartasVinculado = state.lugares.some(lugar =>
            (state.mapaCoherencia[lugar]?.ter || []).some(esTerritorioCartas)
        );
        if (tieneTurnoCartas && (!todosTer.some(esTerritorioCartas) || !cartasVinculado)) {
            return alert("No hay un territorio “Cartas” vinculado a un lugar. Añádelo en la pestaña “Lugares y territorios”.");
        }

        // 1. Limpiar automáticos y contar usos manuales/fijos en el mes
        fechas.forEach(f => {
            const id = f.toISOString().split('T')[0];

            if (!targetId || targetId === id) {
                if (esDiaSinServicioPorEvento(id)) {
                    delete state.asignaciones[id];
                    delete state.manuales[id];
                    delete state.filasExtras[id];
                    return;
                }

                if (!state.bloqueados[id]) {
                    if (!state.asignaciones[id]) state.asignaciones[id] = {};
                    delete state.asignaciones[id].lugM;
                    delete state.asignaciones[id].terM;
                    delete state.asignaciones[id].condM;
                    delete state.asignaciones[id].lugT;
                    delete state.asignaciones[id].terT;
                    delete state.asignaciones[id].condT;
                }
            }
            if (esDiaSinServicioPorEvento(id)) return;

            ['M', 'T'].forEach(turno => {
                const terManual = state.manuales[id]?.[`ter${turno}`];
                const terAsig = (!targetId || targetId !== id || state.bloqueados[id]) ? state.asignaciones[id]?.[`ter${turno}`] : null;
                const ter = terManual || terAsig;
                if (ter && todosTer.includes(ter)) registrarUsoMensual(ter, id);
            });

            (state.filasExtras[id] || []).forEach(ex => {
                if (ex.ter && todosTer.includes(ex.ter)) registrarUsoMensual(ex.ter, id);
            });
        });

        const conteoMinisterialesPorMes = new Map();
        const ministerialElegidoPorMes = new Map();
        const fechasConConductores = new Set([
            ...Object.keys(state.manuales),
            ...Object.keys(state.asignaciones)
        ]);
        fechasConConductores.forEach(fecha => {
            const dia = stringToDate(fecha);
            if (dia.getDay() !== 0 && dia.getDay() !== 6) return;
            const datos = obtenerDatosDia(fecha);
            ['M', 'T'].forEach(turno => {
                const nombre = datos[`cond${turno}`];
                if (!nombre) return;
                const conductor = state.conductores.find(item => item.name === nombre);
                if (!conductor) return;
                if (reglaMinisteriales.activa && conductor.designacion === 'ministerial' &&
                    esDiaMinisterialFinDeSemana(dia)) {
                    const mes = fecha.slice(0, 7);
                    conteoMinisterialesPorMes.set(mes, (conteoMinisterialesPorMes.get(mes) || 0) + 1);
                    if (!ministerialElegidoPorMes.has(mes)) ministerialElegidoPorMes.set(mes, conductor.name);
                }
            });
        });

        const fechasPorTerritorio = new Map(todosTer.map(territorio => [territorio, new Set()]));
        const registrarFechaTerritorio = (territorio, fecha) => {
            if (!territorio) return;
            if (!fechasPorTerritorio.has(territorio)) fechasPorTerritorio.set(territorio, new Set());
            fechasPorTerritorio.get(territorio).add(fecha);
        };
        const fechasConAsignaciones = new Set([
            ...Object.keys(state.manuales),
            ...Object.keys(state.asignaciones),
            ...Object.keys(state.filasExtras)
        ]);
        fechasConAsignaciones.forEach(fecha => {
            const datos = obtenerDatosDia(fecha);
            ['M', 'T'].forEach(turno => registrarFechaTerritorio(datos[`ter${turno}`], fecha));
            (state.filasExtras[fecha] || []).forEach(extra => registrarFechaTerritorio(extra.ter, fecha));
        });
        const tieneDistanciaMinima = (territorio, fecha) => {
            const [year, month, day] = fecha.split('-').map(Number);
            const fechaOrdinal = Date.UTC(year, month - 1, day) / 86400000;
            return [...(fechasPorTerritorio.get(territorio) || [])].every(fechaExistente => {
                const [yearExistente, monthExistente, dayExistente] = fechaExistente.split('-').map(Number);
                const ordinalExistente = Date.UTC(yearExistente, monthExistente - 1, dayExistente) / 86400000;
                return Math.abs(fechaOrdinal - ordinalExistente) >= MIN_TERRITORY_GAP_DAYS;
            });
        };
        const tieneDistanciaPartesMinima = (territorio, fecha) => {
            const parte = getParteTerritorio(territorio);
            if (!parte) return true;
            const territoriosComplementarios = todosTer.filter(nombre => {
                const otraParte = getParteTerritorio(nombre);
                return otraParte?.base === parte.base && otraParte.parte !== parte.parte;
            });
            const [year, month, day] = fecha.split('-').map(Number);
            const fechaOrdinal = Date.UTC(year, month - 1, day) / 86400000;
            return territoriosComplementarios.every(nombre =>
                [...(fechasPorTerritorio.get(nombre) || [])].every(fechaExistente => {
                    const [yearExistente, monthExistente, dayExistente] = fechaExistente.split('-').map(Number);
                    const ordinalExistente = Date.UTC(yearExistente, monthExistente - 1, dayExistente) / 86400000;
                    return Math.abs(fechaOrdinal - ordinalExistente) >= MIN_TERRITORY_PART_GAP_DAYS;
                })
            );
        };
        const obtenerSemanaFecha = (fecha) => {
            const [year, month, day] = fecha.split('-').map(Number);
            const ordinal = Date.UTC(year, month - 1, day) / 86400000;
            const diaSemana = new Date(Date.UTC(year, month - 1, day)).getUTCDay();
            return ordinal - ((diaSemana - state.startOfWeek + 7) % 7);
        };
        const esFinDeSemanaFecha = fecha => [0, 6].includes(stringToDate(fecha).getDay());
        const tieneTerritorioContrarioEnSemana = (territorio, fecha) => {
            const familia = getFamiliaTerritorio(territorio);
            const semana = obtenerSemanaFecha(fecha);
            const esFinDeSemana = esFinDeSemanaFecha(fecha);
            return [...fechasPorTerritorio.entries()].some(([territorioExistente, fechasExistentes]) =>
                getFamiliaTerritorio(territorioExistente) === familia &&
                [...fechasExistentes].some(fechaExistente =>
                    obtenerSemanaFecha(fechaExistente) === semana &&
                    esFinDeSemanaFecha(fechaExistente) !== esFinDeSemana
                )
            );
        };
        const obtenerTerritorioRotativoDelMes = (fecha) => {
            if (territoriosRotativos.length === 0) return '';
            const [year, month] = fecha.split('-').map(Number);
            const mesOrdinal = year * 12 + month - 1;
            return territoriosRotativos[mesOrdinal % territoriosRotativos.length];
        };
        const tieneUsoRotativoEnMes = (fecha) => {
            const mes = fecha.slice(0, 7);
            return territoriosRotativos.some(territorio =>
                [...(fechasPorTerritorio.get(territorio) || [])].some(fechaExistente => fechaExistente.startsWith(mes))
            );
        };

        // 2. Asignar dinámicamente según configuración
        const fechasOrdenadas = [...fechas].sort((a, b) => {
            const aFinDeSemana = a.getDay() === 0 || a.getDay() === 6;
            const bFinDeSemana = b.getDay() === 0 || b.getDay() === 6;
            return Number(aFinDeSemana) - Number(bFinDeSemana) || a - b;
        });
        fechasOrdenadas.forEach(f => {
            const id = f.toISOString().split('T')[0];
            if ((targetId && id !== targetId) || state.bloqueados[id] || esDiaSinServicioPorEvento(id)) return;

            if (!state.asignaciones[id]) state.asignaciones[id] = {};
            const asig = state.asignaciones[id];
            const diaNum = f.getDay();
            const configDia = state.configDias[diaNum];
            const esFinde = (diaNum === 0 || diaNum === 6);
            const customH = state.horariosCustom[id] || {};
            const hT = (customH.t !== undefined && customH.t !== '') ? customH.t : (esFinde ? (state.horario.tFin || state.horario.t) : state.horario.t);
            const usarTarde = configDia.t && hT !== '';

            // Evaluamos en qué mes cae el día actual (0 = Enero, 1 = Febrero, etc.)
            const mesActual = f.getMonth();

            const usadosHoyLug = [];
            const usadosHoyTer = [];

            ['M', 'T'].forEach(turno => {
                if ((turno === 'M' && !configDia.m) || (turno === 'T' && !usarTarde)) return;
                const esFechaProgramadaCartas = esFechaCartas(f);
                const esCitaCartas = reglaCartasActiva && turno === 'T' && esFechaProgramadaCartas;
                const reservarLugaresCartas = reglaCartasActiva && turno === 'M' && esFechaProgramadaCartas;

                const manualCond = state.manuales[id]?.[`cond${turno}`];
                if (manualCond) usadosHoyLug.push(manualCond);

                const manualLug = state.manuales[id]?.[`lug${turno}`];
                const manualTer = state.manuales[id]?.[`ter${turno}`];
                let lugAct = manualLug;
                let terAct = manualTer;

                if (!lugAct || !terAct) {
                    const terDisponibles = todosTer.filter(t => {
                        if (usadosHoyTer.includes(t)) return false;
                        if (!tieneDistanciaPartesMinima(t, id)) return false;
                        if (tieneTerritorioContrarioEnSemana(t, id)) return false;
                        const esCartas = esTerritorioCartas(t);
                        if (esCitaCartas !== esCartas) return false;
                        if (esCitaCartas) return true;
                        if (territoriosRotativos.includes(t)) {
                            if (!esFinde || t !== obtenerTerritorioRotativoDelMes(id) || tieneUsoRotativoEnMes(id)) return false;
                            return tieneDistanciaMinima(t, id);
                        }
                        if (!tieneDistanciaMinima(t, id)) return false;

                        const cfg = state.configTerritorios[t] || { frecuencia: 4, disponibilidad: createDefaultTerDisp(), mesesActivos: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11] };
                        if (!cfg.mesesActivos) cfg.mesesActivos = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11];

                        const dispDia = cfg.disponibilidad[diaNum];
                        if (turno === 'M' && !dispDia.m) return false;
                        if (turno === 'T' && !dispDia.t) return false;

                        // Validar si el territorio está activo para el mes de la fecha actual
                        if (!cfg.mesesActivos.includes(mesActual)) return false;

                        if (obtenerUsoMensual(t, id) >= cfg.frecuencia) return false;

                        return true;
                    });

                    const disponiblesLug = state.lugares.filter(l =>
                        !usadosHoyLug.includes(l) &&
                        !(reservarLugaresCartas && (state.mapaCoherencia[l]?.ter || []).some(esTerritorioCartas))
                    );
                    let combinaciones = [];

                    disponiblesLug.forEach(l => {
                        const cfgLug = state.mapaCoherencia[l];
                        if (!cfgLug || cfgLug.ter.length === 0) return;

                        cfgLug.ter.forEach(t => {
                            if (terDisponibles.includes(t)) {
                                combinaciones.push({ lug: l, ter: t });
                            }
                        });
                    });

                    if (combinaciones.length > 0) {
                        const el = combinaciones.find(combinacion => territoriosRotativos.includes(combinacion.ter)) ||
                            combinaciones[Math.floor(Math.random() * combinaciones.length)];
                        asig[`lug${turno}`] = el.lug;
                        asig[`ter${turno}`] = el.ter;
                        lugAct = el.lug;
                        terAct = el.ter;
                        usadosHoyLug.push(lugAct);
                        usadosHoyTer.push(terAct);
                        registrarUsoMensual(terAct, id);
                        registrarFechaTerritorio(terAct, id);
                    }
                } else {
                    usadosHoyLug.push(lugAct);
                    if (terAct) usadosHoyTer.push(terAct);
                }

                if (!manualCond) {
                    const esCartas = terAct && terAct.toLowerCase().includes('cartas');
                    const fijoEnOtroTurno = conductorFijoPara(f, turno === 'M' ? 'T' : 'M');
                    const disponibles = state.conductores.filter(c => {
                        if (usadosHoyLug.includes(c.name)) return false;
                        if (fijoEnOtroTurno && normalizarNombre(c.name) === normalizarNombre(fijoEnOtroTurno)) return false;
                        if (esCartas && c.cartas) return true;

                        const hasAnyConfig = Object.values(c.disponibilidad).some(d => d.m || d.t);
                        if (!hasAnyConfig) return true;

                        return turno === 'M' ? c.disponibilidad[diaNum].m : c.disponibilidad[diaNum].t;
                    });
                    const mesId = id.slice(0, 7);
                    const ministerialPendiente = reglaMinisteriales.activa &&
                        esDiaMinisterialFinDeSemana(f) &&
                        (conteoMinisterialesPorMes.get(mesId) || 0) < reglaMinisteriales.cantidad;
                    const ministerialDelMes = ministerialElegidoPorMes.get(mesId);
                    const ministerialesDesignados = ministerialPendiente
                        ? state.conductores.filter(c =>
                            c.designacion === 'ministerial' &&
                            (!ministerialDelMes || c.name === ministerialDelMes) &&
                            !usadosHoyLug.includes(c.name))
                        : [];
                    const poolCond = esFinde
                        ? (ministerialesDesignados.length > 0
                            ? ministerialesDesignados
                            : disponibles.filter(c => c.designacion === 'anciano'))
                        : disponibles;
                    const prioritarios = poolCond.filter(c => turno === 'M' ? c.disponibilidad[diaNum].pM : c.disponibilidad[diaNum].pT);
                    const listaFinal = ministerialesDesignados.length > 0
                        ? ministerialesDesignados
                        : (prioritarios.length > 0 ? prioritarios : poolCond);
                    const nombreFijo = conductorFijoPara(f, turno);
                    const elegido = nombreFijo
                        ? state.conductores.find(c => normalizarNombre(c.name) === normalizarNombre(nombreFijo))
                        : listaFinal[Math.floor(Math.random() * listaFinal.length)];

                    if (elegido) {
                        asig[`cond${turno}`] = elegido.name;
                        usadosHoyLug.push(elegido.name);
                        if (ministerialPendiente && elegido.designacion === 'ministerial') {
                            if (!ministerialElegidoPorMes.has(mesId)) {
                                ministerialElegidoPorMes.set(mesId, elegido.name);
                            }
                            conteoMinisterialesPorMes.set(mesId, (conteoMinisterialesPorMes.get(mesId) || 0) + 1);
                        }
                    }
                }
            });
        });

        const mesesSinRotacion = [];
        if (!targetId && territoriosRotativos.length > 0) {
            const mesesEnRango = [...new Set(fechas.map(fecha => fecha.toISOString().slice(0, 7)))];
            mesesEnRango.forEach(mes => {
                if (!tieneUsoRotativoEnMes(`${mes}-01`)) {
                    mesesSinRotacion.push(`${obtenerTerritorioRotativoDelMes(`${mes}-01`)} (${mes})`);
                }
            });
        }
        actualizarTodo();
        if (mesesSinRotacion.length > 0) {
            alert(`No se pudo asignar la rotación mensual de fin de semana para: ${mesesSinRotacion.join(', ')}. Revisa que haya un turno de fin de semana activo y un lugar vinculado disponible.`);
        }
    }

    function ajustarFechas(modo) {
        if (modo === 'combo') {
            if (els.cantFechas.value !== "custom") {
                const inicioStr = els.fInicio.value;
                if (inicioStr) {
                    let fFin = stringToDate(inicioStr);
                    fFin.setDate(fFin.getDate() + (parseInt(els.cantFechas.value, 10) - 1));
                    els.fFinal.value = fFin.toISOString().split('T')[0];
                }
            }
        } else if (modo === 'final') {
            const inicio = stringToDate(els.fInicio.value), final = stringToDate(els.fFinal.value);
            if (final < inicio) { alert("La fecha final no puede ser anterior."); ajustarFechas('combo'); return; }
            els.cantFechas.value = "custom";
        }
        actualizarTodo();
    }

    function modificarLista(tipo, accion, indice = null) {
        let lista, input;
        if (tipo === 'conductor') { lista = state.conductores; input = els.nuevoCond; }
        else if (tipo === 'lugar') { lista = state.lugares; input = els.nuevoLugar; }
        else if (tipo === 'grupo') { lista = state.grupos; input = els.nuevoGrupo; }
        if (accion === 'agregar') {
            const raw = input.value.trim(); if (!raw) return;
            if (tipo === 'conductor') { if (!lista.some(c => c.name === raw)) { lista.push({ name: raw, disponibilidad: createDefaultDisp(), cartas: false, designacion: '' }); input.value = ''; actualizarTodo(); } return; }
            if (tipo === 'grupo') {
                const range = raw.match(/^(\d+)-(\d+)$/);
                if (range) { for (let i = parseInt(range[1]); i <= parseInt(range[2]); i++) { if (!lista.includes(`Grupo ${i}`)) lista.push(`Grupo ${i}`); } input.value = ''; actualizarTodo(); return; }
            }
            if (!lista.includes(raw)) {
                if (tipo === 'lugar') {
                    const t = prompt("Territorios (separados por coma):") || "";
                    state.mapaCoherencia[raw] = { ter: t.split(',').map(s => s.trim()).filter(s => s) };
                }
                lista.push(raw); input.value = ''; actualizarTodo();
            }
        } else if (accion === 'eliminar') {
            const itemName = (tipo === 'conductor') ? lista[indice].name : lista[indice];
            if (confirm(`¿Eliminar "${itemName}"?`)) { if (tipo === 'lugar') delete state.mapaCoherencia[lista[indice]]; lista.splice(indice, 1); actualizarTodo(); }
        } else if (accion === 'borrarTodo') { if (confirm("¿Borrar todos?")) { state.grupos = []; actualizarTodo(); } }
    }

    function guardarManual(fechaId, valor, rol) {
        if (state.bloqueados[fechaId]) return;
        if (!state.manuales[fechaId]) state.manuales[fechaId] = {};
        if (!valor && valor !== 0) {
            delete state.manuales[fechaId][rol];
            delete state.asignaciones[fechaId]?.[rol];
        }
        else {
            state.manuales[fechaId][rol] = valor;
            if (rol.startsWith('lug')) {
                const t = rol.slice(-1), cfg = state.mapaCoherencia[valor];
                if (cfg && cfg.ter.length > 0) {
                    state.manuales[fechaId][`ter${t}`] = cfg.ter[0];
                }
            } else if (rol.startsWith('ter')) {
                const t = rol.slice(-1);
                const currentData = obtenerDatosDia(fechaId);
                const currentLug = currentData[`lug${t}`];

                const lugEsValido = currentLug && state.mapaCoherencia[currentLug] && state.mapaCoherencia[currentLug].ter.includes(valor);

                if (!lugEsValido) {
                    const linkedLug = Object.keys(state.mapaCoherencia).find(l => state.mapaCoherencia[l].ter.includes(valor));
                    if (linkedLug) {
                        state.manuales[fechaId][`lug${t}`] = linkedLug;
                    }
                } else {
                    state.manuales[fechaId][`lug${t}`] = currentLug;
                }
            }
        }
        actualizarTodo();
    }

    function vaciarTurno(fechaId, turno) {
        if (state.bloqueados[fechaId]) return;

        ['lug', 'ter', 'cond', 'gru'].forEach(campo => {
            delete state.manuales[fechaId]?.[`${campo}${turno}`];
            delete state.asignaciones[fechaId]?.[`${campo}${turno}`];
        });
        if (state.manuales[fechaId] && Object.keys(state.manuales[fechaId]).length === 0) {
            delete state.manuales[fechaId];
        }
        if (state.asignaciones[fechaId] && Object.keys(state.asignaciones[fechaId]).length === 0) {
            delete state.asignaciones[fechaId];
        }
        actualizarTodo();
    }

    function agregarFilaExtra(dateId, turno) {
        if (state.bloqueados[dateId]) return;
        if (!state.filasExtras[dateId]) state.filasExtras[dateId] = [];
        state.filasExtras[dateId].push({ id: Date.now(), turno, lug: '', ter: '', cond: '', gru: '' });
        actualizarTodo();
    }

    function eliminarFilaExtra(dateId, rowId) {
        if (state.bloqueados[dateId]) return;
        state.filasExtras[dateId] = (state.filasExtras[dateId] || []).filter(r => r.id !== rowId);
        actualizarTodo();
    }

    function guardarExtra(dateId, rowId, campo, valor) {
        if (state.bloqueados[dateId]) return;
        const row = state.filasExtras[dateId].find(r => r.id === rowId);
        if (row) {
            row[campo] = valor;
            if (campo === 'lug') {
                const cfg = state.mapaCoherencia[valor];
                if (cfg && cfg.ter.length > 0) {
                    row.ter = cfg.ter[0];
                }
            } else if (campo === 'ter') {
                const lugEsValido = row.lug && state.mapaCoherencia[row.lug] && state.mapaCoherencia[row.lug].ter.includes(valor);
                if (!lugEsValido) {
                    const linkedLug = Object.keys(state.mapaCoherencia).find(l => state.mapaCoherencia[l].ter.includes(valor));
                    if (linkedLug) {
                        row.lug = linkedLug;
                    }
                }
            }
            actualizarTodo();
        }
    }

    function crearSelectorGrupos(valorActual, locked, onChangeCallback) {
        const container = document.createElement('div'); container.style.cssText = 'display:flex; flex-direction:column; gap:2px; width:100%';
        let seleccionados = valorActual ? valorActual.split(' + ') : [""];
        seleccionados.forEach((val, idx) => {
            const row = document.createElement('div'); row.style.display = 'flex'; row.style.gap = '2px';
            const sel = document.createElement('select'); sel.style.flex = '1'; sel.add(new Option("-", ""));
            state.grupos.forEach(g => sel.add(new Option(g, g, false, g === val)));
            sel.value = val; sel.disabled = locked;
            sel.onchange = (e) => { seleccionados[idx] = e.target.value; onChangeCallback(seleccionados.filter(v => v !== "").join(' + ')); };
            row.appendChild(sel);
            if (!locked && seleccionados.length > 1) {
                const btn = document.createElement('button'); btn.textContent = '×'; btn.style.color = 'red';
                btn.onclick = () => { seleccionados.splice(idx, 1); onChangeCallback(seleccionados.filter(v => v !== "").join(' + ')); };
                row.appendChild(btn);
            }
            container.appendChild(row);
        });
        if (!locked) {
            const btnAdd = document.createElement('button'); btnAdd.textContent = '+ Grupo'; btnAdd.style.fontSize = '0.75em';
            btnAdd.onclick = () => { seleccionados.push(""); onChangeCallback(seleccionados.join(' + ')); };
            container.appendChild(btnAdd);
        }
        return container;
    }

    function renderColumnSelector() {
        const grid = document.querySelector('.columns-grid'); if (!grid) return; grid.innerHTML = '';
        const all = [{ id: 'lug', lbl: 'Lugar' }, { id: 'ter', lbl: 'Territorio' }, { id: 'cond', lbl: 'Conductor' }, { id: 'gru', lbl: 'Grupo' }];
        all.forEach(c => {
            const label = document.createElement('label'); label.className = 'lb-col';
            const input = document.createElement('input'); input.type = 'checkbox'; input.value = c.id; input.checked = state.colOrder.includes(c.id);
            input.onchange = (e) => { if (e.target.checked) { if (!state.colOrder.includes(c.id)) state.colOrder.push(c.id); } else state.colOrder = state.colOrder.filter(k => k !== c.id); actualizarTodo(); };
            label.append(input, ' ' + c.lbl); grid.appendChild(label);
        });
    }

    function renderSelectorDias() {
        if (!els.diasContainer) return; els.diasContainer.innerHTML = '';
        let orden = []; let start = state.startOfWeek;
        for (let i = 0; i < 7; i++) orden.push((start + i) % 7);
        orden.forEach(i => {
            const row = document.createElement('div'); row.className = 'day-config-row';
            row.innerHTML = `<span style="width:80px">${DIAS_SEMANA[i]}</span>
                <label>Mañana <input type="checkbox" data-day="${i}" data-shift="m" ${state.configDias[i].m ? 'checked' : ''}></label>
                <label>Tarde <input type="checkbox" data-day="${i}" data-shift="t" ${state.configDias[i].t ? 'checked' : ''}></label>`;
            els.diasContainer.appendChild(row);
        });
    }

    function renderConfigTerritorios() {
        if (!els.listaConfigTer) return;
        els.listaConfigTer.innerHTML = '';
        const todosTer = getRangoTerritorios();
        if (todosTer.length === 0) {
            const emptyState = document.createElement('li');
            emptyState.textContent = 'Añade territorios desde la pestaña “Lugares y territorios”.';
            els.listaConfigTer.appendChild(emptyState);
            return;
        }

        const usoTerritorios = obtenerUsoTerritorios();
        const mesSeleccionado = els.fInicio.value ? els.fInicio.value.slice(0, 7) : new Date().toISOString().slice(0, 7);
        const nombreMes = stringToDate(`${mesSeleccionado}-01`).toLocaleDateString('es-ES', {
            month: 'long',
            year: 'numeric'
        });

        todosTer.forEach(t => {
            if (!state.configTerritorios[t]) {
                state.configTerritorios[t] = { frecuencia: 4, disponibilidad: createDefaultTerDisp(), mesesActivos: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11] };
            }
            const cfg = state.configTerritorios[t];
            if (!cfg.mesesActivos) cfg.mesesActivos = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11];

            const li = document.createElement('li');
            li.className = 'ter-config-item';

            const topDiv = document.createElement('div');
            topDiv.className = 'ter-config-main';

            const nameSpan = document.createElement('span');
            nameSpan.textContent = t;

            const uso = usoTerritorios.get(t);
            const usadosEsteMes = uso?.porMes[mesSeleccionado] || 0;
            const frecuencia = Number(cfg.frecuencia) || 4;
            const infoUso = document.createElement('small');
            infoUso.className = 'ter-usage-info';
            infoUso.dataset.full = String(usadosEsteMes >= frecuencia);
            infoUso.textContent = `Disponibilidad ${nombreMes}: ${usadosEsteMes}/${frecuencia} colocaciones · ${
                usadosEsteMes < frecuencia ? `${frecuencia - usadosEsteMes} disponibles` : 'frecuencia completada'
            }`;

            const infoUltimaColocacion = document.createElement('small');
            infoUltimaColocacion.className = 'ter-last-used';
            infoUltimaColocacion.textContent = uso?.ultimaFecha
                ? `Última colocación: ${stringToDate(uso.ultimaFecha).toLocaleDateString('es-ES')}`
                : 'Última colocación: sin registros';

            const selFreq = document.createElement('select');
            for (let i = 1; i <= 31; i++) {
                selFreq.add(new Option(`${i} ${i === 1 ? 'vez' : 'veces'}/mes`, i, false, cfg.frecuencia == i));
            }
            selFreq.onchange = (e) => {
                cfg.frecuencia = parseInt(e.target.value);
                actualizarTodo();
            };

            const centerGroup = document.createElement('div');
            centerGroup.style.display = 'flex';
            centerGroup.style.alignItems = 'center';
            centerGroup.style.justifyContent = 'space-between';

            const tagCont = document.createElement('div');
            tagCont.className = 'tag-container';

            ['D', 'L', 'M', 'Mi', 'J', 'V', 'S'].forEach((letra, idx) => {
                const disp = cfg.disponibilidad[idx];
                const isActive = disp.m || disp.t;
                const btn = document.createElement('button');
                btn.textContent = letra;
                btn.className = `btn-tag ${isActive ? 'active' : ''}`;
                btn.onclick = () => {
                    if (isActive) {
                        cfg.disponibilidad[idx] = { m: false, t: false };
                    } else {
                        cfg.disponibilidad[idx] = { m: true, t: true };
                    }
                    saveToStorage();
                    renderConfigTerritorios();
                };
                tagCont.appendChild(btn);
            });

            const uiKey = 'ter_cfg_' + t;
            const configBtn = document.createElement('button');
            configBtn.innerHTML = '⚙️';
            configBtn.style.background = 'transparent';
            configBtn.style.border = 'none';
            configBtn.style.cursor = 'pointer';
            configBtn.style.marginLeft = '5px';
            configBtn.onclick = () => {
                state.uiState[uiKey] = !state.uiState[uiKey];
                renderConfigTerritorios();
            };

            centerGroup.append(tagCont, configBtn);
            topDiv.append(nameSpan, selFreq, centerGroup);
            li.appendChild(topDiv);
            li.append(infoUso, infoUltimaColocacion);

            const detailsDiv = document.createElement('div');
            detailsDiv.style.display = state.uiState[uiKey] ? 'block' : 'none';
            detailsDiv.style.fontSize = '0.8em';
            detailsDiv.style.marginTop = '8px';
            detailsDiv.style.background = 'var(--bg)';
            detailsDiv.style.padding = '8px';
            detailsDiv.style.borderRadius = '2px';
            detailsDiv.style.border = '1px solid var(--border)';

            const header = document.createElement('div');
            header.style.display = 'grid';
            header.style.gridTemplateColumns = '50px 1fr 1fr';
            header.style.textAlign = 'center';
            header.style.fontWeight = 'bold';
            header.style.marginBottom = '5px';
            header.style.borderBottom = '1px solid var(--border)';
            header.style.paddingBottom = '3px';
            header.innerHTML = `<span>Día</span><span>☀️ Mañana</span><span>🌤️ Tarde</span>`;
            detailsDiv.appendChild(header);

            ['D', 'L', 'M', 'Mi', 'J', 'V', 'S'].forEach((letra, idx) => {
                const row = document.createElement('div');
                row.style.display = 'grid';
                row.style.gridTemplateColumns = '50px 1fr 1fr';
                row.style.textAlign = 'center';
                row.style.alignItems = 'center';
                row.style.marginBottom = '4px';

                const dSpan = document.createElement('span');
                dSpan.textContent = letra;
                dSpan.style.fontWeight = 'bold';

                const chkM = document.createElement('input'); chkM.type = 'checkbox'; chkM.checked = cfg.disponibilidad[idx].m;
                const chkT = document.createElement('input'); chkT.type = 'checkbox'; chkT.checked = cfg.disponibilidad[idx].t;

                const updateDisp = () => {
                    cfg.disponibilidad[idx] = { m: chkM.checked, t: chkT.checked };
                    saveToStorage();
                    const topBtn = tagCont.children[idx];
                    if (chkM.checked || chkT.checked) topBtn.classList.add('active');
                    else topBtn.classList.remove('active');
                };

                chkM.onchange = updateDisp; chkT.onchange = updateDisp;
                row.append(dSpan, chkM, chkT);
                detailsDiv.appendChild(row);
            });

            const mesesCont = document.createElement('div');
            mesesCont.style.marginTop = '8px';
            mesesCont.style.borderTop = '1px dashed var(--border)';
            mesesCont.style.paddingTop = '8px';

            const mesesHeader = document.createElement('div');
            mesesHeader.style.textAlign = 'center';
            mesesHeader.style.fontWeight = 'bold';
            mesesHeader.style.marginBottom = '5px';
            mesesHeader.textContent = 'Meses Activos';
            mesesCont.appendChild(mesesHeader);

            const gridMeses = document.createElement('div');
            gridMeses.style.display = 'grid';
            gridMeses.style.gridTemplateColumns = 'repeat(6, 1fr)';
            gridMeses.style.gap = '4px';

            const nombresMeses = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];

            nombresMeses.forEach((nombre, mesIdx) => {
                const btnMes = document.createElement('button');
                btnMes.textContent = nombre;
                const isActive = cfg.mesesActivos.includes(mesIdx);
                btnMes.className = `btn-tag ${isActive ? 'active' : ''}`;
                btnMes.style.width = '100%';
                btnMes.style.padding = '2px 0';
                btnMes.onclick = () => {
                    if (cfg.mesesActivos.includes(mesIdx)) {
                        cfg.mesesActivos = cfg.mesesActivos.filter(m => m !== mesIdx);
                        btnMes.classList.remove('active');
                    } else {
                        cfg.mesesActivos.push(mesIdx);
                        btnMes.classList.add('active');
                    }
                    saveToStorage();
                };
                gridMeses.appendChild(btnMes);
            });

            mesesCont.appendChild(gridMeses);
            detailsDiv.appendChild(mesesCont);

            li.appendChild(detailsDiv);
            els.listaConfigTer.appendChild(li);
        });
    }

    function renderReglasGeneracion() {
        const visitaActiva = document.getElementById('reglaVisitaActiva');
        const plantillaVisita = document.getElementById('plantillaNotaVisita');
        const gruposPorMes = document.getElementById('gruposVisitaPorMes');
        const cartasActiva = document.getElementById('reglaCartasActiva');
        const ministerialesActiva = document.getElementById('reglaMinisterialesFinDeSemanaActiva');
        const diaMinisterial = document.getElementById('diaMinisterialFinDeSemana');
        const cantidadMinisteriales = document.getElementById('cantidadMinisterialesFinDeSemana');
        if (!visitaActiva || !plantillaVisita || !gruposPorMes || !cartasActiva) return;

        const actualizarEstado = (checkbox, statusId) => {
            const estado = document.getElementById(statusId);
            if (!estado) return;
            estado.textContent = checkbox.checked ? 'Activa' : 'Inactiva';
            estado.dataset.active = String(checkbox.checked);
        };
        const reglas = state.reglasGeneracion;
        visitaActiva.checked = reglas.visita.activa;
        actualizarEstado(visitaActiva, 'estadoReglaVisita');
        visitaActiva.onchange = () => {
            reglas.visita.activa = visitaActiva.checked;
            actualizarEstado(visitaActiva, 'estadoReglaVisita');
            actualizarTodo();
        };

        plantillaVisita.value = reglas.visita.plantilla;
        plantillaVisita.onchange = () => {
            reglas.visita.plantilla = plantillaVisita.value.trim();
            actualizarTodo();
        };

        gruposPorMes.innerHTML = '';
        const inicio = els.fInicio.value ? stringToDate(els.fInicio.value) : new Date();
        const final = els.fFinal.value ? stringToDate(els.fFinal.value) : inicio;
        const mesActual = new Date(inicio.getFullYear(), inicio.getMonth(), 1);
        const ultimoMes = new Date(final.getFullYear(), final.getMonth(), 1);
        while (mesActual <= ultimoMes) {
            const mesId = `${mesActual.getFullYear()}-${String(mesActual.getMonth() + 1).padStart(2, '0')}`;
            const contenedor = document.createElement('div');
            contenedor.className = 'monthly-group-field';
            const label = document.createElement('label');
            label.textContent = mesActual.toLocaleDateString('es-ES', { month: 'long', year: 'numeric' });
            const selector = document.createElement('select');
            selector.add(new Option('Sin asignar', ''));
            state.grupos.forEach(grupo => selector.add(new Option(grupo, grupo)));
            selector.value = reglas.visita.gruposPorMes[mesId] || '';
            selector.onchange = () => {
                reglas.visita.gruposPorMes[mesId] = selector.value;
                actualizarTodo();
            };
            contenedor.append(label, selector);
            gruposPorMes.appendChild(contenedor);
            mesActual.setMonth(mesActual.getMonth() + 1);
        }

        cartasActiva.checked = reglas.cartas.activa;
        actualizarEstado(cartasActiva, 'estadoReglaCartas');
        cartasActiva.onchange = () => {
            reglas.cartas.activa = cartasActiva.checked;
            actualizarEstado(cartasActiva, 'estadoReglaCartas');
            actualizarTodo();
        };

        if (ministerialesActiva && diaMinisterial && cantidadMinisteriales) {
            ministerialesActiva.checked = reglas.ministerialesFinDeSemana.activa;
            actualizarEstado(ministerialesActiva, 'estadoReglaMinisteriales');
            ministerialesActiva.onchange = () => {
                reglas.ministerialesFinDeSemana.activa = ministerialesActiva.checked;
                actualizarEstado(ministerialesActiva, 'estadoReglaMinisteriales');
                actualizarTodo();
            };

            diaMinisterial.value = reglas.ministerialesFinDeSemana.dia;
            cantidadMinisteriales.max = diaMinisterial.value === 'ultimo' ? '1' : '10';
            cantidadMinisteriales.value = String(reglas.ministerialesFinDeSemana.cantidad);
            diaMinisterial.onchange = () => {
                reglas.ministerialesFinDeSemana.dia = diaMinisterial.value;
                cantidadMinisteriales.max = diaMinisterial.value === 'ultimo' ? '1' : '10';
                if (diaMinisterial.value === 'ultimo') {
                    reglas.ministerialesFinDeSemana.cantidad = 1;
                }
                actualizarTodo();
            };
            cantidadMinisteriales.onchange = () => {
                const cantidad = Number(cantidadMinisteriales.value);
                const maximo = diaMinisterial.value === 'ultimo' ? 1 : 10;
                if (!Number.isInteger(cantidad) || cantidad < 1 || cantidad > maximo) {
                    cantidadMinisteriales.value = String(reglas.ministerialesFinDeSemana.cantidad);
                    return alert(`La cantidad debe ser un número entero entre 1 y ${maximo}.`);
                }
                reglas.ministerialesFinDeSemana.cantidad = cantidad;
                actualizarTodo();
            };
        }

        const disponibilidadCartas = document.getElementById('cartasDisponibilidad');
        const btnAgregarDiaCartas = document.getElementById('btnAgregarDiaCartas');
        if (disponibilidadCartas && btnAgregarDiaCartas) {
            const nombresDias = ['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'];
            disponibilidadCartas.innerHTML = '';
            reglas.cartas.semanas.forEach((semana, index) => {
                const fila = document.createElement('div');
                fila.className = 'cartas-availability-row';
                const semanaSelect = document.createElement('select');
                semanaSelect.setAttribute('aria-label', `Semana para disponibilidad de Cartas ${index + 1}`);
                semanaSelect.add(new Option('Todas las semanas', '0'));
                for (let numero = 1; numero <= 5; numero++) {
                    semanaSelect.add(new Option(`${numero}.ª semana`, String(numero)));
                }
                semanaSelect.value = String(semana);
                semanaSelect.onchange = () => {
                    reglas.cartas.semanas[index] = Number(semanaSelect.value);
                    actualizarTodo();
                };

                const diaSelect = document.createElement('select');
                diaSelect.setAttribute('aria-label', `Día para disponibilidad de Cartas ${index + 1}`);
                nombresDias.forEach((nombre, dia) => diaSelect.add(new Option(nombre, String(dia))));
                diaSelect.value = String(reglas.cartas.dias[index]);
                diaSelect.onchange = () => {
                    reglas.cartas.dias[index] = Number(diaSelect.value);
                    actualizarTodo();
                };

                const quitarBtn = document.createElement('button');
                quitarBtn.type = 'button';
                quitarBtn.textContent = 'Quitar';
                quitarBtn.setAttribute('aria-label', `Quitar disponibilidad de Cartas ${index + 1}`);
                quitarBtn.onclick = () => {
                    reglas.cartas.semanas.splice(index, 1);
                    reglas.cartas.dias.splice(index, 1);
                    actualizarTodo();
                };
                fila.append(semanaSelect, diaSelect, quitarBtn);
                disponibilidadCartas.appendChild(fila);
            });
            if (reglas.cartas.semanas.length === 0) {
                const mensaje = document.createElement('small');
                mensaje.className = 'settings-help';
                mensaje.textContent = 'No hay días disponibles configurados.';
                disponibilidadCartas.appendChild(mensaje);
            }
            btnAgregarDiaCartas.onclick = () => {
                reglas.cartas.semanas.push(1);
                reglas.cartas.dias.push(3);
                actualizarTodo();
            };
        }

        const rotacionFinDeSemanaActiva = document.getElementById('reglaRotacionFinDeSemanaActiva');
        const listaRotacionFinDeSemana = document.getElementById('territoriosRotacionFinDeSemana');
        if (rotacionFinDeSemanaActiva && listaRotacionFinDeSemana) {
            rotacionFinDeSemanaActiva.checked = reglas.finDeSemana.activa;
            actualizarEstado(rotacionFinDeSemanaActiva, 'estadoReglaRotacion');
            rotacionFinDeSemanaActiva.onchange = () => {
                reglas.finDeSemana.activa = rotacionFinDeSemanaActiva.checked;
                actualizarEstado(rotacionFinDeSemanaActiva, 'estadoReglaRotacion');
                actualizarTodo();
            };

            listaRotacionFinDeSemana.innerHTML = '';
            const opcionesRotacion = getRangoTerritorios().filter(esTerritorioRotacionFinDeSemana);
            if (opcionesRotacion.length === 0) {
                const mensaje = document.createElement('small');
                mensaje.className = 'settings-help';
                mensaje.textContent = 'Añade y vincula territorios completos en “Lugares y territorios” para poder seleccionarlos aquí.';
                listaRotacionFinDeSemana.appendChild(mensaje);
            } else {
                opcionesRotacion.forEach(territorio => {
                    const etiqueta = document.createElement('label');
                    etiqueta.className = 'rule-toggle';
                    const casilla = document.createElement('input');
                    casilla.type = 'checkbox';
                    casilla.checked = reglas.finDeSemana.territorios.includes(territorio);
                    casilla.onchange = () => {
                        const seleccionados = new Set(reglas.finDeSemana.territorios);
                        if (casilla.checked) seleccionados.add(territorio);
                        else seleccionados.delete(territorio);
                        reglas.finDeSemana.territorios = opcionesRotacion.filter(nombre => seleccionados.has(nombre));
                        actualizarTodo();
                    };
                    etiqueta.append(casilla, ` ${territorio}`);
                    listaRotacionFinDeSemana.appendChild(etiqueta);
                });
            }
        }

        renderFijos();
        renderEventosGeneracion();
    }

    function renderEventosGeneracion() {
        const lista = document.getElementById('listaEventosGeneracion');
        const btnAgregar = document.getElementById('btnAgregarEventoGeneracion');
        const estado = document.getElementById('estadoEventosGeneracion');
        if (!lista || !btnAgregar || !estado) return;

        const eventos = state.reglasGeneracion.eventos;
        estado.textContent = eventos.length === 0
            ? 'Sin eventos'
            : `${eventos.length} ${eventos.length === 1 ? 'evento' : 'eventos'}`;
        lista.innerHTML = '';

        if (eventos.length === 0) {
            const vacio = document.createElement('p');
            vacio.className = 'event-empty';
            vacio.textContent = 'Todavía no has agregado eventos.';
            lista.appendChild(vacio);
        }

        const persistirCambios = () => {
            renderEventosGeneracion();
            renderTabla();
            saveToStorage();
        };

        eventos.forEach((evento, index) => {
            const tarjeta = document.createElement('article');
            tarjeta.className = 'event-item';

            const encabezado = document.createElement('div');
            encabezado.className = 'event-item-header';
            const titulo = document.createElement('strong');
            titulo.textContent = `Evento ${index + 1}`;
            const btnQuitar = document.createElement('button');
            btnQuitar.type = 'button';
            btnQuitar.className = 'event-remove';
            btnQuitar.textContent = 'Quitar';
            btnQuitar.setAttribute('aria-label', `Quitar evento ${index + 1}`);
            btnQuitar.onclick = () => {
                eventos.splice(index, 1);
                persistirCambios();
            };
            encabezado.append(titulo, btnQuitar);

            const campos = document.createElement('div');
            campos.className = 'event-fields';
            const nombreLabel = document.createElement('label');
            nombreLabel.textContent = 'Nombre del evento';
            const nombre = document.createElement('input');
            nombre.type = 'text';
            nombre.value = evento.nombre;
            nombre.placeholder = 'Ej.: Asamblea regional';
            nombreLabel.appendChild(nombre);
            nombre.onchange = () => {
                evento.nombre = nombre.value.trim();
                persistirCambios();
            };

            const inicioLabel = document.createElement('label');
            inicioLabel.textContent = 'Desde';
            const inicio = document.createElement('input');
            inicio.type = 'date';
            inicio.value = evento.inicio;
            inicioLabel.appendChild(inicio);

            const finLabel = document.createElement('label');
            finLabel.textContent = 'Hasta';
            const fin = document.createElement('input');
            fin.type = 'date';
            fin.value = evento.fin;
            fin.min = evento.inicio;
            finLabel.appendChild(fin);

            const actualizarFechas = () => {
                evento.inicio = inicio.value;
                evento.fin = fin.value;
                fin.min = evento.inicio;
                const fechas = new Set(obtenerFechasEvento(evento));
                if (fechas.size > 0) {
                    evento.diasConServicio = evento.diasConServicio.filter(fecha => fechas.has(fecha));
                }
                persistirCambios();
            };
            inicio.onchange = actualizarFechas;
            fin.onchange = actualizarFechas;
            campos.append(nombreLabel, inicioLabel, finLabel);

            tarjeta.append(encabezado, campos);
            if (evento.inicio && evento.fin && evento.inicio > evento.fin) {
                const error = document.createElement('small');
                error.className = 'event-validation';
                error.textContent = 'La fecha final debe ser igual o posterior a la fecha inicial.';
                tarjeta.appendChild(error);
            } else {
                const fechas = obtenerFechasEvento(evento);
                if (fechas.length > 0) {
                    const excepciones = document.createElement('div');
                    excepciones.className = 'event-exceptions';
                    const ayuda = document.createElement('small');
                    ayuda.className = 'settings-help';
                    ayuda.textContent = 'Marca solo los días en que sí habrá servicio:';
                    excepciones.appendChild(ayuda);
                    fechas.forEach(fecha => {
                        const etiqueta = document.createElement('label');
                        etiqueta.className = 'event-service-day';
                        const casilla = document.createElement('input');
                        casilla.type = 'checkbox';
                        casilla.checked = evento.diasConServicio.includes(fecha);
                        const texto = document.createElement('span');
                        texto.textContent = stringToDate(fecha).toLocaleDateString('es-ES', {
                            weekday: 'long',
                            day: 'numeric',
                            month: 'long'
                        });
                        casilla.onchange = () => {
                            const dias = new Set(evento.diasConServicio);
                            if (casilla.checked) dias.add(fecha);
                            else dias.delete(fecha);
                            evento.diasConServicio = [...dias];
                            persistirCambios();
                        };
                        etiqueta.append(casilla, texto);
                        excepciones.appendChild(etiqueta);
                    });
                    tarjeta.appendChild(excepciones);
                }
            }
            lista.appendChild(tarjeta);
        });

        btnAgregar.onclick = () => {
            eventos.push({ nombre: 'Asamblea', inicio: '', fin: '', diasConServicio: [] });
            document.getElementById('panelEventosGeneracion').open = true;
            persistirCambios();
        };
    }

    function renderFijos() {
        const chkActiva = document.getElementById('reglaFijosActiva');
        const lista = document.getElementById('listaFijos');
        const btnAgregar = document.getElementById('btnAgregarFijo');
        if (!chkActiva || !lista || !btnAgregar) return;

        const fijos = state.reglasGeneracion.fijos;
        chkActiva.checked = fijos.activa;
        const estadoFijos = document.getElementById('estadoReglaFijos');
        if (estadoFijos) {
            estadoFijos.textContent = chkActiva.checked ? 'Activa' : 'Inactiva';
            estadoFijos.dataset.active = String(chkActiva.checked);
        }
        chkActiva.onchange = () => {
            fijos.activa = chkActiva.checked;
            if (estadoFijos) {
                estadoFijos.textContent = chkActiva.checked ? 'Activa' : 'Inactiva';
                estadoFijos.dataset.active = String(chkActiva.checked);
            }
            saveToStorage();
        };

        const ordenDias = [1, 2, 3, 4, 5, 6, 0];
        lista.innerHTML = '';
        if (fijos.items.length === 0) {
            const vacio = document.createElement('li');
            vacio.className = 'fijo-vacio';
            vacio.textContent = 'No hay asignaciones fijas. Pulsa “+ Añadir asignación fija”.';
            lista.appendChild(vacio);
        }
        fijos.items.forEach((item, idx) => {
            const li = document.createElement('li');
            li.className = 'fijo-row';

            const selCond = document.createElement('select');
            selCond.setAttribute('aria-label', 'Conductor fijo');
            selCond.add(new Option('— Elegir conductor —', ''));
            state.conductores.forEach(c => selCond.add(new Option(c.name, c.name)));
            if (item.conductor && !state.conductores.some(c => c.name === item.conductor)) {
                selCond.add(new Option(`${item.conductor} (no está en la lista)`, item.conductor));
            }
            selCond.value = item.conductor;
            selCond.onchange = () => { item.conductor = selCond.value; saveToStorage(); };

            const selDia = document.createElement('select');
            selDia.setAttribute('aria-label', 'Día');
            ordenDias.forEach(d => selDia.add(new Option(DIAS_SEMANA[d], String(d))));
            selDia.value = String(item.dia);
            selDia.onchange = () => { item.dia = parseInt(selDia.value, 10); saveToStorage(); };

            const selTurno = document.createElement('select');
            selTurno.setAttribute('aria-label', 'Turno');
            selTurno.add(new Option('Mañana', 'M'));
            selTurno.add(new Option('Tarde', 'T'));
            selTurno.value = item.turno;
            selTurno.onchange = () => { item.turno = selTurno.value; saveToStorage(); };

            const selOcu = document.createElement('select');
            selOcu.setAttribute('aria-label', 'Frecuencia');
            selOcu.add(new Option('Todas las semanas', 'todos'));
            selOcu.add(new Option('Solo el primero del mes', 'primero'));
            selOcu.add(new Option('Solo el último del mes', 'ultimo'));
            selOcu.value = item.ocurrencia;
            selOcu.onchange = () => { item.ocurrencia = selOcu.value; saveToStorage(); };

            const btnDel = document.createElement('button');
            btnDel.type = 'button';
            btnDel.className = 'fijo-del';
            btnDel.textContent = '×';
            btnDel.title = 'Quitar esta asignación fija';
            btnDel.onclick = () => { fijos.items.splice(idx, 1); actualizarTodo(); };

            li.append(selCond, selDia, selTurno, selOcu, btnDel);
            lista.appendChild(li);
        });

        btnAgregar.onclick = () => {
            fijos.items.push({ id: crearIdFijo(), conductor: '', dia: 1, turno: 'M', ocurrencia: 'todos' });
            actualizarTodo();
        };
    }

    function renderListas() {
        const draw = (l, container, tipo) => {
            container.innerHTML = '';
            l.forEach((item, i) => {
                const li = document.createElement('li');

                if (tipo === 'conductor') {
                    li.className = 'participant-item-complex';
                    li.style.flexDirection = 'column';
                    li.style.alignItems = 'stretch';

                    const topRow = document.createElement('div');
                    topRow.style.display = 'flex';
                    topRow.style.alignItems = 'center';
                    topRow.style.justifyContent = 'space-between';

                    const nameSpan = document.createElement('span');
                    nameSpan.textContent = item.name;
                    nameSpan.style.flex = '1';

                    const rightGroup = document.createElement('div');
                    rightGroup.style.display = 'flex';
                    rightGroup.style.alignItems = 'center';

                    const tagCont = document.createElement('div');
                    tagCont.className = 'tag-container';

                    ['D', 'L', 'M', 'Mi', 'J', 'V', 'S'].forEach((letra, idx) => {
                        const disp = item.disponibilidad[idx];
                        const isActive = disp.m || disp.t;
                        const btn = document.createElement('button');
                        btn.textContent = letra;
                        btn.className = `btn-tag ${isActive ? 'active' : ''}`;
                        btn.onclick = () => {
                            if (isActive) {
                                item.disponibilidad[idx] = { m: false, t: false, pM: false, pT: false };
                            } else {
                                item.disponibilidad[idx] = { m: true, t: true, pM: false, pT: false };
                            }
                            actualizarTodo();
                        };
                        tagCont.appendChild(btn);
                    });

                    const uiKey = 'cond_cfg_' + item.name;
                    const configBtn = document.createElement('button');
                    configBtn.innerHTML = '⚙️';
                    configBtn.style.background = 'transparent';
                    configBtn.style.border = 'none';
                    configBtn.style.cursor = 'pointer';
                    configBtn.style.marginLeft = '5px';
                    configBtn.onclick = () => {
                        state.uiState[uiKey] = !state.uiState[uiKey];
                        actualizarTodo();
                    };

                    const delBtn = document.createElement('button');
                    delBtn.textContent = '×';
                    delBtn.style.marginLeft = '5px';
                    delBtn.style.background = 'transparent';
                    delBtn.style.border = 'none';
                    delBtn.style.cursor = 'pointer';
                    delBtn.style.color = 'var(--accent)';
                    delBtn.onclick = () => modificarLista(tipo, 'eliminar', i);

                    rightGroup.append(tagCont, configBtn, delBtn);
                    topRow.append(nameSpan, rightGroup);
                    li.appendChild(topRow);

                    const roleLabel = document.createElement('label');
                    roleLabel.className = 'conductor-role-label';
                    roleLabel.textContent = 'Designación';
                    const roleSelect = document.createElement('select');
                    roleSelect.className = 'conductor-role-select';
                    roleSelect.setAttribute('aria-label', `Designación de ${item.name}`);
                    roleSelect.add(new Option('Sin designación', ''));
                    roleSelect.add(new Option('Anciano de congregación', 'anciano'));
                    roleSelect.add(new Option('Ministerial', 'ministerial'));
                    roleSelect.value = item.designacion || '';
                    roleSelect.onchange = () => {
                        item.designacion = roleSelect.value;
                        saveToStorage();
                    };
                    roleLabel.appendChild(roleSelect);
                    li.appendChild(roleLabel);

                    const detailsDiv = document.createElement('div');
                    detailsDiv.style.display = state.uiState[uiKey] ? 'block' : 'none';
                    detailsDiv.style.fontSize = '0.8em';
                    detailsDiv.style.marginTop = '8px';
                    detailsDiv.style.background = 'var(--card-bg)';
                    detailsDiv.style.padding = '8px';
                    detailsDiv.style.borderRadius = '4px';
                    detailsDiv.style.border = '1px solid var(--border)';

                    const header = document.createElement('div');
                    header.style.display = 'grid';
                    header.style.gridTemplateColumns = '30px 1fr 1fr 1fr 1fr';
                    header.style.textAlign = 'center';
                    header.style.fontWeight = 'bold';
                    header.style.marginBottom = '5px';
                    header.style.borderBottom = '1px solid var(--border)';
                    header.style.paddingBottom = '3px';
                    header.innerHTML = `<span>Día</span><span title="Mañana">☀️ M</span><span title="Tarde">🌤️ T</span><span title="Prioridad Mañana">⭐ M</span><span title="Prioridad Tarde">⭐ T</span>`;
                    detailsDiv.appendChild(header);

                    ['D', 'L', 'M', 'Mi', 'J', 'V', 'S'].forEach((letra, idx) => {
                        const row = document.createElement('div');
                        row.style.display = 'grid';
                        row.style.gridTemplateColumns = '30px 1fr 1fr 1fr 1fr';
                        row.style.textAlign = 'center';
                        row.style.alignItems = 'center';
                        row.style.marginBottom = '4px';

                        const dSpan = document.createElement('span');
                        dSpan.textContent = letra;
                        dSpan.style.fontWeight = 'bold';

                        const chkM = document.createElement('input'); chkM.type = 'checkbox'; chkM.checked = item.disponibilidad[idx].m;
                        const chkT = document.createElement('input'); chkT.type = 'checkbox'; chkT.checked = item.disponibilidad[idx].t;
                        const chkPM = document.createElement('input'); chkPM.type = 'checkbox'; chkPM.checked = item.disponibilidad[idx].pM;
                        const chkPT = document.createElement('input'); chkPT.type = 'checkbox'; chkPT.checked = item.disponibilidad[idx].pT;

                        const updateDisp = (e) => {
                            if (e.target === chkPM && chkPM.checked) chkM.checked = true;
                            if (e.target === chkPT && chkPT.checked) chkT.checked = true;
                            if (e.target === chkM && !chkM.checked) chkPM.checked = false;
                            if (e.target === chkT && !chkT.checked) chkPT.checked = false;

                            item.disponibilidad[idx] = { m: chkM.checked, t: chkT.checked, pM: chkPM.checked, pT: chkPT.checked };

                            const topBtn = tagCont.children[idx];
                            if (chkM.checked || chkT.checked) topBtn.classList.add('active');
                            else topBtn.classList.remove('active');

                            saveToStorage();
                        };

                        chkM.onchange = updateDisp; chkT.onchange = updateDisp; chkPM.onchange = updateDisp; chkPT.onchange = updateDisp;
                        row.append(dSpan, chkM, chkT, chkPM, chkPT);
                        detailsDiv.appendChild(row);
                    });

                    const genOptions = document.createElement('div');
                    genOptions.style.marginTop = '8px';
                    genOptions.style.borderTop = '1px dashed var(--border)';
                    genOptions.style.paddingTop = '8px';
                    genOptions.innerHTML = `<label style="cursor:pointer; display:flex; align-items:center; gap:5px;"><input type="checkbox" ${item.cartas ? 'checked' : ''}> ✉️ Disponible siempre para territorio "Cartas"</label>`;

                    const chkCartas = genOptions.querySelector('input');
                    chkCartas.onchange = (e) => {
                        item.cartas = e.target.checked;
                        actualizarTodo();
                    };
                    detailsDiv.appendChild(genOptions);

                    li.appendChild(detailsDiv);

                } else {
                    const spanName = document.createElement('span');
                    spanName.textContent = item;
                    li.appendChild(spanName);
                    if (tipo === 'lugar') {
                        const editBtn = document.createElement('button');
                        editBtn.textContent = 'Editar territorios';
                        editBtn.onclick = () => {
                            const currentTerritories = (state.mapaCoherencia[item]?.ter || []).join(', ');
                            const value = prompt(`Territorios para "${item}" (separados por coma):`, currentTerritories);
                            if (value === null) return;
                            state.mapaCoherencia[item] = {
                                ter: [...new Set(value.split(',').map(territorio => territorio.trim()).filter(Boolean))]
                            };
                            actualizarTodo();
                        };
                        li.appendChild(editBtn);
                    }
                    const btn = document.createElement('button');
                    btn.textContent = '×';
                    btn.onclick = () => modificarLista(tipo, 'eliminar', i);
                    li.appendChild(btn);
                }
                container.appendChild(li);
            });
        };
        draw(state.conductores, els.listaCond, 'conductor'); draw(state.lugares, els.listaLugares, 'lugar'); draw(state.grupos, els.listaGrupos, 'grupo');
    }

    function renderTabla() {
        els.headerRow.innerHTML = '<th>Fecha</th><th>Hora</th>';
        state.colOrder.forEach(k => { const th = document.createElement('th'); th.textContent = COL_DEFS[k]; els.headerRow.appendChild(th); });
        els.headerRow.appendChild(Object.assign(document.createElement('th'), { className: "th-actions", textContent: "Acciones" }));
        els.tablaBody.innerHTML = '';
        const fechas = generarFechasDiarias();
        const notasVisita = obtenerNotasDeVisita(fechas);
        const notasEventos = obtenerNotasDeEventos(fechas);
        const usoTerritorios = obtenerUsoTerritorios();
        fechas.forEach(f => {
            const id = f.toISOString().split('T')[0], locked = state.bloqueados[id], dNum = f.getDay(), cfg = state.configDias[dNum];
            const esFinde = (dNum === 0 || dNum === 6);
            const diaSinServicio = esDiaSinServicioPorEvento(id);
            const customH = state.horariosCustom[id] || {};
            const hM = (customH.m !== undefined && customH.m !== '') ? customH.m : (esFinde ? (state.horario.mFin || state.horario.m) : state.horario.m);
            const hT = (customH.t !== undefined && customH.t !== '') ? customH.t : (esFinde ? (state.horario.tFin || state.horario.t) : state.horario.t);
            const showM = !diaSinServicio && cfg.m;
            const showT = !diaSinServicio && cfg.t && hT !== '';
            const extras = diaSinServicio ? [] : state.filasExtras[id] || [];
            const datos = obtenerDatosDia(id);

            // Render marcador de semana custom si existe
            if (state.semanasCustom[id]) {
                const trW = document.createElement('tr');
                trW.className = 'week-row';
                const tdW = document.createElement('td');
                tdW.colSpan = 2 + state.colOrder.length + 1;
                tdW.style.backgroundColor = 'var(--card-accent)';
                tdW.style.textAlign = 'center';
                tdW.style.fontWeight = 'bold';
                tdW.style.padding = '5px';
                tdW.innerHTML = `<span>🏷️ BARRA DE SEMANA: ${state.semanasCustom[id].toUpperCase()}</span>`;
                if (!locked) {
                    const b = document.createElement('button');
                    b.innerHTML = '&times;';
                    b.style.marginLeft = '10px';
                    b.style.cursor = 'pointer';
                    b.style.border = 'none';
                    b.style.background = 'transparent';
                    b.style.color = 'var(--accent)';
                    b.style.fontWeight = 'bold';
                    b.onclick = () => { delete state.semanasCustom[id]; actualizarTodo(); };
                    tdW.appendChild(b);
                }
                trW.appendChild(tdW);
                els.tablaBody.appendChild(trW);
            }

            if (notasVisita.has(id)) {
                const trRegla = document.createElement('tr');
                trRegla.className = 'comment-row rule-note-row';
                const tdRegla = document.createElement('td');
                tdRegla.colSpan = 2 + state.colOrder.length + 1;
                tdRegla.className = 'comment-cell rule-note-cell';
                tdRegla.textContent = notasVisita.get(id);
                trRegla.appendChild(tdRegla);
                els.tablaBody.appendChild(trRegla);
            }

            if (notasEventos.has(id)) {
                const trEvento = document.createElement('tr');
                trEvento.className = 'comment-row rule-note-row event-note-row';
                const tdEvento = document.createElement('td');
                tdEvento.colSpan = 2 + state.colOrder.length + 1;
                tdEvento.className = 'comment-cell rule-note-cell';
                tdEvento.textContent = notasEventos.get(id);
                trEvento.appendChild(tdEvento);
                els.tablaBody.appendChild(trEvento);
            }

            if (state.comentarios[id]) {
                const trCom = document.createElement('tr'); trCom.className = 'comment-row';
                const tdCom = document.createElement('td'); tdCom.colSpan = 2 + state.colOrder.length + 1; tdCom.className = 'comment-cell';
                tdCom.innerHTML = `<span>${state.comentarios[id].toUpperCase()}</span>`;
                if (!locked) { const b = document.createElement('button'); b.className = 'btn-delete-note'; b.innerHTML = '&times;'; b.onclick = () => { if (confirm("¿Eliminar?")) { delete state.comentarios[id]; actualizarTodo(); } }; tdCom.appendChild(b); }
                trCom.appendChild(tdCom); els.tablaBody.appendChild(trCom);
            }
            const tr = document.createElement('tr');
            const tdF = tr.insertCell(); tdF.innerHTML = `<b>${DIAS_SEMANA[dNum].slice(0, 3)}</b><br>${f.toLocaleDateString('es-ES', { day: '2-digit', month: '2-digit' })}`;
            tdF.rowSpan = 1 + extras.length; tdF.style.verticalAlign = 'top';
            const tdH = tr.insertCell(); tdH.innerHTML = `<div class="stacked-cell">${showM ? `<div class="time-text ${showT ? 'border-bottom' : ''}">${hM || '--:--'}</div>` : ''}${showT ? `<div class="time-text">${hT}</div>` : ''}</div>`;
            state.colOrder.forEach(tipo => {
                const td = tr.insertCell(); const cont = document.createElement('div'); cont.className = 'stacked-cell';
                ['M', 'T'].forEach(turno => {
                    if ((turno === 'M' && !showM) || (turno === 'T' && !showT)) return;

                    const wrap = document.createElement('div');
                    wrap.className = `cell-item turno-${turno.toLowerCase()}`;
                    wrap.setAttribute('data-label', tipo.charAt(0).toUpperCase());

                    if (tipo === 'lug') {
                        const w = document.createElement('div'); w.className = 'lug-gru-wrapper'; const key = `${id}-${turno}`;
                        const b = document.createElement('button'); b.className = 'btn-add-gru'; const s = document.createElement('select'); s.disabled = locked; s.add(new Option("-", ""));
                        state.lugares.forEach(o => s.add(new Option(o, o, false, datos[`lug${turno}`] === o)));
                        s.onchange = (e) => guardarManual(id, e.target.value, `lug${turno}`);
                        const gc = document.createElement('div'); gc.className = 'gru-container'; const open = !!state.uiState.openGroups[key]; gc.style.display = open ? 'block' : 'none'; b.textContent = open ? '-' : '+';
                        gc.appendChild(crearSelectorGrupos(datos[`gru${turno}`], locked, (v) => guardarManual(id, v, `gru${turno}`)));
                        b.onclick = () => { state.uiState.openGroups[key] = !state.uiState.openGroups[key]; actualizarTodo(); };
                        w.append(b, s, gc);
                        wrap.appendChild(w);
                    } else if (tipo === 'gru') {
                        wrap.appendChild(crearSelectorGrupos(datos[`gru${turno}`], locked, (v) => guardarManual(id, v, `gru${turno}`)));
                    } else {
                        const s = document.createElement('select'); s.disabled = locked; s.add(new Option("-", ""));
                        let ops = [];
                        if (tipo === 'cond') {
                            const currentTer = datos[`ter${turno}`];
                            const esCartas = currentTer && currentTer.toLowerCase().includes('cartas');
                            ops = state.conductores.filter(c => {
                                if (esCartas && c.cartas) return true;
                                const disp = c.disponibilidad;
                                const hasAnyConfig = Object.values(disp).some(d => d.m || d.t);
                                if (!hasAnyConfig) return true;
                                return turno === 'M' ? disp[dNum].m : disp[dNum].t;
                            }).map(c => c.name);
                        } else if (tipo === 'ter') {
                            ops = getRangoTerritorios();
                        }
                        if (tipo === 'cond' && datos[`cond${turno}`] && !ops.includes(datos[`cond${turno}`])) ops.push(datos[`cond${turno}`]);
                        ops.forEach(o => s.add(new Option(o, o, false, datos[`${tipo}${turno}`] === o)));
                        if (tipo === 'ter' && datos[`ter${turno}`]) {
                            s.title = crearTooltipUsoTerritorio(datos[`ter${turno}`], id.slice(0, 7), usoTerritorios);
                        }
                        s.onchange = (e) => guardarManual(id, e.target.value, `${tipo}${turno}`);
                        wrap.appendChild(s);
                        if (tipo === 'ter' && datos[`ter${turno}`]) {
                            const territorio = datos[`ter${turno}`];
                            const uso = usoTerritorios.get(territorio);
                            const usadosMes = uso?.porMes[id.slice(0, 7)] || 0;
                            const cfgTer = state.configTerritorios[territorio];
                            const frecuencia = Number(cfgTer?.frecuencia) || 4;
                            const disponibles = Math.max(0, frecuencia - usadosMes);
                            const fechasMes = [...(uso?.diasPorMes[id.slice(0, 7)] || [])]
                                .sort()
                                .map(fecha => stringToDate(fecha).getDate())
                                .join(', ');
                            const info = document.createElement('small');
                            info.className = 'table-territory-info';
                            info.dataset.full = String(disponibles === 0);
                            info.textContent = `Días este mes: ${fechasMes || 'ninguno'} · Quedan ${disponibles}/${frecuencia} · Última vez: ${
                                uso?.ultimaFecha
                                    ? stringToDate(uso.ultimaFecha).toLocaleDateString('es-ES')
                                    : 'sin registros'
                            }`;
                            wrap.appendChild(info);
                        }
                    }
                    cont.appendChild(wrap);
                });
                td.appendChild(cont);
            });
            const tdA = tr.insertCell(); tdA.innerHTML = `<div class="actions-wrapper"><div class="main-actions"><button class="btn-lock">${locked ? '🔒' : '🔓'}</button><button class="btn-assign" ${locked ? 'disabled' : ''} title="Generar para este día">↻</button><button class="btn-note" title="Añadir nota">📝</button><button class="btn-time" title="Editar horario de este día">⏰</button><button class="btn-week" title="Fijar inicio de semana y título de barra">🏷️</button></div><div class="extra-actions">${showM ? `<button class="btn-add-m">+M</button><button class="btn-clear-m" title="Vaciar asignación de la mañana" aria-label="Vaciar asignación de la mañana" ${locked ? 'disabled' : ''}>×M</button>` : ''}${showT ? `<button class="btn-add-t">+T</button><button class="btn-clear-t" title="Vaciar asignación de la tarde" aria-label="Vaciar asignación de la tarde" ${locked ? 'disabled' : ''}>×T</button>` : ''}</div></div>`;
            tdA.querySelector('.btn-lock').onclick = () => { state.bloqueados[id] = !state.bloqueados[id]; actualizarTodo(); };
            tdA.querySelector('.btn-assign').onclick = () => { generarCronograma(id); };
            tdA.querySelector('.btn-note').onclick = () => { const n = prompt("Nota:", state.comentarios[id] || ""); if (n !== null) { if (n.trim() === "") delete state.comentarios[id]; else state.comentarios[id] = n; actualizarTodo(); } };

            // Evento para editar horario específico del día
            tdA.querySelector('.btn-time').onclick = () => {
                const curM = hM || '';
                const curT = hT || '';
                const newM = prompt("Horario de Mañana para este día (ej. 08:30, o deja en blanco para usar por defecto):", curM);
                if (newM === null) return;
                const newT = prompt("Horario de Tarde para este día (ej. 16:00, o deja en blanco para usar por defecto):", curT);
                if (newT === null) return;

                if (newM.trim() === '' && newT.trim() === '') {
                    delete state.horariosCustom[id];
                } else {
                    state.horariosCustom[id] = {
                        m: newM.trim(),
                        t: newT.trim()
                    };
                }
                actualizarTodo();
            };

            // Evento para el botón de semana custom
            tdA.querySelector('.btn-week').onclick = () => {
                const current = state.semanasCustom[id] !== undefined ? state.semanasCustom[id] : `SEMANA DEL ${f.getDate()} AL ...`;
                const t = prompt("Título para la barra de semana que empieza este día (deja en blanco para cancelar/quitar):", current);
                if (t !== null) {
                    if (t.trim() === "") delete state.semanasCustom[id];
                    else state.semanasCustom[id] = t;
                    actualizarTodo();
                }
            };

            if (showM) {
                tdA.querySelector('.btn-add-m').onclick = () => agregarFilaExtra(id, 'M');
                tdA.querySelector('.btn-clear-m').onclick = () => vaciarTurno(id, 'M');
            }
            if (showT) {
                tdA.querySelector('.btn-add-t').onclick = () => agregarFilaExtra(id, 'T');
                tdA.querySelector('.btn-clear-t').onclick = () => vaciarTurno(id, 'T');
            }
            els.tablaBody.appendChild(tr);
            extras.forEach(ex => {
                const trx = document.createElement('tr');
                trx.className = 'fila-extra';
                const tdExH = trx.insertCell();
                tdExH.innerHTML = `<span style="border-left:3px solid ${ex.turno === 'M' ? 'var(--primary)' : 'var(--accent)'}; padding-left:5px; font-weight:bold;">${(ex.turno === 'M' ? hM : hT) || '--:--'}</span>`;

                state.colOrder.forEach(t => {
                    const tdEx = trx.insertCell();
                    const wrap = document.createElement('div');
                    wrap.className = `cell-item turno-${ex.turno.toLowerCase()} is-extra`;
                    wrap.setAttribute('data-label', t.charAt(0).toUpperCase());

                    if (t === 'lug') {
                        const w = document.createElement('div');
                        w.className = 'lug-gru-wrapper';
                        const b = document.createElement('button');
                        b.className = 'btn-add-gru';
                        b.textContent = !!state.uiState.openGroups[ex.id] ? '-' : '+';
                        const s = document.createElement('select');
                        s.disabled = locked;
                        s.add(new Option("-", ""));
                        state.lugares.forEach(o => s.add(new Option(o, o, false, ex.lug === o)));
                        s.onchange = (e) => guardarExtra(id, ex.id, 'lug', e.target.value);
                        const gc = document.createElement('div');
                        gc.className = 'gru-container';
                        gc.style.display = !!state.uiState.openGroups[ex.id] ? 'block' : 'none';
                        gc.appendChild(crearSelectorGrupos(ex.gru, locked, (v) => guardarExtra(id, ex.id, 'gru', v)));
                        b.onclick = () => { state.uiState.openGroups[ex.id] = !state.uiState.openGroups[ex.id]; actualizarTodo(); };
                        w.append(b, s, gc);
                        wrap.appendChild(w);
                    } else if (t === 'gru') {
                        wrap.appendChild(crearSelectorGrupos(ex[t], locked, (v) => guardarExtra(id, ex.id, t, v)));
                    } else {
                        const s = document.createElement('select');
                        s.disabled = locked;
                        s.add(new Option("-", ""));
                        let ops = [];
                        if (t === 'cond') {
                            const currentTer = ex['ter'];
                            const esCartas = currentTer && currentTer.toLowerCase().includes('cartas');
                            ops = state.conductores.filter(c => {
                                if (esCartas && c.cartas) return true;
                                const disp = c.disponibilidad;
                                const hasAnyConfig = Object.values(disp).some(d => d.m || d.t);
                                if (!hasAnyConfig) return true;
                                return ex.turno === 'M' ? disp[dNum].m : disp[dNum].t;
                            }).map(c => c.name);
                        } else if (t === 'ter') {
                            ops = getRangoTerritorios();
                        }
                        if (ex[t] && !ops.includes(ex[t])) ops.push(ex[t]);
                        ops.forEach(o => s.add(new Option(o, o, false, ex[t] === o)));
                        if (t === 'ter' && ex[t]) {
                            s.title = crearTooltipUsoTerritorio(ex[t], id.slice(0, 7), usoTerritorios);
                        }
                        s.onchange = (e) => guardarExtra(id, ex.id, t, e.target.value);
                        wrap.appendChild(s);
                    }
                    tdEx.appendChild(wrap);
                });

                const tdAx = trx.insertCell();
                const bDel = document.createElement('button');
                bDel.innerHTML = 'Eliminar &times;';
                bDel.style.color = 'red';
                bDel.disabled = locked;
                bDel.onclick = () => eliminarFilaExtra(id, ex.id);

                const wrapAction = document.createElement('div');
                wrapAction.className = 'extra-delete-wrap';
                wrapAction.appendChild(bDel);
                tdAx.appendChild(wrapAction);

                els.tablaBody.appendChild(trx);
            });
        });
        const ids = generarFechasDiarias().map(f => f.toISOString().split('T')[0]);
        els.btnBloquear.innerHTML = (ids.length > 0 && ids.every(i => state.bloqueados[i])) ? ' Desbloquear Todo' : ' Bloquear Todo';
    }

    function actualizarTodo() { renderListas(); renderColumnSelector(); renderSelectorDias(); renderConfigTerritorios(); renderReglasGeneracion(); renderTabla(); saveToStorage(); }

    function exportarXLSX() {
        const fechas = generarFechasDiarias();
        if (fechas.length === 0) return alert("Sin fechas.");
        if (!window.XLSX) return alert("No se pudo cargar la herramienta para exportar a Excel. Comprueba tu conexión e inténtalo de nuevo.");

        const headers = ['DÍA', 'HORA', ...state.colOrder.map(k => COL_DEFS[k].toUpperCase())];
        const titulo = `PROGRAMA DE SERVICIO - ${fechas[0].toLocaleString('es-ES', { month: 'long' }).toUpperCase()} ${fechas[0].getFullYear()}`;
        const filas = [[titulo], headers];
        const merges = [{ s: { r: 0, c: 0 }, e: { r: 0, c: headers.length - 1 } }];
        const estilosFila = [];
        const indicesFilasConEstilo = new Set([0, 1]);
        const agregarFilaCombinada = (texto, estilo) => {
            const indice = filas.length;
            const fila = Array(headers.length).fill('');
            fila[0] = texto;
            filas.push(fila);
            merges.push({ s: { r: indice, c: 0 }, e: { r: indice, c: headers.length - 1 } });
            estilosFila.push({ indice, estilo });
            indicesFilasConEstilo.add(indice);
        };
        const tituloSemanaPorDefecto = (dias) =>
            `SEMANA DEL ${dias[0].getDate()} AL ${dias[dias.length - 1].getDate()} DE ${dias[dias.length - 1].toLocaleString('es-ES', { month: 'long' }).toUpperCase()}`;
        const semanas = [];
        const tieneSemanasPersonalizadas = fechas.some(f => state.semanasCustom[f.toISOString().split('T')[0]]);

        if (tieneSemanasPersonalizadas) {
            let diasSemana = [];
            let titulo = '';
            fechas.forEach(f => {
                const id = f.toISOString().split('T')[0];
                if (state.semanasCustom[id] && diasSemana.length > 0) {
                    semanas.push({ dias: diasSemana, titulo: titulo || tituloSemanaPorDefecto(diasSemana) });
                    diasSemana = [];
                }
                if (state.semanasCustom[id]) titulo = state.semanasCustom[id];
                diasSemana.push(f);
            });
            if (diasSemana.length > 0) semanas.push({ dias: diasSemana, titulo: titulo || tituloSemanaPorDefecto(diasSemana) });
        } else {
            let diasSemana = [];
            fechas.forEach((f, i) => {
                diasSemana.push(f);
                const siguiente = fechas[i + 1];
                if (!siguiente || siguiente.getDay() === state.startOfWeek) {
                    semanas.push({ dias: diasSemana, titulo: tituloSemanaPorDefecto(diasSemana) });
                    diasSemana = [];
                }
            });
        }

        const notasVisita = obtenerNotasDeVisita(fechas);
        const notasEventos = obtenerNotasDeEventos(fechas);
        semanas.forEach(semana => {
            agregarFilaCombinada(
                state.semanasCustom[semana.dias[0].toISOString().split('T')[0]] || semana.titulo,
                'semana'
            );
            semana.dias.forEach(f => {
                const id = f.toISOString().split('T')[0];
                if (notasVisita.has(id)) agregarFilaCombinada(notasVisita.get(id).toUpperCase(), 'nota');
                if (notasEventos.has(id)) agregarFilaCombinada(notasEventos.get(id).toUpperCase(), 'nota');
                if (state.comentarios[id]) agregarFilaCombinada(state.comentarios[id].toUpperCase(), 'nota');

                const dNum = f.getDay();
                const esFinDeSemana = dNum === 0 || dNum === 6;
                const customH = state.horariosCustom[id] || {};
                const hM = customH.m !== undefined && customH.m !== ''
                    ? customH.m
                    : (esFinDeSemana ? (state.horario.mFin || state.horario.m) : state.horario.m);
                const hT = customH.t !== undefined && customH.t !== ''
                    ? customH.t
                    : (esFinDeSemana ? (state.horario.tFin || state.horario.t) : state.horario.t);
                const datos = obtenerDatosDia(id);
                const diaSinServicio = esDiaSinServicioPorEvento(id);
                const extras = diaSinServicio ? [] : state.filasExtras[id] || [];
                const mostrarManana = !diaSinServicio && state.configDias[dNum].m;
                const mostrarTarde = !diaSinServicio && state.configDias[dNum].t && hT !== '';
                const totalFilasDia = (mostrarManana ? 1 : 0) + (mostrarTarde ? 1 : 0) + extras.length;
                let primeraFilaDia = true;
                const primeraFila = filas.length;
                const formatearHora = (hora) => {
                    if (!hora || !hora.includes(':')) return '--:--';
                    let [horas, minutos] = hora.split(':').map(Number);
                    const ampm = horas >= 12 ? 'pm' : 'am';
                    horas = horas % 12 || 12;
                    return `${horas}:${minutos < 10 ? `0${minutos}` : minutos} ${ampm}`;
                };

                const agregarAsignacion = (hora, origen, turno) => {
                    const fila = [];
                    fila.push(primeraFilaDia ? `${DIAS_SEMANA[dNum].slice(0, 3).toUpperCase()} ${f.getDate()}` : '');
                    primeraFilaDia = false;
                    fila.push(formatearHora(hora));
                    state.colOrder.forEach(columna => {
                        let valor = turno ? origen[`${columna}${turno}`] : origen[columna];
                        if (columna === 'lug') {
                            const grupo = formatearGruposParaPDF(turno ? origen[`gru${turno}`] : origen.gru);
                            valor = grupo ? `${grupo} | ${valor || '-'}` : (valor || '-');
                        } else if (columna === 'gru') {
                            valor = formatearGruposParaPDF(valor) || '-';
                        } else {
                            valor = valor || '-';
                        }
                        fila.push(valor);
                    });
                    filas.push(fila);
                };

                if (totalFilasDia === 0) {
                    filas.push([`${DIAS_SEMANA[dNum].slice(0, 3).toUpperCase()} ${f.getDate()}`, '', ...state.colOrder.map(() => '')]);
                } else {
                    if (mostrarManana) agregarAsignacion(hM, datos, 'M');
                    extras.filter(extra => extra.turno === 'M').forEach(extra => agregarAsignacion(hM, extra, ''));
                    if (mostrarTarde) agregarAsignacion(hT, datos, 'T');
                    extras.filter(extra => extra.turno === 'T').forEach(extra => agregarAsignacion(hT, extra, ''));
                }
                if (totalFilasDia > 1) {
                    merges.push({
                        s: { r: primeraFila, c: 0 },
                        e: { r: primeraFila + totalFilasDia - 1, c: 0 }
                    });
                }
            });
        });

        const hoja = window.XLSX.utils.aoa_to_sheet(filas);
        hoja['!merges'] = merges;
        const colorBorde = { rgb: 'FFE4DED3' };
        const bordeCelda = {
            top: { style: 'thin', color: colorBorde },
            bottom: { style: 'thin', color: colorBorde },
            left: { style: 'thin', color: colorBorde },
            right: { style: 'thin', color: colorBorde }
        };
        const estiloCuerpo = {
            font: { name: 'Arial', sz: 9, bold: true, color: { rgb: 'FF28374A' } },
            alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
            border: bordeCelda
        };
        const aplicarEstiloFila = (fila, estilo) => {
            for (let columna = 0; columna < headers.length; columna++) {
                const direccion = window.XLSX.utils.encode_cell({ r: fila, c: columna });
                if (!hoja[direccion]) hoja[direccion] = { t: 's', v: '' };
                hoja[direccion].s = estilo;
            }
        };
        aplicarEstiloFila(0, {
            font: { name: 'Arial', sz: 11, bold: true, color: { rgb: 'FF28374A' } },
            alignment: { horizontal: 'center', vertical: 'center' }
        });
        aplicarEstiloFila(1, {
            font: { name: 'Arial', sz: 9, bold: true, color: { rgb: 'FFFFFDF9' } },
            fill: { patternType: 'solid', fgColor: { rgb: 'FF28374A' } },
            alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
            border: bordeCelda
        });
        estilosFila.forEach(({ indice, estilo }) => aplicarEstiloFila(indice, estilo === 'semana' ? {
            ...estiloCuerpo,
            font: { ...estiloCuerpo.font, sz: 9 },
            fill: { patternType: 'solid', fgColor: { rgb: 'FFF1EDE4' } }
        } : {
            ...estiloCuerpo,
            fill: { patternType: 'solid', fgColor: { rgb: 'FFF3EEE1' } },
            font: { ...estiloCuerpo.font, italic: true, color: { rgb: 'FF754436' } }
        }));
        for (let fila = 2; fila < filas.length; fila++) {
            if (!indicesFilasConEstilo.has(fila)) aplicarEstiloFila(fila, estiloCuerpo);
        }
        hoja['!cols'] = headers.map((header, index) => ({
            wch: index === 0 ? 12 : index === 1 ? 12 : Math.max(16, header.length + 2)
        }));
        hoja['!rows'] = filas.map((_, index) => ({ hpt: index === 0 ? 22 : index === 1 ? 20 : 18 }));
        hoja['!pageSetup'] = { paperSize: 9, orientation: 'portrait' };
        const libro = window.XLSX.utils.book_new();
        window.XLSX.utils.book_append_sheet(libro, hoja, 'Cronograma');
        window.XLSX.writeFile(libro, `${obtenerNombreArchivoPrograma()}.xlsx`);
    }

    function exportarPDF() {
        const formatTime = (t) => { if (!t || !t.includes(':')) return '--:--'; let [h, m] = t.split(':').map(Number); const ampm = h >= 12 ? 'pm' : 'am'; h = h % 12 || 12; return `${h}:${m < 10 ? '0' + m : m} ${ampm}`; };
        const { jsPDF } = window.jspdf; const doc = new jsPDF('p', 'mm', 'a4'); const fechas = generarFechasDiarias(); if (fechas.length === 0) return alert("Sin fechas.");
        const notasVisita = obtenerNotasDeVisita(fechas);
        const notasEventos = obtenerNotasDeEventos(fechas);

        const semanas = [];
        const hasCustomWeeks = fechas.some(f => state.semanasCustom[f.toISOString().split('T')[0]]);
        const defaultTitleFunc = (arr) => `SEMANA DEL ${arr[0].getDate()} AL ${arr[arr.length - 1].getDate()} DE ${arr[arr.length - 1].toLocaleString('es-ES', { month: 'long' }).toUpperCase()}`;

        if (hasCustomWeeks) {
            let currentSem = [];
            let curTitle = "";

            fechas.forEach((f, i) => {
                const id = f.toISOString().split('T')[0];
                if (state.semanasCustom[id]) {
                    if (currentSem.length > 0) {
                        semanas.push({ dias: currentSem, titulo: curTitle || defaultTitleFunc(currentSem) });
                        currentSem = [];
                    }
                    curTitle = state.semanasCustom[id];
                }
                currentSem.push(f);
            });
            if (currentSem.length > 0) {
                semanas.push({ dias: currentSem, titulo: curTitle || defaultTitleFunc(currentSem) });
            }
        } else {
            let sem = [];
            fechas.forEach((f, i) => {
                sem.push(f);
                const sig = fechas[i + 1];
                if (!sig || sig.getDay() === state.startOfWeek) {
                    semanas.push({ dias: [...sem], titulo: defaultTitleFunc(sem) });
                    sem = [];
                }
            });
        }

        const headers = ['DÍA', 'HORA', ...state.colOrder.map(k => COL_DEFS[k].toUpperCase())];

        let currentY = 8;
        doc.setFont("helvetica", "bold");
        doc.setFontSize(11);
        doc.setTextColor(40, 55, 74);
        doc.text(`PROGRAMA DE SERVICIO - ${fechas[0].toLocaleString('es-ES', { month: 'long' }).toUpperCase()} ${fechas[0].getFullYear()}`, 105, currentY, { align: 'center' });
        currentY += 3;

        const rows = [];
        semanas.forEach(weekObj => {
            const s = weekObj.dias;
            rows.push([{ content: weekObj.titulo, colSpan: headers.length, styles: { halign: 'center', fillColor: [241, 237, 228], textColor: [40, 55, 74], fontStyle: 'bold', fontSize: 9, cellPadding: 0.6 } }]);
            s.forEach(f => {
                const id = f.toISOString().split('T')[0];
                if (notasVisita.has(id)) rows.push([{ content: notasVisita.get(id).toUpperCase(), colSpan: headers.length, styles: { halign: 'center', fillColor: [243, 238, 225], textColor: [117, 68, 54], fontStyle: 'bolditalic', fontSize: 9, cellPadding: 0.6 } }]);
                if (notasEventos.has(id)) rows.push([{ content: notasEventos.get(id).toUpperCase(), colSpan: headers.length, styles: { halign: 'center', fillColor: [243, 238, 225], textColor: [117, 68, 54], fontStyle: 'bolditalic', fontSize: 9, cellPadding: 0.6 } }]);
                if (state.comentarios[id]) rows.push([{ content: state.comentarios[id].toUpperCase(), colSpan: headers.length, styles: { halign: 'center', fillColor: [243, 238, 225], textColor: [117, 68, 54], fontStyle: 'bolditalic', fontSize: 9, cellPadding: 0.6 } }]);
                const d = obtenerDatosDia(id), dNum = f.getDay(), cfg = state.configDias[dNum], esF = (dNum === 0 || dNum === 6);
                const customH = state.horariosCustom[id] || {};
                const hM = (customH.m !== undefined && customH.m !== '') ? customH.m : (esF ? (state.horario.mFin || state.horario.m) : state.horario.m);
                const hT = (customH.t !== undefined && customH.t !== '') ? customH.t : (esF ? (state.horario.tFin || state.horario.t) : state.horario.t);
                const diaSinServicio = esDiaSinServicioPorEvento(id);
                const ex = diaSinServicio ? [] : state.filasExtras[id] || [];
                const sM = !diaSinServicio && cfg.m, sT = !diaSinServicio && cfg.t && hT !== '';
                let first = true; const total = (sM ? 1 : 0) + (sT ? 1 : 0) + ex.length;
                const addR = (hora, src, turno = '') => {
                    const r = []; if (first) { r.push({ content: `${DIAS_SEMANA[dNum].slice(0, 3).toUpperCase()} ${f.getDate()}`, rowSpan: total, styles: { fontStyle: 'bold', valign: 'middle' } }); first = false; }
                    r.push(formatTime(hora));
                    state.colOrder.forEach(k => {
                        let val = turno ? src[`${k}${turno}`] : src[k];
                        if (k === 'lug') { const g = formatearGruposParaPDF(turno ? src[`gru${turno}`] : src['gru']); val = g ? `${g} | ${val || "-"}` : (val || "-"); }
                        else if (k === 'gru') val = formatearGruposParaPDF(val) || "-";
                        else val = val || "-"; r.push(val);
                    }); rows.push(r);
                };
                if (total === 0) {
                rows.push([{ content: `${DIAS_SEMANA[dNum].slice(0, 3).toUpperCase()} ${f.getDate()}`, styles: { fontStyle: 'bold' } }, '', ...state.colOrder.map(() => '')]);
                } else {
                if (sM) addR(hM, d, 'M'); ex.filter(e => e.turno === 'M').forEach(x => addR(hM, x));
                if (sT) addR(hT, d, 'T'); ex.filter(e => e.turno === 'T').forEach(x => addR(hT, x));
                }
            });
        });

        doc.autoTable({
            head: [headers],
            body: rows,
            startY: currentY,
            theme: 'grid',
            styles: { fontSize: 9, fontStyle: 'bold', cellPadding: 0.6, halign: 'center', textColor: [40, 55, 74], lineColor: [228, 222, 211] },
            headStyles: { fillColor: [40, 55, 74], textColor: [255, 253, 249], cellPadding: 0.8 },
            margin: { left: 5, right: 5, top: 5, bottom: 5 },
            rowPageBreak: 'avoid'
        });
        doc.save(`${obtenerNombreArchivoPrograma()}.pdf`);
    }

    function init() {
        loadFromStorage();
        const btnTheme = document.getElementById('btnToggleTheme'), systemDark = window.matchMedia('(prefers-color-scheme: dark)');
        const setTheme = (dark) => { if (dark) { document.documentElement.setAttribute('data-theme', 'dark'); localStorage.setItem(KEYS.THEME, 'dark'); } else { document.documentElement.removeAttribute('data-theme'); localStorage.setItem(KEYS.THEME, 'light'); } };
        const savedTheme = localStorage.getItem(KEYS.THEME); setTheme(savedTheme === 'dark' || (!savedTheme && systemDark.matches));
        if (btnTheme) btnTheme.onclick = () => setTheme(document.documentElement.getAttribute('data-theme') !== 'dark');
        systemDark.addEventListener('change', (e) => setTheme(e.matches));
        document.getElementById('btnExportSave').onclick = exportarGuardado;
        const fileSave = document.getElementById('fileSave');
        document.getElementById('btnImportSave').onclick = () => fileSave.click();
        fileSave.addEventListener('change', importarGuardado);
        if (!els.fInicio.value) els.fInicio.value = new Date().toISOString().split('T')[0];
        els.hManana.value = state.horario.m; els.hTarde.value = state.horario.t; els.hMananaFin.value = state.horario.mFin; els.hTardeFin.value = state.horario.tFin;
        els.diasContainer.onchange = (e) => { if (e.target.type === 'checkbox') { state.configDias[e.target.dataset.day][e.target.dataset.shift] = e.target.checked; actualizarTodo(); } };
        els.fInicio.onchange = () => ajustarFechas('combo'); els.fFinal.onchange = () => ajustarFechas('final'); els.cantFechas.onchange = () => ajustarFechas('combo');
        document.getElementById('btnAgregarConductor').onclick = () => modificarLista('conductor', 'agregar');
        document.getElementById('btnAgregarLugar').onclick = () => modificarLista('lugar', 'agregar');
        document.getElementById('btnAgregarGrupo').onclick = () => modificarLista('grupo', 'agregar');
        document.getElementById('btnLimpiarGrupos').onclick = () => modificarLista('grupo', 'borrarTodo');
        document.getElementById('btnExportPDFHeader').addEventListener('click', exportarPDF);
        document.getElementById('btnExportXLSX').addEventListener('click', exportarXLSX);
        const inC = document.getElementById('fileConductores'); if (inC) inC.addEventListener('change', (e) => importarDesdeArchivo(e, 'conductor'));
        const inL = document.getElementById('fileLugares'); if (inL) inL.addEventListener('change', (e) => importarDesdeArchivo(e, 'lugar'));

        if (els.btnGenerarCronograma) els.btnGenerarCronograma.onclick = () => generarCronograma();

        if (els.btnConfigTer) els.btnConfigTer.onclick = () => { renderConfigTerritorios(); renderReglasGeneracion(); els.modalTer.style.display = 'flex'; };
        if (els.btnCerrarModalTer) els.btnCerrarModalTer.onclick = () => els.modalTer.style.display = 'none';

        document.getElementById('btnLimpiarAsignaciones').onclick = () => {
            if (!confirm("¿Vaciar las asignaciones del rango actual?")) return;

            const borrarManuales = confirm("¿Borrar también las asignaciones manuales? Aceptar: borrar manuales. Cancelar: conservarlas.");
            generarFechasDiarias().forEach(f => {
                const id = f.toISOString().split('T')[0];
                if (state.bloqueados[id]) return;
                delete state.asignaciones[id];
                if (borrarManuales) delete state.manuales[id];
            });
            actualizarTodo();
        };
        els.btnBloquear.onclick = () => { const ids = generarFechasDiarias().map(f => f.toISOString().split('T')[0]), all = ids.every(i => state.bloqueados[i]); ids.forEach(i => state.bloqueados[i] = !all); actualizarTodo(); };

        document.getElementById('btnFijarHorario').onclick = () => { state.horario = { m: els.hManana.value, t: els.hTarde.value, mFin: els.hMananaFin.value, tFin: els.hTardeFin.value }; actualizarTodo(); };
        document.querySelectorAll('.tab-button').forEach(btn => btn.onclick = () => {
            if (btn.dataset.tab === 'territorios') renderConfigTerritorios();
            if (btn.dataset.tab === 'reglas') renderReglasGeneracion();
            document.querySelectorAll('.tab-button, .tab-pane').forEach(el => el.classList.remove('active'));
            btn.classList.add('active'); document.getElementById(btn.dataset.tab + 'Pane').classList.add('active');
        });
        const selS = document.getElementById('inicioSemanaSelect'); if (selS) { selS.value = state.startOfWeek; selS.onchange = (e) => { state.startOfWeek = parseInt(e.target.value); actualizarTodo(); }; }
        ajustarFechas('combo');
    }
    document.addEventListener('DOMContentLoaded', init);
})();
