/* ============================================================================
   EST-30 HORARIOS — WEB APP INDEPENDIENTE (GOOGLE APPS SCRIPT)
   Conectada a "Horario Ciclo Escolar 26 - 27" y a los 4 Reportes de Prefectura
   ============================================================================ */

const ID_HORARIO_MAESTRO_EST30 = "13h9gW40ke-7S6GePxjeUWqma_bmLsMgwDv_Casjs4t4";
const IDS_REPORTES_PREFECTOS_EST30 = {
  "Aida": "1J2IFtd4z1AGPbbufwSwDv-ayiAcCIYQpnYml5uVjGRM",
  "Karla": "1kfRsPCL63IdEed2T-uhEFyLb48F66I_q4FeOnsjk2pI",
  "David": "1xh2k5o0Wp8_uCDsjgvp2Eg22-Pbs4RrMx_mPGqegUqg",
  "Ricardo": "1OCJsGJpfkUmJuwRchOWMnaAuT44g6uZhXj5nEhMdt0Q"
};

const RESPONSABLES_GRUPO = {
  "1° A": "Aida",    "1° B": "Aida",    "1° C": "Aida",    "1° D": "Aida",
  "1° E": "Ricardo",
  "2° A": "Karla",   "2° B": "Karla",   "2° C": "Karla",   "2° D": "David",   "2° E": "Karla",
  "3° A": "David",   "3° B": "David",   "3° C": "David",   "3° D": "Ricardo", "3° E": "Ricardo"
};

const NOMBRES_MATERIAS_BASE = {
  "Esp.": "Español",
  "Mat.": "Matemáticas",
  "Ing.": "Inglés",
  "Bio.": "Biología",
  "Fis.": "Física",
  "Qui.": "Química",
  "His.": "Historia",
  "Geo.": "Geografía",
  "FCyE": "Formación Cívica y Ética",
  "Tec.": "Tecnología",
  "Art.": "Artes",
  "E.F.": "Educación Física",
  "Tut.": "Tutoría",
  "Int.C.": "Integración Curricular"
};

function doGet(e) {
  const tpl = HtmlService.createTemplateFromFile("Index");
  tpl.ROL_INICIAL = (e && e.parameter && e.parameter.rol) ? String(e.parameter.rol) : "";
  tpl.RETURN_URL_INICIAL = (e && e.parameter && e.parameter.returnUrl) ? String(e.parameter.returnUrl) : "";
  return tpl.evaluate()
    .setTitle("EST-30 · Centro de Horarios Escolares")
    .setFaviconUrl("https://raw.githubusercontent.com/rmflores123-prog/EST-30-Horarios/main/favicon-est30-oficial.png")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function _abrirSpreadsheetHorarioMaestroEST30() {
  try {
    return SpreadsheetApp.openById(ID_HORARIO_MAESTRO_EST30);
  } catch (e) {
    const files = DriveApp.getFilesByName("Horario Ciclo Escolar 26 - 27");
    if (files.hasNext()) return SpreadsheetApp.openById(files.next().getId());
    return null;
  }
}

function obtenerHorarioGeneralCompleto() {
  try {
    const ss = _abrirSpreadsheetHorarioMaestroEST30();
    if (!ss) return { exito: false, error: "No se encontró el archivo 'Horario Ciclo Escolar 26 - 27' en Drive." };
    const sh = ss.getSheetByName("Horario General") || ss.getSheets()[0];
    const lastRow = Math.max(sh.getLastRow(), 76);
    const vals = sh.getRange(1, 1, lastRow, 53).getDisplayValues();

    const mapaMaterias = Object.assign({}, NOMBRES_MATERIAS_BASE);
    for (let r = 6; r < Math.min(vals.length, 30); r++) {
      const ab = String((vals[r] && vals[r][51]) || "").trim();
      const nom = String((vals[r] && vals[r][52]) || "").trim();
      if (ab && nom) mapaMaterias[ab] = nom;
    }

    const diasDef = [
      { nombre: "Lunes", startCol0: 3 },
      { nombre: "Martes", startCol0: 12 },
      { nombre: "Miércoles", startCol0: 21 },
      { nombre: "Jueves", startCol0: 30 },
      { nombre: "Viernes", startCol0: 39 }
    ];
    const horasMod = [
      "07:00 - 07:40", "07:40 - 08:20", "08:20 - 09:00", "09:00 - 09:40",
      "10:00 - 10:40", "10:40 - 11:20", "11:20 - 12:00", "12:00 - 12:40"
    ];

    const docentes = [];
    const slotGrupoMap = {};
    const choques = [];

    for (let r = 6; r < vals.length - 1; r++) {
      const rowMat = vals[r] || [];
      const rowGrp = vals[r + 1] || [];
      const numStr = String(rowMat[0] || "").trim();
      const nombre = String(rowMat[1] || "").trim();
      if (!/^\d{1,2}$/.test(numStr) || !nombre) continue;

      const porDia = {};
      let totalHoras = 0;

      diasDef.forEach(d => {
        const mods = [];
        for (let m = 0; m < 8; m++) {
          const c0 = d.startCol0 + m;
          const mat = String(rowMat[c0] || "").trim();
          const grp = String(rowGrp[c0] || "").trim();
          const matFull = mat ? (mapaMaterias[mat] || mat) : "";
          if (mat && grp) totalHoras++;
          if (mat && !grp) {
            choques.push("Materia sin grupo: " + nombre + " (" + d.nombre + " " + (m + 1) + "°: " + mat + ")");
          }
          if (grp) {
            const key = d.nombre + "|" + m + "|" + grp;
            if (!slotGrupoMap[key]) slotGrupoMap[key] = [];
            slotGrupoMap[key].push({ docente: nombre, mat: mat, matFull: matFull || mat });
          }
          mods.push({ mod: m + 1, hora: horasMod[m], col1: c0 + 1, mat: mat, matFull: matFull, grp: grp });
        }
        porDia[d.nombre] = mods;
      });

      docentes.push({ num: numStr, nombre: nombre, rowMat1: r + 1, rowGrp1: r + 2, totalHoras: totalHoras, porDia: porDia });
    }

    Object.keys(slotGrupoMap).forEach(k => {
      const arr = slotGrupoMap[k];
      if (arr.length > 1) {
        const p = k.split("|");
        choques.push("Choque en " + p[2] + " (" + p[0] + " " + (parseInt(p[1], 10) + 1) + "°): " + arr.map(x => x.docente + " [" + x.mat + "]").join(" vs "));
      }
    });

    const listaGrupos = ["1° A","1° B","1° C","1° D","1° E","2° A","2° B","2° C","2° D","2° E","3° A","3° B","3° C","3° D","3° E"];
    const mapaTotalAlumnos = {};
    const mapaAsesores = {};
    try {
      const ssSeg = SpreadsheetApp.openById("1lUUNN8t_TF3ehZb5wjdb66tr43z5OSJpNSzxs1ntpLo");
      const shDir = ssSeg.getSheetByName("BD_Directorio");
      if (shDir) {
        const filasDir = shDir.getDataRange().getDisplayValues();
        for (let r = 1; r < filasDir.length; r++) {
          const nomD = String(filasDir[r][1] || "").trim();
          const grpD = String(filasDir[r][2] || "").trim();
          const bajaD = String(filasDir[r][12] || "").trim().toUpperCase();
          if (!nomD || !grpD) continue;
          if (bajaD.indexOf("BAJA") !== -1 || bajaD.indexOf("CAMBIO") !== -1) continue;
          mapaTotalAlumnos[grpD] = String((parseInt(mapaTotalAlumnos[grpD] || "0", 10)) + 1);
        }
      }
      const shAses = ssSeg.getSheetByName("BD_Asesores");
      if (shAses) {
        const _conTituloProfr = function(nom) {
          const n = String(nom || "").trim();
          if (!n) return "";
          if (/^profr?a?\./i.test(n)) return n;
          const p1 = n.split(/\s+/)[0].toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
          const femConocidos = {
            magaly:1, arcelia:1, aracely:1, beatriz:1, luz:1, carmen:1, raquel:1, ruth:1,
            nohemi:1, maribel:1, lizeth:1, janeth:1, itzel:1, abigail:1, esther:1, judith:1,
            nayeli:1, citlali:1, xochitl:1, wendy:1, karen:1, jazmin:1, miriam:1,
            anamaria:1, guadalupe:1, berenice:1, elizabeth:1, nancy:1, iris:1, doris:1
          };
          const mascConA = { joshua:1, luca:1, borja:1, bautista:1 };
          const esFem = Boolean(femConocidos[p1] || (p1.endsWith("a") && !mascConA[p1]));
          return (esFem ? "Profra. " : "Profr. ") + n;
        };
        const filasAses = shAses.getDataRange().getDisplayValues();
        for (let r = 1; r < filasAses.length; r++) {
          const grpA = String(filasAses[r][0] || "").trim();
          if (!grpA) continue;
          const listaAses = [];
          const a1 = _conTituloProfr(filasAses[r][1]);
          const a2 = _conTituloProfr(filasAses[r][3]);
          if (a1) listaAses.push(a1);
          if (a2 && a2 !== a1) listaAses.push(a2);
          mapaAsesores[grpA] = listaAses;
        }
      }
    } catch (eDir) {}
    if (Object.keys(mapaTotalAlumnos).length === 0) {
      try {
        const ssDatosPref = SpreadsheetApp.openById(IDS_REPORTES_PREFECTOS_EST30["Ricardo"]);
        const shDatos = ssDatosPref.getSheetByName("Datos");
        if (shDatos) {
          const valsTot = shDatos.getRange("B35:C50").getDisplayValues();
          valsTot.forEach(r => {
            const gN = String(r[0] || "").trim();
            const tot = String(r[1] || "").trim();
            if (gN && tot && !isNaN(Number(tot))) mapaTotalAlumnos[gN] = tot;
          });
        }
      } catch (eTot) {}
    }

    const gruposMap = {};
    listaGrupos.forEach(g => {
      const porDia = {};
      const resumenMap = {};
      diasDef.forEach(d => {
        const mods = [];
        for (let m = 0; m < 8; m++) {
          const arr = slotGrupoMap[d.nombre + "|" + m + "|" + g] || [];
          const hit = arr[0] || null;
          if (hit && hit.matFull) resumenMap[hit.matFull] = hit.docente;
          mods.push({
            mod: m + 1, hora: horasMod[m],
            mat: hit ? hit.mat : "", matFull: hit ? hit.matFull : "Sin asignar", docente: hit ? hit.docente : "-"
          });
        }
        porDia[d.nombre] = mods;
      });
      const resumen = Object.keys(resumenMap).map(mat => ({ materia: mat, docente: resumenMap[mat] }));
      const asesoresLista = mapaAsesores[g] || [];
      const asesor = asesoresLista.length > 0 ? asesoresLista.join(" y ") : "Por asignar";
      gruposMap[g] = { grupo: g, prefecto: RESPONSABLES_GRUPO[g] || "", asesor: asesor, asesoresCount: asesoresLista.length, totalAlumnos: mapaTotalAlumnos[g] || "", porDia: porDia, resumen: resumen };
    });

    const prefectos = [
      { nombre: "Aida", nombreCompleto: "Aida Aracely Garcia Cano", grupos: ["1° A","1° B","1° C","1° D"] },
      { nombre: "Karla", nombreCompleto: "Karla Shulamith Grimaldo Casillas", grupos: ["2° A","2° B","2° C","2° E"] },
      { nombre: "David", nombreCompleto: "David García Nieto", grupos: ["2° D","3° A","3° B","3° C"] },
      { nombre: "Ricardo", nombreCompleto: "Ricardo Manuel Flores Estrada", grupos: ["1° E","3° D","3° E"] }
    ];

    return { exito: true, docentes: docentes, gruposMap: gruposMap, listaGrupos: listaGrupos, mapaMaterias: mapaMaterias, prefectos: prefectos, choques: choques };
  } catch (e) {
    return { exito: false, error: e.message };
  }
}

function guardarCeldaHorarioGeneral(payload) {
  try {
    if (!payload || !payload.esAdmin) {
      return { exito: false, error: "Solo el Administrador puede modificar el Horario General." };
    }
    const ss = _abrirSpreadsheetHorarioMaestroEST30();
    if (!ss) return { exito: false, error: "No se encontró 'Horario Ciclo Escolar 26 - 27'." };
    const sh = ss.getSheetByName("Horario General") || ss.getSheets()[0];

    const rowMat1 = parseInt(payload.rowMat1, 10);
    const col1 = parseInt(payload.col1, 10);
    const nuevaMat = String(payload.nuevaMateria || "").trim();
    const nuevoGrp = String(payload.nuevoGrupo || "").trim();
    const diaNombre = String(payload.dia || "").trim();
    const modNum = parseInt(payload.mod, 10);
    if (!rowMat1 || !col1) return { exito: false, error: "Coordenadas inválidas." };

    if (nuevoGrp) {
      const lastRow = Math.max(sh.getLastRow(), 76);
      const colVals = sh.getRange(1, col1, lastRow, 1).getDisplayValues();
      const nameVals = sh.getRange(1, 2, lastRow, 1).getDisplayValues();
      for (let r = 6; r < colVals.length - 1; r++) {
        if ((r + 1) === rowMat1) continue;
        if (String(colVals[r + 1][0] || "").trim() === nuevoGrp) {
          const otroDoc = String(nameVals[r][0] || "").trim() || ("Fila " + (r + 1));
          return { exito: false, error: "Choque detectado: " + nuevoGrp + " ya tiene clase con " + otroDoc + " en " + diaNombre + " " + modNum + "° hora." };
        }
      }
    }

    sh.getRange(rowMat1, col1).setValue(nuevaMat);
    sh.getRange(rowMat1 + 1, col1).setValue(nuevoGrp);
    SpreadsheetApp.flush();

    const horarioActualizado = obtenerHorarioGeneralCompleto();
    const propagados = ["Horario por Profes (Web App)", "Horario por Grupo (Web App)", "Horarios de Prefectos (Web App)"];
    if (horarioActualizado && horarioActualizado.exito) {
      const dias = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes"];
      const modLabels = ["1a", "2a", "3a", "4a", "5a", "6a", "7a", "8a"];
      Object.keys(IDS_REPORTES_PREFECTOS_EST30).forEach(pref => {
        try {
          const ssPref = SpreadsheetApp.openById(IDS_REPORTES_PREFECTOS_EST30[pref]);
          const diasAPropagar = diaNombre ? [diaNombre] : dias;
          diasAPropagar.forEach(dNom => {
            const shDia = ssPref.getSheetByName(dNom);
            if (!shDia) return;
            const dVals = shDia.getDataRange().getDisplayValues();
            let headerRow = -1;
            for (let rr = 0; rr < Math.min(dVals.length, 15); rr++) {
              if (String(dVals[rr][0] || "").toUpperCase().indexOf("HORA") !== -1) { headerRow = rr; break; }
            }
            if (headerRow === -1) return;
            const grpCols = {};
            for (let cc = 1; cc < dVals[headerRow].length; cc++) {
              const gH = String(dVals[headerRow][cc] || "").trim();
              if (gH) grpCols[gH] = cc + 1;
            }
            const targetModPrefix = modLabels[modNum - 1] || (modNum + "a");
            for (let rr = headerRow + 1; rr < dVals.length - 1; rr++) {
              if (String(dVals[rr][0] || "").trim().indexOf(targetModPrefix) === 0) {
                Object.keys(grpCols).forEach(gNom => {
                  const colG = grpCols[gNom];
                  const slot = horarioActualizado.gruposMap[gNom] && horarioActualizado.gruposMap[gNom].porDia[dNom]
                    ? horarioActualizado.gruposMap[gNom].porDia[dNom][modNum - 1]
                    : null;
                  if (slot) {
                    const cMat = shDia.getRange(rr + 1, colG);
                    const cDoc = shDia.getRange(rr + 2, colG);
                    // Respetar fórmulas IMPORTRANGE/INDEX existentes para no destruirlas
                    if (!cMat.getFormula()) cMat.setValue(slot.matFull || "Sin asignar");
                    if (!cDoc.getFormula()) cDoc.setValue(slot.docente || "-");
                  }
                });
                break;
              }
            }
          });
          propagados.push("Sheets " + pref);
        } catch (errPref) {}
      });
    }

    return { exito: true, propagados: propagados, horario: horarioActualizado };
  } catch (e) {
    return { exito: false, error: e.message };
  }
}

function ampliarRangoFormulasHorarioMaestro(payload) {
  try {
    if (!payload || !payload.esAdmin) {
      return { exito: false, error: "Solo el Administrador puede optimizar las fórmulas." };
    }
    const ss = _abrirSpreadsheetHorarioMaestroEST30();
    if (!ss) return { exito: false, error: "No se encontró 'Horario Ciclo Escolar 26 - 27'." };
    const sh = ss.getSheetByName("Horarios de Grupos");
    if (!sh) return { exito: false, error: "No se encontró la pestaña 'Horarios de Grupos'." };
    const rng = sh.getDataRange();
    const formulas = rng.getFormulas();
    let actualizadas = 0;
    for (let r = 0; r < formulas.length; r++) {
      for (let c = 0; c < formulas[r].length; c++) {
        const f = formulas[r][c];
        if (f && f.indexOf("$76") !== -1) {
          formulas[r][c] = f.replace(/\$76/g, "$120");
          actualizadas++;
        }
      }
    }
    if (actualizadas > 0) rng.setFormulas(formulas);
    return { exito: true, actualizadas: actualizadas };
  } catch (e) {
    return { exito: false, error: e.message };
  }
}

const KEY_GUARDIAS_HORARIOS = "EST30_HORARIOS_GUARDIAS_V1";

function _leerGuardiasHorarios_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(KEY_GUARDIAS_HORARIOS);
    if (!raw) return [];
    const arr = JSON.parse(raw);
    return Array.isArray(arr) ? arr : [];
  } catch (e) {
    return [];
  }
}

function obtenerGuardiasHorarios() {
  return { exito: true, guardias: _leerGuardiasHorarios_() };
}

function registrarGuardiaHorario(datos) {
  if (!datos || !datos.grupo || !datos.dia || !datos.modulo) {
    return { exito: false, error: "Faltan datos de grupo, día o módulo." };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try {
    let lista = _leerGuardiasHorarios_();
    const nuevo = {
      id: "grd_" + new Date().getTime() + "_" + Math.floor(Math.random() * 1000),
      fecha: String(datos.fecha || "").trim(),
      dia: String(datos.dia).trim(),
      modulo: Number(datos.modulo) || 1,
      grupo: String(datos.grupo).trim(),
      docenteAusente: String(datos.docenteAusente || "").trim(),
      materia: String(datos.materia || "").trim(),
      cubre: String(datos.cubre || "").trim(),
      actividad: String(datos.actividad || "").trim()
    };
    lista.unshift(nuevo);
    if (lista.length > 400) lista = lista.slice(0, 400);
    PropertiesService.getScriptProperties().setProperty(KEY_GUARDIAS_HORARIOS, JSON.stringify(lista));
    return { exito: true, guardias: lista };
  } finally {
    lock.releaseLock();
  }
}

function eliminarGuardiaHorario(idGuardia) {
  if (!idGuardia) return { exito: false, error: "ID inválido." };
  const lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try {
    const lista = _leerGuardiasHorarios_().filter(function(g) { return g && g.id !== idGuardia; });
    PropertiesService.getScriptProperties().setProperty(KEY_GUARDIAS_HORARIOS, JSON.stringify(lista));
    return { exito: true, guardias: lista };
  } finally {
    lock.releaseLock();
  }
}

