const CLAVE_JUEZ = "admin123"; 

function onOpen() {
  SpreadsheetApp.getUi().createMenu('⏱️ Crono Profesional')
      .addItem('⚙️ 1. Configurar Evento', 'configurarCarrera')
      .addItem('📝 2. Definir Giros por Categoría', 'configurarGirosXCO')
      .addItem('🟢 3. DAR PARTIDA (Iniciar Reloj)', 'iniciarReloj')
      .addSeparator()
      .addItem('🏁 4. Abrir Panel de Meta (Captura)', 'abrirPanel')
      .addItem('👨‍⚖️ 5. Abrir Monitor de Juez (Alertas OUT)', 'abrirMonitorJuez')
      .addItem('📺 6. Abrir Pantalla XCO (Público)', 'abrirPantallaXCO')
      .addSeparator()
      .addItem('🛑 7. TERMINAR CARRERA', 'terminarCarrera')
      .addSeparator()
      .addItem('🏆 8. GENERAR PODIOS FINALES', 'generarPodios')
      .addToUi();
}

function solicitarClave(accion) {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('🔒 SEGURIDAD', `Clave de juez para ${accion}:`, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() == ui.Button.OK) {
    if (res.getResponseText() === CLAVE_JUEZ) return true;
    ui.alert('❌ Clave incorrecta.');
  }
  return false;
}

function configurarCarrera() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const nombreRes = ui.prompt('PASO 1: NOMBRE DEL EVENTO', 'Ej: Fecha 1 XCO', ui.ButtonSet.OK_CANCEL);
  if(nombreRes.getSelectedButton() !== ui.Button.OK) return;
  const nombreCarrera = nombreRes.getResponseText().trim().replace(/[^a-zA-Z0-9 ]/g, "_");

  const mensajeBD = 'PASO 2: BASE DE DATOS\n\nEscribe el nombre de la pestaña de corredores.\n⚠️ ORDEN OBLIGATORIO:\nA=Nombre | B=Dorsal | C=Género | D=Categoría';
  const dbRes = ui.prompt('BASE DE DATOS', mensajeBD, ui.ButtonSet.OK_CANCEL);
  if(dbRes.getSelectedButton() !== ui.Button.OK) return;
  const nombreBD = dbRes.getResponseText().trim();
  
  if(!ss.getSheetByName(nombreBD)) {
    ui.alert("❌ ERROR", `No existe la pestaña "${nombreBD}". Créala y vuelve a configurar.`, ui.ButtonSet.OK);
    return;
  }

  const modoRes = ui.prompt('PASO 3: MODALIDAD', 'Escribe 1 para Normal (1 paso) \nEscribe 2 para XCO (Giros Múltiples)', ui.ButtonSet.OK_CANCEL);
  if(modoRes.getSelectedButton() !== ui.Button.OK) return;
  const modo = modoRes.getResponseText().trim() === '2' ? 'XCO' : 'NORMAL';

  let regla80 = "NO";
  if (modo === 'XCO') {
    const res80 = ui.alert('REGLA DEL 80%', '¿Deseas activar la regla del 80% para eliminar rezagados automáticamente?', ui.ButtonSet.YES_NO);
    if (res80 === ui.Button.YES) {
      regla80 = "SI";
    }
  }

  const props = PropertiesService.getScriptProperties();
  props.setProperty('MODO_CARRERA', modo);
  props.setProperty('NOMBRE_CARRERA', nombreCarrera);
  props.setProperty('HOJA_BASE_DATOS', nombreBD); 
  props.setProperty('ESTADO_CARRERA', 'CONFIGURADA'); 
  props.setProperty('REGLA_80', regla80); 
  
  const nombreHojaRes = "Resultados_" + nombreCarrera;
  let hojaResultados = ss.getSheetByName(nombreHojaRes);
  if(!hojaResultados) {
    hojaResultados = ss.insertSheet(nombreHojaRes);
    hojaResultados.appendRow(["DORSAL", "TIEMPO", "TIMESTAMP", "NOMBRE", "CATEGORÍA", "ESTADO GIRO"]);
    hojaResultados.getRange("A1:F1").setBackground("#333333").setFontColor("white").setFontWeight("bold");
  } else {
    hojaResultados.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
  }
  
  let msjExito = `✅ EVENTO CONFIGURADO\n\nModo: ${modo}\nRegla 80%: ${regla80}`;
  if(modo === 'XCO') msjExito += `\n\nTe recomiendo usar ahora el botón "2. Definir Giros por Categoría".`;
  
  ui.alert(msjExito);
}

function configurarGirosXCO() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nombreBD = PropertiesService.getScriptProperties().getProperty('HOJA_BASE_DATOS');
  if (!nombreBD) {
    SpreadsheetApp.getUi().alert("Primero debes usar '1. Configurar Evento'."); return;
  }
  
  let hojaInscritos = ss.getSheetByName(nombreBD);
  let datos = hojaInscritos.getDataRange().getValues();
  let categoriasUnicas = [...new Set(datos.slice(1).map(r => r[3]).filter(String))]; 

  let hojaConfig = ss.getSheetByName("Config_Giros");
  if (!hojaConfig) {
    hojaConfig = ss.insertSheet("Config_Giros");
  } else {
    hojaConfig.clear();
  }
  
  hojaConfig.appendRow(["CATEGORÍA", "META DE GIROS"]);
  hojaConfig.getRange("A1:B1").setBackground("#ff4b2b").setFontColor("white").setFontWeight("bold");
  categoriasUnicas.forEach(cat => hojaConfig.appendRow([cat, 3])); 

  SpreadsheetApp.getUi().alert("📝 LISTO\n\nSe creó la pestaña 'Config_Giros'. Ve allí y cambia los números según lo que deba correr cada categoría.");
}

function iniciarReloj() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const nombreCarrera = props.getProperty('NOMBRE_CARRERA');
  
  if(!nombreCarrera) {
    ui.alert("❌ ERROR", "Primero usa '1. Configurar Evento'.", ui.ButtonSet.OK);
    return;
  }
  if (!solicitarClave("DAR LA PARTIDA (Soltar el cronómetro)")) return;

  if (ui.alert('⚠️ LARGADA INMINENTE', `¿Soltar cronómetro AHORA MISMO para "${nombreCarrera}"?`, ui.ButtonSet.YES_NO) === ui.Button.YES) {
    props.setProperty('HORA_INICIO', new Date().getTime().toString());
    props.setProperty('ESTADO_CARRERA', 'EN_CURSO');
    props.deleteProperty('HORA_FIN'); // Limpia cualquier freno anterior
    ui.alert("🟢 ¡PARTIDA INICIADA! El cronómetro está corriendo.");
  }
}

function terminarCarrera() {
  const ui = SpreadsheetApp.getUi();
  if (!solicitarClave("FINALIZAR CARRERA")) return;
  
  const props = PropertiesService.getScriptProperties();
  props.setProperty('ESTADO_CARRERA', 'TERMINADA');
  props.setProperty('HORA_FIN', new Date().getTime().toString()); // Congela el tiempo
  
  const nombreCarrera = props.getProperty('NOMBRE_CARRERA');
  const hojaResultados = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Resultados_" + nombreCarrera);
  if(hojaResultados) hojaResultados.protect().setDescription('Bloqueo Fin de Carrera').setWarningOnly(true);
  
  ui.alert("🏁 CARRERA FINALIZADA. El reloj se ha detenido en todas las pantallas.");
}

function abrirPanel() {
  const inicio = PropertiesService.getScriptProperties().getProperty('HORA_INICIO');
  if(!inicio) { SpreadsheetApp.getUi().alert("⚠️ AÚN NO HAY TIEMPO", "Debes dar partida primero.", SpreadsheetApp.getUi().ButtonSet.OK); return; }
  const html = HtmlService.createTemplateFromFile('Capturador');
  html.inicioCarrera = inicio;
  html.horaFin = PropertiesService.getScriptProperties().getProperty('HORA_FIN') || "";
  SpreadsheetApp.getUi().showModelessDialog(html.evaluate().setWidth(500).setHeight(700), 'Meta Juez');
}

function abrirPantallaXCO() {
  const inicio = PropertiesService.getScriptProperties().getProperty('HORA_INICIO');
  if(!inicio) { SpreadsheetApp.getUi().alert("⚠️ AÚN NO HAY TIEMPO", "Debes dar partida primero.", SpreadsheetApp.getUi().ButtonSet.OK); return; }
  const html = HtmlService.createTemplateFromFile('PantallaXCO');
  html.inicioCarrera = inicio;
  html.horaFin = PropertiesService.getScriptProperties().getProperty('HORA_FIN') || "";
  SpreadsheetApp.getUi().showModelessDialog(html.evaluate().setWidth(1300).setHeight(800), 'Transmisión XCO en Vivo');
}

function abrirMonitorJuez() {
  const inicio = PropertiesService.getScriptProperties().getProperty('HORA_INICIO');
  if(!inicio) { SpreadsheetApp.getUi().alert("⚠️ AÚN NO HAY TIEMPO", "Debes dar partida primero.", SpreadsheetApp.getUi().ButtonSet.OK); return; }
  const html = HtmlService.createTemplateFromFile('MonitorJuez');
  html.inicioCarrera = inicio;
  SpreadsheetApp.getUi().showModelessDialog(html.evaluate().setWidth(900).setHeight(700), '👨‍⚖️ Monitor de Comisario');
}

function registrarEnSheet(dorsal, tiempoRelativo, timestamp) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  
  if (props.getProperty('ESTADO_CARRERA') === 'TERMINADA') {
    return { status: "ERROR", nombre: "CARRERA", categoria: "TERMINADA", giroTxt: "🛑", cortado80: true };
  }

  const nombreBD = props.getProperty('HOJA_BASE_DATOS') || "Inscritos";
  const nombreCarrera = props.getProperty('NOMBRE_CARRERA') || "Default";
  const inicioMs = Number(props.getProperty('HORA_INICIO')) || 0;
  const modo = props.getProperty('MODO_CARRERA') || "NORMAL";
  const regla80 = props.getProperty('REGLA_80') || "NO";
  
  let hojaInscritos = ss.getSheetByName(nombreBD);
  let hojaResultados = ss.getSheetByName("Resultados_" + nombreCarrera);
  if(!hojaResultados) hojaResultados = ss.insertSheet("Resultados_" + nombreCarrera);

  let nombre = "DESCONOCIDO", cat = "S/C", existe = false;

  if(hojaInscritos) {
    const datosInscritos = hojaInscritos.getDataRange().getValues();
    for (let i = 1; i < datosInscritos.length; i++) {
      if (datosInscritos[i][1].toString() === dorsal.toString()) { 
        nombre = datosInscritos[i][0]; cat = datosInscritos[i][3]; existe = true; break;
      }
    }
  }

  let msjGiro = "OK";
  let cortado80 = false;
  let vecesPasado = 1;

  if(modo === 'XCO') {
    let dRes = hojaResultados.getDataRange().getValues();
    let tiemposCat = {};
    
    for(let r=1; r < dRes.length; r++) {
      if(dRes[r][4] === cat) {
        let d = dRes[r][0].toString();
        if(!tiemposCat[d]) tiemposCat[d] = {pasos:0, ms:0, out:false};
        tiemposCat[d].pasos++;
        tiemposCat[d].ms = dRes[r][2] - inicioMs; 
        if(dRes[r][5].toString().includes("OUT")) tiemposCat[d].out = true;
      }
    }
    
    let dStr = dorsal.toString();
    if(!tiemposCat[dStr]) tiemposCat[dStr] = {pasos:0, ms:0, out:false};
    tiemposCat[dStr].pasos++;
    tiemposCat[dStr].ms = timestamp - inicioMs;
    
    vecesPasado = tiemposCat[dStr].pasos;
    msjGiro = `Giro ${vecesPasado}`;

    if(tiemposCat[dStr].out) {
       cortado80 = true;
       msjGiro += " 🛑 OUT (80%)";
    } else if (regla80 === "SI") {
      let liderMs = Infinity;
      let liderPasos = 0;
      for(let k in tiemposCat) {
        if(tiemposCat[k].pasos > liderPasos || (tiemposCat[k].pasos === liderPasos && tiemposCat[k].ms < liderMs)) {
           liderPasos = tiemposCat[k].pasos;
           liderMs = tiemposCat[k].ms;
        }
      }
      
      if (liderPasos > 0) {
        let liderAvg = liderMs / liderPasos;
        let miAvg = tiemposCat[dStr].ms / tiemposCat[dStr].pasos;
        
        if (miAvg > (liderAvg * 1.8)) {
           cortado80 = true;
           msjGiro += " 🛑 OUT (80%)";
        }
      }
    }
  }

  hojaResultados.appendRow([dorsal, "'" + tiempoRelativo, timestamp, nombre, cat, msjGiro]);
  return { status: existe ? "OK" : "ERROR", nombre: nombre, categoria: cat, giroTxt: msjGiro, cortado80: cortado80 };
}

function getDatosXCOEnVivo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  const nombreCarrera = props.getProperty('NOMBRE_CARRERA') || "Default";
  const nombreBD = props.getProperty('HOJA_BASE_DATOS') || "Inscritos";
  const inicioMs = Number(props.getProperty('HORA_INICIO')) || 0;
  const regla80 = props.getProperty('REGLA_80') || "NO";
  const horaFin = props.getProperty('HORA_FIN') || ""; // Avisa a las pantallas si terminó
  
  const hojaResultados = ss.getSheetByName("Resultados_" + nombreCarrera);
  const hojaInscritos = ss.getSheetByName(nombreBD);
  const hojaConfig = ss.getSheetByName("Config_Giros");
  
  if(!hojaResultados || !hojaInscritos) return { leaderboard: [], feed: [], evento: nombreCarrera, outs: [], horaFin: horaFin };

  let metas = {};
  if(hojaConfig) {
    let conf = hojaConfig.getDataRange().getValues();
    for(let i=1; i<conf.length; i++) metas[conf[i][0]] = conf[i][1];
  }

  const inscritos = hojaInscritos.getDataRange().getValues();
  const resultados = hojaResultados.getDataRange().getValues();

  let mapa = {};
  for(let i=1; i<inscritos.length; i++) {
    let d = inscritos[i][1].toString(); 
    mapa[d] = { dorsal: d, nombre: inscritos[i][0], categoria: inscritos[i][3], pasos: 0, ms: 0, txt: "", meta: metas[inscritos[i][3]] || "-" };
  }

  let feedEnVivo = [];
  let inicioFeed = Math.max(1, resultados.length - 8);
  for(let f = resultados.length - 1; f >= inicioFeed; f--) {
    if(resultados[f][0]) {
      feedEnVivo.push({ dorsal: resultados[f][0], tiempo: resultados[f][1], nombre: resultados[f][3], cat: resultados[f][4], giro: resultados[f][5] });
    }
  }

  for(let j=1; j<resultados.length; j++) {
    let d = resultados[j][0].toString();
    if(mapa[d]) {
      mapa[d].pasos++;
      mapa[d].txt = resultados[j][1];
      mapa[d].ms = resultados[j][2] - inicioMs; 
      if(resultados[j][5].toString().includes("OUT")) mapa[d].yaOut = true;
    }
  }

  let categorias = {};
  for(let key in mapa) {
    let a = mapa[key];
    if(a.pasos > 0) {
      if(!categorias[a.categoria]) categorias[a.categoria] = [];
      categorias[a.categoria].push(a);
    }
  }

  let dataTV = [];
  let dorsalesEliminados = [];

  for(let cat in categorias) {
    let corredores = categorias[cat];
    corredores.sort((a,b) => b.pasos !== a.pasos ? b.pasos - a.pasos : a.ms - b.ms);

    let lider = corredores[0];
    let liderAvg = lider.ms / lider.pasos;

    corredores.forEach((c, i) => {
      c.pos = i + 1;
      c.girosCompletados = c.pasos;
      
      if (regla80 === "SI") {
        let miAvg = c.ms / c.pasos;
        c.cortado80 = c.yaOut || (lider.pasos > 0 && miAvg > (liderAvg * 1.8));
      } else {
        c.cortado80 = false;
      }
      
      if(c.cortado80) {
         c.gap = "🛑 80% OUT";
         dorsalesEliminados.push(c.dorsal); 
      } else if(i === 0) {
         c.gap = "-";
      } else {
        if(c.pasos === lider.pasos) {
          let diffMs = c.ms - lider.ms;
          let min = Math.floor(diffMs / 60000);
          let seg = Math.floor((diffMs % 60000) / 1000);
          c.gap = `+${String(min).padStart(2,'0')}:${String(seg).padStart(2,'0')}`;
        } else {
          c.gap = `-${lider.pasos - c.pasos} Vueltas`;
        }
      }
    });
    dataTV.push({ cat: cat, corredores: corredores, liderDorsal: lider.dorsal, liderNombre: lider.nombre });
  }
  
  return { leaderboard: dataTV, feed: feedEnVivo, evento: nombreCarrera, outs: dorsalesEliminados, horaFin: horaFin };
}

function actualizarRegistro(tsId, nDorsal) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nombreCarrera = PropertiesService.getScriptProperties().getProperty('NOMBRE_CARRERA') || "Default";
  const nombreBD = PropertiesService.getScriptProperties().getProperty('HOJA_BASE_DATOS') || "Inscritos";
  const res = ss.getSheetByName("Resultados_" + nombreCarrera);
  const ins = ss.getSheetByName(nombreBD);
  let nom = "DESC", cat = "S/C";
  if(ins) {
    const dIns = ins.getDataRange().getValues();
    for(let i=1; i<dIns.length; i++){ if(dIns[i][1].toString()===nDorsal.toString()){ nom=dIns[i][0]; cat=dIns[i][3]; break; } }
  }
  const dRes = res.getDataRange().getValues();
  for(let r=1; r<dRes.length; r++){
    if(dRes[r][2].toString()===tsId.toString()){
      res.getRange(r+1,1).setValue(nDorsal); res.getRange(r+1,4).setValue(nom); res.getRange(r+1,5).setValue(cat); break;
    }
  }
  return {nombre: nom, categoria: cat};
}

function deshacerUltimoRegistro() {
  const nombreCarrera = PropertiesService.getScriptProperties().getProperty('NOMBRE_CARRERA') || "Default";
  const h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Resultados_" + nombreCarrera);
  if(h && h.getLastRow() > 1) h.deleteRow(h.getLastRow());
}

function generarPodios() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nombreCarrera = PropertiesService.getScriptProperties().getProperty('NOMBRE_CARRERA') || "Default";
  const nombreBD = PropertiesService.getScriptProperties().getProperty('HOJA_BASE_DATOS') || "Inscritos";
  const modo = PropertiesService.getScriptProperties().getProperty('MODO_CARRERA') || "NORMAL";
  
  let hojaInscritos = ss.getSheetByName(nombreBD);
  let hojaResultados = ss.getSheetByName("Resultados_" + nombreCarrera);
  
  if(!hojaResultados) { SpreadsheetApp.getUi().alert("No hay resultados para esta carrera."); return; }

  let nombreHojaPodios = "Podios_" + nombreCarrera;
  let hojaPodios = ss.getSheetByName(nombreHojaPodios);
  if(!hojaPodios) hojaPodios = ss.insertSheet(nombreHojaPodios);

  const inscritos = hojaInscritos ? hojaInscritos.getDataRange().getValues() : [];
  const resultados = hojaResultados.getDataRange().getValues();
  
  let mapaInscritos = {};
  for (let i = 1; i < inscritos.length; i++) {
    mapaInscritos[inscritos[i][1].toString()] = { nombre: inscritos[i][0], cat: inscritos[i][3] }; 
  }

  let listaFinal = {};
  for (let j = 1; j < resultados.length; j++) {
    let dorsal = resultados[j][0].toString();
    let tiempo = resultados[j][1];
    let timestamp = resultados[j][2]; 
    
    if(dorsal && timestamp && !isNaN(timestamp)) {
       let info = mapaInscritos[dorsal] || { nombre: "DESCONOCIDO", cat: "S/C" };
       
       if(!listaFinal[dorsal]) {
         listaFinal[dorsal] = { dorsal: dorsal, nombre: info.nombre, categoria: info.cat, tiempo: tiempo, ts: timestamp, pasos: 0 };
       }
       listaFinal[dorsal].pasos += 1;
       listaFinal[dorsal].tiempo = tiempo;
       listaFinal[dorsal].ts = timestamp;
    }
  }

  let arrayFinal = Object.values(listaFinal);

  arrayFinal.sort((a, b) => {
    if (modo === 'XCO' && a.pasos !== b.pasos) {
      return b.pasos - a.pasos; 
    }
    return a.ts - b.ts; 
  });

  let categorias = [...new Set(arrayFinal.map(item => item.categoria))];
  hojaPodios.clear();

  categorias.forEach(cat => {
    hojaPodios.appendRow([`🏆 CATEGORÍA: ${cat}`, "", "", "", "", ""])
              .setBackground("#ff4b2b").setFontColor("white").setFontWeight("bold");
              
    hojaPodios.appendRow(["POS", "DORSAL", "NOMBRE", "GIROS", "TIEMPO FINAL", ""])
              .setBackground("#333333").setFontColor("white").setFontWeight("bold");
    
    let corredoresCat = arrayFinal.filter(atleta => atleta.categoria === cat);
    let top5 = corredoresCat.slice(0, 5); 
    
    top5.forEach((atleta, index) => {
      let fila = [index + 1, atleta.dorsal, atleta.nombre, atleta.pasos, "'" + atleta.tiempo, ""];
      hojaPodios.appendRow(fila);
      if(index === 0) hojaPodios.getRange(hojaPodios.getLastRow(), 1, 1, 5).setBackground("#fff2cc").setFontWeight("bold");
    });
    
    hojaPodios.appendRow(["", "", "", "", "", ""]); 
    hojaPodios.appendRow(["", "", "", "", "", ""]); 
  });

  SpreadsheetApp.getUi().alert(`🏆 Podios Generados: Separados por categoría y premiando a los Top 5.`);
}