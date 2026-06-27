function limpiar(t) {
    return t ? t.trim().toLowerCase() : "";
}

function num(t) {
    if (!t || t.includes("#")) return 0;
    let n = parseFloat(t.trim().replace(/,/g, "."));
    return isNaN(n) ? 0 : n;
}

const paleta = [
    "#3b82f6", "#10b981", "#f59e0b", "#8b5cf6", "#ec4899",
    "#14b8a6", "#f97316", "#06b6d4", "#a855f7", "#6366f1",
    "#22c55e", "#eab308", "#38bdf8", "#a78bfa", "#f472b6",
    "#2dd4bf", "#fb923c", "#22d3ee", "#c084fc", "#818cf8"
];

function asignarColor(nombre, mapa) {
    let key = nombre.trim().toUpperCase();
    if (!mapa[key]) {
        let sig = Object.keys(mapa).length;
        mapa[key] = paleta[sig % paleta.length];
    }
    return mapa[key];
}

function copiarReporte() {
    let texto = document.getElementById("textoReporteWhatsApp").innerText;
    navigator.clipboard
        .writeText(texto)
        .then(() => {
            alert("📋 ¡Reporte copiado al portapapeles listo para WhatsApp!");
        })
        .catch(() => {
            alert("No se pudo copiar automáticamente, por favor selecciónalo manualmente.");
        });
}

function limpiarPanel() {
    document.getElementById("excelData").value = "";
    document.getElementById("dashboardResult").classList.add("d-none");
    window.fechaUltimoProceso = "";
}

function formatearTiempo(minutos) {
    let minsRedondeados = Math.round(minutos);
    if (minsRedondeados < 60) return minsRedondeados + " min";
    let hrs = Math.floor(minsRedondeados / 60);
    let mins = minsRedondeados % 60;
    return mins > 0 ? hrs + " h " + mins + " min" : hrs + " h";
}

// Calcula cuántos elementos debe llevar cada columna para que se repartan de forma pareja,
// sin importar si el total es chico (ej. 4, rellena el ancho) o grande (ej. 100, se acomoda en varias columnas).
function calcularTamanoColumna(totalElementos) {
    if (totalElementos <= 0) return 1;
    let columnasIdeales = Math.max(1, Math.round(Math.sqrt(totalElementos)));
    return Math.ceil(totalElementos / columnasIdeales);
}

function procesarTextoExcel() {
    let textoCrudo = document.getElementById("excelData").value;
    if (!textoCrudo.trim()) return alert("Por favor, pega los datos primero.");

    let lineasCrudas = textoCrudo.split("\n").filter((l) => l.trim() !== "");
    if (lineasCrudas.length < 2) return alert("Pega los encabezados y las filas.");

    let cabs = lineasCrudas[0].split("\t").map((c) => limpiar(c));

    let idxFun = cabs.findIndex((c) => c === "fundo");
    let idxVar = cabs.findIndex((c) => c === "variedad detalle");
    if (idxVar === -1) idxVar = cabs.findIndex((c) => c === "variedad");
    let idxPro = cabs.findIndex((c) => c === "proceso");
    let idxCal = cabs.findIndex((c) => c === "calibre");
    let idxCaj = cabs.findIndex((c) => c === "cajas");
    let idxJab = cabs.findIndex((c) => c === "jabas"); 
    let idxPeso = cabs.findIndex((c) => c === "peso neto");
    let idxTie = cabs.findIndex((c) => c === "tiempo");
    let idxVia = cabs.findIndex((c) => c === "viaje");

    let idxCampoHora = cabs.findIndex((c) => c === "hora de campo" || c === "campo");
    let idxInicioHora = cabs.findIndex((c) => c === "inicio");
    let idxPla = cabs.findIndex((c) => c === "placa" || c === "vehiculo" || c === "unidad");
    let idxObs = cabs.findIndex((c) => c === "observaciones" || c === "observacion" || c === "obs");
    let idxFec = cabs.findIndex((c) => c === "fecha");

    if (idxFun === -1) idxFun = 6;
    if (idxVar === -1) idxVar = 7; 
    if (idxPro === -1) idxPro = 8;
    if (idxCal === -1) idxCal = 9;
    if (idxCaj === -1) idxCaj = 14; 
    if (idxJab === -1) idxJab = 15; 
    if (idxPeso === -1) idxPeso = 18; 
    if (idxTie === -1) idxTie = 23; 
    if (idxVia === -1) idxVia = 27; 

    if (idxCampoHora === -1) idxCampoHora = 21; 
    if (idxInicioHora === -1) idxInicioHora = 25; 
    if (idxPla === -1) idxPla = 2;
    if (idxObs === -1) idxObs = 24;
    if (idxFec === -1) idxFec = 0;

    let tPeso = 0, tCaj = 0, tJab = 0, contV = 0;
    let tPesoCajas = 0, tPesoJabas = 0; 
    let mapV = {}, listV = [], arbol = {};
    let mapFundo = {};
    let reportePlacas = {};
    let fechaReporte = "";
    let acumuladorTiemposFundo = {}; 

    let viajesProcesados = new Set();

    for (let i = 1; i < lineasCrudas.length; i++) {
        let c = lineasCrudas[i].split("\t");
        if (c.length < 15) continue;

        if (!fechaReporte && c[idxFec]) {
            fechaReporte = c[idxFec].trim();
        }

        let fundo = c[idxFun] ? c[idxFun].trim().toUpperCase() : "GENERAL";
        let variedad = c[idxVar] ? c[idxVar].trim().toUpperCase() : "SEKOYA POP";
        let proceso = c[idxPro] ? c[idxPro].trim().toUpperCase() : "BULK";
        let calibre = c[idxCal] ? c[idxCal].trim().toUpperCase() : "16MM+";
        
        let cajas = parseInt(num(c[idxCaj]), 10) || 0;
        let jabas = parseInt(num(c[idxJab]), 10) || 0;
        let pesoNeto = num(c[idxPeso]);
        let minutosViaje = parseInt(num(c[idxTie]), 10) || 0;
        
        let nViaje = c[idxVia] && c[idxVia].trim() !== "" ? c[idxVia].trim().toUpperCase() : "FILA-" + i;
        let horaCampo = c[idxCampoHora] && c[idxCampoHora].trim() !== "" ? c[idxCampoHora].trim() : "--:--";
        let horaInicio = c[idxInicioHora] && c[idxInicioHora].trim() !== "" ? c[idxInicioHora].trim() : "--:--";
        let placa = c[idxPla] && c[idxPla].trim() !== "" ? c[idxPla].trim().toUpperCase() : "S/P";
        
        let observacion = c[idxObs] ? c[idxObs].trim().toUpperCase() : "";
        let esRetrasoOperacional = observacion.includes("RETRASO");

        if (!fundo || fundo === "0" || fundo.includes("#")) fundo = "GENERAL";
        if (!variedad || variedad === "0" || variedad.includes("#")) variedad = "SEKOYA POP";
        if (!proceso || proceso.includes("#")) proceso = "BULK";
        if (!calibre || calibre === "0" || calibre.includes("#")) calibre = "16MM+";

        tPeso += pesoNeto;
        tCaj += cajas;
        tJab += jabas;
        mapV[variedad] = (mapV[variedad] || 0) + pesoNeto;
        mapFundo[fundo] = (mapFundo[fundo] || 0) + pesoNeto;

        if (cajas > 0 && jabas === 0) {
            tPesoCajas += pesoNeto;
        } else if (jabas > 0 && cajas === 0) {
            tPesoJabas += pesoNeto;
        } else if (cajas > 0 && jabas > 0) {
            let totalUnidades = cajas + jabas;
            tPesoCajas += (cajas / totalUnidades) * pesoNeto;
            tPesoJabas += (jabas / totalUnidades) * pesoNeto;
        }

        if (!arbol[proceso]) arbol[proceso] = {};
        if (!arbol[proceso][variedad]) arbol[proceso][variedad] = {};
        if (!arbol[proceso][variedad][fundo]) arbol[proceso][variedad][fundo] = {};
        if (!arbol[proceso][variedad][fundo][calibre]) arbol[proceso][variedad][fundo][calibre] = { cj: 0, jb: 0, kg: 0 };

        arbol[proceso][variedad][fundo][calibre].cj += cajas;
        arbol[proceso][variedad][fundo][calibre].jb += jabas;
        arbol[proceso][variedad][fundo][calibre].kg += pesoNeto;

        if (minutosViaje > 0) {
            if (!viajesProcesados.has(nViaje)) {
                viajesProcesados.add(nViaje);
                
                contV++;
                listV.push({ 
                    n: nViaje, 
                    t: minutosViaje, 
                    f: fundo, 
                    v: variedad, 
                    hC: horaCampo, 
                    hI: horaInicio, 
                    placa: placa,
                    retraso: esRetrasoOperacional 
                });

                if (!acumuladorTiemposFundo[fundo]) {
                    acumuladorTiemposFundo[fundo] = { sumaMinutos: 0, totalViajes: 0 };
                }
                acumuladorTiemposFundo[fundo].sumaMinutos += minutosViaje;
                acumuladorTiemposFundo[fundo].totalViajes++;

                if (!reportePlacas[placa]) {
                    reportePlacas[placa] = { aTiempo: 0, retrasos: 0, total: 0 };
                }
                
                if (esRetrasoOperacional) {
                    reportePlacas[placa].retrasos++;
                } else {
                    reportePlacas[placa].aTiempo++;
                }
                reportePlacas[placa].total++;
            }
        }
    }

    if (!fechaReporte) {
        fechaReporte = new Date().toLocaleDateString("es-PE");
    }

    let sumMin = listV.reduce((acc, curr) => acc + curr.t, 0);
    let tiempoPromedio = contV > 0 ? sumMin / contV : 0;

    // Pintar KPIs de forma segura
    if(document.getElementById("kpiPeso")) {
        document.getElementById("kpiPeso").innerText = tPeso.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " Kg";
    }
    if(document.getElementById("kpiCajas")) {
        document.getElementById("kpiCajas").innerText = tCaj.toLocaleString("en-US") + " Caja(s)";
    }
    if (document.getElementById("kpiCajasKilos")) {
        document.getElementById("kpiCajasKilos").innerText = "⚖️ " + tPesoCajas.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " Kg";
    }
    if(document.getElementById("kpiJabas")) {
        document.getElementById("kpiJabas").innerText = tJab.toLocaleString("en-US") + " Jaba(s)";
    }
    if (document.getElementById("kpiJabasKilos")) {
        document.getElementById("kpiJabasKilos").innerText = "⚖️ " + tPesoJabas.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " Kg";
    }
    if(document.getElementById("kpiTiempo")) {
        document.getElementById("kpiTiempo").innerText = formatearTiempo(tiempoPromedio);
    }
    if (document.getElementById("kpiTiempoViajes")) {
        document.getElementById("kpiTiempoViajes").innerText = "🚚 " + contV.toLocaleString("en-US") + " Viaje(s)";
    }

    let mapaColoresUnico = {};

    // 1. Renderizado de Kilos por Variedad
    let elChartVariedades = document.getElementById("chartVariedades");
    if(elChartVariedades) {
        elChartVariedades.innerHTML = "";
        let maxK = Math.max(...Object.values(mapV), 1);
        for (let v in mapV) {
            if (mapV.hasOwnProperty(v)) {
                let colorHex = asignarColor(v, mapaColoresUnico);
                elChartVariedades.innerHTML += `
                    <div class="mb-3">
                        <div class="d-flex justify-content-between fw-bold mb-1 text-dark" style="font-size: 0.98rem;">
                            <span>${v}</span>
                            <span>${mapV[v].toLocaleString("en-US", { minimumFractionDigits: 2 })} Kg</span>
                        </div>
                        <div class="progress" style="height: 22px;">
                            <div class="progress-bar" role="progressbar" style="width: ${(mapV[v] / maxK) * 100}%; background-color: ${colorHex};"></div>
                        </div>
                    </div>`;
            }
        }

        // Ranking de Fundos por volumen, debajo de las barras de Variedad
        let listaFundos = Object.keys(mapFundo).map((f) => ({ fundo: f, kg: mapFundo[f] }));
        listaFundos.sort((a, b) => b.kg - a.kg);
        let maxFundoKg = Math.max(...listaFundos.map((f) => f.kg), 1);

        if (listaFundos.length > 0) {
            let hFundos = `
                <hr class="my-3">
                <div class="fw-bold text-secondary mb-2" style="font-size: 0.95rem;">🌾 Ranking de Fundos</div>`;
            listaFundos.forEach((f) => {
                let colorFundo = asignarColor(f.fundo, mapaColoresUnico);
                hFundos += `
                    <div class="mb-3">
                        <div class="d-flex justify-content-between fw-bold mb-1 text-dark" style="font-size: 0.98rem;">
                            <span>${f.fundo}</span>
                            <span>${f.kg.toLocaleString("en-US", { minimumFractionDigits: 2 })} Kg</span>
                        </div>
                        <div class="progress" style="height: 18px;">
                            <div class="progress-bar" role="progressbar" style="width: ${(f.kg / maxFundoKg) * 100}%; background-color: ${colorFundo};"></div>
                        </div>
                    </div>`;
            });
            elChartVariedades.innerHTML += hFundos;
        }
    }

    // 2. CORREGIDO: Renderizado por Proceso con Subtotales en la Cabecera y Desglose Detallado
    let elChartProcesos = document.getElementById("chartProcesos");
    if(elChartProcesos) {
        elChartProcesos.innerHTML = "";
        
        // 1. Encontrar el valor máximo global de sub-barras para el ancho proporcional
        let maxSubKg = 1;
        for (let proc in arbol) {
            if (arbol.hasOwnProperty(proc)) {
                for (let vD in arbol[proc]) {
                    if (arbol[proc].hasOwnProperty(vD)) {
                        for (let fun in arbol[proc][vD]) {
                            if (arbol[proc][vD].hasOwnProperty(fun)) {
                                for (let cal in arbol[proc][vD][fun]) {
                                    if (arbol[proc][vD][fun].hasOwnProperty(cal)) {
                                        if (arbol[proc][vD][fun][cal].kg > maxSubKg) {
                                            maxSubKg = arbol[proc][vD][fun][cal].kg;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        // 2. Renderizar cada bloque de Proceso calculando primero sus Subtotales globales
        for (let proc in arbol) {
            if (arbol.hasOwnProperty(proc)) {
                
                // Inicializamos contadores para el subtotal de este proceso específico
                let subtotalCajas = 0;
                let subtotalJabas = 0;
                let subtotalKilos = 0;
                let tieneContenido = false;

                // Primer recorrido rápido: Calcular la suma total del proceso
                for (let vD in arbol[proc]) {
                    if (arbol[proc].hasOwnProperty(vD)) {
                        for (let fun in arbol[proc][vD]) {
                            if (arbol[proc][vD].hasOwnProperty(fun)) {
                                for (let cal in arbol[proc][vD][fun]) {
                                    if (arbol[proc][vD][fun].hasOwnProperty(cal)) {
                                        let item = arbol[proc][vD][fun][cal];
                                        subtotalCajas += item.cj;
                                        subtotalJabas += item.jb;
                                        subtotalKilos += item.kg;
                                        tieneContenido = true;
                                    }
                                }
                            }
                        }
                    }
                }

                // Formateamos el texto del empaque global del proceso para el paréntesis
                let empaqueGlobalTexto = "";
                if (subtotalCajas > 0 && subtotalJabas > 0) {
                    empaqueGlobalTexto = `(${subtotalCajas.toLocaleString("en-US")} Cj / ${subtotalJabas.toLocaleString("en-US")} Jb)`;
                } else if (subtotalCajas > 0) {
                    empaqueGlobalTexto = `(${subtotalCajas.toLocaleString("en-US")} Cajas)`;
                } else if (subtotalJabas > 0) {
                    empaqueGlobalTexto = `(${subtotalJabas.toLocaleString("en-US")} Jabas)`;
                }

                // Formateamos los kilos globales del proceso para el extremo derecho
                let kilosGlobalTexto = subtotalKilos.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " Kg";

                // Construimos la cabecera principal con diseño flex entre el nombre+empaque y los kilos
                let htmlProceso = `
                    <div class="mb-3 p-2 border rounded bg-light-subtle">
                        <div class="d-flex justify-content-between align-items-center fw-bold text-dark mb-2 pb-1 border-bottom" style="font-size: 1rem;">
                            <span>📦 PROCESO: ${proc} <span class="text-muted fw-normal" style="font-size: 0.9rem;">${empaqueGlobalTexto}</span></span>
                            <span class="text-secondary" style="font-size: 0.96rem;">${kilosGlobalTexto}</span>
                        </div>`;
                
                // Segundo recorrido: Renderizar las sub-barras internas desglosadas
                for (let vD in arbol[proc]) {
                    if (arbol[proc].hasOwnProperty(vD)) {
                        let colorHex = asignarColor(vD, mapaColoresUnico);

                        for (let fun in arbol[proc][vD]) {
                            if (arbol[proc][vD].hasOwnProperty(fun)) {
                                for (let cal in arbol[proc][vD][fun]) {
                                    if (arbol[proc][vD][fun].hasOwnProperty(cal)) {
                                        let item = arbol[proc][vD][fun][cal];

                                        let empaqueTexto = "";
                                        if (item.cj > 0 && item.jb > 0) {
                                            empaqueTexto = `(${item.cj} Cj / ${item.jb} Jb)`;
                                        } else if (item.cj > 0) {
                                            empaqueTexto = `(${item.cj} Cajas)`;
                                        } else if (item.jb > 0) {
                                            empaqueTexto = `(${item.jb} Jabas)`;
                                        }

                                        htmlProceso += `
                                            <div class="mb-2 ps-2">
                                                <div class="d-flex justify-content-between fw-semibold mb-1 text-dark" style="font-size: 0.92rem;">
                                                    <span>🫐 ${vD} <span class="badge bg-secondary-subtle text-dark border px-1" style="font-size: 0.8rem;">${cal}</span> <span class="text-muted fw-normal">${empaqueTexto}</span></span>
                                                    <span class="fw-bold">${item.kg.toLocaleString("en-US", { minimumFractionDigits: 2 })} Kg</span>
                                                </div>
                                                <div class="progress" style="height: 16px;">
                                                    <div class="progress-bar" role="progressbar" style="width: ${(item.kg / maxSubKg) * 100}%; background-color: ${colorHex};"></div>
                                                </div>
                                            </div>`;
                                    }
                                }
                            }
                        }
                    }
                }
                
                htmlProceso += `</div>`;
                if (tieneContenido) {
                    elChartProcesos.innerHTML += htmlProceso;
                }
            }
        }
    }

    // 3. Renderizado de Rendimiento por Vehículo
    let elChartVehiculos = document.getElementById("chartRendimientoVehiculos");
    if(elChartVehiculos) {
        let hRendimiento = "";
        let listaPlacas = Object.keys(reportePlacas).map((p) => Object.assign({ placa: p }, reportePlacas[p]));
        listaPlacas.sort((a, b) => b.retrasos - a.retrasos);

        // Resumen general de % de cumplimiento, antes del detalle por placa
        let totalOKGeneral = listaPlacas.reduce((acc, vp) => acc + vp.aTiempo, 0);
        let totalRetrasoGeneral = listaPlacas.reduce((acc, vp) => acc + vp.retrasos, 0);
        let totalViajesGeneral = totalOKGeneral + totalRetrasoGeneral;
        let pctCumplimiento = totalViajesGeneral > 0 ? Math.round((totalOKGeneral / totalViajesGeneral) * 100) : 0;
        let colorCumplimiento = pctCumplimiento >= 80 ? "#10b981" : (pctCumplimiento >= 50 ? "#f59e0b" : "#ef4444");

        if (totalViajesGeneral > 0) {
            hRendimiento += `
                <div class="text-center mb-3 pb-3 border-bottom">
                    <div class="text-muted fw-bold text-uppercase mb-2" style="font-size: 0.85rem;">% Cumplimiento General</div>
                    <svg width="96" height="96" viewBox="0 0 96 96">
                        <circle cx="48" cy="48" r="40" fill="none" stroke="#e9ecef" stroke-width="11"></circle>
                        <circle cx="48" cy="48" r="40" fill="none" stroke="${colorCumplimiento}" stroke-width="11"
                            stroke-dasharray="${(pctCumplimiento / 100) * 251} 251" stroke-linecap="round" transform="rotate(-90 48 48)"></circle>
                        <text x="48" y="55" text-anchor="middle" font-size="24" font-weight="700" fill="#212529">${pctCumplimiento}%</text>
                    </svg>
                    <div class="text-muted mt-1" style="font-size: 0.9rem;">${totalOKGeneral} de ${totalViajesGeneral} viajes a tiempo</div>
                </div>`;
        }

        listaPlacas.forEach((vp) => {
            let pctOK = (vp.aTiempo / vp.total) * 100;
            let pctRetraso = (vp.retrasos / vp.total) * 100;
            let claseContenedor = vp.retrasos > 0 ? "alerta-critica-bg p-2 mb-2 border border-danger rounded shadow-sm" : "mb-2 p-1 border rounded";

            hRendimiento += `
                <div class="${claseContenedor}" style="font-size:0.95rem;">
                    <div class="fw-bold text-dark mb-1">🚙 ${vp.placa}</div>
                    <div class="d-flex justify-content-between mb-1" style="font-size: 0.82rem;">
                        <span class="text-muted">${vp.total} Viaje(s)</span>
                        <span class="fw-bold ${vp.retrasos > 0 ? 'text-danger' : 'text-success'}">${vp.aTiempo} OK | ${vp.retrasos} 🚨</span>
                    </div>
                    <div class="progress" style="height: 20px;">
                        <div class="progress-bar bg-success fw-bold" role="progressbar" style="width: ${pctOK}%">
                            ${vp.aTiempo > 0 ? vp.aTiempo + ' OK' : ''}
                        </div>
                        <div class="progress-bar bg-danger progress-bar-striped progress-bar-animated fw-bold" role="progressbar" style="width: ${pctRetraso}%">
                            ${vp.retrasos > 0 ? vp.retrasos + ' 🚨' : ''}
                        </div>
                    </div>
                </div>`;
        });
        elChartVehiculos.innerHTML = hRendimiento;
    }

    // 4. Separación Basada en Observaciones (Tiempos de Viaje)
    let viajesRetraso = listV.filter(v => v.retraso === true).sort((a, b) => b.t - a.t);
    let viajesATiempo = listV.filter(v => v.retraso === false).sort((a, b) => b.t - a.t);
    
    let maxT = Math.max(...listV.map((v) => v.t), 1);
    let hViaj = "";

    if (viajesRetraso.length > 0) {
        let sumaRetraso = viajesRetraso.reduce((acc, v) => acc + v.t, 0);
        let promedioRetraso = sumaRetraso / viajesRetraso.length;
        hViaj += `
            <div class="w-100 mb-2 mt-1 segment-retrasos">
                <h6 class="text-danger fw-bold m-0 ps-1" style="font-size: 0.9rem;">🚨 VIAJES CON RETRASO (${viajesRetraso.length})</h6>
                <span class="text-muted ps-1" style="font-size: 0.82rem;">Promedio de retraso: ${formatearTiempo(promedioRetraso)}</span>
                <hr class="border-danger my-1 opacity-50">
            </div>
            <div class="d-flex flex-wrap gap-3 justify-content-start w-100 mb-4 segment-retrasos">`;
            
        let tamColumnaRetraso = calcularTamanoColumna(viajesRetraso.length);
        for (let i = 0; i < viajesRetraso.length; i += tamColumnaRetraso) {
            let bloque = viajesRetraso.slice(i, i + tamColumnaRetraso);
            hViaj += `<div style="flex: 1 1 380px; min-width: 320px; max-width: 460px;">`;
            
            for (let j = 0; j < bloque.length; j++) {
                let v = bloque[j];
                let tiempoVisible = formatearTiempo(v.t);
                let porcentajeAncho = (v.t / maxT) * 100;
                let colorVariedad = asignarColor(v.v, mapaColoresUnico);

                hViaj += `
                    <div class="alerta-critica-bg p-2 mb-2 border border-danger rounded shadow-sm" style="font-size: 0.82rem;">
                        <div class="row align-items-center gx-1">
                            <div class="col-8">
                                <div class="d-flex justify-content-between small fw-bold mb-1 text-dark">
                                    <span class="text-truncate me-1" style="max-width: 72%;"><span style="display:inline-block; width:8px; height:8px; border-radius:50%; background-color:${colorVariedad}; margin-right:3px;"></span>[${v.f}] V. ${v.n} - ${v.v} 🚨</span>
                                    <span class="text-nowrap text-danger">${tiempoVisible}</span>
                                </div>
                                <div class="progress" style="height: 14px;">
                                    <div class="progress-bar bg-danger progress-bar-striped progress-bar-animated" role="progressbar" style="width: ${porcentajeAncho}%;"></div>
                                </div>
                            </div>
                            <div class="col-4 text-end border-start border-2 border-dark-subtle ps-1" style="line-height: 1.1;">
                                <span class="text-dark fw-bold" style="font-size:0.75rem;">Transcurso:</span><br>
                                <span class="badge bg-light text-dark border px-1" style="font-size:0.72rem;">${v.hC}</span> a 
                                <span class="badge bg-dark text-white px-1" style="font-size:0.72rem;">${v.hI}</span>
                            </div>
                        </div>
                    </div>`;
            }
            hViaj += `</div>`;
        }
        hViaj += `</div>`;
    }

    if (viajesATiempo.length > 0) {
        hViaj += `
            <div class="w-100 mb-2 segment-en-tiempo">
                <h6 class="text-success fw-bold m-0 ps-1" style="font-size: 0.9rem;">✅ VIAJES EN PACING OPTIMIZADO (${viajesATiempo.length})</h6>
                <hr class="border-success my-1 opacity-50">
            </div>
            <div class="d-flex flex-wrap gap-3 justify-content-start w-100 segment-en-tiempo">`;
            
        let tamColumnaATiempo = calcularTamanoColumna(viajesATiempo.length);
        for (let i = 0; i < viajesATiempo.length; i += tamColumnaATiempo) {
            let bloque = viajesATiempo.slice(i, i + tamColumnaATiempo);
            hViaj += `<div style="flex: 1 1 380px; min-width: 320px; max-width: 460px; margin-bottom: 15px;">`;
            
            for (let j = 0; j < bloque.length; j++) {
                let v = bloque[j];
                let colorHex = asignarColor(v.v, mapaColoresUnico);
                let tiempoVisible = formatearTiempo(v.t);
                let porcentajeAncho = (v.t / maxT) * 100;

                hViaj += `
                    <div class="mb-2 p-1 border rounded" style="font-size: 0.82rem;">
                        <div class="row align-items-center gx-1">
                            <div class="col-8">
                                <div class="d-flex justify-content-between small fw-bold mb-1 text-dark">
                                    <span class="text-truncate me-1" style="max-width: 72%;">[${v.f}] V. ${v.n} - ${v.v}</span>
                                    <span class="text-nowrap text-muted">${tiempoVisible}</span>
                                </div>
                                <div class="progress" style="height: 14px;">
                                    <div class="progress-bar" role="progressbar" style="width: ${porcentajeAncho}%; background-color: ${colorHex};"></div>
                                </div>
                            </div>
                            <div class="col-4 text-end border-start border-2 border-dark-subtle ps-1" style="line-height: 1.1;">
                                <span class="text-dark fw-bold" style="font-size:0.75rem;">Transcurso:</span><br>
                                <span class="badge bg-light text-dark border px-1" style="font-size:0.72rem;">${v.hC}</span> a 
                                <span class="badge bg-dark text-white px-1" style="font-size:0.72rem;">${v.hI}</span>
                            </div>
                        </div>
                    </div>`;
            }
            hViaj += `</div>`;
        }
        hViaj += `</div>`;
    }

    let contenedorChart = document.getElementById("chartViajes");
    if(contenedorChart) {
        contenedorChart.className = "d-flex flex-wrap align-items-start justify-content-start";
        contenedorChart.innerHTML = hViaj;
    }

    // 5. Construcción de Reporte de Texto para WhatsApp
    let txtRep = `REPORTE DE PRODUCCIÓN - FECHA: ${fechaReporte}\n===============================================\n\n`;
    for (let proc in arbol) {
        if (arbol.hasOwnProperty(proc)) {
            txtRep += `■ ${proc}\n`;
            for (let vD in arbol[proc]) {
                if (arbol[proc].hasOwnProperty(vD)) {
                    txtRep += `    └── ${vD}\n`;
                    for (let fun in arbol[proc][vD]) {
                        if (arbol[proc][vD].hasOwnProperty(fun)) {
                            txtRep += `        └── ${fun}\n`;
                            for (let cal in arbol[proc][vD][fun]) {
                                if (arbol[proc][vD][fun].hasOwnProperty(cal)) {
                                    let item = arbol[proc][vD][fun][cal];
                                    
                                    let textoCantidades = "";
                                    if (item.cj > 0 && item.jb > 0) {
                                        textoCantidades = `${item.cj} Caja(s) y ${item.jb} Jaba(s)`;
                                    } else if (item.jb > 0) {
                                        textoCantidades = `${item.jb} Jaba(s)`;
                                    } else {
                                        textoCantidades = `${item.cj} Caja(s)`;
                                    }

                                    txtRep += `            ├── ${cal} -> ${textoCantidades} | ${item.kg.toLocaleString("en-US", { minimumFractionDigits: 2 })} Kg\n`;
                                }
                            }
                        }
                    }
                }
            }
        }
    }
    
    txtRep += `\n===============================================\nRESUMEN GENERAL:\n`;
    txtRep += `• TOTAL CAJAS EMPACADAS: ${tCaj.toLocaleString("en-US")} Caja(s)\n`;
    txtRep += `• TOTAL JABAS DETECTADAS: ${tJab.toLocaleString("en-US")} Jaba(s)\n`; 
    txtRep += `• TOTAL PESO NETO:       ${tPeso.toLocaleString("en-US", { minimumFractionDigits: 2 })} Kg\n\n`;
    
    txtRep += `TIEMPO PROMEDIO DE VIAJE:\n`;
    txtRep += `• GENERAL: ${formatearTiempo(tiempoPromedio)} Promedio\n`;

    for (let f in acumuladorTiemposFundo) {
        if (acumuladorTiemposFundo.hasOwnProperty(f)) {
            let datosFundo = acumuladorTiemposFundo[f];
            let promedioFundo = datosFundo.sumaMinutos / datosFundo.totalViajes;
            txtRep += `• ${f}: ${formatearTiempo(promedioFundo)} Promedio\n`;
        }
    }

    if(document.getElementById("textoReporteWhatsApp")) {
        document.getElementById("textoReporteWhatsApp").innerText = txtRep;
    }

    // Guardar la fecha del reporte globalmente en la ventana para ser leída por la función de captura
    window.fechaUltimoProceso = fechaReporte;

    // Mostrar la fecha capturada en el panel (junto al título "REPORTE LOGÍSTICO")
    if (document.getElementById("fechaCaptura")) {
        document.getElementById("fechaCaptura").innerText = fechaReporte || "--/--/----";
    }

    document.getElementById("dashboardResult").classList.remove("d-none");
}

// --- FUNCIÓN DE CAPTURA CON FECHA AUTOMÁTICA (con fallback de seguridad) ---
function exportarDashboardCompleto() {
    let original = document.getElementById("dashboardCompletoCaptura");
    if (!original) return;

    let clon = original.cloneNode(true);

    // --- AUTOMATIZACIÓN DE FECHA ---
    // Buscamos el elemento del título y le asignamos la fecha que ya procesaste
    let elFecha = clon.querySelector("#fechaCaptura");
    if (elFecha) {
        elFecha.innerText = window.fechaUltimoProceso || new Date().toLocaleDateString("es-PE");
    }
    // -------------------------------

    // Ajustes de estilo para la captura (que sea estática, no scrollable)
    clon.style.width = "1100px"; 
    clon.style.backgroundColor = "#f8f9fa";
    clon.style.position = "absolute";
    clon.style.top = "-9999px";
    
    // Eliminamos el overflow del scroll para que se vea todo hacia abajo
    let scrollables = clon.querySelectorAll("#chartViajes");
    scrollables.forEach(el => {
        el.style.overflow = "visible";
        el.style.display = "flex";
        el.style.flexWrap = "wrap";
    });

    document.body.appendChild(clon);

    html2canvas(clon, {
        scale: 2,
        useCORS: true,
        logging: false,
        windowWidth: 1200 
    }).then(canvas => {
        let link = document.createElement("a");
        // Nombre del archivo basado en la fecha procesada
        let fechaNombre = (window.fechaUltimoProceso || "Reporte").replace(/\//g, "-");
        link.download = `Reporte_Logistico_${fechaNombre}.jpg`;
        link.href = canvas.toDataURL("image/jpeg", 0.95);
        link.click();
        document.body.removeChild(clon);
    });
}