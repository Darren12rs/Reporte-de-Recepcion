function limpiar(t) {
    return t ? t.trim().toLowerCase() : "";
}

function num(t) {
    if (!t || t.includes("#")) return 0;
    let n = parseFloat(t.trim().replace(/,/g, "."));
    return isNaN(n) ? 0 : n;
}

// Convierte minutos a formato legible de Horas y Minutos
function formatearTiempo(minutosTotales) {
    let mins = Math.round(minutosTotales);
    if (mins < 60) {
        return `${mins} min`;
    }
    let horas = Math.floor(mins / 60);
    let minsRestantes = mins % 60;
    return minsRestantes > 0 ? `${horas} h ${minsRestantes} min` : `${horas} h`;
}

const paleta = [
    "#3b82f6",
    "#10b981",
    "#f59e0b",
    "#8b5cf6",
    "#ec4899",
    "#14b8a6",
    "#f97316",
    "#06b6d4",
    "#a855f7",
    "#6366f1",
    "#22c55e",
    "#eab308",
    "#38bdf8",
    "#a78bfa",
    "#f472b6",
    "#2dd4bf",
    "#fb923c",
    "#22d3ee",
    "#c084fc",
    "#818cf8"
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
        .catch((err) => {
            alert("No se pudo copiar automáticamente, por favor selecciónalo manualmente.");
        });
}

function limpiarPanel() {
    document.getElementById("excelData").value = "";
    document.getElementById("dashboardResult").classList.add("d-none");
}

function procesarTextoExcel() {
    let textoCrudo = document.getElementById("excelData").value;
    if (!textoCrudo.trim()) return alert("Por favor, pega los datos primero.");

    let lineasCrudas = textoCrudo.split("\n").filter((l) => l.trim() !== "");
    if (lineasCrudas.length < 2) return alert("Pega los encabezados y las filas.");

    let cabs = lineasCrudas[0].split("\t").map((c) => limpiar(c));

    let idxFun = cabs.findIndex((c) => c === "fundo");
    let idxVar = cabs.findIndex((c) => c === "variedad detalle" || c === "variedad");
    let idxPro = cabs.findIndex((c) => c === "proceso");
    let idxCal = cabs.findIndex((c) => c === "calibre");
    let idxCaj = cabs.findIndex((c) => c === "cajas");
    let idxPeso = cabs.findIndex((c) => c === "peso neto");
    let idxTie = cabs.findIndex((c) => c === "tiempo");
    let idxVia = cabs.findIndex((c) => c === "viaje");

    let idxCampoHora = cabs.findIndex((c) => c === "hora de campo" || c === "campo");
    let idxInicioHora = cabs.findIndex((c) => c === "inicio");

    // 🔍 NUEVO: Buscar columna de observaciones para la confirmación de retrasos nativos
    let idxObs = cabs.findIndex((c) => c === "observaciones" || c === "observacion");

    // Fallbacks basados en el orden real de tu tabla mapeada
    if (idxFun === -1) idxFun = 6;
    if (idxVar === -1) idxVar = 7;
    if (idxPro === -1) idxPro = 8;
    if (idxCal === -1) idxCal = 9;
    if (idxCaj === -1) idxCaj = 14;
    if (idxPeso === -1) idxPeso = 18;
    if (idxTie === -1) idxTie = 23;
    if (idxVia === -1) idxVia = 27;

    if (idxCampoHora === -1) idxCampoHora = 21;
    if (idxInicioHora === -1) idxInicioHora = 25;
    if (idxObs === -1) idxObs = 24; // Mapeo por orden estimado de la columna OBSERVACIONES

    let tPeso = 0,
        tCaj = 0,
        contV = 0;
    let mapV = {},
        listV = [],
        arbol = {};

    for (let i = 1; i < lineasCrudas.length; i++) {
        let c = lineasCrudas[i].split("\t");
        if (c.length < 15) continue;

        let fundo = c[idxFun] ? c[idxFun].trim().toUpperCase() : "GENERAL";
        let variedad = c[idxVar] ? c[idxVar].trim().toUpperCase() : "SEKOYA POP";
        let proceso = c[idxPro] ? c[idxPro].trim().toUpperCase() : "BULK";
        let calibre = c[idxCal] ? c[idxCal].trim().toUpperCase() : "16MM+";
        let cajas = parseInt(num(c[idxCaj])) || 0;
        let pesoNeto = num(c[idxPeso]);
        let minutosViaje = parseInt(num(c[idxTie])) || 0;
        let nViaje = c[idxVia] && c[idxVia].trim() !== "" ? c[idxVia].trim() : i;

        let horaCampo = c[idxCampoHora] && c[idxCampoHora].trim() !== "" ? c[idxCampoHora].trim() : "--:--";
        let horaInicio = c[idxInicioHora] && c[idxInicioHora].trim() !== "" ? c[idxInicioHora].trim() : "--:--";

        // Capturar el string de observaciones de Excel
        let obsTexto = c[idxObs] ? c[idxObs].trim().toUpperCase() : "";

        if (!fundo || fundo === "0" || fundo.includes("#")) fundo = "GENERAL";
        if (!variedad || variedad === "0" || variedad.includes("#")) variedad = "SEKOYA POP";
        if (!proceso || proceso.includes("#")) proceso = "BULK";
        if (!calibre || calibre === "0" || calibre.includes("#")) calibre = "16MM+";

        tPeso += pesoNeto;
        tCaj += cajas;
        mapV[variedad] = (mapV[variedad] || 0) + pesoNeto;

        if (minutosViaje > 0) {
            contV++;
            listV.push({
                n: nViaje,
                t: minutosViaje,
                f: fundo,
                v: variedad,
                hC: horaCampo,
                hI: horaInicio,
                obs: obsTexto // Guardar observación del Excel
            });
        }

        if (!arbol[proceso]) arbol[proceso] = {};
        if (!arbol[proceso][variedad]) arbol[proceso][variedad] = {};
        if (!arbol[proceso][variedad][fundo]) arbol[proceso][variedad][fundo] = {};
        if (!arbol[proceso][variedad][fundo][calibre]) arbol[proceso][variedad][fundo][calibre] = { cj: 0, kg: 0 };

        arbol[proceso][variedad][fundo][calibre].cj += cajas;
        arbol[proceso][variedad][fundo][calibre].kg += pesoNeto;
    }

    let sumMin = listV.reduce((acc, curr) => acc + curr.t, 0);
    let tiempoPromedio = contV > 0 ? sumMin / contV : 0;

    document.getElementById("kpiPeso").innerText =
        tPeso.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " Kg";
    document.getElementById("kpiCajas").innerText = tCaj.toLocaleString("en-US") + " Caja(s)";
    document.getElementById("kpiTiempo").innerText = formatearTiempo(tiempoPromedio);

    let mapaColoresUnico = {};

    document.getElementById("chartVariedades").innerHTML = "";
    let maxK = Math.max(...Object.values(mapV), 1);
    for (let v in mapV) {
        let colorHex = asignarColor(v, mapaColoresUnico);
        document.getElementById("chartVariedades").innerHTML += `
            <div class="mb-3">
                <div class="d-flex justify-content-between small fw-bold mb-1 text-dark">
                    <span>${v}</span>
                    <span>${mapV[v].toLocaleString("en-US", { minimumFractionDigits: 2 })} Kg</span>
                </div>
                <div class="progress" style="height: 20px;">
                    <div class="progress-bar" role="progressbar" style="width: ${(mapV[v] / maxK) * 100}%; background-color: ${colorHex};"></div>
                </div>
            </div>`;
    }

    listV.sort((a, b) => b.t - a.t);
    let maxT = Math.max(...listV.map((v) => v.t), 1);
    let hViaj = "";
    listV.forEach((v) => {
        let colorHex = asignarColor(v.v, mapaColoresUnico);

        // 🛠️ VALIDACIÓN DIRECTA: Si las observaciones traen la palabra RETRASO se activa la alerta crítica
        let esCritico =
            v.obs.includes("RETRASO") ||
            (v.obs.includes("DENTRO DEL TIEMPO") === false &&
                v.obs.includes("A TIEMPO") === false &&
                v.obs.includes("RETRASADO"));

        // Doble verificación: Si explícitamente dice DENTRO DEL TIEMPO, se fuerza a falso
        if (v.obs.includes("DENTRO DEL TIEMPO")) {
            esCritico = false;
        }

        let claseContenedor = esCritico ? "alerta-critica-bg p-2 mb-3 border border-danger rounded" : "mb-3 p-1";
        let textoAlerta = esCritico ? " 🚨 RETRASO" : "";
        let tiempoVisible = formatearTiempo(v.t);

        let clasesProgressBar = "progress-bar";
        let estiloBarra = "";

        if (esCritico) {
            clasesProgressBar += " bg-danger progress-bar-striped progress-bar-animated";
        } else {
            estiloBarra = `background-color: ${colorHex};`;
        }

        hViaj += `
            <div class="${claseContenedor}">
                <div class="row align-items-center gx-2">
                    <div class="col-9">
                        <div class="d-flex justify-content-between small fw-bold mb-1 text-dark">
                            <span class="text-truncate me-1" style="max-width: 70%;">[${v.f}] V. ${v.n} - ${v.v}${textoAlerta}</span>
                            <span class="text-nowrap text-muted">${tiempoVisible}</span>
                        </div>
                        <div class="progress" style="height: 18px;">
                            <div class="${clasesProgressBar}" role="progressbar" style="width: ${(v.t / maxT) * 100}%; ${estiloBarra}"></div>
                        </div>
                    </div>
                    <div class="col-3 text-end border-start border-2 border-dark-subtle ps-2">
                        <div class="small fw-semibold text-secondary" style="font-size: 1.2rem; line-height: 1.2;">
                            <div class="text-dark fw-bold mb-1">Transcurso:</div>
                            <span class="badge bg-light text-dark border px-1">${v.hC}</span> a 
                            <span class="badge bg-dark text-white px-1">${v.hI}</span>
                        </div>
                    </div>
                </div>
            </div>`;
    });
    document.getElementById("chartViajes").innerHTML = hViaj;

    let txtRep = `REPORTE DE PRODUCCIÓN - FECHA: 22/06/2026\n===============================================\n\n`;
    for (let proc in arbol) {
        txtRep += `■ ${proc}\n`;
        for (let vD in arbol[proc]) {
            txtRep += `  └── ${vD}\n`;
            for (let fun in arbol[proc][vD]) {
                txtRep += `      └── ${fun}\n`;
                for (let cal in arbol[proc][vD][fun]) {
                    let item = arbol[proc][vD][fun][cal];
                    txtRep += `          ├── ${cal} -> ${item.cj} Caja(s) | ${item.kg.toLocaleString("en-US", { minimumFractionDigits: 2 })} Kg\n`;
                }
            }
        }
    }

    txtRep += `\n===============================================\nRESUMEN GENERAL:\n• TOTAL CAJAS EMPACADAS: ${tCaj.toLocaleString("en-US")} Caja(s)\n• TOTAL PESO NETO:       ${tPeso.toLocaleString("en-US", { minimumFractionDigits: 2 })} Kg\n• TIEMPO PROMEDIO VIAJE: ${formatearTiempo(tiempoPromedio)} Promedio\n`;

    document.getElementById("textoReporteWhatsApp").innerText = txtRep;
    document.getElementById("dashboardResult").classList.remove("d-none");
}

function exportarGraficoViajes() {
    if (typeof html2canvas === "undefined") {
        alert("⚠️ Error: La librería html2canvas no se ha cargado. Verifica tu archivo index.html.");
        return;
    }

    const contenedor = document.getElementById("chartViajes");
    if (!contenedor) {
        alert("⚠️ Error: No se encontró el contenedor #chartViajes.");
        return;
    }

    const originalMaxHeight = contenedor.style.maxHeight;
    const originalOverflowY = contenedor.style.overflowY;

    contenedor.style.maxHeight = "none";
    contenedor.style.overflowY = "visible";
    contenedor.classList.remove("scroll-chart");

    html2canvas(contenedor, {
        backgroundColor: "#ffffff",
        scale: 2,
        logging: false,
        useCORS: false,
        allowTaint: true
    })
        .then((canvas) => {
            contenedor.style.maxHeight = originalMaxHeight;
            contenedor.style.overflowY = originalOverflowY;
            contenedor.classList.add("scroll-chart");

            try {
                const link = document.createElement("a");
                link.download = `Alerta_Tiempos_Viaje_${new Date().toISOString().slice(0, 10)}.png`;
                link.href = canvas.toDataURL("image/png");
                link.click();
                alert("📸 ¡Captura generada! La imagen se descargó automáticamente.");
            } catch (err) {
                alert("⚠️ Error al descargar la imagen: " + err.message);
            }
        })
        .catch((err) => {
            contenedor.style.maxHeight = originalMaxHeight;
            contenedor.style.overflowY = originalOverflowY;
            contenedor.classList.add("scroll-chart");
            alert("⚠️ Error interno de html2canvas: " + err.message);
        });
}
