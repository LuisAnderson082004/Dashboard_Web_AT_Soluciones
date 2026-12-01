(function () {
  "use strict";

  const { deepClone, parseExcelBuffer, exportScenarioExcel } = window.AT_EXCEL_IO;

  const MODULES = [
    { id: "mod1", step: 1, act: 1, title: "1. Empresa, Mapa del Perú y 6 Brechas" },
    { id: "mod2", step: 2, act: 1, title: "2. Radiografía Financiera y Alerta 2026" },
    { id: "mod3", step: 3, act: 1, title: "3. Entorno Estratégico, Canvas y MPC" },
    { id: "mod4", step: 4, act: 1, title: "4. Auditoría de Procesos y Control COSO" },
    { id: "mod5", step: 5, act: 2, title: "5. Plan Estratégico: FODA, CAME (24) y BSC" },
    { id: "mod6", step: 6, act: 2, title: "6. Órganos de Gobierno, Familia y Talento" },
    { id: "mod7", step: 7, act: 2, title: "7. Gestión de Riesgos: COSO ERM, 31 SMV e ISO" },
    { id: "mod8", step: 8, act: 3, title: "8. Sala de Decisiones (Antes vs. Después) y Cierre" },
  ];

  const FRONT_RECS = [
    "Sustituir 15% de fianzas HIDRANDINA por líneas bancarias BBVA/Scotiabank, digitalizar sus 21 fondos fijos (S/ 339.0k) e instalar GPS.",
    "Homologar talleres locales en selva alta (La Convención) e incorporar tarjetas prepago de diésel con control de odómetro.",
    "Centralizar control contable en sede Cusco bajo Contador Externo NIIF y regularizar el domicilio fiscal SUNAT/EE.FF.",
    "Controlar el rendimiento de flota en corredor Vilcanota (32/22 km/gal) y negociar fianzas bancarias para liberar S/ 162.4k.",
  ];

  const EXPANSION_ZONES = {
    enosa: {
      titulo: "Expansión Norte · Piura y Tumbes (ENOSA)",
      cliente: "Electronoroeste S.A. (Grupo Distriluz)",
      meta: "Aporte proyectado hacia 25% de ventas fuera de HIDRANDINA al 2027",
      ventaja: "Sinergia logística inmediata con las bases operativas de Cajamarca y La Libertad.",
      rec: "Presentar oferta técnica acreditando ISO 9001:2015, ROE 21.98% y flota 4x4 con GPS.",
    },
    seal: {
      titulo: "Expansión Sur · Arequipa (SEAL)",
      cliente: "Sociedad Eléctrica del Sur Oeste S.A.",
      meta: "Diversificación fuera de Distriluz en concesión urbana y altoandina",
      ventaja: "Proximidad operativa desde Cusco y respaldo patrimonial de S/ 7.39M.",
      rec: "Postular con EE.FF. auditados bajo NIIF y líneas bancarias de Carta Fianza.",
    },
    else: {
      titulo: "Expansión Sur Andino · Puno y Apurímac (Electro Sur Este)",
      cliente: "Electro Sur Este S.A.A. y corredor minero",
      meta: "Crecimiento natural desde Cusco, Urubamba y Quillabamba",
      ventaja: "17 años de experiencia comprobada en mantenimiento eléctrico de sierra y selva.",
      rec: "Acreditar cumplimiento SMV >= 70%, RIT/RISST eléctrico y 0 deudas coactivas SUNAT.",
    },
  };

  const BSC_LINKS = {
    I1: ["H1", "P1", "P2", "M1", "F1", "F2"],
    H1: ["I1", "P1", "P2", "M1", "F1"],
    P1: ["I1", "H1", "F1", "F2"],
    P2: ["I1", "H1", "M1", "F1"],
    M1: ["I1", "P2", "F1", "F2"],
    F1: ["M1", "P1", "P2", "H1", "I1"],
    F2: ["M1", "P1", "I1"],
  };

  const MACRO_META = {
    est: {
      flow: "FL3",
      desc: "Alineación estratégica del Directorio (33.33% indep.), gestión ERM 5x5 e ISO 9001:2015. Mitiga las brechas B1, B2 y B3.",
    },
    mis: {
      flow: "FL1",
      desc: "Cadena de valor operativa en 4 frentes: licitaciones, 40 unidades, ejecución SLA y valorización. Riesgos clave: R1, R2 y R3.",
    },
    sop: {
      flow: "FL2",
      desc: "Soporte en 22 fondos fijos (S/ 349.4k), diésel, contabilidad NIIF independiente y planilla PLAME. Riesgos clave: R4 a R9.",
    },
  };

  const STATE = {
    activeView: "mod1",
    cuadre: 0,
    baseData: deepClone(window.AT_DEFAULT_DATA),
    data: deepClone(window.AT_DEFAULT_DATA),
    ui: {
      mapLayer: "activos",
      mapZoomCusco: false,
      mapFrontIdx: 0,
      mapExpId: null,
      canvasIdx: 3,
      kpiFilter: "Todos",
      fcMode: "foda",
      cameAxis: "Todos",
      cameQuery: "",
      macroTier: "mis",
      flowId: "FL1",
      flowTag: "R1",
      cosoFilter: "Todos",
      cosoHighlight: "",
      bscCode: "I1",
      orgMode: "propuesto",
      cosoCubeIdx: 0,
      ermMode: "inherente",
      ermSelectedId: "R-ES-01",
      planSmvFilter: "Todos",
      masterScenario: "base",
      closeTab: "recs",
      recFilter: "Todas",
      subsim: "comm",
    },
    sim: {
      fianzaPct: 0,
      detraccPct: 0,
      comisionBco: 2.25,
      selectedFianzas: { CF_LIBERTAD: true, CF_CAJAMARCA: true, CF_VILCANOTA: true, CF_CONVENCION: true },
      diesel: 16.5,
      rendCam: 30,
      rendGru: 20,
      pctAlq: 50,
      proyectos: 4,
      show2019: false,
      show2024: true,
      show2025: true,
      show2026: true,
      divPct: 10,
      nuevosContratosM: 0,
    },
  };

  const CHARTS = {};

  const fmtSoles = (n) => "S/ " + Number(n || 0).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const fmtSoles0 = (n) => "S/ " + Math.round(n || 0).toLocaleString("en-US");
  const fmtM = (n) => "S/ " + (Number(n || 0) / 1e6).toFixed(2) + "M";
  const fmtK = (n) => "S/ " + (Number(n || 0) / 1e3).toFixed(1) + "k";
  const fmtPct = (ratio) => (Number(ratio || 0) * 100).toFixed(2) + "%";
  const fmtSignPct = (ratio) => (ratio >= 0 ? "+" : "") + (Number(ratio || 0) * 100).toFixed(2) + "%";

  function $(id) { return document.getElementById(id); }

  function showToast(title, message, type = "info") {
    const c = $("toastContainer");
    const el = document.createElement("div");
    el.className = "toast " + type;
    el.innerHTML = `<strong>${title}</strong><span>${message}</span>`;
    c.appendChild(el);
    setTimeout(() => {
      el.style.opacity = "0";
      el.style.transition = "opacity 0.25s";
      setTimeout(() => el.remove(), 260);
    }, 4200);
  }

  function openImageModal(title, subtitle, imgSrc) {
    $("modalTitle").textContent = title;
    $("modalSubtitle").textContent = subtitle;
    const body = $("modalBody");
    body.classList.remove("modal-table-mode");
    body.innerHTML = `<img src="${imgSrc}" alt="${title}" />`;
    $("detailModal").classList.add("visible");
    $("detailModal").setAttribute("aria-hidden", "false");
  }

  function openHtmlModal(title, subtitle, htmlContent) {
    $("modalTitle").textContent = title;
    $("modalSubtitle").textContent = subtitle;
    const body = $("modalBody");
    body.classList.add("modal-table-mode");
    body.innerHTML = htmlContent;
    $("detailModal").classList.add("visible");
    $("detailModal").setAttribute("aria-hidden", "false");
  }

  function closeModal() {
    $("detailModal").classList.remove("visible");
    $("detailModal").setAttribute("aria-hidden", "true");
  }

  function openReferenceTable(key) {
    const d = STATE.data;
    if (key === "socios") {
      const rows = d.socios.map((s) => `
        <tr>
          <td><strong>${s.nombre}</strong></td>
          <td class="num">${s.dni}</td>
          <td>${s.desde}</td>
          <td class="num"><strong>${s.pct.toFixed(2)}%</strong></td>
          <td class="num">${fmtSoles(s.capital)}</td>
          <td>${s.rol}</td>
          <td><span class="badge ${s.alerta ? "danger" : "neutral"}">${s.alerta ? "Riesgo BGC" : "Minoritario"}</span></td>
        </tr>
      `).join("");
      openHtmlModal("Composición Societaria Familia Ayti Ttito", "Capital Social Pagado: S/ 2,277,080.00 (Ley N.° 26887)", `
        <div class="table-wrap"><table class="exec-table">
          <thead><tr><th>Socio</th><th>DNI</th><th>Desde</th><th class="num">Part.</th><th class="num">Capital (S/)</th><th>Rol y Condición BGC</th><th>Estado</th></tr></thead>
          <tbody>${rows}<tr style="background:#F1F5F9; font-weight:800;"><td colspan="3">TOTAL (4 SOCIOS)</td><td class="num">100.00%</td><td class="num">${fmtSoles(d.eeff.capital_social)}</td><td colspan="2">100% Propiedad Familiar</td></tr></tbody>
        </table></div>
      `);
    } else if (key === "eeff") {
      const e = d.eeff;
      openHtmlModal("Estados Financieros Intermedios al 31/10/2025", "Cuadre de Balance: S/ 0.00 · Fuente: EE.FF. AT Soluciones S.R.L.", `
        <div class="grid-2">
          <div>
            <h4 style="margin:0 0 8px; color:#0F2547;">Balance General (S/)</h4>
            <table class="exec-table compact-table">
              <thead><tr><th>Rubro</th><th class="num">Importe (S/)</th></tr></thead>
              <tbody>
                <tr><td>Caja y Bancos (Nota 01)</td><td class="num">${fmtSoles(e.caja_bancos)}</td></tr>
                <tr><td>CxC Comerciales</td><td class="num">${fmtSoles(e.cxc)}</td></tr>
                <tr><td><strong>Total Activo Corriente</strong></td><td class="num"><strong>${fmtSoles(e.activo_cte)}</strong></td></tr>
                <tr><td>Arrendamiento Financiero (Nota 02)</td><td class="num">${fmtSoles(e.leasing_nota02)}</td></tr>
                <tr><td>IME Propio (Nota 03)</td><td class="num">${fmtSoles(e.ime_nota03)}</td></tr>
                <tr><td>Depreciación Acumulada (Nota 04)</td><td class="num">${fmtSoles(e.deprec_nota04)}</td></tr>
                <tr><td>Otros Activos No Corrientes</td><td class="num">${fmtSoles(e.otros_act_no_cte)}</td></tr>
                <tr style="background:#EFF6FF; font-weight:800;"><td>TOTAL ACTIVO</td><td class="num">${fmtSoles(e.total_activo)}</td></tr>
                <tr><td>Pasivo Corriente</td><td class="num">${fmtSoles(e.pasivo_cte)}</td></tr>
                <tr><td>Pasivo No Corriente</td><td class="num">${fmtSoles(e.pasivo_no_cte)}</td></tr>
                <tr><td><strong>Total Pasivo</strong></td><td class="num"><strong>${fmtSoles(e.total_pasivo)}</strong></td></tr>
                <tr><td>Capital Social</td><td class="num">${fmtSoles(e.capital_social)}</td></tr>
                <tr><td>Resultados Acumulados + Periodo</td><td class="num">${fmtSoles(e.resultados_acum + e.resultado_periodo)}</td></tr>
                <tr style="background:#DCFCE7; font-weight:800;"><td>TOTAL PASIVO + PATRIMONIO</td><td class="num">${fmtSoles(e.total_pasivo + e.total_patrimonio)}</td></tr>
              </tbody>
            </table>
          </div>
          <div>
            <h4 style="margin:0 0 8px; color:#0F2547;">Estado de Resultados al 31/10/2025 (S/)</h4>
            <table class="exec-table compact-table">
              <thead><tr><th>Concepto</th><th class="num">Importe (S/)</th><th class="num">% Ventas</th></tr></thead>
              <tbody>
                <tr><td><strong>Ventas Netas</strong></td><td class="num"><strong>${fmtSoles(e.ventas_netas)}</strong></td><td class="num">100.00%</td></tr>
                <tr><td>(-) Costo de Servicios</td><td class="num">${fmtSoles(e.costo_servicios)}</td><td class="num">${((e.costo_servicios / e.ventas_netas) * 100).toFixed(2)}%</td></tr>
                <tr><td><strong>Resultado Bruto</strong></td><td class="num"><strong>${fmtSoles(e.resultado_bruto)}</strong></td><td class="num">${((e.resultado_bruto / e.ventas_netas) * 100).toFixed(2)}%</td></tr>
                <tr><td>(-) Gastos Administrativos</td><td class="num">${fmtSoles(e.gastos_adm)}</td><td class="num">${((e.gastos_adm / e.ventas_netas) * 100).toFixed(2)}%</td></tr>
                <tr><td><strong>Resultado Operativo</strong></td><td class="num"><strong>${fmtSoles(e.resultado_oper)}</strong></td><td class="num">${((e.resultado_oper / e.ventas_netas) * 100).toFixed(2)}%</td></tr>
                <tr><td>(-) Gastos Financieros</td><td class="num">${fmtSoles(e.gastos_fin)}</td><td class="num">${((e.gastos_fin / e.ventas_netas) * 100).toFixed(2)}%</td></tr>
                <tr style="background:#DCFCE7; font-weight:800;"><td>Utilidad Antes de Impuestos (UAI)</td><td class="num">${fmtSoles(e.uai)}</td><td class="num">${((e.uai / e.ventas_netas) * 100).toFixed(2)}%</td></tr>
              </tbody>
            </table>
          </div>
        </div>
      `);
    } else if (key === "leasing") {
      const totL = d.leasing_lotes.reduce((a, x) => a + x.importe, 0);
      const totU = d.leasing_lotes.reduce((a, x) => a + x.unidades, 0);
      const rows = d.leasing_lotes.map((l) => `
        <tr><td class="num">${l.cuenta}</td><td><strong>${l.descripcion}</strong></td><td class="num">${l.unidades}</td><td class="num">${fmtSoles(l.importe)}</td><td class="num">${((l.importe / totL) * 100).toFixed(2)}%</td></tr>
      `).join("");
      openHtmlModal("Flota en Arrendamiento Financiero (Nota 02 · Cuenta 3224)", "33 unidades vehiculares operativas por S/ 2,713,581.96", `
        <div class="table-wrap"><table class="exec-table">
          <thead><tr><th>Cuenta</th><th>Lote Vehicular</th><th class="num">Unidades</th><th class="num">Importe (S/)</th><th class="num">%</th></tr></thead>
          <tbody>${rows}<tr style="background:#F1F5F9; font-weight:800;"><td>3224</td><td>TOTAL LEASING NOTA 02</td><td class="num">${totU}</td><td class="num">${fmtSoles(totL)}</td><td class="num">100.00%</td></tr></tbody>
        </table></div>
      `);
    } else if (key === "valores") {
      openHtmlModal("5 Valores Corporativos de AT Soluciones S.R.L.", "Base cultural para el Código de Ética y Canal de Denuncias", `
        <div class="grid-2">${d.estrategia.valores.map((v, i) => `<div class="mini-feature"><strong>${i + 1}. ${v.nombre}</strong><p>${v.detalle}</p></div>`).join("")}</div>
      `);
    } else if (key === "efiefi") {
      const rEfe = d.efe_list.map((x) => `<tr><td><span class="badge ${x.codigo.startsWith("O") ? "ok" : "danger"}">${x.codigo}</span></td><td>${x.factor}</td><td class="num">${x.peso.toFixed(2)}</td><td class="num">${x.cal}</td><td class="num"><strong>${(x.peso * x.cal).toFixed(2)}</strong></td></tr>`).join("");
      const rEfi = d.efi_list.map((x) => `<tr><td><span class="badge ${x.codigo.startsWith("F") ? "ok" : "danger"}">${x.codigo}</span></td><td>${x.factor}</td><td class="num">${x.peso.toFixed(2)}</td><td class="num">${x.cal}</td><td class="num"><strong>${(x.peso * x.cal).toFixed(2)}</strong></td></tr>`).join("");
      openHtmlModal("Matrices Cuantitativas EFE (2.11) y EFI (2.28)", "24 factores estratégicos (O1-O6, A1-A6, F1-F6 y D1-D6)", `
        <div class="grid-2">
          <div><h4 style="margin:0 0 8px; color:#0F2547;">Matriz EFE (Total: 2.11)</h4><table class="exec-table compact-table"><thead><tr><th>Cód.</th><th>Factor Externo</th><th class="num">Peso</th><th class="num">Cal.</th><th class="num">Pond.</th></tr></thead><tbody>${rEfe}</tbody></table></div>
          <div><h4 style="margin:0 0 8px; color:#0F2547;">Matriz EFI (Total: 2.28)</h4><table class="exec-table compact-table"><thead><tr><th>Cód.</th><th>Factor Interno</th><th class="num">Peso</th><th class="num">Cal.</th><th class="num">Pond.</th></tr></thead><tbody>${rEfi}</tbody></table></div>
        </div>
      `);
    } else if (key === "mpc") {
      const bAt = d.mpc.reduce((a, m) => a + m.peso * m.at, 0);
      const bCo = d.mpc.reduce((a, m) => a + m.peso * m.cobra, 0);
      const bEl = d.mpc.reduce((a, m) => a + m.peso * m.elecnor, 0);
      const rows = d.mpc.map((m) => `<tr><td><strong>${m.factor}</strong></td><td class="num">${m.peso.toFixed(2)}</td><td class="num">${m.at}</td><td class="num"><strong>${(m.peso * m.at).toFixed(2)}</strong></td><td class="num">${m.cobra}</td><td class="num">${(m.peso * m.cobra).toFixed(2)}</td><td class="num">${m.elecnor}</td><td class="num">${(m.peso * m.elecnor).toFixed(2)}</td></tr>`).join("");
      openHtmlModal("Matriz de Perfil Competitivo (MPC · Escala 1 a 5)", "AT Soluciones S.R.L. vs. Cobra Perú S.A. y Elecnor Perú S.A.C.", `
        <div class="table-wrap"><table class="exec-table">
          <thead><tr><th>Factor Clave</th><th class="num">Peso</th><th class="num">AT</th><th class="num">AT Pond.</th><th class="num">Cobra</th><th class="num">Cobra Pond.</th><th class="num">Elecnor</th><th class="num">Elecnor Pond.</th></tr></thead>
          <tbody>${rows}<tr style="background:#F1F5F9; font-weight:800;"><td>TOTAL PONDERADO</td><td class="num">1.00</td><td class="num">-</td><td class="num">${bAt.toFixed(2)}</td><td class="num">-</td><td class="num">${bCo.toFixed(2)}</td><td class="num">-</td><td class="num">${bEl.toFixed(2)}</td></tr></tbody>
        </table></div>
        <div class="modal-note">Nota: Calificaciones cualitativas comparativas basadas en posicionamiento público de mercado (sin estimar cifras financieras privadas de terceros).</div>
      `);
    } else if (key === "bsc") {
      const rows = d.bsc.map((b) => `<tr><td><strong>${b.perspectiva}</strong></td><td><span class="badge info">${b.codigo}</span></td><td>${b.objetivo}</td><td>${b.encargado}</td><td>${b.plan}</td><td>${b.kpi}</td><td>${b.responsable}</td><td>2026-2030</td></tr>`).join("");
      openHtmlModal("Balanced Scorecard Completo (5 Perspectivas · 8 Columnas)", "Articulación de metas estratégicas 2026-2030", `
        <div class="table-wrap"><table class="exec-table compact-table">
          <thead><tr><th>Perspectiva</th><th>Cód.</th><th>Objetivo</th><th>Encargado</th><th>Plan Operativo</th><th>KPI</th><th>Responsable</th><th>Horizonte</th></tr></thead>
          <tbody>${rows}</tbody>
        </table></div>
      `);
    } else if (key === "gerencia") {
      const rows = d.gobernanza.alta_gerencia.map((a) => `<tr><td><strong>${a.cargo}</strong></td><td>${a.titular}</td><td><span class="badge ${a.estado.includes("Nuevo") ? "ok" : "info"}">${a.estado}</span></td><td>${a.rol}</td></tr>`).join("");
      openHtmlModal("Alta Gerencia y Segregación de Roles Independientes", "Separación de contabilidad familiar e independencia de control interno", `
        <div class="table-wrap"><table class="exec-table">
          <thead><tr><th>Cargo Ejecutivo / Control</th><th>Titular</th><th>Estado</th><th>Mandato</th></tr></thead>
          <tbody>${rows}</tbody>
        </table></div>
      `);
    } else if (key === "jefes") {
      const rows = d.gobernanza.evaluacion_jefes.map((ev) => `<tr><td><strong>${ev.competencia}</strong></td><td class="num">${ev.peso}%</td><td>${ev.indicador}</td><td><span class="badge ok">${ev.meta}</span></td><td>${ev.minimo}</td></tr>`).join("");
      openHtmlModal("Matriz Evaluativa Semestral de Jefes de Proyecto (100%)", "Aplicable a los 4 frentes operativos", `
        <div class="table-wrap"><table class="exec-table">
          <thead><tr><th>Competencia</th><th class="num">Peso</th><th>Indicador Verificable</th><th>Meta</th><th>Mínimo</th></tr></thead>
          <tbody>${rows}</tbody>
        </table></div>
      `);
    } else if (key === "iso") {
      const rows = d.coso_erm_smv.clausulas_iso.map((c) => `<tr><td><span class="badge info">${c.clausula}</span></td><td><strong>${c.titulo}</strong></td><td>${c.vinculo}</td></tr>`).join("");
      openHtmlModal("Articulación con 5 Cláusulas Clave de ISO 9001:2015", "Puente entre Calidad Operativa, COSO ERM y Directorio", `
        <div class="table-wrap"><table class="exec-table">
          <thead><tr><th>Cláusula</th><th>Enfoque ISO 9001:2015</th><th>Articulación con BGC y Directorio</th></tr></thead>
          <tbody>${rows}</tbody>
        </table></div>
      `);
    }
  }

  function resizeAllCharts() {
    setTimeout(() => {
      Object.values(CHARTS).forEach((ch) => {
        if (ch && typeof ch.resize === "function") ch.resize();
      });
    }, 45);
  }

  function upsertChart(id, config) {
    const canvas = $(id);
    if (!canvas) return;
    if (CHARTS[id]) {
      CHARTS[id].data = config.data;
      if (config.options) CHARTS[id].options = config.options;
      CHARTS[id].update("none");
      return;
    }
    CHARTS[id] = new Chart(canvas.getContext("2d"), config);
  }

  function commonOptions(extra) {
    return Object.assign(
      {
        responsive: true,
        maintainAspectRatio: false,
        animation: { duration: 220 },
        plugins: {
          legend: { labels: { usePointStyle: true, boxWidth: 10, font: { size: 11.2 } } },
        },
      },
      extra || {}
    );
  }

  function syncPilaresFrom31() {
    const prs = STATE.data.coso_erm_smv.principios_smv_31;
    STATE.data.pilares_smv.forEach((p) => {
      const subset = prs.filter((x) => x.pilar === p.id);
      if (subset.length) {
        const done = subset.filter((x) => x.estado >= 1).length;
        p.actual = Math.round((done / subset.length) * 100);
      }
    });
  }

  function sync31FromPilar(pilarId, pctVal) {
    const subset = STATE.data.coso_erm_smv.principios_smv_31.filter((x) => x.pilar === pilarId);
    const targetCount = Math.round((pctVal / 100) * subset.length);
    subset.forEach((x, idx) => { x.estado = idx < targetCount ? 1 : 0; });
  }

  function computeAll() {
    const d = STATE.data;
    const s = STATE.sim;

    const efeTot = d.efe_list.reduce((a, x) => a + x.peso * x.cal, 0);
    const efiTot = d.efi_list.reduce((a, x) => a + x.peso * x.cal, 0);

    const freeItems = d.caja_items.filter((x) => x.tipo === "Libre");
    const cfItems = d.caja_items.filter((x) => x.tipo === "Carta Fianza");
    const detItems = d.caja_items.filter((x) => x.tipo === "Detraccion");

    const baseLibre = freeItems.reduce((a, b) => a + b.importe, 0);
    const baseFianzas = cfItems.reduce((a, b) => a + b.importe, 0);
    const baseDet = detItems.reduce((a, b) => a + b.importe, 0);
    const totalCaja = baseLibre + baseFianzas + baseDet;
    const pasivoCte = d.eeff.pasivo_cte || 264716.21;

    const cfEligible = cfItems.reduce((acc, it) => acc + (s.selectedFianzas[it.codigo] ? it.importe : 0), 0);
    const fianzaLiberada = cfEligible * (s.fianzaPct / 100);
    const detLiberada = baseDet * (s.detraccPct / 100);
    const capitalLiberado = fianzaLiberada + detLiberada;

    const simLibre = baseLibre + capitalLiberado;
    const simRest = Math.max(0, totalCaja - simLibre);
    const baseLibrePct = totalCaja > 0 ? baseLibre / totalCaja : 0;
    const simLibrePct = totalCaja > 0 ? simLibre / totalCaja : 0;
    const baseLiqRatio = pasivoCte > 0 ? baseLibre / pasivoCte : 0;
    const simLiqRatio = pasivoCte > 0 ? simLibre / pasivoCte : 0;
    const contableLiqRatio = pasivoCte > 0 ? d.eeff.activo_cte / pasivoCte : 0;
    const costoBancoAnual = fianzaLiberada * (s.comisionBco / 100);

    const fl = d.flota;
    function calcFleetScenario(proy, pctAlqDec, rendC, rendG, dieselP) {
      const camTot = proy * fl.cam_por_proyecto;
      const gruTot = proy * fl.gru_por_proyecto;
      const totUnid = camTot + gruTot;
      const camAlqCost = camTot * pctAlqDec * fl.tarifa_cam;
      const gruAlqCost = gruTot * pctAlqDec * fl.tarifa_gru;
      const totAlqCost = camAlqCost + gruAlqCost;
      const camGal = camTot * (fl.km_cam / rendC);
      const gruGal = gruTot * (fl.km_gru / rendG);
      const totGal = camGal + gruGal;
      const camCombCost = camGal * dieselP;
      const gruCombCost = gruGal * dieselP;
      const totCombCost = camCombCost + gruCombCost;
      const totMes = totAlqCost + totCombCost;
      return { camTot, gruTot, totUnid, camAlqCost, gruAlqCost, totAlqCost, camGal, gruGal, totGal, camCombCost, gruCombCost, totCombCost, totMes, totAnio: totMes * 12 };
    }

    const fleetBase = calcFleetScenario(fl.proyectos, fl.pct_alquilado, fl.rend_cam, fl.rend_gru, fl.precio_diesel);
    const fleetSim = calcFleetScenario(s.proyectos, s.pctAlq / 100, s.rendCam, s.rendGru, s.diesel);
    const deltaMes = fleetSim.totMes - fleetBase.totMes;
    const deltaAnio = fleetSim.totAnio - fleetBase.totAnio;
    const ahorroAnual = -deltaAnio;
    const baseMargen = d.dj.ingresos_2025 > 0 ? d.dj.uai_2025 / d.dj.ingresos_2025 : 0.0728;
    const simUai = d.dj.uai_2025 + ahorroAnual;
    const simMargen = d.dj.ingresos_2025 > 0 ? simUai / d.dj.ingresos_2025 : baseMargen;

    const months26 = d.meses.filter((m) => m.v2026 !== null);
    const n26 = months26.length;
    const ytd26 = months26.reduce((a, m) => a + m.v2026, 0);
    const ytd25 = d.meses.slice(0, n26).reduce((a, m) => a + m.v2025, 0);
    const ytdVar = ytd25 > 0 ? (ytd26 - ytd25) / ytd25 : 0;

    const sep26 = d.meses[8].v2026 || 0;
    const oct26 = d.meses[9].v2026 || 0;
    const sep25 = d.meses[8].v2025 || 1;
    const oct25 = d.meses[9].v2025 || 1;
    const shock26 = sep26 + oct26;
    const shock25 = sep25 + oct25;
    const shockVar = (shock26 - shock25) / shock25;

    const ess26Ytd = d.meses.slice(0, n26).reduce((a, m) => a + (m.e2026 || 0), 0);
    const ess25Ytd = d.meses.slice(0, n26).reduce((a, m) => a + (m.e2025 || 0), 0);
    const essYtdVar = ess25Ytd > 0 ? (ess26Ytd - ess25Ytd) / ess25Ytd : 0;
    const essOct26 = d.meses[9].e2026 || 0;
    const essOct25 = d.meses[9].e2025 || 1;
    const essOctVar = (essOct26 - essOct25) / essOct25;

    const plameVar = d.plame.oct_2025 > 0 ? (d.plame.oct_2026 - d.plame.oct_2025) / d.plame.oct_2025 : 0;
    const extraSales = s.nuevosContratosM * 1e6;
    const proySales = d.dj.ingresos_2025 + extraSales;
    const jobsRec = Math.round(s.nuevosContratosM * 13);
    const proyJobs = Math.min(d.plame.oct_2025 + 60, d.plame.oct_2026 + jobsRec);

    const jefesScore = d.gobernanza.evaluacion_jefes.reduce((a, ev) => a + (ev.peso / 100) * ev.score_sim, 0);

    const smvAvg = d.pilares_smv.reduce((a, p) => a + p.actual, 0) / d.pilares_smv.length;
    const smv31Done = d.coso_erm_smv.principios_smv_31.filter((x) => x.estado >= 1).length;
    const smvStatus = smvAvg >= 70 ? "VERDE" : smvAvg >= 40 ? "ÁMBAR" : "ROJO";
    const ffTotSedes = freeItems.reduce((a, x) => a + (x.sedes || 0), 0);
    const ffDigCount = freeItems.reduce((a, x) => a + (x.sedes_digital || 0), 0);
    const ffDigPct = ffTotSedes > 0 ? (ffDigCount / ffTotSedes) * 100 : 0;
    const ffDigAmt = freeItems.reduce((a, x) => a + (x.sedes > 0 ? x.importe * (x.sedes_digital / x.sedes) : 0), 0);

    const isoAvg = d.hitos_iso.reduce((a, h) => a + h.avance, 0) / d.hitos_iso.length;
    const hitosDone = d.hitos_iso.filter((h) => h.avance >= 100).length;

    const baseMpc = d.mpc.reduce((a, m) => a + m.peso * m.at, 0);
    const cobraMpc = d.mpc.reduce((a, m) => a + m.peso * m.cobra, 0);
    const elecnorMpc = d.mpc.reduce((a, m) => a + m.peso * m.elecnor, 0);

    const boostBgc = Math.min(2, Math.max(0, ((smvAvg - 23.6) / 46.4) * 2)) * 0.15;
    const boostIso = Math.min(2, (isoAvg / 100) * 1.5) * 0.15;
    const boostDiv = Math.min(2, Math.max(0, ((s.divPct - 10) / 15) * 2)) * 0.10;
    const boostFin = Math.min(1.5, Math.max(0, ((simLibrePct - 0.12) / 0.28) * 1.5)) * 0.15;
    const proyMpc = Math.min(4.85, baseMpc + boostBgc + boostIso + boostDiv + boostFin);

    const erm12 = d.coso_erm_smv.riesgos_erm_12;
    const ermAvgInh = erm12.reduce((a, r) => a + r.pi * r.ii, 0) / erm12.length;
    const ermAvgRes = erm12.reduce((a, r) => a + r.pr * r.ir, 0) / erm12.length;

    return {
      strat: { efeTot, efiTot },
      liq: { freeItems, cfItems, detItems, totalCaja, pasivoCte, baseLibre, baseFianzas, baseDet, baseLibrePct, baseLiqRatio, contableLiqRatio, fianzaLiberada, detLiberada, capitalLiberado, simLibre, simRest, simLibrePct, simLiqRatio, costoBancoAnual, coberturaFlotaMeses: fleetSim.totMes > 0 ? simLibre / fleetSim.totMes : 0 },
      fleet: { baseMes: fleetBase.totMes, baseAnio: fleetBase.totAnio, simMes: fleetSim.totMes, simAnio: fleetSim.totAnio, deltaMes, deltaAnio, ahorroAnual, baseMargen, simMargen, margenDeltaPp: (simMargen - baseMargen) * 100, base: fleetBase, sim: fleetSim },
      comm: { ytd26, ytd25, ytdVar, n26, sep26, oct26, shock26, shock25, shockVar, ess26Ytd, ess25Ytd, essYtdVar, essOct26, essOct25, essOctVar, plameVar, proySales, jobsRec, proyJobs },
      gov: { smvAvg, smv31Done, smvStatus, ffTotSedes, ffDigCount, ffDigPct, ffDigAmt, isoAvg, hitosDone, baseMpc, proyMpc, cobraMpc, elecnorMpc, jefesScore, ermAvgInh, ermAvgRes },
    };
  }

  function syncMapLayerButtons() {
    document.querySelectorAll("[data-map-layer]").forEach((b) => {
      b.classList.toggle("active", b.dataset.mapLayer === STATE.ui.mapLayer);
    });
  }

  function renderPeruSvgMap() {
    const svg = $("peruSvgMap");
    const mapData = window.AT_PERU_MAP;
    if (!svg || !mapData) return;

    const isExp = STATE.ui.mapLayer === "expansion";
    const isZoom = STATE.ui.mapZoomCusco;
    const pts = mapData.pts;
    svg.setAttribute("viewBox", isZoom ? mapData.viewBoxCusco : mapData.viewBoxFull);

    const DEPT_INFO = {
      CAJAMARCA: { cls: "dept-north", status: "Frente 1 Activo · HIDRANDINA (7 fondos)", action: () => { STATE.ui.mapExpId = null; STATE.ui.mapFrontIdx = 0; } },
      "LA LIBERTAD": { cls: "dept-north", status: "Frente 1 Activo · HIDRANDINA (14 fondos)", action: () => { STATE.ui.mapExpId = null; STATE.ui.mapFrontIdx = 0; } },
      CUSCO: { cls: "dept-south", status: "3 Frentes Activos · Quillabamba, Urubamba y Cusco", action: () => { STATE.ui.mapExpId = null; STATE.ui.mapFrontIdx = 2; } },
      PIURA: { cls: isExp ? "dept-exp-on" : "", status: "Expansión 2027 · ENOSA", action: () => { STATE.ui.mapLayer = "expansion"; STATE.ui.mapExpId = "enosa"; syncMapLayerButtons(); } },
      AREQUIPA: { cls: isExp ? "dept-exp-on" : "", status: "Expansión 2027 · SEAL", action: () => { STATE.ui.mapLayer = "expansion"; STATE.ui.mapExpId = "seal"; syncMapLayerButtons(); } },
      PUNO: { cls: isExp ? "dept-exp-on" : "", status: "Expansión 2027 · Electro Sur Este", action: () => { STATE.ui.mapLayer = "expansion"; STATE.ui.mapExpId = "else"; syncMapLayerButtons(); } },
      APURIMAC: { cls: isExp ? "dept-exp-on" : "", status: "Expansión 2027 · Electro Sur Este", action: () => { STATE.ui.mapLayer = "expansion"; STATE.ui.mapExpId = "else"; syncMapLayerButtons(); } },
    };

    const gridLines = [90, 180, 270, 360].map((x) => `<line x1="${x}" y1="15" x2="${x}" y2="525" class="map-grid-line"/>`).join("") +
      [110, 220, 330, 440].map((y) => `<line x1="15" y1="${y}" x2="445" y2="${y}" class="map-grid-line"/>`).join("");

    const deptPaths = mapData.depts.map((dep) => {
      const meta = DEPT_INFO[dep.id] || { cls: "", status: "Sin operación actual" };
      const isSel = (!STATE.ui.mapExpId && ((STATE.ui.mapFrontIdx === 0 && (dep.id === "CAJAMARCA" || dep.id === "LA LIBERTAD")) || (STATE.ui.mapFrontIdx > 0 && dep.id === "CUSCO"))) ||
        (STATE.ui.mapExpId === "enosa" && dep.id === "PIURA") ||
        (STATE.ui.mapExpId === "seal" && dep.id === "AREQUIPA") ||
        (STATE.ui.mapExpId === "else" && (dep.id === "PUNO" || dep.id === "APURIMAC"));
      return `<path class="dept-path ${meta.cls} ${isSel ? "dept-selected" : ""}" data-dept-id="${dep.id}" data-dept-name="${dep.nombre}" data-dept-status="${meta.status}" d="${dep.d}"/>`;
    }).join("");

    const titicaca = `<ellipse cx="${pts.titicaca.x}" cy="${pts.titicaca.y}" rx="9.5" ry="6.2" transform="rotate(32 ${pts.titicaca.x} ${pts.titicaca.y})" fill="#93C5FD" stroke="#60A5FA" stroke-width="0.9"/>`;
    const limaMark = isZoom ? "" : `<g><circle cx="${pts.lima.x}" cy="${pts.lima.y}" r="2.6" fill="#64748B" stroke="#FFFFFF" stroke-width="1"/><text x="${pts.lima.x - 6}" y="${pts.lima.y + 3}" text-anchor="end" class="lima-lbl">Lima</text></g>`;
    const oceanLbl = isZoom ? "" : `<text x="58" y="405" transform="rotate(-58 58 405)" class="map-ocean-lbl">OCÉANO PACÍFICO</text>`;

    let pinsHtml = "";
    if (isZoom) {
      const zPins = [
        { idx: 1, p: pts.quillabamba, title: "F2 · Quillabamba", sub: "La Convención · S/ 91.0k", bx: 222, by: 332, bw: 56, bh: 13.5 },
        { idx: 3, p: pts.urubamba, title: "F4 · Urubamba", sub: "Vilcanota · S/ 162.4k", bx: 312, by: 344, bw: 56, bh: 13.5 },
        { idx: 2, p: pts.cusco, title: "F3 · Cusco (Sede)", sub: "Fondo Fijo S/ 10.4k", bx: 312, by: 392, bw: 56, bh: 13.5 },
      ];
      pinsHtml = zPins.map((it) => {
        const act = !STATE.ui.mapExpId && STATE.ui.mapFrontIdx === it.idx;
        const lx = it.bx < it.p.x ? it.bx + it.bw : it.bx;
        const ly = it.by + it.bh / 2;
        return `
          <g class="map-pin ${act ? "active" : ""}" data-front-idx="${it.idx}">
            <polyline points="${it.p.x},${it.p.y} ${lx},${ly}" class="callout-leader" style="stroke-width:0.55;"/>
            <circle cx="${it.p.x}" cy="${it.p.y}" r="5.5" class="pin-pulse"/>
            <circle cx="${it.p.x}" cy="${it.p.y}" r="3.1" class="pin-core" style="stroke-width:0.9;"/>
            <rect x="${it.bx}" y="${it.by}" width="${it.bw}" height="${it.bh}" rx="3" class="callout-box" style="stroke-width:0.65;"/>
            <text x="${it.bx + 3.2}" y="${it.by + 5.5}" class="pin-lbl" style="font-size:4.2px;">${it.title}</text>
            <text x="${it.bx + 3.2}" y="${it.by + 10.7}" class="pin-sub" style="font-size:3.5px;">${it.sub}</text>
          </g>
        `;
      }).join("");
    } else {
      const fPins = [
        { idx: 0, p: pts.cajamarca_ll, danger: true, title: "F1 · Cajamarca / La Lib.", sub: "HIDRANDINA · S/ 2.27M", bx: 6, by: 256, bw: 118, bh: 28, elbow: [128, 270] },
        { idx: 1, p: pts.quillabamba, danger: false, title: "F2 · Quillabamba", sub: "La Convención · S/ 91.0k", bx: 340, by: 304, bw: 114, bh: 27, elbow: [330, 317] },
        { idx: 3, p: pts.urubamba, danger: false, title: "F4 · Urubamba", sub: "Vilcanota · S/ 162.4k", bx: 340, by: 342, bw: 114, bh: 27, elbow: [332, 355] },
        { idx: 2, p: pts.cusco, danger: false, title: "F3 · Cusco (Sede)", sub: "Fondo Fijo S/ 10.4k", bx: 340, by: 380, bw: 114, bh: 27, elbow: [332, 393] },
      ];
      pinsHtml = fPins.map((it) => {
        const act = !STATE.ui.mapExpId && STATE.ui.mapFrontIdx === it.idx;
        const lx = it.bx < it.p.x ? it.bx + it.bw : it.bx;
        const ly = it.by + it.bh / 2;
        return `
          <g class="map-pin ${act ? "active" : ""}" data-front-idx="${it.idx}">
            <polyline points="${it.p.x},${it.p.y} ${it.elbow[0]},${it.elbow[1]} ${lx},${ly}" class="callout-leader"/>
            <circle cx="${it.p.x}" cy="${it.p.y}" r="${it.danger ? 11.5 : 8.5}" class="pin-pulse ${it.danger ? "danger" : ""}"/>
            <circle cx="${it.p.x}" cy="${it.p.y}" r="${it.danger ? 5.8 : 4.8}" class="pin-core ${it.danger ? "danger" : ""}"/>
            <rect x="${it.bx}" y="${it.by}" width="${it.bw}" height="${it.bh}" rx="6.5" class="callout-box"/>
            <text x="${it.bx + 7}" y="${it.by + 11.5}" class="pin-lbl">${it.title}</text>
            <text x="${it.bx + 7}" y="${it.by + 21.8}" class="pin-sub">${it.sub}</text>
          </g>
        `;
      }).join("");
    }

    const expHtml = isZoom ? "" : `
      <g id="mapExpansionLayer" class="map-exp-layer ${isExp ? "visible" : ""}">
        <path d="M ${pts.cajamarca_ll.x},${pts.cajamarca_ll.y} Q 96,196 ${pts.piura.x},${pts.piura.y}" class="exp-route"/>
        <path d="M ${pts.cusco.x},${pts.cusco.y} Q 290,422 ${pts.arequipa.x},${pts.arequipa.y}" class="exp-route"/>
        <path d="M ${pts.cusco.x},${pts.cusco.y} Q 332,408 ${pts.puno.x},${pts.puno.y}" class="exp-route"/>
        <g class="map-pin exp-pin ${STATE.ui.mapExpId === "enosa" ? "active" : ""}" data-exp-id="enosa">
          <polyline points="${pts.piura.x},${pts.piura.y} 66,115" class="callout-leader"/>
          <circle cx="${pts.piura.x}" cy="${pts.piura.y}" r="5.2" class="pin-core-exp"/>
          <rect x="6" y="102" width="96" height="22" rx="6" class="callout-box"/>
          <text x="14" y="116" class="exp-lbl">Piura · Enosa</text>
        </g>
        <g class="map-pin exp-pin ${STATE.ui.mapExpId === "seal" ? "active" : ""}" data-exp-id="seal">
          <polyline points="${pts.arequipa.x},${pts.arequipa.y} 248,487" class="callout-leader"/>
          <circle cx="${pts.arequipa.x}" cy="${pts.arequipa.y}" r="5.2" class="pin-core-exp"/>
          <rect x="144" y="476" width="106" height="22" rx="6" class="callout-box"/>
          <text x="153" y="490" class="exp-lbl">Arequipa · Seal</text>
        </g>
        <g class="map-pin exp-pin ${STATE.ui.mapExpId === "else" ? "active" : ""}" data-exp-id="else">
          <polyline points="${pts.puno.x},${pts.puno.y} 364,469" class="callout-leader"/>
          <circle cx="${pts.puno.x}" cy="${pts.puno.y}" r="5.2" class="pin-core-exp"/>
          <rect x="362" y="458" width="92" height="22" rx="6" class="callout-box"/>
          <text x="371" y="472" class="exp-lbl">Puno · ELSE</text>
        </g>
      </g>
    `;

    svg.innerHTML = `
      <defs>
        <filter id="peruDrop" x="-8%" y="-8%" width="118%" height="118%">
          <feDropShadow dx="0" dy="4" stdDeviation="4" flood-color="#0F2547" flood-opacity="0.14"/>
        </filter>
        <linearGradient id="deptNorthGrad" x1="0%" y1="0%" x2="100%" y2="100%"><stop offset="0%" stop-color="#3B82F6"/><stop offset="100%" stop-color="#1D4ED8"/></linearGradient>
        <linearGradient id="deptSouthGrad" x1="0%" y1="0%" x2="100%" y2="100%"><stop offset="0%" stop-color="#14B8A6"/><stop offset="100%" stop-color="#0F766E"/></linearGradient>
        <linearGradient id="deptExpGrad" x1="0%" y1="0%" x2="100%" y2="100%"><stop offset="0%" stop-color="#7DD3FC"/><stop offset="100%" stop-color="#0EA5E9"/></linearGradient>
      </defs>
      <g>${gridLines}</g>
      ${oceanLbl}
      <g filter="url(#peruDrop)">${deptPaths}${titicaca}</g>
      ${limaMark}
      ${expHtml}
      ${pinsHtml}
    `;

    const stage = $("peruStage");
    const tip = $("peruTooltip");
    svg.querySelectorAll(".dept-path").forEach((el) => {
      el.addEventListener("mousemove", (e) => {
        if (!stage || !tip) return;
        const rect = stage.getBoundingClientRect();
        tip.innerHTML = `<strong>${el.dataset.deptName}</strong><span>${el.dataset.deptStatus}</span>`;
        tip.style.left = (e.clientX - rect.left) + "px";
        tip.style.top = (e.clientY - rect.top) + "px";
        tip.classList.add("visible");
      });
      el.addEventListener("mouseleave", () => { if (tip) tip.classList.remove("visible"); });
      el.addEventListener("click", () => {
        const meta = DEPT_INFO[el.dataset.deptId];
        if (meta && meta.action) { meta.action(); renderPeruMapDetail(); }
      });
    });

    svg.querySelectorAll("[data-front-idx]").forEach((el) => {
      el.addEventListener("click", () => {
        STATE.ui.mapExpId = null;
        STATE.ui.mapFrontIdx = Number(el.dataset.frontIdx);
        renderPeruMapDetail();
      });
    });

    svg.querySelectorAll("[data-exp-id]").forEach((el) => {
      el.addEventListener("click", () => {
        STATE.ui.mapExpId = el.dataset.expId;
        renderPeruMapDetail();
      });
    });
  }

  function renderPeruMapDetail() {
    renderPeruSvgMap();
    const zBtn = $("btnMapZoomCusco");
    if (zBtn) {
      zBtn.classList.toggle("active", STATE.ui.mapZoomCusco);
      zBtn.textContent = STATE.ui.mapZoomCusco ? "Perú Completo" : "Zoom Cusco";
    }

    const card = $("mapFrontDetailCard");
    if (STATE.ui.mapExpId && EXPANSION_ZONES[STATE.ui.mapExpId]) {
      const ez = EXPANSION_ZONES[STATE.ui.mapExpId];
      card.innerHTML = `
        <div class="card-head"><h3>${ez.titulo}</h3><span class="badge ok">Expansión 2027</span></div>
        <div class="info-list">
          <div class="info-row"><strong>Cliente Objetivo</strong><span>${ez.cliente}</span></div>
          <div class="info-row"><strong>Meta Estratégica</strong><span>${ez.meta}</span></div>
          <div class="info-row"><strong>Ventaja Competitiva</strong><span>${ez.ventaja}</span></div>
        </div>
        <div class="decision-callout ok"><strong>Recomendación:</strong> ${ez.rec}</div>
      `;
    } else {
      const idx = STATE.ui.mapFrontIdx;
      const p = STATE.data.proyectos_4[idx] || STATE.data.proyectos_4[0];
      card.innerHTML = `
        <div class="card-head">
          <h3>${p.frente}</h3>
          <span class="badge ${p.criticidad === "Alta" ? "danger" : "info"}">Criticidad ${p.criticidad}</span>
        </div>
        <div class="info-list">
          <div class="info-row"><strong>Ubicación</strong><span>${p.ubicacion}</span></div>
          <div class="info-row"><strong>Cliente</strong><span>${p.cliente}</span></div>
          <div class="info-row"><strong>Cartas Fianza</strong><span>${fmtSoles(p.fianzas)}</span></div>
          <div class="info-row"><strong>Fondos Fijos (${p.sedes} sedes)</strong><span>${fmtSoles(p.fondos_fijos)}</span></div>
          <div class="info-row"><strong>Flota Referencial*</strong><span>${p.flota}</span></div>
          <div class="info-row"><strong>Ppto. / Plazo</strong><span>${p.plazo_ppto}</span></div>
        </div>
        <div class="decision-callout ${p.criticidad === "Alta" ? "danger" : "ok"}">
          <strong>Recomendación del Frente:</strong> ${FRONT_RECS[idx] || FRONT_RECS[0]}
        </div>
      `;
    }
  }

  function renderMod1Static() {
    const d = STATE.data;
    const emp = d.empresa;
    const fichaRows = [
      ["Razón Social", emp.razon_social],
      ["RUC / Estado", `${emp.ruc} · ${emp.dependencia_sunat}`],
      ["Tipo Societario", emp.tipo_societario],
      ["Inicio Actividades", emp.inicio_actividades],
      ["Domicilio SUNAT", emp.domicilio_sunat],
      ["Domicilio EE.FF.", emp.domicilio_eeff],
      ["Sistemas SUNAT", emp.sistemas_sunat],
    ];
    $("m1FichaList").innerHTML = fichaRows.map(([k, v]) => `<div class="info-row"><strong>${k}</strong><span>${v}</span></div>`).join("");
    renderPeruMapDetail();
    $("m1PrincipiosGrid").innerHTML = d.principios_bgc_5.map((p, idx) => `<div class="mini-feature"><strong>${idx + 1}. ${p.principio}</strong><p>${p.enfoque}</p></div>`).join("");
    $("m1BrechasGrid").innerHTML = d.brechas_6.map((b) => `
      <div class="brecha-card">
        <h4><span>${b.id}. ${b.titulo}</span><span class="badge danger">Crítica</span></h4>
        <p><strong>Evidencia:</strong> ${b.evidencia}</p>
        <p><strong>Impacto:</strong> ${b.impacto}</p>
        <div class="brecha-sol"><strong>Solución BGC:</strong> ${b.solucion}</div>
      </div>
    `).join("");
  }

  function renderMod3Static() {
    const d = STATE.data;
    $("m3MisionText").textContent = d.estrategia.mision;
    $("m3VisionText").textContent = d.estrategia.vision;
    renderCanvasBoard();

    $("pestelGrid").innerHTML = d.pestel.map((p) => `
      <div class="pestel-card">
        <h4><span>${p.dim}</span><span class="badge ${p.nivel === "Alto" ? "danger" : "amber"}">${p.nivel} · ${p.impacto}</span></h4>
        <p>${p.resumen}</p>
      </div>
    `).join("");

    $("porterList").innerHTML = d.porter.map((f) => `
      <div class="compact-item">
        <span><strong>${f.fuerza}:</strong> ${f.detalle}</span>
        <span class="badge ${f.score >= 4 ? "danger" : f.score >= 3 ? "amber" : "ok"}">${f.score.toFixed(1)}/5</span>
      </div>
    `).join("");
  }

  function renderCanvasBoard() {
    const blocks = STATE.data.estrategia.canvas;
    const board = $("canvasBoard");
    board.innerHTML = blocks.map((b, idx) => `
      <div class="canvas-cell canvas-c${b.num} ${STATE.ui.canvasIdx === idx ? "active" : ""}" data-canvas-idx="${idx}">
        <h4><span>${b.num}. ${b.bloque}</span><span class="badge neutral">${b.zona}</span></h4>
        <ul>${b.items.map((it) => `<li>${it}</li>`).join("")}</ul>
      </div>
    `).join("");
    board.querySelectorAll(".canvas-cell").forEach((el) => {
      el.addEventListener("click", () => { STATE.ui.canvasIdx = Number(el.dataset.canvasIdx); renderCanvasBoard(); });
    });
    const cur = blocks[STATE.ui.canvasIdx] || blocks[0];
    $("canvasFocusBar").innerHTML = `<strong>${cur.num}. ${cur.bloque} (${cur.zona}):</strong> ${cur.items.join(" · ")}`;
  }

  function renderMacroprocesos() {
    const mp = STATE.data.procesos_coso.macroprocesos;
    const cur = STATE.ui.macroTier;
    $("macroprocesosBoard").innerHTML = `
      <div class="macro-tier est"><div class="macro-tier-label">1. Procesos Estratégicos</div><div class="macro-nodes">${mp.estrategicos.map((x) => `<button class="macro-node ${cur === "est" ? "active" : ""}" data-mtier="est">${x}</button>`).join("")}</div></div>
      <div class="macro-tier mis"><div class="macro-tier-label">2. Procesos Misionales (4 Frentes)</div><div class="macro-nodes">${mp.misionales.map((x) => `<button class="macro-node ${cur === "mis" ? "active" : ""}" data-mtier="mis">${x}</button>`).join("")}</div></div>
      <div class="macro-tier sop"><div class="macro-tier-label">3. Procesos de Soporte Crítico</div><div class="macro-nodes">${mp.soporte.map((x) => `<button class="macro-node ${cur === "sop" ? "active" : ""}" data-mtier="sop">${x}</button>`).join("")}</div></div>
    `;
    $("macroprocesosBoard").querySelectorAll(".macro-node").forEach((btn) => {
      btn.addEventListener("click", () => { STATE.ui.macroTier = btn.dataset.mtier; renderMacroprocesos(); });
    });
    const info = MACRO_META[cur] || MACRO_META.mis;
    $("macroFocusBar").innerHTML = `<strong>Auditoría del Nivel:</strong> ${info.desc} <button class="btn btn-primary btn-sm" id="btnMacroJumpFlow" style="margin-left:10px;">Abrir Flujograma &#8594;</button>`;
    $("btnMacroJumpFlow").addEventListener("click", () => {
      STATE.ui.flowId = info.flow;
      document.querySelectorAll("[data-flow-id]").forEach((b) => b.classList.toggle("active", b.dataset.flowId === info.flow));
      renderFlowViewer();
      switchSubTab("mod4", "mod4-flujos");
    });
  }

  function renderMod4Static() {
    renderMacroprocesos();
    $("cosoPrincipiosGrid").innerHTML = STATE.data.procesos_coso.principios_coso_5.map((p) => `
      <div class="mini-feature">
        <div class="kpi-top"><strong>${p.num}</strong><span class="badge danger">${p.estado}</span></div>
        <small style="color:#64748B; font-weight:600;">${p.comp}</small>
        <p>${p.desc}</p>
      </div>
    `).join("");
    renderFlowViewer();
    renderCosoMatrix();
  }

  function renderFlowViewer() {
    const fls = STATE.data.procesos_coso.flujogramas;
    const fl = fls.find((x) => x.id === STATE.ui.flowId) || fls[0];
    $("flowTitle").textContent = fl.titulo;
    $("flowSummary").textContent = fl.resumen;
    $("flowImg").src = fl.img;

    const tags = fl.codigos.filter((c) => c.startsWith("R"));
    if (!tags.includes(STATE.ui.flowTag)) STATE.ui.flowTag = tags[0];

    const wrap = $("flowTagsList");
    wrap.innerHTML = tags.map((t) => `<button class="flow-tag-btn ${STATE.ui.flowTag === t ? "active" : ""}" data-rtag="${t}">${t}</button>`).join("");
    wrap.querySelectorAll(".flow-tag-btn").forEach((btn) => {
      btn.addEventListener("click", () => { STATE.ui.flowTag = btn.dataset.rtag; renderFlowViewer(); });
    });

    const row = STATE.data.procesos_coso.matriz_coso.find((m) => m.tag === STATE.ui.flowTag);
    if (row) {
      const cls = row.id_ctrl.includes("Ausente") ? "danger" : row.id_ctrl.includes("Efectivo") ? "ok" : "amber";
      const det = $("flowRiskDetail");
      det.className = "decision-callout " + cls;
      det.innerHTML = `
        <strong>${row.id_riesgo} · ${row.proceso}</strong><br/>
        <strong>Riesgo:</strong> ${row.riesgo}<br/>
        <strong>Control:</strong> ${row.id_ctrl} · ${row.control}<br/>
        <strong>Plan:</strong> ${row.accion}<br/>
        <button class="btn btn-primary btn-sm" id="btnJumpCosoMatrix" style="margin-top:8px;">Ver en Matriz COSO &#8594;</button>
      `;
      $("btnJumpCosoMatrix").addEventListener("click", () => {
        STATE.ui.cosoFilter = "Todos";
        STATE.ui.cosoHighlight = row.tag;
        document.querySelectorAll("[data-coso-filter]").forEach((b) => b.classList.toggle("active", b.dataset.cosoFilter === "Todos"));
        renderCosoMatrix();
        switchSubTab("mod4", "mod4-coso");
      });
    }
  }

  function renderCosoMatrix() {
    const f = STATE.ui.cosoFilter;
    const rows = STATE.data.procesos_coso.matriz_coso.filter((m) => f === "Todos" || m.id_ctrl.toLowerCase().includes(f.toLowerCase()));
    $("tableMatrizCoso").querySelector("tbody").innerHTML = rows.map((m) => {
      const cls = m.id_ctrl.includes("Ausente") ? "danger" : m.id_ctrl.includes("Efectivo") ? "ok" : "amber";
      const hl = STATE.ui.cosoHighlight === m.tag ? "row-highlight" : "";
      return `<tr class="${hl}"><td><strong>${m.proceso}</strong></td><td><span class="badge danger">${m.id_riesgo}</span></td><td>${m.riesgo}</td><td><span class="badge ${cls}">${m.id_ctrl}</span></td><td>${m.control}</td><td>${m.tipo}</td><td>${m.accion}</td></tr>`;
    }).join("");
  }

  function renderMod5Static() {
    const groups = [
      { key: "FO", cls: "fo", title: "FO (Ofensivas · Explotar)" },
      { key: "FA", cls: "fa", title: "FA (Defensivas · Mantener)" },
      { key: "DO", cls: "do", title: "DO (Reorientación · Corregir)" },
      { key: "DA", cls: "da", title: "DA (Supervivencia · Afrontar)" },
    ];
    $("fodaGrid").innerHTML = groups.map((g) => {
      const items = STATE.data.foda_strats.filter((s) => s.cruce.startsWith(g.key));
      return `<div class="foda-quad ${g.cls}"><h4>${g.title}</h4>${items.map((x) => `<div class="foda-strat-item"><strong>${x.cruce}</strong><div>${x.estrategia}</div><small>${x.responsable}</small></div>`).join("")}</div>`;
    }).join("");
    renderCameTable();
    renderStrategyMap();
    renderKpisTable();
  }

  function renderCameTable() {
    const q = STATE.ui.cameQuery.trim().toLowerCase();
    const axis = STATE.ui.cameAxis;
    const rows = STATE.data.came_list.filter((c) => (axis === "Todos" || c.eje === axis) && (!q || (c.factor + " " + c.estrategia + " " + c.accion + " " + c.responsable).toLowerCase().includes(q)));
    const badgeMap = { Corregir: "danger", Afrontar: "amber", Mantener: "info", Explotar: "ok" };
    $("tableCame24").querySelector("tbody").innerHTML = rows.map((c) => `
      <tr><td><span class="badge ${badgeMap[c.eje] || "neutral"}">${c.eje}</span></td><td><strong>${c.factor}</strong></td><td><span class="badge neutral">${c.estrategia}</span></td><td>${c.accion}</td><td>${c.responsable}</td></tr>
    `).join("") || `<tr><td colspan="5" style="text-align:center; color:#64748B;">Sin coincidencias.</td></tr>`;
  }

  function renderStrategyMap() {
    const d = STATE.data;
    const sel = STATE.ui.bscCode;
    const linked = BSC_LINKS[sel] || [];
    const perspOrder = [
      { key: "FINANCIERO", cls: "p-fin", label: "1. FINANCIERO" },
      { key: "MERCADO", cls: "p-merc", label: "2. MERCADO" },
      { key: "PROCESOS", cls: "p-proc", label: "3. PROCESOS" },
      { key: "HUMANO", cls: "p-hum", label: "4. HUMANO" },
      { key: "INNOVACIÓN Y VALOR COMPARTIDO", cls: "p-inn", label: "5. INNOVACIÓN Y BGC" },
    ];
    $("strategyMapBoard").innerHTML = perspOrder.map((po) => {
      const items = d.bsc.filter((b) => b.perspectiva.toUpperCase() === po.key);
      return `<div class="smap-row ${po.cls}"><div class="smap-persp">${po.label}</div><div class="smap-cards">${items.map((x) => {
        const cls = sel === x.codigo ? "active" : linked.includes(x.codigo) ? "linked" : "";
        return `<button class="smap-node ${cls}" data-bsc-code="${x.codigo}"><strong>${x.codigo} · ${x.objetivo}</strong><small>KPI: ${x.kpi}</small></button>`;
      }).join("")}</div></div>`;
    }).join("");
    $("strategyMapBoard").querySelectorAll(".smap-node").forEach((btn) => {
      btn.addEventListener("click", () => { STATE.ui.bscCode = btn.dataset.bscCode; renderStrategyMap(); });
    });
    const cur = d.bsc.find((b) => b.codigo === sel) || d.bsc[0];
    $("smapFocusBar").innerHTML = `<strong>Ruta Causa-Efecto (${cur.codigo} · ${cur.perspectiva}):</strong> ${cur.objetivo} · <strong>Plan:</strong> ${cur.plan} · <strong>KPI:</strong> ${cur.kpi} (${cur.responsable}) · <strong>Nodos vinculados:</strong> ${linked.join(", ")}.`;
  }

  function renderKpisTable() {
    const list = STATE.data.estrategia.kpis_maestros.filter((k) => STATE.ui.kpiFilter === "Todos" || k.grupo === STATE.ui.kpiFilter);
    $("tableKpisMaestros").querySelector("tbody").innerHTML = list.map((k) => {
      const col = k.progreso_base >= 75 ? "#15803D" : k.progreso_base >= 40 ? "#D97706" : "#DC2626";
      return `<tr><td><span class="badge info">${k.grupo}</span></td><td><strong>${k.indicador}</strong></td><td>${k.actual}</td><td><strong>${k.meta27}</strong></td><td>${k.meta30}</td><td style="min-width:130px;"><div class="progress-track"><div class="progress-fill" style="width:${k.progreso_base}%; background:${col};"></div></div></td></tr>`;
    }).join("");
  }

  function renderMod6Static() {
    const g = STATE.data.gobernanza;
    renderOrganigram();
    $("tableDirectorio").querySelector("tbody").innerHTML = g.directorio.map((x) => `<tr><td><strong>${x.cargo}</strong></td><td>${x.integrante}</td><td><span class="badge ${x.condicion.includes("Independiente (33") ? "ok" : "neutral"}">${x.condicion}</span></td></tr>`).join("");
    $("funcionesDirList").innerHTML = g.funciones_directorio_7.map((f) => `<div class="num-item">${f}</div>`).join("");
    $("comitesGrid").innerHTML = g.comites_3.map((c) => `<div class="comite-card"><div class="kpi-top"><h4>${c.nombre}</h4><span class="badge info">${c.frecuencia}</span></div><p><strong>Presidencia:</strong> ${c.presidencia}</p><p><strong>Integración:</strong> ${c.miembros}</p><p><strong>Entregables:</strong> ${c.entregables}</p></div>`).join("");
    $("protocoloGrid").innerHTML = g.protocolo_familiar.map((p) => `<div class="mini-feature"><strong>${p.regla}</strong><p>${p.detalle}</p></div>`).join("");
  }

  function renderOrganigram() {
    const isProp = STATE.ui.orgMode === "propuesto";
    $("orgTitle").textContent = isProp ? "Organigrama Propuesto de Buen Gobierno Corporativo (SMV / COSO)" : "Organigrama Actual (Gestión Unipersonal y Conflicto Contable)";
    $("orgStatusBadge").textContent = isProp ? "Segregación Activa (SMV)" : "Brecha Crítica (B1 y B2)";
    $("orgStatusBadge").className = "badge " + (isProp ? "ok" : "danger");
    $("orgDiagramContainer").innerHTML = isProp ? `
      <div class="org-tier"><div class="org-node top"><strong>Junta General de Socios (4 Socios Familia Ayti Ttito)</strong><small>61% / 13% / 13% / 13% · Protocolo Familiar</small></div></div>
      <div class="org-connector"></div>
      <div class="org-tier"><div class="org-node indep"><strong>Directorio Colegiado (3 Miembros)</strong><small>Presidente (61%) + Patrimonial + Director Independiente (33.33%)</small></div></div>
      <div class="org-tier">
        <div class="org-node comite"><strong>Comité de Auditoría y Riesgos</strong><small>Dir. Independiente · Auditoría Externa</small></div>
        <div class="org-node comite"><strong>Comité de Ética y Cumplimiento</strong><small>Dir. Independiente · Canal Ético</small></div>
        <div class="org-node comite"><strong>Comité de Operaciones y Flota</strong><small>Flota 40 u. (GPS/Diésel) e ISO 9001</small></div>
      </div>
      <div class="org-connector"></div>
      <div class="org-tier">
        <div class="org-node"><strong>Gerencia General (Juan Domingo Ayti Ttito)</strong><small>Plan 2026-2030 y Multicliente</small></div>
        <div class="org-node indep"><strong>Oficial de Cumplimiento / Auditor Interno</strong><small>Reporte funcional al Directorio</small></div>
      </div>
      <div class="org-connector"></div>
      <div class="org-tier">
        <div class="org-node"><strong>Gerencia de Adm. y Finanzas</strong><small>CPC Rubén Saldarriaga · Tesorería</small></div>
        <div class="org-node indep"><strong>Contador General Externo (NIIF)</strong><small>Sin vínculo societario · Cierre conciliado</small></div>
        <div class="org-node"><strong>4 Jefes de Proyecto Residentes</strong><small>Cajamarca/La Lib., Quillabamba, Cusco, Urubamba</small></div>
      </div>
    ` : `
      <div class="org-tier"><div class="org-node risk"><strong>Junta de Socios Sin Reglamento ni Protocolo</strong><small>Concentración 61.00% en Gerente General</small></div></div>
      <div class="org-connector"></div>
      <div class="org-tier"><div class="org-node risk"><strong>Gerencia General Unipersonal (Sin Directorio)</strong><small>Sin contrapeso colegiado en fianzas (S/ 2.52M) ni alquileres</small></div></div>
      <div class="org-connector"></div>
      <div class="org-tier">
        <div class="org-node"><strong>Gerencia de Adm. y Finanzas</strong><small>22 fondos fijos manuales (S/ 349.4k)</small></div>
        <div class="org-node risk"><strong>Contabilidad a Cargo de Socia 13% (CPC Mat. 1822)</strong><small>CONFLICTO DE INTERÉS · Sin Auditoría Externa</small></div>
        <div class="org-node"><strong>4 Jefes de Proyecto (Sin GPS ni Talleres Marco)</strong><small>Combustible 30/20 km/gal · PLAME -47.26%</small></div>
      </div>
    `;
  }

  function renderMod7Static() {
    renderCosoCubeStack();
    renderHeatmap5x5();
    renderPlanSmv31();
    $("tablePlanGantt").querySelector("tbody").innerHTML = STATE.data.hitos_iso.map((h) => {
      const leftPct = ((h.mes_ini - 1) / 12) * 100;
      const widthPct = ((h.mes_fin - h.mes_ini + 1) / 12) * 100;
      return `<tr><td><strong>${h.id}</strong></td><td><span class="badge info">${h.fase}</span></td><td>${h.hito}</td><td><div class="gantt-track" title="Mes ${h.mes_ini} a ${h.mes_fin}"><div class="gantt-bar" style="left:${leftPct.toFixed(1)}%; width:${widthPct.toFixed(1)}%;"><div class="gantt-fill" style="width:100%;"></div></div></div></td><td>${h.responsable}</td></tr>`;
    }).join("");
  }

  function renderCosoCubeStack() {
    const layers = STATE.data.coso_erm_smv.cubo_coso_8;
    const stack = $("cosoLayersStack");
    stack.innerHTML = layers.map((l, idx) => `<button class="coso-layer-btn ${STATE.ui.cosoCubeIdx === idx ? "active" : ""}" data-cube-idx="${idx}" style="background:${l.color}; color:${l.texto_oscuro ? "#111827" : "#FFFFFF"};"><span>${l.orden}. ${l.componente}</span><span>&#8594;</span></button>`).join("");
    stack.querySelectorAll(".coso-layer-btn").forEach((btn) => {
      btn.addEventListener("click", () => { STATE.ui.cosoCubeIdx = Number(btn.dataset.cubeIdx); renderCosoCubeStack(); });
    });
    const cur = layers[STATE.ui.cosoCubeIdx] || layers[0];
    const det = $("cosoLayerDetail");
    det.style.borderLeftColor = cur.color;
    det.innerHTML = `<strong>${cur.orden}. ${cur.componente}:</strong> ${cur.aplicacion}`;
  }

  function renderHeatmap5x5() {
    const mode = STATE.ui.ermMode;
    const risks = STATE.data.coso_erm_smv.riesgos_erm_12;
    const grid = $("heatmap5x5");
    grid.innerHTML = "";
    for (let prob = 5; prob >= 1; prob--) {
      for (let imp = 1; imp <= 5; imp++) {
        const sc = prob * imp;
        const zone = sc >= 16 ? "z-crit" : sc >= 10 ? "z-high" : sc >= 5 ? "z-med" : "z-low";
        const cell = document.createElement("div");
        cell.className = "hm-cell " + zone;
        const here = risks.filter((r) => (mode === "inherente" ? r.pi === prob && r.ii === imp : r.pr === prob && r.ir === imp));
        here.forEach((r) => {
          const chip = document.createElement("button");
          chip.className = "risk-chip " + (STATE.ui.ermSelectedId === r.id ? "active" : "");
          chip.textContent = r.id;
          chip.title = `${r.id}: ${r.nombre}`;
          chip.addEventListener("click", () => { STATE.ui.ermSelectedId = r.id; renderHeatmap5x5(); });
          cell.appendChild(chip);
        });
        const coord = document.createElement("span");
        coord.className = "hm-coord";
        coord.textContent = `${prob}x${imp}`;
        cell.appendChild(coord);
        grid.appendChild(cell);
      }
    }
    const sel = risks.find((r) => r.id === STATE.ui.ermSelectedId) || risks[0];
    const scInh = sel.pi * sel.ii;
    const scRes = sel.pr * sel.ir;
    const redPct = Math.round(((scInh - scRes) / scInh) * 100);
    const det = $("ermRiskDetail");
    det.className = "decision-callout " + (mode === "residual" ? "ok" : scInh >= 16 ? "danger" : "amber");
    det.innerHTML = `<strong>${sel.id} · ${sel.nombre}</strong> (${sel.cat} · ${sel.resp})<br/><strong>Inherente:</strong> ${scInh}/25 &#8594; <strong>Residual 2027:</strong> ${scRes}/25 (<strong>-${redPct}%</strong>)<br/><strong>Mitigación:</strong> ${sel.mitigacion}`;
  }

  function renderPlanSmv31() {
    const pf = STATE.ui.planSmvFilter;
    const list = STATE.baseData.coso_erm_smv.principios_smv_31.filter((x) => pf === "Todos" || x.pilar === pf);
    $("planSmv31Grid").innerHTML = list.map((pr) => `<div class="smv-chip ${pr.estado >= 1 ? "done" : ""}" style="cursor:default;"><span class="smv-chip-code">${pr.num}</span><span>${pr.titulo}</span></div>`).join("");
  }

  function renderMod8Static() {
    renderRecommendations();
    $("conclusionesList").innerHTML = STATE.data.coso_erm_smv.conclusiones_5.map((c) => `
      <div class="conclusion-item"><div class="conclusion-num">${c.num}</div><div><strong>${c.titulo}</strong><p>${c.texto}</p></div></div>
    `).join("");
    renderSimSmv31Grid();
  }

  function renderRecommendations() {
    const f = STATE.ui.recFilter;
    const list = (STATE.data.recomendaciones_8 || []).filter((r) => f === "Todas" || r.prioridad === f);
    const clsMap = { Inmediata: "p-inm", "Corto Plazo": "p-cor", "Mediano Plazo": "p-med" };
    const bdgMap = { Inmediata: "danger", "Corto Plazo": "amber", "Mediano Plazo": "ok" };
    const grid = $("recsGrid");
    grid.innerHTML = list.map((r) => `
      <div class="rec-card ${clsMap[r.prioridad] || ""}">
        <div class="rec-top"><span class="badge ${bdgMap[r.prioridad] || "info"}">${r.id} · ${r.prioridad} (${r.plazo})</span><span class="badge neutral">${r.area}</span></div>
        <h4>${r.titulo}</h4>
        <p>${r.recomendacion}</p>
        <div class="rec-impact">Impacto: ${r.impacto}</div>
        <div class="rec-foot"><span class="rec-owner">${r.responsable}</span><button class="btn btn-primary btn-sm" data-rec-action="${r.sim_action}">Probar en Sala &#8594;</button></div>
      </div>
    `).join("");
    grid.querySelectorAll("[data-rec-action]").forEach((btn) => {
      btn.addEventListener("click", () => executeRecInRoom(btn.dataset.recAction));
    });
  }

  function switchSubSim(key) {
    STATE.ui.subsim = key;
    document.querySelectorAll("[data-subsim]").forEach((b) => b.classList.toggle("active", b.dataset.subsim === key));
    $("simPaneComm").style.display = key === "comm" ? "grid" : "none";
    $("simPaneSmv").style.display = key === "smv" ? "flex" : "none";
    $("simPaneJefes").style.display = key === "jefes" ? "grid" : "none";
    resizeAllCharts();
  }

  function executeRecInRoom(action) {
    if (action === "sim_liq") {
      STATE.sim.fianzaPct = 15; STATE.sim.detraccPct = 100;
      syncInputControlsFromState(); recomputeAndRender();
      switchSubTab("mod8", "mod8-liq");
      showToast("Simulación REC-06 activa", "Liquidez libre: 1.32x -> 2.90x (+S/ 417.2k).", "ok");
    } else if (action === "sim_flota") {
      STATE.sim.diesel = 16.5; STATE.sim.rendCam = 32; STATE.sim.rendGru = 22; STATE.sim.pctAlq = 50; STATE.sim.proyectos = 4;
      syncInputControlsFromState(); recomputeAndRender();
      switchSubTab("mod8", "mod8-flota");
      showToast("Simulación REC-04 activa", "GPS +2 km/galón ahorra +S/ 64,200/año (Margen 7.57%).", "ok");
    } else if (action === "sim_comm") {
      STATE.sim.divPct = 25; STATE.sim.nuevosContratosM = 5.5;
      syncInputControlsFromState(); recomputeAndRender();
      switchSubTab("mod8", "mod8-gov"); switchSubSim("comm");
      showToast("Simulación REC-07 activa", "25.0% ventas fuera de HIDRANDINA (+S/ 5.5M).", "ok");
    } else if (action === "sim_ff" || action === "sim_smv" || action === "open_org" || action === "open_coso") {
      STATE.data.pilares_smv.forEach((p) => { p.actual = p.meta_2027; sync31FromPilar(p.id, p.meta_2027); });
      STATE.data.caja_items.forEach((it) => { if (it.tipo === "Libre") it.sedes_digital = it.sedes; });
      renderSimSmv31Grid(); recomputeAndRender();
      switchSubTab("mod8", "mod8-gov"); switchSubSim("smv");
      showToast("Simulación Gobernanza activa", "SMV Meta 2027 (>= 70%) y 22/22 fondos digitalizados.", "ok");
    } else {
      applyMasterScenario("meta2027");
    }
  }

  function applyMasterScenario(mode) {
    STATE.ui.masterScenario = mode;
    document.querySelectorAll("[data-master-sc]").forEach((b) => b.classList.toggle("active", b.dataset.masterSc === mode));
    if (mode === "base") {
      STATE.sim.fianzaPct = 0; STATE.sim.detraccPct = 0; STATE.sim.diesel = 16.5; STATE.sim.rendCam = 30; STATE.sim.rendGru = 20; STATE.sim.pctAlq = 50; STATE.sim.proyectos = 4; STATE.sim.divPct = 10; STATE.sim.nuevosContratosM = 0;
      STATE.data.coso_erm_smv.principios_smv_31 = deepClone(STATE.baseData.coso_erm_smv.principios_smv_31);
      syncPilaresFrom31();
      STATE.data.caja_items.forEach((x) => { if (x.tipo === "Libre") x.sedes_digital = 0; });
      STATE.data.hitos_iso.forEach((h) => { h.avance = 0; });
      $("climaxScenarioLabel").textContent = "Escenario activo: Línea Base Actual (2025/2026)";
    } else if (mode === "meta2027") {
      STATE.sim.fianzaPct = 15; STATE.sim.detraccPct = 100; STATE.sim.diesel = 16.5; STATE.sim.rendCam = 32; STATE.sim.rendGru = 22; STATE.sim.pctAlq = 50; STATE.sim.proyectos = 4; STATE.sim.divPct = 25; STATE.sim.nuevosContratosM = 5.5;
      STATE.data.pilares_smv.forEach((p) => { p.actual = p.meta_2027; sync31FromPilar(p.id, p.meta_2027); });
      STATE.data.caja_items.forEach((x) => { if (x.tipo === "Libre") x.sedes_digital = x.sedes; });
      STATE.data.hitos_iso.forEach((h) => { h.avance = 100; });
      $("climaxScenarioLabel").textContent = "Escenario activo: Plan BGC Meta 2027 (Transformación Integral)";
    } else if (mode === "meta2030") {
      STATE.sim.fianzaPct = 32; STATE.sim.detraccPct = 100; STATE.sim.diesel = 16.5; STATE.sim.rendCam = 34; STATE.sim.rendGru = 24; STATE.sim.pctAlq = 35; STATE.sim.proyectos = 4; STATE.sim.divPct = 45; STATE.sim.nuevosContratosM = 10.0;
      STATE.data.pilares_smv.forEach((p) => { p.actual = p.meta_2030; sync31FromPilar(p.id, p.meta_2030); });
      STATE.data.caja_items.forEach((x) => { if (x.tipo === "Libre") x.sedes_digital = x.sedes; });
      STATE.data.hitos_iso.forEach((h) => { h.avance = 100; });
      $("climaxScenarioLabel").textContent = "Escenario activo: Horizonte Estratégico 2030 (Excelencia SMV)";
    }
    syncInputControlsFromState();
    renderSimSmv31Grid();
    recomputeAndRender();
  }

  function renderSimSmv31Grid() {
    const wrap = $("smv31Grid");
    if (!wrap) return;
    wrap.innerHTML = STATE.data.coso_erm_smv.principios_smv_31.map((pr) => `
      <button class="smv-chip ${pr.estado >= 1 ? "done" : ""}" data-smv-num="${pr.num}"><span class="smv-chip-code">${pr.num}</span><span>${pr.titulo}</span></button>
    `).join("");
    wrap.querySelectorAll(".smv-chip").forEach((btn) => {
      btn.addEventListener("click", () => {
        const t = STATE.data.coso_erm_smv.principios_smv_31.find((x) => x.num === btn.dataset.smvNum);
        if (t) { t.estado = t.estado >= 1 ? 0 : 1; syncPilaresFrom31(); renderSimSmv31Grid(); recomputeAndRender(); }
      });
    });
  }

  function buildDynamicControls() {
    const cfWrap = $("fianzaContractList");
    cfWrap.innerHTML = "";
    STATE.data.caja_items.filter((x) => x.tipo === "Carta Fianza").forEach((it) => {
      const checked = STATE.sim.selectedFianzas[it.codigo] !== false;
      const row = document.createElement("div");
      row.className = "contract-row";
      row.innerHTML = `<label><input type="checkbox" data-cf-code="${it.codigo}" ${checked ? "checked" : ""} /><span>${it.detalle.replace("Carta Fianza Contrato ", "")}</span></label><span class="contract-amt">${fmtSoles(it.importe)}</span>`;
      row.querySelector("input").addEventListener("change", (e) => { STATE.sim.selectedFianzas[it.codigo] = e.target.checked; recomputeAndRender(); });
      cfWrap.appendChild(row);
    });

    const jfWrap = $("jefesSlidersContainer");
    jfWrap.innerHTML = "";
    STATE.data.gobernanza.evaluacion_jefes.forEach((ev, idx) => {
      const card = document.createElement("div");
      card.className = "pillar-card";
      card.innerHTML = `<div class="pillar-top"><span class="pillar-name">${ev.competencia} (${ev.peso}%)</span><span class="control-val" id="jfVal_${idx}">${ev.score_sim} / 100</span></div><input type="range" min="40" max="100" step="2" value="${ev.score_sim}" data-jf-idx="${idx}" /><div class="pillar-action">${ev.indicador} · Meta: ${ev.meta}</div>`;
      card.querySelector("input").addEventListener("input", (e) => { STATE.data.gobernanza.evaluacion_jefes[idx].score_sim = Number(e.target.value); recomputeAndRender(); });
      jfWrap.appendChild(card);
    });

    const smvWrap = $("smvSlidersContainer");
    smvWrap.innerHTML = "";
    STATE.data.pilares_smv.forEach((p, idx) => {
      const card = document.createElement("div");
      card.className = "pillar-card";
      card.innerHTML = `<div class="pillar-top"><span class="pillar-name">${p.pilar}</span><span class="badge" id="smvBadge_${idx}">0%</span></div><input type="range" min="0" max="100" step="5" value="${p.actual}" data-smv-idx="${idx}" /><div class="progress-track"><div class="progress-fill" id="smvBar_${idx}"></div></div>`;
      card.querySelector("input").addEventListener("input", (e) => { const v = Number(e.target.value); STATE.data.pilares_smv[idx].actual = v; sync31FromPilar(p.id, v); renderSimSmv31Grid(); recomputeAndRender(); });
      smvWrap.appendChild(card);
    });

    const ffWrap = $("ffSlidersContainer");
    ffWrap.innerHTML = "";
    STATE.data.caja_items.filter((x) => x.tipo === "Libre").forEach((it, idx) => {
      const card = document.createElement("div");
      card.className = "ff-card";
      card.innerHTML = `<div class="pillar-top"><span class="pillar-name">${it.detalle}</span><span class="control-val" id="ffLbl_${idx}">${it.sedes_digital} / ${it.sedes}</span></div><input type="range" min="0" max="${it.sedes}" step="1" value="${it.sedes_digital}" data-ff-code="${it.codigo}" />`;
      card.querySelector("input").addEventListener("input", (e) => { it.sedes_digital = Number(e.target.value); recomputeAndRender(); });
      ffWrap.appendChild(card);
    });
  }

  function syncInputControlsFromState() {
    $("slFianzaPct").value = STATE.sim.fianzaPct;
    $("slDetraccPct").value = STATE.sim.detraccPct;
    $("slComisionBco").value = STATE.sim.comisionBco;
    $("slDiesel").value = STATE.sim.diesel;
    $("slRendCam").value = STATE.sim.rendCam;
    $("slRendGru").value = STATE.sim.rendGru;
    $("slPctAlq").value = STATE.sim.pctAlq;
    $("slProyectos").value = STATE.sim.proyectos;
    $("slDivPct").value = STATE.sim.divPct;
    $("slNuevosContratos").value = STATE.sim.nuevosContratosM;
    $("chkShow2019").checked = STATE.sim.show2019;
    $("chkShow2024").checked = STATE.sim.show2024;
    $("chkShow2025").checked = STATE.sim.show2025;
    $("chkShow2026").checked = STATE.sim.show2026;
  }

  function recomputeAndRender() {
    const calc = computeAll();
    const d = STATE.data;
    const s = STATE.sim;

    const cuadreChip = $("auditCuadreChip");
    if (Math.abs(STATE.cuadre) < 0.02) {
      cuadreChip.textContent = "Cuadre EE.FF.: S/ 0.00 ✓";
      cuadreChip.classList.remove("warn");
    } else {
      cuadreChip.textContent = `Diferencia Balance: ${fmtSoles(STATE.cuadre)}`;
      cuadreChip.classList.add("warn");
    }

    $("navBadgeMod2").textContent = Math.round(calc.comm.shockVar * 100) + "%";
    $("navBadgeMod3").textContent = calc.gov.baseMpc.toFixed(2);
    $("navBadgeMod8").textContent = calc.liq.simLibrePct >= 0.25 ? "Meta 27 ✓" : "Simular";

    const djIngVar = d.dj.ingresos_2024 > 0 ? (d.dj.ingresos_2025 - d.dj.ingresos_2024) / d.dj.ingresos_2024 : 0;
    $("m1CapSocial").textContent = fmtSoles(d.eeff.capital_social);
    $("m1Ing2025").textContent = fmtM(d.dj.ingresos_2025);
    $("m1IngVar").textContent = fmtSignPct(djIngVar);
    $("m1FrentesFianzas").textContent = fmtSoles(calc.liq.baseFianzas);
    $("m1FrentesFF").textContent = fmtSoles(calc.liq.baseLibre);

    upsertChart("chartSocios", {
      type: "doughnut",
      data: {
        labels: d.socios.map((x) => `${x.nombre.split(" ").slice(-2).join(" ")} (${x.pct}%)`),
        datasets: [{ data: d.socios.map((x) => x.pct), backgroundColor: ["#0F2547", "#0D9488", "#2563EB", "#DC2626"], borderColor: "#FFFFFF", borderWidth: 2 }],
      },
      options: commonOptions({ cutout: "58%" }),
    });

    upsertChart("chartFrentes", {
      type: "bar",
      data: {
        labels: d.proyectos_4.map((p) => p.frente.replace(/Frente \d:\s*/, "")),
        datasets: [
          { label: "Cartas Fianza (S/)", data: d.proyectos_4.map((p) => Math.round(p.fianzas)), backgroundColor: "#DC2626", borderRadius: 6 },
          { label: "Fondos Fijos (S/)", data: d.proyectos_4.map((p) => Math.round(p.fondos_fijos)), backgroundColor: "#0D9488", borderRadius: 6 },
        ],
      },
      options: commonOptions({ scales: { x: { stacked: true }, y: { stacked: true, beginAtZero: true, ticks: { callback: (v) => "S/ " + Math.round(v / 1000) + "k" } } } }),
    });

    $("d2PatVal").textContent = fmtM(d.dj.patrimonio_2025);
    $("d2RestVal").textContent = fmtM(calc.liq.baseFianzas + calc.liq.baseDet);
    $("d2LiqReal").textContent = calc.liq.baseLiqRatio.toFixed(2) + "x";
    $("d2YtdVal").textContent = fmtM(calc.comm.ytd26);
    $("d2YtdBadge").textContent = fmtSignPct(calc.comm.ytdVar);
    $("d2YtdComp").textContent = `Ene-${d.meses[calc.comm.n26 - 1].mes.slice(0, 3)} 2025: ${fmtM(calc.comm.ytd25)}`;
    $("d2ShockVal").textContent = fmtSoles0(calc.comm.shock26);
    $("d2ShockBadge").textContent = fmtSignPct(calc.comm.shockVar);
    $("d2EssVal").textContent = fmtSoles0(calc.comm.essOct26);
    $("d2EssBadge").textContent = fmtSignPct(calc.comm.essOctVar);
    $("d2PlameVal").textContent = `${d.plame.oct_2026} trab.`;
    $("d2PlameBadge").textContent = fmtSignPct(calc.comm.plameVar);
    $("d2FlotaMes").textContent = fmtSoles(calc.fleet.baseMes);
    $("d2FlotaAnio").textContent = fmtM(calc.fleet.baseAnio);
    $("d2ItanVal").textContent = fmtSoles0(d.dj.itan_pagado_2026);

    upsertChart("chartDiagDJ", {
      type: "bar",
      data: {
        labels: ["Ingresos Netos", "Activos Netos", "Patrimonio", "Utilidad UAI", "Total Pasivo"],
        datasets: [
          { label: "DJ Anual 2024", data: [d.dj.ingresos_2024, d.dj.activos_2024, d.dj.patrimonio_2024, d.dj.uai_2024, d.dj.pasivo_2024].map((v) => +(v / 1e6).toFixed(2)), backgroundColor: "#93C5FD", borderRadius: 6 },
          { label: "DJ Anual 2025", data: [d.dj.ingresos_2025, d.dj.activos_2025, d.dj.patrimonio_2025, d.dj.uai_2025, d.dj.pasivo_2025].map((v) => +(v / 1e6).toFixed(2)), backgroundColor: "#0F2547", borderRadius: 6 },
        ],
      },
      options: commonOptions({ scales: { y: { beginAtZero: true, ticks: { callback: (v) => "S/ " + v + "M" } } } }),
    });

    upsertChart("chartDiagCaja", {
      type: "doughnut",
      data: {
        labels: ["4 Cartas Fianza (86.67%)", "Detracciones BN (1.33%)", "22 Fondos Fijos Libres (12.00%)"],
        datasets: [{ data: [+calc.liq.baseFianzas.toFixed(2), +calc.liq.baseDet.toFixed(2), +calc.liq.baseLibre.toFixed(2)], backgroundColor: ["#DC2626", "#D97706", "#16A34A"], borderColor: "#FFFFFF", borderWidth: 2 }],
      },
      options: commonOptions({ cutout: "56%" }),
    });

    const mesLabels = d.meses.map((m) => m.mes.slice(0, 3));
    const salesDS = [];
    if (s.show2019) salesDS.push({ label: "2019", data: d.meses.map((m) => +(m.v2019 / 1e6).toFixed(3)), borderColor: "#94A3B8", borderDash: [3, 3], borderWidth: 1.5, tension: 0.1 });
    if (s.show2024) salesDS.push({ label: "2024", data: d.meses.map((m) => +(m.v2024 / 1e6).toFixed(3)), borderColor: "#64748B", borderDash: [5, 4], borderWidth: 1.8, tension: 0.1 });
    if (s.show2025) salesDS.push({ label: "2025", data: d.meses.map((m) => +(m.v2025 / 1e6).toFixed(3)), borderColor: "#2563EB", borderWidth: 2.2, tension: 0.1 });
    if (s.show2026) salesDS.push({ label: "2026", data: d.meses.map((m) => (m.v2026 !== null ? +(m.v2026 / 1e6).toFixed(3) : null)), borderColor: "#DC2626", backgroundColor: "rgba(220,38,38,0.10)", fill: true, borderWidth: 2.8, pointRadius: d.meses.map((m, i) => (i === 8 || i === 9 ? 6.5 : 4)), pointBackgroundColor: d.meses.map((m, i) => (i === 8 || i === 9 ? "#B91C1C" : "#0F2547")), tension: 0.1 });

    upsertChart("chartDiagSales", {
      type: "line",
      data: { labels: mesLabels, datasets: salesDS },
      options: commonOptions({ scales: { y: { beginAtZero: true, ticks: { callback: (v) => "S/ " + v.toFixed(1) + "M" } } } }),
    });

    upsertChart("chartDiagEsSalud", {
      type: "line",
      data: {
        labels: mesLabels,
        datasets: [
          { label: "EsSalud 2024", data: d.meses.map((m) => Math.round(m.e2024)), borderColor: "#94A3B8", borderDash: [4, 4], borderWidth: 1.6 },
          { label: "EsSalud 2025", data: d.meses.map((m) => Math.round(m.e2025)), borderColor: "#2563EB", borderWidth: 2.0 },
          { label: "EsSalud 2026", data: d.meses.map((m) => (m.e2026 !== null ? Math.round(m.e2026) : null)), borderColor: "#DC2626", backgroundColor: "rgba(220,38,38,0.1)", fill: true, borderWidth: 2.5 },
        ],
      },
      options: commonOptions({ scales: { y: { beginAtZero: true, ticks: { callback: (v) => "S/ " + Math.round(v / 1000) + "k" } } } }),
    });

    upsertChart("chartDiagFleet", {
      type: "bar",
      data: {
        labels: ["Camionetas (32 u.)", "Grúas (8 u.)", "Total Flota (40 u.)"],
        datasets: [
          { label: "Alquiler Máquina Seca", data: [calc.fleet.base.camAlqCost, calc.fleet.base.gruAlqCost, calc.fleet.base.totAlqCost].map((v) => Math.round(v)), backgroundColor: "#0F2547", borderRadius: 6 },
          { label: "Diésel @ S/ 16.50/gal", data: [calc.fleet.base.camCombCost, calc.fleet.base.gruCombCost, calc.fleet.base.totCombCost].map((v) => Math.round(v)), backgroundColor: "#D97706", borderRadius: 6 },
        ],
      },
      options: commonOptions({ scales: { x: { stacked: true }, y: { stacked: true, beginAtZero: true, ticks: { callback: (v) => "S/ " + Math.round(v / 1000) + "k" } } } }),
    });

    upsertChart("chartDiagWaterfall", {
      type: "bar",
      data: {
        labels: ["Ventas", "Costo Serv.", "Ut. Bruta", "G. Adm.", "Ut. Oper.", "G. Fin.", "UAI"],
        datasets: [{ label: "S/ M", data: [d.eeff.ventas_netas, d.eeff.costo_servicios, d.eeff.resultado_bruto, d.eeff.gastos_adm, d.eeff.resultado_oper, d.eeff.gastos_fin, d.eeff.uai].map((v) => +(v / 1e6).toFixed(2)), backgroundColor: ["#0F2547", "#DC2626", "#2563EB", "#D97706", "#0D9488", "#64748B", "#15803D"], borderRadius: 6 }],
      },
      options: commonOptions({ plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true, ticks: { callback: (v) => "S/ " + v + "M" } } } }),
    });

    const porterLabels = d.porter.map((x) => {
      const f = x.fuerza.toLowerCase();
      if (f.includes("rivalidad")) return ["Rivalidad", "Sectorial"];
      if (f.includes("clientes")) return ["Poder de", "Clientes"];
      if (f.includes("proveedores")) return ["Poder de", "Proveedores"];
      if (f.includes("nuevos")) return ["Nuevos", "Entrantes"];
      if (f.includes("sustitutos")) return ["Servicios", "Sustitutos"];
      return x.fuerza.split(" ").slice(0, 2);
    });

    upsertChart("chartPorterRadar", {
      type: "radar",
      data: {
        labels: porterLabels,
        datasets: [{ label: "Intensidad (1 a 5)", data: d.porter.map((x) => x.score), borderColor: "#DC2626", backgroundColor: "rgba(220,38,38,0.18)", borderWidth: 2.2, pointRadius: 4 }],
      },
      options: commonOptions({ layout: { padding: 8 }, scales: { r: { min: 0, max: 5, pointLabels: { font: { size: 10.5, weight: "600" } }, ticks: { stepSize: 1, backdropColor: "transparent" } } } }),
    });

    $("m3EfeVal").textContent = calc.strat.efeTot.toFixed(2) + " / 4";
    $("m3EfiVal").textContent = calc.strat.efiTot.toFixed(2) + " / 4";
    $("m3MpcBase").textContent = calc.gov.baseMpc.toFixed(2) + " / 5";

    upsertChart("chartMpcComp", {
      type: "bar",
      data: {
        labels: ["AT Soluciones (Base)", "Elecnor Perú S.A.C.", "Cobra Perú S.A."],
        datasets: [{ label: "Puntaje MPC (1 a 5)", data: [+calc.gov.baseMpc.toFixed(2), +calc.gov.elecnorMpc.toFixed(2), +calc.gov.cobraMpc.toFixed(2)], backgroundColor: ["#D97706", "#0D9488", "#0F2547"], borderRadius: 6 }],
      },
      options: commonOptions({ indexAxis: "y", plugins: { legend: { display: false } }, scales: { x: { min: 0, max: 5 } } }),
    });

    const mpcLabels = d.mpc.map((m) => {
      const f = m.factor.toLowerCase();
      if (f.includes("flota")) return ["Flota", "Operativa"];
      if (f.includes("respaldo")) return ["Respaldo", "Financiero"];
      if (f.includes("gobierno")) return ["Gobierno", "Corporativo"];
      if (f.includes("calidad") || f.includes("iso")) return ["Calidad e", "ISO 9001"];
      if (f.includes("costos") || f.includes("combustible")) return ["Eficiencia", "Costos"];
      if (f.includes("cobertura")) return ["Cobertura", "Regional"];
      if (f.includes("diversificaci")) return ["Diversificación", "Clientes"];
      return m.factor.split(" ").slice(0, 2);
    });

    upsertChart("chartMpcRadar", {
      type: "radar",
      data: {
        labels: mpcLabels,
        datasets: [
          { label: "AT Soluciones", data: d.mpc.map((m) => m.at), borderColor: "#D97706", backgroundColor: "rgba(217,119,6,0.18)", borderWidth: 2.2 },
          { label: "Elecnor Perú", data: d.mpc.map((m) => m.elecnor), borderColor: "#0D9488", backgroundColor: "rgba(13,148,136,0.08)", borderWidth: 1.8 },
          { label: "Cobra Perú", data: d.mpc.map((m) => m.cobra), borderColor: "#0F2547", backgroundColor: "rgba(15,37,71,0.08)", borderWidth: 1.8 },
        ],
      },
      options: commonOptions({ layout: { padding: 10 }, scales: { r: { min: 0, max: 5, pointLabels: { font: { size: 10.5, weight: "600" } }, ticks: { stepSize: 1, backdropColor: "transparent" } } } }),
    });

    $("ermAvgInh").textContent = calc.gov.ermAvgInh.toFixed(1);
    $("ermAvgRes").textContent = calc.gov.ermAvgRes.toFixed(1);

    upsertChart("chartPlanSmvRadar", {
      type: "radar",
      data: {
        labels: ["Pilar I\nDerechos", "Pilar II\nJunta", "Pilar III\nDirectorio", "Pilar IV\nRiesgo", "Pilar V\nTransparencia"],
        datasets: [
          { label: "Diagnóstico Actual (%)", data: STATE.baseData.pilares_smv.map((p) => p.actual), borderColor: "#DC2626", backgroundColor: "rgba(220,38,38,0.18)", borderWidth: 2.2 },
          { label: "Meta 2027 (%)", data: STATE.baseData.pilares_smv.map((p) => p.meta_2027), borderColor: "#0D9488", backgroundColor: "rgba(13,148,136,0.08)", borderDash: [5, 4], borderWidth: 1.8 },
          { label: "Meta 2030 (95%)", data: STATE.baseData.pilares_smv.map((p) => p.meta_2030), borderColor: "#94A3B8", backgroundColor: "transparent", borderDash: [2, 3], borderWidth: 1.3 },
        ],
      },
      options: commonOptions({ scales: { r: { min: 0, max: 100, ticks: { stepSize: 25, backdropColor: "transparent" } } } }),
    });

    const protoOk = calc.liq.simLibrePct >= 0.25;
    $("baLiq").textContent = calc.liq.simLiqRatio.toFixed(2) + "x";
    $("baLiq").classList.toggle("improved", calc.liq.simLiqRatio > 1.33);
    $("baLiqFoot").textContent = `Caja libre: ${fmtPct(calc.liq.simLibrePct)} (+${fmtSoles(calc.liq.capitalLiberado)})`;

    $("baMargen").textContent = fmtPct(calc.fleet.simMargen);
    $("baMargen").classList.toggle("improved", calc.fleet.ahorroAnual > 100);
    $("baFlotaFoot").textContent = `Ahorro anual: ${(calc.fleet.ahorroAnual >= 0 ? "+" : "")}${fmtSoles(calc.fleet.ahorroAnual)}`;

    $("baDiv").textContent = s.divPct.toFixed(1) + "%";
    $("baDiv").classList.toggle("improved", s.divPct >= 25);
    $("baDivFoot").textContent = `Planilla proy.: ${calc.comm.proyJobs} trab. (+${calc.comm.jobsRec})`;

    $("baSmv").textContent = calc.gov.smvAvg.toFixed(1) + "%";
    $("baSmv").classList.toggle("improved", calc.gov.smvAvg >= 70);
    $("baSmvFoot").textContent = `Fondos digitales: ${calc.gov.ffDigCount}/${calc.gov.ffTotSedes} · ISO: ${calc.gov.isoAvg.toFixed(0)}%`;

    $("baMpc").textContent = calc.gov.proyMpc.toFixed(2);
    $("baMpc").classList.toggle("improved", calc.gov.proyMpc > calc.gov.baseMpc + 0.05);

    $("baProto").textContent = protoOk ? "Habilitado ✓" : "Bloqueado";
    $("baProto").classList.toggle("improved", protoOk);
    $("baProtoFoot").textContent = protoOk ? `Caja libre ${fmtPct(calc.liq.simLibrePct)} >= 25.00%` : `Caja libre ${fmtPct(calc.liq.simLibrePct)} < 25.00%`;

    $("valFianzaPct").textContent = s.fianzaPct + "%";
    $("valDetraccPct").textContent = s.detraccPct + "%";
    $("valComisionBco").textContent = s.comisionBco.toFixed(2) + "%";
    $("m1CajaLibreVal").textContent = fmtSoles(calc.liq.simLibre);
    $("m1PctLibreBadge").textContent = fmtPct(calc.liq.simLibrePct);
    $("m1PctLibreBadge").className = "badge " + (protoOk ? "ok" : calc.liq.simLibrePct >= 0.18 ? "amber" : "danger");
    $("m1CajaLibDelta").textContent = `Liberado: +${fmtSoles(calc.liq.capitalLiberado)}`;
    $("m1CajaRestVal").textContent = fmtSoles(calc.liq.simRest);
    $("m1PctRestBadge").textContent = fmtPct(1 - calc.liq.simLibrePct);
    $("m1PctRestBadge").className = "badge " + (1 - calc.liq.simLibrePct <= 0.75 ? "ok" : "danger");
    $("m1LiqVal").textContent = calc.liq.simLiqRatio.toFixed(2) + "x";
    $("m1PasCte").textContent = fmtSoles(calc.liq.pasivoCte);
    $("m1LiqBadge").textContent = calc.liq.simLiqRatio >= 2.5 ? "Sólida" : calc.liq.simLiqRatio >= 1.8 ? "Moderada" : "Estrecha";
    $("m1LiqBadge").className = "badge " + (calc.liq.simLiqRatio >= 2.5 ? "ok" : calc.liq.simLiqRatio >= 1.8 ? "amber" : "danger");
    $("m1CostoBanco").textContent = fmtSoles(calc.liq.costoBancoAnual);
    $("m1CoberturaMeses").textContent = `Cobertura flota: ${calc.liq.coberturaFlotaMeses.toFixed(2)} meses`;
    $("m1ProtoBadge").textContent = protoOk ? "Protocolo >= 25% ✓" : "Protocolo < 25%";
    $("m1ProtoBadge").className = "badge " + (protoOk ? "ok" : "amber");

    const m1Call = $("m1DecisionCallout");
    m1Call.className = "decision-callout " + (protoOk ? "ok" : "danger");
    m1Call.innerHTML = protoOk
      ? `<strong>Meta 2027 Cumplida:</strong> Liberar <strong>${fmtSoles(calc.liq.capitalLiberado)}</strong> eleva la liquidez libre a <strong>${calc.liq.simLiqRatio.toFixed(2)}x</strong> (${fmtPct(calc.liq.simLibrePct)}) y habilita el Protocolo Familiar con comisión de <strong>${fmtSoles(calc.liq.costoBancoAnual)}/año</strong>.`
      : `<strong>Alerta:</strong> El <strong>${fmtPct(1 - calc.liq.simLibrePct)}</strong> de caja sigue restringido (${calc.liq.simLiqRatio.toFixed(2)}x). Migrar al menos 15% de fianzas supera el umbral de 25.00%.`;

    const cfRem = Math.max(0, calc.liq.baseFianzas - calc.liq.fianzaLiberada);
    const detRem = Math.max(0, calc.liq.baseDet - calc.liq.detLiberada);
    upsertChart("chartLiqDonut", {
      type: "doughnut",
      data: { labels: ["Cartas Fianza", "Detracciones BN", "Caja Libre"], datasets: [{ data: [+cfRem.toFixed(2), +detRem.toFixed(2), +calc.liq.simLibre.toFixed(2)], backgroundColor: ["#DC2626", "#D97706", "#16A34A"], borderColor: "#FFFFFF", borderWidth: 2 }] },
      options: commonOptions({ cutout: "58%" }),
    });

    const barLabels = [], barRet = [], barLib = [];
    calc.liq.cfItems.forEach((it) => {
      const lib = s.selectedFianzas[it.codigo] ? it.importe * (s.fianzaPct / 100) : 0;
      barLabels.push(it.detalle.replace("Carta Fianza Contrato ", "CF ").slice(0, 22));
      barRet.push(+(it.importe - lib).toFixed(0));
      barLib.push(+lib.toFixed(0));
    });
    barLabels.push("Detracciones BN", "22 Fondos Fijos");
    barRet.push(+(calc.liq.baseDet - calc.liq.detLiberada).toFixed(0), 0);
    barLib.push(+calc.liq.detLiberada.toFixed(0), +calc.liq.baseLibre.toFixed(0));
    upsertChart("chartLiqBars", {
      type: "bar",
      data: { labels: barLabels, datasets: [{ label: "Restringido (S/)", data: barRet, backgroundColor: "#DC2626", borderRadius: 4 }, { label: "Libre / Liberado (S/)", data: barLib, backgroundColor: "#16A34A", borderRadius: 4 }] },
      options: commonOptions({ indexAxis: "y", scales: { x: { stacked: true, ticks: { callback: (v) => "S/ " + Math.round(v / 1000) + "k" } }, y: { stacked: true } } }),
    });

    $("valDiesel").textContent = "S/ " + s.diesel.toFixed(2);
    $("valRendCam").textContent = s.rendCam.toFixed(1) + " km/gal";
    $("valRendGru").textContent = s.rendGru.toFixed(1) + " km/gal";
    $("valPctAlq").textContent = s.pctAlq + "%";
    $("valProyectos").textContent = s.proyectos + (s.proyectos === 1 ? " frente" : " frentes");
    $("m2TotalMes").textContent = fmtSoles(calc.fleet.simMes);
    $("m2UnidBadge").textContent = calc.fleet.sim.totUnid + " unid.";
    $("m2SplitMes").textContent = `Alq.: ${fmtK(calc.fleet.sim.totAlqCost)} · Diésel: ${fmtK(calc.fleet.sim.totCombCost)}`;
    $("m2TotalAnio").textContent = fmtSoles(calc.fleet.simAnio);
    $("m2PctVentasBadge").textContent = ((calc.fleet.simAnio / d.dj.ingresos_2025) * 100).toFixed(2) + "% ventas";
    $("m2GalMes").textContent = `Consumo: ${calc.fleet.sim.totGal.toFixed(1)} gal/mes`;
    const isSav = calc.fleet.ahorroAnual > 0.5, isCost = calc.fleet.ahorroAnual < -0.5;
    $("m2DeltaAnio").textContent = (isSav ? "+" : "") + fmtSoles(calc.fleet.ahorroAnual);
    $("m2DeltaMes").textContent = `Mensual: ${calc.fleet.deltaMes > 0 ? "+" : ""}${fmtSoles(calc.fleet.deltaMes)}`;
    $("m2DeltaBadge").textContent = isSav ? "Ahorro" : isCost ? "Sobrecosto" : "Base";
    $("m2DeltaBadge").className = "badge " + (isSav ? "ok" : isCost ? "danger" : "neutral");
    $("m2MargenProy").textContent = fmtPct(calc.fleet.simMargen);
    $("m2MargenDelta").textContent = (calc.fleet.margenDeltaPp >= 0 ? "+" : "") + calc.fleet.margenDeltaPp.toFixed(2) + " pp";
    $("m2MargenDelta").className = "badge " + (calc.fleet.margenDeltaPp >= 0 ? "ok" : "danger");

    upsertChart("chartFleetStack", {
      type: "bar",
      data: {
        labels: [`Camionetas (${calc.fleet.sim.camTot} u.)`, `Grúas (${calc.fleet.sim.gruTot} u.)`, `Total (${calc.fleet.sim.totUnid} u.)`],
        datasets: [
          { label: "Alquiler Máquina Seca", data: [calc.fleet.sim.camAlqCost, calc.fleet.sim.gruAlqCost, calc.fleet.sim.totAlqCost].map((v) => Math.round(v)), backgroundColor: "#0F2547", borderRadius: 6 },
          { label: `Diésel @ S/ ${s.diesel.toFixed(2)}/gal`, data: [calc.fleet.sim.camCombCost, calc.fleet.sim.gruCombCost, calc.fleet.sim.totCombCost].map((v) => Math.round(v)), backgroundColor: "#D97706", borderRadius: 6 },
        ],
      },
      options: commonOptions({ scales: { x: { stacked: true }, y: { stacked: true, beginAtZero: true, ticks: { callback: (v) => "S/ " + Math.round(v / 1000) + "k" } } } }),
    });

    const prices = [13, 14.5, 16.5, 18, 20, 22, 24];
    const baseCurve = prices.map((p) => {
      const galBase = calc.fleet.sim.camTot * (d.flota.km_cam / d.flota.rend_cam) + calc.fleet.sim.gruTot * (d.flota.km_gru / d.flota.rend_gru);
      return +((calc.fleet.sim.totAlqCost + galBase * p) * 12 / 1e6).toFixed(3);
    });
    const simCurve = prices.map((p) => +((calc.fleet.sim.totAlqCost + calc.fleet.sim.totGal * p) * 12 / 1e6).toFixed(3));
    upsertChart("chartFleetSens", {
      type: "line",
      data: {
        labels: prices.map((p) => "S/ " + p.toFixed(2)),
        datasets: [
          { label: `Base (${d.flota.rend_cam}/${d.flota.rend_gru})`, data: baseCurve, borderColor: "#DC2626", borderDash: [5, 4], tension: 0.15, pointRadius: 3.5 },
          { label: `Simulado (${s.rendCam}/${s.rendGru})`, data: simCurve, borderColor: "#0D9488", backgroundColor: "rgba(13,148,136,0.12)", fill: true, borderWidth: 2.5, tension: 0.15, pointRadius: 4 },
        ],
      },
      options: commonOptions({ scales: { y: { ticks: { callback: (v) => "S/ " + v.toFixed(2) + "M" } } } }),
    });

    $("valDivPct").textContent = s.divPct + "%";
    $("valNuevosContratos").textContent = `S/ ${s.nuevosContratosM.toFixed(1)}M`;
    $("m3SalesProy").textContent = fmtM(calc.comm.proySales);
    $("m3HidrShare").textContent = `HIDRANDINA: ${(100 - s.divPct).toFixed(1)}%`;
    $("m3JobsRec").textContent = `+${calc.comm.jobsRec} puestos`;
    $("m3PlameTot").textContent = `Planilla: ${calc.comm.proyJobs} trab.`;
    const m3Call = $("m3DecisionCallout");
    m3Call.className = "decision-callout " + (s.divPct >= 25 ? "ok" : "danger");
    m3Call.innerHTML = s.divPct >= 25
      ? `<strong>Meta 2027 Cubierta:</strong> HIDRANDINA baja a <strong>${(100 - s.divPct).toFixed(1)}%</strong> con <strong>S/ ${s.nuevosContratosM.toFixed(1)}M</strong> nuevos y planilla proyectada en <strong>${calc.comm.proyJobs} trabajadores</strong>.`
      : `<strong>Alta Concentración:</strong> Dependencia en <strong>${(100 - s.divPct).toFixed(1)}%</strong>. Impulsar licitaciones en Electro Sur Este, Enosa y Seal hasta >= 25%.`;

    const hidrVal = +(calc.comm.proySales * ((100 - s.divPct) / 100) / 1e6).toFixed(2);
    const otherVal = +(calc.comm.proySales * (s.divPct / 100) / 1e6).toFixed(2);
    upsertChart("chartSimCommMix", {
      type: "doughnut",
      data: { labels: [`HIDRANDINA (${(100 - s.divPct).toFixed(1)}%)`, `Otros Clientes y Minería (${s.divPct.toFixed(1)}%)`], datasets: [{ data: [hidrVal, otherVal], backgroundColor: ["#DC2626", "#0D9488"], borderColor: "#FFFFFF", borderWidth: 2 }] },
      options: commonOptions({ cutout: "56%" }),
    });

    $("m4SmvSem").textContent = `${calc.gov.smvAvg.toFixed(1)}% · ${calc.gov.smvStatus}`;
    $("m4SmvSem").className = "badge " + (calc.gov.smvAvg >= 70 ? "ok" : calc.gov.smvAvg >= 40 ? "amber" : "danger");
    $("m4SmvCount").textContent = `${calc.gov.smv31Done} / 31`;
    $("m4FfSem").textContent = `${calc.gov.ffDigCount} / ${calc.gov.ffTotSedes}`;
    $("m4FfSem").className = "badge " + (calc.gov.ffDigPct >= 90 ? "ok" : calc.gov.ffDigPct >= 45 ? "amber" : "danger");

    d.pilares_smv.forEach((p, idx) => {
      const b = $("smvBadge_" + idx), bar = $("smvBar_" + idx), inp = document.querySelector(`[data-smv-idx="${idx}"]`);
      if (inp && Number(inp.value) !== p.actual) inp.value = p.actual;
      const cls = p.actual >= 70 ? "ok" : p.actual >= 40 ? "amber" : "danger";
      const col = p.actual >= 70 ? "#16A34A" : p.actual >= 40 ? "#D97706" : "#DC2626";
      if (b) { b.textContent = p.actual + "%"; b.className = "badge " + cls; }
      if (bar) { bar.style.width = p.actual + "%"; bar.style.background = col; }
    });
    calc.liq.freeItems.forEach((it, idx) => {
      const lbl = $("ffLbl_" + idx), inp = document.querySelector(`[data-ff-code="${it.codigo}"]`);
      if (inp && Number(inp.value) !== it.sedes_digital) inp.value = it.sedes_digital;
      if (lbl) lbl.textContent = `${it.sedes_digital} / ${it.sedes}`;
    });

    upsertChart("chartGovRadar", {
      type: "radar",
      data: {
        labels: ["P1 Derechos", "P2 Junta", "P3 Directorio", "P4 Riesgo", "P5 Transp."],
        datasets: [
          { label: "Simulado (%)", data: d.pilares_smv.map((p) => p.actual), borderColor: "#0F2547", backgroundColor: "rgba(15,37,71,0.22)", borderWidth: 2.3 },
          { label: "Meta 2027 (%)", data: d.pilares_smv.map((p) => p.meta_2027), borderColor: "#0D9488", borderDash: [5, 4], backgroundColor: "transparent", borderWidth: 1.8 },
        ],
      },
      options: commonOptions({ scales: { r: { min: 0, max: 100, ticks: { stepSize: 25, backdropColor: "transparent" } } } }),
    });

    d.gobernanza.evaluacion_jefes.forEach((ev, idx) => { const lbl = $("jfVal_" + idx); if (lbl) lbl.textContent = `${ev.score_sim} / 100`; });
    const jSc = calc.gov.jefesScore;
    $("jefesScoreBadge").textContent = `${jSc.toFixed(1)} / 100`;
    $("jefesScoreBadge").className = "badge " + (jSc >= 85 ? "ok" : jSc >= 75 ? "amber" : "danger");
    const jCall = $("jefesCallout");
    jCall.className = "decision-callout " + (jSc >= 85 ? "ok" : jSc >= 75 ? "amber" : "danger");
    jCall.innerHTML = jSc >= 85 ? `<strong>Bono 100% (${jSc.toFixed(1)}/100):</strong> Cumplimiento sobresaliente en SLA, SST, GPS y rendición digital.` : jSc >= 75 ? `<strong>Desempeño Aceptable (${jSc.toFixed(1)}/100):</strong> Reforzar rendimiento GPS y cierre semanal de fondos.` : `<strong>Plan de Mejora (${jSc.toFixed(1)}/100):</strong> Supervisión directa del Comité de Operaciones a 60 días.`;

    upsertChart("chartJefesRadar", {
      type: "radar",
      data: {
        labels: ["SLA (25%)", "SST (25%)", "Flota/GPS (20%)", "Fondos (15%)", "Ética (15%)"],
        datasets: [
          { label: "Puntaje Simulado", data: d.gobernanza.evaluacion_jefes.map((x) => x.score_sim), borderColor: "#0F2547", backgroundColor: "rgba(15,37,71,0.22)", borderWidth: 2.2 },
          { label: "Estándar Bono (85)", data: [85, 85, 85, 85, 85], borderColor: "#16A34A", borderDash: [4, 4], backgroundColor: "transparent", borderWidth: 1.6 },
        ],
      },
      options: commonOptions({ scales: { r: { min: 0, max: 100, ticks: { stepSize: 20, backdropColor: "transparent" } } } }),
    });

    return calc;
  }

  function switchView(viewId) {
    const meta = MODULES.find((m) => m.id === viewId) || MODULES[0];
    STATE.activeView = meta.id;
    document.querySelectorAll(".nav-item").forEach((btn) => {
      const act = btn.dataset.view === meta.id;
      btn.classList.toggle("active", act);
      btn.setAttribute("aria-selected", act ? "true" : "false");
    });
    document.querySelectorAll(".view-section").forEach((sec) => {
      sec.classList.toggle("active", sec.id === "view-" + meta.id);
    });
    document.querySelectorAll(".act-step").forEach((st) => {
      const a = Number(st.dataset.jumpAct);
      st.classList.toggle("active", a === meta.act);
      st.classList.toggle("done", a < meta.act);
    });
    const actHints = {
      1: "Acto I · Diagnóstico real en cifras (EE.FF. y SUNAT)",
      2: "Acto II · Propuesta integral de Buen Gobierno Corporativo",
      3: "Acto III · Simulación en vivo del Directorio y Cierre",
    };
    const hintEl = $("actContextHint");
    if (hintEl) hintEl.textContent = actHints[meta.act] || "";
    $("viewTitle").textContent = meta.title;
    $("modStepCounter").textContent = `${meta.step} / ${MODULES.length}`;
    $("btnPrevMod").disabled = meta.step <= 1;
    $("btnNextMod").disabled = meta.step >= MODULES.length;
    $("sidebar").classList.remove("open");
    resizeAllCharts();
  }

  function switchSubTab(modId, subId) {
    const sec = $("view-" + modId);
    if (!sec) return;
    sec.querySelectorAll(".subtab-btn").forEach((b) => b.classList.toggle("active", b.dataset.sub === subId));
    sec.querySelectorAll(".subview").forEach((sv) => sv.classList.toggle("active", sv.id === "sub-" + subId));
    resizeAllCharts();
  }

  function handleExcelFile(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const res = parseExcelBuffer(ev.target.result, STATE.baseData);
        STATE.data = res.data;
        STATE.cuadre = res.cuadre;
        STATE.sim.fianzaPct = res.data.simulacion_caja_default.pct_fianza_banco || 0;
        STATE.sim.detraccPct = res.data.simulacion_caja_default.pct_detraccion_lib || 0;
        STATE.sim.comisionBco = res.data.simulacion_caja_default.comision_banco_anual || 2.25;
        STATE.sim.diesel = res.data.flota.precio_diesel;
        STATE.sim.rendCam = res.data.flota.rend_cam;
        STATE.sim.rendGru = res.data.flota.rend_gru;
        STATE.sim.pctAlq = Math.round(res.data.flota.pct_alquilado * 100);
        STATE.sim.proyectos = res.data.flota.proyectos;
        STATE.sim.divPct = Math.round(res.data.plame.pct_fuera_hidrandina_actual);
        renderAllStaticSections();
        buildDynamicControls();
        syncInputControlsFromState();
        recomputeAndRender();
        showToast("Excel cargado correctamente", `${file.name} (${res.schemaName}) · Cuadre EE.FF.: ${fmtSoles(res.cuadre)}`, "ok");
      } catch (err) {
        showToast("Error al leer el archivo Excel", err.message || String(err), "danger");
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function resetAll() {
    STATE.data = deepClone(STATE.baseData);
    STATE.cuadre = 0;
    applyMasterScenario("base");
    renderAllStaticSections();
    buildDynamicControls();
    syncInputControlsFromState();
    recomputeAndRender();
    showToast("Datos base restaurados", "Línea base verificada restablecida.", "info");
  }

  function renderAllStaticSections() {
    renderMod1Static();
    renderMod3Static();
    renderMod4Static();
    renderMod5Static();
    renderMod6Static();
    renderMod7Static();
    renderMod8Static();
  }

  function bindEvents() {
    document.querySelectorAll(".nav-item").forEach((btn) => btn.addEventListener("click", () => switchView(btn.dataset.view)));
    document.querySelectorAll(".act-step").forEach((btn) => btn.addEventListener("click", () => switchView(btn.dataset.jumpMod)));

    document.querySelectorAll(".subtab-bar").forEach((bar) => {
      const modId = bar.dataset.mod;
      bar.querySelectorAll(".subtab-btn").forEach((btn) => btn.addEventListener("click", () => switchSubTab(modId, btn.dataset.sub)));
    });

    document.querySelectorAll("[data-open-table]").forEach((btn) => {
      btn.addEventListener("click", () => openReferenceTable(btn.dataset.openTable));
    });

    $("btnPrevMod").addEventListener("click", () => { const i = MODULES.findIndex((m) => m.id === STATE.activeView); if (i > 0) switchView(MODULES[i - 1].id); });
    $("btnNextMod").addEventListener("click", () => { const i = MODULES.findIndex((m) => m.id === STATE.activeView); if (i < MODULES.length - 1) switchView(MODULES[i + 1].id); });

    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") { closeModal(); return; }
      const tag = (e.target && e.target.tagName) || "";
      if (tag === "INPUT" || tag === "SELECT" || tag === "TEXTAREA") return;
      if (e.key === "ArrowLeft") $("btnPrevMod").click();
      if (e.key === "ArrowRight") $("btnNextMod").click();
    });

    $("btnProjector").addEventListener("click", () => {
      const active = document.documentElement.classList.toggle("projector-mode");
      $("btnProjector").classList.toggle("is-active", active);
      resizeAllCharts();
    });

    $("btnFullscreen").addEventListener("click", () => {
      if (!document.fullscreenElement) { if (document.documentElement.requestFullscreen) document.documentElement.requestFullscreen().catch(() => {}); }
      else if (document.exitFullscreen) document.exitFullscreen().catch(() => {});
    });

    function toggleSidebar() {
      const isMobile = window.innerWidth <= 980;
      const shell = $("appShell"), sidebar = $("sidebar"), lbl = $("menuToggleLabel");
      if (isMobile) {
        const open = sidebar.classList.toggle("open");
        if (lbl) lbl.textContent = open ? "Ocultar panel" : "Mostrar panel";
      } else {
        const hidden = shell.classList.toggle("sidebar-hidden");
        if (lbl) lbl.textContent = hidden ? "Mostrar panel" : "Ocultar panel";
        setTimeout(resizeAllCharts, 250);
      }
    }
    $("menuToggle").addEventListener("click", toggleSidebar);
    $("sidebarCloseBtn").addEventListener("click", toggleSidebar);

    document.querySelectorAll("[data-map-layer]").forEach((btn) => {
      btn.addEventListener("click", () => {
        STATE.ui.mapLayer = btn.dataset.mapLayer;
        STATE.ui.mapZoomCusco = false;
        if (STATE.ui.mapLayer === "activos") STATE.ui.mapExpId = null;
        syncMapLayerButtons();
        renderPeruMapDetail();
      });
    });

    $("btnMapZoomCusco").addEventListener("click", () => {
      STATE.ui.mapZoomCusco = !STATE.ui.mapZoomCusco;
      if (STATE.ui.mapZoomCusco && STATE.ui.mapFrontIdx === 0) { STATE.ui.mapExpId = null; STATE.ui.mapFrontIdx = 2; }
      renderPeruMapDetail();
    });

    $("modalCloseBtn").addEventListener("click", closeModal);
    $("detailModal").addEventListener("click", (e) => { if (e.target === $("detailModal")) closeModal(); });

    $("btnResetAll").addEventListener("click", resetAll);
    $("btnPrint").addEventListener("click", () => window.print());
    $("btnExportExcel").addEventListener("click", () => { exportScenarioExcel(STATE, computeAll()); showToast("Escenario exportado", "Se descargó 'Escenario_Simulado_AT_Soluciones.xlsx'.", "ok"); });
    $("excelFileInput").addEventListener("change", (e) => { if (e.target.files && e.target.files[0]) { handleExcelFile(e.target.files[0]); e.target.value = ""; } });

    let dragCounter = 0;
    const overlay = $("dropOverlay");
    window.addEventListener("dragenter", (e) => { e.preventDefault(); dragCounter++; overlay.classList.add("visible"); });
    window.addEventListener("dragleave", (e) => { e.preventDefault(); dragCounter--; if (dragCounter <= 0) { dragCounter = 0; overlay.classList.remove("visible"); } });
    window.addEventListener("dragover", (e) => e.preventDefault());
    window.addEventListener("drop", (e) => { e.preventDefault(); dragCounter = 0; overlay.classList.remove("visible"); if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) handleExcelFile(e.dataTransfer.files[0]); });

    $("chkShow2019").addEventListener("change", (e) => { STATE.sim.show2019 = e.target.checked; recomputeAndRender(); });
    $("chkShow2024").addEventListener("change", (e) => { STATE.sim.show2024 = e.target.checked; recomputeAndRender(); });
    $("chkShow2025").addEventListener("change", (e) => { STATE.sim.show2025 = e.target.checked; recomputeAndRender(); });
    $("chkShow2026").addEventListener("change", (e) => { STATE.sim.show2026 = e.target.checked; recomputeAndRender(); });

    document.querySelectorAll("[data-flow-id]").forEach((btn) => {
      btn.addEventListener("click", () => { document.querySelectorAll("[data-flow-id]").forEach((b) => b.classList.remove("active")); btn.classList.add("active"); STATE.ui.flowId = btn.dataset.flowId; renderFlowViewer(); });
    });
    function openCurrentFlowModal() { const fl = STATE.data.procesos_coso.flujogramas.find((x) => x.id === STATE.ui.flowId) || STATE.data.procesos_coso.flujogramas[0]; openImageModal(fl.titulo, fl.resumen, fl.img); }
    $("btnZoomFlow").addEventListener("click", openCurrentFlowModal);
    $("flowImgFrame").addEventListener("click", openCurrentFlowModal);

    document.querySelectorAll("[data-coso-filter]").forEach((btn) => {
      btn.addEventListener("click", () => { document.querySelectorAll("[data-coso-filter]").forEach((b) => b.classList.remove("active")); btn.classList.add("active"); STATE.ui.cosoFilter = btn.dataset.cosoFilter; STATE.ui.cosoHighlight = ""; renderCosoMatrix(); });
    });

    document.querySelectorAll("[data-fc-mode]").forEach((btn) => {
      btn.addEventListener("click", () => {
        document.querySelectorAll("[data-fc-mode]").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        $("panelFodaCruzado").style.display = btn.dataset.fcMode === "foda" ? "block" : "none";
        $("panelCame24").style.display = btn.dataset.fcMode === "came" ? "block" : "none";
      });
    });

    document.querySelectorAll("[data-came-axis]").forEach((btn) => {
      btn.addEventListener("click", () => { document.querySelectorAll("[data-came-axis]").forEach((b) => b.classList.remove("active")); btn.classList.add("active"); STATE.ui.cameAxis = btn.dataset.cameAxis; renderCameTable(); });
    });
    $("cameSearchInput").addEventListener("input", (e) => { STATE.ui.cameQuery = e.target.value; renderCameTable(); });

    document.querySelectorAll("[data-kpi-filter]").forEach((btn) => {
      btn.addEventListener("click", () => { document.querySelectorAll("[data-kpi-filter]").forEach((b) => b.classList.remove("active")); btn.classList.add("active"); STATE.ui.kpiFilter = btn.dataset.kpiFilter; renderKpisTable(); });
    });

    document.querySelectorAll("[data-org-mode]").forEach((btn) => {
      btn.addEventListener("click", () => { document.querySelectorAll("[data-org-mode]").forEach((b) => b.classList.remove("active")); btn.classList.add("active"); STATE.ui.orgMode = btn.dataset.orgMode; renderOrganigram(); });
    });

    function openCubeModal() { openImageModal("Cubo COSO II / ERM", "8 componentes oficiales de gestión integral de riesgos.", "assets/fig_12_1_cubo_coso_erm.png"); }
    $("btnZoomCosoCube").addEventListener("click", openCubeModal);
    $("cosoThumbImg").addEventListener("click", openCubeModal);

    document.querySelectorAll("[data-erm-mode]").forEach((btn) => {
      btn.addEventListener("click", () => { document.querySelectorAll("[data-erm-mode]").forEach((b) => b.classList.remove("active")); btn.classList.add("active"); STATE.ui.ermMode = btn.dataset.ermMode; renderHeatmap5x5(); });
    });

    document.querySelectorAll("[data-psmv-pf]").forEach((btn) => {
      btn.addEventListener("click", () => { document.querySelectorAll("[data-psmv-pf]").forEach((b) => b.classList.remove("active")); btn.classList.add("active"); STATE.ui.planSmvFilter = btn.dataset.psmvPf; renderPlanSmv31(); });
    });

    document.querySelectorAll("[data-master-sc]").forEach((btn) => {
      btn.addEventListener("click", () => applyMasterScenario(btn.dataset.masterSc));
    });

    document.querySelectorAll("[data-close-tab]").forEach((btn) => {
      btn.addEventListener("click", () => {
        document.querySelectorAll("[data-close-tab]").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        const isRec = btn.dataset.closeTab === "recs";
        $("recsGrid").style.display = isRec ? "grid" : "none";
        $("recFilterBar").style.display = isRec ? "flex" : "none";
        $("conclusionesList").style.display = isRec ? "none" : "grid";
      });
    });

    document.querySelectorAll("[data-rec-filter]").forEach((btn) => {
      btn.addEventListener("click", () => { document.querySelectorAll("[data-rec-filter]").forEach((b) => b.classList.remove("active")); btn.classList.add("active"); STATE.ui.recFilter = btn.dataset.recFilter; renderRecommendations(); });
    });

    document.querySelectorAll("[data-subsim]").forEach((btn) => btn.addEventListener("click", () => switchSubSim(btn.dataset.subsim)));

    $("slFianzaPct").addEventListener("input", (e) => { STATE.sim.fianzaPct = Number(e.target.value); recomputeAndRender(); });
    $("slDetraccPct").addEventListener("input", (e) => { STATE.sim.detraccPct = Number(e.target.value); recomputeAndRender(); });
    $("slComisionBco").addEventListener("input", (e) => { STATE.sim.comisionBco = Number(e.target.value); recomputeAndRender(); });
    document.querySelectorAll("[data-liq-preset]").forEach((btn) => {
      btn.addEventListener("click", () => {
        document.querySelectorAll("[data-liq-preset]").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        const p = btn.dataset.liqPreset;
        Object.keys(STATE.sim.selectedFianzas).forEach((k) => { STATE.sim.selectedFianzas[k] = true; });
        document.querySelectorAll("[data-cf-code]").forEach((c) => { c.checked = true; });
        if (p === "base") { STATE.sim.fianzaPct = 0; STATE.sim.detraccPct = 0; }
        if (p === "meta2027") { STATE.sim.fianzaPct = 15; STATE.sim.detraccPct = 100; }
        if (p === "meta2030") { STATE.sim.fianzaPct = 32; STATE.sim.detraccPct = 100; }
        if (p === "fullbank") { STATE.sim.fianzaPct = 75; STATE.sim.detraccPct = 100; }
        syncInputControlsFromState(); recomputeAndRender();
      });
    });

    $("slDiesel").addEventListener("input", (e) => { STATE.sim.diesel = Number(e.target.value); recomputeAndRender(); });
    $("slRendCam").addEventListener("input", (e) => { STATE.sim.rendCam = Number(e.target.value); recomputeAndRender(); });
    $("slRendGru").addEventListener("input", (e) => { STATE.sim.rendGru = Number(e.target.value); recomputeAndRender(); });
    $("slPctAlq").addEventListener("input", (e) => { STATE.sim.pctAlq = Number(e.target.value); recomputeAndRender(); });
    $("slProyectos").addEventListener("input", (e) => { STATE.sim.proyectos = Number(e.target.value); recomputeAndRender(); });
    document.querySelectorAll("[data-fleet-preset]").forEach((btn) => {
      btn.addEventListener("click", () => {
        document.querySelectorAll("[data-fleet-preset]").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        const p = btn.dataset.fleetPreset;
        if (p === "base") { STATE.sim.diesel = 16.5; STATE.sim.rendCam = 30; STATE.sim.rendGru = 20; STATE.sim.pctAlq = 50; STATE.sim.proyectos = 4; }
        if (p === "gps2027") { STATE.sim.diesel = 16.5; STATE.sim.rendCam = 32; STATE.sim.rendGru = 22; STATE.sim.pctAlq = 50; STATE.sim.proyectos = 4; }
        if (p === "gps2030") { STATE.sim.diesel = 16.5; STATE.sim.rendCam = 34; STATE.sim.rendGru = 24; STATE.sim.pctAlq = 35; STATE.sim.proyectos = 4; }
        if (p === "shock") { STATE.sim.diesel = 20.0; STATE.sim.rendCam = 30; STATE.sim.rendGru = 20; STATE.sim.pctAlq = 50; STATE.sim.proyectos = 4; }
        syncInputControlsFromState(); recomputeAndRender();
      });
    });

    $("slDivPct").addEventListener("input", (e) => { STATE.sim.divPct = Number(e.target.value); recomputeAndRender(); });
    $("slNuevosContratos").addEventListener("input", (e) => { STATE.sim.nuevosContratosM = Number(e.target.value); recomputeAndRender(); });

    document.querySelectorAll("[data-gov-preset]").forEach((btn) => {
      btn.addEventListener("click", () => {
        document.querySelectorAll("[data-gov-preset]").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        const p = btn.dataset.govPreset;
        if (p === "base") { STATE.data.coso_erm_smv.principios_smv_31 = deepClone(STATE.baseData.coso_erm_smv.principios_smv_31); syncPilaresFrom31(); STATE.data.caja_items.forEach((x) => { if (x.tipo === "Libre") x.sedes_digital = 0; }); }
        else if (p === "q2") { [57, 57, 50, 33, 50].forEach((v, i) => { STATE.data.pilares_smv[i].actual = v; sync31FromPilar(STATE.data.pilares_smv[i].id, v); }); STATE.data.caja_items.forEach((x) => { if (x.tipo === "Libre") x.sedes_digital = Math.ceil(x.sedes * 0.7); }); }
        else if (p === "meta2027") { STATE.data.pilares_smv.forEach((x) => { x.actual = x.meta_2027; sync31FromPilar(x.id, x.meta_2027); }); STATE.data.caja_items.forEach((x) => { if (x.tipo === "Libre") x.sedes_digital = x.sedes; }); }
        else if (p === "meta2030") { STATE.data.pilares_smv.forEach((x) => { x.actual = x.meta_2030; sync31FromPilar(x.id, x.meta_2030); }); STATE.data.caja_items.forEach((x) => { if (x.tipo === "Libre") x.sedes_digital = x.sedes; }); }
        renderSimSmv31Grid(); recomputeAndRender();
      });
    });
  }

  document.addEventListener("DOMContentLoaded", () => {
    renderAllStaticSections();
    buildDynamicControls();
    syncInputControlsFromState();
    bindEvents();
    switchView("mod1");
    recomputeAndRender();
  });
})();
