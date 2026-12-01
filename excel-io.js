(function (global) {
  "use strict";

  function deepClone(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  function num(val, fallback) {
    if (val === null || val === undefined || val === "") return fallback;
    if (typeof val === "number" && !Number.isNaN(val)) return val;
    const cleaned = String(val).replace(/S\/|\s|,/g, "").replace("%", "");
    const parsed = parseFloat(cleaned);
    return Number.isNaN(parsed) ? fallback : parsed;
  }

  function sheetRows(wb, name) {
    const ws = wb.Sheets[name];
    if (!ws) return [];
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  }

  function cellVal(wb, sheetName, addr, fallback) {
    const ws = wb.Sheets[sheetName];
    if (!ws || !ws[addr]) return fallback;
    return num(ws[addr].v, fallback);
  }

  function indexByCode(rows, codeCol) {
    const map = {};
    for (const r of rows) {
      if (!r || r[codeCol] === null || r[codeCol] === undefined) continue;
      const key = String(r[codeCol]).trim().toUpperCase();
      if (key) map[key] = r;
    }
    return map;
  }

  function parseWebTemplate(wb, baseData) {
    const d = deepClone(baseData);
    const warnings = [];
    const hasExtended = Boolean(wb.Sheets["07_Socios_Organos_Comites"] || wb.Sheets["08_EFE_EFI_FODA_CAME"] || wb.Sheets["09_COSO_ERM_y_31_SMV"]);

    const r1 = sheetRows(wb, "01_KPIs_y_EEFF");
    if (r1.length) {
      const m1 = indexByCode(r1, 0);
      const getC = (code, fb) => (m1[code] ? num(m1[code][2], fb) : fb);
      d.eeff.caja_bancos = getC("CAJA_BANCOS", d.eeff.caja_bancos);
      d.eeff.cxc = getC("CXC_COMERCIALES", d.eeff.cxc);
      d.eeff.otros_act_cte = getC("OTROS_ACT_CTE", d.eeff.otros_act_cte);
      d.eeff.activo_cte = d.eeff.caja_bancos + d.eeff.cxc + d.eeff.otros_act_cte;
      d.eeff.leasing_nota02 = getC("LEASING_NOTA02", d.eeff.leasing_nota02);
      d.eeff.ime_nota03 = getC("IME_NOTA03", d.eeff.ime_nota03);
      d.eeff.deprec_nota04 = getC("DEPREC_NOTA04", d.eeff.deprec_nota04);
      d.eeff.otros_act_no_cte = getC("OTROS_ACT_NO_CTE", d.eeff.otros_act_no_cte);
      d.eeff.total_activo = +(d.eeff.activo_cte + d.eeff.leasing_nota02 + d.eeff.ime_nota03 + d.eeff.deprec_nota04 + d.eeff.otros_act_no_cte).toFixed(2);

      d.eeff.cxp_tributos = getC("CXP_TRIBUTOS", d.eeff.cxp_tributos);
      d.eeff.otras_cxp_cte = getC("OTRAS_CXP_CTE", d.eeff.otras_cxp_cte);
      d.eeff.pasivo_cte = +(d.eeff.cxp_tributos + d.eeff.otras_cxp_cte).toFixed(2);
      d.eeff.pasivo_no_cte = getC("PASIVO_NO_CTE", d.eeff.pasivo_no_cte);
      d.eeff.total_pasivo = +(d.eeff.pasivo_cte + d.eeff.pasivo_no_cte).toFixed(2);

      d.eeff.ventas_netas = getC("VENTAS_NETAS_OCT25", d.eeff.ventas_netas);
      d.eeff.costo_servicios = Math.abs(getC("COSTO_SERVICIOS", d.eeff.costo_servicios));
      d.eeff.resultado_bruto = +(d.eeff.ventas_netas - d.eeff.costo_servicios).toFixed(2);
      d.eeff.gastos_adm = Math.abs(getC("GASTOS_ADM", d.eeff.gastos_adm));
      d.eeff.resultado_oper = +(d.eeff.resultado_bruto - d.eeff.gastos_adm).toFixed(2);
      d.eeff.gastos_fin = Math.abs(getC("GASTOS_FIN", d.eeff.gastos_fin));
      d.eeff.uai = +(d.eeff.resultado_oper - d.eeff.gastos_fin).toFixed(2);

      d.eeff.capital_social = getC("CAPITAL_SOCIAL", d.eeff.capital_social);
      d.eeff.resultados_acum = getC("RESULTADOS_ACUM", d.eeff.resultados_acum);
      d.eeff.resultado_periodo = d.eeff.uai;
      d.eeff.total_patrimonio = +(d.eeff.capital_social + d.eeff.resultados_acum + d.eeff.resultado_periodo).toFixed(2);

      if (m1["DJ_INGRESOS"]) { d.dj.ingresos_2024 = num(m1["DJ_INGRESOS"][2], d.dj.ingresos_2024); d.dj.ingresos_2025 = num(m1["DJ_INGRESOS"][3], d.dj.ingresos_2025); }
      if (m1["DJ_ACTIVOS"]) { d.dj.activos_2024 = num(m1["DJ_ACTIVOS"][2], d.dj.activos_2024); d.dj.activos_2025 = num(m1["DJ_ACTIVOS"][3], d.dj.activos_2025); }
      if (m1["DJ_PASIVO"]) { d.dj.pasivo_2024 = num(m1["DJ_PASIVO"][2], d.dj.pasivo_2024); d.dj.pasivo_2025 = num(m1["DJ_PASIVO"][3], d.dj.pasivo_2025); }
      if (m1["DJ_PATRIMONIO"]) { d.dj.patrimonio_2024 = num(m1["DJ_PATRIMONIO"][2], d.dj.patrimonio_2024); d.dj.patrimonio_2025 = num(m1["DJ_PATRIMONIO"][3], d.dj.patrimonio_2025); }
      if (m1["DJ_UAI"]) { d.dj.uai_2024 = num(m1["DJ_UAI"][2], d.dj.uai_2024); d.dj.uai_2025 = num(m1["DJ_UAI"][3], d.dj.uai_2025); }
      if (m1["ITAN_2026"]) { d.dj.itan_pagado_2026 = num(m1["ITAN_2026"][3], d.dj.itan_pagado_2026); }
    }

    const r2 = sheetRows(wb, "02_Caja_y_Fianzas");
    if (r2.length) {
      const m2 = indexByCode(r2, 0);
      for (const item of d.caja_items) {
        const row = m2[item.codigo];
        if (row) {
          item.importe = num(row[5], item.importe);
          if (row[4] !== null && row[4] !== "") item.sedes = Math.round(num(row[4], item.sedes));
        }
      }
      if (m2["SIM_PCT_FIANZA"]) {
        const raw = num(m2["SIM_PCT_FIANZA"][2], 0);
        d.simulacion_caja_default.pct_fianza_banco = raw <= 1 ? Math.round(raw * 100) : Math.round(raw);
      }
      if (m2["SIM_PCT_DETRACC"]) {
        const raw = num(m2["SIM_PCT_DETRACC"][2], 0);
        d.simulacion_caja_default.pct_detraccion_lib = raw <= 1 ? Math.round(raw * 100) : Math.round(raw);
      }
      if (m2["SIM_COMISION_BCO"]) {
        const raw = num(m2["SIM_COMISION_BCO"][2], 0.0225);
        d.simulacion_caja_default.comision_banco_anual = raw <= 0.25 ? +(raw * 100).toFixed(2) : +raw.toFixed(2);
      }
    }

    const r3 = sheetRows(wb, "03_Parametros_Flota");
    if (r3.length) {
      const m3 = indexByCode(r3, 0);
      if (m3["FL_PROYECTOS"]) d.flota.proyectos = Math.max(1, Math.round(num(m3["FL_PROYECTOS"][2], d.flota.proyectos)));
      if (m3["FL_UNID_FRENTE"]) {
        d.flota.cam_por_proyecto = Math.round(num(m3["FL_UNID_FRENTE"][2], d.flota.cam_por_proyecto));
        d.flota.gru_por_proyecto = Math.round(num(m3["FL_UNID_FRENTE"][3], d.flota.gru_por_proyecto));
      }
      if (m3["FL_PCT_ALQ"]) {
        const raw = num(m3["FL_PCT_ALQ"][2], d.flota.pct_alquilado);
        d.flota.pct_alquilado = raw > 1 ? raw / 100 : raw;
      }
      if (m3["FL_TARIFA_ALQ"]) {
        d.flota.tarifa_cam = num(m3["FL_TARIFA_ALQ"][2], d.flota.tarifa_cam);
        d.flota.tarifa_gru = num(m3["FL_TARIFA_ALQ"][3], d.flota.tarifa_gru);
      }
      if (m3["FL_KM_MES"]) {
        d.flota.km_cam = num(m3["FL_KM_MES"][2], d.flota.km_cam);
        d.flota.km_gru = num(m3["FL_KM_MES"][3], d.flota.km_gru);
      }
      if (m3["FL_RENDIMIENTO"]) {
        d.flota.rend_cam = num(m3["FL_RENDIMIENTO"][2], d.flota.rend_cam);
        d.flota.rend_gru = num(m3["FL_RENDIMIENTO"][3], d.flota.rend_gru);
      }
      if (m3["FL_PRECIO_DIESEL"]) {
        d.flota.precio_diesel = num(m3["FL_PRECIO_DIESEL"][2], d.flota.precio_diesel);
      }
    }

    const r4 = sheetRows(wb, "04_Ventas_EsSalud_Planilla");
    if (r4.length) {
      const m4 = indexByCode(r4, 0);
      for (const m of d.meses) {
        const row = m4[m.mes.toUpperCase()];
        if (row) {
          m.v2019 = num(row[1], m.v2019);
          m.v2024 = num(row[2], m.v2024);
          m.v2025 = num(row[3], m.v2025);
          m.v2026 = row[4] === null || row[4] === "" ? null : num(row[4], m.v2026);
          m.e2019 = num(row[5], m.e2019);
          m.e2024 = num(row[6], m.e2024);
          m.e2025 = num(row[7], m.e2025);
          m.e2026 = row[8] === null || row[8] === "" ? null : num(row[8], m.e2026);
        }
      }
      if (m4["PLAME_OCT"]) {
        d.plame.oct_2025 = Math.round(num(m4["PLAME_OCT"][2], d.plame.oct_2025));
        d.plame.oct_2026 = Math.round(num(m4["PLAME_OCT"][4], d.plame.oct_2026));
      }
      if (m4["DIVERSIF_PCT"]) {
        const pAct = num(m4["DIVERSIF_PCT"][2], 0.1);
        const p27 = num(m4["DIVERSIF_PCT"][3], 0.25);
        const p30 = num(m4["DIVERSIF_PCT"][4], 0.45);
        d.plame.pct_fuera_hidrandina_actual = pAct <= 1 ? +(pAct * 100).toFixed(1) : pAct;
        d.plame.meta_fuera_hidrandina_2027 = p27 <= 1 ? +(p27 * 100).toFixed(1) : p27;
        d.plame.meta_fuera_hidrandina_2030 = p30 <= 1 ? +(p30 * 100).toFixed(1) : p30;
      }
    }

    const r5 = sheetRows(wb, "05_Gobernanza_SMV_ISO");
    if (r5.length) {
      const m5 = indexByCode(r5, 0);
      for (const p of d.pilares_smv) {
        const row = m5[p.id];
        if (row) {
          const av = num(row[2], p.actual / 100);
          const m27 = num(row[3], p.meta_2027 / 100);
          const m30 = num(row[4], p.meta_2030 / 100);
          p.actual = Math.round(av <= 1 ? av * 100 : av);
          p.meta_2027 = Math.round(m27 <= 1 ? m27 * 100 : m27);
          p.meta_2030 = Math.round(m30 <= 1 ? m30 * 100 : m30);
        }
      }
      for (const item of d.caja_items) {
        if (item.tipo === "Libre" && m5[item.codigo]) {
          item.sedes = Math.max(1, Math.round(num(m5[item.codigo][2], item.sedes)));
          item.sedes_digital = Math.min(item.sedes, Math.max(0, Math.round(num(m5[item.codigo][3], 0))));
        }
      }
      for (const h of d.hitos_iso) {
        const row = m5[h.id];
        if (row) {
          const av = num(row[5], 0);
          h.avance = Math.round(av <= 1 ? av * 100 : av);
        }
      }
    }

    const r6 = sheetRows(wb, "06_MPC_y_BSC");
    if (r6.length) {
      const mpcList = [];
      for (let i = 5; i <= 11 && i < r6.length; i++) {
        const row = r6[i];
        if (row && row[0] && String(row[0]).toUpperCase().indexOf("TOTAL") === -1) {
          mpcList.push({
            factor: String(row[0]),
            peso: num(row[1], 0),
            at: Math.round(num(row[2], 3)),
            cobra: Math.round(num(row[4], 5)),
            elecnor: Math.round(num(row[6], 4)),
          });
        }
      }
      if (mpcList.length === 7) d.mpc = mpcList;
    }

    const r7 = sheetRows(wb, "07_Socios_Organos_Comites");
    if (r7.length) {
      for (let i = 0; i < d.socios.length; i++) {
        const row = r7[5 + i];
        if (row && row[0]) {
          const pctRaw = num(row[2], d.socios[i].pct / 100);
          d.socios[i].pct = pctRaw <= 1 ? +(pctRaw * 100).toFixed(2) : +pctRaw.toFixed(2);
          d.socios[i].capital = +(d.eeff.capital_social * (d.socios[i].pct / 100)).toFixed(2);
        }
      }
      for (let i = 0; i < d.gobernanza.evaluacion_jefes.length; i++) {
        const row = r7[22 + i];
        if (row && row[0]) {
          const pRaw = num(row[1], d.gobernanza.evaluacion_jefes[i].peso / 100);
          d.gobernanza.evaluacion_jefes[i].peso = pRaw <= 1 ? Math.round(pRaw * 100) : Math.round(pRaw);
          d.gobernanza.evaluacion_jefes[i].score_sim = Math.min(100, Math.max(0, Math.round(num(row[4], d.gobernanza.evaluacion_jefes[i].score_sim))));
        }
      }
    }

    const r8 = sheetRows(wb, "08_EFE_EFI_FODA_CAME");
    if (r8.length) {
      const m8 = indexByCode(r8, 0);
      for (const it of d.efe_list) {
        const row = m8[it.codigo.toUpperCase()];
        if (row) {
          it.peso = num(row[3], it.peso);
          it.cal = Math.min(4, Math.max(1, Math.round(num(row[4], it.cal))));
          it.pond = +(it.peso * it.cal).toFixed(2);
        }
      }
      for (const it of d.efi_list) {
        const row = m8[it.codigo.toUpperCase()];
        if (row) {
          it.peso = num(row[3], it.peso);
          it.cal = Math.min(4, Math.max(1, Math.round(num(row[4], it.cal))));
          it.pond = +(it.peso * it.cal).toFixed(2);
        }
      }
      const cameParsed = [];
      for (let i = 37; i <= 60 && i < r8.length; i++) {
        const row = r8[i];
        if (row && row[0] && row[1] && String(row[0]).toUpperCase() !== "TOTAL_CAME") {
          cameParsed.push({
            eje: String(row[0]),
            factor: String(row[1]),
            estrategia: String(row[2] || ""),
            accion: String(row[3] || ""),
            responsable: String(row[4] || ""),
          });
        }
      }
      if (cameParsed.length === 24) d.came_list = cameParsed;
    }

    const r9 = sheetRows(wb, "09_COSO_ERM_y_31_SMV");
    if (r9.length) {
      const m9 = indexByCode(r9, 0);
      for (const rk of d.coso_erm_smv.riesgos_erm_12) {
        const row = m9[rk.id.toUpperCase()];
        if (row) {
          rk.pi = Math.min(5, Math.max(1, Math.round(num(row[2], rk.pi))));
          rk.ii = Math.min(5, Math.max(1, Math.round(num(row[3], rk.ii))));
          rk.pr = Math.min(5, Math.max(1, Math.round(num(row[5], rk.pr))));
          rk.ir = Math.min(5, Math.max(1, Math.round(num(row[6], rk.ir))));
        }
      }
      for (const pr of d.coso_erm_smv.principios_smv_31) {
        const row = m9[pr.num.toUpperCase()];
        if (row) {
          pr.estado = num(row[3], pr.estado) >= 1 ? 1 : 0;
        }
      }
    }

    return {
      data: d,
      schemaName: hasExtended ? "Plantilla Dashboard Web (10 pestañas)" : "Plantilla Dashboard Web (7 pestañas)",
      warnings,
    };
  }

  function parseMasterWorkbook(wb, baseData) {
    const d = deepClone(baseData);
    const warnings = [];

    if (wb.Sheets["EEFF_31_Oct_2025"]) {
      d.eeff.caja_bancos = cellVal(wb, "EEFF_31_Oct_2025", "B7", d.eeff.caja_bancos);
      d.eeff.cxc = cellVal(wb, "EEFF_31_Oct_2025", "B8", d.eeff.cxc);
      d.eeff.otros_act_cte = cellVal(wb, "EEFF_31_Oct_2025", "B9", d.eeff.otros_act_cte);
      d.eeff.activo_cte = +(d.eeff.caja_bancos + d.eeff.cxc + d.eeff.otros_act_cte).toFixed(2);
      d.eeff.leasing_nota02 = cellVal(wb, "EEFF_31_Oct_2025", "B12", d.eeff.leasing_nota02);
      d.eeff.ime_nota03 = cellVal(wb, "EEFF_31_Oct_2025", "B13", d.eeff.ime_nota03);
      d.eeff.deprec_nota04 = cellVal(wb, "EEFF_31_Oct_2025", "B14", d.eeff.deprec_nota04);
      d.eeff.otros_act_no_cte = cellVal(wb, "EEFF_31_Oct_2025", "B15", d.eeff.otros_act_no_cte);
      d.eeff.total_activo = +(d.eeff.activo_cte + d.eeff.leasing_nota02 + d.eeff.ime_nota03 + d.eeff.deprec_nota04 + d.eeff.otros_act_no_cte).toFixed(2);
      d.eeff.cxp_tributos = cellVal(wb, "EEFF_31_Oct_2025", "B19", d.eeff.cxp_tributos);
      d.eeff.otras_cxp_cte = cellVal(wb, "EEFF_31_Oct_2025", "B20", d.eeff.otras_cxp_cte);
      d.eeff.pasivo_cte = +(d.eeff.cxp_tributos + d.eeff.otras_cxp_cte).toFixed(2);
      d.eeff.pasivo_no_cte = cellVal(wb, "EEFF_31_Oct_2025", "B23", d.eeff.pasivo_no_cte);
      d.eeff.total_pasivo = +(d.eeff.pasivo_cte + d.eeff.pasivo_no_cte).toFixed(2);
      d.eeff.capital_social = cellVal(wb, "EEFF_31_Oct_2025", "B27", d.eeff.capital_social);
      d.eeff.resultados_acum = cellVal(wb, "EEFF_31_Oct_2025", "B28", d.eeff.resultados_acum);
      d.eeff.ventas_netas = cellVal(wb, "EEFF_31_Oct_2025", "F6", d.eeff.ventas_netas);
      d.eeff.costo_servicios = Math.abs(cellVal(wb, "EEFF_31_Oct_2025", "F7", d.eeff.costo_servicios));
      d.eeff.gastos_adm = Math.abs(cellVal(wb, "EEFF_31_Oct_2025", "F9", d.eeff.gastos_adm));
      d.eeff.gastos_fin = Math.abs(cellVal(wb, "EEFF_31_Oct_2025", "F11", d.eeff.gastos_fin));
      d.eeff.resultado_bruto = +(d.eeff.ventas_netas - d.eeff.costo_servicios).toFixed(2);
      d.eeff.resultado_oper = +(d.eeff.resultado_bruto - d.eeff.gastos_adm).toFixed(2);
      d.eeff.uai = +(d.eeff.resultado_oper - d.eeff.gastos_fin).toFixed(2);
      d.eeff.resultado_periodo = d.eeff.uai;
      d.eeff.total_patrimonio = +(d.eeff.capital_social + d.eeff.resultados_acum + d.eeff.resultado_periodo).toFixed(2);
    }

    if (wb.Sheets["DJ_Anual_2024_2025"]) {
      d.dj.ingresos_2024 = cellVal(wb, "DJ_Anual_2024_2025", "B6", d.dj.ingresos_2024);
      d.dj.ingresos_2025 = cellVal(wb, "DJ_Anual_2024_2025", "C6", d.dj.ingresos_2025);
      d.dj.activos_2024 = cellVal(wb, "DJ_Anual_2024_2025", "B7", d.dj.activos_2024);
      d.dj.activos_2025 = cellVal(wb, "DJ_Anual_2024_2025", "C7", d.dj.activos_2025);
      d.dj.pasivo_2024 = cellVal(wb, "DJ_Anual_2024_2025", "B8", d.dj.pasivo_2024);
      d.dj.pasivo_2025 = cellVal(wb, "DJ_Anual_2024_2025", "C8", d.dj.pasivo_2025);
      d.dj.patrimonio_2024 = cellVal(wb, "DJ_Anual_2024_2025", "B9", d.dj.patrimonio_2024);
      d.dj.patrimonio_2025 = cellVal(wb, "DJ_Anual_2024_2025", "C9", d.dj.patrimonio_2025);
      d.dj.uai_2024 = cellVal(wb, "DJ_Anual_2024_2025", "B12", d.dj.uai_2024);
      d.dj.uai_2025 = cellVal(wb, "DJ_Anual_2024_2025", "C12", d.dj.uai_2025);
      d.dj.itan_pagado_2026 = cellVal(wb, "DJ_Anual_2024_2025", "B18", d.dj.itan_pagado_2026);
    }

    if (wb.Sheets["Notas_Caja_Activos"]) {
      const cells = ["C6", "C7", "C8", "C9", "C10", "C11", "C12", "C13"];
      cells.forEach((addr, i) => {
        if (d.caja_items[i]) d.caja_items[i].importe = cellVal(wb, "Notas_Caja_Activos", addr, d.caja_items[i].importe);
      });
    }

    if (wb.Sheets["Socios_Planilla_Flota"]) {
      d.flota.proyectos = Math.max(1, Math.round(cellVal(wb, "Socios_Planilla_Flota", "B15", d.flota.proyectos)));
      d.flota.cam_por_proyecto = Math.round(cellVal(wb, "Socios_Planilla_Flota", "B16", d.flota.cam_por_proyecto));
      d.flota.gru_por_proyecto = Math.round(cellVal(wb, "Socios_Planilla_Flota", "C16", d.flota.gru_por_proyecto));
      d.flota.tarifa_cam = cellVal(wb, "Socios_Planilla_Flota", "B19", d.flota.tarifa_cam);
      d.flota.tarifa_gru = cellVal(wb, "Socios_Planilla_Flota", "C19", d.flota.tarifa_gru);
      d.flota.km_cam = cellVal(wb, "Socios_Planilla_Flota", "B21", d.flota.km_cam);
      d.flota.km_gru = cellVal(wb, "Socios_Planilla_Flota", "C21", d.flota.km_gru);
      d.flota.rend_cam = cellVal(wb, "Socios_Planilla_Flota", "B22", d.flota.rend_cam);
      d.flota.rend_gru = cellVal(wb, "Socios_Planilla_Flota", "C22", d.flota.rend_gru);
      d.flota.precio_diesel = cellVal(wb, "Socios_Planilla_Flota", "B25", d.flota.precio_diesel);
    }

    if (wb.Sheets["Ventas_EsSalud_2019_2026"]) {
      const ws = wb.Sheets["Ventas_EsSalud_2019_2026"];
      for (let i = 0; i < 12; i++) {
        const rv = 6 + i, re = 23 + i;
        d.meses[i].v2019 = cellVal(wb, "Ventas_EsSalud_2019_2026", "B" + rv, d.meses[i].v2019);
        d.meses[i].v2024 = cellVal(wb, "Ventas_EsSalud_2019_2026", "C" + rv, d.meses[i].v2024);
        d.meses[i].v2025 = cellVal(wb, "Ventas_EsSalud_2019_2026", "D" + rv, d.meses[i].v2025);
        d.meses[i].v2026 = ws["E" + rv] && ws["E" + rv].v !== "" ? num(ws["E" + rv].v, null) : null;
        d.meses[i].e2019 = cellVal(wb, "Ventas_EsSalud_2019_2026", "B" + re, d.meses[i].e2019);
        d.meses[i].e2024 = cellVal(wb, "Ventas_EsSalud_2019_2026", "C" + re, d.meses[i].e2024);
        d.meses[i].e2025 = cellVal(wb, "Ventas_EsSalud_2019_2026", "D" + re, d.meses[i].e2025);
        d.meses[i].e2026 = ws["E" + re] && ws["E" + re].v !== "" ? num(ws["E" + re].v, null) : null;
      }
      d.plame.oct_2025 = Math.round(cellVal(wb, "Ventas_EsSalud_2019_2026", "B40", d.plame.oct_2025));
      d.plame.oct_2026 = Math.round(cellVal(wb, "Ventas_EsSalud_2019_2026", "C40", d.plame.oct_2026));
    }

    if (wb.Sheets["MPC"]) {
      for (let i = 0; i < 7; i++) {
        const r = 6 + i;
        d.mpc[i].peso = cellVal(wb, "MPC", "B" + r, d.mpc[i].peso);
        d.mpc[i].at = Math.round(cellVal(wb, "MPC", "C" + r, d.mpc[i].at));
        d.mpc[i].cobra = Math.round(cellVal(wb, "MPC", "E" + r, d.mpc[i].cobra));
        d.mpc[i].elecnor = Math.round(cellVal(wb, "MPC", "G" + r, d.mpc[i].elecnor));
      }
    }

    return { data: d, schemaName: "Libro Financiero Maestro (13 pestañas)", warnings };
  }

  function parseExcelBuffer(arrayBuffer, baseData) {
    if (typeof XLSX === "undefined") {
      throw new Error("Librería SheetJS no cargada.");
    }
    const wb = XLSX.read(new Uint8Array(arrayBuffer), { type: "array" });
    const names = wb.SheetNames || [];
    let result;
    if (names.includes("01_KPIs_y_EEFF") && names.includes("02_Caja_y_Fianzas")) {
      result = parseWebTemplate(wb, baseData);
    } else if (names.includes("EEFF_31_Oct_2025") && names.includes("Notas_Caja_Activos")) {
      result = parseMasterWorkbook(wb, baseData);
    } else {
      throw new Error(
        "El archivo Excel no coincide con la estructura esperada. Sube 'AT_Soluciones_Datos_Dashboard_Web.xlsx' o 'AT_Soluciones_Modelo_Financiero_BSC_y_Graficos.xlsx'."
      );
    }
    const ef = result.data.eeff;
    result.cuadre = +(ef.total_activo - (ef.total_pasivo + ef.total_patrimonio)).toFixed(2);
    result.sheetCount = names.length;
    return result;
  }

  function exportScenarioExcel(state, calc) {
    if (typeof XLSX === "undefined") return;
    const wb = XLSX.utils.book_new();

    const sResumen = [
      ["AT SOLUCIONES S.R.L. (RUC: 20527736871) - ESCENARIO SIMULADO DASHBOARD EJECUTIVO BGC"],
      ["Generado desde Plataforma Web 25 Minutos", new Date().toLocaleString("es-PE")],
      [],
      ["Módulo", "Indicador Clave", "Base Actual", "Escenario Simulado", "Variación / Nota"],
      ["3. Estrategia", "Puntaje Total EFE / EFI", "2.11 / 2.28", calc.strat.efeTot.toFixed(2) + " / " + calc.strat.efiTot.toFixed(2), "Umbral de equilibrio: 2.50"],
      ["5. Liquidez", "Caja Libre (S/)", calc.liq.baseLibre, calc.liq.simLibre, calc.liq.capitalLiberado],
      ["5. Liquidez", "Caja Libre (%)", +(calc.liq.baseLibrePct * 100).toFixed(2) + "%", +(calc.liq.simLibrePct * 100).toFixed(2) + "%", "Meta 2027: 25.00%"],
      ["5. Liquidez", "Liquidez Corriente Libre Efectiva (x)", +calc.liq.baseLiqRatio.toFixed(2), +calc.liq.simLiqRatio.toFixed(2), calc.liq.simLibrePct >= 0.25 ? "Cumple Protocolo Familiar (>=25%)" : "Bajo umbral 25%"],
      ["5. Liquidez", "Costo Anual Comisión Línea Bancaria (S/)", 0, +calc.liq.costoBancoAnual.toFixed(2), state.sim.comisionBco + "% anual"],
      ["5. Flota", "Costo Mensual Estimado de Flota (S/)", +calc.fleet.baseMes.toFixed(2), +calc.fleet.simMes.toFixed(2), +(calc.fleet.simMes - calc.fleet.baseMes).toFixed(2)],
      ["5. Flota", "Costo Anualizado de Flota (S/)", +calc.fleet.baseAnio.toFixed(2), +calc.fleet.simAnio.toFixed(2), +(calc.fleet.simAnio - calc.fleet.baseAnio).toFixed(2)],
      ["5. Flota", "Margen Antes de Impuestos Proyectado (%)", +(calc.fleet.baseMargen * 100).toFixed(2) + "%", +(calc.fleet.simMargen * 100).toFixed(2) + "%", "Supuesto operativo referencial"],
      ["6. Comercial", "Ventas fuera de HIDRANDINA (%)", state.data.plame.pct_fuera_hidrandina_actual + "%", state.sim.divPct + "%", "Meta 2027: 25% / Meta 2030: 45%"],
      ["6. Comercial", "Facturación Anual Proyectada (S/)", state.data.dj.ingresos_2025, calc.comm.proySales, "Incluye nuevos contratos"],
      ["6. Talento", "Planilla PLAME Proyectada (trab.)", state.data.plame.oct_2026, calc.comm.proyJobs, "Evaluación Jefes: " + calc.gov.jefesScore.toFixed(1) + "/100"],
      ["8. BGC / SMV", "Cumplimiento Promedio Código SMV (%)", "23.60%", +calc.gov.smvAvg.toFixed(2) + "%", calc.gov.smv31Done + " de 31 principios (" + calc.gov.smvStatus + ")"],
      ["8. Control", "Fondos Fijos Digitalizados (de 22)", 0, calc.gov.ffDigCount, +calc.gov.ffDigPct.toFixed(2) + "%"],
      ["8. ISO 9001", "Avance Cronograma ISO 9001 / BGC (%)", "0.00%", +calc.gov.isoAvg.toFixed(2) + "%", calc.gov.hitosDone + " de 11 hitos al 100%"],
      ["8. MPC", "Puntaje MPC Proyectado (escala 1 a 5)", +calc.gov.baseMpc.toFixed(2), +calc.gov.proyMpc.toFixed(2), "Líder Cobra Perú: 4.70"],
    ];
    const ws1 = XLSX.utils.aoa_to_sheet(sResumen);
    ws1["!cols"] = [{ wch: 16 }, { wch: 42 }, { wch: 18 }, { wch: 22 }, { wch: 36 }];
    XLSX.utils.book_append_sheet(wb, ws1, "Resumen_Escenario");

    const sPilares = [
      ["ID", "Pilar SMV", "Avance Simulado (%)", "Meta 2027 (%)", "Meta 2030 (%)"],
      ...state.data.pilares_smv.map((p) => [p.id, p.pilar, p.actual, p.meta_2027, p.meta_2030]),
    ];
    const ws2 = XLSX.utils.aoa_to_sheet(sPilares);
    ws2["!cols"] = [{ wch: 8 }, { wch: 46 }, { wch: 20 }, { wch: 15 }, { wch: 15 }];
    XLSX.utils.book_append_sheet(wb, ws2, "Semaforo_SMV");

    const sHitos = [
      ["Código", "Fase", "Hito de Implementación", "Mes Inicio", "Mes Fin", "Avance (%)", "Responsable"],
      ...state.data.hitos_iso.map((h) => [h.id, h.fase, h.hito, h.mes_ini, h.mes_fin, h.avance, h.responsable]),
    ];
    const ws3 = XLSX.utils.aoa_to_sheet(sHitos);
    ws3["!cols"] = [{ wch: 10 }, { wch: 10 }, { wch: 52 }, { wch: 12 }, { wch: 10 }, { wch: 12 }, { wch: 28 }];
    XLSX.utils.book_append_sheet(wb, ws3, "Cronograma_ISO_BGC");

    const sErm = [
      ["ID Riesgo", "Evento", "Prob. Inh.", "Imp. Inh.", "Score Inh.", "Prob. Res.", "Imp. Res.", "Score Res.", "Mitigación"],
      ...state.data.coso_erm_smv.riesgos_erm_12.map((r) => [r.id, r.nombre, r.pi, r.ii, r.pi * r.ii, r.pr, r.ir, r.pr * r.ir, r.mitigacion]),
    ];
    const ws4 = XLSX.utils.aoa_to_sheet(sErm);
    ws4["!cols"] = [{ wch: 12 }, { wch: 38 }, { wch: 10 }, { wch: 10 }, { wch: 11 }, { wch: 10 }, { wch: 10 }, { wch: 11 }, { wch: 52 }];
    XLSX.utils.book_append_sheet(wb, ws4, "Mapa_ERM_5x5");

    XLSX.writeFile(wb, "Escenario_Simulado_AT_Soluciones.xlsx");
  }

  global.AT_EXCEL_IO = {
    deepClone,
    parseExcelBuffer,
    exportScenarioExcel,
  };
})(window);
