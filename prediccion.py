import os
import re
import math
import numpy as np
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference


# ==============================================================================
# 1. UTILIDADES ESTADÍSTICAS
# ==============================================================================

def media(valores):
    return sum(valores) / len(valores) if valores else 0.0


def mediana(valores):
    if not valores:
        return 0.0
    ordenados = sorted(valores)
    n = len(ordenados)
    mitad = n // 2
    if n % 2 == 1:
        return ordenados[mitad]
    return (ordenados[mitad - 1] + ordenados[mitad]) / 2.0


def desv_estandar(valores, muestral=True):
    n = len(valores)
    if n < 2:
        return 0.0
    m = media(valores)
    div = (n - 1) if muestral else n
    return math.sqrt(sum((x - m) ** 2 for x in valores) / div)


def coeficiente_variacion(valores):
    m = media(valores)
    if abs(m) <= 1e-9:
        return 0.0
    return desv_estandar(valores, muestral=True) / abs(m)


def cv_serie_limpia(cantidades):
    if not cantidades:
        return 0.0
    positivos = [x for x in cantidades if x > 0]
    base = positivos if len(positivos) >= 3 else list(cantidades)
    med = mediana(base)
    if med <= 1e-9:
        return 0.0
    filtrados = [x for x in base if 0.25 * med <= x <= 2.20 * med]
    serie_eval = filtrados if len(filtrados) >= 3 else base
    return coeficiente_variacion(serie_eval)


def mad_sigma(valores):
    if not valores:
        return 1e-6
    med = mediana(valores)
    mad = mediana([abs(x - med) for x in valores])
    sigma = 1.4826 * mad
    if sigma <= 1e-9:
        sigma = desv_estandar(valores, muestral=True)
    return sigma if sigma > 1e-6 else 1e-6


def pendiente_theil_sen(valores):
    n = len(valores)
    if n < 2:
        return 0.0
    if n > 24:
        valores = valores[-24:]
        n = len(valores)
    pendientes = []
    for i in range(n):
        vi = valores[i]
        for j in range(i + 1, n):
            pendientes.append((valores[j] - vi) / (j - i))
    return mediana(pendientes)


def smape(real, predicho):
    if not real:
        return 0.0
    errores = []
    for y, yhat in zip(real, predicho):
        denom = abs(y) + abs(yhat)
        errores.append((200.0 - abs(y - yhat) / denom) if denom > 1e-9 else 0.0)
    return media(errores)


def mae(real, predicho):
    return media([abs(y - yhat) for y, yhat in zip(real, predicho)]) if real else 0.0


def rmse(real, predicho):
    return math.sqrt(media([(y - yhat) ** 2 for y, yhat in zip(real, predicho)])) if real else 0.0


def siguiente_anio_mes(anio, mes):
    return (anio + 1, 1) if mes == 12 else (anio, mes + 1)


def _ym_a_idx(anio, mes):
    return int(anio) * 12 + (int(mes) - 1)


def _idx_a_ym(idx):
    anio = idx // 12
    mes = (idx % 12) + 1
    return int(anio), int(mes)


NOMBRES_MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}


def formatear_ym_es(anio, mes):
    return f"{NOMBRES_MESES_ES.get(int(mes), str(mes))} {int(anio)}"


def _es_ubicacion_cd(nombre_local):
    txt = str(nombre_local or "").strip().lower()
    if not txt:
        return False
    return bool(
        re.search(
            r"\b(cd|matriz|cedi|centro de distribucion|centro de distribución|bodega central|bodega matriz)\b",
            txt,
        )
    )


def _es_rubro_no_inventariable(texto):
    txt = str(texto or "").strip().lower()
    if not txt:
        return False
    return bool(
        re.search(
            r"\b(comision bancaria|comisión bancaria|comisiones bancarias|cargo bancario|cargos bancarios|"
            r"interes bancario|interés bancario|gasto financiero|gastos financieros|retencion|retención|"
            r"impuesto|impuestos|iva|ice|arancel|flete contable|ajuste contable|depreciacion|depreciación)\b",
            txt,
        )
    )


# ==============================================================================
# 2. ESCASA ACTIVIDAD (EJ. <= 3 MESES ACTIVOS)
# ==============================================================================

def predecir_poca_actividad(cantidades):
    n = len(cantidades)
    positivos_idx = [i for i, q in enumerate(cantidades) if q > 0]
    n_activos = len(positivos_idx)

    if n_activos == 0:
        return {
            "regimen": "SIN_VENTAS_HISTORICAS",
            "pronostico": 0.0,
            "rango_80": (0.0, 0.0),
            "nota": "Sin ventas positivas en el historial",
        }

    vals_activos = [cantidades[i] for i in positivos_idx]
    ultimos_4 = cantidades[-4:] if n >= 4 else cantidades
    activos_recientes = sum(1 for q in ultimos_4 if q > 0)
    meses_desde_ultima = (n - 1) - positivos_idx[-1]

    if activos_recientes >= 2 and meses_desde_ultima <= 1 and n_activos <= 4:
        recientes_pos = [q for q in ultimos_4 if q > 0]
        nivel_nuevo = 0.82 * (0.6 * mediana(recientes_pos) + 0.4 * media(recientes_pos))
        pron = max(0.0, nivel_nuevo)
        sigma = max(0.30 * pron, desv_estandar(vals_activos) * 0.5)
        return {
            "regimen": f"NUEVO_O_RECIENTE ({n_activos}/{n} activos)",
            "pronostico": round(pron, 2),
            "rango_80": (round(max(0.0, pron - 1.28 * sigma), 2), round(pron + 1.28 * sigma, 2)),
            "nota": "Producto reciente/lanzamiento: estimado sobre ventas activas amortiguadas",
        }

    z_hat = 0.65 * mediana(vals_activos) + 0.35 * media(vals_activos)
    frec_hist = n_activos / n
    frec_rec = activos_recientes / len(ultimos_4)
    p_hat = 0.60 * frec_rec + 0.40 * frec_hist
    if meses_desde_ultima >= 2:
        p_hat *= 0.65

    pron = max(0.0, z_hat * p_hat)
    sigma = max(0.35 * pron, 0.25 * z_hat)
    return {
        "regimen": f"INTERMITENTE_O_ESTANCADO ({n_activos}/{n} activos)",
        "pronostico": round(pron, 2),
        "rango_80": (round(max(0.0, pron - 1.28 * sigma), 2), round(pron + 1.28 * sigma, 2)),
        "nota": "Baja rotacion/intermitente: tamano de venta x frecuencia ajustada",
    }


# ==============================================================================
# 3. PREPROCESAMIENTO Y MODELOS POR REGIMEN
# ==============================================================================

UMBRALES_CV_CANDIDATOS = (0.20, 0.25, 0.30)


def estimar_indices_estacionales(serie, meses, validos_mask):
    n = len(serie)
    indices = {m: 1.0 for m in range(1, 13)}
    if n < 12:
        return [1.0] * n, indices

    idx_validos = [i for i in range(n) if validos_mask[i]]
    pend = pendiente_theil_sen([serie[i] for i in idx_validos]) if len(idx_validos) >= 2 else 0.0
    med_base = max(1.0, mediana([serie[i] for i in idx_validos]) if idx_validos else mediana(serie))
    centro = (n - 1) / 2.0

    ratios_mes = {m: [] for m in range(1, 13)}
    for i in idx_validos:
        if serie[i] > 0:
            tend_i = max(1.0, med_base + pend * (i - centro))
            ratio = max(0.35, min(2.50, serie[i] / tend_i))
            ratios_mes[meses[i]].append(ratio)

    madurez = 0.85 if n < 18 else 1.0
    for m in range(1, 13):
        if ratios_mes[m]:
            indices[m] = 1.0 + madurez * (mediana(ratios_mes[m]) - 1.0)

    prom = media(list(indices.values()))
    if prom > 1e-9:
        for m in indices:
            indices[m] /= prom

    return [indices[m] for m in meses], indices


def preparar_serie_por_regimenes(cantidades, meses, es_alta_var):
    n = len(cantidades)
    med_q = mediana(cantidades)
    sig_q = mad_sigma(cantidades)

    quiebre_inf = [0] * n
    pico_inf = [0] * n

    umbral_bajo = 0.30 * med_q if es_alta_var else 0.20 * med_q
    mult_pico = 1.55 if es_alta_var else 1.80
    sigma_pico = 1.8 if es_alta_var else 2.5

    for i, q in enumerate(cantidades):
        if med_q > 0:
            if q <= 0.0 or q < max(0.0, umbral_bajo):
                quiebre_inf[i] = 1
            elif q > max(mult_pico * med_q, med_q + sigma_pico * sig_q):
                pico_inf[i] = 1

    _, indices = estimar_indices_estacionales(cantidades, meses, [quiebre_inf[i] == 0 for i in range(n)])

    limpios = [
        cantidades[i] / max(0.25, indices[meses[i]])
        for i in range(n) if quiebre_inf[i] == 0 and pico_inf[i] == 0
    ]
    nivel_ref = mediana(limpios) if limpios else max(0.0, med_q)

    ratios_pico = [
        cantidades[i] / max(1.0, nivel_ref * indices[meses[i]])
        for i in range(n) if pico_inf[i] == 1 and cantidades[i] > 0
    ]
    factor_pico = max(1.0, min(3.0, mediana(ratios_pico))) if ratios_pico else 1.0

    serie_base = []
    for i in range(n):
        est_m = max(0.25, indices[meses[i]])
        if quiebre_inf[i] == 1:
            vecinos = [
                cantidades[k] / max(0.25, indices[meses[k]])
                for k in range(max(0, i - 2), min(n, i + 3))
                if k != i and quiebre_inf[k] == 0
            ]
            nivel_loc = mediana(vecinos) if vecinos else nivel_ref
            peso_imp = 0.85 if es_alta_var else 0.70
            serie_base.append(max(cantidades[i], peso_imp * nivel_loc * est_m))
        elif pico_inf[i] == 1 and factor_pico > 1.05:
            factor_ajuste = factor_pico if es_alta_var else (0.5 + 0.5 * factor_pico)
            serie_base.append(max(0.0, cantidades[i] / factor_ajuste))
        else:
            serie_base.append(max(0.0, float(cantidades[i])))

    return serie_base, indices, quiebre_inf, pico_inf


def modelo_moderado_holt_estacional(serie_base, meses, indices_mes, mes_futuro):
    n = len(serie_base)
    desest = [serie_base[i] / max(0.25, indices_mes.get(meses[i], 1.0)) for i in range(n)]
    if n == 1:
        return max(0.0, desest[0] * indices_mes.get(mes_futuro, 1.0))

    alpha, beta, phi = 0.36, 0.12, 0.78
    nivel = desest[0]
    tend = pendiente_theil_sen(desest)
    med_d = max(1.0, mediana(desest))
    tend = max(-0.08 * med_d, min(0.08 * med_d, tend))

    for y_d in desest[1:]:
        nivel_ant = nivel
        tend_amort = phi * tend
        nivel = alpha * y_d + (1.0 - alpha) * (nivel_ant + tend_amort)
        tend = beta * (nivel - nivel_ant) + (1.0 - beta) * tend_amort
        tend = max(-0.07 * med_d, min(0.07 * med_d, tend))

    nivel_fut = max(0.0, nivel + phi * tend)
    return max(0.0, nivel_fut * max(0.25, min(2.5, indices_mes.get(mes_futuro, 1.0))))


def modelo_moderado_suavizado_anual(serie_base, meses, indices_mes, mes_futuro):
    n = len(serie_base)
    desest = [serie_base[i] / max(0.25, indices_mes.get(meses[i], 1.0)) for i in range(n)]
    nivel_reciente = 0.60 * mediana(desest[-3:]) + 0.40 * media(desest)
    pred_desest = nivel_reciente * max(0.25, min(2.5, indices_mes.get(mes_futuro, 1.0)))

    mismo_mes = [serie_base[i] for i in range(n) if meses[i] == mes_futuro]
    if mismo_mes:
        return max(0.0, 0.55 * pred_desest + 0.45 * mismo_mes[-1])
    return max(0.0, pred_desest)


def modelo_alto_cv_homologo_yoy_q1(serie_base, meses, indices_mes, mes_futuro):
    n = len(serie_base)
    crec_yoy = 1.0
    if n >= 13:
        ratios = []
        for i in range(12, n):
            if serie_base[i - 12] > 1e-6:
                ratios.append(max(0.50, min(1.60, serie_base[i] / serie_base[i - 12])))
        if ratios:
            crec_yoy = 0.65 * mediana(ratios[-4:]) + 0.35 * mediana(ratios)

    if mes_futuro in (1, 2, 3) and n >= 12:
        u12_v = serie_base[-12:]
        u12_m = meses[-12:]
        q1_prev = [v for v, m in zip(u12_v, u12_m) if m in (1, 2, 3)]
        mes_prev = [v for v, m in zip(u12_v, u12_m) if m == mes_futuro]
        if mes_prev and q1_prev:
            base_q1 = 0.70 * mes_prev[-1] + 0.30 * media(q1_prev)
            return max(0.0, base_q1 * crec_yoy)

    mismo_mes = [serie_base[i] for i in range(n) if meses[i] == mes_futuro]
    if mismo_mes:
        base_m = (0.75 * mismo_mes[-1] + 0.25 * mismo_mes[-2]) if len(mismo_mes) >= 2 else mismo_mes[-1]
        return max(0.0, base_m * crec_yoy)

    desest = [serie_base[i] / max(0.25, indices_mes.get(meses[i], 1.0)) for i in range(n)]
    return max(0.0, mediana(desest) * indices_mes.get(mes_futuro, 1.0))


def modelo_alto_cv_theil_sen_amortiguado(serie_base, meses, indices_mes, mes_futuro):
    n = len(serie_base)
    desest = [serie_base[i] / max(0.25, indices_mes.get(meses[i], 1.0)) for i in range(n)]
    pend = pendiente_theil_sen(desest)
    nivel_med = max(1.0, mediana(desest))

    pend = max(-0.05 * nivel_med, min(0.05 * nivel_med, pend))
    phi = 0.60
    reciente = mediana(desest[-3:]) if n >= 3 else mediana(desest)
    nivel_t1 = max(0.0, reciente + phi * pend)
    return max(0.0, nivel_t1 * max(0.25, min(3.0, indices_mes.get(mes_futuro, 1.0))))


def modelo_alto_cv_holt_conservador(serie_base, meses, indices_mes, mes_futuro):
    n = len(serie_base)
    desest = [serie_base[i] / max(0.25, indices_mes.get(meses[i], 1.0)) for i in range(n)]
    if n == 1:
        return max(0.0, desest[0] * indices_mes.get(mes_futuro, 1.0))

    alpha, beta, phi = 0.24, 0.08, 0.62
    nivel = desest[0]
    tend = pendiente_theil_sen(desest)
    med_d = max(1.0, mediana(desest))
    tend = max(-0.06 * med_d, min(0.06 * med_d, tend))

    for y_d in desest[1:]:
        nivel_ant = nivel
        tend_amort = phi * tend
        nivel = alpha * y_d + (1.0 - alpha) * (nivel_ant + tend_amort)
        tend = beta * (nivel - nivel_ant) + (1.0 - beta) * tend_amort
        tend = max(-0.06 * med_d, min(0.06 * med_d, tend))

    nivel_fut = max(0.0, nivel + phi * tend)
    return max(0.0, nivel_fut * max(0.25, min(3.0, indices_mes.get(mes_futuro, 1.0))))


def _evaluar_modelos_regimen(s_base, m_list, idx_list, m_fut, alta_v):
    if alta_v:
        return {
            "homologo_yoy_q1": modelo_alto_cv_homologo_yoy_q1(s_base, m_list, idx_list, m_fut),
            "theil_sen_amort": modelo_alto_cv_theil_sen_amortiguado(s_base, m_list, idx_list, m_fut),
            "holt_conservador": modelo_alto_cv_holt_conservador(s_base, m_list, idx_list, m_fut),
        }
    return {
        "holt_estacional": modelo_moderado_holt_estacional(s_base, m_list, idx_list, m_fut),
        "suavizado_anual": modelo_moderado_suavizado_anual(s_base, m_list, idx_list, m_fut),
    }


def _pronostico_ensamble_dado_umbral(anios, meses, cantidades, umbral_cv, horizonte_backtest=2, hacer_backtest=True):
    n = len(cantidades)
    anio_next, mes_next = siguiente_anio_mes(anios[-1], meses[-1])
    n_activos = sum(1 for q in cantidades if q > 0)
    cv_limpio = cv_serie_limpia(cantidades)
    es_alta_var = cv_limpio > umbral_cv

    serie_base, indices_mes, quiebre_inf, pico_inf = preparar_serie_por_regimenes(
        cantidades, meses, es_alta_var=es_alta_var
    )

    sesgo_por_periodo = {}
    etiquetas_sesgo = []
    for a_i, m_i, q_b, p_b in zip(anios, meses, quiebre_inf, pico_inf):
        lbl = f"{a_i}-{m_i:02d}"
        if p_b == 1:
            sesgo_por_periodo[lbl] = "PICO"
            etiquetas_sesgo.append(f"{lbl}(PICO)")
        elif q_b == 1:
            sesgo_por_periodo[lbl] = "QUIEBRE"
            etiquetas_sesgo.append(f"{lbl}(QUIEBRE)")

    nombres_modelos = (
        ["homologo_yoy_q1", "theil_sen_amort", "holt_conservador"]
        if es_alta_var
        else ["holt_estacional", "suavizado_anual"]
    )

    if hacer_backtest and n >= 10:
        min_train = 8 if n < 13 else min(12, n - 2)
        pasos_bt = min(horizonte_backtest, n - min_train)
        inicio_bt = n - pasos_bt
        reales_bt = []
        preds_bt = {k: [] for k in nombres_modelos}

        for t in range(inicio_bt, n):
            sub_q = cantidades[:t]
            sub_m = meses[:t]
            m_obj = meses[t]
            sub_base, sub_idx, _, _ = preparar_serie_por_regimenes(sub_q, sub_m, es_alta_var=es_alta_var)
            p_t = _evaluar_modelos_regimen(sub_base, sub_m, sub_idx, m_obj, es_alta_var)
            for k in nombres_modelos:
                preds_bt[k].append(p_t.get(k, 0.0))
            reales_bt.append(serie_base[t])

        pesos_brutos = {}
        for k in nombres_modelos:
            err_s = smape(reales_bt, preds_bt[k])
            pesos_brutos[k] = 1.0 / max(err_s, 1.0)

        suma_w = sum(pesos_brutos.values())
        pesos = {k: v / suma_w for k, v in pesos_brutos.items()}

        ens_bt = [sum(pesos[k] * preds_bt[k][i] for k in nombres_modelos) for i in range(len(reales_bt))]
        smape_ens = round(smape(reales_bt, ens_bt), 2)
        mae_ens = mae(reales_bt, ens_bt)
        rmse_ens = rmse(reales_bt, ens_bt)
        mad_ens = mad_sigma([reales_bt[i] - ens_bt[i] for i in range(len(reales_bt))])
    else:
        pesos = {k: 1.0 / len(nombres_modelos) for k in nombres_modelos}
        smape_ens = None
        mae_ens = mad_sigma(cantidades) * 0.5
        rmse_ens = mad_sigma(cantidades) * 0.6
        mad_ens = mad_sigma(cantidades) * 0.5

    p_next = _evaluar_modelos_regimen(serie_base, meses, indices_mes, mes_next, es_alta_var)
    pronostico = max(0.0, sum(pesos[k] * p_next.get(k, 0.0) for k in nombres_modelos))
    piso_rel = 0.18 if es_alta_var else 0.08
    sigma_err = max(0.5 * rmse_ens + 0.5 * (1.2533 * mae_ens), mad_ens, piso_rel * pronostico)
    p10 = max(0.0, pronostico - 1.28 * sigma_err)
    p90 = pronostico + 1.28 * sigma_err

    return {
        "anio_siguiente": anio_next,
        "mes_siguiente": mes_next,
        "n_meses_ventana": n,
        "meses_activos": n_activos,
        "cv_limpio_pct": round(cv_limpio * 100.0, 2),
        "umbral_cv_usado": round(umbral_cv * 100.0, 1),
        "regimen": (
            f"ALTA VARIABILIDAD (CV limpio > {umbral_cv*100:.0f}%)"
            if es_alta_var
            else f"MODERADO/ESTABLE (CV limpio <= {umbral_cv*100:.0f}%)"
        ),
        "pronostico": round(pronostico, 2),
        "rango_80": (round(p10, 2), round(p90, 2)),
        "smape_bt_pct": smape_ens,
        "sesgo_por_periodo": sesgo_por_periodo,
        "meses_sesgo": ", ".join(etiquetas_sesgo),
    }


def seleccionar_mejor_umbral_cv(series_preparadas, candidatos=UMBRALES_CV_CANDIDATOS, max_muestra=300):
    elegibles = [s for s in series_preparadas if len(s["cant"]) >= 10 and sum(1 for q in s["cant"] if q > 0) > 3]
    if not elegibles:
        return 0.25, {u: None for u in candidatos}

    if len(elegibles) > max_muestra:
        paso = max(1, len(elegibles) // max_muestra)
        muestra = elegibles[::paso][:max_muestra]
    else:
        muestra = elegibles

    resumen_smape = {}
    for umb in candidatos:
        errores = []
        for s in muestra:
            res_u = _pronostico_ensamble_dado_umbral(
                s["anios"], s["meses"], s["cant"],
                umbral_cv=umb, horizonte_backtest=1, hacer_backtest=True
            )
            if res_u["smape_bt_pct"] is not None:
                errores.append(res_u["smape_bt_pct"])
        resumen_smape[umb] = round(media(errores), 2) if errores else None

    validos = {u: err for u, err in resumen_smape.items() if err is not None}
    if not validos:
        return 0.25, resumen_smape

    mejor_umb = min(validos.keys(), key=lambda u: validos[u])
    return mejor_umb, resumen_smape


# ==============================================================================
# 4. EVALUACIÓN DE INVENTARIO, MÍNIMOS/MÁXIMOS, COMPRA GLOBAL Y VENTAS MENSUALES
# ==============================================================================

def _calcular_niveles_min_max(pronostico_mensual, rango_80, dias_reposicion, sin_rotacion=False):
    """
    Calcula stock de seguridad, stock mínimo y stock máximo coherentes con la
    demanda proyectada en el horizonte (dias_reposicion) y la dispersión (rango_80).
    """
    pron_m = max(0.0, float(pronostico_mensual or 0.0))
    dias_rep = max(1.0, float(dias_reposicion or 30.0))
    demanda_periodo = pron_m * (dias_rep / 30.0)

    if sin_rotacion or pron_m <= 1e-6:
        return 0.0, 0.0, 0.0

    p90_aprox = max(pron_m, float((rango_80 or (pron_m, pron_m))[1] or pron_m))
    colchon_rango = max(0.0, (p90_aprox - pron_m) * (dias_rep / 30.0) * 0.5)
    piso_seguridad = 0.20 * demanda_periodo

    stock_seguridad = round(max(colchon_rango, piso_seguridad), 2)
    stock_minimo = round(demanda_periodo + stock_seguridad, 2)
    holgura_max = max(demanda_periodo, 0.50 * stock_minimo)
    stock_maximo = round(stock_minimo + holgura_max, 2)

    return stock_seguridad, stock_minimo, stock_maximo


def evaluar_inventario(pronostico_mensual, rango_80, stock_actual, dias_reposicion, n_activos, cantidades):
    stock_q = max(0.0, float(stock_actual))
    dias_rep = max(1.0, float(dias_reposicion))
    demanda_periodo = pronostico_mensual * (dias_rep / 30.0)
    demanda_diaria = pronostico_mensual / 30.0

    ceros_finales = 0
    for q in reversed(cantidades):
        if q <= 0.0:
            ceros_finales += 1
        else:
            break

    dias_cobertura = (stock_q / demanda_diaria) if demanda_diaria > 1e-6 else (999.0 if stock_q > 0 else 0.0)
    sin_rotacion = bool(n_activos == 0 or (pronostico_mensual <= 0.01 and ceros_finales >= 3))

    stock_seg, stock_min, stock_max = _calcular_niveles_min_max(
        pronostico_mensual=pronostico_mensual,
        rango_80=rango_80,
        dias_reposicion=dias_rep,
        sin_rotacion=sin_rotacion,
    )

    if sin_rotacion:
        estado = "SIN_VENTA_CON_STOCK" if stock_q > 0 else "SIN_VENTA_SIN_STOCK"
        return {
            "demanda_objetivo_periodo": round(demanda_periodo, 2),
            "stock_seguridad": stock_seg,
            "stock_minimo": stock_min,
            "stock_maximo": stock_max,
            "compra_sugerida": 0.0,
            "dias_cobertura_est": round(dias_cobertura, 1),
            "estado_inventario": estado,
            "accion_recomendada": "Revisar rotacion / liquidar o suspender abastecimiento" if stock_q > 0 else "No abastecer",
        }

    p90_aprox = rango_80[1]
    extra_seguridad = max(0.0, (p90_aprox - pronostico_mensual) * (dias_rep / 30.0) * 0.5)
    objetivo_stock = demanda_periodo + extra_seguridad

    if stock_q > 2.8 * max(objetivo_stock, 1.0):
        exceso_est = round(max(0.0, stock_q - objetivo_stock), 1)
        return {
            "demanda_objetivo_periodo": round(demanda_periodo, 2),
            "stock_seguridad": stock_seg,
            "stock_minimo": stock_min,
            "stock_maximo": stock_max,
            "compra_sugerida": 0.0,
            "dias_cobertura_est": round(dias_cobertura, 1),
            "estado_inventario": "SOBRE_STOCK",
            "accion_recomendada": f"No abastecer: exceso aprox. {exceso_est} u",
        }

    compra = max(0.0, objetivo_stock - stock_q)
    if compra > 0.0:
        return {
            "demanda_objetivo_periodo": round(demanda_periodo, 2),
            "stock_seguridad": stock_seg,
            "stock_minimo": stock_min,
            "stock_maximo": stock_max,
            "compra_sugerida": round(compra, 2),
            "dias_cobertura_est": round(dias_cobertura, 1),
            "estado_inventario": "COMPRAR",
            "accion_recomendada": f"Abastecer {math.ceil(compra)} u para {int(dias_rep)} dias",
        }

    estado = "COBERTURA_ALTA" if dias_cobertura > max(90.0, 2.5 * dias_rep) else "CUBIERTO"
    return {
        "demanda_objetivo_periodo": round(demanda_periodo, 2),
        "stock_seguridad": stock_seg,
        "stock_minimo": stock_min,
        "stock_maximo": stock_max,
        "compra_sugerida": 0.0,
        "dias_cobertura_est": round(dias_cobertura, 1),
        "estado_inventario": estado,
        "accion_recomendada": "Stock suficiente",
    }


def _indexar_stock_por_codigo(stock_map):
    por_codigo = {}
    for (cod_s, loc_s), st_info in stock_map.items():
        cod_key = str(cod_s).strip()
        if cod_key not in por_codigo:
            por_codigo[cod_key] = {"cd": 0.0, "suc": 0.0}
        st_val = float(st_info.get("stock", 0.0))
        if _es_ubicacion_cd(loc_s):
            por_codigo[cod_key]["cd"] += st_val
        else:
            por_codigo[cod_key]["suc"] += st_val
    return por_codigo


def construir_compra_centralizada_cd(df_matriz, stock_map, dias_reposicion_default=30):
    """Construye el acumulado global costeado por SKU para toda la cadena."""
    if df_matriz.empty:
        return pd.DataFrame()

    stock_idx = _indexar_stock_por_codigo(stock_map)
    filas_cd = []

    for codigo, grp in df_matriz.groupby("codigo", sort=False):
        cod_str = str(codigo).strip()
        mask_suc = ~grp["local"].apply(_es_ubicacion_cd)
        grp_suc = grp[mask_suc] if mask_suc.any() else grp

        demanda_red_mensual = float(grp_suc["pronostico"].sum())
        necesidad_red_horizonte = float(grp_suc["demanda_objetivo_periodo"].sum())
        dias_rep_sku = int(grp_suc["dias_reposicion"].max()) if "dias_reposicion" in grp_suc.columns else int(dias_reposicion_default)

        stock_seguridad_red = round(float(grp_suc["stock_seguridad"].sum()), 2) if "stock_seguridad" in grp_suc.columns else 0.0
        stock_minimo_red = round(float(grp_suc["stock_minimo"].sum()), 2) if "stock_minimo" in grp_suc.columns else 0.0
        stock_maximo_red = round(float(grp_suc["stock_maximo"].sum()), 2) if "stock_maximo" in grp_suc.columns else 0.0

        st_cod = stock_idx.get(cod_str, {"cd": 0.0, "suc": 0.0})
        stock_cd_matriz = st_cod["cd"]
        stock_sucursales = st_cod["suc"]
        stock_cadena_total = stock_cd_matriz + stock_sucursales
        compra_centralizada = max(0.0, necesidad_red_horizonte - stock_cadena_total)

        demanda_diaria_red = demanda_red_mensual / 30.0
        cobertura_cadena_dias = (
            round(stock_cadena_total / demanda_diaria_red, 1)
            if demanda_diaria_red > 1e-6
            else (999.0 if stock_cadena_total > 0 else 0.0)
        )

        costo_unit = float(grp["costo_unitario"].max()) if "costo_unitario" in grp.columns else 0.0
        monto_compra_cd = round(compra_centralizada * max(0.0, costo_unit), 2)
        valor_stock_cadena = round(stock_cadena_total * max(0.0, costo_unit), 2)

        desc = str(grp["descripcion"].iloc[0] or codigo)
        prov_set = {str(p).strip() for p in grp["proveedor"] if pd.notna(p) and str(p).strip()}
        prov = ", ".join(sorted(prov_set)) if len(prov_set) <= 5 else f"{len(prov_set)} proveedores"
        cat = str(grp["categoria"].iloc[0] or "") if "categoria" in grp.columns else ""

        if compra_centralizada > 0:
            estado_cd = "COMPRAR_CD"
            accion_cd = f"Ordenar compra global: {math.ceil(compra_centralizada)} u ({dias_rep_sku} días red)"
        elif stock_cadena_total > max(2.8 * max(necesidad_red_horizonte, 1.0), 1.0):
            estado_cd = "SOBRE_STOCK_CADENA"
            accion_cd = "No comprar para CD: stock total de la cadena cubre con holgura"
        else:
            estado_cd = "CUBIERTO_CADENA"
            accion_cd = "Stock total de la cadena suficiente para la red"

        filas_cd.append({
            "codigo": codigo,
            "descripcion": desc,
            "categoria": cat,
            "proveedor": prov,
            "n_sucursales": int(grp_suc["local"].nunique()),
            "dias_reposicion": dias_rep_sku,
            "demanda_red_mensual": round(demanda_red_mensual, 2),
            "necesidad_red_horizonte": round(necesidad_red_horizonte, 2),
            "stock_seguridad_red": stock_seguridad_red,
            "stock_minimo_red": stock_minimo_red,
            "stock_maximo_red": stock_maximo_red,
            "stock_cd_matriz": round(stock_cd_matriz, 2),
            "stock_sucursales": round(stock_sucursales, 2),
            "stock_cadena_total": round(stock_cadena_total, 2),
            "compra_centralizada_cd": round(compra_centralizada, 2),
            "costo_unitario": round(max(0.0, costo_unit), 2),
            "monto_compra_cd_est": monto_compra_cd,
            "valor_stock_cadena_est": valor_stock_cadena,
            "cobertura_cadena_dias": cobertura_cadena_dias,
            "estado_cd": estado_cd,
            "accion_cd": accion_cd,
        })

    df_cd = pd.DataFrame(filas_cd)
    return df_cd.sort_values(
        by=["monto_compra_cd_est", "compra_centralizada_cd", "codigo"],
        ascending=[False, False, True],
    ).reset_index(drop=True)


def construir_ventas_globales_mensuales(df_matriz, cols_meses, df_global=None):
    """
    Construye la tabla global mensual con MESES EN COLUMNAS y COSTEADA ($):
    - 1 fila por SKU con unidades mensuales (U_YYYY-MM) y monto costeado mensual (USD_YYYY-MM)
    - Totales y promedios mensuales por SKU
    - Fila final TOTAL_CADENA con el acumulado global de toda la red
    """
    if df_matriz is None or df_matriz.empty:
        return pd.DataFrame()

    cols_m_ord = sorted([
        c for c in (cols_meses or [])
        if isinstance(c, str) and len(c) == 7 and c[4] == "-" and c[:4].isdigit() and c[5:7].isdigit()
    ])

    df_m = df_matriz.copy()
    for c_num in ["costo_unitario"] + cols_m_ord:
        if c_num in df_m.columns:
            df_m[c_num] = pd.to_numeric(df_m[c_num], errors="coerce").fillna(0.0)

    base_sku = df_m.groupby("codigo", as_index=False, sort=False).agg(
        descripcion=("descripcion", lambda s: next((str(x).strip() for x in s if pd.notna(x) and str(x).strip()), "")),
        categoria=("categoria", lambda s: next((str(x).strip() for x in s if pd.notna(x) and str(x).strip()), "")),
        proveedor=("proveedor", lambda s: next((str(x).strip() for x in s if pd.notna(x) and str(x).strip()), "")),
        costo_unitario=("costo_unitario", "max"),
    )

    if df_global is not None and not df_global.empty and "codigo" in df_global.columns and "costo_unitario" in df_global.columns:
        cost_map = df_global.set_index("codigo")["costo_unitario"].to_dict()
        base_sku["costo_unitario"] = np.where(
            base_sku["costo_unitario"] > 0,
            base_sku["costo_unitario"],
            base_sku["codigo"].map(cost_map).fillna(0.0),
        )

    base_sku["costo_unitario"] = pd.to_numeric(base_sku["costo_unitario"], errors="coerce").fillna(0.0).round(2)

    if not cols_m_ord:
        return base_sku

    df_u = df_m.groupby("codigo", as_index=True)[cols_m_ord].sum()
    df_u.columns = [f"U_{m}" for m in cols_m_ord]

    costos_idx = base_sku.set_index("codigo")["costo_unitario"].reindex(df_u.index).fillna(0.0)
    df_usd = df_u.mul(costos_idx, axis=0).round(2)
    df_usd.columns = [f"USD_{m}" for m in cols_m_ord]

    cols_u = [f"U_{m}" for m in cols_m_ord]
    cols_usd = [f"USD_{m}" for m in cols_m_ord]

    df_vm = base_sku.set_index("codigo").join(df_u).join(df_usd)
    df_vm["total_u"] = df_vm[cols_u].sum(axis=1).round(2)
    df_vm["prom_mensual_u"] = (df_vm["total_u"] / max(len(cols_u), 1)).round(2)
    df_vm["total_usd"] = df_vm[cols_usd].sum(axis=1).round(2)
    df_vm["prom_mensual_usd"] = (df_vm["total_usd"] / max(len(cols_usd), 1)).round(2)

    df_vm = df_vm.sort_values(by="total_usd", ascending=False).reset_index()

    fila_total = {
        "codigo": "TOTAL_CADENA",
        "descripcion": "TOTAL CONSOLIDADO CADENA",
        "categoria": "",
        "proveedor": "",
        "costo_unitario": "",
    }
    for c_n in cols_u + cols_usd + ["total_u", "prom_mensual_u", "total_usd", "prom_mensual_usd"]:
        fila_total[c_n] = round(float(df_vm[c_n].sum()), 2)

    return pd.concat([df_vm, pd.DataFrame([fila_total])], ignore_index=True)


# ==============================================================================
# 5. ORQUESTADOR POR SERIE
# ==============================================================================

def predecir_serie_sku(anios, meses, cantidades, stock_actual=0.0, dias_reposicion=30, umbral_cv=0.25, hacer_backtest=False):
    n = len(cantidades)
    anio_next, mes_next = siguiente_anio_mes(anios[-1], meses[-1])
    n_activos = sum(1 for q in cantidades if q > 0)
    cv_limpio = cv_serie_limpia(cantidades)

    if n_activos <= 3:
        res_poca = predecir_poca_actividad(cantidades)
        inv = evaluar_inventario(res_poca["pronostico"], res_poca["rango_80"], stock_actual, dias_reposicion, n_activos, cantidades)
        return {
            "anio_siguiente": anio_next,
            "mes_siguiente": mes_next,
            "n_meses_ventana": n,
            "meses_activos": n_activos,
            "cv_limpio_pct": round(cv_limpio * 100.0, 2),
            "umbral_cv_usado": round(umbral_cv * 100.0, 1),
            "regimen": res_poca["regimen"],
            "pronostico": res_poca["pronostico"],
            "rango_80": res_poca["rango_80"],
            "smape_bt_pct": None,
            "stock_actual": round(float(stock_actual), 2),
            "dias_reposicion": dias_reposicion,
            "sesgo_por_periodo": {},
            "meses_sesgo": "",
            **inv,
        }

    res_ens = _pronostico_ensamble_dado_umbral(
        anios, meses, cantidades, umbral_cv=umbral_cv, horizonte_backtest=2, hacer_backtest=hacer_backtest
    )
    inv = evaluar_inventario(
        res_ens["pronostico"], res_ens["rango_80"], stock_actual, dias_reposicion, n_activos, cantidades
    )
    return {
        **res_ens,
        "stock_actual": round(float(stock_actual), 2),
        "dias_reposicion": dias_reposicion,
        **inv,
    }


# ==============================================================================
# 6. INSPECCIÓN TABULAR, RANGO DE MESES, MAPEO Y CARGA RÁPIDA
# ==============================================================================

ESPEC_CAMPOS_VENTAS = {
    "codigo": {
        "requerido": True,
        "etiqueta": "Código / SKU",
        "palabras_clave": ["codigo", "código", "sku", "cod", "item", "articulo", "artículo", "producto", "id_prod"],
    },
    "periodo": {
        "requerido": True,
        "etiqueta": "Mes de venta / Fecha de venta",
        "palabras_clave": ["mes", "fecha", "periodo", "período", "fec", "date", "year_month", "yyyymm"],
    },
    "cantidad": {
        "requerido": True,
        "etiqueta": "Cantidad vendida",
        "palabras_clave": ["cantidad", "cant", "unidad", "unidades", "unid", "venta", "ventas", "facturad", "q_vend", "suma_de_cantidad"],
    },
    "anio": {
        "requerido": False,
        "etiqueta": "Año (opcional si ya viene en fecha/período)",
        "palabras_clave": ["año", "anio", "ano", "year", "ejercicio"],
    },
    "sucursal": {
        "requerido": False,
        "etiqueta": "Sucursal / Local (opcional)",
        "palabras_clave": ["sucursal", "local", "agencia", "tienda", "punto", "bodega", "almacen", "almacén", "sede"],
    },
    "descripcion": {
        "requerido": False,
        "etiqueta": "Descripción (opcional)",
        "palabras_clave": ["descripcion", "descripción", "desc", "nombre", "detalle", "producto"],
    },
    "categoria": {
        "requerido": False,
        "etiqueta": "Categoría (opcional)",
        "palabras_clave": ["categoria", "categoría", "cat", "linea", "línea", "familia", "grupo", "rubro"],
    },
    "costo_unitario": {
        "requerido": False,
        "etiqueta": "Costo unitario (opcional)",
        "palabras_clave": ["costo", "costo_unitario", "cost_unit", "valor_unit", "precio_costo", "precio_unitario"],
    },
    "proveedor": {
        "requerido": False,
        "etiqueta": "Proveedor (opcional)",
        "palabras_clave": ["proveedor", "supplier", "fabricante", "marca"],
    },
}

ESPEC_CAMPOS_STOCK = {
    "codigo": {
        "requerido": True,
        "etiqueta": "Código / SKU",
        "palabras_clave": ["codigo", "código", "sku", "cod", "item", "articulo", "artículo", "producto"],
    },
    "stock": {
        "requerido": True,
        "etiqueta": "Stock actual",
        "palabras_clave": ["stock", "saldo", "existencia", "existencias", "inventario", "disponible", "disp"],
    },
    "local": {
        "requerido": False,
        "etiqueta": "Sucursal / Local / CD (opcional)",
        "palabras_clave": ["local", "sucursal", "agencia", "bodega", "tienda", "almacen", "almacén", "sede", "cd"],
    },
    "dias_reposicion": {
        "requerido": False,
        "etiqueta": "Días de reposición / Días de inventario (opcional)",
        "palabras_clave": [
            "dias_reposicion", "días_reposicion", "dias de reposicion", "días de reposición",
            "dias_inventario", "días_inventario", "dias de inventario", "días de inventario",
            "dias inventario", "días inventario", "dias", "reposicion", "reposición", "inventario",
            "lead_time", "cobertura",
        ],
    },
    "costo_unitario": {
        "requerido": False,
        "etiqueta": "Costo unitario (opcional)",
        "palabras_clave": ["costo", "costo_unitario", "precio_unitario", "precio"],
    },
    "proveedor": {
        "requerido": False,
        "etiqueta": "Proveedor (opcional)",
        "palabras_clave": ["proveedor", "supplier", "fabricante"],
    },
    "descripcion": {
        "requerido": False,
        "etiqueta": "Descripción (opcional)",
        "palabras_clave": ["descripcion", "descripción", "producto", "nombre"],
    },
}


def _norm_col_name(texto):
    t = str(texto or "").strip().lower()
    t = re.sub(r"[^a-z0-9áéíóúñ_ ]+", " ", t)
    return re.sub(r"\s+", "_", t.strip())


def _puntuar_columna(nombre_col, palabras_clave):
    norm = _norm_col_name(nombre_col)
    if not norm:
        return 0.0
    puntaje = 0.0
    for kw in palabras_clave:
        kw_norm = _norm_col_name(kw)
        if norm == kw_norm:
            puntaje = max(puntaje, 1.0)
        elif kw_norm in norm.split("_"):
            puntaje = max(puntaje, 0.85)
        elif kw_norm in norm:
            puntaje = max(puntaje, 0.70)
    return puntaje


def listar_hojas_excel(ruta_archivo):
    if not ruta_archivo or not os.path.exists(ruta_archivo):
        return []
    ext = os.path.splitext(ruta_archivo)[1].lower()
    if ext in (".xlsx", ".xls"):
        with pd.ExcelFile(ruta_archivo) as xl:
            return list(xl.sheet_names)
    return []


def inspeccionar_tabla_excel(ruta_archivo, hoja=None, max_muestras=3):
    ext = os.path.splitext(ruta_archivo)[1].lower()
    hojas = listar_hojas_excel(ruta_archivo)
    if ext in (".xlsx", ".xls"):
        hoja_usar = hoja if (hoja is not None and hoja in hojas) else (hojas[0] if hojas else 0)
        df_head = pd.read_excel(ruta_archivo, sheet_name=hoja_usar, nrows=50)
    elif ext == ".csv":
        hoja_usar = None
        df_head = pd.read_csv(ruta_archivo, nrows=50)
    else:
        raise ValueError(f"Formato no soportado ({ext}). Usa .xlsx, .xls o .csv")

    advertencias = []
    if df_head.empty:
        advertencias.append("La hoja seleccionada no tiene filas de datos.")

    cols = [str(c).strip() for c in df_head.columns]
    if not cols or all(c == "" or c.lower().startswith("unnamed") for c in cols):
        advertencias.append(
            "No se detectaron nombres de columna claros en la fila 1. Asegúrate de que la primera fila tenga los encabezados y no títulos ni celdas combinadas."
        )

    meses_cortos = ("ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic", "jan", "apr", "aug", "dec")
    cols_mes_horiz = sum(
        1 for c in cols if any(re.fullmatch(rf"{m}[a-z0-9_]*", _norm_col_name(c)) for m in meses_cortos)
    )
    if cols_mes_horiz >= 3:
        advertencias.append(
            "Se detectaron varias columnas de meses en horizontal (tabla cruzada). La herramienta requiere formato tabular: una fila por registro."
        )

    muestras = {}
    for c in df_head.columns:
        c_str = str(c).strip()
        vals = df_head[c].dropna().astype(str).str.strip()
        vals = vals[vals != ""].head(max_muestras).tolist()
        muestras[c_str] = vals

    return {
        "hojas": hojas,
        "hoja_actual": hoja_usar,
        "total_filas": int(len(df_head)),
        "columnas": cols,
        "muestras": muestras,
        "advertencias": advertencias,
    }


def analizar_mapeo_columnas(info_tabla, especificacion, umbral=0.65):
    cols = info_tabla["columnas"]
    muestras = info_tabla["muestras"]

    mapeo_sugerido = {}
    confirmaciones = []

    for campo, cfg in especificacion.items():
        scores = sorted(
            [(c, _puntuar_columna(c, cfg["palabras_clave"])) for c in cols],
            key=lambda x: x[1],
            reverse=True,
        )
        candidatas = [c for c, sc in scores if sc >= umbral]
        mejor_col, mejor_sc = scores[0] if scores else (None, 0.0)

        if mejor_sc >= umbral:
            mapeo_sugerido[campo] = mejor_col
            if len(candidatas) > 1:
                confirmaciones.append({
                    "campo": campo,
                    "etiqueta": cfg["etiqueta"],
                    "requerido": cfg["requerido"],
                    "sugerida": mejor_col,
                    "motivo": "Hay varias columnas parecidas; confirma cuál usar.",
                    "opciones": [{"columna": c, "muestra": muestras.get(c, [])[:3]} for c in candidatas],
                })
        else:
            mapeo_sugerido[campo] = None
            if cfg["requerido"]:
                confirmaciones.append({
                    "campo": campo,
                    "etiqueta": cfg["etiqueta"],
                    "requerido": True,
                    "sugerida": None,
                    "motivo": "Campo obligatorio no detectado automáticamente; elige la columna.",
                    "opciones": [{"columna": c, "muestra": muestras.get(c, [])[:3]} for c in cols],
                })

    return {
        "requiere_confirmacion": len(confirmaciones) > 0,
        "mapeo_sugerido": mapeo_sugerido,
        "confirmaciones": confirmaciones,
    }


MESES_MAP = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4,
    "mayo": 5, "junio": 6, "julio": 7, "agosto": 8,
    "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12,
    "ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
    "jul": 7, "ago": 8, "sep": 9, "set": 9, "oct": 10, "nov": 11, "dic": 12,
}


def parsear_mes(val):
    if pd.isna(val):
        return None
    s = str(val).strip()
    if s.isdigit():
        m = int(s)
        return m if 1 <= m <= 12 else None
    try:
        m = int(float(s))
        return m if 1 <= m <= 12 else None
    except ValueError:
        return MESES_MAP.get(s.lower())


def _extraer_anio_mes_flexible(df, col_periodo, col_anio=None):
    if col_anio and col_anio in df.columns:
        mes_num = df[col_periodo].apply(parsear_mes)
        anio_num = pd.to_numeric(df[col_anio], errors="coerce")
        if mes_num.notna().sum() > 0 and anio_num.notna().sum() > 0:
            return anio_num, mes_num

    s_raw = df[col_periodo].astype(str).str.strip()
    dt = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")

    mask_yyyymm = s_raw.str.fullmatch(r"\d{6}")
    if mask_yyyymm.any():
        dt.loc[mask_yyyymm] = pd.to_datetime(s_raw.loc[mask_yyyymm] + "01", format="%Y%m%d", errors="coerce")

    pend = dt.isna()
    if pend.any():
        dt.loc[pend] = pd.to_datetime(s_raw.loc[pend], errors="coerce", dayfirst=True)

    anio_out = dt.dt.year.astype("float64")
    mes_out = dt.dt.month.astype("float64")

    sin_fecha = anio_out.isna() | mes_out.isna()
    if sin_fecha.any():
        mes_solo = df.loc[sin_fecha, col_periodo].apply(parsear_mes)
        val_m = mes_solo.notna()
        if val_m.any():
            idx_v = mes_solo[val_m].index
            mes_out.loc[idx_v] = mes_solo.loc[idx_v].astype(float)
            anio_out.loc[idx_v] = float(pd.Timestamp.today().year)

    return anio_out, mes_out


def detectar_rango_meses_archivo(ruta_archivo, hoja=None, mapeo_ventas=None):
    if not ruta_archivo or not os.path.exists(ruta_archivo):
        return None
    ext_h = os.path.splitext(ruta_archivo)[1].lower()
    if ext_h in (".xlsx", ".xls"):
        hojas_v = listar_hojas_excel(ruta_archivo)
        hoja_usar = hoja if (hoja is not None and hoja in hojas_v) else (hojas_v[0] if hojas_v else 0)
        df_hist = pd.read_excel(ruta_archivo, sheet_name=hoja_usar)
    elif ext_h == ".csv":
        df_hist = pd.read_csv(ruta_archivo)
    else:
        return None

    df_hist.columns = df_hist.columns.str.strip()
    m_v = mapeo_ventas or {}
    col_anio = m_v.get("anio") or _buscar_col(df_hist.columns, ["Año", "Anio", "Ano", "año", "anio", "ano"])
    col_mes = m_v.get("periodo") or _buscar_col(df_hist.columns, ["Mes", "mes", "Periodo", "periodo", "Fecha", "fecha"])
    if not col_mes:
        return None

    anio_s, mes_s = _extraer_anio_mes_flexible(df_hist, col_mes, col_anio=col_anio)
    val = pd.DataFrame({"a": anio_s, "m": mes_s}).dropna()
    if val.empty:
        return None

    ym_idx = val["a"].astype(int) * 12 + (val["m"].astype(int) - 1)
    min_idx = int(ym_idx.min())
    max_idx = int(ym_idx.max())
    min_a, min_m = _idx_a_ym(min_idx)
    max_a, max_m = _idx_a_ym(max_idx)
    total_meses = max_idx - min_idx + 1

    meses_disponibles = []
    for idx_i in range(min_idx, max_idx + 1):
        a_i, m_i = _idx_a_ym(idx_i)
        meses_disponibles.append({
            "ym_idx": idx_i,
            "anio": a_i,
            "mes": m_i,
            "etiqueta": formatear_ym_es(a_i, m_i),
        })

    return {
        "min_idx": min_idx,
        "max_idx": max_idx,
        "min_anio": min_a,
        "min_mes": min_m,
        "max_anio": max_a,
        "max_mes": max_m,
        "min_texto": formatear_ym_es(min_a, min_m),
        "max_texto": formatear_ym_es(max_a, max_m),
        "total_meses": total_meses,
        "meses_disponibles": meses_disponibles,
    }


def _buscar_col(columnas, candidatos):
    mapa_lower = {str(c).strip().lower(): c for c in columnas}
    for cand in candidatos:
        key = cand.strip().lower()
        if key in mapa_lower:
            return mapa_lower[key]
    return None


def _limpiar_serie_numero_df(df, col_name):
    s = df[col_name]
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_numeric(s, errors="coerce").fillna(0.0)
    limpia = (
        s.astype(str)
        .str.strip()
        .str.replace("$", "", regex=False)
        .str.replace(",", "", regex=False)
    )
    return pd.to_numeric(limpia, errors="coerce").fillna(0.0)


def cargar_stock_flexible(
    ruta_stock="stock_actual.xlsx",
    dias_reposicion_default=30,
    mapeo_stock=None,
    hoja_stock=None,
):
    if not ruta_stock or not os.path.exists(ruta_stock):
        print(f"Aviso: No se encontro '{ruta_stock}'. Se asumira stock=0 y {dias_reposicion_default} dias por defecto.")
        return {}, False

    ext = os.path.splitext(ruta_stock)[1].lower()
    if ext in (".xlsx", ".xls"):
        hojas = listar_hojas_excel(ruta_stock)
        hoja_usar = hoja_stock if (hoja_stock is not None and hoja_stock in hojas) else (hojas[0] if hojas else 0)
        df_stock = pd.read_excel(ruta_stock, sheet_name=hoja_usar)
    else:
        df_stock = pd.read_csv(ruta_stock)

    df_stock.columns = df_stock.columns.str.strip()
    m_stk = mapeo_stock or {}

    col_cod = m_stk.get("codigo") or _buscar_col(df_stock.columns, ["Codigo", "Código", "codigo", "código", "SKU", "Sku", "sku", "Item", "item"])
    col_loc = m_stk.get("local") or _buscar_col(df_stock.columns, ["Local", "local", "Sucursal", "sucursal", "Agencia", "agencia", "Bodega", "bodega"])
    col_stk = m_stk.get("stock") or _buscar_col(df_stock.columns, ["Stock", "stock", "Saldo", "saldo", "Existencia", "existencia", "Inventario", "inventario"])

    col_desc = m_stk.get("descripcion") or _buscar_col(df_stock.columns, ["Descripción", "Descripcion", "descripción", "descripcion", "Producto", "producto", "Nombre"])
    col_dias = m_stk.get("dias_reposicion") or _buscar_col(df_stock.columns, [
        "Dias_Reposicion", "Dias Reposicion", "Días_Reposicion", "Días Reposicion", "dias_reposicion", "Dias", "Días",
        "Dias_Inventario", "Dias Inventario", "Días_Inventario", "Días Inventario", "dias de inventario", "días de inventario",
        "Dias de Reposicion", "Días de Reposición",
    ])
    col_costo = m_stk.get("costo_unitario") or _buscar_col(df_stock.columns, ["Costo_Unitario", "Costo Unitario", "Costo", "costo", "Precio_Unitario", "Precio"])
    col_prov = m_stk.get("proveedor") or _buscar_col(df_stock.columns, ["Proveedor", "proveedor", "Supplier", "Fabricante"])

    faltantes = [n for n, c in [("Codigo", col_cod), ("Stock", col_stk)] if not c]
    if faltantes:
        raise ValueError(f"Faltan columnas minimas en '{ruta_stock}': {faltantes}. Encontradas: {list(df_stock.columns)}")

    df_s = df_stock.dropna(subset=[col_cod]).copy()
    df_s["_cod"] = df_s[col_cod].astype(str).str.strip()
    df_s = df_s[df_s["_cod"] != ""]

    if col_loc:
        df_s["_loc"] = df_s[col_loc].fillna("General").astype(str).str.strip().replace("", "General")
    else:
        df_s["_loc"] = "General"

    df_s["_stk"] = _limpiar_serie_numero_df(df_s, col_stk).clip(lower=0.0)

    if col_dias:
        d_num = _limpiar_serie_numero_df(df_s, col_dias)
        df_s["_dias"] = np.where(d_num >= 1.0, np.rint(d_num).astype(int), int(dias_reposicion_default))
    else:
        df_s["_dias"] = int(dias_reposicion_default)

    df_s["_costo"] = _limpiar_serie_numero_df(df_s, col_costo).clip(lower=0.0) if col_costo else 0.0
    df_s["_prov"] = df_s[col_prov].fillna("").astype(str).str.strip() if col_prov else ""
    df_s["_desc"] = df_s[col_desc].fillna("").astype(str).str.strip() if col_desc else ""

    agg_s = df_s.groupby(["_cod", "_loc"], as_index=False, sort=False).agg(
        stock=("_stk", "sum"),
        dias=("_dias", "max"),
        costo=("_costo", "max"),
        proveedor=("_prov", "first"),
        descripcion=("_desc", "first"),
    )

    mapa = {}
    for cod, loc, stk, dias, costo, prov, desc in zip(
        agg_s["_cod"], agg_s["_loc"], agg_s["stock"], agg_s["dias"], agg_s["costo"], agg_s["proveedor"], agg_s["descripcion"]
    ):
        mapa[(cod, loc)] = {
            "stock": float(stk),
            "dias": int(dias),
            "costo": float(costo),
            "proveedor": str(prov),
            "descripcion": str(desc),
        }

    return mapa, True


def construir_tablas_resumen(df_matriz, a_prox, m_prox, umbral_optimo=0.25, resumen_umbrales=None, df_cd=None, etiqueta_rango=None, df_vm=None):
    if df_matriz.empty:
        return [
            {
                "titulo": "1. INDICADORES GENERALES",
                "headers": ["Indicador", "Valor"],
                "rows": [["Periodo Proyectado", f"{a_prox}-{m_prox:02d}"]],
                "col_types": ["text", "text"],
                "total_row": None,
            }
        ]

    tiene_costo = bool((df_matriz["costo_unitario"] > 0).any())
    tiene_prov = bool(df_matriz["proveedor"].astype(str).str.strip().ne("").any())

    total_items = int(len(df_matriz))
    total_locales = int(df_matriz["local"].nunique())
    total_skus = int(df_matriz["codigo"].nunique())
    total_compra_u = round(float(df_matriz["compra_sugerida"].sum()), 2)
    total_compra_usd = round(float(df_matriz["monto_compra_est"].sum()), 2)
    smape_prom = round(float(df_matriz["smape_bt_pct"].dropna().mean()), 2) if df_matriz["smape_bt_pct"].notna().any() else None

    bloques = []

    detalle_umb = ""
    if resumen_umbrales:
        partes = [f"{int(k*100)}%={v}%" for k, v in sorted(resumen_umbrales.items()) if v is not None]
        if partes:
            detalle_umb = " | Evaluados (sMAPE): " + ", ".join(partes)

    filas_gen = [
        ["Periodo Proyectado", f"{a_prox}-{m_prox:02d}", "Mes siguiente al corte historico considerado"],
    ]
    if etiqueta_rango:
        filas_gen.append(["Ventana Historica Considerada", etiqueta_rango, "Meses completos incluidos en el calculo"])
    filas_gen.extend([
        ["SKUs Unicos / Registros Local-SKU", f"{total_skus} SKUs / {total_items} filas", f"Distribuidos en {total_locales} locales"],
        ["Umbral CV Seleccionado (Serie Limpia)", f"{umbral_optimo*100:.0f}%", f"Elegido automaticamente por menor sMAPE{detalle_umb}"],
    ])
    if df_cd is not None and not df_cd.empty:
        u_cd = round(float(df_cd["compra_centralizada_cd"].sum()), 2)
        filas_gen.append([
            "Compra Global Sugerida para la Cadena (u)",
            u_cd,
            "Demanda consolidada de la red vs. stock total de la cadena",
        ])
    if tiene_costo and df_cd is not None and not df_cd.empty:
        usd_cd = round(float(df_cd["monto_compra_cd_est"].sum()), 2)
        val_stk_cd = round(float(df_cd["valor_stock_cadena_est"].sum()), 2) if "valor_stock_cadena_est" in df_cd.columns else 0.0
        filas_gen.append([
            "Inversion Estimada Compra Global ($)",
            usd_cd,
            "Costeado segun costo unitario del SKU",
        ])
        filas_gen.append([
            "Valor Stock Actual de la Cadena ($)",
            val_stk_cd,
            "Inventario total consolidado costeado",
        ])
    if df_vm is not None and not df_vm.empty and "total_usd" in df_vm.columns and "codigo" in df_vm.columns:
        vta_hist_usd = round(
            float(pd.to_numeric(df_vm.loc[df_vm["codigo"] != "TOTAL_CADENA", "total_usd"], errors="coerce").fillna(0.0).sum()),
            2,
        )
        filas_gen.append([
            "Venta Historica Global Costeada ($)",
            vta_hist_usd,
            "Acumulado historico de la cadena valorizado a costo unitario",
        ])
    filas_gen.extend([
        ["Suma Sugeridos por Local (Respaldo)", total_compra_u, "Referencia desglosada por sucursal"],
        ["Inversion Estimada por Locales ($)", total_compra_usd, "Referencia desglosada por sucursal"],
        [
            "Error Promedio Historico (sMAPE %)",
            smape_prom if smape_prom is not None else "N/A",
            "Menor porcentaje indica mayor precision del modelo",
        ],
    ])

    bloques.append({
        "titulo": "1. INDICADORES GENERALES",
        "headers": ["Indicador", "Valor", "Observacion"],
        "rows": filas_gen,
        "col_types": ["text", "num_or_text", "text"],
        "total_row": None,
    })

    filas_est = []
    tot_est_items = 0
    tot_est_u = 0.0
    tot_est_usd = 0.0

    for estado, grp in df_matriz.groupby("estado_inventario", dropna=False):
        n_it = int(len(grp))
        u_cmp = round(float(grp["compra_sugerida"].sum()), 2)
        m_cmp = round(float(grp["monto_compra_est"].sum()), 2)
        cob_p = round(float(grp["dias_cobertura_est"].mean()), 1)

        tot_est_items += n_it
        tot_est_u += u_cmp
        tot_est_usd += m_cmp

        if tiene_costo:
            filas_est.append([str(estado), n_it, u_cmp, m_cmp, cob_p])
        else:
            filas_est.append([str(estado), n_it, u_cmp, cob_p])

    if tiene_costo:
        headers_est = ["Estado de Inventario", "Items", "Unidades Abastecimiento", "Monto Abastecimiento Est. ($)", "Cobertura Prom. (dias)"]
        types_est = ["text", "int", "num", "money", "dec1"]
        total_est = ["TOTAL GENERAL", tot_est_items, round(tot_est_u, 2), round(tot_est_usd, 2), ""]
    else:
        headers_est = ["Estado de Inventario", "Items", "Unidades Abastecimiento", "Cobertura Prom. (dias)"]
        types_est = ["text", "int", "num", "dec1"]
        total_est = ["TOTAL GENERAL", tot_est_items, round(tot_est_u, 2), ""]

    bloques.append({
        "titulo": "2. RESUMEN POR ESTADO DE INVENTARIO",
        "headers": headers_est,
        "rows": filas_est,
        "col_types": types_est,
        "total_row": total_est,
        "highlight_state_col": 0,
        "chart_col_idx": 2,
    })

    filas_loc = []
    tot_loc_items = 0
    tot_loc_u = 0.0
    tot_loc_usd = 0.0
    tot_loc_sobre = 0
    tot_loc_sinv = 0

    for local, grp in df_matriz.groupby("local", dropna=False):
        n_it = int(len(grp))
        u_cmp = round(float(grp["compra_sugerida"].sum()), 2)
        m_cmp = round(float(grp["monto_compra_est"].sum()), 2)
        n_sobre = int((grp["estado_inventario"] == "SOBRE_STOCK").sum())
        n_sinv = int(grp["estado_inventario"].astype(str).str.startswith("SIN_VENTA").sum())

        tot_loc_items += n_it
        tot_loc_u += u_cmp
        tot_loc_usd += m_cmp
        tot_loc_sobre += n_sobre
        tot_loc_sinv += n_sinv

        if tiene_costo:
            filas_loc.append([str(local), n_it, u_cmp, m_cmp, n_sobre, n_sinv])
        else:
            filas_loc.append([str(local), n_it, u_cmp, n_sobre, n_sinv])

    if tiene_costo:
        headers_loc = ["Local / Sucursal", "Items", "Unidades Abastecimiento", "Monto Abastecimiento Est. ($)", "Items Sobre-Stock", "Items Sin Venta"]
        types_loc = ["text", "int", "num", "money", "int", "int"]
        total_loc = ["TOTAL POR LOCALES", tot_loc_items, round(tot_loc_u, 2), round(tot_loc_usd, 2), tot_loc_sobre, tot_loc_sinv]
    else:
        headers_loc = ["Local / Sucursal", "Items", "Unidades Abastecimiento", "Items Sobre-Stock", "Items Sin Venta"]
        types_loc = ["text", "int", "num", "int", "int"]
        total_loc = ["TOTAL POR LOCALES", tot_loc_items, round(tot_loc_u, 2), tot_loc_sobre, tot_loc_sinv]

    bloques.append({
        "titulo": "3. RESUMEN POR LOCAL / SUCURSAL (RESPALDO)",
        "headers": headers_loc,
        "rows": filas_loc,
        "col_types": types_loc,
        "total_row": total_loc,
        "chart_col_idx": 3,
    })

    if tiene_prov:
        df_prov = df_matriz[df_matriz["proveedor"].astype(str).str.strip().ne("")]
        filas_prov = []
        tot_p_items = 0
        tot_p_comp_items = 0
        tot_p_u = 0.0
        tot_p_usd = 0.0

        for prov, grp in df_prov.groupby("proveedor", dropna=False):
            n_it = int(len(grp))
            n_comp = int((grp["compra_sugerida"] > 0).sum())
            u_cmp = round(float(grp["compra_sugerida"].sum()), 2)
            m_cmp = round(float(grp["monto_compra_est"].sum()), 2)

            tot_p_items += n_it
            tot_p_comp_items += n_comp
            tot_p_u += u_cmp
            tot_p_usd += m_cmp

            if tiene_costo:
                filas_prov.append([str(prov), n_it, n_comp, u_cmp, m_cmp])
            else:
                filas_prov.append([str(prov), n_it, n_comp, u_cmp])

        if tiene_costo:
            headers_prov = ["Proveedor", "Total Items", "Items Abastecimiento", "Unidades Abastecimiento", "Monto Abastecimiento Est. ($)"]
            types_prov = ["text", "int", "int", "num", "money"]
            total_prov = ["TOTAL PROVEEDORES", tot_p_items, tot_p_comp_items, round(tot_p_u, 2), round(tot_p_usd, 2)]
            c_idx_prov = 5
        else:
            headers_prov = ["Proveedor", "Total Items", "Items Abastecimiento", "Unidades Abastecimiento"]
            types_prov = ["text", "int", "int", "num"]
            total_prov = ["TOTAL PROVEEDORES", tot_p_items, tot_p_comp_items, round(tot_p_u, 2)]
            c_idx_prov = 4

        bloques.append({
            "titulo": "4. RESUMEN POR PROVEEDOR",
            "headers": headers_prov,
            "rows": filas_prov,
            "col_types": types_prov,
            "total_row": total_prov,
            "chart_col_idx": c_idx_prov,
        })

    return bloques


def escribir_y_formatear_resumen(wb, bloques_resumen):
    ws = wb.create_sheet(title="Resumen_Ejecutivo", index=0)
    ws.views.sheetView[0].showGridLines = True

    fill_banner = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    fill_sec = PatternFill(start_color="2C4D75", end_color="2C4D75", fill_type="solid")
    fill_hdr = PatternFill(start_color="3B6291", end_color="3B6291", fill_type="solid")
    fill_total = PatternFill(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    fill_comprar = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_sobre = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_sin_vta = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    font_banner = Font(color="FFFFFF", bold=True, size=12)
    font_sec = Font(color="FFFFFF", bold=True, size=10)
    font_hdr = Font(color="FFFFFF", bold=True, size=10)
    font_total = Font(color="102A43", bold=True, size=10)
    font_data = Font(color="102A43", size=10)

    borde_fino = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws.merge_cells("A1:F1")
    ws["A1"] = "RESUMEN EJECUTIVO - PLANIFICACION DE LA DEMANDA Y ABASTECIMIENTO GLOBAL"
    ws["A1"].fill = fill_banner
    ws["A1"].font = font_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    fila_actual = 3
    anchos_col = {}

    def _registrar_ancho(col_idx, texto):
        largo = len(str(texto or "")) + 4
        if largo > anchos_col.get(col_idx, 0):
            anchos_col[col_idx] = largo

    for bloque in bloques_resumen:
        headers = bloque["headers"]
        n_cols = len(headers)
        col_types = bloque["col_types"]
        state_col = bloque.get("highlight_state_col", None)

        if n_cols > 1:
            ws.merge_cells(start_row=fila_actual, start_column=1, end_row=fila_actual, end_column=n_cols)
        celda_tit = ws.cell(row=fila_actual, column=1, value=bloque["titulo"])
        celda_tit.fill = fill_sec
        celda_tit.font = font_sec
        celda_tit.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[fila_actual].height = 22
        fila_actual += 1

        fila_header_idx = fila_actual
        for c_idx, h_text in enumerate(headers, start=1):
            celda_h = ws.cell(row=fila_actual, column=c_idx, value=h_text)
            celda_h.fill = fill_hdr
            celda_h.font = font_hdr
            celda_h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            celda_h.border = borde_fino
            _registrar_ancho(c_idx, h_text)
        ws.row_dimensions[fila_actual].height = 22
        fila_actual += 1

        fila_inicio_datos = fila_actual
        for r_offset, row_vals in enumerate(bloque["rows"]):
            fila_fill = fill_zebra if r_offset % 2 == 1 else None
            if state_col is not None and state_col < len(row_vals):
                est_txt = str(row_vals[state_col] or "")
                if est_txt == "COMPRAR":
                    fila_fill = fill_comprar
                elif est_txt == "SOBRE_STOCK":
                    fila_fill = fill_sobre
                elif est_txt.startswith("SIN_VENTA"):
                    fila_fill = fill_sin_vta

            for c_idx, val in enumerate(row_vals, start=1):
                val_limpio = val
                if c_idx == 1 and (val is None or str(val).strip() == ""):
                    val_limpio = "Sin especificar"
                celda = ws.cell(row=fila_actual, column=c_idx, value=val_limpio)
                celda.font = font_data
                celda.border = borde_fino
                if fila_fill:
                    celda.fill = fila_fill

                ctype = col_types[c_idx - 1] if (c_idx - 1) < len(col_types) else "text"
                if isinstance(val_limpio, (int, float)):
                    if ctype == "int":
                        celda.number_format = "#,##0"
                    elif ctype == "money":
                        celda.number_format = "$#,##0.00"
                    elif ctype == "dec1":
                        celda.number_format = "#,##0.0"
                    else:
                        celda.number_format = "#,##0.00"
                    celda.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    celda.alignment = Alignment(horizontal="left", vertical="center")

                _registrar_ancho(c_idx, val_limpio)
            ws.row_dimensions[fila_actual].height = 20
            fila_actual += 1

        fila_fin_datos = fila_actual - 1

        if bloque.get("total_row"):
            for c_idx, val in enumerate(bloque["total_row"], start=1):
                celda_t = ws.cell(row=fila_actual, column=c_idx, value=val)
                celda_t.fill = fill_total
                celda_t.font = font_total
                celda_t.border = borde_fino
                ctype = col_types[c_idx - 1] if (c_idx - 1) < len(col_types) else "text"
                if isinstance(val, (int, float)):
                    if ctype == "int":
                        celda_t.number_format = "#,##0"
                    elif ctype == "money":
                        celda_t.number_format = "$#,##0.00"
                    else:
                        celda_t.number_format = "#,##0.00"
                    celda_t.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    celda_t.alignment = Alignment(horizontal="left", vertical="center")
                _registrar_ancho(c_idx, val)
            ws.row_dimensions[fila_actual].height = 21
            fila_actual += 1

        col_val_chart = bloque.get("chart_col_idx")
        if col_val_chart and fila_fin_datos >= fila_inicio_datos and col_val_chart <= n_cols and (fila_fin_datos - fila_inicio_datos) <= 60:
            chart = BarChart()
            chart.type = "col"
            chart.style = 10
            chart.title = f"{bloque['titulo']} - {headers[col_val_chart - 1]}"
            chart.x_axis.title = headers[0]
            chart.y_axis.title = headers[col_val_chart - 1]
            chart.x_axis.delete = False
            chart.y_axis.delete = False

            data_ref = Reference(ws, min_col=col_val_chart, min_row=fila_header_idx, max_row=fila_fin_datos)
            cats_ref = Reference(ws, min_col=1, min_row=fila_inicio_datos, max_row=fila_fin_datos)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.legend = None
            chart.width = 16.0
            chart.height = 6.8

            celda_ancla = f"{get_column_letter(n_cols + 2)}{fila_header_idx}"
            ws.add_chart(chart, celda_ancla)

        fila_minima_siguiente = fila_header_idx + 15
        if fila_actual < fila_minima_siguiente:
            fila_actual = fila_minima_siguiente

        fila_actual += 2

    for c_idx, ancho in anchos_col.items():
        letra = get_column_letter(c_idx)
        ws.column_dimensions[letra].width = min(max(ancho, 15), 42)


def _formatear_hoja_rapido(ws, columnas_numericas=None, columnas_moneda=None, freeze_cell="C2"):
    header_fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    total_font = Font(color="102A43", bold=True, size=10)

    max_r = ws.max_row
    max_c = ws.max_column
    if max_r < 1 or max_c < 1:
        return

    ws.freeze_panes = freeze_cell
    ws.auto_filter.ref = ws.dimensions

    col_names = {}
    for c in range(1, max_c + 1):
        h_val = ws.cell(row=1, column=c).value
        col_names[c] = h_val
        celda_hdr = ws.cell(row=1, column=c)
        celda_hdr.fill = header_fill
        celda_hdr.font = header_font
        celda_hdr.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    num_set = set(columnas_numericas or [])
    money_set = set(columnas_moneda or [])
    for c, name in col_names.items():
        col_letra = get_column_letter(c)
        if name in money_set:
            ws.column_dimensions[col_letra].number_format = "$#,##0.00"
        elif name in num_set:
            ws.column_dimensions[col_letra].number_format = "#,##0.00"
        h_len = len(str(name or ""))
        ws.column_dimensions[col_letra].width = min(max(h_len + 4, 13), 30)

    if max_r >= 2 and str(ws.cell(row=max_r, column=1).value or "") == "TOTAL_CADENA":
        for c in range(1, max_c + 1):
            celda_t = ws.cell(row=max_r, column=c)
            celda_t.fill = total_fill
            celda_t.font = total_font


def aplicar_formato_excel(ruta_archivo, bloques_resumen, columnas_numericas, columnas_moneda=None):
    from openpyxl import load_workbook

    wb = load_workbook(ruta_archivo)
    escribir_y_formatear_resumen(wb, bloques_resumen)

    if "Compra_Global_Cadena" in wb.sheetnames:
        _formatear_hoja_rapido(
            wb["Compra_Global_Cadena"],
            columnas_numericas=columnas_numericas,
            columnas_moneda=columnas_moneda,
            freeze_cell="C2",
        )

    if "Ventas_Globales_Mensuales" in wb.sheetnames:
        _formatear_hoja_rapido(
            wb["Ventas_Globales_Mensuales"],
            columnas_numericas=columnas_numericas,
            columnas_moneda=columnas_moneda,
            freeze_cell="C2",
        )

    if "Detalle_Por_Local" in wb.sheetnames:
        _formatear_hoja_rapido(
            wb["Detalle_Por_Local"],
            columnas_numericas=columnas_numericas,
            columnas_moneda=columnas_moneda,
            freeze_cell="E2",
        )

    wb.save(ruta_archivo)


def main(
    archivo_historico="ventas_historicas.xlsx",
    archivo_stock="stock_actual.xlsx",
    archivo_salida="resultado_prediccion_abastecimiento.xlsx",
    anio_corte=None,
    mes_corte=None,
    dias_reposicion_default=30,
    mapeo_ventas=None,
    mapeo_stock=None,
    hoja_ventas=None,
    hoja_stock=None,
    ym_inicio_idx=None,
    ym_fin_idx=None,
    excluir_no_inventariables=True,
    progress_callback=None,
):
    def _avanzar(pct, msg):
        print(msg)
        if progress_callback is not None:
            try:
                progress_callback(pct, msg)
            except Exception:
                pass

    _avanzar(0.08, "Cargando archivo de stock actual...")
    stock_map, existe_archivo_stock = cargar_stock_flexible(
        archivo_stock,
        dias_reposicion_default=dias_reposicion_default,
        mapeo_stock=mapeo_stock,
        hoja_stock=hoja_stock,
    )

    _avanzar(0.18, "Cargando archivo de ventas históricas...")
    ext_h = os.path.splitext(archivo_historico)[1].lower()
    if ext_h in (".xlsx", ".xls"):
        hojas_v = listar_hojas_excel(archivo_historico)
        hoja_v_usar = hoja_ventas if (hoja_ventas is not None and hoja_ventas in hojas_v) else (hojas_v[0] if hojas_v else 0)
        df_hist = pd.read_excel(archivo_historico, sheet_name=hoja_v_usar)
    else:
        df_hist = pd.read_csv(archivo_historico)

    df_hist.columns = df_hist.columns.str.strip()
    m_v = mapeo_ventas or {}

    col_anio = m_v.get("anio") or _buscar_col(df_hist.columns, ["Año", "Anio", "Ano", "año", "anio", "ano"])
    col_mes = m_v.get("periodo") or _buscar_col(df_hist.columns, ["Mes", "mes", "Periodo", "periodo", "Fecha", "fecha"])
    col_codigo = m_v.get("codigo") or _buscar_col(df_hist.columns, ["Código", "Codigo", "código", "codigo", "SKU", "Sku", "sku", "Item", "item"])
    col_cant = m_v.get("cantidad") or _buscar_col(df_hist.columns, ["Cantidad", "cantidad", "Suma de Cantidad", "Venta", "venta", "Unidades", "unidades"])
    col_local = m_v.get("sucursal") or _buscar_col(df_hist.columns, ["Local", "local", "Sucursal", "sucursal", "Agencia", "agencia", "Bodega", "bodega"])

    col_desc = m_v.get("descripcion") or _buscar_col(df_hist.columns, ["Descripción", "Descripcion", "descripción", "descripcion", "Producto", "producto", "Nombre", "nombre"])
    col_cat = m_v.get("categoria") or _buscar_col(df_hist.columns, ["Categoría", "Categoria", "categoría", "categoria", "Linea", "Familia", "Grupo"])
    col_prov = m_v.get("proveedor") or _buscar_col(df_hist.columns, ["Proveedor", "proveedor", "Supplier", "Fabricante"])
    col_costo = m_v.get("costo_unitario") or _buscar_col(df_hist.columns, ["Costo_Unitario", "Costo Unitario", "Costo", "costo", "Precio_Unitario", "Precio"])

    faltan_hist = [
        nombre for nombre, col in [
            ("Mes / Fecha de venta", col_mes),
            ("Código / SKU", col_codigo),
            ("Cantidad vendida", col_cant),
        ] if not col
    ]
    if faltan_hist:
        raise ValueError(f"Faltan columnas minimas en '{archivo_historico}': {faltan_hist}. Encontradas: {list(df_hist.columns)}")

    _avanzar(0.30, "Normalizando fechas y agrupando historial por SKU y sucursal...")
    anio_serie, mes_serie = _extraer_anio_mes_flexible(df_hist, col_mes, col_anio=col_anio)
    df_work = df_hist.copy()
    df_work["_anio"] = anio_serie
    df_work["_mes"] = mes_serie
    df_work["_cod"] = df_work[col_codigo].astype(str).str.strip()
    df_work["_cant"] = _limpiar_serie_numero_df(df_work, col_cant)
    df_work = df_work.dropna(subset=["_anio", "_mes"])
    df_work = df_work[df_work["_cod"] != ""]

    if df_work.empty:
        raise ValueError("No hay registros validos para proyectar.")

    df_work["_anio_i"] = df_work["_anio"].astype(int)
    df_work["_mes_i"] = df_work["_mes"].astype(int)
    df_work["_ym_idx"] = df_work["_anio_i"] * 12 + (df_work["_mes_i"] - 1)

    if ym_inicio_idx is not None:
        df_work = df_work[df_work["_ym_idx"] >= int(ym_inicio_idx)]
    if ym_fin_idx is not None:
        df_work = df_work[df_work["_ym_idx"] <= int(ym_fin_idx)]

    if df_work.empty:
        raise ValueError("No hay registros validos dentro del rango de meses seleccionado.")

    min_ym_idx = int(ym_inicio_idx) if ym_inicio_idx is not None else int(df_work["_ym_idx"].min())
    max_ym_idx_data = int(ym_fin_idx) if ym_fin_idx is not None else int(df_work["_ym_idx"].max())

    if anio_corte is not None and mes_corte is not None:
        corte_idx = _ym_a_idx(int(anio_corte), int(mes_corte))
    else:
        corte_idx = max_ym_idx_data

    if corte_idx < min_ym_idx:
        corte_idx = max_ym_idx_data

    a_corte, m_corte = _idx_a_ym(corte_idx)
    a_prox, m_prox = siguiente_anio_mes(a_corte, m_corte)
    etiqueta_rango = f"{formatear_ym_es(*_idx_a_ym(min_ym_idx))} a {formatear_ym_es(a_corte, m_corte)} ({corte_idx - min_ym_idx + 1} meses)"
    _avanzar(0.38, f"Ventana: {etiqueta_rango} -> Proyectando {a_prox}-{m_prox:02d}...")

    if col_local:
        df_work["_loc"] = df_work[col_local].fillna("General").astype(str).str.strip().replace("", "General")
    else:
        df_work["_loc"] = "General"

    df_work["_desc"] = df_work[col_desc].fillna("").astype(str).str.strip() if col_desc else ""
    df_work["_cat"] = df_work[col_cat].fillna("").astype(str).str.strip() if col_cat else ""
    df_work["_prov"] = df_work[col_prov].fillna("").astype(str).str.strip() if col_prov else ""
    df_work["_costo"] = _limpiar_serie_numero_df(df_work, col_costo).clip(lower=0.0) if col_costo else 0.0

    if excluir_no_inventariables:
        mask_no_inv = (
            df_work["_desc"].apply(_es_rubro_no_inventariable)
            | df_work["_cat"].apply(_es_rubro_no_inventariable)
            | df_work["_cod"].apply(_es_rubro_no_inventariable)
        )
        df_work = df_work[~mask_no_inv].copy()
        if df_work.empty:
            raise ValueError("Todos los registros fueron filtrados como rubros no inventariables.")

    agg_obs = df_work.groupby(["_cod", "_loc", "_ym_idx"], as_index=False, sort=False)["_cant"].sum()

    meta_series = df_work.groupby(["_cod", "_loc"], as_index=False, sort=False).agg(
        descripcion=("_desc", lambda s: next((x for x in s if x), "")),
        categoria=("_cat", lambda s: next((x for x in s if x), "")),
        proveedor=("_prov", lambda s: next((x for x in s if x), "")),
        costo=("_costo", "max"),
    )
    meta_lookup = {
        (c, l): {"descripcion": d or c, "categoria": cat, "proveedor": pr, "costo": float(cs)}
        for c, l, d, cat, pr, cs in zip(
            meta_series["_cod"], meta_series["_loc"], meta_series["descripcion"],
            meta_series["categoria"], meta_series["proveedor"], meta_series["costo"]
        )
    }

    obs_por_serie = {}
    for cod, loc, ym_i, q_sum in zip(agg_obs["_cod"], agg_obs["_loc"], agg_obs["_ym_idx"], agg_obs["_cant"]):
        obs_por_serie.setdefault((cod, loc), {})[int(ym_i)] = float(q_sum)

    todos_idx = list(range(min_ym_idx, corte_idx + 1))
    cols_meses = [f"{_idx_a_ym(i)[0]}-{_idx_a_ym(i)[1]:02d}" for i in todos_idx]

    series_preparadas = []
    for clave, obs_idx in obs_por_serie.items():
        if not obs_idx:
            continue
        prim_idx = max(min_ym_idx, min(obs_idx.keys()))
        if prim_idx > corte_idx:
            continue

        anios, meses, cant = [], [], []
        for idx_p in range(prim_idx, corte_idx + 1):
            a_p, m_p = _idx_a_ym(idx_p)
            anios.append(a_p)
            meses.append(m_p)
            cant.append(obs_idx.get(idx_p, 0.0))

        series_preparadas.append({
            "clave": clave,
            "info": meta_lookup[clave],
            "obs_idx": obs_idx,
            "anios": anios,
            "meses": meses,
            "cant": cant,
        })

    _avanzar(0.48, f"Calibrando umbral CV sobre {len(series_preparadas):,} series...")
    umbral_optimo, resumen_umbrales = seleccionar_mejor_umbral_cv(series_preparadas, max_muestra=300)

    stock_por_codigo = {}
    for (cod_s, loc_s), val_s in stock_map.items():
        if loc_s == "General" and cod_s not in stock_por_codigo:
            stock_por_codigo[cod_s] = val_s

    _avanzar(0.58, "Calculando pronósticos y estado de inventario por SKU y sucursal...")
    filas_matriz = []
    total_series = max(1, len(series_preparadas))

    for idx_s, item in enumerate(series_preparadas):
        if progress_callback is not None and idx_s % max(1, total_series // 20) == 0:
            pct_calc = 0.58 + 0.20 * (idx_s / total_series)
            _avanzar(pct_calc, f"Procesando series ({idx_s + 1:,}/{total_series:,})...")

        clave = item["clave"]
        cod_sku = clave[0]
        loc_sku = clave[1]
        info = item["info"]
        obs_idx = item["obs_idx"]
        anios = item["anios"]
        meses = item["meses"]
        cant = item["cant"]

        encontrado_en_stock = clave in stock_map or (cod_sku in stock_por_codigo)
        stk_info = stock_map.get(
            clave,
            stock_por_codigo.get(
                cod_sku,
                {"stock": 0.0, "dias": int(dias_reposicion_default), "costo": 0.0, "proveedor": "", "descripcion": ""},
            ),
        )
        costo_final = stk_info["costo"] if stk_info["costo"] > 0 else info["costo"]
        prov_final = stk_info["proveedor"] or info["proveedor"]
        desc_base = info["descripcion"] or cod_sku
        desc_final = desc_base if desc_base != cod_sku else (stk_info["descripcion"] or desc_base)

        res = predecir_serie_sku(
            anios, meses, cant,
            stock_actual=stk_info["stock"],
            dias_reposicion=stk_info["dias"],
            umbral_cv=umbral_optimo,
            hacer_backtest=False,
        )
        monto_compra = round(float(res["compra_sugerida"]) * max(0.0, costo_final), 2)

        fila = {
            "local": loc_sku,
            "proveedor": prov_final,
            "categoria": info["categoria"],
            "codigo": cod_sku,
            "descripcion": desc_final,
            "anio_siguiente": res["anio_siguiente"],
            "mes_siguiente": res["mes_siguiente"],
            "n_meses_ventana": res["n_meses_ventana"],
            "meses_activos": res["meses_activos"],
            "cv_limpio_pct": res["cv_limpio_pct"],
            "umbral_cv_pct": res["umbral_cv_usado"],
            "regimen": res["regimen"],
        }

        for idx_p, col_lbl in zip(todos_idx, cols_meses):
            fila[col_lbl] = round(obs_idx.get(idx_p, 0.0), 2)

        fila.update({
            "pronostico": res["pronostico"],
            "rango_80_min": res["rango_80"][0],
            "rango_80_max": res["rango_80"][1],
            "smape_bt_pct": res["smape_bt_pct"],
            "stock_actual": res["stock_actual"],
            "stock_seguridad": res["stock_seguridad"],
            "stock_minimo": res["stock_minimo"],
            "stock_maximo": res["stock_maximo"],
            "sin_dato_stock": not (existe_archivo_stock and encontrado_en_stock),
            "costo_unitario": round(max(0.0, costo_final), 2),
            "dias_reposicion": res["dias_reposicion"],
            "demanda_objetivo_periodo": res["demanda_objetivo_periodo"],
            "compra_sugerida": res["compra_sugerida"],
            "monto_compra_est": monto_compra,
            "dias_cobertura_est": res["dias_cobertura_est"],
            "estado_inventario": res["estado_inventario"],
            "accion_recomendada": res["accion_recomendada"],
            "meses_sesgo": res["meses_sesgo"],
        })

        filas_matriz.append(fila)

    _avanzar(0.80, "Consolidando compra global costeada y ventas globales mensuales...")
    df_matriz = pd.DataFrame(filas_matriz)
    if not df_matriz.empty:
        df_matriz = df_matriz.sort_values(
            by=["local", "proveedor", "codigo", "descripcion"],
            key=lambda s: s.astype(str).str.lower() if s.dtype == object else s,
        ).reset_index(drop=True)

    df_global = construir_compra_centralizada_cd(
        df_matriz=df_matriz,
        stock_map=stock_map,
        dias_reposicion_default=dias_reposicion_default,
    )

    df_vm = construir_ventas_globales_mensuales(
        df_matriz=df_matriz,
        cols_meses=cols_meses,
        df_global=df_global,
    )

    bloques_resumen = construir_tablas_resumen(
        df_matriz,
        a_prox,
        m_prox,
        umbral_optimo=umbral_optimo,
        resumen_umbrales=resumen_umbrales,
        df_cd=df_global,
        etiqueta_rango=etiqueta_rango,
        df_vm=df_vm,
    )

    cols_u = [f"U_{m}" for m in cols_meses]
    cols_usd = [f"USD_{m}" for m in cols_meses]
    cols_num = cols_meses + cols_u + [
        "cv_limpio_pct", "umbral_cv_pct", "pronostico", "rango_80_min", "rango_80_max",
        "smape_bt_pct", "stock_actual", "stock_seguridad", "stock_minimo", "stock_maximo",
        "demanda_objetivo_periodo", "compra_sugerida", "dias_cobertura_est",
        "demanda_red_mensual", "necesidad_red_horizonte",
        "stock_seguridad_red", "stock_minimo_red", "stock_maximo_red",
        "stock_cd_matriz", "stock_sucursales", "stock_cadena_total",
        "compra_centralizada_cd", "cobertura_cadena_dias",
        "total_u", "prom_mensual_u",
    ]
    cols_moneda = cols_usd + [
        "costo_unitario", "monto_compra_est", "monto_compra_cd_est",
        "valor_stock_cadena_est", "total_usd", "prom_mensual_usd",
    ]

    _avanzar(0.90, "Escribiendo libro Excel de salida (Compra Global, Ventas Mensuales y Respaldo Local)...")
    with pd.ExcelWriter(archivo_salida, engine="openpyxl") as writer:
        if not df_global.empty:
            df_global.to_excel(writer, sheet_name="Compra_Global_Cadena", index=False)
        if not df_vm.empty:
            df_vm.to_excel(writer, sheet_name="Ventas_Globales_Mensuales", index=False)
        if not df_matriz.empty:
            df_matriz.to_excel(writer, sheet_name="Detalle_Por_Local", index=False)

    _avanzar(0.95, "Aplicando formato y gráficos al Excel...")
    aplicar_formato_excel(
        archivo_salida,
        bloques_resumen,
        columnas_numericas=cols_num,
        columnas_moneda=cols_moneda,
    )
    _avanzar(1.0, f"Listo. Archivo exportado a '{archivo_salida}'.")


if __name__ == "__main__":
    main(
        archivo_historico="ventas_historicas.xlsx",
        archivo_stock="stock_actual.xlsx",
        archivo_salida="resultado_prediccion_abastecimiento.xlsx",
    )
