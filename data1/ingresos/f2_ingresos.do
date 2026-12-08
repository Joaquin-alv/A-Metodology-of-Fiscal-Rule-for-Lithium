*===============================================================================
* F2 — INGRESO FISCAL DEL LITIO: EFECTIVO, ESTRUCTURAL Y CÍCLICO
* Paper: Una Metodología de Regla Fiscal para el Litio (respuesta al revisor)
*
* Qué hace:
*   1. Datos: CPI-U histórico (de F1) + proyección CBO 2026-2030; precio
*      efectivo 1952-2025 y Consensus Forecast (marzo 2026, USD nominales)
*      2026-2030; producción; TCN y PIB efectivos y por escenario.
*   2. Referencia 2026-2030: CF 2-20 (base), CF 2-50 (cota de prudencia) y
*      MA10 (contraste) sobre el precio REAL 1952-2030 (observado + Consensus),
*      llevados a nominal con el CPI. Una sola referencia para los tres
*      escenarios. La referencia 2018-2025 es la de F1 (solo datos observados;
*      decisión 8). Se guarda además la referencia extendida de 2018-2025 como
*      diagnóstico del empalme.
*   3. Escenarios de precio 2026-2030: base = Consensus; optimista y
*      conservador = Consensus * exp(±sigma), sigma = desv. estándar de
*      Delta ln(precio real) 2005-2025 sin 2022. TCN y PIB alineados
*      con cada escenario (tcn_pib_proj.xlsx).
*   4. Comisión CORFO por tramos marginales: C(P) en USD/ton; tasa = C(P)/P.
*   5. Ingresos (miles de millones de $ nominales y % del PIB):
*        efectivo    = C(P)  * Q * TCN
*        estructural = C(P*) * Q * TCN
*        cíclico     = efectivo - estructural      (ecuación 1)
*        margen de prudencia = estructural(P*=20) - estructural(P*=50)
*   6. Gráficos 2018-2030 en output\graficos, cada uno con dos paneles
*      (CF 2-20 y MA10), escenarios como bandas y estilo común
*      (estilo_graficos.do): f2_tasas.png, f2_precios.png, f2_ingresos.png;
*      producción 2002-2030 (f2_produccion.png) y box-plot del precio real
*      2005-2025 en ln y en Delta ln, que respalda excluir 2022 de sigma
*      (f2_boxplot.png). Criterio de boom de Jacks (2013): hoja jacks_boom.
*   7. Exporta output\f2_ingresos.xlsx: series, tabla3_2018_2025,
*      tabla4_2026_2030 (formato Tabla 4), tabla4_ma10 (contraste), parametros.
*
* Convenciones: globals para rutas, escalares con nombre, varabbrev off,
* capture drop antes de cada generación. No sobrescribe archivos originales.
* Requiere haber corrido f1_filtros.do (usa output\f1_cpi.dta y
* output\f1_series.dta).
*===============================================================================

clear all
set more off
set linesize 100
set varabbrev off

global RUTA "C:\Users\L14\Desktop\Doc\Postgraduate\Paper\submision"
global OUT  "$RUTA\output"
capture mkdir "$OUT"

capture log close
log using "$OUT\f2_ingresos.log", replace text

scalar ANIO_INI  = 1952
scalar ANIO_OBS  = 2025      // último año observado
scalar ANIO_PROY = 2030      // último año de proyección (Consensus)
scalar ANIO_BASE = 2025      // año base del deflactor (igual que F1)
scalar F_INI     = 2018      // inicio del periodo fiscal
scalar SIG_INI   = 2005      // inicio de la muestra para sigma
scalar ESCALA    = 1e9       // pesos -> miles de millones de pesos
scalar CORFO_2025 = 300000   // producción CORFO 2025 (t), de data\production\poduction.do;
                             // solo se usa en el gráfico de producción

* Proyección CPI-U: CBO, The Budget and Economic Outlook: 2026 to 2036
* (feb-2026), Table D-1, "change from year to year" (%), sobre el nivel BLS 2025.
scalar G2026 = 2.924
scalar G2027 = 2.547
scalar G2028 = 2.361
scalar G2029 = 2.288
scalar G2030 = 2.263


*===============================================================================
*                              1. DATOS
*===============================================================================

*--- 1.1 CPI-U: histórico (F1) + proyección CBO ---------------------------------
use "$OUT\f1_cpi.dta", clear
keep year cpi
keep if year >= ANIO_INI & year <= ANIO_OBS
quietly summarize cpi if year == 2024, meanonly
if abs(r(mean) - 313.69) > 0.01 {
    display as error "El CPI de 2024 no calza con F1 (" r(mean) ")"
    exit 459
}
set obs `=_N + ANIO_PROY - ANIO_OBS'
sort year
replace year = year[_n-1] + 1 if missing(year)
forvalues y = `=ANIO_OBS + 1'/`=ANIO_PROY' {
    replace cpi = cpi[_n-1] * (1 + G`y' / 100) if year == `y'
}
label variable cpi "CPI-U EE.UU. (BLS hasta 2025; proyección CBO 2026-2030)"
save "$OUT\f2_cpi.dta", replace

*--- 1.2 Precio efectivo 1952-2025 + Consensus 2026-2030 -------------------------
import excel "$RUTA\data1\db\price.xlsx", sheet("Hoja3") firstrow clear
keep year p_ad_y
keep if year >= ANIO_INI & year <= ANIO_PROY
merge 1:1 year using "$OUT\f2_cpi.dta", keep(master match) nogenerate
quietly count
if r(N) != ANIO_PROY - ANIO_INI + 1 {
    display as error "La serie de precios no cubre 1952-2030 sin huecos"
    exit 459
}
quietly count if missing(cpi) | missing(p_ad_y)
if r(N) > 0 {
    display as error "Faltan precios o CPI en algún año"
    exit 459
}
tsset year, yearly

quietly summarize cpi if year == ANIO_BASE, meanonly
scalar CPI_BASE = r(mean)

capture drop p_nom p_real lpr proy
gen double p_nom  = p_ad_y
gen double p_real = p_nom * CPI_BASE / cpi
gen double lpr    = ln(p_real)
gen byte   proy   = year > ANIO_OBS
label variable p_nom  "Precio efectivo nominal (USD/ton); 2026-2030 Consensus"
label variable p_real "Precio efectivo real (USD/ton de 2025)"
label variable proy   "1 = año de proyección"
drop p_ad_y

*--- 1.3 Producción (toneladas) --------------------------------------------------
preserve
import excel "$RUTA\data1\db\prod.xlsx", sheet("Hoja1") cellrange(A2:B14) clear
rename A year
rename B prod
destring year prod, replace
save "$OUT\f2_prod.dta", replace
restore
merge 1:1 year using "$OUT\f2_prod.dta", nogenerate
label variable prod "Producción vendida de litio (ton)"

*--- 1.4 TCN y PIB efectivos 2018-2025 -------------------------------------------
* Columna A trae la fecha con formato YYYY; se asigna el año por posición
* y se verifica con valores conocidos.
preserve
import excel "$RUTA\data1\db\tcn_pib.xlsx", sheet("Canasta") cellrange(B5:C12) clear
gen int year = 2017 + _n
rename B tcn_obs
rename C pib_obs
quietly summarize tcn_obs if year == 2018, meanonly
if abs(r(mean) - 640.29) > 0.01 {
    display as error "TCN 2018 no calza (" r(mean) ")"
    exit 459
}
quietly summarize pib_obs if year == 2025, meanonly
if abs(r(mean) - 339977.71) > 0.01 {
    display as error "PIB 2025 no calza (" r(mean) ")"
    exit 459
}
save "$OUT\f2_macro_obs.dta", replace
restore
merge 1:1 year using "$OUT\f2_macro_obs.dta", nogenerate

*--- 1.5 TCN y PIB proyectados por escenario 2026-2030 ---------------------------
preserve
import excel "$RUTA\data1\db\tcn_pib_proj.xlsx", sheet("Hoja1") cellrange(A3:G7) clear
rename A year
rename B pib_p_base
rename C tcn_p_base
rename D pib_p_con
rename E tcn_p_con
rename F pib_p_opt
rename G tcn_p_opt
destring _all, replace
save "$OUT\f2_macro_proy.dta", replace
restore
merge 1:1 year using "$OUT\f2_macro_proy.dta", nogenerate

* Una variable por escenario: observada hasta 2025, proyectada después
foreach s in base opt con {
    capture drop tcn_`s' pib_`s'
    gen double tcn_`s' = cond(proy, tcn_p_`s', tcn_obs)
    gen double pib_`s' = cond(proy, pib_p_`s', pib_obs)
    label variable tcn_`s' "TCN (pesos por USD), escenario `s'"
    label variable pib_`s' "PIB nominal (miles de millones de pesos), escenario `s'"
}
drop tcn_obs pib_obs tcn_p_* pib_p_*

sort year
tsset year, yearly


*===============================================================================
*           2. PRECIO DE REFERENCIA (serie extendida con Consensus)
*===============================================================================
* CF sobre el precio real 1952-2030; referencia nominal = real * cpi/CPI_BASE.
* MA10 unilateral sin el año t (igual que F1): la extensión no cambia la
* historia, solo alimenta 2027-2030 con el Consensus.

foreach P in 20 50 {
    capture drop c_x`P' t_x`P' refx_cf`P'
    tsfilter cf c_x`P' = lpr, minperiod(2) maxperiod(`P') drift trend(t_x`P')
    gen double refx_cf`P' = exp(t_x`P') * cpi / CPI_BASE
    label variable refx_cf`P' "Referencia CF 2-`P' con Consensus, nominal (USD/ton)"
}
capture drop marx10 refx_ma10
tssmooth ma marx10 = p_real, window(10 0 0)
replace marx10 = . if year < ANIO_INI + 10
gen double refx_ma10 = marx10 * cpi / CPI_BASE
label variable refx_ma10 "Referencia MA10 con Consensus, nominal (USD/ton)"

* Referencia de F1 (solo observados) para 2018-2025
preserve
use year ref_cf20 ref_cf50 ma10 using "$OUT\f1_series.dta", clear
rename ref_cf20 f1_cf20
rename ref_cf50 f1_cf50
rename ma10     f1_ma10
save "$OUT\f2_ref_f1.dta", replace
restore
merge 1:1 year using "$OUT\f2_ref_f1.dta", nogenerate

* Referencia final: F1 hasta 2025, extendida desde 2026
foreach r in cf20 cf50 ma10 {
    capture drop ref_`r'
    gen double ref_`r' = cond(proy, refx_`r', f1_`r')
}
label variable ref_cf20 "Referencia CF 2-20 (base), nominal (USD/ton)"
label variable ref_cf50 "Referencia CF 2-50 (cota de prudencia), nominal (USD/ton)"
label variable ref_ma10 "Referencia MA10 (contraste), nominal (USD/ton)"

* Control: la MA10 extendida debe coincidir con la de F1 hasta 2025
capture drop dif_ma10
gen double dif_ma10 = abs(refx_ma10 - f1_ma10) if !proy & !missing(f1_ma10)
quietly summarize dif_ma10
if r(max) > 0.01 & r(N) > 0 {
    display as error "MA10 extendida difiere de F1 en el periodo observado"
    exit 459
}
drop dif_ma10 f1_cf20 f1_cf50 f1_ma10 marx10 c_x* t_x*


*===============================================================================
*                    3. ESCENARIOS DE PRECIO 2026-2030
*===============================================================================
* sigma: desviación estándar de Delta ln(precio real) 2005-2025 sin 2022, el
* único valor atípico según el box-plot (regla de Tukey) de esa misma variable.
capture drop dlpr
gen double dlpr = D.lpr
quietly summarize dlpr if year >= SIG_INI & year <= ANIO_OBS & year != 2022
scalar SIGMA   = r(sd)
scalar N_SIGMA = r(N)
display as text "sigma = " %6.4f SIGMA " (N = " N_SIGMA ")"

* Sensibilidad de sigma a los años excluidos (solo informativa; hoja parametros)
quietly summarize dlpr if year >= SIG_INI & year <= ANIO_OBS
scalar SIG_TODOS = r(sd)
quietly summarize dlpr if year >= SIG_INI & year <= ANIO_OBS & !inlist(year, 2022, 2023)
scalar SIG_X2223 = r(sd)
quietly summarize dlpr if year >= SIG_INI & year <= ANIO_OBS & !inlist(year, 2022, 2023, 2024)
scalar SIG_X2224 = r(sd)
drop dlpr

capture drop p_base p_opt p_con
gen double p_base = p_nom
gen double p_opt  = cond(proy, p_nom * exp( SIGMA), p_nom)
gen double p_con  = cond(proy, p_nom * exp(-SIGMA), p_nom)
label variable p_base "Precio efectivo, escenario base (USD/ton)"
label variable p_opt  "Precio efectivo, escenario optimista (USD/ton)"
label variable p_con  "Precio efectivo, escenario conservador (USD/ton)"


*--- 3.1 Criterio de boom de Jacks (2013) ---------------------------------------
* Desviación del precio respecto de su tendencia CF 2-20 (brecha en log),
* estandarizada; boom si z > 1,282 y caída si z < -1,282 (10% de cada cola de
* la normal). Se calcula con la muestra 1952-2025 y con 2005-2025 (la de sigma).
capture drop brecha_j z_j52 z_j05 boom_j52 boom_j05
gen double brecha_j = ln(p_nom / ref_cf20) if !proy
quietly summarize brecha_j
gen double z_j52 = (brecha_j - r(mean)) / r(sd)
quietly summarize brecha_j if year >= SIG_INI
gen double z_j05 = (brecha_j - r(mean)) / r(sd) if year >= SIG_INI & !proy
gen byte boom_j52 = cond(missing(z_j52), ., cond(z_j52 > 1.282, 1, cond(z_j52 < -1.282, -1, 0)))
gen byte boom_j05 = cond(missing(z_j05), ., cond(z_j05 > 1.282, 1, cond(z_j05 < -1.282, -1, 0)))
label variable brecha_j "ln(efectivo/referencia CF 2-20)"
label variable z_j52    "z de la brecha, muestra 1952-2025"
label variable z_j05    "z de la brecha, muestra 2005-2025"
label variable boom_j52 "Jacks (2013), 1952-2025: 1 boom, -1 caída, 0 normal"
label variable boom_j05 "Jacks (2013), 2005-2025: 1 boom, -1 caída, 0 normal"
display as text _n "Jacks (2013): años con |z| > 1,282"
list year brecha_j z_j52 boom_j52 z_j05 boom_j05 if boom_j52 != 0 & !missing(boom_j52), noobs


*===============================================================================
*                    4. COMISIÓN CORFO POR TRAMOS
*===============================================================================
* Rige para Albemarle y SQM (confirmado por Joaquín, 14-nov).
* Tramos marginales (USD/ton): 0-4.000 6,8%; 4.000-5.000 8%; 5.000-6.000 10%;
* 6.000-7.000 17%; 7.000-10.000 25%; >10.000 40%.
* Ojo: min() y max() de Stata ignoran missing, por eso el "if !missing()".

capture program drop comision_corfo
program define comision_corfo
    args precio comision
    capture drop `comision'
    gen double `comision' = 0.068 * min(`precio', 4000)                  ///
        + 0.08 * max(0, min(`precio',  5000) -  4000)                    ///
        + 0.10 * max(0, min(`precio',  6000) -  5000)                    ///
        + 0.17 * max(0, min(`precio',  7000) -  6000)                    ///
        + 0.25 * max(0, min(`precio', 10000) -  7000)                    ///
        + 0.40 * max(0, `precio' - 10000)                                ///
        if !missing(`precio')
end

foreach v in p_base p_opt p_con ref_cf20 ref_cf50 ref_ma10 {
    comision_corfo `v' com_`v'
    capture drop tasa_`v'
    gen double tasa_`v' = com_`v' / `v'
    label variable com_`v'  "Comisión CORFO con `v' (USD/ton)"
    label variable tasa_`v' "Tasa media de comisión con `v'"
}

* Control: tasa 2022 (precio 40.320 USD/ton) = 0,3348
quietly count if year == 2022 & abs(tasa_p_base - 0.3348) > 0.001
if r(N) > 0 {
    display as error "La tasa de 2022 no calza con la esperada"
    exit 459
}


*===============================================================================
*                    5. INGRESOS FISCALES
*===============================================================================
* En miles de millones de $ nominales: C(.) [USD/ton] * Q [ton] * TCN / 1e9.
* La referencia es la misma en los tres escenarios; cambian el precio
* efectivo, el TCN y el PIB.

foreach s in base opt con {
    capture drop ief_`s' ief_`s'_pib
    gen double ief_`s'     = com_p_`s' * prod * tcn_`s' / ESCALA
    gen double ief_`s'_pib = 100 * ief_`s' / pib_`s'
    label variable ief_`s' "Ingreso efectivo, `s' (miles de millones de pesos)"

    foreach r in cf20 cf50 ma10 {
        capture drop ies_`r'_`s' ies_`r'_`s'_pib ic_`r'_`s' ic_`r'_`s'_pib
        gen double ies_`r'_`s'     = com_ref_`r' * prod * tcn_`s' / ESCALA
        gen double ies_`r'_`s'_pib = 100 * ies_`r'_`s' / pib_`s'
        gen double ic_`r'_`s'      = ief_`s' - ies_`r'_`s'
        gen double ic_`r'_`s'_pib  = 100 * ic_`r'_`s' / pib_`s'
        label variable ies_`r'_`s' "Ingreso estructural, ref. `r', `s' (miles de millones de pesos)"
        label variable ic_`r'_`s'  "Ingreso cíclico, ref. `r', `s' (miles de millones de pesos)"
    }

    capture drop mp_`s' mp_`s'_pib
    gen double mp_`s'     = ies_cf20_`s' - ies_cf50_`s'
    gen double mp_`s'_pib = ies_cf20_`s'_pib - ies_cf50_`s'_pib
    label variable mp_`s' "Margen de prudencia (CF20 - CF50), `s' (miles de millones de pesos)"
}

* Resumen en el log
display as text _n "Ingreso estructural CF 2-20, % del PIB (escenario base)"
list year ief_base_pib ic_cf20_base_pib ies_cf20_base_pib mp_base_pib ///
    if year >= F_INI, noobs sep(8)

save "$OUT\f2_series.dta", replace


*===============================================================================
*                    6. GRÁFICOS 2018-2030 (output\graficos)
*===============================================================================
* Cada figura tiene dos paneles: referencia CF 2-20 (izquierda) y MA10
* (derecha). La referencia es una sola para los tres escenarios; en la
* proyección cambian el precio efectivo, la tasa efectiva y el ingreso
* efectivo. Las líneas optimista y conservadora parten en 2025 para unirse
* con la serie observada.
*   F2-G1 tasas efectiva y de referencia (%)
*   F2-G2 precio efectivo y de referencia (USD/ton)
*   F2-G3 ingreso efectivo y estructural (miles de millones de pesos)
* Cada escenario usa su propio TCN: el estructural también tiene tres líneas
* (misma referencia, distinto TCN), con el mismo patrón que su efectivo.

preserve
keep if year >= F_INI

capture drop g_*
gen double g_tef_base = 100 * tasa_p_base
gen double g_tef_opt  = 100 * tasa_p_opt if year >= ANIO_OBS
gen double g_tef_con  = 100 * tasa_p_con if year >= ANIO_OBS
gen double g_p_opt    = p_opt   if year >= ANIO_OBS
gen double g_p_con    = p_con   if year >= ANIO_OBS
gen double g_ief_opt  = ief_opt if year >= ANIO_OBS
gen double g_ief_con  = ief_con if year >= ANIO_OBS
foreach r in cf20 ma10 {
    gen double g_tref_`r'    = 100 * tasa_ref_`r'
    gen double g_ies_`r'_opt = ies_`r'_opt if year >= ANIO_OBS
    gen double g_ies_`r'_con = ies_`r'_con if year >= ANIO_OBS
}

* Estilo común F1-F3 (decisión de F3, 15-nov): punto decimal, sin separador
* de miles, fuentes legibles; escenarios optimista y conservador como bandas
* sombreadas desde 2025; el ingreso cíclico se agrega a f2_ingresos.
do "$RUTA\data1\graficos\estilo_graficos.do"

foreach r in cf20 ma10 {
    local tit = cond("`r'" == "cf20", "Referencia CF 2-20", "Referencia MA10")
    capture drop g_ic_`r'_opt g_ic_`r'_con
    gen double g_ic_`r'_opt = ic_`r'_opt if year >= ANIO_OBS
    gen double g_ic_`r'_con = ic_`r'_con if year >= ANIO_OBS

    * G1 tasas
    twoway (rarea g_tef_opt g_tef_con year, $B_EF) (line g_tef_base year, $L_EF) ///
           (line g_tref_`r' year, $L_REF),                                    ///
        $GBASE $X30 $U_PCT title("`tit'", $PTIT)                              ///
        legend(order(2 "Efectiva base" 1 "Efectiva optimista-conservador"     ///
                     3 "De referencia") rows(2))                              ///
        name(f2_tasas_`r', replace)

    * G2 precios
    twoway (rarea g_p_opt g_p_con year, $B_EF) (line p_base year, $L_EF)      ///
           (line ref_`r' year, $L_REF),                                       ///
        $GBASE $X30 $U_USD title("`tit'", $PTIT)                              ///
        legend(order(2 "Efectivo base" 1 "Efectivo optimista-conservador"     ///
                     3 "Referencia") rows(2))                                 ///
        name(f2_precios_`r', replace)

    * G3 ingresos: efectivo, estructural y cíclico
    twoway (rarea g_ief_opt g_ief_con year, $B_EF)                            ///
           (rarea g_ies_`r'_opt g_ies_`r'_con year, $B_REF)                   ///
           (rarea g_ic_`r'_opt g_ic_`r'_con year, $B_CIC)                     ///
           (line ief_base year, $L_EF) (line ies_`r'_base year, $L_REF)       ///
           (line ic_`r'_base year, $L_CIC),                                   ///
        yline(0, lcolor(black) lwidth(thin))                                  ///
        $GBASE $X30 $U_MMP title("`tit'", $PTIT)                              ///
        legend(rows(2) order(4 "Efectivo base" 5 "Estructural base"           ///
                     6 "Cíclico base" 1 "Banda efectivo"                      ///
                     2 "Banda estructural" 3 "Banda cíclico"))                ///
        name(f2_ingresos_`r', replace)
}

foreach g in tasas precios ingresos {
    graph combine f2_`g'_cf20 f2_`g'_ma10, ycommon $GCOMB name(f2_`g', replace)
    graph export "$GDIR\f2_`g'.png", replace $W2
}

restore

*--- 6.2 Producción 2002-2030 -----------------------------------------------------
* Histórico: exportaciones de carbonato de litio (Aduanas). Proyección:
* producción proyectada por CORFO. No son el mismo concepto: la producción
* puede superar a las exportaciones efectivas (en 2025, producción CORFO
* 300.000 t vs. exportaciones 225.748 t). Esto eleva el ingreso proyectado.
preserve
use t product using "$RUTA\data\production\production.dta", clear
rename t year
rename product expo
keep if year >= 2002 & year <= ANIO_OBS
merge 1:1 year using "$OUT\f2_prod.dta", nogenerate
capture drop dif_q
gen double dif_q = abs(expo - prod) if inrange(year, F_INI, ANIO_OBS)
quietly summarize dif_q
if r(max) > 1 {
    display as error "Exportaciones de production.dta no calzan con prod.xlsx"
    exit 459
}
capture drop q_corfo
gen double q_corfo = prod if year > ANIO_OBS
replace q_corfo = CORFO_2025 if year == ANIO_OBS
sort year
twoway (line expo year, lcolor(green) lwidth(medthick))                       ///
       (line q_corfo year, lcolor(maroon) lwidth(medthick) lpattern(dash))     ///
       (scatter q_corfo year if year == ANIO_OBS, mcolor(maroon) msymbol(O))    ///
       (scatter expo year if year == ANIO_OBS, mcolor(green) msymbol(O)),       ///
    ylabel(0(50000)350000, format(%9.0f) labsize(small) angle(horizontal) nogrid) ///
    xtitle("Años", size(small)) xlabel(2002(2)2030, labsize(small))           ///
    xline(`=ANIO_OBS', lcolor(gs10) lpattern(dash))                           ///
    ytitle("") subtitle("Toneladas", position(11) ring(1) size(small))        ///
    text(262000 2024.6 "2025: producción CORFO 300000 t" "vs. exportaciones 225748 t", ///
        size(vsmall) place(w) justification(right))                           ///
    graphregion(fcolor(white) lcolor(white)) plotregion(lcolor(none))         ///
    legend(order(1 "Exportaciones (Aduanas)" 2 "Producción proyectada (CORFO)") ///
        rows(1) size(small) region(lcolor(none)))                             ///
    xsize(8) ysize(5) name(f2_produccion, replace)
graph export "$GDIR\f2_produccion.png", replace width(1600)
restore

*--- 6.3 Box-plot del precio real 2005-2025 (ln y Delta ln) ---------------------
* Respalda excluir solo 2022 del cálculo de sigma: en ln(precio real) y en
* Delta ln(precio real), la variable con que se calcula sigma, el único valor
* atípico de 2005-2025 según la regla de Tukey (1,5 veces el rango
* intercuartil) es 2022.
preserve
capture drop dl_box etq
gen double dl_box = D.lpr
keep if year >= SIG_INI & year <= ANIO_OBS
gen str4 etq = string(year) if year == 2022
global GBOX marker(1, mcolor(maroon) msymbol(O) mlabel(etq) mlabsize(small)    ///
        mlabcolor(maroon)) box(1, fcolor(navy%30) lcolor(navy))               ///
    medline(lcolor(navy)) graphregion(fcolor(white) lcolor(white))            ///
    plotregion(lcolor(none))
graph box lpr, $GBOX ylabel(, format(%9.1f) labsize(small) angle(horizontal) nogrid) ///
    title("ln(precio real)", size(medsmall)) ytitle("")                       ///
    name(f2_box_ln, replace)
graph box dl_box, $GBOX ylabel(, format(%9.1f) labsize(small) angle(horizontal) nogrid) ///
    title("{&Delta} ln(precio real)", size(medsmall)) ytitle("")              ///
    name(f2_box_dln, replace)
graph combine f2_box_ln f2_box_dln, rows(1)                                    ///
    note("Precio efectivo real (USD/ton de 2025), 2005-2025. Atípicos: regla de Tukey (1.5 RIC).", size(vsmall)) ///
    graphregion(fcolor(white) lcolor(white)) xsize(9) ysize(5) name(f2_boxplot, replace)
graph export "$GDIR\f2_boxplot.png", replace width(1600)
restore

set dp period


*===============================================================================
*                    7. TABLAS
*===============================================================================

*--- 7.1 Tabla 3: 2018-2025 (formato del paper + margen y contraste MA10) -------
preserve
keep if year >= F_INI & year <= ANIO_OBS
keep year ief_base ief_base_pib ic_cf20_base ic_cf20_base_pib                 ///
     ies_cf20_base ies_cf20_base_pib ies_cf50_base ies_cf50_base_pib          ///
     mp_base mp_base_pib ic_ma10_base ic_ma10_base_pib ies_ma10_base          ///
     ies_ma10_base_pib
order year ief_base ief_base_pib ic_cf20_base ic_cf20_base_pib               ///
     ies_cf20_base ies_cf20_base_pib ies_cf50_base ies_cf50_base_pib          ///
     mp_base mp_base_pib ic_ma10_base ic_ma10_base_pib ies_ma10_base          ///
     ies_ma10_base_pib
rename (ief_base ief_base_pib ic_cf20_base ic_cf20_base_pib ies_cf20_base     ///
        ies_cf20_base_pib ies_cf50_base ies_cf50_base_pib mp_base mp_base_pib ///
        ic_ma10_base ic_ma10_base_pib ies_ma10_base ies_ma10_base_pib)        ///
       (efectivo efectivo_pib ciclico ciclico_pib estructural                 ///
        estructural_pib estructural_p50 estructural_p50_pib margen_prudencia  ///
        margen_prudencia_pib ciclico_ma10 ciclico_ma10_pib estructural_ma10   ///
        estructural_ma10_pib)
save "$OUT\f2_tabla3.dta", replace
restore

*--- 7.2 Tabla 4: 2026-2030, una fila por escenario y concepto -------------------
* Columnas: mm<año> (miles de millones de pesos) y pib<año> (% del PIB).
capture program drop tabla4
program define tabla4
    args ref archivo
    capture postclose T4
    postfile T4 str12 escenario str40 concepto                                ///
        double mm2026 pib2026 mm2027 pib2027 mm2028 pib2028 mm2029 pib2029    ///
        mm2030 pib2030 using "`archivo'", replace
    foreach s in base opt con {
        local nom = cond("`s'" == "base", "Base", cond("`s'" == "opt", "Optimista", "Conservador"))
        local vars ief_`s' ic_`ref'_`s' ies_`ref'_`s'
        local etqs `" "Ingreso efectivo" "Ingreso cíclico" "Ingreso estructural" "'
        if "`ref'" == "cf20" {
            local vars `vars' ies_cf50_`s' mp_`s'
            local etqs `"`etqs' "Ingreso estructural (P* = 50)" "Margen de prudencia""'
        }
        local n : word count `vars'
        forvalues i = 1/`n' {
            local v : word `i' of `vars'
            local e : word `i' of `etqs'
            forvalues y = 2026/2030 {
                quietly summarize `v' if year == `y', meanonly
                scalar M`y' = r(mean)
                quietly summarize `v'_pib if year == `y', meanonly
                scalar P`y' = r(mean)
            }
            post T4 ("`nom'") ("`e'") (M2026) (P2026) (M2027) (P2027)          ///
                (M2028) (P2028) (M2029) (P2029) (M2030) (P2030)
        }
    }
    postclose T4
end

tabla4 cf20 "$OUT\f2_tabla4.dta"
tabla4 ma10 "$OUT\f2_tabla4_ma10.dta"

*--- 7.3 Parámetros --------------------------------------------------------------
capture postclose PR
postfile PR str60 parametro double valor using "$OUT\f2_parametros.dta", replace
post PR ("sigma Delta ln(precio real) 2005-2025 sin 2022") (SIGMA)
post PR ("N observaciones de sigma") (N_SIGMA)
post PR ("factor escenario optimista exp(+sigma)") (exp(SIGMA))
post PR ("factor escenario conservador exp(-sigma)") (exp(-SIGMA))
post PR ("sensibilidad: sigma 2005-2025 con todos los años") (SIG_TODOS)
post PR ("sensibilidad: sigma 2005-2025 sin 2022 ni 2023") (SIG_X2223)
post PR ("sensibilidad: sigma 2005-2025 sin 2022, 2023 ni 2024") (SIG_X2224)
post PR ("CPI base 2025") (CPI_BASE)
forvalues y = 2026/2030 {
    post PR ("CPI-U CBO, variación % `y'") (G`y')
}
postclose PR


*===============================================================================
*                    8. EXPORTACIÓN A EXCEL
*===============================================================================
use "$OUT\f2_series.dta", clear
keep if year >= F_INI
format year %9.0g        // sin esto export excel escribe el año como fecha
order year proy p_nom p_real cpi p_base p_opt p_con ref_cf20 ref_cf50 ref_ma10 ///
      refx_cf20 refx_cf50 refx_ma10 tasa_* com_* prod tcn_* pib_*
drop lpr
export excel using "$OUT\f2_ingresos.xlsx", sheet("series") firstrow(variables) replace

use "$OUT\f2_tabla3.dta", clear
format year %9.0g
export excel using "$OUT\f2_ingresos.xlsx", sheet("tabla3_2018_2025", replace) firstrow(variables)

use "$OUT\f2_tabla4.dta", clear
export excel using "$OUT\f2_ingresos.xlsx", sheet("tabla4_2026_2030", replace) firstrow(variables)

use "$OUT\f2_tabla4_ma10.dta", clear
export excel using "$OUT\f2_ingresos.xlsx", sheet("tabla4_ma10", replace) firstrow(variables)

use year brecha_j z_j52 boom_j52 z_j05 boom_j05 using "$OUT\f2_series.dta", clear
keep if !missing(brecha_j)
format year %9.0g
export excel using "$OUT\f2_ingresos.xlsx", sheet("jacks_boom", replace) firstrow(variables)

use "$OUT\f2_parametros.dta", clear
export excel using "$OUT\f2_ingresos.xlsx", sheet("parametros", replace) firstrow(variables)

use "$OUT\f2_series.dta", clear
log close
