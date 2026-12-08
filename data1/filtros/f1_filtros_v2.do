*===============================================================================
* F1 — PRECIO DE REFERENCIA DEL LITIO: FILTROS SOBRE EL PRECIO REAL (v2)
* v2: G1 y G2 combinan muestra completa y zoom 2018-2025 en una sola figura.
* Paper: Una Metodología de Regla Fiscal para el Litio (respuesta al revisor)
*
* Qué hace:
*   1. Deflacta el precio efectivo (Aduanas extendido, USD/ton) por el CPI-U
*      de EE.UU. (BLS, promedio anual; serie publicada por el BCCh).
*   2. Filtra SOLO el precio real y lleva cada referencia a nominal con el
*      mismo CPI. Muestra 1952-2025 (las proyecciones Consensus 2026-2030 de
*      la Hoja3 NO entran al filtro; se usan en F2).
*   3. Christiano-Fitzgerald con drift: referencia = lp - BP(2, P*),
*      P* = 20 (base), 50 (cota de prudencia), 8 (robustez).
*   4. Promedio móvil unilateral sin el año t: k = 5, 7, 10, 12, 15.
*   5. Diagnóstico: CF 2-20 filtrado sobre el precio NOMINAL (solo para
*      responder "¿y si no se deflacta?"; no forma parte del análisis).
*   6. Pseudo tiempo real: CF re-estimado con datos hasta T, T = 2000-2025,
*      P* = 20 y 50; se guarda la referencia del último año de cada muestra.
*   7. Gráficos comparativos en output\graficos (PNG).
*   8. Exporta todo a output\f1_filtros.xlsx (fuente oficial de resultados).
*
* Convenciones: globals para rutas, escalares con nombre, varabbrev off,
* capture drop antes de cada generación. No sobrescribe archivos originales.
*===============================================================================

clear all
set more off
set linesize 100
set varabbrev off

global RUTA "C:\Users\L14\Desktop\Doc\Postgraduate\Paper\submision"
global OUT  "$RUTA\output"
capture mkdir "$OUT"

capture log close
log using "$OUT\f1_filtros.log", replace text

scalar ANIO_INI  = 1952
scalar ANIO_FIN  = 2025      // último año observado que entra al filtro
scalar ANIO_BASE = 2025      // año base del deflactor (el resultado no depende de él)
scalar F_INI     = 2018      // inicio del periodo fiscal
scalar RT_INI    = 2000      // primer año del ejercicio en pseudo tiempo real


*===============================================================================
*                              1. DATOS
*===============================================================================

*--- 1.1 CPI-U EE.UU. (promedio anual, 1982-84 = 100) ---------------------------
import excel "$RUTA\data1\cpi_usa.xlsx", sheet("Cuadro") cellrange(A4) clear
* La columna A trae el año como fecha de Excel. Según el formato de celda,
* import excel la entrega de distinta manera:
*   - formato "YYYY": un número igual al año (1948, 1949, ...)  <- caso original
*   - fecha corta: fecha diaria %td (o %tc en milisegundos)
*   - texto: "1948", "1948-01-01" o "01-01-1948"
* Se cubren los tres casos y luego se verifica con valores conocidos del CPI.
capture confirm string variable A
if _rc == 0 {
    scalar FMT_A = "texto"
    gen int year = real(substr(A, 1, 4))
    replace year = real(substr(A, -4, 4)) if missing(year) | year < 1900
}
else {
    scalar FMT_A = "`: format A'"
    if substr(FMT_A, 1, 3) == "%tc" | substr(FMT_A, 1, 3) == "%tC" {
        gen int year = year(dofc(A))
    }
    else if substr(FMT_A, 1, 3) == "%td" {
        gen int year = year(A)
    }
    else {
        * número: es el año mismo (formato YYYY) o un serial de Excel
        gen int year = cond(inrange(A, 1800, 2200), A, year(A + td(30dec1899)))
    }
}

capture confirm numeric variable B
if _rc != 0 {
    destring B, replace force
}
rename B cpi
keep year cpi
drop if missing(year) | missing(cpi)

* Verificaciones (BLS, CPI-U promedio anual): 1948 = 24,04; 2024 = 313,69
capture isid year
if _rc != 0 {
    display as error "Año del CPI repetido (formato leído en columna A: " FMT_A ")"
    duplicates list year in 1/10
    exit 459
}
quietly summarize cpi if year == 1948, meanonly
if abs(r(mean) - 24.0417) > 0.01 {
    display as error "El CPI de 1948 no calza (" r(mean) "); formato leído: " FMT_A
    exit 459
}
quietly summarize cpi if year == 2024, meanonly
if abs(r(mean) - 313.6888) > 0.01 {
    display as error "El CPI de 2024 no calza (" r(mean) "); formato leído: " FMT_A
    exit 459
}
quietly summarize year, meanonly
if r(max) < ANIO_FIN {
    display as error "El CPI no cubre hasta el último año de la muestra"
    exit 459
}
label variable cpi "CPI-U EE.UU., promedio anual (1982-84=100), BLS vía BCCh"
save "$OUT\f1_cpi.dta", replace

*--- 1.2 Precio efectivo anual (Aduanas extendido) -------------------------------
import excel "$RUTA\data1\db\price.xlsx", sheet("Hoja3") firstrow clear
keep year p_ad_y
keep if year >= ANIO_INI & year <= ANIO_FIN
merge 1:1 year using "$OUT\f1_cpi.dta", keep(master match) nogenerate

quietly count if missing(cpi)
if r(N) > 0 {
    display as error "Faltan valores del CPI para algún año de la muestra"
    exit 459
}

tsset year, yearly

quietly summarize cpi if year == ANIO_BASE, meanonly
scalar CPI_BASE = r(mean)

capture drop p_nom p_real lpn lpr
gen double p_nom  = p_ad_y
gen double p_real = p_nom * CPI_BASE / cpi
gen double lpn    = ln(p_nom)
gen double lpr    = ln(p_real)
label variable p_nom  "Precio efectivo nominal (USD/ton)"
label variable p_real "Precio efectivo real (USD/ton de 2025)"


*===============================================================================
*              2. CHRISTIANO-FITZGERALD SOBRE EL PRECIO REAL
*===============================================================================
* Referencia real = exp(lpr - BP(2,P*)); referencia nominal = real * cpi/CPI_BASE.
* brecha = ln(efectivo/referencia): positiva = componente cíclico positivo.

foreach P in 8 20 50 {
    capture drop c_cf`P' t_cf`P' refr_cf`P' ref_cf`P' brecha_cf`P'
    tsfilter cf c_cf`P' = lpr, minperiod(2) maxperiod(`P') drift trend(t_cf`P')
    gen double refr_cf`P'   = exp(t_cf`P')
    gen double ref_cf`P'    = refr_cf`P' * cpi / CPI_BASE
    gen double brecha_cf`P' = ln(p_nom / ref_cf`P')
    label variable refr_cf`P'   "Referencia CF 2-`P', real (USD/ton de 2025)"
    label variable ref_cf`P'    "Referencia CF 2-`P', nominal (USD/ton)"
    label variable brecha_cf`P' "ln(efectivo/referencia), CF 2-`P'"
}

*--- Diagnóstico: CF 2-20 filtrado sobre el precio NOMINAL ----------------------
capture drop c_cf20n t_cf20n ref_cf20_ndiag brecha_cf20_ndiag
tsfilter cf c_cf20n = lpn, minperiod(2) maxperiod(20) drift trend(t_cf20n)
gen double ref_cf20_ndiag    = exp(t_cf20n)
gen double brecha_cf20_ndiag = ln(p_nom / ref_cf20_ndiag)
label variable ref_cf20_ndiag    "DIAGNÓSTICO: CF 2-20 filtrado en nominal (USD/ton)"
label variable brecha_cf20_ndiag "DIAGNÓSTICO: ln(efectivo/referencia), CF 2-20 nominal"


*===============================================================================
*          3. PROMEDIO MÓVIL UNILATERAL SOBRE EL PRECIO REAL
*===============================================================================
* window(k 0 0): k rezagos, sin el año t, sin adelantos.
* Los primeros k años se dejan en missing (ventana incompleta).

foreach k in 5 7 10 12 15 {
    capture drop mar`k' ma`k' brecha_ma`k'
    tssmooth ma mar`k' = p_real, window(`k' 0 0)
    replace mar`k' = . if year < ANIO_INI + `k'
    gen double ma`k'        = mar`k' * cpi / CPI_BASE
    gen double brecha_ma`k' = ln(p_nom / ma`k')
    label variable mar`k'       "Referencia MA`k', real (USD/ton de 2025)"
    label variable ma`k'        "Referencia MA`k', nominal (USD/ton)"
    label variable brecha_ma`k' "ln(efectivo/referencia), MA`k'"
}


*===============================================================================
*                    4. PSEUDO TIEMPO REAL (CF, P* = 20 y 50)
*===============================================================================
* Para cada T se filtra la muestra 1952-T y se guarda la referencia en T:
* es la referencia que se habría calculado ese año con la información
* disponible. revision = ln(referencia final / referencia en tiempo real).

capture postclose RT
postfile RT int year double rt_cf20 rt_cf50 using "$OUT\f1_tiempo_real.dta", replace

forvalues T = `=RT_INI'/`=ANIO_FIN' {
    preserve
    quietly keep if year <= `T'
    quietly tsfilter cf rc20 = lpr, minperiod(2) maxperiod(20) drift trend(rt20)
    capture quietly tsfilter cf rc50 = lpr, minperiod(2) maxperiod(50) drift trend(rt50)
    scalar RC50 = _rc
    quietly summarize cpi if year == `T', meanonly
    scalar CPI_T = r(mean)
    quietly summarize rt20 if year == `T', meanonly
    scalar RT20 = exp(r(mean)) * CPI_T / CPI_BASE
    scalar RT50 = .
    if RC50 == 0 {
        quietly summarize rt50 if year == `T', meanonly
        scalar RT50 = exp(r(mean)) * CPI_T / CPI_BASE
    }
    post RT (`T') (RT20) (RT50)
    restore
}
postclose RT

merge 1:1 year using "$OUT\f1_tiempo_real.dta", nogenerate
capture drop rev_cf20 rev_cf50 brecha_rt20 brecha_rt50
gen double rev_cf20    = ln(ref_cf20 / rt_cf20)
gen double rev_cf50    = ln(ref_cf50 / rt_cf50)
gen double brecha_rt20 = ln(p_nom / rt_cf20)
gen double brecha_rt50 = ln(p_nom / rt_cf50)
label variable rt_cf20     "Referencia CF 2-20 en pseudo tiempo real, nominal"
label variable rt_cf50     "Referencia CF 2-50 en pseudo tiempo real, nominal"
label variable rev_cf20    "Revisión ln(final/tiempo real), CF 2-20"
label variable rev_cf50    "Revisión ln(final/tiempo real), CF 2-50"
label variable brecha_rt20 "ln(efectivo/referencia tiempo real), CF 2-20"
label variable brecha_rt50 "ln(efectivo/referencia tiempo real), CF 2-50"


*===============================================================================
*                    5. RESUMEN 2018-2025
*===============================================================================
save "$OUT\f1_series.dta", replace

capture postclose RS
postfile RS str20 metodo double brecha_media brecha_min brecha_max int n_negativos ///
    using "$OUT\f1_resumen.dta", replace

foreach v in cf8 cf20 cf50 ma5 ma7 ma10 ma12 ma15 rt20 rt50 cf20_ndiag {
    quietly summarize brecha_`v' if year >= F_INI & year <= ANIO_FIN
    scalar BM  = r(mean)
    scalar BMI = r(min)
    scalar BMA = r(max)
    quietly count if brecha_`v' < 0 & year >= F_INI & year <= ANIO_FIN
    scalar NNEG = r(N)
    post RS ("`v'") (BM) (BMI) (BMA) (NNEG)
}
postclose RS


*===============================================================================
*                    6. GRÁFICOS COMPARATIVOS
*===============================================================================
* Todos en USD/ton nominales salvo las brechas (log). Cada gráfico se exporta
* a output\graficos. Se usan globales para poder correr cada gráfico por
* separado después de correr este bloque de definiciones.

* set dp comma: separador decimal coma y de miles punto en los ejes (40.000;
* 0,5). Se restituye al final de la sección.
set dp comma

capture mkdir "$OUT\graficos"
global GDIR "$OUT\graficos"

global GBASE ylabel(, format(%9.0fc) labsize(small) angle(horizontal) nogrid)  ///
    graphregion(fcolor(white) lcolor(white)) plotregion(lcolor(none))       ///
    legend(rows(1) size(small) region(lcolor(none)))
global GL xtitle("Años", size(small)) xlabel(1952(8)2024, labsize(small))
global GZ xtitle("Años", size(small)) xlabel(2005(2)2025, labsize(small))
* La unidad va como subtítulo arriba a la izquierda: como título del eje se
* superponía a los números con formato de miles.
global YP ytitle("") subtitle("USD/ton", position(11) ring(1) size(small))
global EFEC (line p_nom year, lcolor(green) lwidth(medthick))

* Escala: P* y k de menor a mayor van de claro a oscuro
global C1 lcolor(eltblue)  lwidth(medium)
global C2 lcolor(ebblue)   lwidth(medium)
global C3 lcolor(navy)     lwidth(medium)
global C4 lcolor(maroon)   lwidth(medium)
global C5 lcolor(black)    lwidth(medium)

*--- G1 y G2: muestra completa (izquierda) y zoom 2018-2025 (derecha) ----------
* Cada figura combina dos paneles. La leyenda va dentro del panel de muestra
* completa (arriba a la izquierda, donde la serie es plana) y se omite en el
* zoom, para que ambos paneles tengan el mismo tamaño.
global GZ8 xtitle("Años", size(small)) xlabel(2018(1)2025, labsize(small))
global GCOMB rows(1) xsize(11) ysize(5) imargin(small) ///
    graphregion(fcolor(white) lcolor(white))

*--- G1. CF: P* = 8, 20, 50 -----------------------------------------------------
twoway $EFEC (line ref_cf8 year, $C1) (line ref_cf20 year, $C3)            ///
       (line ref_cf50 year, $C4 lpattern(dash)),                            ///
    $GBASE $GL $YP title("Muestra completa, 1952-2025", size(medsmall))     ///
    legend(order(1 "Efectivo" 2 "CF 2-8" 3 "CF 2-20 (base)" 4 "CF 2-50")    ///
           ring(0) position(11) rows(4) region(fcolor(white) lcolor(none))) ///
    nodraw name(g1a, replace)

twoway $EFEC (line ref_cf8 year, $C1) (line ref_cf20 year, $C3)            ///
       (line ref_cf50 year, $C4 lpattern(dash)) if year >= 2018,            ///
    $GBASE $GZ8 $YP title("2018-2025", size(medsmall)) legend(off)          ///
    nodraw name(g1b, replace)

graph combine g1a g1b, $GCOMB name(g1_cf, replace)
graph export "$GDIR\g1_cf.png", replace width(2400)

*--- G2. Promedio móvil: k = 5, 7, 10, 12, 15 -----------------------------------
twoway $EFEC (line ma5 year, $C1) (line ma7 year, $C2) (line ma10 year, $C3) ///
       (line ma12 year, $C4) (line ma15 year, $C5),                           ///
    $GBASE $GL $YP title("Muestra completa, 1952-2025", size(medsmall))       ///
    legend(order(1 "Efectivo" 2 "MA5" 3 "MA7" 4 "MA10" 5 "MA12" 6 "MA15")     ///
           ring(0) position(11) rows(6) region(fcolor(white) lcolor(none)))   ///
    nodraw name(g2a, replace)

twoway $EFEC (line ma5 year, $C1) (line ma7 year, $C2) (line ma10 year, $C3) ///
       (line ma12 year, $C4) (line ma15 year, $C5) if year >= 2018,           ///
    $GBASE $GZ8 $YP title("2018-2025", size(medsmall)) legend(off)            ///
    nodraw name(g2b, replace)

graph combine g2a g2b, $GCOMB name(g2_ma, replace)
graph export "$GDIR\g2_ma.png", replace width(2400)

*--- G3. CF vs. promedio móvil (cortes comparables: CF 2-20 ~ MA12) ------------
twoway $EFEC (line ref_cf20 year, lcolor(navy) lwidth(medthick))            ///
       (line ref_cf50 year, lcolor(navy) lpattern(dash))                    ///
       (line ma10 year, lcolor(maroon))                                     ///
       (line ma15 year, lcolor(maroon) lpattern(dash)) if year >= 2005,     ///
    $GBASE $GZ $YP                                                          ///
    legend(order(1 "Efectivo" 2 "CF 2-20" 3 "CF 2-50" 4 "MA10 (original)" 5 "MA15")) ///
    name(g3_cf_vs_ma, replace)
graph export "$GDIR\g3_cf_vs_ma.png", replace width(1600)

*--- G4. Componente cíclico ln(efectivo/referencia), 2005-2025 ------------------
twoway (line brecha_cf8 year, $C1) (line brecha_cf20 year, $C3 lwidth(medthick)) ///
       (line brecha_cf50 year, $C4 lpattern(dash))                              ///
       (line brecha_ma10 year, lcolor(gs8))                                     ///
       (line brecha_ma15 year, lcolor(gs8) lpattern(dash)) if year >= 2005,     ///
    $GBASE $GZ ytitle("ln(efectivo / referencia)", size(small) margin(r=4))                 ///
    ylabel(, format(%4.1f)) yline(0, lcolor(black) lwidth(thin))               ///
    xline(2018, lcolor(gs12) lpattern(shortdash))                               ///
    legend(order(1 "CF 2-8" 2 "CF 2-20" 3 "CF 2-50" 4 "MA10" 5 "MA15"))         ///
    name(g4_brechas, replace)
graph export "$GDIR\g4_brechas.png", replace width(1600)

*--- G5. Pseudo tiempo real vs. muestra completa --------------------------------
twoway $EFEC (line ref_cf20 year, lcolor(navy))                             ///
       (line rt_cf20 year, lcolor(navy) lpattern(dash))                     ///
       (line ref_cf50 year, lcolor(maroon))                                 ///
       (line rt_cf50 year, lcolor(maroon) lpattern(dash)) if year >= 2005,  ///
    $GBASE $GZ $YP                                                          ///
    legend(order(1 "Efectivo" 2 "CF 2-20 final" 3 "CF 2-20 tiempo real"     ///
                 4 "CF 2-50 final" 5 "CF 2-50 tiempo real") rows(2))        ///
    name(g5_tiempo_real, replace)
graph export "$GDIR\g5_tiempo_real.png", replace width(1600)

*--- G6. Diagnóstico: CF 2-20 filtrado en real vs. en nominal -------------------
twoway $EFEC (line ref_cf20 year, lcolor(navy) lwidth(medthick))            ///
       (line ref_cf20_ndiag year, lcolor(orange) lpattern(dash)),           ///
    $GBASE $GL $YP                                                          ///
    legend(order(1 "Efectivo" 2 "CF 2-20 (real → nominal)" 3 "CF 2-20 (filtrado en nominal)")) ///
    name(g6_diag_nominal, replace)
graph export "$GDIR\g6_diag_nominal.png", replace width(1600)

*--- G7. Resumen: brecha log media 2018-2025 por especificación -----------------
* Se arma con twoway (barra horizontal + etiquetas) para controlar la
* posición de las etiquetas: con graph hbar la etiqueta de una barra negativa
* se superpone al nombre del eje.
preserve
use "$OUT\f1_resumen.dta", clear
drop if metodo == "cf20_ndiag"
gen str24 nombre = metodo
replace nombre = "CF 2-8"              if metodo == "cf8"
replace nombre = "CF 2-20"             if metodo == "cf20"
replace nombre = "CF 2-50"             if metodo == "cf50"
replace nombre = "CF 2-20 tiempo real" if metodo == "rt20"
replace nombre = "CF 2-50 tiempo real" if metodo == "rt50"
replace nombre = "MA5"                 if metodo == "ma5"
replace nombre = "MA7"                 if metodo == "ma7"
replace nombre = "MA10"                if metodo == "ma10"
replace nombre = "MA12"                if metodo == "ma12"
replace nombre = "MA15"                if metodo == "ma15"
sort brecha_media
gen int orden = _n
capture label drop ORD
forvalues i = 1/`=_N' {
    label define ORD `i' "`=nombre[`i']'", add
}
label values orden ORD
gen double xpos = max(brecha_media, 0) + 0.015
gen str8 etiqueta = subinstr(strofreal(brecha_media, "%4.2f"), ".", ",", .)
twoway (bar brecha_media orden, horizontal barwidth(0.7) color(navy))          ///
       (scatter orden xpos, msymbol(none) mlabel(etiqueta) mlabposition(3)     ///
            mlabsize(small) mlabcolor(black)),                                ///
    ylabel(1(1)`=_N', valuelabel angle(horizontal) labsize(small) nogrid)    ///
    ytitle("") xlabel(-0.1(0.1)0.5, format(%4.1f) labsize(small))            ///
    xtitle("ln(efectivo / referencia), media 2018-2025", size(small))        ///
    xline(0, lcolor(black) lwidth(thin)) legend(off)                         ///
    graphregion(fcolor(white) lcolor(white)) plotregion(lcolor(none))        ///
    name(g7_resumen, replace)
graph export "$GDIR\g7_resumen.png", replace width(1600)
restore

set dp period


*===============================================================================
*                    7. EXPORTACIÓN A EXCEL
*===============================================================================
use "$OUT\f1_series.dta", clear
format year %9.0g        // sin esto export excel escribe el año como fecha
order year p_nom p_real cpi ref_cf20 ref_cf50 ref_cf8 ma5 ma7 ma10 ma12 ma15  ///
      rt_cf20 rt_cf50 brecha_cf20 brecha_cf50 brecha_cf8 brecha_ma5 brecha_ma7 ///
      brecha_ma10 brecha_ma12 brecha_ma15 brecha_rt20 brecha_rt50 rev_cf20     ///
      rev_cf50 refr_cf20 refr_cf50 refr_cf8 mar5 mar7 mar10 mar12 mar15        ///
      ref_cf20_ndiag brecha_cf20_ndiag
keep year-brecha_cf20_ndiag
export excel using "$OUT\f1_filtros.xlsx", sheet("series") firstrow(variables) replace

use "$OUT\f1_resumen.dta", clear
export excel using "$OUT\f1_filtros.xlsx", sheet("resumen_2018_2025", replace) firstrow(variables)

use "$OUT\f1_tiempo_real.dta", clear
format year %9.0g
export excel using "$OUT\f1_filtros.xlsx", sheet("tiempo_real", replace) firstrow(variables)

use "$OUT\f1_series.dta", clear
log close
