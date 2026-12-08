clear
import excel "C:\Users\L14\Desktop\Doc\Postgraduate\Paper\submision\data1\price.xlsx", sheet("Hoja3") firstrow

gen lp = ln(p_ad_y)
tsset year, yearly

*===============================================================================
*									FILTRO PM
*===============================================================================
* La opción window(10 0 0) significa:
* 10: Tomar 10 períodos hacia atrás (lags).
* 0: NO incluir el período actual (t).
* 0: NO incluir períodos futuros (leads).
tssmooth ma pm8 = p_ad_y, window(8 0 0)
tssmooth ma pm10 = p_ad_y, window(10 0 0)
tssmooth ma pm12 = p_ad_y, window(12 0 0)
tssmooth ma pm15 = p_ad_y, window(15 0 0)
tssmooth ma pm20 = p_ad_y, window(20 0 0)


*===============================================================================
*									FILTRO C-F
*===============================================================================

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 2 A 8 AÑOS
* pl = 2
* pu = 8
tsfilter cf cf_cycle_sr = lp, trend(cf_trend_sr) minperiod(2) maxperiod(8)
gen cycle_sr = exp(cf_cycle_sr)
gen trend_sr = exp(cf_trend_sr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 5 A 20 AÑOS
* pl = 5
* pu = 20
tsfilter cf cf_cycle_mr = lp, trend(cf_trend_mr) minperiod(5) maxperiod(20)
gen cycle_mr = exp(cf_cycle_mr)
gen trend_mr = exp(cf_trend_mr)


* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 10 A 50 AÑOS
* pl = 10
* pu = 50
tsfilter cf cf_cycle_lr = lp, trend(cf_trend_lr) minperiod(10) maxperiod(50)
gen cycle_lr = exp(cf_cycle_lr)      // corregido: antes usaba cf_cycle_mr
gen trend_lr = exp(cf_trend_lr)      // corregido: antes usaba cf_trend_mr


*===============================================================================
*									FILTRO B-K
*===============================================================================
* Pasa-banda con minperiod(2): el ciclo recoge todas las oscilaciones de
* periodo entre 2 y P anios, de modo que la tendencia contiene solo las
* frecuencias por debajo del corte. minperiod(2) es la frecuencia de Nyquist
* para datos anuales.
*
* ADVERTENCIA: BK es un SMA simetrico de orden q y por construccion pierde q
* observaciones en CADA extremo. Con q=3 la referencia queda indefinida en
* 2023-2025, justamente el tramo relevante para el calculo fiscal. El modulo
* M3 cuantifica esta perdida.


* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 2 A 8 AÑOS
tsfilter bk bk_lcycle_sr= lp, minperiod(2) maxperiod(8) smaorder(3) trend(bk_ltrend_sr)
gen bk_cycle_sr = exp(bk_lcycle_sr)
gen kb_trend_sr = exp(bk_ltrend_sr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 5 A 20 AÑOS
tsfilter bk bk_lcycle_mr= lp, minperiod(5) maxperiod(20) smaorder(3) trend(bk_ltrend_mr)
gen bk_cycle_mr = exp(bk_lcycle_mr)
gen kb_trend_mr = exp(bk_ltrend_mr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 10 A 50 AÑOS
tsfilter bk bk_lcycle_lr= lp, minperiod(10) maxperiod(50) smaorder(3) trend(bk_ltrend_lr)
gen bk_cycle_lr = exp(bk_lcycle_lr)
gen kb_trend_lr = exp(bk_ltrend_lr)

* SENSIBILIDAD DEL SMAORDER EN Q=2
* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 2 A 8 AÑOS
tsfilter bk bk2_lcycle_sr= lp, minperiod(2) maxperiod(8) smaorder(2) trend(bk2_ltrend_sr)
gen bk2_cycle_sr = exp(bk2_lcycle_sr)
gen kb2_trend_sr = exp(bk2_ltrend_sr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 5 A 20 AÑOS
tsfilter bk bk2_lcycle_mr= lp, minperiod(5) maxperiod(20) smaorder(2) trend(bk2_ltrend_mr)
gen bk2_cycle_mr = exp(bk2_lcycle_mr)
gen kb2_trend_mr = exp(bk2_ltrend_mr)


* SENSIBILIDAD DEL SMAORDER EN Q=4
* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 2 A 8 AÑOS
tsfilter bk bk4_lcycle_sr= lp, minperiod(2) maxperiod(8) smaorder(4) trend(bk4_ltrend_sr)
gen bk4_cycle_sr = exp(bk4_lcycle_sr)
gen kb4_trend_sr = exp(bk4_ltrend_sr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: DE 5 A 20 AÑOS
tsfilter bk bk4_lcycle_mr= lp, minperiod(5) maxperiod(20) smaorder(4) trend(bk4_ltrend_mr)
gen bk4_cycle_mr = exp(bk4_lcycle_mr)
gen kb4_trend_mr = exp(bk4_ltrend_mr)


*===============================================================================
*									FILTRO Butterworth
*===============================================================================
* Pasa-altos de dos parametros: maxperiod() fija la ubicacion del corte y
* order(m) la pendiente de la funcion de ganancia. Pollock (2000): el filtro
* estima correctamente los componentes de la d-esima diferencia de un proceso
* I(d) mientras m >= d. Con y_t ~ I(1) basta m=2, pero m mayor acerca la
* ganancia al filtro ideal a costa de inestabilidad numerica.

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: 8 AÑOS
tsfilter bw bw_lcycle_sr = lp, maxperiod(8) order(2) trend(bw_ltrend_sr)
gen bw_cycle_sr = exp(bw_lcycle_sr)
gen bw_trend_sr = exp(bw_ltrend_sr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: 20 AÑOS
tsfilter bw bw_lcycle_mr = lp, maxperiod(20) order(2) trend(bw_ltrend_mr)
gen bw_cycle_mr = exp(bw_lcycle_mr)
gen bw_trend_mr = exp(bw_ltrend_mr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: 50 AÑOS
tsfilter bw bw_lcycle_lr = lp, maxperiod(50) order(2) trend(bw_ltrend_lr)
gen bw_cycle_lr = exp(bw_lcycle_lr)
gen bw_trend_lr = exp(bw_ltrend_lr)

* SENSIBILIDAD A LA PENDIENTE DE LA FUNCIÓN DE GANANCIA m=4
* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: 8 AÑOS
tsfilter bw bw4_lcycle_sr = lp, maxperiod(8) order(4) trend(bw4_ltrend_sr)
gen bw4_cycle_sr = exp(bw4_lcycle_sr)
gen bw4_trend_sr = exp(bw4_ltrend_sr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: 20 AÑOS
tsfilter bw bw4_lcycle_mr = lp, maxperiod(20) order(4) trend(bw4_ltrend_mr)
gen bw4_cycle_mr = exp(bw4_lcycle_mr)
gen bw4_trend_mr = exp(bw4_ltrend_mr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: 50 AÑOS
tsfilter bw bw4_lcycle_lr = lp, maxperiod(50) order(4) trend(bw4_ltrend_lr)
gen bw4_cycle_lr = exp(bw4_lcycle_lr)
gen bw4_trend_lr = exp(bw4_ltrend_lr)

* SENSIBILIDAD A LA PENDIENTE DE LA FUNCIÓN DE GANANCIA m=6
* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: 8 AÑOS
tsfilter bw bw6_lcycle_sr = lp, maxperiod(8) order(6) trend(bw6_ltrend_sr)
gen bw6_cycle_sr = exp(bw6_lcycle_sr)
gen bw6_trend_sr = exp(bw6_ltrend_sr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: 20 AÑOS
tsfilter bw bw6_lcycle_mr = lp, maxperiod(20) order(6) trend(bw6_ltrend_mr)
gen bw6_cycle_mr = exp(bw6_lcycle_mr)
gen bw6_trend_mr = exp(bw6_ltrend_mr)

* PARÁMETROS DE LA PERDURACIÓN DEL CICLO: 50 AÑOS
tsfilter bw bw6_lcycle_lr = lp, maxperiod(50) order(6) trend(bw6_ltrend_lr)
gen bw6_cycle_lr = exp(bw6_lcycle_lr)
gen bw6_trend_lr = exp(bw6_ltrend_lr)


*===============================================================================
*									GRÁFICOS
*===============================================================================
* Se usan GLOBALES (no locals) para que cada gráfico pueda correrse por
* separado: basta con haber corrido una vez este bloque de definiciones.
*
* Convención de colores por ciclo (se mantiene en todos los gráficos):
*   corto (2-8 / 8)    navy    sólida
*   medio (5-20 / 20)  maroon  guiones
*   largo (10-50 / 50) orange  guiones cortos
*   efectivo           green   gruesa

* Opciones comunes: ejes y títulos en pequeño, fondo transparente, sin grilla
global GOPT xtitle("Años", size(small)) ytitle("USD/ton", size(small))      ///
    xlabel(1952(8)2024, labsize(small))                                     ///
    ylabel(, labsize(small) angle(horizontal) nogrid)                       ///
    graphregion(fcolor(none) lcolor(none) ifcolor(none) ilcolor(none))      ///
    plotregion(fcolor(none) lcolor(none) ifcolor(none) ilcolor(none))

global EFEC (line p_ad_y year, lcolor(green) lwidth(medthick))

global SR lcolor(navy)   lpattern(solid)
global MR lcolor(maroon) lpattern(dash)
global LR lcolor(orange) lpattern(shortdash)

*-------------------------------------------------------------------------------
* 1. Promedios móviles
*-------------------------------------------------------------------------------
twoway $EFEC                                                                ///
    (line pm8  year, lcolor(navy))                                          ///
    (line pm10 year, lcolor(maroon))                                        ///
    (line pm12 year, lcolor(orange))                                        ///
    (line pm15 year, lcolor(purple))                                        ///
    (line pm20 year, lcolor(gs8))                                           ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "PM8" 3 "PM10" 4 "PM12" 5 "PM15" 6 "PM20")  ///
           rows(1) size(small))                                             ///
    name(g_pm, replace)
graph export "g_pm.png", replace width(1600)

*-------------------------------------------------------------------------------
* 2. Christiano-Fitzgerald
*-------------------------------------------------------------------------------
twoway $EFEC                                                                ///
    (line trend_sr year, $SR)                                               ///
    (line trend_mr year, $MR)                                               ///
    (line trend_lr year, $LR)                                               ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "CF 2-8" 3 "CF 5-20" 4 "CF 10-50")          ///
           rows(1) size(small))                                             ///
    name(g_cf, replace)
graph export "g_cf.png", replace width(1600)

*-------------------------------------------------------------------------------
* 3. Baxter-King: un gráfico por smaorder
*-------------------------------------------------------------------------------
* q = 3
twoway $EFEC                                                                ///
    (line kb_trend_sr year, $SR)                                            ///
    (line kb_trend_mr year, $MR)                                            ///
    (line kb_trend_lr year, $LR)                                            ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "BK 2-8" 3 "BK 5-20" 4 "BK 10-50")          ///
           rows(1) size(small))                                             ///
    name(g_bk_q3, replace)
graph export "g_bk_q3.png", replace width(1600)

* q = 2
twoway $EFEC                                                                ///
    (line kb2_trend_sr year, $SR)                                           ///
    (line kb2_trend_mr year, $MR)                                           ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "BK 2-8" 3 "BK 5-20")                       ///
           rows(1) size(small))                                             ///
    name(g_bk_q2, replace)
graph export "g_bk_q2.png", replace width(1600)

* q = 4
twoway $EFEC                                                                ///
    (line kb4_trend_sr year, $SR)                                           ///
    (line kb4_trend_mr year, $MR)                                           ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "BK 2-8" 3 "BK 5-20")                       ///
           rows(1) size(small))                                             ///
    name(g_bk_q4, replace)
graph export "g_bk_q4.png", replace width(1600)

*-------------------------------------------------------------------------------
* 4. Butterworth: un gráfico por ganancia
*-------------------------------------------------------------------------------
* m = 2
twoway $EFEC                                                                ///
    (line bw_trend_sr year, $SR)                                            ///
    (line bw_trend_mr year, $MR)                                            ///
    (line bw_trend_lr year, $LR)                                            ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "BW 8" 3 "BW 20" 4 "BW 50")                 ///
           rows(1) size(small))                                             ///
    name(g_bw_m2, replace)
graph export "g_bw_m2.png", replace width(1600)

* m = 4
twoway $EFEC                                                                ///
    (line bw4_trend_sr year, $SR)                                           ///
    (line bw4_trend_mr year, $MR)                                           ///
    (line bw4_trend_lr year, $LR)                                           ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "BW 8" 3 "BW 20" 4 "BW 50")                 ///
           rows(1) size(small))                                             ///
    name(g_bw_m4, replace)
graph export "g_bw_m4.png", replace width(1600)

* m = 6
twoway $EFEC                                                                ///
    (line bw6_trend_sr year, $SR)                                           ///
    (line bw6_trend_mr year, $MR)                                           ///
    (line bw6_trend_lr year, $LR)                                           ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "BW 8" 3 "BW 20" 4 "BW 50")                 ///
           rows(1) size(small))                                             ///
    name(g_bw_m6, replace)
graph export "g_bw_m6.png", replace width(1600)

*-------------------------------------------------------------------------------
* 5. Comparación entre filtros: un gráfico por par (q, m) y por banda
*-------------------------------------------------------------------------------
* Pares: (q=3, m=2), (q=2, m=4), (q=4, m=6).
* Cada gráfico: efectivo + CF + BK + BW de la misma banda.
* BK con q=2 y q=4 no se estimó para 10-50, por lo que esos pares solo
* tienen banda corta y media.
*
* Nota: BW es pasa-altos (solo corte superior). BW 8 se compara con CF/BK
* 2-8 por el límite de 8 años, pero no es exactamente la misma banda.
*
* Aquí el color identifica al FILTRO (no al ciclo):
global CFL lcolor(navy)   lpattern(solid)
global BKL lcolor(maroon) lpattern(dash)
global BWL lcolor(orange) lpattern(shortdash)

* ---- Par q=3, m=2 ----------------------------------------------------------
* Corto plazo
twoway $EFEC                                                                ///
    (line trend_sr    year, $CFL)                                           ///
    (line kb_trend_sr year, $BKL)                                           ///
    (line bw_trend_sr year, $BWL)                                           ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "CF 2-8" 3 "BK 2-8 (q=3)" 4 "BW 8 (m=2)")   ///
           rows(1) size(small))                                             ///
    name(g_comp_q3m2_sr, replace)
graph export "g_comp_q3m2_sr.png", replace width(1600)

* Mediano plazo
twoway $EFEC                                                                ///
    (line trend_mr    year, $CFL)                                           ///
    (line kb_trend_mr year, $BKL)                                           ///
    (line bw_trend_mr year, $BWL)                                           ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "CF 5-20" 3 "BK 5-20 (q=3)" 4 "BW 20 (m=2)") ///
           rows(1) size(small))                                             ///
    name(g_comp_q3m2_mr, replace)
graph export "g_comp_q3m2_mr.png", replace width(1600)

* Largo plazo
twoway $EFEC                                                                ///
    (line trend_lr    year, $CFL)                                           ///
    (line kb_trend_lr year, $BKL)                                           ///
    (line bw_trend_lr year, $BWL)                                           ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "CF 10-50" 3 "BK 10-50 (q=3)" 4 "BW 50 (m=2)") ///
           rows(1) size(small))                                             ///
    name(g_comp_q3m2_lr, replace)
graph export "g_comp_q3m2_lr.png", replace width(1600)

* ---- Par q=2, m=4 ----------------------------------------------------------
* Corto plazo
twoway $EFEC                                                                ///
    (line trend_sr     year, $CFL)                                          ///
    (line kb2_trend_sr year, $BKL)                                          ///
    (line bw4_trend_sr year, $BWL)                                          ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "CF 2-8" 3 "BK 2-8 (q=2)" 4 "BW 8 (m=4)")   ///
           rows(1) size(small))                                             ///
    name(g_comp_q2m4_sr, replace)
graph export "g_comp_q2m4_sr.png", replace width(1600)

* Mediano plazo
twoway $EFEC                                                                ///
    (line trend_mr     year, $CFL)                                          ///
    (line kb2_trend_mr year, $BKL)                                          ///
    (line bw4_trend_mr year, $BWL)                                          ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "CF 5-20" 3 "BK 5-20 (q=2)" 4 "BW 20 (m=4)") ///
           rows(1) size(small))                                             ///
    name(g_comp_q2m4_mr, replace)
graph export "g_comp_q2m4_mr.png", replace width(1600)

* ---- Par q=4, m=6 ----------------------------------------------------------
* Corto plazo
twoway $EFEC                                                                ///
    (line trend_sr     year, $CFL)                                          ///
    (line kb4_trend_sr year, $BKL)                                          ///
    (line bw6_trend_sr year, $BWL)                                          ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "CF 2-8" 3 "BK 2-8 (q=4)" 4 "BW 8 (m=6)")   ///
           rows(1) size(small))                                             ///
    name(g_comp_q4m6_sr, replace)
graph export "g_comp_q4m6_sr.png", replace width(1600)

* Mediano plazo
twoway $EFEC                                                                ///
    (line trend_mr     year, $CFL)                                          ///
    (line kb4_trend_mr year, $BKL)                                          ///
    (line bw6_trend_mr year, $BWL)                                          ///
    , $GOPT                                                                 ///
    legend(order(1 "Efectivo" 2 "CF 5-20" 3 "BK 5-20 (q=4)" 4 "BW 20 (m=6)") ///
           rows(1) size(small))                                             ///
    name(g_comp_q4m6_mr, replace)
graph export "g_comp_q4m6_mr.png", replace width(1600)
