* ==============================================================
* Extensión de la serie "ad" (Aduanas) hacia atrás: 2002 -> 1953
* Usa tasas de crecimiento de "historic" (USGS), alineación
* contemporánea (método base), con g=0 en el año de quiebre 2001.
* ==============================================================

* --- 0. Preparar datos ---
* Se asume una base con:
*   year     : año, 1953-2025
*   historic : precio USGS ($/t), 1953-2019 (serie original, sin
*              ajustar por Empalme 1/2 -- no se necesita aquí,
*              porque un reescalamiento constante no altera log-
*              diferencias)
*   ad       : unit value Aduanas (agregado 7 códigos), 2002-2025

sort year
tsset year

* --- 1. Tasas de crecimiento de historic ---
gen log_hist = log(historic)
gen g_hist   = D.log_hist          // g_t = ln(historic_t) - ln(historic_{t-1})

* --- 2. Convención del quiebre metodológico 2000-2001 ---
replace g_hist = 0 if year == 2001

* --- 3. Ancla: log(ad) conocido desde 2002 ---
gen log_ad = log(ad) if year >= 2002

* --- 4. Recursión hacia atrás: ln(ad_t) = ln(ad_{t+1}) - g_hist_{t+1} ---
forvalues t = 2001(-1)1953 {
    local t1 = `t' + 1

    quietly summarize g_hist if year == `t1', meanonly
    scalar g_temp = r(mean)

    quietly summarize log_ad if year == `t1', meanonly
    scalar logad_temp = r(mean)

    quietly replace log_ad = logad_temp - g_temp if year == `t'
}

* --- 5. Volver a niveles ---
gen ad_full = exp(log_ad)
label var ad_full "ad extendida 1953-2025 (USD/t), método base (tasa contemporánea)"

* --- 6. Chequeo de continuidad en el punto del quiebre ---
list year ad_full if inrange(year, 1998, 2003)
* Esperable: ad_full(2000) == ad_full(2001), por construcción (g=0)

* ==============================================================
* --- 7. ROBUSTEZ A: alineación con rezago t+1 (sensibilidad) ---
* ==============================================================
gen g_hist_f1 = F.g_hist          // g_hist adelantado un año

gen log_ad_rez = log(ad) if year >= 2002

forvalues t = 2001(-1)1953 {
    local t1 = `t' + 1

    quietly summarize g_hist_f1 if year == `t1', meanonly
    scalar g_temp2 = r(mean)

    quietly summarize log_ad_rez if year == `t1', meanonly
    scalar logad_temp2 = r(mean)

    quietly replace log_ad_rez = logad_temp2 - g_temp2 if year == `t'
}

gen ad_full_rez = exp(log_ad_rez)
label var ad_full_rez "ad extendida 1953-2025, robustez (rezago t+1)"

* ==============================================================
* --- 8. ROBUSTEZ B: tasa escalada por beta_hat (elasticidad) ---
* ==============================================================
* beta_hat = 0.4658697 (de: reg g_ad g_hist, ventana 2002-2019)
scalar beta_hat = 0.4658697

gen g_hist_beta = g_hist * beta_hat
replace g_hist_beta = 0 if year == 2001    // quiebre se mantiene en 0

gen log_ad_beta = log(ad) if year >= 2002

forvalues t = 2001(-1)1953 {
    local t1 = `t' + 1

    quietly summarize g_hist_beta if year == `t1', meanonly
    scalar g_temp3 = r(mean)

    quietly summarize log_ad_beta if year == `t1', meanonly
    scalar logad_temp3 = r(mean)

    quietly replace log_ad_beta = logad_temp3 - g_temp3 if year == `t'
}

gen ad_full_beta = exp(log_ad_beta)
label var ad_full_beta "ad extendida 1953-2025, robustez (tasa escalada por beta_hat)"

* ==============================================================
* --- 9. ROBUSTEZ C: quiebre 2001 con interpolación en vez de 0 ---
* ==============================================================
* Alternativa al growth=0 puro: promedio de tasas de historic en
* los 3 años previos y los 3 posteriores al quiebre (2038-2000 y
* 2002-2004), para mostrar que 1953 no depende artificialmente
* de la convención puntual.
quietly summarize g_hist if inlist(year, 1998, 1999, 2000, 2002, 2003, 2004)
scalar g_2001_alt = r(mean)

gen log_ad_altbreak = log(ad) if year >= 2002
gen g_hist_altbreak = g_hist
replace g_hist_altbreak = g_2001_alt if year == 2001

forvalues t = 2001(-1)1953 {
    local t1 = `t' + 1

    quietly summarize g_hist_altbreak if year == `t1', meanonly
    scalar g_temp4 = r(mean)

    quietly summarize log_ad_altbreak if year == `t1', meanonly
    scalar logad_temp4 = r(mean)

    quietly replace log_ad_altbreak = logad_temp4 - g_temp4 if year == `t'
}

gen ad_full_altbreak = exp(log_ad_altbreak)
label var ad_full_altbreak "ad extendida 1953-2025, robustez (quiebre interpolado)"

* ==============================================================
* --- 10. Comparación gráfica de las 4 versiones ---
* ==============================================================
twoway (line ad_full year, lcolor(navy)) ///
       (line ad_full_rez year, lcolor(maroon) lpattern(dash)) ///
       (line ad_full_beta year, lcolor(green) lpattern(shortdash)) ///
       (line ad_full_altbreak year, lcolor(orange) lpattern(dash_dot)) ///
       if year <= 2019, ///
    legend(label(1 "Base (contemporáneo)") label(2 "Rezago t+1") ///
           label(3 "Escalado por beta") label(4 "Quiebre interpolado")) ///
    title("Retropolación de ad: método base vs. robustez") ///
    ytitle("USD/t") xtitle("Año") scheme(s2color)

graph export "extension_ad_robustez.png", replace width(1400) height(900)

* --- 11. Exportar resultados ---
export excel year ad_full ad_full_rez ad_full_beta ad_full_altbreak ///
    using "ad_extendida_1953_2025.xlsx", firstrow(variables) replace
