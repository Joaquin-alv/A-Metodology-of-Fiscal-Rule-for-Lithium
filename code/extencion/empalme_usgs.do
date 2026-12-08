* ==============================================================
* Empalme completo de la serie USGS: historic (1952-2019) +
* report (2013-2025) -> USGS* (1953-2025), con gráficos
* ==============================================================
* Se asume una base con:
*   year     : año, 1952-2025
*   historic : precio USGS ($/t), 1952-2019
*   report   : precio USGS battery-grade ($/t), 2013-2025
* ==============================================================
import excel "C:\Users\L14\Desktop\Doc\Postgraduate\Paper\submision\data1\litio.xlsx", sheet("Hoja4") firstrow clear

sort year
tsset year

* ==============================================================
* EMPALME 2 -- historic (2001-2019) vs. report (2013-2025)
* ==============================================================

* --- 1. Razón de empalme en la ventana de traslape 2013-2019 ---
gen r_t  = report / historic if inrange(year, 2013, 2019)
gen ln_r = ln(r_t)

* --- 2. Factor de empalme: media geométrica (base) + robustez ---
quietly summarize ln_r
scalar r_geom = exp(r(mean))

quietly summarize r_t
scalar r_arit = r(mean)

quietly summarize r_t, detail
scalar r_med = r(p50)

local rgeom : display %5.4f scalar(r_geom)
local rarit : display %5.4f scalar(r_arit)
local rmed  : display %5.4f scalar(r_med)

di as text "==================================================="
di as text "Factor de empalme r̄ (2013-2019)"
di as text "==================================================="
di as result "Media geométrica (base): " r_geom
di as result "Media aritmética:        " r_arit
di as result "Mediana:                 " r_med

* --- 3. Construir USGS* para 2001-2025 (nivel "report") ---
gen usgs_star = .
replace usgs_star = historic * r_geom if inrange(year, 2001, 2012)
replace usgs_star = report            if inrange(year, 2013, 2025)

* ==============================================================
* EMPALME 1 -- historic pre-2001 (1953-2000) vs. USGS*_2001
* ==============================================================

* --- 4. Factor de empalme puntual (sin ventana de traslape) ---
quietly summarize usgs_star if year == 2001
scalar usgs_2001 = r(mean)

quietly summarize historic if year == 2000
scalar hist_2000 = r(mean)

scalar factor1 = usgs_2001 / hist_2000
local f1 : display %5.4f scalar(factor1)

di as text "==================================================="
di as text "Factor de empalme 1 (2001/2000)"
di as text "==================================================="
di as result "factor1 = " factor1

* --- 5. Reescalar historic 1953-2000 con factor1 ---
replace usgs_star = historic * factor1 if inrange(year, 1952, 2000)

label var usgs_star "USGS empalmada (USGS*), 1953-2025, nivel report"

* ==============================================================
* ROBUSTEZ -- USGS* bajo r̄ alternativos (aritmética, mediana)
* ==============================================================

* --- Variante aritmética ---
gen usgs_star_arit = .
replace usgs_star_arit = historic * r_arit if inrange(year, 2001, 2012)
replace usgs_star_arit = report            if inrange(year, 2013, 2025)

quietly summarize usgs_star_arit if year == 2001
scalar factor1_arit = r(mean) / hist_2000
replace usgs_star_arit = historic * factor1_arit if inrange(year, 1953, 2000)
label var usgs_star_arit "USGS* -- robustez (r̄ aritmética)"

* --- Variante mediana ---
gen usgs_star_med = .
replace usgs_star_med = historic * r_med if inrange(year, 2001, 2012)
replace usgs_star_med = report           if inrange(year, 2013, 2025)

quietly summarize usgs_star_med if year == 2001
scalar factor1_med = r(mean) / hist_2000
replace usgs_star_med = historic * factor1_med if inrange(year, 1953, 2000)
label var usgs_star_med "USGS* -- robustez (r̄ mediana)"

* ==============================================================
* GRAFICOS
* ==============================================================

* --- Gráfico 1: razón r_t (2013-2019), con r̄ de referencia ---
twoway (scatter r_t year if inrange(year, 2013, 2019), mcolor(navy) msymbol(circle)) ///
       (line r_t year if inrange(year, 2013, 2019), lcolor(navy) lpattern(solid)), ///
    yline(`rgeom', lcolor(maroon) lpattern(dash)) ///
    legend(off) ///
    title("Razón de empalme r_t = report / historic, 2013-2019") ///
    note("Línea punteada: r̄ media geométrica = `rgeom'") ///
    ytitle("r_t") xtitle("Año") scheme(s2color)

graph export "grafico1_razon_empalme.png", replace width(1400) height(900)

* --- Gráfico 2: serie USGS* completa, con puntos de empalme marcados ---
twoway (line usgs_star year), ///
    xline(2001, lcolor(red) lpattern(dash)) ///
    xline(2013, lcolor(green) lpattern(dash)) ///
    title("Serie USGS empalmada (USGS*), 1953-2025") ///
    subtitle("Líneas verticales: puntos de empalme (2001 y 2013)") ///
    ytitle("USD/t") xtitle("Año") scheme(s2color)

graph export "grafico2_usgs_empalmada.png", replace width(1400) height(900)

* --- Gráfico 3: efecto del Empalme 1 -- historic original vs. reescalada ---
gen historic_rescal = historic * factor1 if inrange(year, 1953, 2000)

twoway (line historic year if inrange(year, 1953, 2000), lcolor(navy)) ///
       (line historic_rescal year if inrange(year, 1953, 2000), lcolor(maroon) lpattern(dash)), ///
    legend(label(1 "historic (original)") label(2 "historic* (reescalada, Empalme 1)")) ///
    title("Efecto del Empalme 1: historic original vs. reescalada, 1953-2000") ///
    ytitle("USD/t") xtitle("Año") scheme(s2color)

graph export "grafico3_empalme1_efecto.png", replace width(1400) height(900)

* --- Gráfico 4: series originales vs. serie empalmada, período completo ---
twoway (line historic year if year <= 2019, lcolor(navy)) ///
       (line report year if year >= 2013, lcolor(green)) ///
       (line usgs_star year if year <= 2025, lcolor(maroon) lpattern(dash)), ///
    legend(label(1 "hist (original)") label(2 "spot (original)") ///
           label(3 "p.usgs (empalmada)")) ///
    xscale(range(1952 2025)) ///
    xlabel(1952(10)2025) ///
    yscale(range(0 70000)) ///
    ylabel(0(10000)70000, angle(horizontal)) ///
    ytitle(USD/ton) xtitle(Años) scheme(s2color)

graph export "grafico4_comparacion_completa.png", replace width(1400) height(900)

* --- Gráfico 5: robustez -- USGS* bajo distintos r̄ ---
twoway (line usgs_star year if year <= 2019, lcolor(navy)) ///
       (line usgs_star_arit year if year <= 2019, lcolor(green) lpattern(dash)) ///
       (line usgs_star_med year if year <= 2019, lcolor(orange) lpattern(shortdash)), ///
    legend(label(1 "r̄ geométrica (base)") label(2 "r̄ aritmética") label(3 "r̄ mediana")) ///
    title("Robustez: USGS* bajo distintos factores de empalme r̄") ///
    ytitle("USD/t") xtitle("Año") scheme(s2color)

graph export "grafico5_robustez_r.png", replace width(1400) height(900)

* ==============================================================
* EXPORTAR RESULTADOS
* ==============================================================
export excel year historic report usgs_star usgs_star_arit usgs_star_med ///
    using "usgs_empalmada_1953_2025.xlsx", firstrow(variables) replace

di as text "==================================================="
di as text "RESUMEN DE FACTORES DE EMPALME"
di as text "==================================================="
di as result "r̄ (media geométrica, base): " r_geom
di as result "r̄ (media aritmética):       " r_arit
di as result "r̄ (mediana):                " r_med
di as result "factor1 (Empalme 1, base geométrica): " factor1
di as text "==================================================="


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

* sort year
* tsset year

* --- 1. Tasas de crecimiento de historic ---
gen log_usgs = log(usgs_star)
gen g_usgs   = D.log_usgs          // g_t = ln(historic_t) - ln(historic_{t-1})

* --- 2. Convención del quiebre metodológico 2000-2001 ---
* replace g_hist = 0 if year == 2001

* --- 3. Ancla: log(ad) conocido desde 2002 ---
gen log_ad = log(ad) if year >= 2002

* --- 4. Recursión hacia atrás: ln(ad_t) = ln(ad_{t+1}) - g_hist_{t+1} ---
forvalues t = 2001(-1)1952 {
    local t1 = `t' + 1

    quietly summarize g_usgs if year == `t1', meanonly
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
gen g_usgs_f1 = F.g_usgs          // g_hist adelantado un año

gen log_ad_rez = log(ad) if year >= 2002

forvalues t = 2001(-1)1952 {
    local t1 = `t' + 1

    quietly summarize g_usgs_f1 if year == `t1', meanonly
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

gen g_usgs_beta = g_usgs * beta_hat
replace g_usgs_beta = 0 if year == 2001    // quiebre se mantiene en 0

gen log_ad_beta = log(ad) if year >= 2002

forvalues t = 2001(-1)1952 {
    local t1 = `t' + 1

    quietly summarize g_usgs_beta if year == `t1', meanonly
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
quietly summarize g_usgs if inlist(year, 1998, 1999, 2000, 2002, 2003, 2004)
scalar g_2001_alt = r(mean)

gen log_ad_altbreak = log(ad) if year >= 2002
gen g_usgs_altbreak = g_usgs
replace g_usgs_altbreak = g_2001_alt if year == 2001

forvalues t = 2001(-1)1952 {
    local t1 = `t' + 1

    quietly summarize g_usgs_altbreak if year == `t1', meanonly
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

twoway (line ad_full year, lcolor(green) lwidth(medthick)) ///
       (line ad_full_rez year, lcolor(black) lpattern(dash)) ///
       (line ad_full_beta year, lcolor(maroon) lpattern(shortdash)) ///
       (line ad_full_altbreak year, lcolor(red) lpattern(dash_dot)) ///
	   (line historic year, lcolor(orange)) ///
	   (line usgs_star year, lcolor(navy)) ///
       if year <= 2002, ///
    legend(label(1 "Base") label(2 "Rezago t+1") ///
           label(3 "Escalado por beta") label(4 "Interpolado 2000-2002") ///
		   label(5 "hist") label(6 "p.usgs")) ///
    xscale(range(1952 2002)) ///
    xlabel(1952(8)2002) ///
	ytitle("USD/ton") xtitle("Años") scheme(s2color)	
	

* ==============================================================
* --- 11. Aduanas vs USGS  ---
* ==============================================================

twoway (line ad_full year, lcolor(green)) ///
       (line usgs_star year, lcolor(navy)), ///
    legend(label(1 "p.ad (extendido)") label(2 "p.usgs")) ///
    xscale(range(1952 2025)) ///
    xlabel(1952(8)2025) ///
    yscale(range(0 70000)) ///
	ylabel(0(10000)70000, angle(horizontal)) ///
   	ytitle("USD/ton") xtitle("Años") scheme(s2color)	


graph export "extension_ad_robustez.png", replace width(1400) height(900)

* --- 11. Exportar resultados ---
export excel year ad_full ad_full_rez ad_full_beta ad_full_altbreak ///
    using "ad_extendida_1953_2025.xlsx", firstrow(variables) replace
