* ==============================================================
* Chequeo de comovimiento: ad (Aduanas, unit value agregado)
*                          vs. historic (USGS, unit value USCB)
* Ventana: 2002-2019 (tramo post-2001 de historic, sin quiebre)
* ==============================================================

* --- 0. Preparar datos ---
* Se asume una base con:
*   year     : año
*   ad       : unit value Aduanas (suma de los 7 códigos 2836.91xx,
*              valor total / cantidad total), 2002-2025
*   historic : precio USGS ($/t), 2001-2019
*
* Ajusta la ruta/hoja según tu archivo real:
import excel "C:\Users\L14\Desktop\Doc\Postgraduate\Paper\submision\data1\litio.xlsx", sheet("Hoja4") firstrow clear

keep if inrange(year, 2002, 2019)
tsset year

* --- 1. Log-niveles y log-diferencias (tasas de crecimiento) ---
gen log_ad   = log(ad)
gen log_hist = log(historic)

gen g_ad   = D.log_ad
gen g_hist = D.log_hist

* --- 2. Correlación de tasas de crecimiento ---
corr g_ad g_hist
pwcorr g_ad g_hist, sig obs
* Versión robusta a outliers (recomendada dado el boom 2017-2018):
spearman g_ad g_hist, stats(rho p)

* --- 3. Índice de concordancia de signo (turning points) ---
gen concord = (sign(g_ad) == sign(g_hist)) if !missing(g_ad, g_hist)
sum concord
* La media de 'concord' = % de años en que ambas series suben/bajan juntas

* --- 4. Elasticidad / amplitud del movimiento ---
reg g_ad g_hist
* Test de que la pendiente sea 1 (misma amplitud de variación):
test g_hist = 1

* --- 5. Estabilidad de la brecha en niveles (log) ---
gen gap = log_hist - log_ad

* Gap promedio y su evolución en el tiempo:
sum gap
reg gap year
* Si el coeficiente de 'year' no es significativo -> brecha estable
* (drift paralelo, offset multiplicativo constante).
* Si es significativo -> la brecha tiene tendencia (no estacionaria).

* Test de estacionariedad de la brecha (usar con cautela, N pequeño):
dfuller gap, lags(1)

* --- 6. Submuestras: antes vs. durante el boom 2017-2018 ---
di "--- Correlación 2002-2016 (pre-boom) ---"
corr g_ad g_hist if inrange(year, 2002, 2016)

di "--- Correlación 2017-2019 (boom y reversión) ---"
corr g_ad g_hist if inrange(year, 2017, 2019)

* --- 7. Correlación cruzada a rezagos +-1 (estructura de rezago) ---
gen g_hist_l1 = L.g_hist   // historic rezagado 1 año
gen g_hist_f1 = F.g_hist   // historic adelantado 1 año

di "--- Correlación contemporánea vs. con rezago ---"
corr g_ad g_hist
corr g_ad g_hist_l1
corr g_ad g_hist_f1

* --- 8. Gráfico de diagnóstico: TASAS DE CRECIMIENTO AD VS USGS 2002-2019 ---
twoway (line g_ad year, lcolor(green)) (line g_hist year, lcolor(navy)), ///
    legend(label(1 "p.ad") label(2 "hist")) ///
    xscale(range(2002 2019)) ///
    xlabel(2002(2)2019) ///
    ytitle("{&Delta} log") xtitle("Años") scheme(s2color)

graph export "comovimiento_ad_historic.png", replace width(1400) height(900)

* --- 9. Gráfico de la brecha en niveles: Brecha log(historic) - log(ad), 2002-2019 ---
twoway (line gap year), ///
    yline(0, lpattern(dash)) ///
    ytitle("log(hist) - log(p.ad)") xtitle("Años") scheme(s2color)

	

graph export "gap_ad_historic.png", replace width(1400) height(900)

* --- 9. Rvisión con gap para historic_t+1
gen log_hist_f1 = log(historic[_n+1])   // o usa F.log_hist si el panel está tsset
gen gap_adj = log_hist_f1 - log_ad

sum gap_adj
reg gap_adj year
dfuller gap_adj, lags(1)

twoway (line gap_adj year), ///
    title("Brecha realineada: log(historic_t+1) - log(ad_t)") ///
    yline(0, lpattern(dash)) scheme(s2color)

* --- 10. Verificación de reversión a la media ex-ante boom 2015
dfuller gap if year<=2015, lags(1)
dfuller gap_adj if year<=2015, lags(1)

* KPSS tiene hipótesis nula inversa (H0: estacionariedad) -- 
* si coincide con el DF, tienes evidencia convergente en vez de
* depender de un solo test con pocos grados de libertad
kpss gap if year<=2015
kpss gap_adj if year<=2015
kpss gap
kpss gap_adj

* ==============================================================
* Guía de lectura de resultados:
*  - corr / spearman altos (>0.6 aprox.) y concord > 0.7  ->
*    respaldo empírico para usar tasas de historic como proxy
*    de dinámica de ad antes de 2002.
*  - beta (paso 4) cercano a 1 -> misma amplitud; si se rechaza
*    test g_hist=1, escalar la tasa de historic por beta_hat
*    al retropolar ad.
*  - gap (paso 5) sin tendencia -> drift paralelo, offset estable
*    por diferencia de origen (importación EE.UU. vs. exportación
*    Chile), consistente con misma dinámica de mercado subyacente.
*  - submuestras (paso 6): si la correlación cae marcadamente en
*    2017-2019, es evidencia adicional (además de lo visto con
*    report) de que el boom afecta de forma heterogénea a las
*    distintas mezclas de calidad capturadas por unit value.
* ==============================================================
