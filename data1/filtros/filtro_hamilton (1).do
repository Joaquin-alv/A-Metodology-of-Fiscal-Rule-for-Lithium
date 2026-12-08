*=============================================================================
* filtro_hamilton.do
*
* Filtro de regresion de Hamilton (2018) aplicado al precio efectivo del litio.
*
* Hamilton, J. D. (2018). "Why You Should Never Use the Hodrick-Prescott
* Filter". Review of Economics and Statistics 100(5): 831-843.
*
* Especificacion:
*
*     y_{t+h} = b0 + b1*y_t + b2*y_{t-1} + b3*y_{t-2} + b4*y_{t-3} + v_{t+h}
*
* equivalente, en tiempo t, a regresar y_t sobre sus rezagos h, h+1, h+2, h+3.
*   tendencia: valor ajustado  (componente predecible a h periodos)
*   ciclo    : residuo         (error de prediccion a h periodos)
*
* Hamilton recomienda p = 4 rezagos y h = 2 anios para datos anuales
* (h = 8 trimestral, h = 24 mensual).
*
* Propiedad relevante para una regla fiscal: el filtro es UNILATERAL. No
* pierde observaciones al final de la muestra y no requiere informacion
* futura, a diferencia de HP, BK, BW y CF. Pierde h + p - 1 observaciones
* solo al inicio.
*
* Variables esperadas en la base: year, p_ad_y, lp
*
* Modulos:
*   M0  Importacion y preparacion
*   M1  Filtro base (h = 2, p = 4)
*   M2  Grilla de horizontes h
*   M3  Variante paseo aleatorio (Hamilton, ecuacion 3)
*   M4  Diagnosticos del ciclo
*   M5  Comparacion con la referencia vigente
*   M6  Estabilidad del punto terminal (recursivo)
*   M7  Graficos y exportacion
*=============================================================================

clear all
set more off
version 18
set linesize 100

* IMPRESCINDIBLE. Con la abreviacion activada (default), "drop tau_h2" borra
* tau_h2_lp por ser abreviacion unica, y la construccion del nivel falla.
set varabbrev off

*-----------------------------------------------------------------------------
* M0. Importacion y preparacion
*-----------------------------------------------------------------------------

import excel "C:\Users\L14\Desktop\Doc\Postgraduate\Paper\submision\data1\price.xlsx", sheet("Hoja3") firstrow clear

* Tipificacion y orden temporal
gen lp = ln(p_ad_y)
destring year p_ad_y lp, replace force
keep if !missing(year)
tsset year, yearly

* Reconstruir lp si viniera vacia
capture confirm variable lp
if _rc {
    generate double lp = ln(p_ad_y)
}
quietly count if missing(lp) & !missing(p_ad_y)
if r(N) > 0 {
    quietly replace lp = ln(p_ad_y) if missing(lp) & !missing(p_ad_y)
}

label variable p_ad_y "Precio efectivo (USD/ton)"
label variable lp     "ln(precio efectivo)"

quietly summarize year if !missing(p_ad_y)
scalar T_INI = r(min)
scalar T_FIN = r(max)
quietly count if !missing(p_ad_y)
scalar N_OBS = r(N)

display as text _n "Muestra: " T_INI "-" T_FIN "   N = " N_OBS

* Parametros del filtro
local H_BASE  2          // horizonte de proyeccion, anios
local P_LAGS  4          // numero de rezagos
local H_GRID  "2 3 4 5 8"

*-----------------------------------------------------------------------------
* Programa auxiliar: aplica el filtro de Hamilton a una variable
*
*   hamilton_filt varname , h(#) p(#) tend(nombre) ciclo(nombre)
*-----------------------------------------------------------------------------

capture program drop hamilton_filt
program define hamilton_filt, rclass
    syntax varname(ts) , H(integer) [ P(integer 4) TEND(name) CICLO(name) ]

    local y `varlist'

    * Construccion de la lista de rezagos: L(h).y ... L(h+p-1).y
    local rhs ""
    forvalues j = 0/`=`p'-1' {
        local lag = `h' + `j'
        local rhs "`rhs' L`lag'.`y'"
    }

    quietly regress `y' `rhs'
    return scalar r2   = e(r2)
    return scalar nobs = e(N)
    return scalar rmse = e(rmse)
    return local  rhs  "`rhs'"

    if "`tend'" != "" {
        capture drop `tend'
        quietly predict double `tend' if e(sample), xb
    }
    if "`ciclo'" != "" {
        capture drop `ciclo'
        quietly predict double `ciclo' if e(sample), residuals
    }
end

*-----------------------------------------------------------------------------
* M1. Filtro base: h = 2, p = 4, sobre logaritmos
*-----------------------------------------------------------------------------

display as text _n "{hline 78}"
display as text "Filtro de Hamilton base: h = `H_BASE', p = `P_LAGS' (sobre lp)"
display as text "{hline 78}"

hamilton_filt lp , h(`H_BASE') p(`P_LAGS') tend(tau_ham_lp) ciclo(c_ham_lp)
scalar R2_BASE   = r(r2)
scalar RMSE_BASE = r(rmse)
scalar NOBS_BASE = r(nobs)

regress lp `r(rhs)'

label variable tau_ham_lp "Tendencia Hamilton, ln (h=`H_BASE')"
label variable c_ham_lp   "Ciclo Hamilton, ln (h=`H_BASE')"

* Retorno a niveles.
* La transformacion ingenua exp(tau) estima la MEDIANA condicional, no la
* media. La correccion de Jensen exp(tau + s2/2) estima la media. Para un
* precio de referencia fiscal conviene la version sin correccion, que es la
* mas conservadora (referencia mas baja => ajuste ciclico mas exigente).
* Se generan ambas y la eleccion se documenta.

scalar S2_BASE = RMSE_BASE^2

capture drop tau_ham tau_ham_c brecha_ham
generate double tau_ham = exp(tau_ham_lp)
generate double tau_ham_c = exp(tau_ham_lp + S2_BASE/2)
label variable tau_ham   "Referencia Hamilton (USD/ton)"
label variable tau_ham_c "Referencia Hamilton con correccion de Jensen"

generate double brecha_ham = p_ad_y - tau_ham
label variable brecha_ham "Brecha efectivo-referencia Hamilton (USD/ton)"

display as text _n "R2 = " as result %6.3f scalar(R2_BASE) ///
    as text "   RMSE (log) = " as result %6.4f scalar(RMSE_BASE) ///
    as text "   N = " as result %4.0f scalar(NOBS_BASE)
display as text "Factor de correccion de Jensen: exp(s2/2) = " ///
    as result %6.4f exp(scalar(S2_BASE)/2)

*-----------------------------------------------------------------------------
* M2. Grilla de horizontes
*
* h fija que se considera "ciclo": todo lo que no era predecible h anios
* antes. Para el ciclo economico Hamilton usa h = 2 anios. Para un precio de
* referencia estructural el horizonte relevante es mas largo, pero cada
* aumento de h cuesta una observacion inicial y hace la tendencia mas rezagada
* respecto del nivel corriente.
*-----------------------------------------------------------------------------

display as text _n "{hline 78}"
display as text "Cuadro A.x1 - Sensibilidad al horizonte h"
display as text "{hline 78}"
display as text %8s "h" %10s "N" %10s "R2" %12s "RMSE" ///
    %12s "sd(ciclo)" %12s "Inicio"

tempname gh
postfile `gh' int h int nobs double r2 double rmse double sd_ciclo int inicio ///
    using "grilla_hamilton.dta", replace

foreach H of local H_GRID {

    capture drop tau_h`H'

    hamilton_filt lp , h(`H') p(`P_LAGS') tend(tau_h`H'_lp) ciclo(c_h`H')

    local n  = r(nobs)
    local r2 = r(r2)
    local rm = r(rmse)

    quietly summarize c_h`H'
    local sd = r(sd)
    quietly summarize year if !missing(c_h`H')
    local a0 = r(min)

    quietly generate double tau_h`H' = exp(tau_h`H'_lp)
    label variable tau_h`H' "Referencia Hamilton h=`H'"

    post `gh' (`H') (`n') (`r2') (`rm') (`sd') (`a0')
    display as result %8.0f `H' %10.0f `n' %10.3f `r2' %12.4f `rm' ///
        %12.4f `sd' %12.0f `a0'
}
postclose `gh'

*-----------------------------------------------------------------------------
* M3. Variante paseo aleatorio
*
* Hamilton (2018, ec. 3) muestra que si y_t es un paseo aleatorio, el filtro
* optimo se reduce a la diferencia de orden h:
*
*     ciclo_t = y_t - y_{t-h}
*
* Esta variante es directamente pertinente aqui: el ARIMA(2,1,0) estimado
* tiene psi(1) = 0.841, es decir 84% de los shocks son permanentes, de modo
* que la serie esta cerca de un paseo aleatorio y la version simplificada
* deberia entregar un ciclo muy parecido al de la regresion completa. La
* correlacion entre ambos ciclos es una verificacion de consistencia interna,
* no evidencia independiente.
*-----------------------------------------------------------------------------

foreach H of local H_GRID {
    capture drop c_rw`H'
    quietly generate double c_rw`H' = lp - L`H'.lp
    label variable c_rw`H' "Ciclo paseo aleatorio h=`H'"
}

capture drop tau_rw_lp tau_rw
generate double tau_rw_lp = L`H_BASE'.lp
generate double tau_rw = exp(tau_rw_lp)
label variable tau_rw "Referencia paseo aleatorio (h=`H_BASE')"

display as text _n "{hline 78}"
display as text "Cuadro A.x2 - Correlacion ciclo regresion vs. ciclo paseo aleatorio"
display as text "{hline 78}"
display as text %8s "h" %16s "correlacion" %16s "sd regresion" %16s "sd RW"

foreach H of local H_GRID {
    capture confirm variable c_h`H'
    if _rc continue
    quietly correlate c_h`H' c_rw`H'
    local c = r(rho)
    quietly summarize c_h`H'
    local s1 = r(sd)
    quietly summarize c_rw`H' if !missing(c_h`H')
    local s2 = r(sd)
    display as result %8.0f `H' %16.3f `c' %16.4f `s1' %16.4f `s2'
}

*-----------------------------------------------------------------------------
* M4. Diagnosticos del ciclo
*
* Condiciones minimas de coherencia:
*   (a) el ciclo debe ser estacionario (ADF)
*   (b) el ciclo es un error de prediccion a h pasos: por construccion admite
*       autocorrelacion hasta el orden h-1, pero NO mas alla. Un Ljung-Box
*       significativo a rezagos altos indica que h es demasiado corto para
*       separar tendencia de ciclo en esta serie.
*-----------------------------------------------------------------------------

display as text _n "{hline 78}"
display as text "Cuadro A.x3 - Diagnosticos del componente ciclico"
display as text "{hline 78}"

display as text _n "(a) ADF sobre el ciclo (H0: raiz unitaria)"
foreach H of local H_GRID {
    capture confirm variable c_h`H'
    if _rc continue
    quietly dfuller c_h`H', lags(1)
    display as text "  h = `H'" _col(14) as text "Z(t) = " ///
        as result %8.3f r(Zt) as text "   p = " as result %6.3f r(p)
}

display as text _n "(b) Ljung-Box sobre el ciclo (rezagos 1 a 8)"
foreach H of local H_GRID {
    capture confirm variable c_h`H'
    if _rc continue
    quietly wntestq c_h`H', lags(8)
    display as text "  h = `H'" _col(14) as text "Q(8) = " ///
        as result %8.3f r(stat) as text "   p = " as result %6.3f r(p)
}

* (c) Cobertura temporal. Resultado clave: el filtro no pierde observaciones
* al final de la muestra.

display as text _n "(c) Cobertura temporal de la tendencia"
display as text %8s "h" %12s "Inicio" %12s "Fin" %14s "Perd. inicio" %14s "Perd. fin"
foreach H of local H_GRID {
    capture confirm variable tau_h`H'
    if _rc continue
    quietly summarize year if !missing(tau_h`H')
    local a0 = r(min)
    local a1 = r(max)
    display as result %8.0f `H' %12.0f `a0' %12.0f `a1' ///
        %14.0f (`a0'-scalar(T_INI)) %14.0f (scalar(T_FIN)-`a1')
}

*-----------------------------------------------------------------------------
* M5. Comparacion con la referencia vigente
*
* Si la base trae la referencia vigente (promedio CF / Kalman LLT / PM15),
* se compara en las tres dimensiones que importan para el mecanismo fiscal:
* nivel, error absoluto y signo de la brecha.
*-----------------------------------------------------------------------------

local REFVAR "referencia"

capture confirm variable `REFVAR'
if _rc == 0 {

    capture drop brecha_base
    generate double brecha_base = p_ad_y - `REFVAR'

    display as text _n "{hline 90}"
    display as text "Cuadro A.x4 - Hamilton frente a la referencia vigente"
    display as text "{hline 90}"
    display as text %-22s "Especificacion" %10s "corr" %14s "EAM (USD/t)" ///
        %12s "EAM (%)" %14s "% signo dif." %10s "N"

    tempname cm
    postfile `cm' str22 espec double corr double eam double eam_pct ///
        double signo_dif int nobs using "comparacion_hamilton.dta", replace

    local LISTA "tau_ham tau_ham_c tau_rw"
    foreach H of local H_GRID {
        local LISTA "`LISTA' tau_h`H'"
    }

    foreach v of local LISTA {
        capture confirm variable `v'
        if _rc continue

        quietly correlate `v' `REFVAR'
        local c = r(rho)
        local n = r(N)

        capture drop d_tmp dp_tmp br_tmp sg_tmp
        quietly generate double d_tmp  = abs(`v' - `REFVAR')
        quietly summarize d_tmp
        local eam = r(mean)

        quietly generate double dp_tmp = 100*abs(`v' - `REFVAR')/`REFVAR'
        quietly summarize dp_tmp
        local eamp = r(mean)

        quietly generate double br_tmp = p_ad_y - `v'
        quietly generate byte sg_tmp = (sign(br_tmp) != sign(brecha_base)) ///
            if !missing(br_tmp, brecha_base)
        quietly summarize sg_tmp
        local sg = 100*r(mean)

        post `cm' ("`v'") (`c') (`eam') (`eamp') (`sg') (`n')
        display as result %-22s "`v'" %10.3f `c' %14.1f `eam' ///
            %12.2f `eamp' %14.1f `sg' %10.0f `n'
    }
    postclose `cm'
    capture drop d_tmp dp_tmp br_tmp sg_tmp
}
else {
    display as error _n "Variable `REFVAR' no encontrada: se omite el modulo M5."
}

*-----------------------------------------------------------------------------
* M6. Estabilidad del punto terminal
*
* En HP, BK, BW y CF el valor de la tendencia en T se revisa cuando llegan
* datos posteriores, porque son filtros bilaterales. El de Hamilton es
* unilateral: el valor en T solo cambia por reestimacion de los coeficientes
* de la regresion, no por reponderacion de observaciones futuras. Este modulo
* cuantifica esa revision residual y permite contrastarla con la del anexo de
* filtros bilaterales.
*-----------------------------------------------------------------------------

local T_REC0 2010

tempname rc
postfile `rc' int t_final double tau_T double coef_b1 double r2 ///
    using "recursivo_hamilton.dta", replace

forvalues T = `T_REC0'/`=scalar(T_FIN)' {

    preserve
    quietly keep if year <= `T'
    tsset year, yearly

    capture hamilton_filt lp , h(`H_BASE') p(`P_LAGS') tend(tt) ciclo(cc)
    if _rc == 0 {
        quietly summarize tt if year == `T'
        local val = exp(r(mean))
        quietly regress lp L`H_BASE'.lp L`=`H_BASE'+1'.lp ///
            L`=`H_BASE'+2'.lp L`=`H_BASE'+3'.lp
        local b1 = _b[L`H_BASE'.lp]
        local r2 = e(r2)
        post `rc' (`T') (`val') (`b1') (`r2')
    }
    restore
}
postclose `rc'

preserve
use "recursivo_hamilton.dta", clear
display as text _n "{hline 78}"
display as text "Cuadro A.x5 - Referencia Hamilton estimada en tiempo real"
display as text "{hline 78}"
format tau_T %12.1f
format coef_b1 r2 %8.3f
list, noobs abbreviate(12)

generate double rev = tau_T - tau_T[_n-1]
quietly summarize rev
display as text _n "Revision media absoluta del valor terminal: " ///
    as result %10.1f abs(r(mean)) as text " USD/ton"
restore

*-----------------------------------------------------------------------------
* M7. Graficos y exportacion
*-----------------------------------------------------------------------------

twoway (line p_ad_y year, lcolor(gs6) lwidth(medthick))                      ///
       (line tau_ham year, lpattern(dash))                                   ///
       (line tau_rw year, lpattern(shortdash))                               ///
       , xtitle("") ytitle("USD/ton nominales")                              ///
       title("Precio efectivo y referencia de Hamilton (h = `H_BASE')")      ///
       legend(order(1 "Efectivo" 2 "Hamilton regresion" 3 "Paseo aleatorio") ///
              rows(1) size(small))                                           ///
       name(ham_nivel, replace)
graph export "hamilton_nivel.png", replace width(1600)

twoway (line c_ham_lp year, lpattern(solid)),                                ///
       yline(0, lcolor(gs10))                                                ///
       xtitle("") ytitle("log")                                              ///
       title("Componente ciclico de Hamilton (h = `H_BASE')")                ///
       name(ham_ciclo, replace)
graph export "hamilton_ciclo.png", replace width(1600)

use "filtro_hamilton_resultados.dta", clear


twoway (line tau_h2 year) (line tau_h3 year) (line tau_h4 year)              ///
       (line tau_h5 year) (line tau_h8 year) (line p_ad_y year)                                ///
       , xtitle("") ytitle("USD/ton")                                        ///
       title("Referencia Hamilton segun horizonte h")                        ///
       legend(order(1 "h=2" 2 "h=3" 3 "h=4" 4 "h=5" 5 "h=8" 6 "Ef")                 ///
              rows(2) size(small))                                           ///
       name(ham_grilla, replace)

	   save "filtro_hamilton_resultados.dta", replace

display as text _n "{hline 78}"
display as text "Proceso terminado."
display as text "{hline 78}"

*=============================================================================
* Notas metodologicas para el anexo
*
* 1. Ventaja estructural. Hamilton es unilateral: no usa informacion futura y
*    no pierde observaciones al final de la muestra. Para una regla fiscal que
*    exige un valor de referencia para el ultimo anio observado, esto es una
*    propiedad de primer orden frente a HP, BK y BW. El costo es la perdida de
*    h + p - 1 observaciones al inicio, irrelevante con muestra desde 1952.
*
* 2. Objecion central para este uso. La tendencia de Hamilton es, por
*    definicion, la proyeccion hecha h anios antes. En una serie con un boom
*    de 2021-2023 seguido de correccion, la referencia de 2024-2025 hereda el
*    nivel del boom y queda demasiado alta justo en la fase de correccion, es
*    decir en la direccion equivocada para el ajuste ciclico. Esto NO es un
*    defecto de implementacion sino la contrapartida de la unilateralidad, y
*    conviene documentarlo explicitamente antes de que lo haga un referee.
*    El modulo M5 lo cuantifica via el porcentaje de anios en que la brecha
*    cambia de signo respecto de la referencia vigente.
*
* 3. Por que Hamilton igualmente pertenece al anexo. Hamilton (2018) no
*    propone un mejor estimador de tendencia sino un argumento de que HP
*    genera dinamica espuria. Incluir el filtro cumple la funcion de mostrar
*    que la conclusion sobre la brecha ciclica no depende de un filtro
*    espectral, sino que sobrevive a una construccion puramente predictiva.
*
* 4. Coherencia con el ARIMA(2,1,0). Con psi(1) = 0.841 la serie esta cerca de
*    un paseo aleatorio, y por lo tanto la variante simplificada (ciclo =
*    diferencia de orden h) deberia aproximar bien la regresion completa. Si
*    la correlacion del cuadro A.x2 es alta, se trata de consistencia interna
*    entre dos caracterizaciones del mismo proceso, no de corroboracion
*    independiente.
*
* 5. Eleccion de h. Hamilton fija h = 2 para datos anuales pensando en el
*    ciclo economico. El horizonte pertinente aqui es el de superciclo
*    (12-17 anios), pero un h de esa magnitud vuelve la tendencia un rezago
*    largo del nivel y agrava el problema del punto 2. La grilla del modulo M2
*    documenta el compromiso; h = 2 se mantiene como especificacion central
*    por fidelidad a la propuesta original.
*
* 6. Transformacion logaritmica. exp(tau) recupera la mediana condicional del
*    nivel, no la media. Se reportan ambas versiones y se adopta la sin
*    correccion por ser la mas conservadora para el calculo fiscal.
*=============================================================================
