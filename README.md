# XLRisk — fork de SMART FINANCE IDEAS

Este repositorio es un fork de [pyscripter/XLRisk](https://github.com/pyscripter/XLRisk), el complemento de Excel de código abierto para simulación Monte Carlo creado por Kiriakos Vlahos.

SMART FINANCE IDEAS lo usa como **referencia metodológica** para los motores de simulación Monte Carlo de su plataforma de gestión financiera para cooperativas de ahorro y crédito:

- **Simulación del flujo de caja y de la posición de liquidez** (vista mensual sobre balances B11 y vista diaria sobre datos transaccionales).
- **Simulación de morosidad** dentro del módulo de Presupuesto financiero.

Esos motores están escritos en Python y viven en sus propios repositorios. Reimplementan los métodos de XLRisk (distribuciones de probabilidad, muestreo Latin Hypercube, correlación por Iman-Conover, validación y corrección de matrices de correlación, y reportes de resultados) y les agregan el ajuste automático de distribuciones a los datos y la dependencia en el tiempo.

## Estado de este fork

- El código VBA de `Source/` y el complemento `XLRisk.xlam` se mantienen **sin cambios** respecto al original (commit `dde6a2a`).
- El fork puede sincronizarse con el repositorio original desde GitHub (*Sync fork*).

## Notas de la revisión del código

Diferencias encontradas entre el código y la documentación, útiles para quien lo reimplemente:

| Tema | Comportamiento real del código |
| --- | --- |
| `RiskLogNorm(Mean, StDev)` | Los parámetros son la media y la desviación **del logaritmo** (usa `LogNorm.Inv` de Excel), no de la variable |
| `RiskCorrectCorrmat` | Resta el autovalor mínimo de la diagonal y reescala por 1 − λmín (método de Palisade). No es el método de Higham |
| Correlaciones en los resultados | Usa Pearson (`CORREL`) entre entradas y salidas, no Spearman. Solo muestra las entradas de las que depende la salida |
| Percentiles | De 0% a 100% en pasos de 2,5% (41 valores) |
| Latin Hypercube | Estratifica la uniforme como (Rnd + i − 1)/N y baraja cada columna. Con entradas correlacionadas siempre usa LHS |
| Iman-Conover | Puntajes normales de van der Waerden antitéticos y normalizados; correlaciona las uniformes y luego cada función aplica su inversa |
| Generador aleatorio | `Rnd()` de VBA (período corto). Existe un Wichmann-Hill (`RndM`) que no se usa |
| Recálculo | Excel recalcula el libro completo en cada iteración; las muestras están pregeneradas por grupo de correlación |

## Licencia

MIT, igual que el original. Ver [LICENSE](LICENSE): se conserva el aviso de copyright del autor original y se agrega el de SMART FINANCE IDEAS para las modificaciones.

---

## README original

# XLRisk
XLRisk is an Excel addin for performing [Monte Carlo simulation](https://en.wikipedia.org/wiki/Monte_Carlo_method).  It is **free and open source** and it is **compatible with Excel for the Mac**.  It works in a similar fashion to commercial addins such as [@RISK by Palisade](http://www.palisade.com).

*Note:*  
Excel 2013 or later required.  Excel 16 or newer is recommended.

![The XLRisk Ribbon Tab](https://github.com/pyscripter/XLRisk/wiki/Images/XLRisk_Ribbon.jpg)

## Features
* Free and open source
* Can be used with both Excel for Windows and Excel for Mac
* Very easy to use
* Extensive simulation statistics and graphical output
* Implements the [Latin Hypercube sampling](https://en.wikipedia.org/wiki/Latin_hypercube_sampling) method for faster convergence and more accurate results
* Implements the [Iman-Conover method](https://www.uio.no/studier/emner/matnat/math/STK4400/v05/undervisningsmateriale/A%20distribution-free%20approach%20to%20rank%20correlation.pdf) for generating samples from correlated distributions

## Installation instructions and documentation
* [Download and Install](https://github.com/pyscripter/XLRisk/wiki/Installation)
* [The XLRisk Ribbon tab](https://github.com/pyscripter/XLRisk/wiki/Ribbon_Tab)
* [The XLRisk Options dialog](https://github.com/pyscripter/XLRisk/wiki/OptionsDialog)
* [Usage Instructions](https://github.com/pyscripter/XLRisk/wiki/Usage)
* [Risk/distribution functions](https://github.com/pyscripter/XLRisk/wiki/RiskFunctions)
* [Worked Example](https://github.com/pyscripter/XLRisk/wiki/WorkedExample)
* [Simulation Results](https://github.com/pyscripter/XLRisk/wiki/SimResults)
* [Correlated Inputs Example](https://github.com/pyscripter/XLRisk/wiki/CorrelatedInputsExample)

## Tutorials
* [Article on Risk Analysis using XLRisk](https://medium.com/analytics-vidhya/building-a-probabilistic-risk-estimate-using-monte-carlo-simulations-cf904b1ab503) by Zhijing Eu
* [Video tutorial](https://www.youtube.com/watch?v=0RiEquwDjNg)

**Credits:**  
I would like to thank the [ESMT](https://www.esmt.org/) students for providing an incentive for building this addin and helping to improve it.
Thanks are due also to Howard Rudd for his excellent [series of posts](https://www.howardrudd.net/how-tos/vba-monte-carlo-risk-analysis-spreadsheet-with-correlation-part-1/) on Monte Carlo simulation.
XLRisk makes use of some of his code.

