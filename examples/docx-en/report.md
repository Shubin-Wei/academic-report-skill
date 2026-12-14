# Abstract {-}

The cooling effect of an urban park extends beyond its boundary and weakens with distance. Using simulated temperature differences along transects outside two parks of different size, this report fits an exponential decay model, estimates the cooling at the boundary and the characteristic decay distance, and assesses their uncertainty with a residual bootstrap. The large park cools its boundary more and over a longer distance than the small one: its decay distance is about three times as long, and the confidence intervals of the decay distances do not overlap. The two parameters replace the differently defined “cooling distances” and make parks comparable.

**Keywords:** urban heat island; park cool island; cooling distance; exponential decay; bootstrap

# Contents {toc}

# Introduction

Urban surfaces change the surface energy balance and keep cities warmer than their rural surroundings, forming the urban heat island (Oke, 1982). Adding green space is a common way to mitigate it, and field evidence of the cooling by urban greening has been reviewed systematically (Bowler et al., 2010). A park cools not only itself but also the air some distance beyond its boundary; studies of this effect fall into three groups by their data: remote sensing, field measurements and numerical simulations (Aram et al., 2019).

Earlier work has compared the cool-island intensity of city parks and their efficiency in mitigating the heat island (Chang et al., 2007; Feyisa et al., 2014), and the decline of cooling with distance from the boundary is often used to delimit the area a park cools. The studies define this “cooling distance” differently, some where the cooling vanishes and others where it falls below a threshold, so their results are hard to compare.

This report describes the decline of cooling with distance by an exponential decay model, represents the cooling effect of a park by two parameters, the cooling at the boundary and the characteristic decay distance, and compares two parks of different size. Chapter 2 introduces the transect data, the model and the estimation method, Chapter 3 gives the fitted results, and Chapter 4 discusses the difference between the parks and the conditions under which the model applies.

# Data and methods

## Transect data

The data are simulated, as this report is a worked example of the method. Each park has one transect perpendicular to its boundary, with evenly spaced points covering 500 m outside the park. The cooling $\Delta T$ is the reference air temperature of the surrounding built-up area minus the temperature at a point. In the simulation, both the boundary cooling and the decay distance of the large park (12 ha) are more than twice those of the small park (2 ha), and normally distributed noise with a standard deviation of 0.15 °C is added.

## Exponential decay model

The decline of cooling with distance from the park boundary is described by

$$ \Delta T(x) = \Delta T_0 \exp\left(-\frac{x}{L}\right) $$ {#eq:model}

where $x$ is the distance of a point from the boundary (m), $\Delta T_0$ is the cooling at the boundary (°C), and $L$ is the characteristic decay distance (m), over which the cooling falls to $1/e$ of its boundary value. From @eq:model, the cooling falls to a threshold $\Delta T_c$ at $x_c = L\ln(\Delta T_0/\Delta T_c)$, so any cooling distance defined by a threshold follows from the two parameters.

## Parameter estimation and uncertainty

$L$ is found by a grid search in steps of 1 m; for each $L$, $\Delta T_0$ is obtained by least squares, and the pair with the smallest residual sum of squares is taken as the estimate. The uncertainty of the parameters is estimated with a residual bootstrap (Efron & Tibshirani, 1993): the residuals are resampled with replacement, added to the fitted curve and refitted 300 times, and the 2.5th and 97.5th percentiles of the refitted parameters give the 95% confidence intervals.

# Results

The cooling of both parks decreases with distance from the boundary, and the large park cools more than the small park at every distance (@fig:decay). The small park shows a few negative values between 150 and 250 m, of the same size as the 0.15 °C noise added in the simulation.

![Cooling outside the two parks as a function of distance from the boundary (simulated data)](../figures/decay_en.png){#fig:decay width=0.85}

Note: circles are transect points; solid lines are least-squares fits of @eq:model.

@tab:fit lists the fitted parameters. The boundary cooling of the large park is close to twice that of the small park and its decay distance about three times as long; the confidence intervals of $L$ do not overlap, so the difference exceeds the estimation error. With a threshold of 0.2 °C, the cooling distance of the large park is about four times that of the small park.

Table: Exponential decay parameters of the two parks {#tab:fit widths=1,0.8,1.6,1.6}
| Park | Area (ha) | $\Delta T_0$ (°C, 95% CI) | $L$ (m, 95% CI) |
|:---:|:---:|:---:|:---:|
| Large | 12 | 2.42 (2.29–2.56) | 166 (150–180) |
| Small | 2 | 1.30 (1.09–1.51) | 54 (40–75) |

# Discussion

Both parameters of the large park exceed those of the small park, and the decay distances differ more than the boundary cooling. A review found the largest cooling distances and intensities for parks larger than 10 ha (Aram et al., 2019), and the difference between the two parks here points the same way. Because $L$ does not depend on a threshold, cooling distances defined by different thresholds on the same transect data can all be converted to $L$ and compared.

The model assumes that cooling decreases monotonically along the transect, and the estimates depend on the transect direction and the observation period. Cooling extends farther downwind than upwind, and water bodies, other green space and dense buildings outside the park also change the shape of the decay. Applied to measured data, the method needs transects in several directions and repeated observations at several times, with the parameters estimated separately before parks are compared.

# Conclusions

(1) The exponential decay model describes the cooling outside a park by the boundary cooling $\Delta T_0$ and the characteristic decay distance $L$; any cooling distance defined by a threshold follows from these two parameters.

(2) In the example, both $\Delta T_0$ and $L$ of the large park exceed those of the small park, $L$ is about three times as long, and the confidence intervals of $L$ do not overlap.

(3) The confidence intervals from the residual bootstrap show whether the parameters of different parks differ by more than the estimation error.

# References {-}

Aram, F., Higueras García, E., Solgi, E., & Mansournia, S. (2019). Urban green space cooling effect in cities. Heliyon, 5(4), e01339. https://doi.org/10.1016/j.heliyon.2019.e01339

Bowler, D. E., Buyung-Ali, L., Knight, T. M., & Pullin, A. S. (2010). Urban greening to cool towns and cities: A systematic review of the empirical evidence. Landscape and Urban Planning, 97(3), 147–155. https://doi.org/10.1016/j.landurbplan.2010.05.006

Chang, C.-R., Li, M.-H., & Chang, S.-D. (2007). A preliminary study on the local cool-island intensity of Taipei city parks. Landscape and Urban Planning, 80(4), 386–395. https://doi.org/10.1016/j.landurbplan.2006.09.005

Efron, B., & Tibshirani, R. J. (1993). An introduction to the bootstrap. Springer US. https://doi.org/10.1007/978-1-4899-4541-9

Feyisa, G. L., Dons, K., & Meilby, H. (2014). Efficiency of parks in mitigating urban heat island effect: An example from Addis Ababa. Landscape and Urban Planning, 123, 87–95. https://doi.org/10.1016/j.landurbplan.2013.12.008

Oke, T. R. (1982). The energetic basis of the urban heat island. Quarterly Journal of the Royal Meteorological Society, 108(455), 1–24. https://doi.org/10.1002/qj.49710845502
