# HSIF JSON → HMB workbook

```
py -m hycalin_extractor "Steam_CaseCA_REV0.prz" -o Steam_CaseCA_REV0.hsif.json      (run from the extractor folder; needs PRO/II 2025 + pywin32)
py -m hycalin_extractor "Steam_CaseCA_REV0.out"  -o Steam_CaseCA_REV0.hsif.json      (text route, no PRO/II needed, fewer properties)

py hsif_to_hmb.py Steam_CaseCA_REV0.hsif.json -o Steam_CaseCA_REV0.HMB.xlsx
py hsif_to_hmb.py --template 10 -o HMB_manual_template.xlsx                          (blank manual HMB, 10 stream columns)
```

* Sheet **Stream Report** has exactly the layout of the HyCalin report (title, 6 metadata rows, header row 9, CONDITIONS / PROPERTIES /
  COMPOSITION in the same order and units). Checked cell-by-cell against `Ammonia_3000.xlsx`: 0 differences (51 former `n/c` cells are now derived, yellow).
* Appended below: TOTAL – ADDITIONAL PROPERTIES, total mass fraction / molar flow / mass flow, and for VAPOUR, LIGHT LIQUID and HEAVY LIQUID:
  presence flag, 32 properties each (T, P, flows, MW, density, viscosity, Cp, Cp/Cv, Z, conductivity, surface tension, enthalpy, entropy, pseudo-criticals ...)
  and the composition (mole fraction, mass fraction, molar flow, mass flow).
* Fixed units: T °C · P kPa (abs) · kg/s · kmol/s · m³/s · kW · kJ/kg · cP · cSt · W/m-K · dyne/cm.
* `n/c` = the simulator did not report it. Yellow = derived here from reported values (density = mass flow / volume flow, Z = P·MW/(ρRT), single-phase
  total = phase, MW = mass / molar flow, ...) — listed on sheet **Derived**.
* Sheets **Property Guide** (what each row is used for), **Coverage** (streams with a value per row) and **Component Data** (CAS, formula, MW and, from the
  bundled databank, NBP / Tc / Pc / ω).
* The PRO/II `.out` text route only gives what the report prints (no density, viscosity, Cp/Cv ... in this case). For a complete HMB use the `.prz` route
  or add the missing properties to the PRO/II stream report; the **Coverage** sheet shows exactly which rows are empty.
