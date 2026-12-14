#!/usr/bin/env python3
"""
HSIF JSON  ->  HMB stream-report workbook  (same layout as the HyCalin 'Stream Report').

    python hsif_to_hmb.py case.hsif.json                 -> case_HMB.xlsx
    python hsif_to_hmb.py case.hsif.json -o HMB.xlsx
    python hsif_to_hmb.py --template 8 -o HMB_template.xlsx   (blank manual HMB, 8 stream columns)

Layout (identical to the HyCalin report): one sheet 'Stream Report', title row, six metadata rows,
header row 9 (Property | Unit | streams ...), then the sections
    CONDITIONS · PROPERTIES · COMPOSITION            <- exactly the HyCalin rows, in the same order
and, appended below, everything else the hydraulics calculations need:
    TOTAL – ADDITIONAL PROPERTIES · TOTAL COMPOSITION (mass fraction, molar flow, mass flow)
    VAPOUR / LIGHT LIQUID / HEAVY LIQUID – phase presence, properties and compositions
Units are fixed (the same as the HyCalin HYSYS report): T °C, P kPa(abs), flows kg/s · kmol/s · m3/s, ...
Values the simulator did not report are 'n/c'; values derived here from other reported values
(e.g. density = mass flow / volume flow) are shown on a yellow fill and listed on the 'Derived' sheet.
Extra sheets: 'Property Guide' (what each row is used for) and 'Coverage' (how many streams have each row).
"""
from __future__ import annotations
import argparse
import json
import math
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

R_GAS = 8.314462618           # kPa·m3/(kmol·K)

# ── row order of the reference layout ────────────────────────────────────────
CONDITION_ORDER = ["temperature", "pressure", "vapour_fraction", "mass_flow", "molar_flow", "actual_volume_flow",
                   "actual_gas_flow", "actual_liquid_flow", "standard_gas_flow", "standard_liquid_volume_flow"]
PROPERTY_ORDER = ["molecular_weight", "mass_density", "molar_density", "mass_enthalpy", "molar_enthalpy",
                  "mass_heat_capacity", "molar_heat_capacity", "viscosity", "kinematic_viscosity", "thermal_conductivity",
                  "surface_tension", "z_factor", "cp_cv", "heat_flow", "mass_entropy", "molar_entropy",
                  "mass_heat_of_vap", "molar_heat_of_vap", "std_liquid_mass_density", "liquid_fraction",
                  "light_liquid_fraction", "heavy_liquid_fraction", "lower_heating_value", "higher_heating_value",
                  "mass_lower_heating_value", "mass_higher_heating_value"]
TOTAL_EXTRA = ["molar_density", "mass_heat_capacity", "molar_heat_capacity", "kinematic_viscosity", "mass_entropy",
               "mass_heat_of_vap", "molar_heat_of_vap", "std_liquid_mass_density", "cp_cp_r", "watson_k",
               "acentric_factor", "pseudo_critical_temperature", "pseudo_critical_pressure", "pseudo_critical_volume",
               "normal_boiling_point"]
PHASE_KEYS = ["temperature", "pressure", "molar_feed_fraction", "mass_feed_fraction", "mass_flow", "molar_flow",
              "actual_volume_flow", "molecular_weight", "mass_density", "molar_density", "molar_volume",
              "mass_enthalpy", "molar_enthalpy", "heat_flow", "mass_heat_capacity", "molar_heat_capacity", "cp_cv",
              "cp_cp_r", "z_factor", "viscosity", "kinematic_viscosity", "thermal_conductivity", "surface_tension",
              "mass_entropy", "molar_entropy", "std_liquid_mass_density", "ideal_liquid_volume_flow",
              "pseudo_critical_temperature", "pseudo_critical_pressure", "pseudo_critical_volume", "watson_k",
              "acentric_factor"]
PHASES = [("vapour", "VAPOUR"), ("light_liquid", "LIGHT LIQUID"), ("heavy_liquid", "HEAVY LIQUID")]
COMP_BLOCKS = [("mole_fraction", "mol/mol", "mole fraction"), ("mass_fraction", "kg/kg", "mass fraction"),
               ("molar_flow", "kmol/s", "molar flow"), ("mass_flow", "kg/s", "mass flow")]

LABELS = {
    "temperature": "Temperature", "pressure": "Pressure", "vapour_fraction": "Vapour fraction", "mass_flow": "Mass flow",
    "molar_flow": "Molar flow", "actual_volume_flow": "Volume flow", "actual_gas_flow": "Actual gas flow",
    "actual_liquid_flow": "Actual liquid flow", "standard_gas_flow": "Standard gas flow",
    "standard_liquid_volume_flow": "Standard liquid volume flow", "molecular_weight": "Molecular weight",
    "mass_density": "Density", "molar_density": "Molar density", "mass_enthalpy": "Mass enthalpy",
    "molar_enthalpy": "Molar enthalpy", "mass_heat_capacity": "Heat capacity (Cp)",
    "molar_heat_capacity": "Molar heat capacity", "viscosity": "Viscosity", "kinematic_viscosity": "Kinematic viscosity",
    "thermal_conductivity": "Thermal conductivity", "surface_tension": "Surface tension", "z_factor": "Compressibility Z",
    "cp_cv": "Cp/Cv", "heat_flow": "Heat flow", "mass_entropy": "Mass entropy", "molar_entropy": "Molar entropy",
    "mass_heat_of_vap": "Mass heat of vaporization", "molar_heat_of_vap": "Molar heat of vaporization",
    "std_liquid_mass_density": "Standard liquid mass density", "liquid_fraction": "Liquid fraction",
    "light_liquid_fraction": "Light liquid fraction", "heavy_liquid_fraction": "Heavy liquid fraction",
    "lower_heating_value": "Lower heating value", "higher_heating_value": "Higher heating value",
    "mass_lower_heating_value": "Mass lower heating value", "mass_higher_heating_value": "Mass higher heating value",
    "cp_cp_r": "Cp/R", "watson_k": "Watson K", "acentric_factor": "Acentric factor",
    "pseudo_critical_temperature": "Pseudo-critical temperature", "pseudo_critical_pressure": "Pseudo-critical pressure",
    "pseudo_critical_volume": "Pseudo-critical volume", "normal_boiling_point": "Normal boiling point",
    "molar_volume": "Molar volume", "ideal_liquid_volume_flow": "Ideal liquid volume flow",
    "molar_feed_fraction": "Molar fraction of stream", "mass_feed_fraction": "Mass fraction of stream"}

# key -> (display unit, SI unit family -> factor function from SI value)
def _id(x): return x
U = {
    "temperature": ("C", lambda v: v - 273.15), "pressure": ("kPa", lambda v: v / 1e3),
    "mass_flow": ("kg/s", _id), "molar_flow": ("kmol/s", lambda v: v / 1e3),
    "actual_volume_flow": ("m3/s", _id), "actual_gas_flow": ("m3/s", _id), "actual_liquid_flow": ("m3/s", _id),
    "standard_gas_flow": ("STD_m3/s", _id), "standard_liquid_volume_flow": ("m3/s", _id),
    "ideal_liquid_volume_flow": ("m3/s", _id), "heat_flow": ("kW", lambda v: v / 1e3),
    "molecular_weight": ("kg/kmol", _id), "mass_density": ("kg/m3", _id), "molar_density": ("kmol/m3", lambda v: v / 1e3),
    "mass_enthalpy": ("kJ/kg", lambda v: v / 1e3), "molar_enthalpy": ("kJ/kmol (= J/mol)", _id),
    "mass_heat_capacity": ("kJ/kg-K (= kJ/kg-C)", lambda v: v / 1e3), "molar_heat_capacity": ("kJ/kmol-K (= J/mol-K)", _id),
    "mass_entropy": ("kJ/kg-K (= kJ/kg-C)", lambda v: v / 1e3), "molar_entropy": ("kJ/kmol-K (= J/mol-K)", _id),
    "viscosity": ("cP", lambda v: v * 1e3), "kinematic_viscosity": ("cSt", lambda v: v * 1e6),
    "thermal_conductivity": ("W/m-K", _id), "surface_tension": ("dyne/cm (= mN/m)", lambda v: v * 1e3),
    "z_factor": ("dimensionless", _id), "cp_cv": ("dimensionless", _id), "cp_cp_r": ("dimensionless", _id),
    "mass_heat_of_vap": ("kJ/kg", lambda v: v / 1e3), "molar_heat_of_vap": ("kJ/kmol (= J/mol)", _id),
    "std_liquid_mass_density": ("kg/m3", _id), "vapour_fraction": ("dimensionless", _id),
    "liquid_fraction": ("dimensionless", _id), "light_liquid_fraction": ("dimensionless", _id),
    "heavy_liquid_fraction": ("dimensionless", _id), "molar_feed_fraction": ("dimensionless", _id),
    "mass_feed_fraction": ("dimensionless", _id), "lower_heating_value": ("kJ/kmol (= J/mol)", _id),
    "higher_heating_value": ("kJ/kmol (= J/mol)", _id), "mass_lower_heating_value": ("kJ/kg", lambda v: v / 1e3),
    "mass_higher_heating_value": ("kJ/kg", lambda v: v / 1e3), "watson_k": ("dimensionless", _id),
    "acentric_factor": ("dimensionless", _id), "pseudo_critical_temperature": ("C", lambda v: v - 273.15),
    "pseudo_critical_pressure": ("kPa", lambda v: v / 1e3), "pseudo_critical_volume": ("m3/kmol (= L/mol)", lambda v: v * 1e3),
    "molar_volume": ("m3/kmol (= L/mol)", lambda v: v * 1e3), "normal_boiling_point": ("C", lambda v: v - 273.15)}
# raw simulator labels that carry no SI value in some PRO/II records -> factor to display unit
RAW_FALLBACK = {("heat_flow", "M*WATT"): 1e3, ("heat_flow", "KW"): 1.0, ("heat_flow", "kW"): 1.0}


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v) else None


def display(key, rec):
    """Value of an HSIF property record in the fixed display unit (None if not reported)."""
    if not isinstance(rec, dict) or key not in U:
        return None
    label, fn = U[key]
    v, unit, si = num(rec.get("value")), rec.get("unit"), num(rec.get("si_value"))
    if rec.get("status") in ("unavailable", "error", "not_available", "not_applicable", "unknown") and v is None and si is None:
        return None
    if v is not None and unit == label:
        return v
    if si is not None:
        return fn(si)
    if v is not None and (key, unit) in RAW_FALLBACK:
        return v * RAW_FALLBACK[(key, unit)]
    return None


# ── derivations (all in display units) ───────────────────────────────────────
def derive(D, std_factor, comp_mw):
    """Fill missing values from reported ones.  D = {'T': {...}, 'ph': {ph: {...}}, 'present': {...}}.  Returns {(scope,key): rule}"""
    log = {}

    def put(scope, d, key, val, rule):
        if num(val) is not None and d.get(key) is None:
            d[key] = val
            log[(scope, key)] = rule

    def basics(scope, d):
        mw = d.get("molecular_weight")
        mf, nf = d.get("mass_flow"), d.get("molar_flow")
        if mw is None and mf and nf:
            put(scope, d, "molecular_weight", mf / nf, "mass flow / molar flow")
        mw = d.get("molecular_weight")
        if mw:
            if nf is not None:
                put(scope, d, "mass_flow", nf * mw, "molar flow x MW")
            if mf is not None:
                put(scope, d, "molar_flow", mf / mw, "mass flow / MW")
            if d.get("molar_density") is not None:
                put(scope, d, "mass_density", d["molar_density"] * mw, "molar density x MW")
            if d.get("mass_density") is not None:
                put(scope, d, "molar_density", d["mass_density"] / mw, "density / MW")
            for a, b in (("mass_enthalpy", "molar_enthalpy"), ("mass_heat_capacity", "molar_heat_capacity"),
                         ("mass_entropy", "molar_entropy"), ("mass_heat_of_vap", "molar_heat_of_vap")):
                if d.get(b) is not None:
                    put(scope, d, a, d[b] / mw, f"{b} / MW")
                if d.get(a) is not None:
                    put(scope, d, b, d[a] * mw, f"{a} x MW")
        rho = d.get("mass_density")
        if rho:
            if d.get("mass_flow") is not None:
                put(scope, d, "actual_volume_flow", d["mass_flow"] / rho, "mass flow / density")
            if d.get("viscosity") is not None:
                put(scope, d, "kinematic_viscosity", d["viscosity"] / (rho / 1000.0), "viscosity / density")
            if d.get("kinematic_viscosity") is not None:
                put(scope, d, "viscosity", d["kinematic_viscosity"] * rho / 1000.0, "kinematic viscosity x density")
        elif d.get("actual_volume_flow") and d.get("mass_flow"):
            put(scope, d, "mass_density", d["mass_flow"] / d["actual_volume_flow"], "mass flow / volume flow")
        if d.get("molar_density"):
            put(scope, d, "molar_volume", 1.0 / d["molar_density"], "1 / molar density")
        if d.get("mass_flow") is not None and d.get("mass_enthalpy") is not None:
            put(scope, d, "heat_flow", d["mass_flow"] * d["mass_enthalpy"], "mass flow x mass enthalpy")
        if d.get("molar_heat_capacity") is not None:
            put(scope, d, "cp_cp_r", d["molar_heat_capacity"] / R_GAS, "molar Cp / R")
        T, P, rho, mw = d.get("temperature"), d.get("pressure"), d.get("mass_density"), d.get("molecular_weight")
        if None not in (T, P, rho, mw) and rho > 0:
            put(scope, d, "z_factor", P * mw / (rho * R_GAS * (T + 273.15)), "P·MW / (ρ·R·T)")

    T, ph = D["T"], D["ph"]
    for _ in range(2):
        basics("T", T)
        vf, lf, hf = T.get("vapour_fraction"), T.get("light_liquid_fraction"), T.get("heavy_liquid_fraction")
        fr = {"vapour": vf, "light_liquid": lf, "heavy_liquid": hf}
        for p, d in ph.items():
            f = fr.get(p)
            if f is not None:
                put(p, d, "molar_feed_fraction", f, "stream phase fraction")
            for k in ("temperature", "pressure"):
                if T.get(k) is not None:
                    put(p, d, k, T[k], "stream value")
            if f is not None and T.get("molar_flow") is not None:
                put(p, d, "molar_flow", f * T["molar_flow"], "phase fraction x stream molar flow")
            if d.get("molecular_weight") is None and d.get("comp_mw"):
                put(p, d, "molecular_weight", d["comp_mw"], "sum(x·MW) of the phase composition")
            basics(p, d)
            if d.get("mass_flow") is not None and T.get("mass_flow"):
                put(p, d, "mass_feed_fraction", d["mass_flow"] / T["mass_flow"], "phase mass flow / stream mass flow")
        # single-phase stream: total and phase share every intensive property
        present = [p for p, d in ph.items() if D["present"].get(p)]
        if len(present) == 1:
            d = ph[present[0]]
            for k in ("molecular_weight", "mass_density", "molar_density", "viscosity", "kinematic_viscosity",
                      "thermal_conductivity", "surface_tension", "z_factor", "cp_cv", "cp_cp_r", "mass_heat_capacity",
                      "molar_heat_capacity", "mass_enthalpy", "molar_enthalpy", "mass_entropy", "molar_entropy",
                      "mass_flow", "molar_flow", "actual_volume_flow", "heat_flow", "pseudo_critical_temperature",
                      "pseudo_critical_pressure", "pseudo_critical_volume", "watson_k", "acentric_factor",
                      "std_liquid_mass_density"):
                if T.get(k) is not None and d.get(k) is None:
                    put(present[0], d, k, T[k], "single-phase stream: = stream value")
                elif d.get(k) is not None and T.get(k) is None:
                    put("T", T, k, d[k], f"single-phase stream: = {present[0]} value")
            if T.get("molar_flow") is not None:
                put(present[0], d, "molar_feed_fraction", 1.0, "single-phase stream")
                put(present[0], d, "mass_feed_fraction", 1.0, "single-phase stream")
    if T.get("molar_flow") is not None and std_factor:
        put("T", T, "standard_gas_flow", T["molar_flow"] * std_factor, f"molar flow x {std_factor}")
    if T.get("actual_volume_flow") is not None and T.get("vapour_fraction") is not None:
        pass
    return log


# ── reading the HSIF ─────────────────────────────────────────────────────────
def comp_name(c):
    return c.get("simulator_name") or c.get("name") or "Unknown component"


def read_streams(data):
    streams = data.get("flowsheet", {}).get("material_streams", [])
    if not isinstance(streams, list):
        raise ValueError("HSIF flowsheet.material_streams is not a list")
    sim = (data.get("case", {}).get("simulator") or "")
    std_factor = 22.414 if "PRO/II" in sim.upper() else 23.645     # HYSYS standard = 15 °C
    # component molecular weights wherever a stream reports mass and molar flow of the component
    mw = {}
    for s in streams:
        for c in s.get("components", []) or []:
            m, n = num(c.get("mass_flow")), num(c.get("molar_flow"))
            if m and n:
                mw.setdefault(comp_name(c), m / n)
    out = []
    for s in streams:
        D = {"T": {}, "ph": {p: {} for p, _ in PHASES}, "present": {}, "comp": {}, "phcomp": {p: {} for p, _ in PHASES}}
        D["srckeys"] = list((s.get("properties") or {}).keys())
        for k, rec in (s.get("properties") or {}).items():
            D["T"][k] = display(k, rec)
        pdata = s.get("phase_data") or {}
        fr = pdata.get("fractions") or {}
        for key, f in (("vapour_fraction", fr.get("vapour")),):
            if D["T"].get(key) is None and num(f) is not None:
                D["T"][key] = f
        for p, _ in PHASES:
            fk = {"vapour": "vapour_fraction", "light_liquid": "light_liquid_fraction", "heavy_liquid": "heavy_liquid_fraction"}[p]
            if D["T"].get(fk) is None and num(fr.get(p)) is not None:
                D["T"][fk] = fr.get(p)
        if D["T"].get("liquid_fraction") is None and num(fr.get("liquid")) is not None:
            D["T"]["liquid_fraction"] = fr.get("liquid")
        for c in s.get("components", []) or []:
            D["comp"][comp_name(c)] = {k: num(c.get(k)) for k, _, _ in COMP_BLOCKS}
        for p, _ in PHASES:
            pd = (pdata.get("phases") or {}).get(p) or {}
            pres = pd.get("present")
            if num(fr.get(p)) is not None:                      # the stream's phase fractions decide
                pres = fr.get(p) > 1e-9
            D["present"][p] = bool(pres)
            for k, rec in (pd.get("properties") or {}).items():
                D["ph"][p][k] = display(k, rec)
            comp = pd.get("composition") or {}
            names = comp.get("component_names") or []
            for i, nm in enumerate(names):
                row = {}
                for k, _, _ in COMP_BLOCKS:
                    arr = comp.get(k)
                    row[k] = num(arr[i]) if isinstance(arr, list) and i < len(arr) else None
                D["phcomp"][p][nm] = row
            # phase molecular weight from composition when available
            x = {nm: r["mole_fraction"] for nm, r in D["phcomp"][p].items() if r["mole_fraction"] is not None}
            if x and all(nm in mw for nm in x if x[nm]):
                D["ph"][p]["comp_mw"] = sum(v * mw[nm] for nm, v in x.items())
        tag = s.get("tag") or s.get("simulator_tagged_name") or "Stream"
        # single-phase streams: a phase with no reported composition takes the stream composition
        pres = [p for p, v in D["present"].items() if v]
        if len(pres) == 1 and not D["phcomp"][pres[0]]:
            D["phcomp"][pres[0]] = {nm: dict(r) for nm, r in D["comp"].items()}
        log = derive(D, std_factor, mw)
        D["log"] = log
        out.append((tag, D))
    return out, std_factor


# ── workbook ─────────────────────────────────────────────────────────────────
def build_workbook(rows_streams, case, hsif_version, source_name, destination, template_n=0):
    wb = Workbook()
    ws = wb.active
    ws.title = "Stream Report"
    ws.sheet_view.showGridLines = False
    streams = rows_streams
    n = template_n or len(streams)
    ncols = max(2, n + 2)
    last_col = get_column_letter(ncols)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.cell(1, 1, f"{case.get('simulator', 'Simulator')} Stream Report")
    ws.cell(1, 1).font = Font(name="Arial", size=14, bold=True, color="FFFFFF")
    ws.cell(1, 1).fill = PatternFill("solid", fgColor="1F4E78")
    ws.cell(1, 1).alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 25
    meta = [("Case", case.get("case_title") or case.get("case_file") or source_name),
            ("Simulator", " ".join(str(x) for x in [case.get("simulator"), case.get("simulator_version")] if x)),
            ("HSIF version", hsif_version), ("Extractor version", case.get("extractor_version", "")),
            ("Extracted (UTC)", case.get("extraction_timestamp_utc", "")), ("Material streams", n)]
    for r, (label, value) in enumerate(meta, start=2):
        ws.cell(r, 1, label).font = Font(bold=True, color="404040")
        ws.cell(r, 2, value)
    hr = 9
    ws.cell(hr, 1, "Property")
    ws.cell(hr, 2, "Unit")
    for j in range(n):
        ws.cell(hr, 3 + j, streams[j][0] if streams else f"Stream {j + 1}")
    for cell in ws[hr][:ncols]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hr].height = 30
    thin = Side(style="thin", color="D9E1F2")
    sec_fill = PatternFill("solid", fgColor="D9EAF7")
    yel = PatternFill("solid", fgColor="FFF2CC")
    row = hr + 1
    derived_rows = []
    coverage = []
    guide = []

    def section(title):
        nonlocal row
        ws.cell(row, 1, title)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        c = ws.cell(row, 1)
        c.font = Font(bold=True, color="1F1F1F")
        c.fill = sec_fill
        c.alignment = Alignment(vertical="center")
        row += 1

    def line(label, unit, getter, fmt="0.0000;[Red]-0.0000;0", key=None, scope=None):
        nonlocal row
        ws.cell(row, 1, label)
        ws.cell(row, 2, unit)
        have = 0
        for j in range(n):
            v, dv = (getter(streams[j][1]) if j < len(streams) else ("", None))
            if template_n:
                v, dv = None, None
            ws.cell(row, 3 + j, v if v is not None else ("" if template_n else "n/c"))
            if isinstance(v, (int, float)):
                ws.cell(row, 3 + j).number_format = fmt
                have += 1
                if dv:
                    ws.cell(row, 3 + j).fill = yel
                    derived_rows.append((streams[j][0], label, dv))
        coverage.append((label, unit, have, len(streams)))
        row += 1

    def tget(key):
        def g(D):
            v = D["T"].get(key)
            return v, (D["log"].get(("T", key)) if v is not None else None)
        return g

    def pget(p, key):
        def g(D):
            v = D["ph"][p].get(key)
            return v, (D["log"].get((p, key)) if v is not None else None)
        return g

    def unit_of(key):
        return U[key][0] if key in U else ""

    all_keys = []                                   # keys in the order the simulator reported them (as the reference report)
    for _, D in streams:
        for k in D["srckeys"]:
            if k not in all_keys:
                all_keys.append(k)
    if template_n:
        all_keys = list(CONDITION_ORDER + PROPERTY_ORDER)
    cond = [k for k in CONDITION_ORDER if k in all_keys]
    cond += [k for k in all_keys if k not in cond and any(t in k for t in ("flow", "temperature", "pressure", "fraction"))]
    prop = [k for k in PROPERTY_ORDER if k in all_keys and k not in cond]
    prop += [k for k in all_keys if k not in cond and k not in prop]
    section("CONDITIONS")
    for k in cond:
        line(LABELS.get(k, k.replace("_", " ").title()), unit_of(k), tget(k), key=k)
    section("PROPERTIES")
    for k in prop:
        line(LABELS.get(k, k.replace("_", " ").title()), unit_of(k), tget(k), key=k)
    shown = set(cond) | set(prop)
    names = []
    for _, D in streams:
        for nm in D["comp"]:
            if nm not in names:
                names.append(nm)
    for _, D in streams:
        for p, _lab in PHASES:
            for nm in D["phcomp"][p]:
                if nm not in names:
                    names.append(nm)
    if template_n:
        names = [f"Component {i}" for i in range(1, 16)]
    section("COMPOSITION")
    for nm in names:
        ws.cell(row, 1, nm)
        ws.cell(row, 2, "mol/mol")
        for j in range(n):
            v = 0 if (j < len(streams) and not template_n) else ""
            if j < len(streams) and not template_n:
                c = streams[j][1]["comp"].get(nm)
                v = c["mole_fraction"] if c and c["mole_fraction"] is not None else (0 if not c else "n/c")
            ws.cell(row, 3 + j, v)
            if isinstance(v, (int, float)):
                ws.cell(row, 3 + j).number_format = "0.000000"
        row += 1
    # ------------------------------------------------------------ additions
    extra = [k for k in TOTAL_EXTRA if k not in shown]
    section("TOTAL - ADDITIONAL PROPERTIES")
    for k in extra:
        line(LABELS[k], unit_of(k), tget(k), key=k)

    def comp_block(title, getter, kind, unit):
        section(title)
        for nm in names:
            ws.cell(row_, 1, nm) if False else None
        return

    def comp_rows(title, unit, fetch, fmt="0.000000"):
        nonlocal row
        section(title)
        for nm in names:
            ws.cell(row, 1, nm)
            ws.cell(row, 2, unit)
            for j in range(n):
                v = "" if template_n else (fetch(streams[j][1], nm) if j < len(streams) else "")
                ws.cell(row, 3 + j, v)
                if isinstance(v, (int, float)):
                    ws.cell(row, 3 + j).number_format = fmt
            row += 1

    def tot_comp(kind):
        def f(D, nm):
            c = D["comp"].get(nm)
            if not c:
                return 0
            v = c.get(kind)
            if v is None:
                return "n/c"
            if kind == "molar_flow":
                return v / 1e3 if False else v
            return v
        return f

    comp_rows("TOTAL COMPOSITION - MASS FRACTION", "kg/kg", tot_comp("mass_fraction"))
    comp_rows("TOTAL COMPONENT MOLAR FLOW", "kmol/s", tot_comp("molar_flow"), "0.00000000")
    comp_rows("TOTAL COMPONENT MASS FLOW", "kg/s", tot_comp("mass_flow"), "0.00000000")
    for p, lab in PHASES:
        section(f"{lab} PHASE - PRESENCE")
        ws.cell(row, 1, f"{lab.title()} phase present (1 = yes, 0 = no)")
        ws.cell(row, 2, "flag")
        for j in range(n):
            if j < len(streams) and not template_n:
                ws.cell(row, 3 + j, 1 if streams[j][1]["present"].get(p) else 0)
        row += 1
        section(f"{lab} PHASE - PROPERTIES")
        for k in PHASE_KEYS:
            line(f"{lab.title()}: {LABELS[k]}", unit_of(k), pget(p, k), key=k)
        for kind, unit, nice in COMP_BLOCKS:
            def fetch(D, nm, kind=kind, p=p):
                c = D["phcomp"][p].get(nm)
                if not D["present"].get(p):
                    return 0
                if not c:
                    return "n/c"
                v = c.get(kind)
                return "n/c" if v is None else v
            comp_rows(f"{lab} PHASE - COMPOSITION ({nice})", unit, fetch,
                      "0.000000" if kind.endswith("fraction") else "0.00000000")
    # ------------------------------------------------------------ styling
    for cells in ws.iter_rows(min_row=hr, max_row=row - 1, min_col=1, max_col=ncols):
        for cell in cells:
            cell.border = Border(bottom=thin)
            if cell.column <= 2 and cell.row > hr:
                cell.alignment = Alignment(vertical="center")
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 20
    for col in range(3, ncols + 1):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.freeze_panes = "C10"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.print_title_rows = f"1:{hr}"
    ws.auto_filter.ref = f"A{hr}:{last_col}{hr}"
    ws.sheet_view.zoomScale = 85
    # ------------------------------------------------------------ extra sheets
    wg = wb.create_sheet("Property Guide")
    wg.append(["Row (property)", "Unit", "Used for in hydraulic / process calculations"])
    for r_ in GUIDE:
        wg.append(list(r_))
    wg.column_dimensions["A"].width = 38
    wg.column_dimensions["B"].width = 22
    wg.column_dimensions["C"].width = 110
    for c in wg[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
    wg.freeze_panes = "A2"
    if not template_n:
        wc = wb.create_sheet("Coverage")
        wc.append(["Row", "Unit", "Streams with a value", "Streams total", "Coverage %"])
        for lab, unit, have, tot in coverage:
            wc.append([lab, unit, have, tot, round(100.0 * have / tot, 1) if tot else 0])
        for c in wc[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="4472C4")
        wc.column_dimensions["A"].width = 46
        wc.column_dimensions["B"].width = 24
        for col in "CDE":
            wc.column_dimensions[col].width = 20
        wc.freeze_panes = "A2"
        wd = wb.create_sheet("Derived")
        wd.append(["Stream", "Row", "Derived by"])
        for r_ in derived_rows:
            wd.append(list(r_))
        for c in wd[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="4472C4")
        wd.column_dimensions["A"].width = 28
        wd.column_dimensions["B"].width = 46
        wd.column_dimensions["C"].width = 60
    destination.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destination)
    return n, len(names), row - hr - 1, coverage


GUIDE = [
    ("Temperature", "C", "Gas density (ρ = P·MW/(Z·R·T)), viscosity / property evaluation, flash, thermowell, insulation and design temperature"),
    ("Pressure", "kPa (abs)", "Gas density, flash (K ∝ 1/P), starting pressure of the pressure march, design pressure basis"),
    ("Vapour fraction", "dimensionless", "Phase decision (single-phase gas / liquid / two-phase), flash β reference, line-sizing method"),
    ("Mass flow", "kg/s", "Line velocity, ΔP (Darcy-Weisbach), ρv², erosional velocity, control-valve Cv, relief and utility balances"),
    ("Molar flow", "kmol/s", "Component balances, standard flows, flash feed total moles"),
    ("Volume flow / Actual gas flow / Actual liquid flow", "m3/s", "Line size, nozzle and equipment sizing, superficial velocities, flow regime, FIV / AIV"),
    ("Standard gas flow", "STD_m3/s", "Compressors, metering, gas sizing at standard conditions"),
    ("Standard liquid volume flow", "m3/s", "Liquid product accounting, API gravity / density basis"),
    ("Molecular weight", "kg/kmol", "Gas density, sonic velocity (Mach), standard-flow conversion"),
    ("Density", "kg/m3", "Velocity, ΔP, ρv², pump head, static head, vessel sizing (K-factor), relief"),
    ("Molar density", "kmol/m3", "Conversion density ↔ MW; EOS cross-check"),
    ("Mass enthalpy / Molar enthalpy / Heat flow", "kJ/kg · kJ/kmol · kW", "Heat duties, isenthalpic (Joule-Thomson) temperature, mixing temperature, heat balance"),
    ("Heat capacity (Cp) / Molar heat capacity", "kJ/kg-K · kJ/kmol-K", "Sensible duty Q = m·Cp·ΔT, wake-frequency fluid, temperature change"),
    ("Cp/Cv", "dimensionless", "Sonic velocity c = √(k·Z·R·T/MW), choked flow, control-valve gas factor Fk, relief sizing"),
    ("Viscosity", "cP", "Reynolds number, friction factor, pump and exchanger design, two-phase mixing (McAdams)"),
    ("Kinematic viscosity", "cSt", "Cross-check of viscosity / density; liquid line sizing at high viscosity"),
    ("Thermal conductivity", "W/m-K", "Heat-transfer coefficients (exchangers, tracing), Prandtl number"),
    ("Surface tension", "dyne/cm", "Two-phase flow-regime maps (Taitel-Dukler, Baker), slug / bubble criteria, relief droplet size"),
    ("Compressibility Z", "dimensionless", "Real-gas density and sonic velocity; compressor head"),
    ("Mass / molar entropy", "kJ/kg-K · kJ/kmol-K", "Isentropic expansion / compression, relief-valve discharge"),
    ("Heat of vaporization", "kJ/kg · kJ/kmol", "Reboiler / condenser duty, flashing, fire-case relief load, steam consumption"),
    ("Standard liquid mass density", "kg/m3", "Standard volume flows, API gravity, Watson K"),
    ("Liquid / light / heavy liquid fraction", "dimensionless", "Phase split, decanter and water-phase presence"),
    ("Lower / higher heating value", "kJ/kmol · kJ/kg", "Fuel gas firing and flare heat release"),
    ("Watson K, acentric factor, pseudo-critical T / P / V, normal boiling point", "various", "Equation-of-state and flash calculations, pseudo-component properties"),
    ("Composition (mole fraction, mass fraction, molar / mass flow)", "mol/mol · kg/kg · kmol/s · kg/s", "Flash feed, K-values, sour / hydrogen service, corrosive species, effluent and relief loads"),
    ("VAPOUR / LIGHT LIQUID / HEAVY LIQUID rows", "as above", "Per-phase density, viscosity, surface tension and flows for two-phase ΔP, flow regime, slug, FIV, control valves (liquid / vapour parts)")]


def add_component_sheet(destination: Path, catalog):
    """'Component Data': name, CAS, formula, MW and, where the bundled databank knows the component, Tc / Pc / omega / NBP."""
    import sys
    from openpyxl import load_workbook
    pure = {}
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
        import hmbbuilder as HB
        pure = (HB.PURE_DB, HB.pure_key)
    except Exception:                                           # databank optional
        pure = None
    wb = load_workbook(destination)
    ws = wb.create_sheet("Component Data")
    ws.append(["Component", "CAS", "Formula", "MW (kg/kmol)", "NBP (C)", "Tc (C)", "Pc (kPa)", "Acentric factor", "Source of Tc / Pc / omega"])
    for c in catalog:
        nm = c.get("simulator_name") or c.get("name")
        mw = num(c.get("molecular_weight_derived")) or num((c.get("mw_check") or {}).get("formula_mw"))
        row = [nm, c.get("cas"), c.get("formula"), mw, None, None, None, None, ""]
        if pure:
            key = pure[1](nm) or (pure[1](c.get("name")) if c.get("name") else None)
            if key:
                cas, m, nbp, tc, pc, vc, zc, w = pure[0][key][:8]
                f2c = lambda f: None if f is None else (f - 32.0) / 1.8
                row[4], row[5] = f2c(nbp), f2c(tc)
                row[6] = None if pc is None else pc * 6.894757
                row[7] = w
                row[3] = row[3] or m
                row[8] = f"hmbbuilder databank ({key})"
        ws.append(row)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
    ws.column_dimensions["A"].width = 30
    for col in "BCDEFGH":
        ws.column_dimensions[col].width = 16
    ws.column_dimensions["I"].width = 40
    ws.freeze_panes = "B2"
    wb.save(destination)


def convert(source: Path, destination: Path):
    data = json.loads(source.read_text(encoding="utf-8-sig"))
    streams, std_factor = read_streams(data)
    res = build_workbook(streams, data.get("case", {}), data.get("hsif_version", ""), source.name, destination)
    cat = data.get("flowsheet", {}).get("component_catalog")
    if isinstance(cat, list) and cat:
        add_component_sheet(destination, cat)
    return res


def main():
    ap = argparse.ArgumentParser(description="Convert an HSIF JSON to the HMB stream-report workbook, or create a blank template.")
    ap.add_argument("input", nargs="?", type=Path, help="HSIF .json (omit with --template)")
    ap.add_argument("-o", "--output", type=Path)
    ap.add_argument("--template", type=int, metavar="N", help="write a blank manual-HMB template with N stream columns")
    a = ap.parse_args()
    if a.template:
        out = a.output or Path("HMB_manual_template.xlsx")
        build_workbook([], {"simulator": "Manual HMB", "case_title": "Manual HMB template", "extractor_version": "-",
                            "extraction_timestamp_utc": ""}, "1.0", "template", out, template_n=a.template)
        print(f"Template written: {out}")
        return
    if not a.input or not a.input.is_file():
        ap.error("input HSIF JSON not found")
    out = a.output or a.input.with_suffix("").with_suffix(".HMB.xlsx")
    n, nc, rows, cov = convert(a.input, out)
    print(f"HMB workbook: {out}\nStreams: {n}   Components: {nc}   Rows: {rows}")
    low = [(l, h, t) for l, u, h, t in cov if t and h / t < 0.5]
    if low:
        print(f"{len(low)} rows have values for fewer than half of the streams (see the 'Coverage' sheet), e.g.:")
        for l, h, t in low[:12]:
            print(f"   {l}: {h}/{t}")


if __name__ == "__main__":
    main()
