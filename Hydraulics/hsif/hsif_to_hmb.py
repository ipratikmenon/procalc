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


AFFINE = {"temperature", "pressure", "pseudo_critical_temperature", "pseudo_critical_pressure", "normal_boiling_point"}
# SI value of simulator labels that carry no si_value in some records
RAW_SI = {("heat_flow", "M*WATT"): 1e6, ("heat_flow", "KW"): 1e3, ("heat_flow", "kW"): 1e3}


class Units:
    """The simulator's own unit of each property, learned from the records the simulator actually reported
    (records the extractor derived in SI are converted INTO that unit, never the other way round)."""

    def __init__(self):
        self.count = {}      # (scope, key) -> {unit: n}
        self.ratio = {}      # (key, unit) -> value / si_value  (linear properties)

    def learn(self, scope, key, rec):
        if not isinstance(rec, dict) or num(rec.get("value")) is None or not rec.get("unit"):
            return
        if rec.get("derived") or rec.get("source_property") == "derived":
            return
        u = rec["unit"]
        self.count.setdefault((scope, key), {}).setdefault(u, 0)
        self.count[(scope, key)][u] += 1
        si = num(rec.get("si_value"))
        if key not in AFFINE and si:
            self.ratio.setdefault((key, u), rec["value"] / si)
        elif key not in AFFINE and (key, u) in RAW_SI:
            self.ratio.setdefault((key, u), 1.0 / RAW_SI[(key, u)])

    def sim_unit(self, scope, key):
        c = self.count.get((scope, key)) or self.count.get(("T", key))
        if not c:
            for (sc, k), cc in self.count.items():
                if k == key:
                    c = cc
                    break
        return max(c, key=c.get) if c else None

    def to_sim(self, scope, key, si):
        """(value, unit label) of an SI value in the simulator's unit for this row."""
        u = self.sim_unit(scope, key)
        if u and (key, u) in self.ratio:
            return si * self.ratio[(key, u)], u
        if key in U:
            return U[key][1](si) if False else _from_si(key, si), U[key][0]
        return si, ""


# default (HYSYS-report) unit and its factor from SI, used only when the simulation reports no value for a row
def _from_si(key, si):
    return U[key][1](si)


def read_record(key, rec):
    """(value, unit, si) exactly as the simulator reported it; None where it did not report a value."""
    if not isinstance(rec, dict):
        return None
    v, unit, si = num(rec.get("value")), rec.get("unit"), num(rec.get("si_value"))
    if v is None:
        return None
    if si is None and (key, unit) in RAW_SI:
        si = v * RAW_SI[(key, unit)]
    return v, unit, si, bool(rec.get("derived") or rec.get("source_property") == "derived")


# ── derivations (all in SI; written back in the simulator's unit) ─────────────
def derive(D, std_factor, units, std_vm):
    """Fill missing values from reported ones.  D['SI'][scope][key] is SI; results go to D['V'] / D['Un'] in the simulator unit."""
    log = {}
    SI, V, UN = D["SI"], D["V"], D["Un"]

    def has(scope, key):
        return key in V[scope] and V[scope][key] is not None

    def put(scope, key, si, rule, raw=None, unit=None):
        if num(si) is None or has(scope, key):
            return
        if raw is not None:                      # same-key copy: keep the simulator's value and unit untouched
            V[scope][key], UN[scope][key] = raw, unit
        else:
            V[scope][key], UN[scope][key] = units.to_sim(scope, key, si)
        SI[scope][key] = si
        log[(scope, key)] = rule

    def g(scope, key):
        return SI[scope].get(key)

    def basics(scope):
        mw, mf, nf = g(scope, "molecular_weight"), g(scope, "mass_flow"), g(scope, "molar_flow")
        if mw is None and mf and nf:
            put(scope, "molecular_weight", mf / nf * 1000.0, "mass flow / molar flow")
        mw = g(scope, "molecular_weight")
        if mw:
            m = mw / 1000.0                       # kg/mol
            if nf is not None:
                put(scope, "mass_flow", nf * m, "molar flow x MW")
            if mf is not None:
                put(scope, "molar_flow", mf / m, "mass flow / MW")
            if g(scope, "molar_density") is not None:
                put(scope, "mass_density", g(scope, "molar_density") * m, "molar density x MW")
            if g(scope, "mass_density") is not None:
                put(scope, "molar_density", g(scope, "mass_density") / m, "density / MW")
            for a, b in (("mass_enthalpy", "molar_enthalpy"), ("mass_heat_capacity", "molar_heat_capacity"),
                         ("mass_entropy", "molar_entropy"), ("mass_heat_of_vap", "molar_heat_of_vap")):
                if g(scope, b) is not None:
                    put(scope, a, g(scope, b) / m, f"{b} / MW")
                if g(scope, a) is not None:
                    put(scope, b, g(scope, a) * m, f"{a} x MW")
        rho = g(scope, "mass_density")
        if rho:
            if g(scope, "mass_flow") is not None:
                put(scope, "actual_volume_flow", g(scope, "mass_flow") / rho, "mass flow / density")
            if g(scope, "viscosity") is not None:
                put(scope, "kinematic_viscosity", g(scope, "viscosity") / rho, "viscosity / density")
            if g(scope, "kinematic_viscosity") is not None:
                put(scope, "viscosity", g(scope, "kinematic_viscosity") * rho, "kinematic viscosity x density")
        elif g(scope, "actual_volume_flow") and g(scope, "mass_flow"):
            put(scope, "mass_density", g(scope, "mass_flow") / g(scope, "actual_volume_flow"), "mass flow / volume flow")
        if g(scope, "molar_density"):
            put(scope, "molar_volume", 1.0 / g(scope, "molar_density"), "1 / molar density")
        if g(scope, "mass_flow") is not None and g(scope, "mass_enthalpy") is not None:
            put(scope, "heat_flow", g(scope, "mass_flow") * g(scope, "mass_enthalpy"), "mass flow x mass enthalpy")
        if g(scope, "molar_heat_capacity") is not None:
            put(scope, "cp_cp_r", g(scope, "molar_heat_capacity") / R_GAS, "molar Cp / R")
        Tk, Pp, rho, mw = g(scope, "temperature"), g(scope, "pressure"), g(scope, "mass_density"), g(scope, "molecular_weight")
        if None not in (Tk, Pp, rho, mw) and rho > 0:
            put(scope, "z_factor", Pp * (mw / 1000.0) / (rho * R_GAS * Tk), "P·MW / (ρ·R·T)")

    ph = [p for p, _ in PHASES]
    for _ in range(2):
        basics("T")
        fr = {"vapour": "vapour_fraction", "light_liquid": "light_liquid_fraction", "heavy_liquid": "heavy_liquid_fraction"}
        for p in ph:
            f = g("T", fr[p])
            if f is not None:
                put(p, "molar_feed_fraction", f, "stream phase fraction", raw=V["T"].get(fr[p]), unit=UN["T"].get(fr[p]))
            for k in ("temperature", "pressure"):
                if V["T"].get(k) is not None:
                    put(p, k, g("T", k), "stream value", raw=V["T"][k], unit=UN["T"].get(k))
            if f is not None and g("T", "molar_flow") is not None:
                put(p, "molar_flow", f * g("T", "molar_flow"), "phase fraction x stream molar flow")
            if g(p, "molecular_weight") is None and D["comp_mw"].get(p):
                put(p, "molecular_weight", D["comp_mw"][p], "sum(x·MW) of the phase composition")
            basics(p)
            if g(p, "mass_flow") is not None and g("T", "mass_flow"):
                put(p, "mass_feed_fraction", g(p, "mass_flow") / g("T", "mass_flow"), "phase mass flow / stream mass flow")
        present = [p for p in ph if D["present"].get(p)]
        if len(present) == 1:
            p = present[0]
            for k in ("molecular_weight", "mass_density", "molar_density", "viscosity", "kinematic_viscosity",
                      "thermal_conductivity", "surface_tension", "z_factor", "cp_cv", "cp_cp_r", "mass_heat_capacity",
                      "molar_heat_capacity", "mass_enthalpy", "molar_enthalpy", "mass_entropy", "molar_entropy",
                      "mass_flow", "molar_flow", "actual_volume_flow", "heat_flow", "pseudo_critical_temperature",
                      "pseudo_critical_pressure", "pseudo_critical_volume", "watson_k", "acentric_factor",
                      "std_liquid_mass_density"):
                if V["T"].get(k) is not None and V[p].get(k) is None:
                    put(p, k, g("T", k), "single-phase stream: = stream value", raw=V["T"][k], unit=UN["T"].get(k))
                elif V[p].get(k) is not None and V["T"].get(k) is None:
                    put("T", k, g(p, k), f"single-phase stream: = {p} value", raw=V[p][k], unit=UN[p].get(k))
            if g("T", "molar_flow") is not None:
                put(p, "molar_feed_fraction", 1.0, "single-phase stream", raw=1.0, unit="dimensionless")
                put(p, "mass_feed_fraction", 1.0, "single-phase stream", raw=1.0, unit="dimensionless")
    if g("T", "molar_flow") is not None and std_vm:
        put("T", "standard_gas_flow", g("T", "molar_flow") * std_vm, f"molar flow x {std_vm * 1000:g} Nm3/kmol")
    return log


# ── reading the HSIF ─────────────────────────────────────────────────────────
def comp_name(c):
    return c.get("simulator_name") or c.get("name") or "Unknown component"


def read_streams(data):
    streams = data.get("flowsheet", {}).get("material_streams", [])
    if not isinstance(streams, list):
        raise ValueError("HSIF flowsheet.material_streams is not a list")
    sim = (data.get("case", {}).get("simulator") or "")
    std_vm = 0.022414 if "PRO/II" in sim.upper() else 0.023645      # m3/mol at the simulator's standard conditions
    units = Units()
    for s in streams:
        for k, rec in (s.get("properties") or {}).items():
            units.learn("T", k, rec)
        for p, _ in PHASES:
            for k, rec in ((((s.get("phase_data") or {}).get("phases") or {}).get(p) or {}).get("properties") or {}).items():
                units.learn(p, k, rec)
    mw = {}
    for s in streams:
        for c in s.get("components", []) or []:
            m, n = num(c.get("mass_flow")), num(c.get("molar_flow"))
            if m and n:
                mw.setdefault(comp_name(c), m / n)
    out = []
    for s in streams:
        D = {"V": {p: {} for p in ["T"] + [q for q, _ in PHASES]}, "Un": {p: {} for p in ["T"] + [q for q, _ in PHASES]},
             "SI": {p: {} for p in ["T"] + [q for q, _ in PHASES]}, "present": {}, "comp": {},
             "phcomp": {p: {} for p, _ in PHASES}, "comp_mw": {}}
        D["srckeys"] = list((s.get("properties") or {}).keys())

        def store(scope, key, rec):
            r = read_record(key, rec)
            if r is None:
                return
            v, unit, si, derived = r
            if derived and si is not None:                      # extractor-derived (SI): express in the simulator's own unit
                v, unit = units.to_sim(scope, key, si) if units.sim_unit(scope, key) else (v, unit)
            D["V"][scope][key], D["Un"][scope][key], D["SI"][scope][key] = v, unit, si
        for k, rec in (s.get("properties") or {}).items():
            store("T", k, rec)
        pdata = s.get("phase_data") or {}
        fr = pdata.get("fractions") or {}
        for key, f in (("vapour_fraction", fr.get("vapour")), ("liquid_fraction", fr.get("liquid")),
                       ("light_liquid_fraction", fr.get("light_liquid")), ("heavy_liquid_fraction", fr.get("heavy_liquid"))):
            if D["V"]["T"].get(key) is None and num(f) is not None:
                D["V"]["T"][key], D["Un"]["T"][key], D["SI"]["T"][key] = f, "dimensionless", f
        for c in s.get("components", []) or []:
            D["comp"][comp_name(c)] = {k: num(c.get(k)) for k, _, _ in COMP_BLOCKS}
        for p, _ in PHASES:
            pd = (pdata.get("phases") or {}).get(p) or {}
            pres = pd.get("present")
            if num(fr.get(p)) is not None:                      # the stream's phase fractions decide
                pres = fr.get(p) > 1e-9
            D["present"][p] = bool(pres)
            for k, rec in (pd.get("properties") or {}).items():
                store(p, k, rec)
            comp = pd.get("composition") or {}
            for i, nm in enumerate(comp.get("component_names") or []):
                D["phcomp"][p][nm] = {}
                for k, _, _ in COMP_BLOCKS:
                    arr = comp.get(k)
                    D["phcomp"][p][nm][k] = num(arr[i]) if isinstance(arr, list) and i < len(arr) else None
            x = {nm: r["mole_fraction"] for nm, r in D["phcomp"][p].items() if r["mole_fraction"] is not None}
            if x and all(nm in mw for nm in x if x[nm]):
                D["comp_mw"][p] = sum(v * mw[nm] for nm, v in x.items())
        pres = [p for p, v in D["present"].items() if v]
        if len(pres) == 1 and not D["phcomp"][pres[0]]:
            D["phcomp"][pres[0]] = {nm: dict(r) for nm, r in D["comp"].items()}
        D["log"] = derive(D, None, units, std_vm)
        out.append((s.get("tag") or s.get("simulator_tagged_name") or "Stream", D))
    return out, units


# ── workbook ─────────────────────────────────────────────────────────────────
def build_workbook(rows_streams, case, hsif_version, source_name, destination, template_n=0, units=None):
    units = units or Units()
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

    mixed_rows = []

    def line(label, unit, getter, fmt="0.0000;[Red]-0.0000;0", key=None, scope=None):
        nonlocal row
        ws.cell(row, 1, label)
        have = 0
        cells = []
        used = []
        syn = {"dimensionless", "-", "mol/mol", "kg/kg"}          # all mean 'no unit'
        for j in range(n):
            v, dv, un = (getter(streams[j][1]) if (j < len(streams) and not template_n) else (None, None, None))
            if un in syn:
                un = next((u for u in syn if u in used), un)
            cells.append((v, dv, un))
            if v is not None and un and un not in used:
                used.append(un)
        # the Unit column carries the simulator's unit; if the simulation itself uses several, 'mixed' + unit shown on every cell
        ws.cell(row, 2, used[0] if len(used) == 1 else ("mixed" if used else unit))
        if len(used) > 1:
            mixed_rows.append((label, ", ".join(used)))
        for j, (v, dv, un) in enumerate(cells):
            ws.cell(row, 3 + j, v if v is not None else ("" if template_n else "n/c"))
            if isinstance(v, (int, float)):
                f = fmt + (f' "{un}"' if len(used) > 1 and un else "")
                ws.cell(row, 3 + j).number_format = f
                have += 1
                if dv:
                    ws.cell(row, 3 + j).fill = yel
                    derived_rows.append((streams[j][0], label, dv))
        coverage.append((label, ws.cell(row, 2).value, have, len(streams)))
        row += 1

    def tget(key):
        def g(D):
            v = D["V"]["T"].get(key)
            return v, (D["log"].get(("T", key)) if v is not None else None), D["Un"]["T"].get(key)
        return g

    def pget(p, key):
        def g(D):
            v = D["V"][p].get(key)
            return v, (D["log"].get((p, key)) if v is not None else None), D["Un"][p].get(key)
        return g

    def flow_unit(kind, scope="T"):
        """(unit, factor) of component flow rows: the same unit the simulation uses for the stream flow (HSIF stores kmol/s, kg/s)."""
        key = "molar_flow" if kind == "molar_flow" else "mass_flow"
        u = units.sim_unit(scope, key) or units.sim_unit("T", key)
        base = 1000.0 if key == "molar_flow" else 1.0          # kmol/s -> mol/s ; kg/s -> kg/s
        if u and (key, u) in units.ratio:
            return u, units.ratio[(key, u)] * base
        return ("kmol/s" if key == "molar_flow" else "kg/s"), 1.0

    def unit_of(key, scope="T"):
        return units.sim_unit(scope, key) or (U[key][0] if key in U else "")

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
    for kind, title in (("molar_flow", "TOTAL COMPONENT MOLAR FLOW"), ("mass_flow", "TOTAL COMPONENT MASS FLOW")):
        fu, ff = flow_unit(kind)

        def mk(kind=kind, ff=ff):
            base = tot_comp(kind)
            return lambda D, nm: (lambda v: v * ff if isinstance(v, (int, float)) else v)(base(D, nm))
        comp_rows(title, fu, mk(), "0.00000000")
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
            line(f"{lab.title()}: {LABELS[k]}", unit_of(k, p), pget(p, k), key=k)
        for kind, unit, nice in COMP_BLOCKS:
            def fetch(D, nm, kind=kind, p=p):
                c = D["phcomp"][p].get(nm)
                if not D["present"].get(p):
                    return 0
                if not c:
                    return "n/c"
                v = c.get(kind)
                return "n/c" if v is None else v
            if kind.endswith("flow"):
                unit, ff = flow_unit(kind, p)
                fetch = (lambda f0, ff0: (lambda D, nm: (lambda v: v * ff0 if isinstance(v, (int, float)) else v)(f0(D, nm))))(fetch, ff)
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
        wu = wb.create_sheet("Units")
        wu.append(["Row", "Units used by the simulation in this row (the value in each cell is shown in its own unit)"])
        for r_ in mixed_rows:
            wu.append(list(r_))
        for c in wu[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="4472C4")
        wu.column_dimensions["A"].width = 46
        wu.column_dimensions["B"].width = 80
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
    streams, units = read_streams(data)
    res = build_workbook(streams, data.get("case", {}), data.get("hsif_version", ""), source.name, destination, units=units)
    cat = data.get("flowsheet", {}).get("component_catalog")
    if isinstance(cat, list) and cat:
        add_component_sheet(destination, cat)
    return res


def main():
    ap = argparse.ArgumentParser(description="Convert an HSIF JSON to the HMB stream-report workbook, or create a blank template.")
    ap.add_argument("input", nargs="?", type=Path, help="HSIF .json (omit with --template)")
    ap.add_argument("-o", "--output", type=Path)
    ap.add_argument("--template", type=int, metavar="N", help="write a blank manual-HMB template with N stream columns")
    ap.add_argument("--units-from", type=Path, metavar="HSIF.json", help="template: take the Unit column from this simulation's HSIF (default: HYSYS-report units)")
    a = ap.parse_args()
    if a.template:
        out = a.output or Path("HMB_manual_template.xlsx")
        units = None
        if a.units_from:
            _, units = read_streams(json.loads(a.units_from.read_text(encoding="utf-8-sig")))
        build_workbook([], {"simulator": "Manual HMB", "case_title": "Manual HMB template", "extractor_version": "-",
                            "extraction_timestamp_utc": ""}, "1.0", "template", out, template_n=a.template, units=units)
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
