#!/usr/bin/env python3
"""
Piping BOM Preparation - Streamlit web app (single file)
=========================================================
Run  :  streamlit run app.py
Setup:  pip install -r requirements.txt

Workflow (tab order)
  1. Pipe members: type each member A, B, C ... (size, length, riser or pipe) and the fitting at its END
     (bend, lateral, expander). DEPAC branch lines, vessels and silos are set in the sidebar.
  2. Dashboard: totals, fittings, connections, expansion joints
  3. Output: BOM in the catalogue layout (Item Drawing, Item Number, Quantity, Description), PDF and Excel,
     or written into YOUR uploaded Excel BOM format
"""
import argparse, json, math, os, re, sys
from io import BytesIO
from copy import copy
from collections import OrderedDict
from dataclasses import dataclass, field, asdict
from typing import List, Optional, Tuple

# --------------------------------------------------------------------------
# 1. MODEL
# --------------------------------------------------------------------------
KINDS = ["TEE", "PIPE", "DIRCHANGE", "EXPANDER", "LATERAL", "VALVE"]
SYSTEMS = {"PRESSURE": "Pressure system", "DEPAC": "DEPAC", "SLURRY": "BA jet pump slurry",
           "BAPUMP": "BA slurry pump (ash dyke / dewatering bin)"}
# Steel pipe choices: both follow the same rules (Steel-Bev ends, steel expansion rates, same fittings)
STEEL_SPECS = {"IS": dict(text="MS ERW pipe, IS 1239 / IS 3589", item="MS ERW PIPE IS 1239 / IS 3589", label="IS"),
               "AS": dict(text="ASTM A106 Gr.B Sch. 80 - Seamless", item="ASTM A106 Gr.B Sch. 80 - Seamless",
                          label="ASTM")}
MOC_TEXT = {"CI": "CI pipe, IS 1536 Class D", "IS": STEEL_SPECS["IS"]["text"]}
MOC_LABEL = {"CI": "CI", "IS": "IS"}


def set_steel_spec(spec):
    sp = STEEL_SPECS.get(spec, STEEL_SPECS["IS"])
    MOC_TEXT["IS"] = sp["text"];
    MOC_LABEL["IS"] = sp["label"]


@dataclass
class Element:
    kind: str = "PIPE"  # one of KINDS
    size: float = 0.0  # NB mm (inlet side)
    size_to: float = 0.0  # NB mm (outlet side) - EXPANDER / LATERAL
    length_m: float = 0.0  # PIPE only
    orientation: str = "H"  # H = horizontal, V = vertical riser
    vessels: int = 1  # TEE only: number of vessel outlets feeding it
    note: str = ""


@dataclass
class Project:
    name: str = "Untitled"
    moc: str = "CI"  # CI or IS (IS = any steel pipe; 'AS' is accepted and means steel, ASTM A106)
    steel_spec: str = "IS"  # IS = MS ERW IS 1239/3589 | AS = ASTM A106 Gr.B Sch. 80 seamless
    wear_piece: bool = True  # optional Durite wear piece (master switch)
    wear_bend: bool = True  # wear piece after every 90 deg bend (2 x 45 deg); only used when wear_piece is on
    std_len_ci: float = 4.0  # m per CI pipe length (edit as per supplier)
    std_len_is: float = 6.0  # m per IS pipe length
    exp_joint_spacing: float = 0.0  # m; min distance for expansion joint (IS only). 0 = off
    scale: float = 0.001  # drawing unit -> metre (0.001 for mm drawings)
    system: str = "PRESSURE"  # PRESSURE (start = TEE below vessel) or DEPAC (start = vessel top discharge elbows)
    exp_joint_spacing_ci: float = 0.0  # m; DEPAC only, CI pipe expansion joint spacing (distance to be provided). 0 = off
    ej_mode: str = "THERMAL"  # THERMAL = from temperature table and run length; SPACING = minimum distance
    temp_f: float = 160.0  # operating temperature, deg F (default for every run)
    ej_lookup: str = "NEXT"  # NEXT = next table row (conservative) | INTERP = interpolate
    ej_trigger_mm: float = 10.0  # below this total expansion: no expansion joint
    ej_ss_max_mm: float = 50.0  # up to this: one short stroke (2.5 in); above it up to ej_ls_max_mm: one long stroke (4.5 in)
    ej_ls_max_mm: float = 100.0
    branch_mode: bool = False  # DEPAC: the route is ONE branch line, repeated branch_lines times
    branch_lines: int = 1  # number of branch lines
    branch_vessels: int = 1  # DEPAC vessels on each branch line (each has 2 x 30 deg discharge elbows)
    branch_end_kgv: bool = True  # one KGV at the end of every branch line
    branch_lat_vessel: bool = True  # one lateral per DEPAC vessel on the branch (else one per branch)
    branch_end_lat: bool = True  # one lateral at the end of every branch (its outlet B carries the branch-end KGV)
    branch_length_m: float = 15.0  # length of each (vertical) branch line, m
    branch_size: float = 0.0  # NB of the branch lines; 0 = size of the first route pipe
    branchB_mode: bool = False  # second set of branch lines (own count, vessels, length, size)
    branchB_lines: int = 1
    branchB_vessels: int = 1
    branchB_length_m: float = 15.0
    branchB_size: float = 0.0
    work_mode: bool = False  # working line(s) after the branches / header
    work_lines: int = 1
    work_length_m: float = 0.0
    work_size: float = 0.0
    work_orient: str = "H"
    silo_mode: bool = False  # silo area after the last lateral: one line splits to every silo
    silos: int = 2
    silo_leg_m: float = 0.0  # pipe from the split to each silo
    silo_size: float = 0.0
    members: Optional[list] = None  # conveying pipe run A members 1, 2, 3 ... as typed (for save / open)
    members_b: Optional[list] = None  # conveying pipe run B members
    copies_a: int = 1  # number of identical conveying lines A1, A2, A3 ... (quantities are multiplied)
    copies_b: int = 1  # same for B1, B2, B3 ...
    vessels: int = 1  # vessels on the start TEE / DEPAC start of run A (only when branch set A is not used)
    vessels_b: int = 1  # same for run B (only when branch set B is not used)
    vessel_outlet_size: float = 0.0  # Pressure system: vessel outlet size NB = third size of the TEE (0 = same as the pipe)
    esp_a: str = "-"  # ESP fields served by branch set A (1-3 / 1-4)
    esp_b: str = "-"  # ESP fields served by branch set B (4-9, 4-10, 5-9, 5-10)
    depac_piece_mm: float = 500.0  # steel pipe piece between the 30 deg bends and the lateral
    ej_runs: Optional[
        list] = None  # user-edited runs [{size, location, material, temp_f, length_ft, first}]; None = from route
    sources: List[str] = field(default_factory=list)
    elements: List[Element] = field(default_factory=list)

    def __post_init__(self):
        if self.moc == "AS":
            self.moc, self.steel_spec = "IS", "AS"
        if self.steel_spec not in STEEL_SPECS:
            self.steel_spec = "IS"
        set_steel_spec(self.steel_spec)

    def save(self, path):
        d = asdict(self)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(d, f, indent=2)

    @staticmethod
    def open(path):
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
        els = [Element(**e) for e in d.pop("elements", [])]
        p = Project(**d)
        p.elements = els
        return p


# --------------------------------------------------------------------------
# 2. CONNECTION RULES  (data driven - edit here if the standard changes)
# --------------------------------------------------------------------------
def pipe_end(moc):
    """Pipe-end connection name: Nuv for CI pipe, Steel for IS pipe."""
    return "Nuv" if moc == "CI" else "Steel"


def connection_rules(moc, wear, system="PRESSURE", wear_bend=True):
    """Return {kind: [(location, joint_type), ...]} for a single element."""
    E = pipe_end(moc)
    R = {}
    # TEE : vessel->TEE is Bev-Bev for any pipe type (added once per vessel)
    if moc == "CI":  # 'YA type'
        R["TEE"] = [("TEE inlet: conveying pipe in", "Nuv-Steel"),
                    ("TEE outlet: conveying pipe out", "Steel-Nuv")]
    else:
        R["TEE"] = [("TEE inlet: conveying pipe in", "Steel-Bev"),
                    ("TEE outlet: conveying pipe out", "Bev-Steel")]
    # Direction change = 2 x 45 deg elbows (a 90 deg bend) followed by ONE wear piece (optional)
    if wear and wear_bend:
        R["DIRCHANGE"] = [("Pipe -> elbow 1", f"{E}-Bev"),
                          ("Elbow 1 -> elbow 2", "Bev-Bev"),
                          ("Elbow 2 -> wear piece (after the 90 deg bend)", "Bev-Bev"),
                          ("Wear piece -> pipe", f"Bev-{E}")]
    else:
        R["DIRCHANGE"] = [("Pipe -> elbow 1", f"{E}-Bev"),
                          ("Elbow 1 -> elbow 2", "Bev-Bev"),
                          ("Elbow 2 -> pipe", f"Bev-{E}")]
    # DEPAC vessel outlet (per vessel): 2 x 30 deg bends back to back, a steel pipe piece, then a lateral.
    # Per vessel: 5 x Bev-Steel + 1 x Bev-Bev (same for every pipe material, as specified).
    R["VTD_ELBOW"] = [("Vessel outlet flange -> 30 deg bend 1", "Bev-Steel"),
                      ("30 deg bend 1 -> 30 deg bend 2 (back to back)", "Bev-Bev"),
                      ("30 deg bend 2 -> steel pipe piece", "Bev-Steel"),
                      ("Steel pipe piece -> lateral (upstream side)", "Bev-Steel")]
    R["VTD_LATERAL"] = [("Lateral outlet A (downstream)", "Bev-Steel"),
                        ("Lateral outlet B (downstream)", "Bev-Steel")]
    R["EXPANDER"] = [("Pipe -> expander", f"{E}-Bev"),
                     ("Expander -> pipe", f"Bev-{E}")]
    lat = [("Pipe -> lateral inlet", f"{E}-Bev"),
           ("Lateral outlet A -> pipe", f"Bev-{E}"),
           ("Lateral outlet B -> KGV", "Bev-KGV-Bev")]
    if wear:
        lat += [("Pipe -> wear piece (branch)", f"{E}-Bev"),
                ("Wear piece -> KGV", "Bev-KGV-Bev")]
    R["LATERAL"] = lat
    # ASSUMPTION: inline valve treated like a fitting with pipe-end/Bev ends
    R["VALVE"] = [("Pipe -> valve", f"{E}-Bev"), ("Valve -> pipe", f"Bev-{E}")]
    return R


# --------------------------------------------------------------------------
# 3. BOM ENGINE
# --------------------------------------------------------------------------
def _xl_size(v):
    """Size text for a spreadsheet cell: a number when it is one, otherwise the text ('-' = no size)."""
    try:
        return float(v)
    except (TypeError, ValueError):
        return v


def _sz(v):
    return f"{v:g}" if v else "-"


# --------------------------------------------------------------------------
# THERMAL EXPANSION AND EXPANSION JOINT SELECTION
# Table: expansion per 100 ft of pipe (mm), as printed on the supplied chart (Steel / NUV columns).
# --------------------------------------------------------------------------
EJ_TABLE = [  # temp F, Steel mm/100ft, NUV mm/100ft
    (-20, -16.0, -15.8), (0, -12.5, -12.2), (70, 0.0, 0.0), (100, 5.6, 5.1), (120, 9.5, 8.6), (140, 13.4, 12.2),
    (160, 17.3, 15.8), (180, 21.2, 19.3), (200, 25.2, 22.9), (220, 29.2, 26.4), (240, 33.5, 32.5), (260, 37.6, 36.1),
    (280, 41.9, 39.9), (300, 46.2, 41.7), (320, 50.6, 45.5), (340, 55.1, 49.4), (360, 59.4, 55.9), (380, 64.0, 59.9),
    (400, 68.6, 61.5), (420, 72.6, 65.5), (440, 78.0, 69.6), (460, 82.5, 73.3), (480, 87.4, 78.0), (500, 91.9, 82.3),
    (520, 96.8, 86.6), (540, 101.9, 90.9), (560, 106.7, 95.5), (580, 111.8, 99.8), (600, 116.8, 104.4),
    (620, 121.9, 109.0), (640, 127.3, 113.8), (660, 132.3, 120.9), (680, 137.7, 125.7), (700, 143.0, 127.8),
    (720, 148.3, 132.6), (740, 153.7, 137.4), (760, 159.3, 142.2), (780, 164.6, 147.1), (800, 170.2, 151.9)]
EJ_SS_ITEM = "Expansion joint short stroke (2.5 in)"
EJ_LS_ITEM = "Expansion joint long stroke (4.5 in)"
EJ_MATERIALS = ["Auto", "Steel", "NUV"]


def _fnum(v, d=0.0):
    try:
        x = float(v)
        return d if x != x else x
    except (TypeError, ValueError):
        return d


def ej_rate(temp_f, material="Steel", lookup="NEXT"):
    """Expansion in mm per 100 ft at temp_f. lookup NEXT = next table row away from 70 F (conservative),
    INTERP = straight-line between rows. Contraction (below 70 F) is returned as a positive number."""
    col = 1 if str(material).upper().startswith("STEEL") else 2
    t = _fnum(temp_f, 70.0)
    if lookup == "INTERP":
        t = max(EJ_TABLE[0][0], min(EJ_TABLE[-1][0], t))
        for a, b in zip(EJ_TABLE, EJ_TABLE[1:]):
            if a[0] <= t <= b[0]:
                return abs(a[col] + (b[col] - a[col]) * (t - a[0]) / (b[0] - a[0]))
    if t >= 70:
        row = next((r for r in EJ_TABLE if r[0] >= t), EJ_TABLE[-1])
    else:
        row = next((r for r in reversed(EJ_TABLE) if r[0] <= t), EJ_TABLE[0])
    return abs(row[col])


def ej_select(total_mm, trigger=10.0, ss_max=50.0, ls_max=100.0):
    """Total expansion (mm) -> (short stroke qty, long stroke qty).
    below trigger: none | up to ss_max: 1 short (2.5 in) | up to ls_max: 1 long (4.5 in) |
    above ls_max: long joints for each full ls_max, then the remainder is treated the same way
    (110 mm = 1 long + 1 short)."""
    E = _fnum(total_mm)
    if E < trigger or ls_max <= 0:
        return 0, 0
    n_ls = max(0, math.ceil(E / ls_max - 1e-9) - 1)
    rem = E - n_ls * ls_max
    if n_ls and rem < trigger:
        return 0, n_ls
    if rem <= ss_max:
        return 1, n_ls
    return 0, n_ls + 1


def auto_runs(p):
    """Straight runs of the route: consecutive pipe rows of the same size and orientation (a direction change,
    expander, lateral, tee or valve ends a run). length is in feet; location Riser / Rack / Vertical."""
    runs, cur = [], None
    for i, e in enumerate(p.elements, 1):
        if e.kind == "PIPE" and e.length_m > 0 and not (e.note or "").startswith(
                "[Branch"):  # no expansion joints in branch lines
            loc = "Riser" if is_riser_el(e) else ("Vertical" if e.orientation == "V" else "Rack")
            _g = re.match(r"\[(Run [AB]\d*)", e.note or "")
            key = (e.size, loc, _g.group(1) if _g else "")
            if cur and cur["key"] == key and cur["last"] == i - 1:
                cur["m"] += e.length_m;
                cur["last"] = i
                continue
            if cur:
                runs.append(cur)
            cur = dict(key=key, first=i, last=i, m=e.length_m)
        else:
            if cur:
                runs.append(cur);
                cur = None
    if cur:
        runs.append(cur)
    return [dict(size=r["key"][0], location=r["key"][1], material="Auto", temp_f=None,
                 length_ft=round(r["m"] / 0.3048, 3), first=r["first"]) for r in runs]


def ej_rows(p):
    p = expand_branches(p)
    # computed expansion joint table: one row per run (the user's own rows if p.ej_runs is set)
    base = p.ej_runs if p.ej_runs is not None else auto_runs(p)
    out = []
    for k, r in enumerate(base, 1):
        mat = str(r.get("material") or "Auto")
        if mat.upper() == "AUTO":
            mat = "Steel" if p.moc == "IS" else "NUV"
        mat = "Steel" if mat.upper().startswith("STEEL") else "NUV"
        temp = _fnum(r.get("temp_f"), p.temp_f) if r.get("temp_f") not in (None, "") else p.temp_f
        temp = p.temp_f if temp != temp else temp
        ln = _fnum(r.get("length_ft"))
        rate = ej_rate(temp, mat, p.ej_lookup)
        tot = rate * ln / 100.0
        ss, ls = ej_select(tot, p.ej_trigger_mm, p.ej_ss_max_mm, p.ej_ls_max_mm) if _fnum(r.get("size")) > 0 else (0, 0)
        out.append(dict(run=k, size=_fnum(r.get("size")), location=str(r.get("location") or "Rack"), material=mat,
                        temp_f=temp, length_ft=ln, rate=rate, total_mm=tot, ss=ss, ls=ls,
                        first=int(_fnum(r.get("first")))))
    return out


def expand_branches(p):
    """DEPAC layout. Order of the expanded route:
       branch set A, conveying pipe run A (members 1, 2, 3 ...), branch set B, conveying pipe run B
       (a branch = vessels + laterals + vertical pipe + end lateral/KGV; the branches of a set merge into its run)
       working line(s)
       silo area (one line splits to all silos: silos-1 laterals, one pipe leg to each silo).
    Idempotent: the returned project has every mode switched off."""
    nA, nB = max(1, int(getattr(p, "copies_a", 1) or 1)), max(1, int(getattr(p, "copies_b", 1) or 1))
    dep = getattr(p, "system", "") == "DEPAC"
    if dep and not (getattr(p, "branch_mode", False) or getattr(p, "branchB_mode", False)
                    or getattr(p, "work_mode", False) or getattr(p, "silo_mode", False)) and nA == 1 and nB == 1:
        return p
    if not dep and nA == 1 and nB == 1 and not getattr(p, "silo_mode", False):
        return p
    allel = list(p.elements)
    isB = lambda e: (e.note or "").startswith("[Run B")
    grpA = [e for e in allel if not isB(e)]
    grpB = [e for e in allel if isB(e)]
    idxA = {i for i, e in enumerate(allel, 1) if not isB(e)}
    if not dep and getattr(p, "silo_mode", False):
        # Pressure system silos, PER LINE (then multiplied with the number of lines): every silo except the last gets one lateral
        # (silos - 1 laterals per line) and one 45 deg elbow; the LAST silo gets no lateral, only two 45 deg bends.
        S_ = max(1, int(p.silos))
        last_sz = next((e.size for e in reversed(grpA) if e.kind == "PIPE" and e.size), 0.0)
        ssz = float(p.silo_size) if p.silo_size else last_sz
        for k in range(1, S_ + 1):
            if k < S_:
                grpA.append(Element("LATERAL", ssz, ssz, 0, "H", 1, f"[Silo {k}] lateral (to silo {k})"))
                grpA.append(
                    Element("DIRCHANGE", ssz, 0, 0, "H", 1, f"[Silo {k}] single 45 deg elbow after the lateral"))
            else:
                grpA.append(
                    Element("DIRCHANGE", ssz, 0, 0, "H", 1, f"[Silo {k}] last silo: 2 x 45 deg bends (no lateral)"))
            if p.silo_leg_m > 0:
                grpA.append(Element("PIPE", ssz, 0, float(p.silo_leg_m), "H", 1, f"[Silo {k}] leg to silo"))

    def multiply(grp, run, n):
        """n identical conveying lines: A1, A2, A3 ... (tags renamed, each copy is a separate line)"""
        if n <= 1 or not grp:
            return grp
        out = []
        for k in range(1, n + 1):
            for j, e in enumerate(grp):
                nt = (e.note or "").replace(f"[Run {run}", f"[Run {run}{k}", 1)
                if k > 1 and j == 0 and e.kind == "PIPE":
                    nt += "; parallel"
                out.append(replace(e, note=nt))
        return out

    sz0 = next((e.size for e in allel if e.kind == "PIPE" and e.size), 0.0)
    els, add_runs = [], []

    def pipe(sz, L, orient, note):
        els.append(Element("PIPE", sz, 0, L, orient, 1, note))
        if note.startswith("[Branch"):
            return  # no expansion joints in branch lines
        add_runs.append(dict(size=sz, location="Vertical" if orient == "V" else "Rack", material="Auto", temp_f=None,
                             length_ft=L / 0.3048, first=len(els)))

    def branches(name, B, N, L, size, members):
        B, N, L = max(1, int(B)), max(1, int(N)), max(0.0, float(L))
        sz = float(size) if size else next((e.size for e in members if e.kind == "PIPE" and e.size), sz0)
        for b in range(1, B + 1):
            tag = f"[Branch {name}-{b}] "
            els.append(Element("TEE", sz, 0, 0, "H", N,
                               tag + f"Branch start; {N} DEPAC vessel(s)" + (
                                   "" if p.branch_lat_vessel else "; single lateral")))
            if L > 0:
                pipe(sz, L, "V", tag + "branch line")
            if b == B:  # last branch of the set: no lateral, two 45 deg bends instead
                els.append(Element("DIRCHANGE", sz, 0, 0, "H", 1, tag + "last branch: 2 x 45 deg bends (no lateral)"))
            elif p.branch_end_lat:
                els.append(Element("LATERAL", sz, sz, 0, "H", 1, tag + "Branch end lateral (KGV on outlet B)"))
                els.append(Element("DIRCHANGE", sz, 0, 0, "H", 1, tag + "single 45 deg elbow after the end lateral"))
            elif p.branch_end_kgv:
                els.append(Element("VALVE", sz, 0, 0, "H", 1, tag + "Branch line end KGV"))

    for name, mode, B, N, L, size, members in (
            ("A", dep and p.branch_mode, p.branch_lines, p.branch_vessels, p.branch_length_m, p.branch_size,
             multiply(grpA, "A", nA)),
            ("B", dep and p.branchB_mode, p.branchB_lines, p.branchB_vessels, p.branchB_length_m, p.branchB_size,
             multiply(grpB, "B", nB))):
        if mode:
            if members and members[0].kind == "TEE":
                members = members[1:]  # the run starts after its branches, not with a vessel start
            branches(name, B, N, L, size, members)
        els += [replace(e) for e in members]
    if dep and getattr(p, "work_mode", False) and p.work_length_m > 0:
        wsz = float(p.work_size) if p.work_size else sz0
        for k in range(1, max(1, int(p.work_lines)) + 1):
            pipe(wsz, float(p.work_length_m), p.work_orient or "H",
                 f"[Working line {k}] working line" + ("; parallel" if k > 1 else ""))
    if dep and getattr(p, "silo_mode", False):
        S_ = max(1, int(p.silos));
        ssz = float(p.silo_size) if p.silo_size else sz0
        for k in range(1, S_ + 1):
            if k < S_:
                els.append(Element("LATERAL", ssz, ssz, 0, "H", 1, f"[Silo area] split lateral {k} (to silo {k})"))
            els.append(Element("DIRCHANGE", ssz, 0, 0, "H", 1, f"[Silo {k}] 2 x 45 deg elbows towards silo {k}"))
            if p.silo_leg_m > 0:
                pipe(ssz, float(p.silo_leg_m), "H",
                     f"[Silo {k}] leg to silo" + ("; parallel" if k == S_ and S_ > 1 else ""))
    runs = None
    if p.ej_runs is not None:
        runs = add_runs + [dict(r) for r in p.ej_runs]
        for r in list(p.ej_runs):  # user-edited run table: repeat the runs of line A / B for every copy
            f_ = int(_fnum(r.get("first")))
            if f_ in idxA and nA > 1:
                runs += [dict(r) for _ in range(nA - 1)]
            elif f_ and f_ not in idxA and nB > 1:
                runs += [dict(r) for _ in range(nB - 1)]
    return replace(p, copies_a=1, copies_b=1, elements=els, branch_mode=False, branchB_mode=False, work_mode=False,
                   silo_mode=False, ej_runs=runs)


def pipe_length_breakdown(p, member_rows=None):
    """[(part, count, each_m, total_m)] and the total, for the sidebar / PDF / Excel (works on the unexpanded project)."""
    rows = []
    main = [e for e in p.elements if e.kind == "PIPE"]
    sets = []
    if getattr(p, "branch_mode", False):
        sets.append(("Branch lines, set A", p.branch_lines, p.branch_length_m))
    if getattr(p, "branchB_mode", False):
        sets.append(("Branch lines, set B", p.branchB_lines, p.branchB_length_m))
    for nm, n, L in sets:
        rows.append((nm, int(n), float(L), int(n) * float(L)))
    if member_rows is not None:
        rows += [tuple(r) for r in member_rows]
    else:
        rows.append(("Main route (header)", 1, sum(e.length_m for e in main), sum(e.length_m for e in main)))
    if getattr(p, "work_mode", False) and p.work_length_m > 0:
        rows.append(
            ("Working lines", int(p.work_lines), float(p.work_length_m), int(p.work_lines) * float(p.work_length_m)))
    if getattr(p, "silo_mode", False) and p.silo_leg_m > 0:
        _ln = 1 if getattr(p, "system", "") == "DEPAC" else max(1, int(getattr(p, "copies_a", 1) or 1))
        rows.append(("Silo legs (one per silo" + ("" if _ln == 1 else f", x {_ln} lines") + ")", int(p.silos) * _ln,
                     float(p.silo_leg_m),
                     int(p.silos) * _ln * float(p.silo_leg_m)))
    return rows, sum(r[3] for r in rows)


def generate_bom(p: Project):
    """Returns (fittings, conn_detail, conn_summary, warnings)."""
    p = expand_branches(p)
    moc, wear = p.moc, p.wear_piece
    depac = getattr(p, "system", "PRESSURE") == "DEPAC"
    wb = bool(wear and getattr(p, "wear_bend", True))  # wear piece after every 90 deg bend
    rules = connection_rules(moc, wear, "DEPAC" if depac else "PRESSURE", wb)
    E = pipe_end(moc)
    fit = OrderedDict()  # (item, size, moc) -> [qty, length]
    detail = []  # (seq, element, size, location, joint)
    warns = []

    def add_fit(item, size, qty=1, length=0.0):
        k = (item, size)
        if k not in fit:
            fit[k] = [0, 0.0]
        fit[k][0] += qty
        fit[k][1] += length

    cur_tag = [""]

    def add_conn(seq, el, size, loc, joint):
        detail.append((seq, el, size, (cur_tag[0] + loc) if cur_tag[0] else loc, joint))

    if not p.elements:
        warns.append("No routing elements.")
    elif p.elements[0].kind != "TEE":
        warns.append("Route should start with the vessel top discharge elbows (DEPAC)." if depac
                     else "Route should start with a TEE below the vessel(s).")

    prev_kind = None
    for i, e in enumerate(p.elements, 1):
        k = e.kind
        sz = _sz(e.size)
        _bm = re.match(r"\[([^\]]+)\] ", e.note or "")
        cur_tag[0] = (_bm.group(1) + ": ") if _bm else ""
        if k == "TEE" and depac and (i == 1 or "Branch start" in (e.note or "") or "vessel start" in (e.note or "")):
            nvs = max(1, e.vessels)
            piece = float(getattr(p, "depac_piece_mm", 500.0))
            add_fit("Elbow 30 deg (vessel top discharge)", sz, qty=2 * nvs)
            add_fit(f"Steel pipe piece {piece:g} mm (DEPAC outlet)", sz, qty=nvs)
            nlat = 1 if "single lateral" in (e.note or "") else nvs  # one lateral per DEPAC vessel
            add_fit("Lateral", f"{sz} x {sz}", qty=nlat)
            for v in range(nvs):
                for loc, j in rules["VTD_ELBOW"]:
                    add_conn(i, "VESSEL TOP DISCHARGE", sz, f"Vessel {v + 1}: {loc}", j)
            for kl in range(nlat):
                for loc, j in rules["VTD_LATERAL"]:
                    add_conn(i, "VESSEL TOP DISCHARGE", sz, (f"Lateral {kl + 1}: " if nlat > 1 else "") + loc, j)
        elif k == "TEE":
            nv = max(1, int(e.vessels))  # one TEE per vessel (TEE quantity = number of vessels)
            _vo = _sz(e.size_to) if e.size_to else sz  # third TEE size = vessel outlet size
            add_fit("TEE (YA type)" if moc == "CI" else "TEE", f"{sz} x {_vo}", qty=nv)
            for v in range(nv):
                add_conn(i, "TEE", sz, f"Vessel outlet {v + 1} -> TEE", "Bev-Bev")
                for loc, j in rules["TEE"]:
                    add_conn(i, "TEE", sz, loc + (f" (TEE {v + 1})" if nv > 1 else ""), j)
        elif k == "PIPE":
            std = p.std_len_ci if moc == "CI" else p.std_len_is
            n_len = math.ceil(e.length_m / std - 1e-9) if std > 0 else 0
            add_fit(f"Pipe {MOC_TEXT[moc]} ({e.orientation})", sz,
                    qty=n_len, length=e.length_m)
            if prev_kind == "PIPE" and "parallel" not in (e.note or "") and moc == "CI":
                add_conn(i, "PIPE", sz, "Pipe -> pipe", f"{E}-{E}")
            ejs = p.exp_joint_spacing if moc == "IS" else (getattr(p, "exp_joint_spacing_ci", 0.0) if depac else 0.0)
            if ejs > 0 and p.ej_mode != "THERMAL" and not (e.note or "").startswith("[Branch"):
                n = int(e.length_m // ejs)
                if n:
                    add_fit("Expansion joint", sz, qty=n)
                    for _ in range(n):
                        add_conn(i, "EXPANSION JOINT", sz,
                                 "Pipe -> expansion joint -> pipe", "Nuv-Steel / Nuv-Steel")
            if e.size == 0:
                warns.append(f"Element {i}: pipe size missing.")
        elif k == "DIRCHANGE" and "single 45 deg" in (e.note or ""):
            add_fit("Elbow 45 deg", sz, qty=1)  # one 45 deg elbow after the branch-end lateral
        elif k == "DIRCHANGE":
            add_fit("Elbow 45 deg", sz, qty=2)
            if wb:
                add_fit("Wear piece (Durite)", sz, qty=1)  # one wear piece after every 90 deg bend (2 x 45 deg)
            for loc, j in rules["DIRCHANGE"]:
                add_conn(i, "DIRECTION CHANGE", sz, loc, j)
        elif k == "EXPANDER":
            add_fit("Expander", f"{_sz(e.size)} x {_sz(e.size_to)}")
            if e.size_to and e.size and e.size_to <= e.size:
                warns.append(f"Element {i}: expander outlet size not larger than inlet.")
            for loc, j in rules["EXPANDER"]:
                add_conn(i, "EXPANDER", sz, loc, j)
        elif k == "LATERAL":
            add_fit("Lateral", f"{_sz(e.size)} x {_sz(e.size_to)}")
            add_fit("KGV (knife gate valve)", _sz(e.size_to or e.size))
            if wear:
                add_fit("Wear piece (Durite)", _sz(e.size_to or e.size))
            for loc, j in rules["LATERAL"]:
                add_conn(i, "LATERAL", sz, loc, j)
        elif k == "VALVE" and "Branch line end KGV" in (e.note or ""):
            add_fit("KGV (knife gate valve)", sz)
            for loc, j in rules["VALVE"]:
                add_conn(i, "BRANCH END KGV", sz, loc.replace("valve", "KGV").replace("Valve", "KGV"), j)
        elif k == "VALVE":
            add_fit("Valve", sz)
            for loc, j in rules["VALVE"]:
                add_conn(i, "VALVE", sz, loc, j)
        prev_kind = k

    if moc != "CI":  # steel pipe (IS / ASTM): one 150#/STL-150#/STL connection per 10 m of pipe, per size
        _len = OrderedDict()
        for e in p.elements:
            if e.kind == "PIPE" and e.length_m > 0 and e.size:
                _len[_sz(e.size)] = _len.get(_sz(e.size), 0.0) + e.length_m
        for _s, _L in _len.items():
            for _ in range(math.ceil(_L / 10.0 - 1e-9)):
                detail.append((0, "PIPE", _s, "Pipe joints (1 per 10 m of pipe, " + f"{_L:g} m)", "Steel-Steel"))

    if p.ej_mode == "THERMAL":
        for r in ej_rows(p):
            if r["size"] <= 0:
                continue
            rsz = _sz(r["size"])
            for name, n in ((EJ_SS_ITEM, r["ss"]), (EJ_LS_ITEM, r["ls"])):
                if n:
                    add_fit(name, rsz, qty=n)
                    for _ in range(n):
                        add_conn(r["first"], "EXPANSION JOINT", rsz,
                                 f"Run {r['run']} ({r['location']}, {r['total_mm']:.1f} mm): pipe -> expansion joint -> pipe",
                                 "Nuv-Steel / Nuv-Steel")

    fittings = [(item, size, MOC_TEXT[moc] if item.startswith("Pipe") else moc,
                 q, round(l, 2)) for (item, size), (q, l) in fit.items()]
    summ = OrderedDict()
    for _, _, size, _, j in detail:
        summ[(j, size)] = summ.get((j, size), 0) + 1
    conn_summary = [(j, s, q) for (j, s), q in summ.items()]
    return fittings, detail, conn_summary, warns


# --------------------------------------------------------------------------
# 4b. OUTPUTS : Excel (formulas) / PDF / Dashboard (HTML) / CSV
# --------------------------------------------------------------------------
import datetime
from dataclasses import replace

DASH_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>Piping BOM dashboard</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@500;600&family=Barlow:wght@400;500;600&display=swap" rel="stylesheet">
<style>
:root{
  box-sizing:border-box;
  padding-top:env(safe-area-inset-top,0px);
  padding-bottom:env(safe-area-inset-bottom,0px);
  color-scheme:light;
  --paper:#d4dee5; --bg:linear-gradient(160deg,#e6edf1 0%,#cbd8e0 50%,#aebfcc 100%); --panel:#fbfcfc; --ink:#14283a; --muted:#5a6b78; --rule:#b9c6ce;
  --bev:#1f7a8c; --nuv:#c58a12; --steel:#66727c; --kgv:#8a4670;
  --accent:#14283a; --hl:#ffe9a8; --pipe:#14283a; --pt:#fff;
  --sans:"Barlow","Segoe UI",Roboto,Arial,sans-serif;
  --cond:"Barlow Condensed","Arial Narrow",Arial,sans-serif;
}
@media (prefers-color-scheme:dark){
  :root:not([data-theme="light"]){
    color-scheme:dark;
    --paper:#0f1a23; --bg:linear-gradient(160deg,#1c2d3b 0%,#13222d 55%,#0b151d 100%); --panel:#16232e; --ink:#e4ecf1; --muted:#93a4b0; --rule:#2d4152;
    --bev:#4cb6c8; --nuv:#e3ac3d; --steel:#9aa6b0; --kgv:#c783aa;
    --accent:#e4ecf1; --hl:#4a3d12; --pipe:#e4ecf1; --pt:#0f1a23;
  }
}
:root[data-theme="dark"]{
  color-scheme:dark;
  --paper:#0f1a23; --bg:linear-gradient(160deg,#1c2d3b 0%,#13222d 55%,#0b151d 100%); --panel:#16232e; --ink:#e4ecf1; --muted:#93a4b0; --rule:#2d4152;
  --bev:#4cb6c8; --nuv:#e3ac3d; --steel:#9aa6b0; --kgv:#c783aa;
  --accent:#e4ecf1; --hl:#4a3d12; --pipe:#e4ecf1; --pt:#0f1a23;
}
html{scroll-padding-top:env(safe-area-inset-top,0px);height:100%}
*,*::before,*::after{box-sizing:inherit}
body{margin:0;background-color:var(--paper);background-image:var(--bg);background-attachment:fixed;color:var(--ink);font:400 15px/1.45 var(--sans);min-height:100%}
.wrap{max-width:1180px;margin:0 auto;padding:20px 18px 40px}
h1,h2{font-family:var(--cond);font-weight:600;margin:0;letter-spacing:.2px}
h1{font-size:34px;line-height:1.05}
h2{font-size:21px}
.num{font-variant-numeric:tabular-nums}

/* title block */
.tb{display:grid;grid-template-columns:1.4fr 1fr 1fr 1fr;border:1.5px solid var(--ink);background:var(--panel)}
.tb>div{padding:10px 14px;border-left:1px solid var(--ink);min-width:0}
.tb>div:first-child{border-left:0}
.tb small{display:block;color:var(--muted);font-size:12px}
.tb b{font-weight:600}
.ctrl{display:flex;gap:18px;flex-wrap:wrap;align-items:center;margin:14px 0 18px}
.seg{display:inline-flex;border:1.5px solid var(--ink);border-radius:4px;overflow:hidden}
.seg button{font:500 14px var(--sans);padding:7px 16px;border:0;background:transparent;color:var(--ink);cursor:pointer}
.seg button[aria-pressed="true"]{background:var(--ink);color:var(--paper)}
.chk{display:flex;gap:8px;align-items:center;cursor:pointer}
.chk input{width:17px;height:17px;accent-color:var(--bev)}
button:focus-visible,input:focus-visible,.node:focus-visible{outline:3px solid var(--bev);outline-offset:2px}

/* kpis */
.kpis{display:grid;grid-template-columns:repeat(4,1fr);border:1px solid var(--rule);background:var(--panel);margin-bottom:18px}
.kpis>div{padding:12px 16px;border-left:1px solid var(--rule)}
.kpis>div:first-child{border-left:0}
.kpis .v{font:600 34px/1.1 var(--cond)}
.kpis .l{color:var(--muted);font-size:13px}

section{background:var(--panel);border:1px solid var(--rule);margin-bottom:18px}
section>header{display:flex;justify-content:space-between;align-items:baseline;gap:12px;padding:12px 16px;border-bottom:1px solid var(--rule);flex-wrap:wrap}
section>header span{color:var(--muted);font-size:13px}
.pad{padding:12px 16px}
.scroll{overflow-x:auto}
#route{min-width:760px;width:100%;height:auto;display:block}
.node{cursor:pointer}
.node:hover .halo,.node.sel .halo{opacity:1}
.halo{fill:var(--hl);opacity:0;transition:opacity .15s}
.lbl{font:500 12px var(--sans);fill:var(--ink)}
.lbl2{font:400 11px var(--sans);fill:var(--muted)}

.cols{display:grid;grid-template-columns:1.15fr 1fr;gap:18px}
table{border-collapse:collapse;width:100%;font-size:14px}
th{font-weight:600;text-align:left;color:var(--muted);font-size:12.5px;border-bottom:1.5px solid var(--ink);padding:6px 8px}
td{padding:6px 8px;border-bottom:1px solid var(--rule);vertical-align:middle}
th.r,td.r{text-align:right}
tr.hl td{background:var(--hl)}
.qbar{display:flex;align-items:center;gap:8px}
.qbar i{display:block;height:8px;background:var(--ink);opacity:.8;min-width:2px}
.joints{display:grid;gap:8px;padding:12px 16px}
.jr{display:grid;grid-template-columns:150px 1fr 34px;gap:10px;align-items:center;font-size:13.5px}
.jr .bar{height:14px;border-radius:2px}
.jr .s{color:var(--muted);font-size:12px}
.legend{display:flex;gap:14px;flex-wrap:wrap;padding:0 16px 12px;font-size:13px;color:var(--muted)}
.legend span::before{content:"";display:inline-block;width:12px;height:12px;margin-right:6px;vertical-align:-1px;background:var(--c)}
.linkbtn{font:500 13px var(--sans);background:none;border:1px solid var(--ink);color:var(--ink);padding:3px 10px;border-radius:3px;cursor:pointer}
.pill{display:inline-block;padding:1px 8px;border-radius:10px;font-size:12.5px;color:var(--pt);margin-right:3px}
.foot{color:var(--ink);font-size:13px;margin-top:6px}

.set{display:flex;gap:14px;flex-wrap:wrap;align-items:end;padding:12px 16px;border-bottom:1px solid var(--rule)}
.set label{display:grid;gap:3px;font-size:12.5px;color:var(--muted)}
input[type=number],input[type=text],select{font:400 14px var(--sans);padding:5px 7px;border:1px solid var(--rule);border-radius:3px;background:var(--panel);color:var(--ink);max-width:100%}
#rows input[type=number]{width:78px}
#rows input[data-f=note]{min-width:170px}
.warn{background:var(--hl);border:1px solid var(--nuv);padding:8px 14px;margin-bottom:18px;font-size:13.5px}
@media (max-width:860px){
  .tb{grid-template-columns:1fr 1fr}
  .tb>div:nth-child(3){border-left:0;border-top:1px solid var(--ink)}
  .tb>div:nth-child(4){border-top:1px solid var(--ink)}
  .tb>div:nth-child(2){border-left:1px solid var(--ink)}
  .kpis{grid-template-columns:1fr 1fr}
  .kpis>div:nth-child(3){border-left:0}
  .kpis>div:nth-child(n+3){border-top:1px solid var(--rule)}
  .cols{grid-template-columns:1fr}
  .jr{grid-template-columns:110px 1fr 30px}
}
@media (prefers-reduced-motion:reduce){*{transition:none!important}}
</style>
</head>
<body>
<div class="wrap">
  <div class="tb">
    <div><h1>Piping BOM</h1><small>Pipe routing from vessels to conveying line</small></div>
    <div><small>Route</small><b id="pn"></b></div>
    <div><small>Pipe MOC</small><b id="mocTxt"></b></div>
    <div><small>Date</small><b id="dt"></b></div>
  </div>

  <div class="ctrl">
    <div class="seg" role="group" aria-label="Pipe material">
      <button id="bCI" aria-pressed="true">CI pipe</button>
      <button id="bIS" aria-pressed="false">Steel pipe</button>
    </div>
    <label class="chk"><input type="checkbox" id="wear" checked> Wear piece (Durite)</label>
  </div>

  <section>
    <header><h2>Routing input</h2><span>Edit the route or load a CSV, and everything below updates</span></header>
    <div class="set">
      <label>Project name<input type="text" id="sName"></label>
      <label>CI pipe length (m)<input type="number" id="sCI" min="0" step="any"></label>
      <label>IS pipe length (m)<input type="number" id="sIS" min="0" step="any"></label>
      <label>Expansion joint spacing, IS (m, 0 = off)<input type="number" id="sEJ" min="0" step="any"></label>
      <input type="file" id="csvIn" accept=".csv,text/csv" hidden>
      <button class="linkbtn" id="bLoad">Load CSV</button>
      <button class="linkbtn" id="bAdd">Add element</button>
      <button class="linkbtn" id="bReset">Reset route</button>
      <button class="linkbtn" id="bDl">Download BOM (CSV)</button>
    </div>
    <div class="scroll"><table><thead><tr><th>#</th><th>Kind</th><th>Size NB</th><th>Size to</th><th>Length (m)</th><th>Orient</th><th>Vessels</th><th>Note</th><th></th></tr></thead><tbody id="rows"></tbody></table></div>
  </section>

  <div class="warn" id="warn" hidden></div>
  <div class="kpis" id="kpis"></div>

  <section>
    <header><h2>Route</h2><span>Select a fitting to see its joints below</span></header>
    <div class="pad scroll"><svg id="route" viewBox="0 0 900 300" role="img" aria-label="Pipe route schematic"></svg></div>
  </section>

  <div class="cols">
    <section>
      <header><h2>Fittings</h2><span id="fSub"></span></header>
      <div class="scroll"><table id="fit"></table></div>
    </section>
    <section>
      <header><h2>Joints by type</h2><span id="jSub"></span></header>
      <div class="joints" id="joints"></div>
      <div class="legend">
        <span style="--c:var(--bev)">Bev</span><span style="--c:var(--nuv)">Nuv</span>
        <span style="--c:var(--steel)">Steel</span><span style="--c:var(--kgv)">KGV</span>
      </div>
    </section>
  </div>

  <section>
    <header><h2>Joint detail</h2><span id="dSub"></span><button class="linkbtn" id="clr" hidden>Show all</button></header>
    <div class="scroll"><table id="det"></table></div>
  </section>
  <p class="foot" id="ft"></p>
</div>

<script>
const D = /*DATA*/null;
const st = {moc:"CI", wear:true, sel:null};
const $ = id => document.getElementById(id);
const COL = {Bev:"var(--bev)", Nuv:"var(--nuv)", Steel:"var(--steel)", KGV:"var(--kgv)"};
const NAME = {TEE:"TEE", PIPE:"Pipe", DIRCHANGE:"Direction change", EXPANDER:"Expander", LATERAL:"Lateral", VALVE:"Valve"};
const fmt = n => (Math.round(n*100)/100).toString();


const KINDS = ["TEE","PIPE","DIRCHANGE","EXPANDER","LATERAL","VALVE"];
const KW = [["EXPANDER","EXPANDER"],["REDUCER","EXPANDER"],["LATERAL","LATERAL"],["TEE","TEE"],["ELBOW","DIRCHANGE"],
            ["BEND","DIRCHANGE"],["DIRECTION","DIRCHANGE"],["KGV","VALVE"],["VALVE","VALVE"],["PIPE","PIPE"]];
const esc = s => String(s==null?"":s).replace(/[&<>"]/g, c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const SAMPLE = JSON.parse(JSON.stringify(D.route));

/* BOM rules - same as pbom.py */
function bom(route, moc, wear){
  const E = moc==="CI" ? "Nuv" : "Steel";
  const fit = new Map(), detail = [], warn = [];
  const sz = v => v ? String(+v) : "-";
  const addFit = (item, ori, size, qty=1, len=0) => {
    const k = item+"|"+ori+"|"+size; const f = fit.get(k) || {item, ori, size, qty:0, length:0};
    f.qty += qty; f.length += len; fit.set(k, f); };
  const addC = (seq, el, size, loc, joint) => detail.push({seq, el, size, loc, joint});
  const R = {
    TEE: moc==="CI" ? [["TEE inlet: conveying pipe in","Nuv-Steel"],["TEE outlet: conveying pipe out","Steel-Nuv"]]
                    : [["TEE inlet: conveying pipe in","Steel-Bev"],["TEE outlet: conveying pipe out","Bev-Steel"]],
    DIRCHANGE: wear ? [["Pipe -> elbow 1",E+"-Bev"],["Elbow 1 -> elbow 2","Bev-Bev"],
                       ["Elbow 2 -> wear piece (after the 90 deg bend)","Bev-Bev"],["Wear piece -> pipe","Bev-"+E]]
                    : [["Pipe -> elbow 1",E+"-Bev"],["Elbow 1 -> elbow 2","Bev-Bev"],["Elbow 2 -> pipe","Bev-"+E]],
    EXPANDER: [["Pipe -> expander",E+"-Bev"],["Expander -> pipe","Bev-"+E]],
    LATERAL: [["Pipe -> lateral inlet",E+"-Bev"],["Lateral outlet A -> pipe","Bev-"+E],["Lateral outlet B -> KGV","Bev-KGV-Bev"]]
             .concat(wear ? [["Pipe -> wear piece (branch)",E+"-Bev"],["Wear piece -> KGV","Bev-KGV-Bev"]] : []),
    VALVE: [["Pipe -> valve",E+"-Bev"],["Valve -> pipe","Bev-"+E]]
  };
  const std = moc==="CI" ? D.std.CI : D.std.IS;
  if(!route.length) warn.push("No routing elements.");
  else if(route[0].kind!=="TEE") warn.push("Route should start with a TEE below the vessel(s).");
  let prev = null;
  route.forEach((e,i)=>{
    const n = i+1, s = sz(e.size);
    if(e.kind==="TEE"){
      addFit(moc==="CI" ? "TEE (YA type)" : "TEE", "", s);
      for(let v=0; v<Math.max(1,e.vessels||1); v++) addC(n,"TEE",s,"Vessel outlet "+(v+1)+" -> TEE","Bev-Bev");
      R.TEE.forEach(([l,j])=>addC(n,"TEE",s,l,j));
    } else if(e.kind==="PIPE"){
      const q = std>0 ? Math.ceil(e.length/std - 1e-9) : 0;
      addFit("Pipe", e.ori==="V"?"V":"H", s, q, e.length);
      if(prev==="PIPE") addC(n,"PIPE",s,"Pipe -> pipe",E+"-"+E);
      if(moc==="IS" && D.ej>0){
        const k = Math.floor(e.length/D.ej);
        if(k){ addFit("Expansion joint","",s,k);
          for(let x=0;x<k;x++) addC(n,"EXPANSION JOINT",s,"Pipe -> expansion joint -> pipe",E+"-Bev / Bev-"+E); }
      }
      if(!e.size) warn.push("Element "+n+": pipe size missing.");
    } else if(e.kind==="DIRCHANGE"){
      addFit("Elbow 45 deg","",s,2); if(wear) addFit("Wear piece (Durite)","",s,1);
      R.DIRCHANGE.forEach(([l,j])=>addC(n,"DIRECTION CHANGE",s,l,j));
    } else if(e.kind==="EXPANDER"){
      addFit("Expander","",sz(e.size)+" x "+sz(e.size_to));
      if(e.size_to && e.size && e.size_to<=e.size) warn.push("Element "+n+": expander outlet size not larger than inlet.");
      R.EXPANDER.forEach(([l,j])=>addC(n,"EXPANDER",s,l,j));
    } else if(e.kind==="LATERAL"){
      addFit("Lateral","",sz(e.size)+" x "+sz(e.size_to));
      addFit("KGV (knife gate valve)","",sz(e.size_to||e.size));
      if(wear) addFit("Wear piece (Durite)","",sz(e.size_to||e.size));
      R.LATERAL.forEach(([l,j])=>addC(n,"LATERAL",s,l,j));
    } else if(e.kind==="VALVE"){
      addFit("Valve","",s); R.VALVE.forEach(([l,j])=>addC(n,"VALVE",s,l,j));
    }
    prev = e.kind;
  });
  const fittings = [...fit.values()].map(f=>({...f, length: Math.round(f.length*100)/100}));
  const cm = new Map();
  detail.forEach(d=>{ const k=d.joint+"|"+d.size; const c=cm.get(k)||{joint:d.joint,size:d.size,qty:0}; c.qty++; cm.set(k,c); });
  return {fittings, conn:[...cm.values()], detail, warn};
}
function cur(){ return bom(D.route, st.moc, st.wear); }


function kpis(){
  const s = cur();
  const run = D.route.filter(e=>e.kind==="PIPE").reduce((a,e)=>a+e.length,0);
  const pipes = s.fittings.filter(f=>f.item==="Pipe").reduce((a,f)=>a+f.qty,0);
  const fits = s.fittings.filter(f=>f.item!=="Pipe").reduce((a,f)=>a+f.qty,0);
  const joints = s.conn.reduce((a,c)=>a+c.qty,0);
  const items = [[fmt(run)+" m","Pipe run"],[pipes,"Pipe lengths ("+D.std[st.moc]+" m each)"],[fits,"Fittings, excluding pipe"],[joints,"Joints"]];
  $("kpis").innerHTML = items.map(([v,l])=>`<div><div class="v num">${v}</div><div class="l">${l}</div></div>`).join("");
}

function route(){
  const svg = $("route"); let x=70, y=235, h="E", out="", pts=[], nodes=[];
  const els = D.route; const GAP = 38;
  const sumH = els.filter(e=>e.kind==="PIPE"&&e.ori!=="V").reduce((a,e)=>a+e.length,0);
  const sumV = els.filter(e=>e.kind==="PIPE"&&e.ori==="V").reduce((a,e)=>a+e.length,0);
  const PX = Math.max(2, Math.min(20, 520/Math.max(sumH,1), 110/Math.max(sumV,1)));
  const adv = (d)=>{ if(h==="E") x+=d; else if(h==="N") y-=d; };
  const sw = s => s>=350 ? 7 : 5;
  // vessels above the TEE
  const first = els[0];
  const segs = []; // {x1,y1,x2,y2,w}
  els.forEach((e,i)=>{
    const nx = els[i+1];
    if(e.kind==="TEE"){
      nodes.push({e,x,y}); adv(GAP);
    } else if(e.kind==="PIPE"){
      h = e.ori==="V" ? "N" : "E";
      const x1=x,y1=y; adv(e.length*PX);
      segs.push({x1,y1,x2:x,y2:y,w:sw(e.size),e});
    } else if(e.kind==="DIRCHANGE"){
      nodes.push({e,x,y});
      if(nx && nx.kind==="PIPE") h = nx.ori==="V" ? "N" : "E";
      adv(GAP*.6);
    } else if(e.kind==="EXPANDER"){
      const x1=x; nodes.push({e,x:x+GAP/2,y}); adv(GAP);
    } else if(e.kind==="LATERAL"){
      nodes.push({e,x,y}); 
    } else { nodes.push({e,x,y}); adv(GAP); }
  });
  // pipe path: draw trunk through all points in order
  let trunk = `M${nodes[0].x} ${nodes[0].y}`;
  let path = [];
  let px=nodes[0].x, py=nodes[0].y; path.push([px,py]);
  // rebuild path by replaying movement
  x=70;y=235;h="E";
  els.forEach((e,i)=>{
    const nx=els[i+1];
    if(e.kind==="PIPE"){ h=e.ori==="V"?"N":"E"; adv(e.length*PX); path.push([x,y]); }
    else if(e.kind==="DIRCHANGE"){ if(nx&&nx.kind==="PIPE") h=nx.ori==="V"?"N":"E"; adv(GAP*.6); path.push([x,y]); }
    else if(e.kind==="TEE"||e.kind==="EXPANDER"||e.kind==="VALVE"){ adv(GAP); path.push([x,y]); }
  });
  // trunk drawn per segment with width by size
  let cx=70, cy=235, w=5; x=70;y=235;h="E";
  const lines=[];
  els.forEach((e,i)=>{
    const nx=els[i+1]; const x1=x,y1=y;
    if(e.kind==="PIPE"){ h=e.ori==="V"?"N":"E"; adv(e.length*PX); w=sw(e.size); }
    else if(e.kind==="DIRCHANGE"){ if(nx&&nx.kind==="PIPE") h=nx.ori==="V"?"N":"E"; adv(GAP*.6); }
    else if(e.kind==="TEE"||e.kind==="EXPANDER"||e.kind==="VALVE"){ adv(GAP); if(e.kind==="EXPANDER") w=sw(e.size_to); }
    else if(e.kind==="LATERAL"){ return; }
    lines.push(`<line x1="${x1}" y1="${y1}" x2="${x}" y2="${y}" stroke="var(--pipe)" stroke-width="${w}" stroke-linecap="butt"/>`);
  });
  out += lines.join("");
  // vessels over TEE
  const t = nodes[0]; const nv = first.vessels||1;
  for(let k=0;k<nv;k++){
    const vx = t.x - 24 + k*48 - (nv>1?0:-24);
    out += `<rect x="${vx-18}" y="${t.y-95}" width="36" height="50" rx="3" fill="none" stroke="var(--muted)" stroke-width="1.5"/>`
        +  `<line x1="${vx}" y1="${t.y-45}" x2="${vx}" y2="${t.y}" stroke="var(--pipe)" stroke-width="3"/>`;
  }
  out += `<text class="lbl2" x="${t.x-40}" y="${t.y-102}">${nv} vessel${nv>1?"s":""}</text>`;
  // nodes
  nodes.forEach(n=>{
    const e=n.e, sel = st.sel===e.seq;
    let sym="";
    if(e.kind==="TEE") sym=`<rect x="${n.x-9}" y="${n.y-9}" width="18" height="18" fill="var(--bev)"/>`;
    if(e.kind==="DIRCHANGE"){
      sym=`<circle cx="${n.x-6}" cy="${n.y}" r="7" fill="var(--nuv)"/><circle cx="${n.x+6}" cy="${n.y}" r="7" fill="var(--nuv)"/>`;
      if(st.wear) sym+=`<rect x="${n.x-26}" y="${n.y-5}" width="8" height="10" fill="var(--steel)"/><rect x="${n.x+18}" y="${n.y-5}" width="8" height="10" fill="var(--steel)"/>`;
    }
    if(e.kind==="EXPANDER") sym=`<polygon points="${n.x-12},${n.y-6} ${n.x+12},${n.y-11} ${n.x+12},${n.y+11} ${n.x-12},${n.y+6}" fill="var(--bev)"/>`;
    if(e.kind==="LATERAL"){
      const bx=n.x+60, by=n.y+48;
      sym=`<line x1="${n.x}" y1="${n.y}" x2="${n.x+46}" y2="${n.y}" stroke="var(--pipe)" stroke-width="6"/>`
         +`<line x1="${n.x}" y1="${n.y}" x2="${bx}" y2="${by}" stroke="var(--pipe)" stroke-width="5"/>`
         +`<circle cx="${n.x}" cy="${n.y}" r="8" fill="var(--bev)"/>`
         +`<rect x="${bx-8}" y="${by-8}" width="16" height="16" fill="var(--kgv)"/>`
         +`<text class="lbl2" x="${n.x+52}" y="${n.y+4}">A</text><text class="lbl2" x="${bx+12}" y="${by-8}">B + KGV</text>`;
    }
    const lab = e.kind==="PIPE" ? "" : `${NAME[e.kind]}`;
    const sz = e.size_to ? `${e.size}×${e.size_to}` : `${e.size}`;
    out += `<g class="node${sel?" sel":""}" tabindex="0" role="button" data-seq="${e.seq}" aria-label="${NAME[e.kind]} ${e.seq}">
      <rect class="halo" x="${n.x-34}" y="${n.y-32}" width="68" height="64" rx="6"/>${sym}
      <text class="lbl" x="${n.x}" y="${n.y+(e.kind==="LATERAL"?-16:32)}" text-anchor="middle">${e.seq}. ${lab}</text>
      <text class="lbl2" x="${n.x}" y="${n.y+(e.kind==="LATERAL"?-4:45)}" text-anchor="middle">${sz} mm</text></g>`;
  });
  // pipe segment labels
  x=70;y=235;h="E";
  els.forEach((e,i)=>{
    const nx=els[i+1]; const x1=x,y1=y;
    if(e.kind==="PIPE"){ h=e.ori==="V"?"N":"E"; adv(e.length*PX);
      const mx=(x1+x)/2,my=(y1+y)/2;
      out+= h==="N" ? `<text class="lbl2" x="${mx+12}" y="${my+4}">${e.length} m riser</text>`
                    : `<text class="lbl2" x="${mx}" y="${my-12}" text-anchor="middle">${e.length} m</text>`; }
    else if(e.kind==="DIRCHANGE"){ if(nx&&nx.kind==="PIPE") h=nx.ori==="V"?"N":"E"; adv(GAP*.6); }
    else if(e.kind==="TEE"||e.kind==="EXPANDER"||e.kind==="VALVE"){ adv(GAP); }
  });
  svg.innerHTML = out;
  svg.querySelectorAll(".node").forEach(g=>{
    const go=()=>pick(+g.dataset.seq);
    g.addEventListener("click",go);
    g.addEventListener("keydown",ev=>{ if(ev.key==="Enter"||ev.key===" "){ev.preventDefault();go();} });
  });
}

function fits(){
  const s=cur(), mx=Math.max(...s.fittings.map(f=>f.qty),1);
  $("fSub").textContent = D.moc[st.moc];
  $("fit").innerHTML = `<tr><th>Item</th><th>Size NB</th><th class="r">Qty</th><th>Length</th></tr>` +
   s.fittings.map(f=>{
    const nm = f.item==="Pipe" ? `Pipe (${f.ori==="V"?"riser":"horizontal"})` : f.item;
    return `<tr><td>${nm}</td><td class="num">${f.size}</td>
      <td class="r"><div class="qbar" style="justify-content:flex-end"><i style="width:${Math.round(f.qty/mx*60)}px"></i><span class="num">${f.qty}</span></div></td>
      <td class="num">${f.length?fmt(f.length)+" m":"–"}</td></tr>`;
  }).join("");
}

function joints(){
  const s=cur(), mx=Math.max(...s.conn.map(c=>c.qty),1);
  $("jSub").textContent = s.conn.reduce((a,c)=>a+c.qty,0)+" joints";
  $("joints").innerHTML = s.conn.map(c=>{
    const ends = c.joint.split(/[-\/ ]+/).filter(Boolean);
    const n=ends.length, stops = ends.map((p,i)=>`${COL[p]||"var(--muted)"} ${i*100/n}% ${(i+1)*100/n}%`).join(",");
    return `<div class="jr"><div>${c.joint}<div class="s">${c.size} mm</div></div>
      <div class="bar" style="width:${Math.max(8,c.qty/mx*100)}%;background:linear-gradient(90deg,${stops})"></div>
      <div class="num" style="text-align:right">${c.qty}</div></div>`;
  }).join("");
}

function detail(){
  const s=cur(); let rows=s.detail;
  if(st.sel!==null) rows=rows.filter(d=>d.seq===st.sel);
  $("clr").hidden = st.sel===null;
  $("dSub").textContent = st.sel===null ? `${rows.length} joints, all elements` : `${rows.length} joints, element ${st.sel}`;
  const pill = j=>j.split(/[-\/ ]+/).filter(Boolean).map(p=>`<span class="pill" style="background:${COL[p]||"var(--muted)"};${p==="Nuv"?"color:#14283a":""}">${p}</span>`).join("");
  $("det").innerHTML = `<tr><th>#</th><th>Element</th><th>Size</th><th>Location</th><th>Joint</th></tr>` +
    rows.map(d=>`<tr><td class="num">${d.seq}</td><td>${d.el.charAt(0)+d.el.slice(1).toLowerCase()}</td><td class="num">${d.size}</td><td>${d.loc}</td><td>${pill(d.joint)}</td></tr>`).join("");
}

function pick(seq){ st.sel = st.sel===seq ? null : seq; route(); detail(); }

function renum(){ D.route.forEach((e,i)=>e.seq=i+1); }
function editor(){
  $("rows").innerHTML = D.route.map((e,i)=>`<tr data-i="${i}"><td class="num">${i+1}</td>
    <td><select data-f="kind">${KINDS.map(k=>`<option${k===e.kind?" selected":""}>${k}</option>`).join("")}</select></td>
    <td><input type="number" min="0" step="any" data-f="size" value="${e.size||""}"></td>
    <td><input type="number" min="0" step="any" data-f="size_to" value="${e.size_to||""}"></td>
    <td><input type="number" min="0" step="any" data-f="length" value="${e.length||""}"></td>
    <td><select data-f="ori"><option${e.ori!=="V"?" selected":""}>H</option><option${e.ori==="V"?" selected":""}>V</option></select></td>
    <td><input type="number" min="1" step="1" data-f="vessels" value="${e.kind==="TEE"?(e.vessels||1):""}"></td>
    <td><input type="text" data-f="note" value="${esc(e.note)}"></td>
    <td><button class="linkbtn" data-del="${i}">Remove</button></td></tr>`).join("");
}
$("rows").addEventListener("change", ev=>{
  const tr = ev.target.closest("tr"); if(!tr) return;
  const e = D.route[+tr.dataset.i], f = ev.target.dataset.f; if(!e||!f) return;
  const v = ev.target.value;
  if(f==="kind"||f==="ori"||f==="note") e[f]=v;
  else if(f==="vessels") e[f]=Math.max(1,parseInt(v)||1);
  else e[f]=parseFloat(v)||0;
  st.sel=null; renum(); if(f==="kind") editor(); all();
});
$("rows").addEventListener("click", ev=>{
  const b = ev.target.closest("[data-del]"); if(!b) return;
  D.route.splice(+b.dataset.del,1); st.sel=null; renum(); editor(); all();
});
$("bAdd").onclick=()=>{
  const last = D.route[D.route.length-1];
  D.route.push({seq:0,kind:"PIPE",size:last?last.size:300,size_to:0,length:0,ori:"H",vessels:1,note:""});
  renum(); editor(); all();
};
$("bReset").onclick=()=>{ D.route = JSON.parse(JSON.stringify(SAMPLE)); st.sel=null; renum(); editor(); all(); };

function parseCSV(text){
  const rows=[]; let row=[], cell="", q=false;
  for(let i=0;i<text.length;i++){
    const c=text[i];
    if(q){ if(c==='"'){ if(text[i+1]==='"'){cell+='"';i++;} else q=false; } else cell+=c; }
    else if(c==='"') q=true;
    else if(c===","||c===";"||c==="\t"){ row.push(cell); cell=""; }
    else if(c==="\n"||c==="\r"){ if(c==="\r"&&text[i+1]==="\n") i++; row.push(cell); rows.push(row); row=[]; cell=""; }
    else cell+=c;
  }
  if(cell!==""||row.length){ row.push(cell); rows.push(row); }
  return rows.filter(r=>r.some(x=>x.trim()!==""));
}
function loadCSV(text){
  const rows = parseCSV(text.replace(/^\uFEFF/,"")); if(rows.length<2) throw new Error("No data rows found");
  const head = rows[0].map(h=>h.trim().toLowerCase().replace(/\s+/g,"_"));
  const col = (...n)=>{ for(const k of n){ const i=head.indexOf(k); if(i>=0) return i; } return -1; };
  const ci = {kind:col("kind","type","item"), size:col("size","nb","dn"), to:col("size_to","to_size"),
              len:col("length_m","length"), ori:col("orientation","orient"), ves:col("vessels"), note:col("note","notes")};
  if(ci.kind<0) throw new Error("Need a column named kind, type or item");
  const out=[];
  rows.slice(1).forEach(r=>{
    const raw=(r[ci.kind]||"").toUpperCase().trim(); const hit=KW.find(([w])=>raw.includes(w)); if(!hit) return;
    const g=i=>i>=0?(r[i]||"").trim():"";
    out.push({seq:0,kind:hit[1],size:parseFloat(g(ci.size))||0,size_to:parseFloat(g(ci.to))||0,length:parseFloat(g(ci.len))||0,
      ori:g(ci.ori).toUpperCase().startsWith("V")?"V":"H",vessels:Math.max(1,parseInt(g(ci.ves))||1),note:g(ci.note)});
  });
  if(!out.length) throw new Error("No recognisable elements (TEE, PIPE, DIRCHANGE, EXPANDER, LATERAL, VALVE)");
  D.route=out; st.sel=null; renum(); editor(); all();
}
$("bLoad").onclick=()=>$("csvIn").click();
$("csvIn").onchange=ev=>{
  const f=ev.target.files[0]; if(!f) return;
  const rd=new FileReader();
  rd.onload=()=>{ try{ loadCSV(String(rd.result)); }catch(x){ alert("Could not read CSV: "+x.message); } ev.target.value=""; };
  rd.readAsText(f);
};

$("bDl").onclick=()=>{
  const s=cur(), q=v=>'"'+String(v).replace(/"/g,'""')+'"';
  let c="Item,Orient,Size NB,Qty,Length m\n"+s.fittings.map(f=>[f.item,f.ori,f.size,f.qty,f.length].map(q).join(",")).join("\n");
  c+="\n\nJoint,Size NB,Qty\n"+s.conn.map(x=>[x.joint,x.size,x.qty].map(q).join(",")).join("\n");
  c+="\n\nSeq,Element,Size,Location,Joint\n"+s.detail.map(d=>[d.seq,d.el,d.size,d.loc,d.joint].map(q).join(",")).join("\n");
  const a=document.createElement("a"); a.href=URL.createObjectURL(new Blob([c],{type:"text/csv"}));
  a.download=(D.name||"piping")+"_BOM_"+st.moc+".csv"; document.body.appendChild(a); a.click(); a.remove();
};

function settings(){
  $("sName").value=D.name||""; $("sCI").value=D.std.CI; $("sIS").value=D.std.IS; $("sEJ").value=D.ej||0;
}
$("sName").onchange=e=>{D.name=e.target.value; all();};
$("sCI").onchange=e=>{D.std.CI=parseFloat(e.target.value)||0; all();};
$("sIS").onchange=e=>{D.std.IS=parseFloat(e.target.value)||0; all();};
$("sEJ").onchange=e=>{D.ej=parseFloat(e.target.value)||0; all();};

function foot(){
  $("ft").textContent = "Standard pipe length: CI "+D.std.CI+" m, IS "+D.std.IS+" m. Expansion joint spacing (IS): "+(D.ej>0 ? D.ej+" m" : "not set")+". Works offline in any browser; nothing is uploaded.";
}
function warns(){
  const w=cur().warn; $("warn").hidden=!w.length; $("warn").textContent=w.join("  ");
}
function all(){ renum(); $("pn").textContent=D.name; $("mocTxt").textContent=D.moc[st.moc]; kpis(); route(); fits(); joints(); detail(); warns(); foot(); }

$("dt").textContent = D.date;
$("bCI").onclick=()=>{st.moc="CI";$("bCI").setAttribute("aria-pressed","true");$("bIS").setAttribute("aria-pressed","false");all();};
$("bIS").onclick=()=>{st.moc="IS";$("bIS").setAttribute("aria-pressed","true");$("bCI").setAttribute("aria-pressed","false");all();};
$("wear").onchange=e=>{st.wear=e.target.checked;all();};
$("clr").onclick=()=>{st.sel=null;route();detail();};
$("wear").checked = D.wear!==false; st.wear = $("wear").checked;
settings(); editor(); all();
</script>
</body>
</html>
"""


def _scenario(p, moc, wear):
    q = replace(p, moc=moc, wear_piece=wear)
    f, d, s, w = generate_bom(q)
    fit = []
    for item, size, _m, qty, ln in f:
        mo = re.search(r"\((H|V)\)$", item)
        if item.startswith("Pipe"):
            item, ori = "Pipe", (mo.group(1) if mo else "H")
        else:
            ori = ""
        fit.append(dict(item=item, ori=ori, size=size, qty=qty, length=ln))
    return dict(fittings=fit,
                conn=[dict(joint=j, size=sz, qty=n) for j, sz, n in s],
                detail=[dict(seq=a, el=b, size=c, loc=l, joint=j) for a, b, c, l, j in d],
                warnings=w)


def build_data(p):
    p = expand_branches(p)
    sc = {f"{m}_{'W' if w else 'N'}": _scenario(p, m, w) for m in ("CI", "IS") for w in (True, False)}
    route = [dict(seq=i, kind=e.kind, size=e.size, size_to=e.size_to, length=e.length_m,
                  ori=e.orientation, vessels=e.vessels, note=e.note)
             for i, e in enumerate(p.elements, 1)]
    return dict(name=p.name, route=route, scen=sc,
                std=dict(CI=p.std_len_ci, IS=p.std_len_is), ej=p.exp_joint_spacing,
                moc=MOC_TEXT, date=datetime.date.today().strftime("%d %b %Y"))


def export_dashboard(p, path):
    d = build_data(p);
    d.pop("scen")  # dashboard recalculates in the browser
    d["wear"] = p.wear_piece
    data = json.dumps(d).replace("</", "<\\/")
    with open(path, "w", encoding="utf-8") as f:
        f.write(DASH_TEMPLATE.replace("/*DATA*/null", data).replace(
            "<title>Piping BOM dashboard</title>", f"<title>Piping BOM - {p.name}</title>"))
    return []


def export_xlsx(p, path, extra=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    data = build_data(p);
    route = data["route"];
    W = "W" if p.wear_piece else "N"
    F = "Arial";
    BLK = Font(name=F);
    BOLD = Font(name=F, bold=True);
    BLUE = Font(name=F, color="0000FF")
    GREEN = Font(name=F, color="008000");
    ITAL = Font(name=F, italic=True)
    HF = Font(name=F, bold=True, color="FFFFFF");
    HFILL = PatternFill("solid", fgColor="1F3A4D")
    TOT = PatternFill("solid", fgColor="E8EEF2")

    def head(ws, row, cols):
        for c, t in enumerate(cols, 1):
            x = ws.cell(row, c, t);
            x.font = HF;
            x.fill = HFILL
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def widths(ws, d):
        for k, v in d.items():
            ws.column_dimensions[k].width = v

    wb = Workbook();
    sm = wb.active;
    sm.title = "Summary"
    if p.ej_mode == "THERMAL":
        xs = wb.create_sheet("Expansion joints")
        n_t = len(EJ_TABLE);
        t_last = n_t + 1
        xs["A1"], xs["A2"], xs["A3"] = "No joint below (mm)", "Short stroke up to (mm)", "Long stroke up to (mm)"
        xs["B1"], xs["B2"], xs["B3"] = p.ej_trigger_mm, p.ej_ss_max_mm, p.ej_ls_max_mm
        xs["A4"] = "Short = 2.5 in stroke, Long = 4.5 in stroke. Blue cells are inputs. Table lookup: " + (
            "next higher row" if p.ej_lookup == "NEXT" else "interpolated")
        for c_ in ("A1", "A2", "A3"):
            xs[c_].font = BOLD
        for c_ in ("B1", "B2", "B3"):
            xs[c_].font = BLUE
        xs["A4"].font = ITAL
        head(xs, 6,
             ["Run", "Size NB (mm)", "Location", "Material", "Temp (F)", "Run (ft)", "Table row", "Ex/100 ft (mm)",
              "Total Ex (mm)", "Full long joints", "Remainder (mm)", "Short qty (2.5 in)", "Long qty (4.5 in)"])
        for j, h in enumerate(["Temp (F)", "Steel mm/100 ft", "NUV mm/100 ft"], 15):
            c_ = xs.cell(6, j, h);
            c_.font = BOLD
        for k, (tf, st_, nu_) in enumerate(EJ_TABLE, 7):
            xs.cell(k, 15, tf).font = BLK;
            xs.cell(k, 16, st_).font = BLK;
            xs.cell(k, 17, nu_).font = BLK
        T0, T1 = 7, 6 + n_t
        TR, SR, NR = f"$O${T0}:$O${T1}", f"$P${T0}:$P${T1}", f"$Q${T0}:$Q${T1}"
        ejr = ej_rows(p)
        for k, r in enumerate(ejr, 7):
            xs.cell(k, 1, r["run"]).font = BLK;
            xs.cell(k, 2, r["size"]).font = BLUE
            xs.cell(k, 3, r["location"]).font = BLUE;
            xs.cell(k, 4, r["material"]).font = BLUE
            xs.cell(k, 5, r["temp_f"]).font = BLUE;
            xs.cell(k, 6, round(r["length_ft"], 3)).font = BLUE
            if p.ej_lookup == "NEXT":
                kk = (
                    f'=MIN({n_t},IFERROR(MATCH(E{k},{TR},1),1)+IF(AND(E{k}>=70,IFERROR(INDEX({TR},MATCH(E{k},{TR},1)),-999)<E{k}),1,0))')
                xs.cell(k, 7, kk).font = BLK
                xs.cell(k, 8, f'=ABS(IF(D{k}="Steel",INDEX({SR},G{k}),INDEX({NR},G{k})))').font = BLK
            else:
                xs.cell(k, 7, f'=MIN({n_t - 1},IFERROR(MATCH(MAX(-20,MIN(800,E{k})),{TR},1),1))').font = BLK
                tt = f'MAX(-20,MIN(800,E{k}))'
                xs.cell(k, 8, (
                    f'=ABS(IF(D{k}="Steel",INDEX({SR},G{k})+(INDEX({SR},G{k}+1)-INDEX({SR},G{k}))*({tt}-INDEX({TR},G{k}))/(INDEX({TR},G{k}+1)-INDEX({TR},G{k})),'
                    f'INDEX({NR},G{k})+(INDEX({NR},G{k}+1)-INDEX({NR},G{k}))*({tt}-INDEX({TR},G{k}))/(INDEX({TR},G{k}+1)-INDEX({TR},G{k}))))')).font = BLK
            xs.cell(k, 9, f"=H{k}*F{k}/100").font = BLK
            xs.cell(k, 10, f"=IF(I{k}<$B$1,0,MAX(0,ROUNDUP(I{k}/$B$3,0)-1))").font = BLK
            xs.cell(k, 11, f"=I{k}-J{k}*$B$3").font = BLK
            xs.cell(k, 12, f"=IF(I{k}<$B$1,0,IF(AND(J{k}>0,K{k}<$B$1),0,IF(K{k}<=$B$2,1,0)))").font = BLK
            xs.cell(k, 13, f"=J{k}+IF(I{k}<$B$1,0,IF(AND(J{k}>0,K{k}<$B$1),0,IF(K{k}<=$B$2,0,1)))").font = BLK
            for cc in (8, 9, 11):
                xs.cell(k, cc).number_format = "#,##0.00"
        e_last = 6 + len(ejr);
        tr_ = e_last + 1
        xs.cell(tr_, 1, "Total").font = BOLD
        for cc, col_ in ((6, "F"), (9, "I"), (12, "L"), (13, "M")):
            xs.cell(tr_, cc, f"=SUM({col_}7:{col_}{max(e_last, 7)})").font = BOLD
        for c_ in xs[tr_]:
            c_.fill = TOT
        widths(xs, {"A": 22, "B": 13, "C": 11, "D": 10, "E": 9, "F": 10, "G": 10, "H": 14, "I": 13, "J": 14, "K": 15,
                    "L": 16, "M": 16, "O": 10, "P": 16, "Q": 16})
    if (extra or {}).get("bom"):
        bs = wb.create_sheet("BOM", 0);
        wb.active = 0
        head(bs, 1, BOM_COLS)
        for r, row in enumerate(extra["bom"], 2):
            for c, v in enumerate(row, 1):
                x = bs.cell(r, c, v);
                x.font = BLK
                x.alignment = Alignment(horizontal="left" if c == 4 else "center")
            bs.cell(r, 3).number_format = "#,##0"
        widths(bs, {"A": 22, "B": 22, "C": 12, "D": 62})
        bs.freeze_panes = "A2"
    if (extra or {}).get("lengths"):
        ls_ = wb.create_sheet("Pipe length", 1)
        head(ls_, 1, ["Part", "Number", "Each (m)", "Total (m)"])
        n_ = len(extra["lengths"])
        for r, (lbl_, cnt, each, tot) in enumerate(extra["lengths"][:-1], 2):
            ls_.cell(r, 1, lbl_).font = BLK;
            ls_.cell(r, 2, cnt).font = BLUE;
            ls_.cell(r, 3, each).font = BLUE
            ls_.cell(r, 4, f"=B{r}*C{r}").font = BLK
            ls_.cell(r, 3).number_format = ls_.cell(r, 4).number_format = "#,##0.00"
        ls_.cell(n_ + 1, 1, "TOTAL").font = BOLD
        ls_.cell(n_ + 1, 4, f"=SUM(D2:D{n_})").font = BOLD
        ls_.cell(n_ + 1, 4).number_format = "#,##0.00"
        widths(ls_, {"A": 30, "B": 10, "C": 12, "D": 14})
    asm = wb.create_sheet("Assumptions");
    rt = wb.create_sheet("Routing")

    asm["A1"] = "Assumptions (blue = input, change to recalculate)";
    asm["A1"].font = Font(name=F, bold=True, size=12)
    head(asm, 2, ["Parameter", "Value", "Source / note"])
    for i, (a, b, c) in enumerate([
        ("CI pipe standard length (m)", p.std_len_ci, "Set to supplier length (IS 1536 Class D)"),
        ("Steel pipe standard length (m)", p.std_len_is, f"Set to supplier length ({MOC_TEXT['IS']})"),
        ("Expansion joint min. spacing, steel pipe (m)", p.exp_joint_spacing, "0 = not used (minimum-spacing method)"),
        ("DEPAC: expansion joint spacing, CI pipe (m)", p.exp_joint_spacing_ci,
         "0 = not used (distance to be provided)"),
        ("Wear piece (Durite) included", "Yes" if p.wear_piece else "No",
         "Joint counts assume this setting"),
        ("Wear piece after every 90 deg bend", "Yes" if (p.wear_piece and p.wear_bend) else "No",
         "One wear piece after two 45 deg elbows"),
        ("System", SYSTEMS.get(p.system, p.system), "Pressure system or DEPAC"),
        ("Expansion joint method", "From temperature" if p.ej_mode == "THERMAL" else "Minimum spacing",
         "See the Expansion joints sheet" if p.ej_mode == "THERMAL" else "Spacing above"),
        ("Operating temperature (F)", p.temp_f, "Default for every run (THERMAL method)")], 3):
        asm.cell(i, 1, a).font = BLK;
        asm.cell(i, 2, b).font = BLUE;
        asm.cell(i, 3, c).font = BLK
    widths(asm, {"A": 44, "B": 12, "C": 52})

    head(rt, 1, ["Seq", "Kind", "Size NB (mm)", "Size to (mm)", "Length (m)", "Orient", "Vessels",
                 "CI pipe lengths", "Steel pipe lengths", "Steel exp. joints", "Note"])
    for r, e in enumerate(route, 2):
        vals = [e["seq"], e["kind"], e["size"], e["size_to"] or None, e["length"] or None, e["ori"],
                e["vessels"] if e["kind"] == "TEE" else None]
        for c, v in enumerate(vals, 1):
            rt.cell(r, c, v).font = BLUE if c in (3, 4, 5, 7) else BLK
        rt.cell(r, 8, f'=IF(AND(B{r}="PIPE",Assumptions!$B$3>0),ROUNDUP(E{r}/Assumptions!$B$3,0),0)').font = BLK
        rt.cell(r, 9, f'=IF(AND(B{r}="PIPE",Assumptions!$B$4>0),ROUNDUP(E{r}/Assumptions!$B$4,0),0)').font = BLK
        rt.cell(r, 10, f'=IF(AND(B{r}="PIPE",Assumptions!$B$5>0),INT(E{r}/Assumptions!$B$5),0)').font = BLK
        rt.cell(r, 11, e["note"]).font = BLK
    RN = max(len(route) + 1, 2)
    rt.cell(RN + 1, 1, "Total").font = BOLD
    for col in "EHIJ":
        c = rt[f"{col}{RN + 1}"];
        c.value = f"=SUM({col}2:{col}{RN})";
        c.font = BOLD
    for c in rt[RN + 1]:
        c.fill = TOT
    widths(rt, {"A": 6, "B": 14, "C": 13, "D": 13, "E": 11, "F": 8, "G": 9, "H": 15, "I": 15, "J": 14, "K": 28})

    refs = {}
    for moc in ("CI", "IS"):
        sc = data["scen"][f"{moc}_{W}"]
        ws = wb.create_sheet(f"{MOC_LABEL[moc]} Fittings")
        head(ws, 1, ["Item", "Orient", "Size NB (mm)", "Qty", "Total length (m)", "MOC / note"])
        r = 2
        for f in sc["fittings"]:
            ws.cell(r, 1, f["item"]).font = BLK;
            ws.cell(r, 2, f["ori"] or None).font = BLK
            sz = f["size"]
            ws.cell(r, 3, _xl_size(sz)).font = BLK
            if f["item"] == "Pipe":
                col = "H" if moc == "CI" else "I"
                crit = (f'Routing!$B$2:$B${RN},"PIPE",Routing!$C$2:$C${RN},C{r},Routing!$F$2:$F${RN},B{r}')
                ws.cell(r, 4, f'=SUMIFS(Routing!${col}$2:${col}${RN},{crit})').font = BLK
                ws.cell(r, 5, f'=SUMIFS(Routing!$E$2:$E${RN},{crit})').font = BLK
                ws.cell(r, 6, MOC_TEXT[moc]).font = BLK
            elif f["item"] == "Expansion joint":
                ws.cell(r, 4, f'=SUMIFS(Routing!$J$2:$J${RN},Routing!$C$2:$C${RN},C{r})').font = BLK
                ws.cell(r, 6, "INT(pipe length / min. spacing)").font = BLK
            else:
                ws.cell(r, 4, f["qty"]).font = BLK
                if "Wear" in f["item"]:
                    ws.cell(r, 6, "Durite, optional").font = BLK
            r += 1
        last = max(r - 1, 2)
        for k, (lab, fm, colx) in enumerate([
            ("Total fittings (excl. pipe)", f'=SUMIF(A2:A{last},"<>Pipe",D2:D{last})', 4),
            ("Total pipe lengths (nos.)", f'=SUMIF(A2:A{last},"Pipe",D2:D{last})', 4),
            ("Total pipe run (m)", f'=SUMIF(A2:A{last},"Pipe",E2:E{last})', 5)], 0):
            ws.cell(r + k, 1, lab).font = BOLD;
            ws.cell(r + k, colx, fm).font = BOLD
            for c in ws[r + k]:
                c.fill = TOT
        refs[moc] = dict(fit=f"'{MOC_LABEL[moc]} Fittings'!D{r}", pipes=f"'{MOC_LABEL[moc]} Fittings'!D{r + 1}",
                         run=f"'{MOC_LABEL[moc]} Fittings'!E{r + 2}")
        widths(ws, {"A": 30, "B": 9, "C": 14, "D": 9, "E": 16, "F": 40})

        wc = wb.create_sheet(f"{MOC_LABEL[moc]} Connections")
        head(wc, 1, ["Joint type", "Size NB (mm)", "Qty"])
        for i, c in enumerate(sc["conn"], 2):
            wc.cell(i, 1, c["joint"]).font = BLK;
            wc.cell(i, 2, _xl_size(c["size"])).font = BLK
            wc.cell(i, 3, c["qty"]).font = BLK
        n = len(sc["conn"]) + 1
        wc.cell(n + 2, 1, "Total joints").font = BOLD;
        wc.cell(n + 2, 3, f"=SUM(C2:C{max(n, 2)})").font = BOLD
        for c in wc[n + 2]:
            c.fill = TOT
        wc.cell(n + 4, 1, "Joint counts come from the pbom.py rules; re-run the tool if routing changes.").font = ITAL
        widths(wc, {"A": 26, "B": 14, "C": 8})
        refs[moc]["joints"] = f"'{MOC_LABEL[moc]} Connections'!C{n + 2}"

    wd = wb.create_sheet("Connection detail")
    head(wd, 1, ["MOC", "Seq", "Element", "Size NB", "Location", "Joint type"])
    r = 2
    for moc in ("CI", "IS"):
        for d in data["scen"][f"{moc}_{W}"]["detail"]:
            for c, v in enumerate([MOC_LABEL[moc], d["seq"], d["el"], _xl_size(d["size"]), d["loc"], d["joint"]], 1):
                wd.cell(r, c, v).font = BLK
            r += 1
    widths(wd, {"A": 7, "B": 6, "C": 20, "D": 9, "E": 40, "F": 22})

    extra = extra or {}
    if extra.get("counts") or extra.get("members"):
        we = wb.create_sheet("Extracted data")
        we["A1"] = "Extracted from the drawing" + (f": {extra['source']}" if extra.get("source") else "")
        we["A1"].font = Font(name=F, bold=True, size=12)
        head(we, 3, ["Item", "Labels in drawing text", "Found in geometry", "In BOM route"])
        r = 4
        for row in extra.get("counts", []):
            for c, v in enumerate(row, 1):
                we.cell(r, c, v).font = BLK
            r += 1
        r += 1
        head(we, r, ["Member", "Size NB", "Length (mm)", "Length (in)", "Orientation", "Source"]);
        r += 1
        first = r
        for m in extra.get("members", []):
            we.cell(r, 1, m[0]).font = BLK;
            we.cell(r, 2, m[1]).font = BLK
            we.cell(r, 3, m[2]).font = BLUE;
            we.cell(r, 4, f"=C{r}/25.4").font = BLK
            we.cell(r, 5, m[4]).font = BLK;
            we.cell(r, 6, m[5]).font = BLK
            r += 1
        if extra.get("members"):
            we.cell(r, 1, "Total pipe run").font = BOLD
            we.cell(r, 3, f"=SUM(C{first}:C{r - 1})").font = BOLD;
            we.cell(r, 4, f"=SUM(D{first}:D{r - 1})").font = BOLD
            we.cell(r, 5, "mm / in").font = BOLD
        widths(we, {"A": 34, "B": 22, "C": 20, "D": 16, "E": 14, "F": 30})
    sm["A1"] = f"Piping BOM - {p.name}";
    sm["A1"].font = Font(name=F, bold=True, size=14)
    sm["A2"] = f"Generated {data['date']}";
    sm["A2"].font = ITAL
    head(sm, 4, ["Metric", "CI pipe", f"{MOC_LABEL['IS']} pipe"])
    for i, (lab, key, fmt) in enumerate([("Total pipe run (m)", "run", "0.0"), ("Pipe lengths (nos.)", "pipes", "0"),
                                         ("Fittings excl. pipe (nos.)", "fit", "0"), ("Joints (nos.)", "joints", "0")],
                                        5):
        sm.cell(i, 1, lab).font = BLK
        for c, moc in ((2, "CI"), (3, "IS")):
            x = sm.cell(i, c, "=" + refs[moc][key]);
            x.font = GREEN;
            x.number_format = fmt
    sm.cell(10, 1, "CI").font = BLK;
    sm.cell(10, 2, MOC_TEXT["CI"]).font = BLK
    sm.cell(11, 1, MOC_LABEL["IS"]).font = BLK;
    sm.cell(11, 2, MOC_TEXT["IS"]).font = BLK
    widths(sm, {"A": 30, "B": 32, "C": 30})
    wb.save(path)
    return data["scen"][f"CI_{W}"]["warnings"]


def svg_to_drawing(svg, width_pt):
    """Convert the simple SVG diagrams made by this app into a reportlab Drawing (no extra libraries)."""
    import xml.etree.ElementTree as ET
    from reportlab.graphics.shapes import Drawing, Line, Rect, Circle, Polygon, String
    from reportlab.lib import colors
    root = ET.fromstring(svg)
    vb = [float(v) for v in root.get("viewBox").split()]
    k = width_pt / vb[2];
    H = vb[3] * k
    d = Drawing(width_pt, H)
    tag = lambda e: e.tag.split("}")[-1]

    def col(v, op=1.0):
        if not v or v == "none" or v.startswith("var("):
            return None
        c = colors.HexColor(v[:7]);
        c.alpha = op
        return c

    def apply(sh, e):
        op = float(e.get("opacity", 1));
        fo = float(e.get("fill-opacity", 1))
        f = col(e.get("fill"), fo * op) if tag(e) != "line" else None
        st = col(e.get("stroke"), op)
        sh.fillColor = f
        sh.strokeColor = st
        sh.strokeWidth = float(e.get("stroke-width", 1)) * k if st else 0
        return sh

    d.add(Rect(0, 0, width_pt, H, fillColor=colors.HexColor("#FBFCFC"), strokeColor=colors.HexColor("#B8C4CC")))
    Y = lambda y: H - float(y) * k
    for e in root.iter():
        t = tag(e)
        if t == "line":
            sh = Line(float(e.get("x1")) * k, Y(e.get("y1")), float(e.get("x2")) * k, Y(e.get("y2")))
            sh.strokeColor = col(e.get("stroke"), float(e.get("opacity", 1))) or colors.black
            sh.strokeWidth = float(e.get("stroke-width", 1)) * k;
            d.add(sh)
        elif t == "rect" and e.get("width") and e.get("x"):
            w, h = float(e.get("width")) * k, float(e.get("height")) * k
            d.add(apply(Rect(float(e.get("x")) * k, Y(float(e.get("y")) + float(e.get("height"))), w, h), e))
        elif t == "circle":
            d.add(apply(Circle(float(e.get("cx")) * k, Y(e.get("cy")), float(e.get("r")) * k), e))
        elif t == "polygon":
            nums = [float(v) for p in e.get("points").split() for v in p.split(",")]
            pts = []
            for i in range(0, len(nums), 2):
                pts += [nums[i] * k, Y(nums[i + 1])]
            d.add(apply(Polygon(pts), e))
        elif t == "text":
            fs = float(e.get("font-size", 12)) * k
            anc = {"middle": "middle", "end": "end"}.get(e.get("text-anchor"), "start")
            fw = "Helvetica-Bold" if e.get("font-weight") else "Helvetica"
            sh = String(float(e.get("x")) * k, Y(e.get("y")), e.text or "", fontName=fw, fontSize=fs, textAnchor=anc)
            sh.fillColor = col(e.get("fill")) or colors.HexColor("#14283A");
            d.add(sh)
    return d


def export_pdf(p, path, extra=None):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether
    data = build_data(p);
    W = "W" if p.wear_piece else "N"
    NAVY = colors.HexColor("#1F3A4D");
    ss = getSampleStyleSheet()
    H1 = ParagraphStyle("h1", parent=ss["Title"], fontName="Helvetica-Bold", fontSize=20, alignment=0, textColor=NAVY)
    H2 = ParagraphStyle("h2", parent=ss["Heading2"], fontName="Helvetica-Bold", fontSize=12, textColor=NAVY,
                        spaceBefore=10)
    BD = ParagraphStyle("bd", parent=ss["Normal"], fontName="Helvetica", fontSize=9, leading=12)
    NT = ParagraphStyle("nt", parent=BD, textColor=colors.HexColor("#555555"), fontSize=8)

    def tbl(rows, w, right=()):
        t = Table(rows, colWidths=w, repeatRows=1)
        st = [("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
              ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 8.5),
              ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B8C4CC")),
              ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F3F6F8")]),
              ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]
        st += [("ALIGN", (c, 0), (c, -1), "RIGHT") for c in right]
        t.setStyle(TableStyle(st));
        return t

    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=16 * mm, rightMargin=16 * mm,
                            topMargin=16 * mm, bottomMargin=16 * mm, title=f"Piping BOM - {p.name}")
    nm = {"TEE": "TEE", "PIPE": "Pipe", "DIRCHANGE": "Direction change", "EXPANDER": "Expander",
          "LATERAL": "Lateral", "VALVE": "Valve"}
    S = [Paragraph(f"Piping BOM - {p.name}", H1),
         Paragraph(
             f"System: {SYSTEMS.get(p.system, p.system)} | Generated {data['date']} | Pipe MOC: {MOC_TEXT[p.moc]} | Wear piece (Durite): {'included' if p.wear_piece else 'not included'}",
             BD),
         Paragraph("Assumptions", H2),
         Paragraph(
             f"Standard pipe length: CI {p.std_len_ci:g} m, IS {p.std_len_is:g} m. Expansion joint minimum spacing "
             f"(IS pipe): {p.exp_joint_spacing:g} m (0 = not used)."
             + (
                 f" DEPAC CI pipe expansion joint spacing: {p.exp_joint_spacing_ci:g} m (0 = not used)." if p.system == "DEPAC" else "")
             + (
                 " Expansion joints are selected from the thermal expansion table (see the expansion joint table)." if p.ej_mode == "THERMAL" else ""),
             BD)]
    extra = extra or {}
    if extra.get("source"):
        S.insert(2, Paragraph(f"Source drawing: {extra['source']}", BD))
    if extra.get("bom"):
        from reportlab.platypus import Table as _T
        cell = ParagraphStyle("cell", parent=BD, fontSize=8, leading=10)
        gold = colors.HexColor("#E0A526")
        rows = [[Paragraph(f"<b>{h}</b>", cell) for h in BOM_COLS]]
        for r in extra["bom"]:
            rows.append([str(r[0]), str(r[1]), (str(r[2]) if isinstance(r[2], str) else fmt_qty(r[2])),
                         Paragraph(str(r[3]), cell)])
        bt = _T(rows, colWidths=[34 * mm, 38 * mm, 22 * mm, 86 * mm], repeatRows=1)
        bt.setStyle(TableStyle([
            ("FONTSIZE", (0, 0), (-1, -1), 8), ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("LINEABOVE", (0, 0), (-1, 0), 1.6, gold), ("LINEBELOW", (0, 0), (-1, 0), 0.8, colors.black),
            ("LINEBELOW", (0, -1), (-1, -1), 0.8, colors.black),
            ("ALIGN", (0, 0), (2, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
        S += [Paragraph(f"Bill of Materials - {SYSTEMS.get(p.system, p.system)} - {MOC_TEXT[p.moc]}", H2), bt]
        if extra.get("lengths"):
            lr = [[Paragraph(f"<b>{h}</b>", cell) for h in ["Part", "Number", "Each (m)", "Total (m)"]]]
            for lbl_, cnt, each, tot in extra["lengths"]:
                lr.append(
                    [lbl_, "" if cnt is None else str(cnt), "" if each is None else f"{each:,.2f}", f"{tot:,.2f}"])
            lt = _T(lr, colWidths=[70 * mm, 24 * mm, 30 * mm, 30 * mm])
            lt.setStyle(
                TableStyle([("FONTSIZE", (0, 0), (-1, -1), 8), ("LINEBELOW", (0, 0), (-1, 0), 0.8, colors.black),
                            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                            ("LINEABOVE", (0, -1), (-1, -1), 0.8, colors.black),
                            ("ALIGN", (1, 0), (-1, -1), "RIGHT")]))
            S += [Spacer(1, 8), Paragraph("Total pipe length", H2), lt]
        if p.ej_mode == "THERMAL":
            ejr = ej_rows(p)
            if ejr:
                _eh = [Spacer(1, 8), Paragraph("Expansion joint selection (thermal expansion table)", H2),
                       Paragraph(f"Default temperature {p.temp_f:g} F, table lookup: "
                                 + ("next higher row (conservative)" if p.ej_lookup == "NEXT" else "interpolated")
                                 + f". Total expansion under {p.ej_trigger_mm:g} mm: no joint; up to {p.ej_ss_max_mm:g} mm: 1 short stroke "
                                   f"(2.5 in); up to {p.ej_ls_max_mm:g} mm: 1 long stroke (4.5 in); above that long joints plus a "
                                   "short/long joint for the remainder.", BD), Spacer(1, 4)]
                ed = [["Run", "Size NB", "Location", "Material", "Temp F", "Run (ft)", "mm/100 ft", "Total Ex (mm)",
                       "Short 2.5\"", "Long 4.5\""]]
                for r in ejr:
                    ed.append([r["run"], f"{r['size']:g}", r["location"], r["material"], f"{r['temp_f']:g}",
                               f"{r['length_ft']:,.2f}", f"{r['rate']:.1f}", f"{r['total_mm']:,.2f}", r["ss"], r["ls"]])
                ed.append(["Total", "", "", "", "", f"{sum(r['length_ft'] for r in ejr):,.2f}", "",
                           f"{sum(r['total_mm'] for r in ejr):,.2f}", sum(r["ss"] for r in ejr),
                           sum(r["ls"] for r in ejr)])
                S.append(KeepTogether(_eh + [
                    tbl(ed, [11 * mm, 16 * mm, 20 * mm, 17 * mm, 15 * mm, 19 * mm, 22 * mm, 22 * mm, 17 * mm, 17 * mm],
                        right=(4, 5, 6, 7, 8, 9))]))
        S.append(PageBreak())
    for title, svg in extra.get("svgs", []):
        try:
            S.append(KeepTogether([Paragraph(title, H2), svg_to_drawing(svg, 178 * mm)]))
        except Exception:
            pass
    if extra.get("counts"):
        S += [Paragraph("Extracted from the drawing", H2),
              tbl([["Item", "Labels in drawing text", "Found in geometry", "In BOM route"]] +
                  [[str(x) for x in r] for r in extra["counts"]], [62 * mm, 40 * mm, 38 * mm, 36 * mm],
                  right=(1, 2, 3))]
    if extra.get("members"):
        S += [Paragraph("Pipe members", H2),
              tbl([["Member", "Size NB", "Length (mm)", "Length (in)", "Orient", "Source"]] +
                  [[m[0], f"{m[1]:g}" if m[1] else "-", f"{m[2]:,.2f}", f"{m[3]:,.3f}", m[4], m[5]] for m in
                   extra["members"]],
                  [20 * mm, 24 * mm, 30 * mm, 28 * mm, 18 * mm, 58 * mm], right=(1, 2, 3))]
    S.append(Paragraph("Routing", H2))
    rd = [["#", "Element", "Size NB", "Length (mm)", "Length (in)", "Orient", "Note"]]
    for e in data["route"]:
        sz = f"{e['size']:g}" + (f" x {e['size_to']:g}" if e["size_to"] else "")
        rd.append([e["seq"], nm[e["kind"]], sz, f"{e['length'] * 1000:,.2f}" if e["length"] else "-",
                   f"{e['length'] / 0.0254:,.3f}" if e["length"] else "-",
                   e["ori"] if e["kind"] == "PIPE" else "-", Paragraph(e["note"] or "", BD)])
    S.append(tbl(rd, [10 * mm, 34 * mm, 24 * mm, 24 * mm, 22 * mm, 14 * mm, 48 * mm], right=(3, 4)))
    for moc in ("CI", "IS"):
        sc = data["scen"][f"{moc}_{W}"]
        S += [PageBreak(), Paragraph(f"{MOC_LABEL[moc]} pipe - {MOC_TEXT[moc]}", H1), Paragraph("Fittings", H2)]
        fd = [["Item", "Orient", "Size NB", "Qty", "Length (m)"]]
        for f in sc["fittings"]:
            fd.append([f["item"], f["ori"] or "-", f["size"], f["qty"], f"{f['length']:g}" if f["length"] else "-"])
        nf = sum(f["qty"] for f in sc["fittings"] if f["item"] != "Pipe")
        npipe = sum(f["qty"] for f in sc["fittings"] if f["item"] == "Pipe")
        run = sum(f["length"] for f in sc["fittings"] if f["item"] == "Pipe")
        fd.append(["Total fittings (excl. pipe) / pipe lengths / run", "", "", f"{nf} / {npipe}", f"{run:g}"])
        t = tbl(fd, [70 * mm, 18 * mm, 28 * mm, 30 * mm, 30 * mm], right=(3, 4))
        t.setStyle(TableStyle([("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"), ("SPAN", (0, -1), (2, -1))]))
        S += [t, Paragraph("Connections (joint summary)", H2)]
        cd = [["Joint type", "Size NB", "Qty"]] + [[c["joint"], c["size"], c["qty"]] for c in sc["conn"]]
        cd.append(["Total joints", "", sum(c["qty"] for c in sc["conn"])])
        t = tbl(cd, [70 * mm, 40 * mm, 30 * mm], right=(2,))
        t.setStyle(TableStyle([("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold")]))
        S.append(t)
    for moc in ("CI", "IS"):
        S += [PageBreak(), Paragraph(f"Connection detail ({MOC_LABEL[moc]} pipe)", H1)]
        dd = [["#", "Element", "Size", "Location", "Joint"]]
        for d in data["scen"][f"{moc}_{W}"]["detail"]:
            dd.append([d["seq"], d["el"].title(), d["size"], d["loc"], d["joint"]])
        S.append(tbl(dd, [10 * mm, 34 * mm, 14 * mm, 82 * mm, 34 * mm]))
    S += [Spacer(1, 6), Paragraph("Joint codes: Bev = bevel, Nuv = Nuv coupling, Steel = steel end.", NT)]
    doc.build(S)
    return data["scen"][f"CI_{W}"]["warnings"]


def export_csv(p, path):
    import csv
    fittings, detail, summ, warns = generate_bom(p)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Item", "Size NB", "MOC", "Qty", "Length m"]);
        w.writerows(fittings)
        w.writerow([]);
        w.writerow(["Joint", "Size NB", "Qty"]);
        w.writerows(summ)
    return warns


def export_bom(p, path):
    """Export by file extension: .xlsx .pdf .html .csv"""
    ext = os.path.splitext(path)[1].lower()
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    fn = {".xlsx": export_xlsx, ".pdf": export_pdf, ".html": export_dashboard, ".csv": export_csv}.get(ext)
    if not fn:
        raise ValueError("Use .xlsx, .pdf, .html or .csv")
    return fn(p, path)


def export_all(p, base):
    """base = path without extension -> base.xlsx, base.pdf, base_dashboard.html"""
    base = os.path.splitext(base)[0]
    paths = [base + ".xlsx", base + ".pdf", base + "_dashboard.html"]
    warns = []
    for pth in paths:
        warns += export_bom(p, pth)
    return paths, sorted(set(warns))


# --------------------------------------------------------------------------
# 5. DRAWING READER : PDF / DXF -> pipe network -> members + fittings
# --------------------------------------------------------------------------
from collections import Counter

RE_SIZE2 = re.compile(r"(?:DN|NB|DIA\.?|\u00d8|\u00f8|\u03a6|\u2300)\s*[:=]?\s*(\d{2,4})|(\d{2,4})\s*(?:NB|DN)\b", re.I)
RE_LEN2 = re.compile(r"(\d+(?:\.\d+)?)\s*(mm|m)\b", re.I)
UNIT_M = {"ft": 0.3048, "feet": 0.3048, "'": 0.3048, "in": 0.0254, '"': 0.0254, "m": 1.0, "mm": 0.001, "cm": 0.01}
RE_DIM = re.compile(r"(\d[\d,]*\.?\d*)\s*(ft|feet|'|in|\"|mm|cm|m)(?![a-z])", re.I)


def parse_length_m(text):
    """'391.04 ft' -> metres (first number with a unit)."""
    m = RE_DIM.search(text or "")
    if not m:
        return None
    return float(m.group(1).replace(",", "")) * UNIT_M[m.group(2).lower()]


FIELDS = [("sr", "Sr. No."), ("desc", "Description"), ("size", "Size (NB)"), ("qty", "Qty"), ("unit", "Unit"),
          ("length", "Length (m)"), ("moc", "MOC / Spec"), ("connection", "Connection / joint type"),
          ("remarks", "Remarks")]
ALIASES = {
    "sr": ["sr no", "sr", "s no", "sno", "sl no", "slno", "serial no", "serial", "item no", "no", "pos", "position"],
    "desc": ["description", "item description", "item", "particulars", "material description", "name",
             "description of item", "item name"],
    "size": ["size", "size nb", "nb", "dn", "nominal size", "diameter", "size mm", "nb mm", "pipe size"],
    "qty": ["qty", "quantity", "nos", "no of", "quantity nos", "qty nos", "number"],
    "unit": ["unit", "uom", "units"],
    "length": ["length", "length m", "total length", "run length", "length mtr", "length mm"],
    "moc": ["moc", "material", "material of construction", "specification", "spec", "material spec", "grade"],
    "connection": ["connection", "end connection", "joint", "joint type", "end", "ends", "connection type"],
    "remarks": ["remarks", "remark", "note", "notes", "comments", "comment"],
}


def _norm(s):
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]+", " ", str(s).lower())).strip()


def _match(n):
    for f, al in ALIASES.items():
        if n in al:
            return f
    for f, al in ALIASES.items():
        for a in al:
            if len(a) > 3 and re.search(r"\b" + re.escape(a) + r"\b", n):
                return f
    return None


def detect_template(data):
    """Find the header row and column mapping on every sheet of an uploaded Excel template."""
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(data))
    out = {}
    for ws in wb.worksheets:
        best = (0, 1, {})
        for r in range(1, min(ws.max_row, 40) + 1):
            mp = {}
            for c in range(1, min(ws.max_column, 40) + 1):
                v = ws.cell(r, c).value
                if v is None:
                    continue
                f = _match(_norm(v))
                if f and f not in mp:
                    mp[f] = c
            if len(mp) > best[0]:
                best = (len(mp), r, mp)
        out[ws.title] = dict(row=best[1], map=best[2], matched=best[0])
    return out


def headers_of(data, sheet, row):
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    ws = load_workbook(BytesIO(data))[sheet]
    return {c: f"{get_column_letter(c)}: {ws.cell(row, c).value}" for c in range(1, min(ws.max_column, 40) + 1)
            if ws.cell(row, c).value not in (None, "")}


def _numsize(s):
    return float(s) if re.fullmatch(r"\d+(\.\d+)?", str(s)) else s


def bom_lines(p, include_conn=True, sections=True):
    fittings, detail, summ, warns = generate_bom(p)
    std = p.std_len_ci if p.moc == "CI" else p.std_len_is
    lines, n = [], 0
    if sections:
        lines.append(dict(section="A. FITTINGS AND PIPE"))
    for item, size, moc, qty, length in fittings:
        n += 1
        if item.startswith("Pipe"):
            desc = "Pipe - " + MOC_TEXT[p.moc] + (" (riser)" if "(V)" in item else "")
            rem = f"{length:g} m total, {std:g} m lengths";
            mo = MOC_TEXT[p.moc]
        else:
            desc, rem, mo = item, "", p.moc
        lines.append(dict(sr=n, desc=desc, size=_numsize(size), qty=qty, unit="Nos", length=(length or None),
                          moc=mo, connection="", remarks=rem))
    if include_conn and summ:
        if sections:
            lines.append(dict(section="B. CONNECTIONS (JOINTS)"))
        for joint, size, qty in summ:
            n += 1
            lines.append(dict(sr=n, desc=f"Connection {joint}", size=_numsize(size), qty=qty, unit="Nos", length=None,
                              moc=p.moc, connection=joint, remarks=""))
    return lines, warns


BOM_COLS = ["Item Drawing", "Item Number", "Quantity", "Description"]

# Catalogue read from the user's BOM sheet: kind -> DN -> (item drawing, item number, description).
# Where a size is not in the catalogue the program writes a generic description and leaves the item number blank.
CAT = {  # read from the user's project BOM sheet: (item drawing, item number, description)
    "PIPE_IS": {"150": ("", "", "DN150 9.52mm THK PIPE IS:3589 MS, IS-2062"),
                "200": ("", "", "DN200 9.52mm THK PIPE IS:3589 MS, IS-2062"),
                "250": ("", "", "DN250 9.52mm THK PIPE IS:3589 MS, IS-2062")},
    "PIPE_AS": {"200": ("", "", "DN200 ASTM A106 Gr.B Sch. 80 - Seamless"),
                "250": ("", "", "DN250 ASTM A106 Gr.B Sch. 80 - Seamless")},
    "PIPE_CI": {"200": ("", "", "DN200 CI 1536 CLASS D PIPE PE"), "250": ("", "", "DN250 CI 1536 CLASS D PIPE PE")},
    "EL45": {"150": ("", "179046", "DN150 ELBOW 45 DEG DURITE SLUICE 5D"),
             "200": ("", "179056-2", "DN200 ELBOW 45 DEG DURITE SLUICE 5D"),
             "250": ("", "179057-3", "DN250 ELBOW 45 DEG DURITE SLUICE 5D")},
    "EL30": {"150": ("", "170560", "DN150 ELBOW 30 DEG DURITE SLUICE 5D"),
             "200": ("", "179056-1", "DN200 ELBOW 30 DEG DURITE SLUICE 5D")},
    "WEAR": {"150": ("", "174106-600", "DN150 DURITE PIPE BE 5'-0\" LG"),
             "200": ("", "174108-600", "DN200 DURITE PIPE BE 5'-0\" LG"),
             "250": ("", "170285-600", "DN250 DURITE PIPE BE 5'-0\" LG")},
    "EJ_SS": {"150": ("", "1730-376-3", "DN150 BELLOWS SS EXPANSION JOINT"),
              "200": ("", "1730-376-5", "DN 200 BELLOWS SS EXPANSION JOINT"),
              "250": ("", "1730-376-7", "DN250 BELLOWS SS EXPANSION JOINT")},
    "EJ_LS": {"200": ("", "1730-376-5", "DN 200 BELLOWS LS EXPANSION JOINT"),
              "250": ("", "1730-376-7", "DN250 BELLOWS LS EXPANSION JOINT")},
    "TEE": {"175": ("SK-1712-42", "171207", "DN175 X DN175 X DN175 OUTLET TEE W/BE"),
            "200": ("2-170076", "170078", "DN200 X DN200 X DN150 OUTLET TEE W/BE")},
    "EXPANDER": {"200x250": ("2-KD-170246", "KD-170248-1", "DN250 X DN200 DURITE REDUCER 11 3/4\" LONG")},
    "LAT": {"150": ("", "179064", "DN150 45\u00b0 LATERAL SOLID 8D"),
            "200": ("", "179059", "DN200 45\u00b0 LATERAL DURITE SOLID 5D"),
            "250": ("4-170251", "1710-398", "DN250 45\u00b0 LATERAL SOLID 10D")},
    "KGV": {"150": ("", "REFERENCE", '6" 40D KNIFE GATE CYLINDER OPERATOR'),
            "200": ("", "REFERENCE", '8" 40D KNIFE GATE CYLINDER OPERATOR'),
            "250": ("", "REFERENCE", '10" 40D KNIFE GATE CYLINDER OPERATOR')},
    "FLG": {"150": ("176243", "176243-150-40", "DN150 150# RF WN SCH 40 FLG A105"),
            "200": ("176243", "176243-200-40", "DN200 150# RF WN SCH 40 FLG A105"),
            "250": ("176243", "176243-250-40", "DN250 150# RF WN SCH 40 FLG A105")},
    "C_BEVBEV": {"150": ("2-1701-3244", "1701-3244-3L", "DN150 19 BEV-BEV CONNECTION"),
                 "200": ("2-1701-3244", "1701-3244-5L", "DN200 19 BEV-BEV CONNECTION"),
                 "250": ("2-1701-3244", "1701-3244-7L", "DN250 19 BEV-BEV CONNECTION")},
    "C_BEV_STL": {"150": ("2-1701-3234", "1701-3234-3L", "DN150 3 BEV-150#,STL CONN"),
                  "200": ("2-1701-3234", "1701-3234-5L", "DN200 3 BEV-150#,STL CONN"),
                  "250": ("2-1701-3234", "1701-3234-7L", "DN250 3 BEV-150#,STL CONN")},
    "C_NUV_STL": {"150": ("", "1701-3315", "DN150 150#/STL - NUV CONNECTION"),
                  "200": ("", "1701-3316", "DN200 150#/STL - NUV CONNECTION"),
                  "250": ("", "1701-3317", "DN250 150#/STL - NUV CONNECTION")},
    "C_BEV40BEV": {"150": ("2-1701-3263,3270", "1701-3265L", "DN150 69 BEV-KGV-BEV CONNECTION"),
                   "200": ("2-1701-3263,3270", "1701-3266L", "DN200 69 BEV-KGV-BEV CONNECTION"),
                   "250": ("2-1701-3263,3270", "1701-3267L", "DN250 69 BEV-KGV-BEV CONNECTION")},
    "C_BEVKGVSTL": {"200": ("2-1701-3377", "1701-3377-4L", "DN200 70B BEV-KGV-150#,STL CONNECTION")},
    "C_STL_STL": {"150": ("2-1701-3433, 3441", "1701-3437L", "DN150 150#/STL-150#/STL CONNECTION"),
                  "200": ("2-1701-3433, 3441", "1701-3436L", "DN200 150#/STL-150#/STL CONNECTION"),
                  "250": ("2-1701-3433, 3441", "1701-3438L", "DN250 150#/STL-150#/STL CONNECTION")},
}
CAT_GENERIC = {
    "PIPE_IS": "DN{a} 9.52mm THK PIPE IS:3589 MS, IS-2062",
    "PIPE_AS": "DN{a} ASTM A106 Gr.B Sch. 80 - Seamless", "PIPE_CI": "DN{a} CI 1536 CLASS D PIPE PE",
    "EL45": "DN{a} ELBOW 45 DEG DURITE SLUICE 5D", "EL30": "DN{a} ELBOW 30 DEG DURITE SLUICE 5D",
    "WEAR": "DN{a} DURITE PIPE BE 5'-0\" LG", "EJ_SS": "DN{a} BELLOWS SS EXPANSION JOINT",
    "EJ_LS": "DN{a} BELLOWS LS EXPANSION JOINT", "TEE": "DN{a} X DN{a} X DN150 OUTLET TEE W/BE",
    "EXPANDER": "DN{b} X DN{a} DURITE REDUCER", "LAT": "DN{a} 45\u00b0 LATERAL DURITE SOLID 5D",
    "KGV": "DN{a} 40D KNIFE GATE CYLINDER OPERATOR", "FLG": "DN{a} 150# RF WN SCH 40 FLG A105",
    "C_BEVBEV": "DN{a} 19 BEV-BEV CONNECTION", "C_BEV_STL": "DN{a} 3 BEV-150#,STL CONN",
    "C_NUV_STL": "DN{a} 150#/STL - NUV CONNECTION", "C_BEV40BEV": "DN{a} 69 BEV-KGV-BEV CONNECTION",
    "C_BEVKGVSTL": "DN{a} 70B BEV-KGV-150#,STL CONNECTION",
    "C_STL_STL": "DN{a} 150#/STL-150#/STL CONNECTION"}

_CAT_SYS = "DEPAC"
CAT_P = {  # Pressure system BOM sheet (DN250 / DN300 / DN350, IS pipe): (item drawing, item number, description)
    "PIPE_IS": {"250": ("", "", "DN250 IS3589, 9.52 THICK PIPE"), "300": ("", "", "DN300 IS3589, 9.52 THICK PIPE"),
                "350": ("", "", "DN350 IS3589, 9.52 THICK PIPE")},
    "C_BEVBEV": {"250": ("2-1701-3244", "1701-3244-7L", "DN250 19 BEV-BEV CONNECTION"),
                 "300": ("2-1701-3244", "1701-3244-8L", "DN300 19 BEV-BEV CONNECTION"),
                 "350": ("2-1701-3244", "1701-3244-9L", "DN350 19 BEV-BEV CONNECTION")},
    "C_BEV_STL": {"250": ("2-1701-3234", "1701-3234-7L", "DN250 19 BEV-150#/STL CONNECTION"),
                  "300": ("2-1701-3234", "1701-3234-8L", "DN300 19 BEV-150#/STL CONNECTION"),
                  "350": ("2-1701-3234", "1701-3234-9L", "DN350 19 BEV-150#/STL CONNECTION")},
    "C_NUV_STL": {"250": ("2-1701-3315,3317", "1701-3317", "DN250 B NUV (IS PIPE)-150#/STL (LOCKING) CONNECTION"),
                  "300": ("2-1701-3315,3317", "1701-3317-1", "DN300 B NUV (IS PIPE)-150#/STL (LOCKING) CONNECTION"),
                  "350": ("2-1701-3315,3317", "1701-3317-2", "DN350 B NUV (IS PIPE)-150#/STL (LOCKING) CONNECTION")},
    "C_BEV40BEV": {"250": ("2-1701-3263,3270", "1701-3267L", "DN250 69 BEV-KGV-BEV CONNECTION"),
                   "350": ("2-1701-3263,3270", "1701-3269L", "DN350 69 BEV-KGV-BEV CONNECTION")},
    "C_BEVKGVSTL": {"350": ("2-1701-3377", "1701-3377-7L", "DN350 70B BEV-KGV-150#/STL CONNECTION")},
    "C_STL_STL": {"250": ("", "1701-3438L", "DN250 150#/STL-150#/STL CONNECTION"),
                  "300": ("", "1701-3439L", "DN300 150#/STL-150#/STL CONNECTION"),
                  "350": ("", "1701-3440L", "DN350 150#/STL-150#/STL CONNECTION")},
    "EL45": {"250": ("", "179057-3", "DN250 45\u00b0 DURITE ELBOW SLUICE IS PIPE, 5D RADIUS"),
             "300": ("", "1710-375-2", "DN300 45\u00b0 DURITE ELBOW SLUICE IS PIPE, 8D RADIUS"),
             "350": ("", "17603Z1", "DN350 45\u00b0 DURITE ELBOW SLUICE IS PIPE, 3D RADIUS")},
    "LAT": {"350": ("", "1711-17", "DN350 45\u00b0 LATERAL DURITE IS PIPE")},
    "EXPANDER": {"250x300": ("2S-1143", "1210S1-1", "DN300 X DN250 DURITE REDUCER CONCENTRIC"),
                 "300x350": ("SK-17617", "17617", "DN350 X DN300 DURITE REDUCER CONCENTRIC")},
    "EJ_SS": {"250": ("3-1701-3259", "1701-3259-3", "DN250 NUVALOY EXPANSION JOINT W/STOP IS PIPE 381")},
    "EJ_LS": {"300": ("3-1701-3259", "1701-3259-4", "DN300 NUVALOY EXPANSION JOINT LS W/STOP IS PIPE 0500"),
              "350": ("3-1701-3259", "1701-3259-4", "DN350 NUVALOY EXPANSION JOINT LS W/STOP IS PIPE 0500")},
    "WEAR": {"250": ("", "170285-600", "DN250 DURITE PIPE BE 5'-0\" LG"),
             "300": ("3-170284", "170284-600", "DN300 DURITE PIPE BE 5'-0\" LG"),
             "350": ("", "174113-600", "DN350 DURITE PIPE BE 5'-0\" LG")},
    "TEE": {"250": ("2-179210", "2-179210-1", "DN250 TEE-OUTLET, IS1536 OTL X10\"INL,CI,MACH")},
    "KGV": {"350": ("", "REFERENCE", "DN350 40D KNIFE GATE CYLINDER OPERATOR")},
    "FLG": {"250": ("176243", "176243-250-40", "DN250 150# RF WN SCH 40 FLG A105"),
            "300": ("176243", "176243-300-40", "DN300 150# RF WN SCH 40 FLG A105"),
            "350": ("176243", "176243-350-40", "DN350 150# RF WN SCH 40 FLG A105")},
}
CAT_P_GENERIC = {
    "PIPE_IS": "DN{a} IS3589, 9.52 THICK PIPE", "C_BEV_STL": "DN{a} 19 BEV-150#/STL CONNECTION",
    "C_NUV_STL": "DN{a} B NUV (IS PIPE)-150#/STL (LOCKING) CONNECTION",
    "C_BEVKGVSTL": "DN{a} 70B BEV-KGV-150#/STL CONNECTION",
    "EL45": "DN{a} 45\u00b0 DURITE ELBOW SLUICE IS PIPE", "EL30": "DN{a} 30\u00b0 DURITE ELBOW SLUICE IS PIPE",
    "LAT": "DN{a} 45\u00b0 LATERAL DURITE IS PIPE", "EXPANDER": "DN{b} X DN{a} DURITE REDUCER CONCENTRIC",
    "EJ_SS": "DN{a} NUVALOY EXPANSION JOINT W/STOP IS PIPE", "EJ_LS": "DN{a} NUVALOY EXPANSION JOINT LS W/STOP IS PIPE",
    "TEE": "DN{a} TEE-OUTLET, IS1536 OTL X10\"INL,CI,MACH"}


def cat_item(kind, a, b=""):
    """(item drawing, item number, description) from the catalogue; generic text with a blank number if not listed."""
    a = str(a).replace(".0", "");
    b = str(b).replace(".0", "")
    key = f"{a}x{b}" if kind == "EXPANDER" else a
    if _CAT_SYS == "PRESSURE":
        hit = CAT_P.get(kind, {}).get(key)
        if hit:
            return hit
    hit = CAT.get(kind, {}).get(key)
    if hit and _CAT_SYS == "PRESSURE" and kind in ("C_NUV_STL", "C_BEV_STL"):
        return (hit[0], hit[1], CAT_P_GENERIC[kind].format(a=a, b=b))  # keep the number, use the pressure-sheet wording
    if _CAT_SYS == "PRESSURE" and kind in CAT_P_GENERIC:
        return ("", "",
                CAT_P_GENERIC[kind].format(a=a, b=b))  # size not on the pressure sheet: its wording, number left blank
    if hit:
        return hit
    return ("", "", CAT_GENERIC[kind].format(a=a, b=b))


def _joint_kind(part):
    t = sorted(x.strip().lower() for x in part.replace(" ", "").split("-"))
    if "kgv" in t:
        return "C_BEVKGVSTL" if "steel" in t else "C_BEV40BEV"
    if t == ["bev", "bev"]:
        return "C_BEVBEV"
    if t == ["bev", "steel"]:
        return "C_BEV_STL"
    if t == ["nuv", "steel"]:
        return "C_NUV_STL"
    if t == ["steel", "steel"]:
        return "C_STL_STL"
    return None


def _dn(s):
    return f"DN{s} " if s and str(s) not in ("-", "0") else ""


def line_items(p, item_nos=None, incl=None, drawings=None, flanges=True):
    """BOM in the catalogue layout: Item Drawing | Item Number | Quantity | Description (pipe quantity as '2500M').
    Item drawing / number / description come from CAT (read from the user's BOM sheet); typed values override."""
    item_nos = item_nos or {};
    incl = incl or {};
    drawings = drawings or {}
    global _CAT_SYS
    _CAT_SYS = "PRESSURE" if getattr(p, "system", "") != "DEPAC" else "DEPAC"  # which BOM sheet the numbers come from
    p = expand_branches(p)
    fittings, detail, summ, warns = generate_bom(p)
    raw = []  # (drawing, item no, description, qty, unit)
    pipes = OrderedDict()
    for e in p.elements:  # pipe per size (risers are the same catalogue item)
        if e.kind == "PIPE" and e.length_m > 0:
            pipes[f"{e.size:g}"] = pipes.get(f"{e.size:g}", 0.0) + e.length_m
    for size, L in pipes.items():
        if p.moc == "CI":
            dr, no, d = cat_item("PIPE_CI", size)
        elif p.steel_spec == "AS":
            dr, no, d = cat_item("PIPE_AS", size)
        else:
            dr, no, d = cat_item("PIPE_IS", size)
        raw.append((dr, no, d, math.ceil(L - 1e-9), "M"))
    for item, size, moc, qty, length in fittings:
        if item.startswith("Pipe"):
            continue
        a, _, b = str(size).partition(" x ")
        if item.startswith("TEE") and _CAT_SYS == "PRESSURE":
            # TEE description: inlet line x outlet line x vessel outlet, in inches, e.g.  6" X 6" X 6" OUTLET TEE W/BE
            _in = lambda v: str(
                {100: 4, 125: 5, 150: 6, 175: 7, 200: 8, 250: 10, 300: 12, 350: 14, 400: 16}.get(int(float(v or 0)),
                                                                                                 f"{float(v or 0) / 25.4:.1f}".rstrip(
                                                                                                     "0").rstrip(".")))
            vb = b or a
            dr, no, _d0 = cat_item("TEE", a) if vb == a else ("", "", "")
            d = f'{_in(a)}" X {_in(a)}" X {_in(vb)}" OUTLET TEE W/BE'
            if p.moc == "CI":
                d += " (YA TYPE)"
        elif item.startswith("TEE"):
            dr, no, d = cat_item("TEE", a)
            if p.moc == "CI":
                d += " (YA TYPE)"
        elif item.startswith("Steel pipe piece"):
            _mm = re.search(r"([\d.]+) mm", item)
            dr, no, d = "", "", f"DN{a} STEEL PIPE PIECE {_mm.group(1) if _mm else ''} MM LG, {STEEL_SPECS[p.steel_spec]['item']}"
        elif item.startswith("Elbow 30"):
            dr, no, d = cat_item("EL30", a)
        elif item.startswith("Elbow"):
            dr, no, d = cat_item("EL45", a)
        elif item.startswith("Wear"):
            dr, no, d = cat_item("WEAR", a)
        elif item == "Expander":
            dr, no, d = cat_item("EXPANDER", a, b)
        elif item == "Lateral":
            dr, no, d = cat_item("LAT", b or a)
        elif item.startswith("KGV"):
            dr, no, d = cat_item("KGV", a)
        elif item.startswith("Expansion joint long"):
            dr, no, d = cat_item("EJ_LS", a)
        elif item.startswith("Expansion"):
            dr, no, d = cat_item("EJ_SS", a)
        else:
            dr, no, d = "", "", f"{_dn(size)}{item.upper()}".strip()
        raw.append((dr, no, d, qty, "EA"))
    flg = OrderedDict()
    for joint, size, qty in summ:
        for part in [x.strip() for x in joint.split(" / ")]:
            kind = _joint_kind(part)
            if kind:
                dr, no, d = cat_item(kind, size)
            else:
                dr, no, d = "", "", f"{_dn(size)}{part.upper()} CONNECTION".strip()
            raw.append((dr, no, d, qty, "EA"))
            n_steel = [x.strip().lower() for x in part.replace(" ", "").split("-")].count("steel")
            if n_steel:
                flg[size] = flg.get(size, 0) + n_steel * qty
    if flanges:
        for size, q in flg.items():
            dr, no, d = cat_item("FLG", size)
            raw.append((dr, no, d, q, "EA"))
    merged = OrderedDict()
    for dr, no, d, q, u in raw:
        k = (d, u)
        if k in merged:
            merged[k][3] += q
        else:
            merged[k] = [dr, no, d, q, u]
    out = []
    for i, ((d, u), (dr, no, _d, q, _u)) in enumerate(merged.items(), 1):
        out.append({"Line #": i, "Incl.": incl.get(d, "Yes"), "Item Drawing": drawings.get(d, dr) or "",
                    "Item Number": item_nos.get(d, no) or "", "Quantity": (f"{q}M" if u == "M" else q),
                    "Description": d})
    return out


def fmt_qty(q):
    return f"{q:,.2f}".rstrip("0").rstrip(".") if isinstance(q, float) else f"{q:,}"


def fill_template(data, sheet, header_row, mapping, lines, meta, clear_old=True):
    """Write BOM lines under the header row of the user's own template; keeps its formatting."""
    from openpyxl import load_workbook
    from openpyxl.cell.cell import MergedCell
    from openpyxl.styles import Font
    wb = load_workbook(BytesIO(data))
    ws = wb[sheet]
    if "desc" not in mapping:
        raise ValueError("Map at least the Description column.")
    first = header_row + 1
    maxc = max(ws.max_column, max(mapping.values()))
    styles = {c: copy(ws.cell(first, c)._style) for c in range(1, maxc + 1)}
    if clear_old:
        for r in range(first, ws.max_row + 1):
            for c in range(1, maxc + 1):
                cell = ws.cell(r, c)
                if not isinstance(cell, MergedCell):
                    cell.value = None
    for i, ln in enumerate(lines):
        r = first + i
        for c in range(1, maxc + 1):
            cell = ws.cell(r, c)
            if not isinstance(cell, MergedCell):
                cell._style = copy(styles[c])
        if "section" in ln:
            cell = ws.cell(r, mapping["desc"])
            if not isinstance(cell, MergedCell):
                cell.value = ln["section"]
                f = copy(cell.font);
                cell.font = Font(name=f.name, size=f.size, bold=True, color=f.color)
            continue
        for field, col in mapping.items():
            cell = ws.cell(r, col)
            if not isinstance(cell, MergedCell):
                cell.value = ln.get(field)
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell) or not isinstance(cell.value, str) or "{{" not in cell.value:
                continue
            v = cell.value
            for k, val in meta.items():
                v = v.replace("{{" + k + "}}", str(val))
            cell.value = v
    bio = BytesIO();
    wb.save(bio)
    return bio.getvalue()


# --------------------------------------------------------------------------
# 7. STREAMLIT WEB APP     run:  streamlit run app.py
#    Page order:  1 Upload and extract  ->  2 Dashboard (auto-filled)  ->  3 Pipe diagram  ->  4 Output (PDF / Excel)
# --------------------------------------------------------------------------
import tempfile
import html as _html
import pandas as pd
import streamlit as st

# --------------------------------------------------------------------------
# RISER = vertical pipe. It can be several sections of different size joined by expanders,
# e.g. 55 ft of 200 NB, expander 200 x 250, then 25 ft of 250 NB. Lengths and sizes are variables.
# --------------------------------------------------------------------------
RISER_UNITS = {"ft": 0.3048, "m": 1.0, "mm": 0.001, "in": 0.0254}
DEFAULT_RISER = [dict(length=55.0, unit="ft", size=200.0), dict(length=25.0, unit="ft", size=250.0)]


def is_riser_el(e):
    return "RISER" in (e.note or "").upper()


def riser_elements(sections, prev_size=0.0, add_dirchange=True, prev_vertical=False):
    """sections: [{length, unit, size}] in flow order (bottom to top) -> list of Elements.
    Direction change (2 x 45 deg elbows) before the riser unless the line is already vertical; an expander
    wherever the size changes (also from the preceding pipe into the first section)."""
    secs = [x for x in sections if float(x.get("length") or 0) > 0]
    out = []
    if not secs:
        return out
    first = float(secs[0].get("size") or prev_size or 0)
    if add_dirchange and not prev_vertical:
        out.append(Element("DIRCHANGE", prev_size or first, 0, 0, "H", 1, "direction change into riser (added)"))
    if prev_size and first and abs(prev_size - first) > 0.5:
        out.append(Element("EXPANDER", prev_size, first, 0, "H", 1, "riser: expander from preceding pipe"))
    cur = first
    for k, x in enumerate(secs, 1):
        sz = float(x.get("size") or cur or 0)
        if k > 1 and cur and sz and abs(sz - cur) > 0.5:
            out.append(Element("EXPANDER", cur, sz, 0, "V", 1, f"riser: expander {cur:g} x {sz:g}"))
        u = x.get("unit", "m")
        L = float(x["length"]) * RISER_UNITS.get(u, 1.0)
        out.append(Element("PIPE", sz, 0, round(L, 4), "V", 1,
                           f"RISER section {k}: {float(x['length']):g} {u} {sz:g} NB"))
        cur = sz
    return out


def insert_riser(route, sections, after=None, replace=True, add_dirchange=True):
    """Insert the riser into the route after element index `after` (1-based count of rows; None/0 = end)."""
    route = list(route)
    if replace:
        route = [e for e in route if not is_riser_el(e)]
    pos = len(route) if not after else max(0, min(int(after), len(route)))
    prev = next((e for e in reversed(route[:pos]) if e.kind in ("PIPE", "EXPANDER")), None)
    prev_size = (prev.size_to if prev.kind == "EXPANDER" else prev.size) if prev else 0.0
    prev_vert = bool(prev and prev.kind == "PIPE" and prev.orientation == "V")
    new = riser_elements(sections, prev_size, add_dirchange, prev_vert)
    route[pos:pos] = new
    return route, new


def parse_riser_sections(text):
    """'1) 55 ft 200NB, 25 ft 250NB, expander after 55 ft ... Riser height is 80 ft' -> [{length_m, size}, ...].
    A length counts as a riser section when a pipe size is written right next to it (55 ft 200NB). Lengths in the
    sentence without a size ('after 55 ft', 'height is 80 ft') are ignored. A label with no sized length at all
    gives one section: 'height ... N', else the first length."""
    lens = [(m.start(), m.end(), float(m.group(1).replace(",", "")) * UNIT_M[m.group(2).lower()]) for m in
            RE_DIM.finditer(text or "")]
    sizes = [(m.start(), m.end(), float(m.group(1) or m.group(2))) for m in RE_SIZE2.finditer(text or "")]
    out = []
    for l0, l1, L in lens:
        gaps = [(max(0, s0 - l1, l0 - s1), v) for s0, s1, v in sizes]
        if gaps and min(gaps)[0] <= 8:
            out.append(dict(length_m=L, size=min(gaps)[1]))
    if out or not lens:
        return out
    hm = re.search(r"HEIGHT\D{0,12}(\d[\d,]*\.?\d*)\s*(ft|feet|mm|cm|m|in|\"|')", text or "", re.I)
    if hm:
        return [dict(length_m=float(hm.group(1).replace(",", "")) * UNIT_M[hm.group(2).lower()], size=None)]
    return [dict(length_m=lens[0][2], size=None)]


def sections_to_rows(secs):
    rows = []
    for x in secs:
        L = x["length_m"]
        rows.append(dict(length=round(L / 0.3048, 3), unit="ft", size=float(x.get("size") or 0.0)))
    return rows


def _ft_in(m):
    return f"{m / 0.3048:,.2f} ft"


COLS = ["kind", "size", "size_to", "length_m", "orientation", "vessels", "note"]


# ----------------------------------------------------------------- helpers
def _num(v, default=0.0):
    try:
        return default if pd.isna(v) else float(v)
    except (TypeError, ValueError):
        return default


def els_to_df(els):
    df = pd.DataFrame([{c: getattr(e, c) for c in COLS} for e in els], columns=COLS)
    for c in ("size", "size_to", "length_m"):
        df[c] = df[c].astype("float64")
    df["vessels"] = df["vessels"].astype("int64")
    for c in ("kind", "orientation", "note"):
        df[c] = df[c].astype("object")
    return df


def df_to_els(df):
    out = []
    for _, r in df.iterrows():
        k = "" if pd.isna(r["kind"]) else str(r["kind"]).upper().strip()
        if k not in KINDS:
            continue
        ori = "V" if (not pd.isna(r["orientation"]) and str(r["orientation"]).upper().startswith("V")) else "H"
        note = "" if pd.isna(r["note"]) else str(r["note"])
        out.append(Element(k, _num(r["size"]), _num(r["size_to"]), _num(r["length_m"]), ori,
                           max(1, int(_num(r["vessels"], 1))), note))
    return out


# ------------------------------------------------------------ conveying pipe runs A / B, members 1, 2, 3 ...
MEMBER_TYPES = ["Pipe", "Riser"]
END_FITTINGS = ["None", "Bend", "Lateral", "Expander"]
MEMBER_COLS = ["type", "size", "length", "unit", "end", "to_size", "note"]
ESP_A = ["-", "1-3", "1-4"]  # ESP fields served by branch set A
ESP_B = ["-", "4-9", "4-10", "5-9", "5-10"]  # ESP fields served by branch set B (4-x after 1-3, 5-x after 1-4)


def member_no(i):
    """0 -> '1', 1 -> '2' ..."""
    return str(i + 1)


def example_members():
    """Pipe_Routing6.pdf: the pipes after the branch lines, members 1, 2, 3 ..."""
    P = lambda t, sz, ln, un, end, to=0.0, note="": dict(type=t, size=sz, length=ln, unit=un, end=end, to_size=to,
                                                         note=note)
    return pd.DataFrame([
        P("Pipe", 200, 57, "m", "Bend", note="header under the branch lines"),
        P("Riser", 200, 8.5, "m", "Bend"),
        P("Pipe", 200, 39, "m", "Bend"), P("Pipe", 200, 108, "m", "Bend"), P("Pipe", 200, 13, "m", "Bend"),
        P("Pipe", 200, 197, "m", "Bend"), P("Pipe", 200, 117, "m", "Bend"), P("Pipe", 200, 41, "m", "Bend"),
        P("Riser", 200, 55, "ft", "Expander", 250), P("Riser", 250, 25, "ft", "Bend"),
        P("Pipe", 250, 21, "m", "None", note="along the silos (the silo lateral is added by the silo option)")],
        columns=MEMBER_COLS)


default_members = example_members

MAXM = 60


def mkey(i, f, g="a"):
    return f"{g}m{i}_{f}"


def members_state(df, g="a"):
    """Member table -> widget keys of the step-by-step form of line g (applied through S['pending'])."""
    d = {f"nshow_{g}": max(1, len(df))}
    for i, r in enumerate(df.to_dict("records")):
        d[mkey(i, "type", g)] = r.get("type") if r.get("type") in MEMBER_TYPES else "Pipe"
        d[mkey(i, "size", g)] = _num(r.get("size"))
        d[mkey(i, "len", g)] = _num(r.get("length"))
        d[mkey(i, "unit", g)] = r.get("unit") if r.get("unit") in RISER_UNITS else "m"
        d[mkey(i, "end", g)] = r.get("end") if r.get("end") in END_FITTINGS else "None"
        d[mkey(i, "to", g)] = _num(r.get("to_size"))
        d[mkey(i, "note", g)] = "" if pd.isna(r.get("note")) else str(r.get("note"))
    for i in range(len(df), MAXM):
        d[mkey(i, "len", g)] = 0.0;
        d[mkey(i, "size", g)] = 0.0
    return d


def members_to_elements(df, vessels=1, start=True, run="A", vessel_size=0.0):
    """Member table -> route elements. Every member is one pipe; its END FITTING follows it:
       Bend = direction change (2 x 45 deg elbows followed by one wear piece, if enabled), Lateral, Expander (steps the size up to
       'to_size', or to the next member's size). 'None' with a different size on the next member gets an expander."""
    rows = []
    for _, r in df.iterrows():
        sz = _num(r.get("size"))
        ln = _num(r.get("length"))
        if sz <= 0 or ln <= 0:  # a member needs a size and a length (the empty next row is ignored)
            continue
        unit = r.get("unit") if r.get("unit") in RISER_UNITS else "m"
        rows.append(dict(type="Riser" if str(r.get("type")).lower().startswith("r") else "Pipe", size=sz,
                         m=ln * RISER_UNITS[unit], end=str(r.get("end") or "None"), to=_num(r.get("to_size")),
                         note="" if pd.isna(r.get("note")) else str(r.get("note"))))
    els, warns = [], []
    if start and rows:
        els.append(Element("TEE", rows[0]["size"], float(vessel_size or 0), 0, "H", max(1, int(vessels)),
                           f"[Run {run}] vessel start"))
    for i, m in enumerate(rows):
        L = member_no(i)
        riser = m["type"] == "Riser"
        tg = f"[Run {run} Member {L}]"
        note = f"{tg} " + ("RISER " if riser else "") + m["note"]
        if m["m"] > 0:
            els.append(Element("PIPE", m["size"], 0, m["m"], "V" if riser else "H", 1, note.strip()))
        nxt = rows[i + 1] if i + 1 < len(rows) else None
        end = m["end"]
        if end == "Bend":
            els.append(Element("DIRCHANGE", m["size"], 0, 0, "H", 1, f"{tg} end bend"))
            if nxt and nxt["size"] and nxt["size"] > m["size"]:  # the size steps up right after the bend
                els.append(Element("EXPANDER", m["size"], nxt["size"], 0, "H", 1, f"{tg} expander (size changes)"))
        elif end == "Lateral":
            els.append(Element("LATERAL", m["size"], m["to"] or m["size"], 0, "H", 1, f"{tg} end lateral"))
            els.append(Element("DIRCHANGE", m["size"], 0, 0, "H", 1,
                               f"{tg} single 45 deg elbow after the lateral"))  # one 45 deg elbow with every lateral
        elif end == "Expander":
            to = m["to"] or (nxt["size"] if nxt and nxt["size"] != m["size"] else 0)
            if to and to != m["size"]:
                els.append(Element("EXPANDER", m["size"], to, 0, "H", 1, f"{tg} end expander"))
            else:
                warns.append(
                    f"Run {run} member {L}: end fitting is Expander but no larger size is given (set 'Expand to NB').")
        elif nxt and nxt["size"] and m["size"] and nxt["size"] != m["size"]:
            els.append(Element("EXPANDER", m["size"], nxt["size"], 0, "H", 1, f"{tg} expander (size changes)"))
        if end in ("Expander",) and nxt and els and els[-1].kind == "EXPANDER" and nxt["size"] and nxt["size"] != els[
            -1].size_to:
            warns.append(
                f"Run {run} member {L} expands to {els[-1].size_to:g} NB but the next member is {nxt['size']:g} NB.")
    return els, warns


def esp_warnings(a, b):
    """Branch set A serves 1-3 or 1-4; set B must then start at 4 or 5."""
    if a in ("", "-") or b in ("", "-"):
        return []
    a1, a2 = (int(x) for x in a.split("-"));
    b1, b2 = (int(x) for x in b.split("-"))
    return [] if b1 == a2 + 1 else [
        f"ESP fields: branch set A serves {a} so set B should start at field {a2 + 1} (it serves {b})."]


def member_rows(df, run="A", esp="-", copies=1, pressure=False):
    """[(label, count, each_m, total_m)] for the length table, members 1, 2, 3 ... of one conveying pipe run."""
    out = []
    k = 0
    for _, r in df.iterrows():
        sz = _num(r.get("size"));
        ln = _num(r.get("length"))
        if sz <= 0 or ln <= 0:
            k += 1
            continue
        unit = r.get("unit") if r.get("unit") in RISER_UNITS else "m"
        m = ln * RISER_UNITS[unit]
        out.append(
            (f"{'Conveying line' if pressure else f'Conveying pipe run {run}'}{'' if copies <= 1 else (f' x {copies} lines' if pressure else f' x {copies} ({run}1 ... {run}{copies})')}, member {member_no(k)} ({'riser' if str(r.get('type')).lower().startswith('r') else 'pipe'}, {sz:g} NB)"
             + (f", ESP fields {esp}" if esp not in ("", "-") else ""), int(copies), m, m * int(copies)))
        k += 1
    return out


# ------------------------------------------------------------ upload: pipe routing / pipe program -> member table
RE_SIZE = re.compile(
    r"(?:\bDN\s*|\bNB\s*)(\d{2,3})\b|\b(\d{2,3})\s*(?:NB|DN)\b|\b(\d{1,2}(?:\.\d)?)\s*(?:\"|in\b|inch\b)\s*(?:NB|DIA|PIPE)",
    re.I)
RE_LEN = re.compile(
    r"(\d[\d,]*\.?\d*)\s*(ft|feet|foot|'|in\b|inch|\"|mm|cm|mtr|mtrs|metre|metres|meter|meters|m)(?![a-z])", re.I)
_RL_UNIT = {"ft": "ft", "feet": "ft", "foot": "ft", "'": "ft", "in": "in", "inch": "in", '"': "in", "mm": "mm",
            "cm": "cm",
            "m": "m", "mtr": "m", "mtrs": "m", "metre": "m", "metres": "m", "meter": "m", "meters": "m"}
_IN_TO_NB = {4: 100, 5: 125, 6: 150, 8: 200, 10: 250, 12: 300, 14: 350}
_PIPE_ALIAS = {
    "size": ["size", "size nb", "nb", "dn", "nominal size", "diameter", "pipe size", "size mm", "nb mm", "dia"],
    "length": ["length", "length m", "length mm", "length ft", "length mtr", "total length", "run length",
               "pipe length", "len", "l"],
    "unit": ["unit", "uom", "units"],
    "type": ["type", "pipe type", "member type", "kind", "orientation"],
    "end": ["end", "end fitting", "fitting", "at end", "end fittings", "bend", "ends"],
    "to_size": ["to nb", "expand to", "to size", "outlet size", "size to", "reducer to"],
    "note": ["note", "notes", "remarks", "remark", "description", "desc", "comments"],
}


def _rl_len(txt):
    """first length in a text -> (value, unit) with unit in ft/in/m/mm; mm [inch] pairs read as mm."""
    t = str(txt or "")
    pm = re.search(r"(\d[\d.,]*)\s*(?:mm)?\s*\[\s*(\d[\d.,]*)\s*[\"”]?\s*\]", t)
    if pm:
        try:
            return float(pm.group(1).replace(",", ".")), "mm"
        except ValueError:
            pass
    m = RE_LEN.search(t)
    if not m:
        return None
    try:
        v = float(m.group(1).replace(",", ""))
    except ValueError:
        return None
    u = _RL_UNIT[m.group(2).lower()]
    if u == "cm":
        v, u = v * 10.0, "mm"
    return v, u


def _rl_size(txt):
    m = RE_SIZE.search(str(txt or ""))
    if not m:
        return 0.0
    if m.group(1) or m.group(2):
        return float(m.group(1) or m.group(2))
    return float(_IN_TO_NB.get(int(float(m.group(3))), 0))


def _rl_end(txt):
    u = str(txt or "").upper()
    if re.search(r"EXPAND|REDUCER|STEP", u):
        return "Expander"
    if re.search(r"LATERAL|\bLAT\b", u):
        return "Lateral"
    if re.search(r"BEND|ELBOW|DIRECTION|\bDC\b|TURN|90", u):
        return "Bend"
    return None


def _rl_row(size, val, unit, text, end=None, typ=None, to=0.0):
    u = str(text or "").upper()
    typ = typ or ("Riser" if re.search(r"RISER|VERTICAL", u) else "Pipe")
    return dict(type=typ, size=float(size or 0), length=float(val), unit=unit if unit in RISER_UNITS else "m",
                end=end or _rl_end(text) or "None", to_size=float(to or 0), note=str(text or "").strip()[:60])


def read_pipe_table(df, default_size=0.0):
    """Pipe program as a table (Excel / CSV): find the header row, map size / length / unit / type / end / note columns."""
    df = df.copy()
    best = (0, 0, {})
    for r in range(min(len(df), 25)):
        mp = {}
        for c, v in enumerate(df.iloc[r].tolist()):
            if v is None or (isinstance(v, float) and pd.isna(v)):
                continue
            n = _norm(v)
            for f, al in _PIPE_ALIAS.items():
                if f not in mp and n in al:
                    mp[f] = c
        score = len(mp) + (2 if "length" in mp else 0) + (2 if "size" in mp else 0)
        if ("length" in mp or "size" in mp) and score > best[0]:
            best = (score, r, mp)
    _, hr, mp = best
    notecols = [c for c, v in enumerate(df.iloc[hr].tolist()) if mp and _norm(v) in _PIPE_ALIAS["note"]]
    rows, warns = [], []
    if not mp:  # no header: look for size / length in every cell text
        for _, r in df.iterrows():
            txt = " ".join(str(x) for x in r.tolist() if not (isinstance(x, float) and pd.isna(x)))
            ln = _rl_len(txt)
            if ln:
                rows.append(_rl_row(_rl_size(txt) or default_size, ln[0], ln[1], txt))
        return pd.DataFrame(rows, columns=MEMBER_COLS), [
            "No header row found: lengths were read from the text of each row."]
    hdr_len = _norm(df.iloc[hr, mp["length"]]) if "length" in mp else ""
    hdr_unit = "mm" if hdr_len.endswith(" mm") or hdr_len == "length mm" else ("ft" if hdr_len.endswith(" ft") else "m")
    last_size = default_size
    for r in range(hr + 1, len(df)):
        g = lambda f: (df.iloc[r, mp[f]] if f in mp else None)
        isn = lambda v: v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() in ("", "-")
        L = g("length")
        if isn(L):
            continue
        unit, val = hdr_unit, None
        if isinstance(L, (int, float)):
            val = float(L)
            if "unit" in mp and not isn(g("unit")):
                unit = _RL_UNIT.get(str(g("unit")).strip().lower(), unit)
        else:
            pl = _rl_len(L)
            if pl:
                val, unit = pl
            else:
                try:
                    val = float(str(L).replace(",", ""))
                except ValueError:
                    continue
        sz = g("size")
        if isn(sz):
            sz = last_size
        else:
            sz = float(sz) if isinstance(sz, (int, float)) else (
                        _rl_size(sz) or _num(re.sub(r"[^\d.]", "", str(sz)), 0.0))
        last_size = sz or last_size
        note = " ".join(str(df.iloc[r, c]) for c in notecols if not isn(df.iloc[r, c]))
        typ = None if isn(g("type")) else ("Riser" if str(g("type")).strip().lower().startswith(("r", "v")) else "Pipe")
        end = None
        if "end" in mp and not isn(g("end")):
            e_ = str(g("end"))
            end = _rl_end(e_) or ("None" if e_.strip().lower() in ("none", "no", "n") else None)
            if end is None and e_.strip().lower() in ("yes", "y", "1", "true"):
                end = "Bend"
        to = 0.0 if isn(g("to_size")) else _num(g("to_size"), 0.0)
        rows.append(_rl_row(sz or default_size, val, unit, note, end=end, typ=typ, to=to))
    if not rows:
        warns.append("A header row was found but no pipe lengths below it.")
    return pd.DataFrame(rows, columns=MEMBER_COLS), warns


# ---------------------------------------------------------------- pipe data bank (UCC pipe dimension table, inches)
# nominal size (NB mm) -> (nominal inch, {pipe type: (O.D., I.D.)}).  All dimensions are in inches.
PIPE_TYPES = {"IS1239": "Steel pipe IS:1239 (Heavy) / IS:3589, 9.5 mm thk", "IS1978": "Steel pipe IS:1978, 7.1 mm thk",
              "CI_BS1211": "Cast iron pipe BS:1211, Class D", "CI_IS1536": "Cast iron pipe IS:1536, Class D",
              "DURITE": "UCC Std Durite pipe", "NUVALOY": "UCC Std Nuvaloy pipe",
              "A53_STD": "Steel pipe ASTM A53, STD.WT", "A53_80": "Steel pipe ASTM A53, SCH. 80",
              "A53_40": "Steel pipe ASTM A53, SCH. 40"}
_PT = ("IS1239", "IS1978", "CI_BS1211", "CI_IS1536", "DURITE", "NUVALOY", "A53_STD", "A53_80", "A53_40")
_PD = {  # NB: (inch, [(OD, ID) or None for every type in _PT])
    80: (3, [(3.52, 3.14), (3.50, 2.94), (3.76, 3.16), (3.86, 3.06), (4.50, 2.91), None, (3.50, 3.07), (3.50, 2.90),
             (3.50, 3.07)]),
    100: (4, [(4.53, 4.10), (4.50, 3.94), (4.80, 4.10), (4.65, 3.82), (5.50, 4.00), (5.00, 4.04), (4.50, 4.03),
              (4.50, 3.83), (4.50, 4.03)]),
    125: (5, [(5.54, 5.12), (5.56, 5.00), (5.90, 5.12), (5.67, 4.80), (6.50, 5.00), (6.00, 5.00), (5.56, 5.05),
              (5.56, 4.81), (5.56, 5.05)]),
    150: (6, [(6.56, 6.13), (6.63, 6.07), (6.98, 6.12), (6.69, 5.78), (7.75, 6.00), (7.10, 6.00), (6.63, 6.07),
              (6.63, 5.76), (6.63, 6.07)]),
    175: (7, [(7.63, 6.84), None, (8.06, 7.00), (7.71, 6.76), (8.88, 7.00), (8.38, 7.00), None, None, None]),
    200: (8, [(8.63, 7.88), None, (9.14, 8.16), (8.74, 7.73), (9.63, 7.75), (9.05, 7.75), (8.63, 7.98), (8.63, 7.63),
              (8.63, 7.98)]),
    225: (9, [(9.63, 8.84), None, (10.27, 9.16), (9.72, 8.70), (11.00, 9.00), (10.33, 9.01), None, None, None]),
    250: (10, [(10.75, 10.02), None, (11.26, 10.16), (10.79, 9.68), (11.88, 10.00), (11.10, 9.96), (10.75, 10.02),
               (10.75, 9.56), (10.75, 10.02)]),
    300: (12, [(12.75, 12.00), None, (13.60, 12.40), (12.83, 11.64), (14.00, 12.00), (13.20, 11.96), (12.75, 12.00),
               (12.75, 11.38), (12.75, 11.94)]),
    350: (14, [(14.00, 13.25), None, (15.72, 14.42), (14.88, 13.59), (15.75, 14.00), (15.30, 13.80), (14.00, 13.25),
               (14.00, 12.50), (14.00, 13.12)]),
    400: (16, [(16.00, 15.21), None, (17.84, 16.46), (16.89, 15.51), None, None, (16.00, 15.25), (16.00, 14.31),
               (16.00, 15.00)]),
    450: (18, [(18.00, 17.21), None, (19.96, 18.48), (18.90, 17.43), None, None, (18.00, 17.25), (18.00, 16.12),
               (18.00, 16.88)]),
}
PIPE_DB = {nb: (inch, {t: d for t, d in zip(_PT, dims) if d}) for nb, (inch, dims) in _PD.items()}


def pipe_dims(nb, ptype):
    """(O.D., I.D.) in inches of a nominal size NB (mm) for a pipe type, or None."""
    return PIPE_DB.get(int(round(nb)), (0, {}))[1].get(ptype)


def nb_from_dims(od, id_=None, tol=0.06):
    """Nominal size NB (mm) from a printed O.D. (and I.D. when given) by searching the data bank; 0 when nothing is close."""
    best = None
    for nb, (_i, types) in PIPE_DB.items():
        for t, (o, i) in types.items():
            d = abs(o - od) + (abs(i - id_) if id_ else 0.0)
            if best is None or d < best[0]:
                best = (d, nb)
    if best and best[0] <= tol * (2 if id_ else 1):
        return best[1]
    near = min(_OD_TO_NB, key=lambda t: abs(t[0] - od))  # lined / rounded diameters: nearest nominal
    return near[1] if abs(near[0] - od) <= 1.0 else 0


_OD_TO_NB = [(4.5, 100), (5.56, 125), (6.63, 150), (8.63, 200), (10.75, 250), (12.75, 300), (14.0, 350), (16.0, 400),
             (18.0, 450), (20.0, 500)]


def read_pipe_schedule(items, all_codes=False):
    """Pipe schedule printout, two layouts:
         '# | I.D. In | O.D. In | LENGTH Ft'
         '# | MMBR CODE | I.D. | O.D. | LENGTH Ft | RISER Ft | 90 deg BENDS'      (codes Air / Branch / Convey ...)
       -> member rows (the file's pipe 3, 4, 5 ... become members 1, 2, 3 ...). Size from the outside diameter (8.63 in = DN200,
       10.75 = DN250, 12.75 = DN300, 14.0 = DN350). In the second layout only the 'Convey' rows are read unless all_codes is set
       (the rows left out are listed in df.attrs['skipped']). A member ends with a Bend (when the file shows 90 deg bends, or in the first
       layout always), an Expander where the next size is larger, and nothing on the last one; a member whose whole length is riser is a Riser."""
    lines = []
    for t in items:
        lines += str(t).splitlines()
    head = " ".join(lines[:10]).lower()
    # column order from the header text: I.D., O.D., LENGTH, RISER, BENDS (any that are present, in the order they appear)
    cols = sorted((head.find(k), f) for k, f in
                  (("i.d", "id"), ("o.d", "od"), ("length", "len"), ("riser", "riser"), ("bend", "bends"))
                  if head.find(k) >= 0)
    cols = [f for _, f in cols]
    has_b = "bends" in cols
    rows = []
    for ln in lines:
        m0 = re.match(r"^\s*(\d{1,3})\s*\|(.*)$", ln)
        if not m0:
            continue
        rest = m0.group(2)
        nums = [float(x) for x in re.findall(r"(?<![\w.])\d+\.\d+(?![\w.])", rest)]
        wm = re.search(r"[A-Za-z][A-Za-z]*", rest)
        code = wm.group(0) if wm else ""
        order = cols if len(cols) == len(nums) else {3: ["id", "od", "len"], 4: ["id", "od", "len", "riser"],
                                                     5: ["id", "od", "len", "riser", "bends"]}.get(len(nums))
        if not order or "od" not in order or "len" not in order:
            continue
        v = dict(zip(order, nums))
        rows.append(
            dict(no=int(m0.group(1)), code=code, od=v["od"], id=v.get("id"), ln=v["len"], riser=v.get("riser", 0.0),
                 bends=v.get("bends")))
    if len(rows) < 3:
        return None
    unit = "ft" if re.search(r"\bft\b", head) else (
        "mm" if re.search(r"\bmm\b", head) else ("m" if re.search(r"\b(m|mtr|meter)\b", head) else "ft"))
    skipped = []
    if not all_codes and any(r["code"] for r in rows):
        keep = [r for r in rows if r["code"].lower().startswith(("conv", "head"))]
        skipped = [f"#{r['no']} {r['code']} {r['ln']:g} {unit}" for r in rows if r not in keep]
        rows = keep or rows
    out = []
    for r in rows:
        nb = nb_from_dims(r["od"], r.get("id"))  # data bank first (O.D. and I.D.), then the nearest nominal size
        riser = r["riser"] > 0 and r["riser"] >= 0.999 * r["ln"]
        note = f"file pipe # {r['no']}" + (f" {r['code']}" if r["code"] else "") + f", O.D. {r['od']:g} in"
        if r["bends"]:
            note += f", 90 deg bends {r['bends']:g}"
        if r["riser"] and not riser:
            note += f", riser {r['riser']:g} {unit} of {r['ln']:g}"
        out.append(dict(type="Riser" if riser else "Pipe", size=float(nb), length=r["ln"], unit=unit,
                        end=("Bend" if (r["bends"] is None or r["bends"] > 0) else "None"), to_size=0.0, note=note))
    for i, r in enumerate(out):
        nxt = out[i + 1] if i + 1 < len(out) else None
        if nxt and nxt["size"] > r["size"] > 0 and (r["end"] == "None" or not has_b):
            r["end"] = "Expander";
            r["to_size"] = nxt["size"]  # (with a Bend the expander follows the bend automatically)
        elif not nxt and not has_b:
            r["end"] = "None"
    df = pd.DataFrame(out, columns=MEMBER_COLS)
    df.attrs["skipped"] = skipped
    return df


def read_pipe_text(items, default_size=0.0, all_codes=False):
    """Text snippets (PDF annotations / text lines / .txt lines) -> member rows. A snippet with a length becomes a member;
    a size seen on an earlier snippet carries forward; words such as direction change / lateral / expander set the end fitting."""
    sch = read_pipe_schedule(items, all_codes)
    if sch is not None:
        return sch
    rows, last = [], default_size
    for t in items:
        t = re.sub(r"\s+", " ", str(t)).strip()
        if not t:
            continue
        sx = re.search(r"(\d+(?:\.\d)?)\s*(?:inch|in\b|\")\s*to\s*(\d+(?:\.\d)?)\s*(?:inch|in\b|\")", t, re.I)
        nx = re.search(r"(\d{2,3})\s*(?:NB|DN)\s*to\s*(\d{2,3})\s*(?:NB|DN)", t, re.I)
        if (sx or nx) and re.search(r"EXPAND|REDUCER|STEP|CHANGE", t, re.I):  # 'size changed from 12 inch to 14 inch'
            to = float(_IN_TO_NB.get(int(float(sx.group(2))), 0)) if sx else float(nx.group(2))
            if rows:
                rows[-1]["end"] = "Expander";
                rows[-1]["to_size"] = to
            last = to or last
            continue
        sz = _rl_size(t)
        if sz:
            last = sz
        ln = _rl_len(t)
        end = _rl_end(t)
        if ln:
            rows.append(_rl_row(sz or last, ln[0], ln[1], t))
        elif end and rows and rows[-1]["end"] == "None":
            rows[-1]["end"] = end  # a separate 'direction change' label closes the pipe before it
            if end == "Expander":
                rows[-1]["to_size"] = 0.0
    return pd.DataFrame(rows, columns=MEMBER_COLS)


def read_pdf_texts(data):
    """Texts of a PDF in file order: annotations (Bluebeam / AutoCAD markups) first, then the page text."""
    import tempfile as _tf
    out, diag = [], []
    with _tf.NamedTemporaryFile(suffix=".pdf", delete=False) as f:
        f.write(data);
        path = f.name
    try:
        try:
            from pypdf import PdfReader
            rd = PdfReader(path)
            for pg in rd.pages:
                for ref in (pg.get("/Annots") or []):
                    try:
                        c = str(ref.get_object().get("/Contents", "") or "").strip()
                        if c:
                            out.append(c)
                    except Exception:
                        pass
            diag.append(f"pypdf annotations: {len(out)}")
            if not out:
                for pg in rd.pages:
                    out += [x for x in (pg.extract_text() or "").splitlines() if x.strip()]
                diag.append(f"pypdf page text lines: {len(out)}")
        except Exception as ex:
            diag.append(f"pypdf: {ex}")
        if not out:
            try:
                import pdfplumber
                with pdfplumber.open(path) as pdf:
                    for pg in pdf.pages:
                        out += [x for x in (pg.extract_text() or "").splitlines() if x.strip()]
                diag.append(f"pdfplumber lines: {len(out)}")
            except Exception as ex:
                diag.append(f"pdfplumber: {ex}")
        if not out:
            try:
                raw = open(path, "rb").read()
                for m in re.finditer(rb"/Contents\s*(<[0-9A-Fa-f\s]*>|\((?:\\.|[^\\()])*\))", raw):
                    s_ = _pdf_str_simple(m.group(1).decode("latin-1")).strip()
                    if s_:
                        out.append(s_)
                diag.append(f"raw annotation strings: {len(out)}")
            except Exception as ex:
                diag.append(f"raw: {ex}")
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass
    return out, diag


def _pdf_str_simple(tok):
    tok = tok.strip()
    if tok.startswith("<"):
        h = re.sub(r"[^0-9A-Fa-f]", "", tok)
        h += "0" * (len(h) % 2)
        b = bytes.fromhex(h)
        return b[2:].decode("utf-16-be", "ignore") if b[:2] == b"\xfe\xff" else b.decode("latin-1", "ignore")
    body = tok[1:-1].encode("latin-1", "ignore")
    body = re.sub(rb"\\([nrtbf()\\])",
                  lambda m: {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\f"}.get(m.group(1),
                                                                                                  m.group(1)), body)
    b = body
    return b[2:].decode("utf-16-be", "ignore") if b[:2] == b"\xfe\xff" else b.decode("latin-1", "ignore")


def read_pipe_file(name, data, default_size=0.0, all_codes=False):
    """(member DataFrame, notes) from an uploaded pipe routing / pipe program: .xlsx .xls .csv .txt .pdf"""
    ext = os.path.splitext(name)[1].lower()
    notes = []
    if ext in (".xlsx", ".xlsm", ".xls"):
        best, bw = None, []
        for sh, d in pd.read_excel(BytesIO(data), sheet_name=None, header=None).items():
            df, w = read_pipe_table(d, default_size)
            if best is None or len(df) > len(best[1]):
                best, bw = (sh, df), w
        if best is None:
            return pd.DataFrame(columns=MEMBER_COLS), ["The workbook is empty."]
        return best[1], [f"Sheet '{best[0]}'"] + bw
    if ext == ".csv":
        df, w = read_pipe_table(pd.read_csv(BytesIO(data), header=None, dtype=str, sep=None, engine="python"),
                                default_size)
        for c in ("length", "size"):
            pass
        return df, w
    if ext in (".txt", ".md"):
        return read_pipe_text(data.decode("utf-8", "ignore").splitlines(), default_size, all_codes), []
    if ext == ".pdf":
        items, diag = read_pdf_texts(data)
        df = read_pipe_text(items, default_size, all_codes)
        df.attrs["items"] = items
        notes = [f"{len(items)} text item(s) read from the PDF ({'; '.join(diag)})."]
        if df.attrs.get("skipped"):
            notes.append("Rows left out (only Convey and Header rows are read): " + "; ".join(
                df.attrs["skipped"]) + ". Tick the box above to read them too.")
        if not len(df):
            notes.append(
                "No lengths found in the PDF text. The markups may be drawn lines without text; type the lengths in the table below or in the member form.")
        else:
            notes.append(
                "PDF text has no guaranteed order: check the order, sizes and end fittings in the table before applying.")
        return df, notes
    return pd.DataFrame(columns=MEMBER_COLS), [f"File type {ext} is not supported (use .xlsx, .csv, .txt or .pdf)."]


def make_bytes(fn, suffix, proj, **kw):
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, "out" + suffix)
        fn(proj, path, **kw)
        with open(path, "rb") as f:
            return f.read()


# ======================================================================================
# BOTTOM ASH SLURRY conveying system (separate from Pressure and DEPAC; own rules and BOM)
# ======================================================================================
SL_BENDS = {"None": 0, "90 deg bend": 90, "45 deg bend": 45, "30 deg bend": 30}
SL_ITEMS = {"pump": "REFRENCE", "kgv": "REFRENCE", "wear": "170285-720", "bevbev": "1701-3250L",
            "bevsteel": "1701-3325L",
            "kgvconn": "1701-3349K", "inlet": "1701-3234-7L", "hh": "1701-3389"}


def _sl_inch(nb):
    return PIPE_DB.get(int(round(nb)), (None,))[0] or {100: 4, 125: 5, 150: 6, 200: 8, 250: 10, 300: 12, 350: 14,
                                                       400: 16}.get(int(round(nb)), int(round(nb / 25.4)))


def slurry_bom(nb=250.0, pumps=6, layout="single", moc="BASALT", route=(), kgv=True, wear_ft=6.0,
               hh_m=35.0, conn_m=12.0, ss_basis="L10", ss_div=10.0, copies=1):
    """Returns (rows, info). rows = list of dict(item_drawing, item_number, qty, desc, blank).
    layout: 'single' = every jet pump has its own line; 'paired' = 2 jet pumps join one line through a lateral.
    Every route member may carry its own pipe size ('size', NB mm; 0 = the main size nb)."""
    copies = max(1, int(copies or 1));
    pumps = max(1, int(pumps));
    inch = _sl_inch(nb)
    lines = pumps if layout == "single" else int(math.ceil(pumps / 2.0))
    laterals = lines if layout == "paired" else 0
    basalt = moc == "BASALT"
    per = OrderedDict()  # size -> dict(m, run, b90, b45, b30)
    pipe_m = 0.0
    for r in route:
        L = float(r.get("length") or 0) * RISER_UNITS.get(r.get("unit") or "m", 1.0)
        if L <= 0:
            continue
        sz = float(r.get("size") or 0) or float(nb)
        d = per.setdefault(sz, dict(m=0.0, run=0, b90=0, b45=0, b30=0))
        d["m"] += L;
        pipe_m += L
        d["run"] += 1 if L <= conn_m else int(math.ceil(L / conn_m - 1e-9))
        a = SL_BENDS.get(r.get("end") or "None", 0)
        if a:
            d["b%d" % a] += 1
        if (r.get("type") or "Pipe") == "Riser":
            d["b90"] += 2  # one 90 deg at the bottom and one at the top of every riser
    lines_all = lines * copies
    tot_m = pipe_m * lines_all
    bends = {a: sum(d["b%d" % a] for d in per.values()) for a in (90, 45, 30)}
    run_conn = sum(d["run"] for d in per.values())
    hh_line = int(pipe_m // hh_m) if hh_m > 0 else 0
    kgvs = pumps if kgv else 0  # one KGV for every jet pump, whatever the pipe
    info = dict(lines=lines_all, laterals=laterals * copies, pipe_m_line=pipe_m, pipe_m_total=tot_m, bends=bends,
                run_conn=run_conn, hh_line=hh_line, kgvs=kgvs, sizes=list(per))
    if tot_m <= 0:
        return [], info
    main = max(per, key=lambda k: per[k]["m"])  # the size with the most pipe (H-H connections)
    lining = " OF THICKNESS NOT LESS THAN 6 MM AND BASALT LINING OF MINIMUM 20 MM THICKNESS"
    rows = []

    def add(key, qty, desc, size=None, no=None, total=False):
        if not (isinstance(qty, str) or (qty and qty > 0)):
            return
        std = int(round(size if size else nb)) == 250
        num = SL_ITEMS.get(key, "") if (std or key in ("pump", "kgv")) else ""
        if no is not None:
            num = no
        rows.append(
            dict(item_drawing="", item_number=num, qty=(qty if (isinstance(qty, str) or total) else qty * copies),
                 desc=desc, blank=not num))

    sizes = sorted(per, key=lambda k: -per[k]["m"])
    for sz in sizes:
        n_ = _sl_inch(sz)
        if basalt:
            add("pipe", f"{int(math.ceil(per[sz]['m'] * lines_all))} M", f'{n_}"MS PIPES TO IS: 3589{lining}', sz)
        else:
            add("pipe", f"{int(math.ceil(per[sz]['m'] * lines_all))} M", f'{n_}" MS ERW PIPE IS 1239 / IS 3589', sz)
    for a, bkey in ((90, "b90"), (45, "b45"), (30, "b30")):
        for sz in sizes:
            n_ = _sl_inch(sz);
            q = per[sz][bkey] * lines
            if basalt:
                add("e%d" % a, q,
                    f'{n_}" ELBOW {a} DEG. CAST BASALT 5D, IS: 3589{lining}' if a == 90 else f'{n_}" ELBOW {a} DEG. CAST BASALT 5D,IS: 3589{lining}',
                    sz)
            else:
                add("e%d" % a, q, f'{n_}" {a} DEG. ELBOW, MS PIPE IS 3589', sz)
    add("pump", pumps, f'PUMP-JET PULSION, {inch}", 90 DEG INLET,', nb)
    add("kgv", kgvs, f'{inch}" KNIFE GATE VALVE WITH DEFLECTION CONE', nb)
    add("wear", pumps, f'{inch}", {int(wear_ft)}\'-0" LONG WEAR SECTION FOR JET PUMP' if float(
        wear_ft).is_integer() else f'{inch}", {wear_ft:g} FT LONG WEAR SECTION FOR JET PUMP', nb)
    add("bevbev", pumps, f'{inch}" PIPE CONNECTION, BEVEL TO BEVEL', nb)
    if not basalt:
        add("bevsteel", pumps, f'{inch}" PIPE CONNECTION, BEVEL TO STEEL', nb)
    kc = kgvs * 2
    if kc and basalt:
        add("kgvconn", kc, f'{inch}" 150# DRILLING FLG TO  KGV TO 150 # DRILLING FLG, TYPE - 71A,PNEUMATIC', nb)
    if not basalt:
        for sz in sorted(set(sizes) | {float(nb)}, key=lambda k: -per.get(k, {"m": 0})["m"]):
            per.setdefault(sz, dict(m=0.0, run=0, b90=0, b45=0, b30=0)) if False else None
            q = int(math.ceil(per.get(sz, {"m": 0})["m"] * lines_all / ss_div - 1e-9)) if ss_basis == "L10" else \
            per.get(sz, {"run": 0})["run"] * lines * copies
            q += kc * copies if sz == float(nb) else 0  # KGV connections share the same part
            add("kgvconn", q, f'{_sl_inch(sz)}" 150# DRILLING FLG TO  KGV TO 150 # DRILLING FLG, TYPE - 71A,PNEUMATIC',
                sz, total=True)
    if basalt:
        for sz in sorted(set(sizes) | {float(nb)}, key=lambda k: -per.get(k, {"m": 0})["m"]):
            d_ = per.get(sz, dict(run=0, b90=0, b45=0, b30=0))
            n_el = d_["b90"] + d_["b45"] + d_["b30"]  # a connection at the inlet and one at the outlet of every elbow
            add("bsltconn", (d_["run"] + 2 * n_el) * lines + (pumps if sz == float(nb) else 0),
                f'{_sl_inch(sz)}" CAST BASALT CONNECTION', sz, no="")
    add("lat", laterals,
        f'{inch}" LATERAL 45 DEG. CAST BASALT' if basalt else f'{inch}" LATERAL 45 DEG. MS PIPE IS 3589', nb, no="")
    add("inlet", pumps,
        '9" BEVEL-STEEL 150# CONNECTION' if int(round(nb)) == 250 else f'{inch}" BEVEL-STEEL 150# CONNECTION', nb)
    add("hh", hh_line * lines, f'{_sl_inch(main)}" PIPE CONNECTION N-N PLAIN TYPE H', main)
    return rows, info


def slurry_xlsx(rows, title="Bottom ash slurry conveying system - BOM"):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    wb = Workbook();
    ws = wb.active;
    ws.title = "BOM"
    head = ["Drawing Line Number", "Item Drawing", "Item Number", "Quantity", "Description"]
    ws.append([title]);
    ws["A1"].font = Font(bold=True, size=13);
    ws.append([])
    ws.append(head)
    thin = Side(style="thin", color="000000");
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in ws[3]:
        c.font = Font(bold=True);
        c.fill = PatternFill("solid", fgColor="FFCC99");
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, r in enumerate(rows, 1):
        ws.append([i, r["item_drawing"], r["item_number"], r["qty"], r["desc"]])
        for c in ws[ws.max_row]:
            c.border = bd
            if r["blank"]:
                c.fill = PatternFill("solid", fgColor="FFFF00")
        ws.cell(ws.max_row, 1).alignment = Alignment(horizontal="center")
        ws.cell(ws.max_row, 3).alignment = Alignment(horizontal="center")
        ws.cell(ws.max_row, 4).alignment = Alignment(horizontal="center")
    for col, w in zip("ABCDE", (12, 16, 20, 12, 110)):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[3].height = 32
    bio = BytesIO();
    wb.save(bio);
    return bio.getvalue()


def slurry_pdf(rows, meta, title="Bottom ash slurry conveying system - BOM"):
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    ss = getSampleStyleSheet();
    NAVY = colors.HexColor("#1F3A4D")
    H1 = ParagraphStyle("h1", parent=ss["Title"], fontName="Helvetica-Bold", fontSize=16, alignment=0, textColor=NAVY)
    BD = ParagraphStyle("bd", parent=ss["Normal"], fontName="Helvetica", fontSize=8.5, leading=11)
    bio = BytesIO()
    doc = SimpleDocTemplate(bio, pagesize=landscape(A4), leftMargin=12 * mm, rightMargin=12 * mm, topMargin=12 * mm,
                            bottomMargin=12 * mm, title=title)
    data = [["Drawing Line\nNumber", "Item Drawing", "Item Number", "Quantity", "Description"]]
    for i, r in enumerate(rows, 1):
        data.append([str(i), r["item_drawing"], r["item_number"], str(r["qty"]), Paragraph(r["desc"], BD)])
    t = Table(data, colWidths=[24 * mm, 26 * mm, 34 * mm, 22 * mm, 158 * mm], repeatRows=1)
    sty = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#FFCC99")), ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
           ("FONTSIZE", (0, 0), (-1, -1), 8.5), ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
           ("ALIGN", (0, 0), (3, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]
    for i, r in enumerate(rows, 1):
        if r["blank"]:
            sty.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#FFFF00")))
    t.setStyle(TableStyle(sty))
    story = [Paragraph(title, H1), Paragraph(meta, BD), Spacer(1, 6), t]
    doc.build(story);
    return bio.getvalue()


# ======================================================================================
# BA SLURRY PUMP system: centrifugal slurry pumps (in series) to the ash dyke / dewatering bin
# Separate BOM for each destination.  Own rules; Pressure, DEPAC and jet pump systems are not touched.
# ======================================================================================
BP_SIDES = ["Suction", "Discharge"]


def _bp_section(members, nb, basalt_len, conn_m):
    """Split one side (suction or discharge) into cast basalt (first basalt_len metres) and MS ERW.
    Returns per-size dict: bm, mm (metres), bconn, b90/b45/b30 (cast basalt elbows), m90/m45/m30 (MS elbows)."""
    out = OrderedDict();
    cum = 0.0

    def d(sz):
        return out.setdefault(sz, dict(bm=0.0, mm=0.0, bconn=0, b90=0, b45=0, b30=0, m90=0, m45=0, m30=0))

    for r in members:
        L = float(r.get("length") or 0) * RISER_UNITS.get(r.get("unit") or "m", 1.0)
        if L <= 0:
            continue
        sz = float(r.get("size") or 0) or float(nb)
        s0, s1 = cum, cum + L;
        cum = s1
        bpart = max(0.0, min(s1, basalt_len) - s0)
        x = d(sz);
        x["bm"] += bpart;
        x["mm"] += L - bpart
        if bpart > 1e-9:  # straight length < 12 m: 1 connection; longer: length / 12 m
            x["bconn"] += 1 if bpart <= conn_m else int(math.ceil(bpart / conn_m - 1e-9))
        bends = []
        a = SL_BENDS.get(r.get("end") or "None", 0)
        if a:
            bends.append((a, s1))
        if (r.get("type") or "Pipe") == "Riser":  # a riser has a 90 deg bend at the bottom and one at the top
            bends += [(90, s0), (90, s1)]
        for ang, pos in bends:
            x[("b" if pos <= basalt_len + 1e-9 else "m") + str(ang)] += 1
    return out


def _bp_totals_section(rows, nb, basalt_len, conn_m):
    """One side entered as total rows (in order along the pipe): each row = dict(size, length_m, e90, e45, e30, eb); eb = elbows in
    the cast basalt section (-1 = by length). The first basalt_len metres of the side are cast basalt."""
    out = OrderedDict();
    cum = 0.0
    for t in rows:
        L = float(t.get("length_m") or 0)
        if L <= 0:
            continue
        sz = float(t.get("size") or 0) or float(nb)
        x = out.setdefault(sz, dict(bm=0.0, mm=0.0, bconn=0, b90=0, b45=0, b30=0, m90=0, m45=0, m30=0))
        s0, s1 = cum, cum + L;
        cum = s1
        bpart = max(0.0, min(s1, basalt_len) - s0)
        x["bm"] += bpart;
        x["mm"] += L - bpart
        if bpart > 1e-9:
            x["bconn"] += 1 if bpart <= conn_m else int(math.ceil(bpart / conn_m - 1e-9))
        e = {90: int(t.get("e90") or 0), 45: int(t.get("e45") or 0), 30: int(t.get("e30") or 0)}
        tot_e = sum(e.values());
        eb = int(t.get("eb", -1))
        eb = int(round(tot_e * bpart / L)) if eb < 0 else eb
        left = min(eb, tot_e)
        for a in (90, 45, 30):  # cast basalt elbows first, the rest in MS ERW
            k = min(e[a], left);
            left -= k
            x["b%d" % a] += k;
            x["m%d" % a] += e[a] - k
    return out


def bapump_bom(nb=250.0, pumps=1, route=(), copies=1, totals=None, basalt_len=20.0, hh_m=35.0, conn_m=12.0, ss_div=10.0,
               ss_ms=True,
               pump_conn="SS", kgv_suc=True, kgv_dis=True):
    """BOM of one destination (ash dyke: pumps = N in series; dewatering bin: pumps = 1)."""
    copies = max(1, int(copies or 1));
    pumps = max(1, int(pumps))
    if totals:
        sec = {s: _bp_totals_section([t for t in totals if (t.get("side") or "Discharge") == s], nb, basalt_len, conn_m)
               for s in BP_SIDES}
    else:
        sec = {s: _bp_section([r for r in route if (r.get("side") or "Discharge") == s], nb, basalt_len, conn_m) for s
               in BP_SIDES}
    tot = OrderedDict()
    for s in BP_SIDES:
        for sz, x in sec[s].items():
            t = tot.setdefault(sz, dict(bm=0.0, mm=0.0, bconn=0, b90=0, b45=0, b30=0, m90=0, m45=0, m30=0))
            for k, v in x.items():
                t[k] += v
    total_m = sum(x["bm"] + x["mm"] for x in tot.values())
    info = dict(pumps=pumps, pipe_m=total_m * copies, basalt_m=sum(x["bm"] for x in tot.values()) * copies,
                ms_m=sum(x["mm"] for x in tot.values()) * copies, sizes=list(tot),
                elbows=sum(x[k] for x in tot.values() for k in ("b90", "b45", "b30", "m90", "m45", "m30")) * copies)
    if total_m <= 0:
        return [], info

    def first(side):
        for r in (totals if totals else route):
            if (r.get("side") or "Discharge") == side and float(r.get("length") or r.get("length_m") or 0) > 0:
                return float(r.get("size") or 0) or float(nb)
        return float(nb)

    s_suc, s_dis = first("Suction"), first("Discharge")
    lining = " OF THICKNESS NOT LESS THAN 6 MM AND BASALT LINING OF MINIMUM 20 MM THICKNESS"
    rows = OrderedDict()

    def add(key, qty, desc, size, no=None, total=False):
        if not (isinstance(qty, str) or (qty and qty > 0)):
            return
        std = int(round(size)) == 250
        num = SL_ITEMS.get(key, "") if (std or key in ("pump", "kgv")) else ""
        if no is not None:
            num = no
        q = qty if (isinstance(qty, str) or total) else qty * copies
        k = (num, desc)
        if k in rows and not isinstance(q, str):
            rows[k]["qty"] += q
        else:
            rows[k] = dict(item_drawing="", item_number=num, qty=q, desc=desc, blank=not num)

    sizes = sorted(tot, key=lambda k: -(tot[k]["bm"] + tot[k]["mm"]))
    for sz in sizes:
        n_ = _sl_inch(sz)
        if tot[sz]["bm"] > 0:
            add("pipe", f"{int(math.ceil(tot[sz]['bm'] * copies))} M", f'{n_}"MS PIPES TO IS: 3589{lining}', sz)
    for sz in sizes:
        n_ = _sl_inch(sz)
        if tot[sz]["mm"] > 0:
            add("pipe", f"{int(math.ceil(tot[sz]['mm'] * copies))} M", f'{n_}" MS ERW PIPE IS 1239 / IS 3589', sz)
    for a in (90, 45, 30):
        for sz in sizes:
            n_ = _sl_inch(sz)
            add("e", tot[sz]["b%d" % a],
                f'{n_}" ELBOW {a} DEG. CAST BASALT 5D, IS: 3589{lining}' if a == 90 else f'{n_}" ELBOW {a} DEG. CAST BASALT 5D,IS: 3589{lining}',
                sz)
    for a in (90, 45, 30):
        for sz in sizes:
            add("e", tot[sz]["m%d" % a], f'{_sl_inch(sz)}" {a} DEG. ELBOW, MS PIPE IS 3589', sz)
    add("pump", pumps, f'CENTRIFUGAL SLURRY PUMP, {_sl_inch(s_suc)}" SUCTION x {_sl_inch(s_dis)}" DISCHARGE', s_dis)
    pc = "STEEL TO STEEL" if pump_conn == "SS" else "STEEL TO CAST BASALT"
    add("pconn", pumps, f'{_sl_inch(s_suc)}" PIPE CONNECTION, {pc} (PUMP INLET)', s_suc, no="")
    add("pconn", pumps, f'{_sl_inch(s_dis)}" PIPE CONNECTION, {pc} (PUMP OUTLET)', s_dis, no="")
    kdesc = lambda sz: f'{_sl_inch(sz)}" KNIFE GATE VALVE WITH DEFLECTION CONE'
    kfl = lambda sz: f'{_sl_inch(sz)}" 150# DRILLING FLG TO  KGV TO 150 # DRILLING FLG, TYPE - 71A,PNEUMATIC'
    if kgv_suc:
        add("kgv", 1, kdesc(s_suc), s_suc);
        add("kgvconn", 2, kfl(s_suc), s_suc)  # manual KGV on the pump suction
    if kgv_dis:
        add("kgv", pumps, kdesc(s_dis), s_dis);
        add("kgvconn", 2 * pumps, kfl(s_dis), s_dis)  # one KGV at every pump discharge
    for sz in sorted(set(sizes), key=lambda k: -tot[k]["bm"]):
        x = tot[sz]
        n_el = x["b90"] + x["b45"] + x["b30"]  # a connection at the inlet and at the outlet of every cast basalt elbow
        add("bc", x["bconn"] + 2 * n_el, f'{_sl_inch(sz)}" CAST BASALT CONNECTION', sz, no="")
    if ss_ms:
        for sz in sizes:
            if tot[sz]["mm"] > 0:
                add("kgvconn", int(math.ceil(tot[sz]["mm"] * copies / ss_div - 1e-9)), kfl(sz), sz, total=True)
    main = max(tot, key=lambda k: tot[k]["bm"] + tot[k]["mm"])
    add("hh", int(total_m // hh_m) if hh_m > 0 else 0, f'{_sl_inch(main)}" PIPE CONNECTION N-N PLAIN TYPE H', main)
    return list(rows.values()), info


def bapump_xlsx(cases, title="BA slurry pump system - BOM"):
    """cases = [(sheet name, rows)] -> one sheet per destination."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    wb = Workbook();
    wb.remove(wb.active)
    thin = Side(style="thin", color="000000");
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    for name, rows in cases:
        ws = wb.create_sheet(name[:31])
        ws.append([f"{title} - {name}"]);
        ws["A1"].font = Font(bold=True, size=13);
        ws.append([])
        ws.append(["Drawing Line Number", "Item Drawing", "Item Number", "Quantity", "Description"])
        for c in ws[3]:
            c.font = Font(bold=True);
            c.fill = PatternFill("solid", fgColor="FFCC99");
            c.border = bd
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows, 1):
            ws.append([i, r["item_drawing"], r["item_number"], r["qty"], r["desc"]])
            for c in ws[ws.max_row]:
                c.border = bd
                if r["blank"]:
                    c.fill = PatternFill("solid", fgColor="FFFF00")
            for col in (1, 3, 4):
                ws.cell(ws.max_row, col).alignment = Alignment(horizontal="center")
        for col, w in zip("ABCDE", (12, 16, 20, 12, 110)):
            ws.column_dimensions[col].width = w
        ws.row_dimensions[3].height = 32
    bio = BytesIO();
    wb.save(bio);
    return bio.getvalue()


def bapump_pdf(cases, meta, title="BA slurry pump system - BOM"):
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
    ss = getSampleStyleSheet();
    NAVY = colors.HexColor("#1F3A4D")
    H1 = ParagraphStyle("h1", parent=ss["Title"], fontName="Helvetica-Bold", fontSize=15, alignment=0, textColor=NAVY)
    BD = ParagraphStyle("bd", parent=ss["Normal"], fontName="Helvetica", fontSize=8.5, leading=11)
    bio = BytesIO()
    doc = SimpleDocTemplate(bio, pagesize=landscape(A4), leftMargin=12 * mm, rightMargin=12 * mm, topMargin=12 * mm,
                            bottomMargin=12 * mm, title=title)
    story = []
    for n, (name, rows) in enumerate(cases):
        if n:
            story.append(PageBreak())
        data = [["Drawing Line\nNumber", "Item Drawing", "Item Number", "Quantity", "Description"]]
        for i, r in enumerate(rows, 1):
            data.append([str(i), r["item_drawing"], r["item_number"], str(r["qty"]), Paragraph(r["desc"], BD)])
        t = Table(data, colWidths=[24 * mm, 26 * mm, 34 * mm, 22 * mm, 158 * mm], repeatRows=1)
        sty = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#FFCC99")),
               ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
               ("FONTSIZE", (0, 0), (-1, -1), 8.5), ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
               ("ALIGN", (0, 0), (3, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]
        for i, r in enumerate(rows, 1):
            if r["blank"]:
                sty.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#FFFF00")))
        t.setStyle(TableStyle(sty))
        story += [Paragraph(f"{title} - {name}", H1), Paragraph(meta, BD), Spacer(1, 6), t]
    doc.build(story);
    return bio.getvalue()


# ------------------------------------------------------------ page + state
BANNER_SVG = """<svg xmlns="http://www.w3.org/2000/svg" width="1040" height="130" viewBox="0 0 1040 130">
<defs>
<linearGradient id="bg" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#062f57"/><stop offset=".55" stop-color="#0b5f9a"/><stop offset="1" stop-color="#1fa3b8"/></linearGradient>
<linearGradient id="pp" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#e8f0f6"/><stop offset=".45" stop-color="#9db3c5"/><stop offset="1" stop-color="#4d6579"/></linearGradient>
<linearGradient id="sl" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#6f879b"/><stop offset=".4" stop-color="#e6eef4"/><stop offset="1" stop-color="#5c7488"/></linearGradient>
</defs>
<rect width="1040" height="130" fill="url(#bg)"/>
<g opacity=".12" stroke="#fff" stroke-width="1"><path d="M0 20H1040M0 45H1040M0 70H1040M0 95H1040M0 120H1040"/></g>
<g fill="none" stroke-linejoin="round" stroke-linecap="butt">
<path d="M470 100H640V42H780V100H900" stroke="#2b3f50" stroke-width="22"/>
<path d="M470 100H640V42H780V100H900" stroke="url(#pp)" stroke-width="18"/>
<path d="M470 96H640V38H780V96H900" stroke="#fff" stroke-opacity=".35" stroke-width="3"/>
</g>
<g fill="#3d566b" stroke="#1d2f3d" stroke-width="1.5">
<rect x="520" y="86" width="9" height="28" rx="1"/><rect x="700" y="28" width="9" height="28" rx="1"/><rect x="845" y="86" width="9" height="28" rx="1"/>
<rect x="633" y="40" width="14" height="14" rx="2" fill="#ffd54a"/><rect x="773" y="86" width="14" height="14" rx="2" fill="#ffd54a"/>
</g>
<g><rect x="910" y="18" width="60" height="100" fill="url(#sl)" stroke="#2b3f50" stroke-width="2"/>
<path d="M910 18Q940 -6 970 18Z" fill="#c9d7e2" stroke="#2b3f50" stroke-width="2"/>
<rect x="898" y="92" width="14" height="16" fill="#3d566b"/><rect x="920" y="118" width="40" height="8" fill="#2b3f50"/></g>
<g fill="#ffd54a" opacity=".9"><circle cx="560" cy="100" r="3"/><circle cx="590" cy="100" r="3"/><circle cx="670" cy="42" r="3"/><circle cx="740" cy="42" r="3"/><circle cx="820" cy="100" r="3"/><circle cx="870" cy="100" r="3"/></g>
<text x="28" y="62" font-family="Arial,Helvetica,sans-serif" font-size="40" font-weight="700" fill="#fff" letter-spacing="1.5">PIPING BOM</text>
<text x="28" y="96" font-family="Arial,Helvetica,sans-serif" font-size="24" font-weight="400" fill="#bfe6ff" letter-spacing="2">@@SUB@@</text>
<rect x="28" y="106" width="150" height="3" fill="#ffd54a"/>
</svg>"""

import base64

st.set_page_config(page_title="Piping BOM", page_icon="\U0001F527", layout="wide", initial_sidebar_state="expanded")
st.markdown("""
<style>
:root{--nav:#00a2d4;--navd:#005b8e;--bar:#0b4f94;--pan:#d3e3f3;--panb:#8db2d6;--ink:#10304f}
html,body,[class*="css"],.stApp{font-family:Arial,Helvetica,sans-serif;font-size:15px}
.stApp{background:linear-gradient(135deg,#dbe8f4 0%,#a3c8ee 55%,#62a6ee 100%);background-attachment:fixed;color:var(--ink)}
[data-testid="stHeader"]{background:transparent !important;pointer-events:none}
[data-testid="stHeader"] *{pointer-events:auto}
[data-testid="stToolbarActions"],[data-testid="stMainMenu"],[data-testid="stAppDeployButton"],[data-testid="stStatusWidget"],.stDeployButton{display:none !important}
[data-testid="stSidebarCollapsedControl"],[data-testid="stExpandSidebarButton"]{display:flex !important;visibility:visible !important;opacity:1 !important;z-index:999999 !important}
[data-testid="stSidebarCollapsedControl"] button,[data-testid="stExpandSidebarButton"],[data-testid="stSidebarCollapseButton"] button,[data-testid="stSidebarCollapseButton"]{background:linear-gradient(#2f86d6,#0b5aa6) !important;border:1px solid #0b4f94 !important;border-radius:4px !important;color:#fff !important}
[data-testid="stSidebarCollapsedControl"] svg,[data-testid="stExpandSidebarButton"] svg,[data-testid="stSidebarCollapseButton"] svg{fill:#fff !important;color:#fff !important}
.block-container{padding:.9rem 1.3rem 1.6rem 1.3rem;max-width:100% !important;margin:0 !important;background:transparent !important;box-shadow:none !important}
[data-testid="stVerticalBlock"]{gap:.9rem}
[data-testid="stHorizontalBlock"]{gap:.5rem}
h1,h2,h3,h4{color:var(--ink);font-size:15px;margin:0;padding:0}
[data-testid="stTooltipIcon"]{display:none}
[data-testid="stCaptionContainer"]{font-size:13px;font-weight:700;color:var(--ink);margin:0}
hr{display:none}
/* title bars */
.ptitle{background:linear-gradient(#0d62a8,#00457a);color:#fff;font-weight:700;font-size:15px;padding:6px 12px;margin:10px 0 8px 0;border-radius:2px}
[data-testid="stExpander"]{margin:10px 0 12px 0 !important}
.rd{font-size:13px;color:#2c4a68;margin:0}
[data-testid="stAppViewContainer"]{max-width:1360px;width:100%;margin:0 auto !important;box-shadow:0 0 22px rgba(0,40,90,.30)}
[data-testid="stMain"],section.main{flex:1 1 auto;min-width:0;background:linear-gradient(180deg,#f7fbff 0%,#e6f0fa 100%) !important}
[class*="st-key-sl_ins"] button,[class*="st-key-sl_del"] button{padding:0 6px !important;min-width:0 !important;width:100% !important;font-size:13px !important;color:#fff !important;display:flex !important;visibility:visible !important}
[class*="st-key-sl_ins"] button{background:linear-gradient(#4cc26a,#1f8f3d) !important;border:1px solid #166a2d !important}
[class*="st-key-sl_del"] button{background:linear-gradient(#ef6a5f,#c0392b) !important;border:1px solid #8e2a20 !important}
/* compact sidebar */
[data-testid="stSidebarUserContent"]{padding:.3rem .5rem .5rem .5rem !important}
[data-testid="stSidebarHeader"]{height:1.6rem !important;padding:0 .4rem !important;margin:0 !important}
[data-testid="stSidebar"] [data-testid="stVerticalBlock"]{gap:.75rem !important}
[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p,[data-testid="stSidebar"] label p{font-size:12.5px !important;line-height:1.25}
[data-testid="stSidebar"] .stTextInput input,[data-testid="stSidebar"] [data-testid="stNumberInput"] input{font-size:13px !important;height:28px !important;min-height:28px !important;padding:2px 6px !important}
[data-testid="stSidebar"] [data-testid="stNumberInput"] button{height:26px !important}
[data-testid="stSidebar"] div[data-baseweb="select"]>div{min-height:28px !important;font-size:13px !important}
[data-testid="stSidebar"] [data-testid="stRadio"] label,[data-testid="stSidebar"] [data-testid="stCheckbox"] label{min-height:0 !important;padding:0 !important;margin:0 !important}
[data-testid="stSidebar"] [data-testid="stRadio"] label p,[data-testid="stSidebar"] [data-testid="stCheckbox"] label p{font-size:12.5px !important;line-height:1.25 !important}
[data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"]{gap:.5rem !important}
[data-testid="stSidebar"] [data-testid="stExpander"]{margin:4px 0 !important}
[data-testid="stSidebar"] [data-testid="stExpander"] summary{padding:.25rem .5rem !important}
[data-testid="stSidebar"] [data-testid="stExpander"] summary p{font-size:12.5px !important}
[data-testid="stSidebar"] .stButton>button,[data-testid="stSidebar"] .stDownloadButton>button{height:28px !important;min-height:28px !important;font-size:12.5px !important;padding:0 10px !important}
.brand{font-size:15px !important;padding:5px 9px !important;margin-bottom:8px !important}

/* 3D sidebar controls (classes are added by the small script below, whatever the Streamlit version) */
.popt{display:flex !important;align-items:center;padding:2px 4px !important;margin:0 0 8px 0 !important;background:none !important;border:none !important;box-shadow:none !important;cursor:pointer}
.popt,.popt *{font-size:14px !important;font-weight:500 !important;color:#10304f !important;background:transparent;text-shadow:none}
.popt.psel,.popt.psel *{font-weight:700 !important;color:#0b3b66 !important}
.phead{display:block !important;background:linear-gradient(#1fb0e6 0%,#0a86bb 55%,#066b9a 100%) !important;border:1px solid #045a80;border-radius:5px;padding:4px 10px !important;margin:18px 0 10px 0 !important;box-shadow:inset 0 1px 0 rgba(255,255,255,.55),0 2px 3px rgba(0,40,90,.25);width:100%;box-sizing:border-box}
.phead,.phead *{color:#fff !important;font-weight:700 !important;font-size:13px !important;text-transform:uppercase;letter-spacing:.05em;text-shadow:0 1px 1px rgba(0,0,0,.45)}
[data-testid="stSidebar"] .stTextInput input,[data-testid="stSidebar"] [data-testid="stNumberInput"] input,[data-testid="stSidebar"] div[data-baseweb="select"]>div{border:1px solid #8db2d6 !important;border-radius:6px !important;box-shadow:inset 0 2px 4px rgba(0,40,90,.18) !important}
[data-testid="stSidebar"] [data-testid="stNumberInput"] button{border-radius:5px !important;background:linear-gradient(#ffffff,#d6e4f3) !important;border:1px solid #8db2d6 !important;box-shadow:0 1px 2px rgba(0,40,90,.25) !important}
/* sidebar */
[data-testid="stSidebar"]{background:var(--pan);border-right:1px solid var(--panb);}
[data-testid="stSidebar"][aria-expanded="true"]{min-width:250px !important;max-width:250px !important;width:250px !important}
[data-testid="stSidebar"] .block-container,[data-testid="stSidebarUserContent"]{padding:.5rem .6rem}
.brand{background:linear-gradient(#0d62a8,#00457a);color:#fff;padding:7px 11px;border-radius:2px;font-weight:700;font-size:17px;letter-spacing:.03em;margin-bottom:6px}
.brand span{font-weight:400;font-size:11px;opacity:.85;margin-left:6px;text-transform:uppercase}
/* top strip */
.bigimg{margin:0 0 6px 0;border-bottom:4px solid var(--nav);line-height:0}
.bigimg img{width:100%;height:auto;display:block}
.bigtitle{background:linear-gradient(#0d62a8,#00457a);color:#fff;text-align:center;font-weight:700;font-size:36px;letter-spacing:.04em;padding:18px 12px;margin:0 0 6px 0;border-radius:2px;border-bottom:4px solid var(--nav);text-shadow:0 1px 2px rgba(0,0,0,.35)}
.topbar{display:flex;flex-wrap:wrap;align-items:center;gap:6px 14px;background:var(--bar);color:#fff;padding:6px 12px;font-size:14px;font-weight:700;border-radius:2px}
.topbar .t{font-size:18px;letter-spacing:.03em;margin-right:6px}
.topbar .f b{font-weight:700;margin-right:4px}
.topbar .f i{font-style:normal;background:#fff;color:#000;padding:2px 9px;border-radius:2px;font-weight:600;display:inline-block;min-width:40px}
/* KPI strip */
[data-testid="stMetric"]{background:var(--pan);border:1px solid var(--panb);padding:5px 10px;border-radius:2px}
[data-testid="stMetricLabel"]{font-size:13px;color:#2c4a68;text-transform:none}
[data-testid="stMetricLabel"] p{font-size:13px}
[data-testid="stMetricValue"]{font-size:20px;font-weight:700;color:var(--ink)}
/* nav tabs */
.stTabs{position:relative;z-index:5}
[data-baseweb="tab-list"],[role="tablist"]{gap:10px !important;background:transparent !important;padding:10px 6px 0 6px !important;border-bottom:5px solid #064a82 !important;border-radius:0 !important}
.ptab{height:44px !important;min-width:150px;padding:0 26px !important;margin:0 5px 0 0 !important;background:linear-gradient(#4fd0f4 0%,#1ab0e0 45%,#0888b8 55%,#066a98 100%) !important;border:1px solid #045079 !important;border-bottom:none !important;border-radius:10px 10px 0 0 !important;box-shadow:inset 0 2px 0 rgba(255,255,255,.7),inset 0 -3px 4px rgba(0,0,0,.22),2px 0 4px rgba(0,40,90,.3) !important;transition:filter .12s,transform .12s;cursor:pointer;display:inline-flex !important;align-items:center;justify-content:center}
.ptab,.ptab *{color:#fff !important;font-size:15px !important;font-weight:700 !important;text-shadow:0 1px 2px rgba(0,0,0,.55)}
.ptab *{margin:0 !important;background:transparent !important;border:none !important;box-shadow:none !important}
.ptab:hover{filter:brightness(1.15);transform:translateY(-2px)}
.ptab.psel{background:linear-gradient(#ff9a3c 0%,#f57c00 48%,#d96600 52%,#b85400 100%) !important;height:48px !important;margin-top:-4px !important;border-color:#8a3e00 !important;box-shadow:inset 0 2px 0 rgba(255,255,255,.55),inset 0 -3px 5px rgba(0,0,0,.3),0 -3px 8px rgba(0,40,90,.35) !important}
.phide{display:none !important}
[data-baseweb="tab-panel"]{background:var(--pan);border:1px solid var(--panb);border-top:none;padding:.9rem 1rem;box-shadow:inset 0 3px 6px rgba(0,40,90,.12)}
/* widgets */
[data-testid="stWidgetLabel"] p,label p{font-size:14px;margin:0 0 2px 0;color:var(--ink)}
[data-testid="stNumberInput"] input,[data-testid="stTextInput"] input{font-size:15px;height:34px;min-height:34px;padding:3px 8px;border-radius:2px;background:#fff}
[data-testid="stNumberInput"] button{height:32px}
div[data-baseweb="select"]>div{min-height:34px;font-size:15px;border-radius:2px}
.stButton>button,.stDownloadButton>button{min-height:34px;height:34px;padding:0 16px;font-size:14.5px;font-weight:700;border-radius:3px;border:1px solid #0b4f94;background:linear-gradient(#2f86d6,#0b5aa6);color:#fff}
.stButton>button:hover,.stDownloadButton>button:hover{background:linear-gradient(#4a9be6,#1468b8);color:#fff;border-color:#0b4f94}
.stButton>button[kind="primary"]{background:linear-gradient(#f6a21a,#d9820a);border-color:#b86d06}
[data-testid="stCheckbox"] label p{font-size:14.5px}
[data-testid="stRadio"] label p{font-size:14.5px}
[data-testid="stExpander"]{background:var(--pan);border:1px solid var(--panb);border-radius:2px}
[data-testid="stExpander"] summary{padding:5px 10px;font-weight:700;font-size:15px;background:linear-gradient(#0d62a8,#00457a);color:#fff}
[data-testid="stExpander"] summary p,[data-testid="stExpander"] summary svg{color:#fff;font-size:15px}
[data-testid="stExpanderDetails"]{padding:.4rem .6rem}
[data-testid="stDataFrame"],[data-testid="stDataEditor"]{border:1px solid var(--panb);border-radius:2px}
[data-testid="stAlert"]{padding:.4rem .7rem;border-radius:2px;font-size:14.5px}
[data-testid="stFileUploaderDropzone"]{padding:.4rem .6rem;background:#eaf2fa;border:1px dashed #0b5aa6;border-radius:2px}
[data-testid="stFileUploaderDropzone"] small{display:none}
/* ---- readable in dark mode too: force a light, high-contrast UI ---- */
:root,.stApp,[data-testid="stAppViewContainer"],[data-testid="stSidebar"]{color-scheme:light !important}
.stApp,.stApp p,.stApp label,.stApp li,.stApp [data-testid="stMarkdownContainer"],[data-testid="stSidebar"] *{color:#10304f}
.ptitle,.brand,.phead,.phead *,.ptab,.ptab *,[data-testid="stExpander"] summary,[data-testid="stExpander"] summary *,.stButton>button,.stDownloadButton>button,.topbar{color:#fff !important}
input,textarea,[data-baseweb="input"] input{color:#10304f !important;-webkit-text-fill-color:#10304f !important;background:#fff !important;caret-color:#10304f}
input::placeholder,textarea::placeholder{color:#6b86a3 !important;-webkit-text-fill-color:#6b86a3 !important;opacity:1}
[data-testid="stNumberInput"] div[data-baseweb="input"],[data-testid="stTextInput"] div[data-baseweb="input"]{background:#fff !important;border:1px solid #8db2d6 !important}
[data-testid="stNumberInput"] button{background:linear-gradient(#fff,#d6e4f3) !important;border:1px solid #8db2d6 !important}
[data-testid="stNumberInput"] button,[data-testid="stNumberInput"] button svg{color:#10304f !important;fill:#10304f !important}
div[data-baseweb="select"]>div,div[data-baseweb="select"] div{background-color:#fff !important;color:#10304f !important;-webkit-text-fill-color:#10304f !important}
div[data-baseweb="select"] svg{fill:#10304f !important;color:#10304f !important}
div[data-baseweb="popover"] ul,div[data-baseweb="popover"] li,div[data-baseweb="menu"],div[data-baseweb="menu"] li{background:#fff !important;color:#10304f !important}
div[data-baseweb="popover"] li:hover,div[data-baseweb="menu"] li:hover{background:#d3e3f3 !important}
[data-testid="stCheckbox"] label>span:first-child{background:#fff !important;border:2px solid #0b6cb0 !important;border-radius:3px}
[data-testid="stCheckbox"] label:has(input:checked)>span:first-child{background:#0b6cb0 !important}
[data-testid="stCheckbox"] label:has(input:checked)>span:first-child svg{fill:#fff !important;color:#fff !important}
[data-testid="stMetricValue"],[data-testid="stMetricLabel"],[data-testid="stMetricLabel"] p{color:#10304f !important}
[data-testid="stAlert"] *{color:#10304f !important}
[data-testid="stFileUploaderDropzone"] *{color:#10304f !important}
/* ---- second pass: no black / dark surfaces anywhere ---- */
html,body{color-scheme:light only !important;background:#dbe8f4 !important}
[data-baseweb="input"],[data-baseweb="base-input"],[data-baseweb="textarea"]{background:#fff !important;border:1px solid #8db2d6 !important;box-shadow:none !important;border-radius:4px !important}
[data-baseweb="input"] *,[data-baseweb="base-input"] *{background-color:#fff !important}
[data-baseweb="select"],[data-baseweb="select"] *,[data-testid="stSelectbox"] *{background-color:#fff !important;color:#10304f !important;-webkit-text-fill-color:#10304f !important;border-color:#8db2d6 !important;box-shadow:none !important}
[data-baseweb="select"] svg,[data-baseweb="select"] svg *,[data-testid="stNumberInput"] svg,[data-testid="stNumberInput"] svg *{fill:#10304f !important;color:#10304f !important;stroke:none !important}
[data-baseweb="select"]>div{border:1px solid #8db2d6 !important;border-radius:4px !important}
[data-baseweb="popover"],[data-baseweb="popover"] *,[data-baseweb="menu"],[data-baseweb="menu"] *{background-color:#fff !important;color:#10304f !important}
[data-baseweb="popover"] li:hover,[data-baseweb="popover"] li[aria-selected="true"]{background-color:#d3e3f3 !important}
[data-testid="stNumberInput"] button{background:linear-gradient(#fff,#d6e4f3) !important;border:1px solid #8db2d6 !important}
.stButton>button,.stButton>button *,.stDownloadButton>button,.stDownloadButton>button *{color:#fff !important;-webkit-text-fill-color:#fff !important}
[data-testid="stCheckbox"] label>span:first-child,[data-testid="stCheckbox"] label>div:first-child:not(:last-child){background-color:#fff !important;border:2px solid #0b6cb0 !important;border-radius:3px}
[data-testid="stCheckbox"] label:has(input:checked)>span:first-child,[data-testid="stCheckbox"] label:has(input:checked)>div:first-child:not(:last-child){background-color:#0b6cb0 !important}
[data-testid="stDataFrame"],[data-testid="stDataEditor"],[data-testid="stDataFrame"] iframe{background:#fff !important;color-scheme:light !important}
[data-testid="stExpander"],[data-testid="stExpanderDetails"]{background:#d3e3f3 !important}
[data-baseweb="tab-panel"]{background:#d3e3f3 !important}
/* ---- third pass: dark wrappers, rims and shadows ---- */
[data-testid="stTextInputRootElement"],[data-testid="stNumberInputContainer"],[data-testid="stSelectbox"]>div>div,[data-testid="stTextInput"]>div>div,[data-testid="stNumberInput"]>div>div{background:#fff !important;border:1px solid #8db2d6 !important;box-shadow:none !important;outline:none !important;border-radius:5px !important}
[data-testid="stNumberInputContainer"]>div,[data-testid="stNumberInputContainer"] [data-baseweb="input"],[data-testid="stNumberInputContainer"] [data-baseweb="base-input"]{background:#fff !important;border:none !important;box-shadow:none !important}
[data-testid="stNumberInputStepDown"],[data-testid="stNumberInputStepUp"]{background:linear-gradient(#fff,#d6e4f3) !important;border:none !important;border-left:1px solid #8db2d6 !important;box-shadow:none !important;color:#10304f !important}
[data-testid="stSidebar"] input,[data-testid="stSidebar"] [data-baseweb] {box-shadow:none !important}
[data-testid="stSidebar"] .stTextInput input,[data-testid="stSidebar"] [data-testid="stNumberInput"] input,[data-testid="stSidebar"] div[data-baseweb="select"]>div{border:none !important;box-shadow:none !important}
[data-testid="stSidebar"] [data-testid="stNumberInput"] button{border:none !important;border-left:1px solid #8db2d6 !important;border-radius:0 !important;box-shadow:none !important}
[data-testid="stSidebar"],[data-testid="stSidebarContent"],[data-testid="stSidebarUserContent"]{background:#d3e3f3 !important}
</style>""", unsafe_allow_html=True)


def _note(t):
    st.markdown(f'<div class="rd">{_html.escape(str(t))}</div>', unsafe_allow_html=True)


def _title(t):
    st.markdown(f'<div class="ptitle">{_html.escape(str(t))}</div>', unsafe_allow_html=True)


# compact UI: titles become blue title bars; explanatory notes, info boxes and dividers are not shown
st.subheader = _title
st.header = _title
st.info = lambda *a, **k: None
st.caption = lambda *a, **k: None
st.divider = lambda *a, **k: None

S = st.session_state
S.setdefault("ver", 0)
S.setdefault("nshow_a", 1);
S.setdefault("nshow_b", 1)
for k, v in dict(name="Piping route", system="PRESSURE", ejs_ci=0.0, ej_mode="THERMAL", temp_f=160.0, ej_lookup="NEXT",
                 ej_trig=10.0, ej_ss=50.0, ej_ls=100.0, ej_reset=0, branch_mode=False, branch_lines=1, branch_vessels=1,
                 branch_kgv=True, branch_len=15.0, branch_sz=0.0, branch_latv=True, branch_endlat=True, bB_mode=False,
                 bB_lines=1, bB_vessels=1, bB_len=15.0, bB_sz=0.0, work_mode=False, work_lines=1, work_len=0.0,
                 work_sz=0.0, work_or="H", silo_mode=False, silos=2, silo_leg=0.0, silo_sz=0.0, moc="CI", wear=True,
                 wear_bend=True, std_ci=4.0, std_is=6.0, ejs=0.0, scale=0.001,
                 snap_pct=0.3, min_pct=0.3, ang_tol=20, elevation=True, largest_only=True, vessels=1,
                 default_size=0.0, start_idx=-1, sel=[], vessels_b=1, copies_a=1, copies_b=1, ves_out=0.0, esp_a="-",
                 esp_b="-", depac_piece=500.0).items():
    S.setdefault(k, v)
if "pending" in S:  # applied before widgets are created
    for k, v in S.pop("pending").items():
        S[k] = v
    S["ver"] += 1

import streamlit.components.v1 as _components

_TAB_JS = """<script>
(function(){
 var d=window.parent.document;
 function run(){
  d.querySelectorAll('[role="tablist"]').forEach(function(tl){
   var tabs=tl.querySelectorAll('[role="tab"]');
   if(!tabs.length){tabs=tl.children;}
   Array.prototype.forEach.call(tabs,function(t){
     if(!(t.textContent||'').trim()){t.classList.add('phide');return;}
     t.classList.add('ptab');
     var sel=t.getAttribute('aria-selected')==='true'||!!t.querySelector('[aria-selected="true"]');
     t.classList.toggle('psel',sel);
   });
   Array.prototype.forEach.call(tl.children,function(c){
     if(!(c.textContent||'').trim()&&c.getAttribute('role')!=='tab'){c.classList.add('phide');}
   });
  });
 }
 function side(){
  var sb=d.querySelector('[data-testid="stSidebar"]'); if(!sb) return;
  d.body.querySelectorAll('input[type="radio"],input[type="checkbox"]').forEach(function(i){
    var l=i.closest('label'); if(!l) return;
    l.classList.add('popt'); l.classList.toggle('psel', !!i.checked);
    if(i.type==='radio'){
      var dots=Array.prototype.filter.call(l.querySelectorAll('div'),function(x){return !(x.textContent||'').trim();});
      var dot=dots[0];
      if(dot){
        var on=!!i.checked, st=dot.style;
        st.setProperty('border-radius','50%','important'); st.setProperty('width','16px','important'); st.setProperty('height','16px','important');
        st.setProperty('min-width','16px','important'); st.setProperty('box-sizing','border-box','important');
        st.setProperty('background',on?'radial-gradient(circle at center,#ffffff 0,#ffffff 3px,#0b6cb0 3.5px)':'#ffffff','important');
        st.setProperty('border',on?'2px solid #0b6cb0':'2px solid #8db2d6','important');
        st.setProperty('box-shadow','none','important');
        Array.prototype.forEach.call(dot.querySelectorAll('div'),function(c){c.style.setProperty('display','none','important');});
      }
    } else {
      var box=Array.prototype.filter.call(l.querySelectorAll('div'),function(x){return !(x.textContent||'').trim();})[0];
      if(box){
        var on2=!!i.checked, s2=box.style;
        s2.setProperty('width','15px','important'); s2.setProperty('height','15px','important'); s2.setProperty('min-width','15px','important');
        s2.setProperty('border-radius','3px','important');
        s2.setProperty('background-color',on2?'#0b6cb0':'#ffffff','important');
        s2.setProperty('border',on2?'2px solid #0b6cb0':'2px solid #8db2d6','important');
        Array.prototype.forEach.call(box.querySelectorAll('svg'),function(v){
          v.style.setProperty('width','13px','important'); v.style.setProperty('height','13px','important');
          v.style.setProperty('fill','#ffffff','important'); v.style.setProperty('color','#ffffff','important');
          v.style.setProperty('stroke','#ffffff','important'); v.style.setProperty('stroke-width','3px','important');
          v.style.setProperty('opacity',on2?'1':'0','important');
        });
        Array.prototype.forEach.call(box.querySelectorAll('svg *'),function(v){
          v.style.setProperty('fill','#ffffff','important'); v.style.setProperty('stroke','#ffffff','important'); v.style.setProperty('stroke-width','3px','important');
        });
      }
    }
  });
  sb.querySelectorAll('[data-testid="stWidgetLabel"]').forEach(function(w){
    if(w.closest('[data-testid="stCheckbox"]')||w.closest('[data-testid="stExpander"]')) return;
    if((w.textContent||'').trim()) w.classList.add('phead');
  });
 }
 function lum(c){var m=(c||'').replace(/[^0-9.,]/g,'').split(',');if(m.length<3)return 1;var al=m.length>3?parseFloat(m[3]):1;if(al===0)return 1;return (0.299*m[0]+0.587*m[1]+0.114*m[2])/255;}
 function fixdark(){
  d.querySelectorAll('[data-baseweb],[data-testid="stTextInputRootElement"],[data-testid="stNumberInputContainer"],[data-testid="stSelectbox"] *,[data-testid="stNumberInput"] *,[data-testid="stTextInput"] *,[data-testid="stCheckbox"] *').forEach(function(e){
    var tg=e.tagName.toLowerCase(); if(tg==='svg'||tg==='path'||tg==='use') return;
    if(e.closest('.stButton,.stDownloadButton,[data-testid="stExpander"] summary,.ptab,.phead,.ptitle,.bigimg,.brand,[role="tablist"]')) return;
    var cs=window.getComputedStyle(e);
    if(lum(cs.backgroundColor)<0.3){e.style.setProperty('background-color','#ffffff','important');e.style.setProperty('color','#10304f','important');}
    if(parseFloat(cs.borderTopWidth)>0||parseFloat(cs.borderBottomWidth)>0||parseFloat(cs.borderRightWidth)>0){
      if(lum(cs.borderBottomColor)<0.3||lum(cs.borderRightColor)<0.3){e.style.setProperty('border-color','#8db2d6','important');}
    }
    if(cs.boxShadow&&cs.boxShadow!=='none'&&lum(cs.boxShadow.split(')')[0]+')')<0.3){e.style.setProperty('box-shadow','none','important');}
  });
 }
 function all(){run();side();fixdark();}
 all();
 var P=window.parent;
 try{ if(P.__pclkFn) d.removeEventListener('click',P.__pclkFn,true); }catch(e){}
 P.__pclkFn=function(){setTimeout(all,40);setTimeout(all,300);};
 d.addEventListener('click',P.__pclkFn,true);
 try{ if(P.__ptabObs) P.__ptabObs.disconnect(); }catch(e){}
 P.__ptabObs=new MutationObserver(function(){all();});
 P.__ptabObs.observe(d.body,{childList:true,subtree:true,attributes:true,attributeFilter:['aria-selected']});
 try{ if(P.__ptabTimer) P.clearInterval(P.__ptabTimer); }catch(e){}
 P.__ptabTimer=P.setInterval(all,800);
})();
</script>"""


def _components_tabs():
    _components.html(_TAB_JS, height=0)


SL_MAX = 30


def _slk(i, f):
    return f"slm{i}_{f}"


def _sl_rows():
    """Members entered so far (type, length, unit, end), in order."""
    out = []
    for i in range(SL_MAX):
        if _slk(i, "len") not in S:
            break
        out.append(dict(type=S.get(_slk(i, "type"), "Pipe"), size=float(S.get(_slk(i, "size"), 0) or 0),
                        length=float(S.get(_slk(i, "len"), 0) or 0),
                        unit=S.get(_slk(i, "unit"), "m"), end=S.get(_slk(i, "end"), "None")))
    return out


def read_dim_drawing(data, default_size=0.0):
    """Pipe drawing (PDF) with dimension texts such as '97532mm' (also rotated texts, which come out reversed) and notes such as
    '90 Deg Bend', '30 Deg Bend', 'RISER with 2 nos 90 deg bends', 'ALL 250 NB PIPE'. Returns (members DataFrame, note)."""
    try:
        import pdfplumber
    except Exception:
        return pd.DataFrame(columns=MEMBER_COLS), ""
    dims, notes, pump = [], [], None
    try:
        with pdfplumber.open(BytesIO(data)) as pdf:
            for pg in pdf.pages:
                for w in pg.extract_words():
                    t = w["text"].strip().replace(" ", "")
                    m = re.fullmatch(r"(\d+(?:\.\d+)?)mm", t, re.I)
                    if m:
                        dims.append((float(m.group(1)), w["x0"], w["top"]));
                        continue
                    m = re.fullmatch(r"mm(\d+)", t, re.I)  # vertical text is read upside down: reverse the digits
                    if m:
                        dims.append((float(m.group(1)[::-1]), w["x0"], w["top"]))
                for a in (pg.annots or []):
                    c = (a.get("contents") or "").strip()
                    if c:
                        notes.append((c, a.get("x0", 0), a.get("top", 0)))
    except Exception:
        return pd.DataFrame(columns=MEMBER_COLS), ""
    if len(dims) < 2:
        return pd.DataFrame(columns=MEMBER_COLS), ""
    n = {90: 0, 45: 0, 30: 0};
    riser = False;
    riser_b = 0;
    size = default_size
    for c, x, y in notes:
        u = c.upper()
        if "PUMP" in u and pump is None:
            pump = (x, y)
        if "RISER" in u:
            riser = True
            m = re.search(r"(\d+)\s*NOS?\s*(\d+)", u)
            riser_b = int(m.group(1)) if m else 2
            continue
        m = re.search(r"(\d+)\s*DEG\s*BEND", u)
        if m and int(m.group(1)) in n:
            n[int(m.group(1))] += 1
        m = re.search(r"(\d{2,3})\s*NB", u)
        if m:
            size = float(m.group(1))
    if pump is None:
        pump = (max(d[1] for d in dims), max(d[2] for d in dims))
    dims.sort(key=lambda d: (d[1] - pump[0]) ** 2 + (d[2] - pump[1]) ** 2)  # from the jet pump outwards
    ri = max(range(len(dims)), key=lambda k: dims[k][0]) if riser else -1
    n[90] = max(0, n[90] - (riser_b if riser else 0))
    bends = [30] * n[30] + [45] * n[45] + [90] * n[90]
    rows, bi = [], 0
    for k, (v, _x, _y) in enumerate(dims):
        if k == ri:
            rows.append(dict(type="Riser", size=size, length=v, unit="mm", end="None", to_size=0.0, note=""))
            continue
        end = "None"
        if bi < len(bends) and k < len(dims) - 1:
            end = "Bend" + str(bends[bi]);
            bi += 1
        rows.append(dict(type="Pipe", size=size, length=v, unit="mm", end=end, to_size=0.0, note=""))
    return pd.DataFrame(rows, columns=MEMBER_COLS), f"{len(dims)} dimensions read from the drawing"


def slurry_upload():
    _msg = S.pop("sl_msg", None)
    if _msg:
        st.success(_msg)
    with st.expander("Upload pipe routing / pipe program", expanded=bool(S.get("sl_up") is not None)):
        f = st.file_uploader("Pipe routing / pipe program (.xlsx, .csv, .txt, .pdf)",
                             type=["xlsx", "xls", "csv", "txt", "pdf"], key="sl_up")
        c1, c2 = st.columns(2)
        mode = c1.radio("Existing members", ["Replace", "Append"], horizontal=True, key="sl_upmode")
        allc = c2.checkbox("Include Air / Branch rows", key="sl_upall")
        if f is None:
            return
        try:
            df = pd.DataFrame(columns=MEMBER_COLS)
            if f.name.lower().endswith(".pdf"):
                df, _dn = read_dim_drawing(f.getvalue(), float(S["sl_nb"]))
            if not len(df):
                df, _n = read_pipe_file(f.name, f.getvalue(), float(S["sl_nb"]), bool(allc))
            _bm = {"Bend": "90 deg bend", "Bend90": "90 deg bend", "Bend45": "45 deg bend", "Bend30": "30 deg bend"}
            df = df.copy();
            df["end"] = [_bm.get(e, "None") for e in df["end"]]
        except Exception as ex:
            st.error(f"Could not read the file: {ex}")
            return
        if not len(df):
            st.warning("Nothing could be read from this file. Add the pipes in the table below, then press Fill.")
            df = pd.DataFrame(
                [dict(type="Pipe", size=float(S["sl_nb"]), length=0.0, unit="m", end="Bend", to_size=0.0, note="")],
                columns=MEMBER_COLS)
        ed = st.data_editor(df, num_rows="dynamic", hide_index=True, key=f"slue_{f.name}_{f.size}",
                            column_config={"type": st.column_config.SelectboxColumn("Type", options=MEMBER_TYPES),
                                           "size": st.column_config.NumberColumn("Size NB", min_value=0.0, step=25.0),
                                           "length": st.column_config.NumberColumn("Length", min_value=0.0),
                                           "unit": st.column_config.SelectboxColumn("Unit", options=list(RISER_UNITS)),
                                           "end": st.column_config.SelectboxColumn("End fitting",
                                                                                   options=list(SL_BENDS)),
                                           "to_size": None, "note": None})
        if st.button(f"Fill pipe line ({len(ed)} rows)", key="sl_fill", type="primary"):
            new = ed.copy()
            new["length"] = pd.to_numeric(new["length"], errors="coerce").fillna(0.0)
            new["size"] = pd.to_numeric(new["size"], errors="coerce").fillna(0.0)
            new = new[new["length"] > 0]
            if not len(new):
                st.error("No row has a length, so nothing was filled.")
                return
            recs = [dict(type=r["type"] if r["type"] in ("Pipe", "Riser") else "Pipe", length=float(r["length"]),
                         unit=r["unit"] or "m",
                         end=r["end"] if r["end"] in SL_BENDS else "None", size=float(r["size"])) for _, r in
                    new.iterrows()]
            if mode == "Append":
                recs = [r for r in _sl_rows() if r["length"] > 0] + recs
            recs = recs[:SL_MAX]
            pend = {"sl_n": len(recs)}
            for i in range(SL_MAX):
                if i < len(recs):
                    r = recs[i]
                    pend.update({_slk(i, "type"): r["type"], _slk(i, "len"): r["length"], _slk(i, "unit"): r["unit"],
                                 _slk(i, "end"): r["end"],
                                 _slk(i, "size"): float(r.get("size") or 0) or float(S["sl_nb"]),
                                 _slk(i, "uprev"): r["unit"]})
                else:
                    pend.update(
                        {_slk(i, "len"): 0.0, _slk(i, "type"): "Pipe", _slk(i, "unit"): "m", _slk(i, "end"): "None",
                         _slk(i, "uprev"): "m"})
            by = {}
            for r in recs:
                if r.get("size", 0) > 0:
                    by[r["size"]] = by.get(r["size"], 0.0) + r["length"] * RISER_UNITS.get(r["unit"], 1.0)
            if by:
                pend["sl_nb"] = max(by, key=by.get)
            pend["sl_msg"] = f"Filled {len(recs)} member(s)" + (
                f"; pipe size set to {pend['sl_nb']:g} NB. " if by else ". ") + "Check the order and the end fittings."
            S["sl_pending"] = pend
            st.rerun()


def _sl_unit_changed(i):
    """Changing a member's unit converts its length, so the same pipe length is kept."""
    new, old = S.get(_slk(i, "unit"), "m"), S.get(_slk(i, "uprev"), "m")
    if new != old and new in RISER_UNITS and old in RISER_UNITS:
        S[_slk(i, "len")] = round(float(S.get(_slk(i, "len"), 0) or 0) * RISER_UNITS[old] / RISER_UNITS[new], 6)
    S[_slk(i, "uprev")] = new


def _sl_edit(i, mode):
    """Insert a blank member above member i, or delete member i; the members below move down / up."""
    rows = []
    for k in range(SL_MAX):
        if _slk(k, "len") not in S or k >= S.get("sl_n", 1):
            break
        rows.append(dict(type=S.get(_slk(k, "type"), "Pipe"), size=S.get(_slk(k, "size"), S["sl_nb"]),
                         len=S.get(_slk(k, "len"), 0.0),
                         unit=S.get(_slk(k, "unit"), "m"), end=S.get(_slk(k, "end"), "None")))
    if mode == "ins":
        ref = rows[i] if i < len(rows) else dict(size=S["sl_nb"])
        rows.insert(i, dict(type="Pipe", size=ref["size"], len=0.0, unit=S["sl_unit"], end="None"))
    elif i < len(rows):
        rows.pop(i)
    rows = rows[:SL_MAX] or [dict(type="Pipe", size=S["sl_nb"], len=0.0, unit=S["sl_unit"], end="None")]
    pend = {"sl_n": min(SL_MAX, len(rows) + (1 if rows[-1]["len"] > 0 and len(rows) < SL_MAX else 0))}
    for k in range(SL_MAX):
        r = rows[k] if k < len(rows) else dict(type="Pipe", size=S["sl_nb"], len=0.0, unit=S["sl_unit"], end="None")
        pend.update({_slk(k, "type"): r["type"], _slk(k, "size"): r["size"], _slk(k, "len"): r["len"],
                     _slk(k, "unit"): r["unit"],
                     _slk(k, "end"): r["end"], _slk(k, "uprev"): r["unit"]})
    S["sl_pending"] = pend
    st.rerun()


def slurry_members():
    S.setdefault("sl_n", 1)
    W = [0.45, 1.0, 0.95, 1.3, 0.9, 1.4, 0.85, 0.85]
    for c_, t_ in zip(st.columns(W), ["Member", "Type", "Size NB (mm)", "Length", "Unit", "End fitting", "", ""]):
        c_.caption(t_)
    i = 0
    while i < SL_MAX:
        if i >= S["sl_n"]:
            if i > 0 and S.get(_slk(i - 1, "len"), 0) and S[_slk(i - 1, "len")] > 0:
                S["sl_n"] = i + 1
            else:
                break
        S.setdefault(_slk(i, "type"), "Pipe");
        S.setdefault(_slk(i, "len"), 0.0)
        S.setdefault(_slk(i, "size"), S.get(_slk(i - 1, "size"), S["sl_nb"]) if i > 0 else S["sl_nb"])
        S.setdefault(_slk(i, "unit"), S.get(_slk(i - 1, "unit"), S["sl_unit"]) if i > 0 else S["sl_unit"])
        S.setdefault(_slk(i, "end"), "None")
        S.setdefault(_slk(i, "uprev"), S[_slk(i, "unit")])
        cc = st.columns(W)
        cc[0].markdown(f"**{member_no(i)}**")
        cc[1].selectbox("Type", ["Pipe", "Riser"], key=_slk(i, "type"), label_visibility="collapsed")
        cc[2].number_input("Size", min_value=0.0, step=25.0, key=_slk(i, "size"), label_visibility="collapsed")
        cc[3].number_input("Length", min_value=0.0, step=1.0, format="%.3f", key=_slk(i, "len"),
                           label_visibility="collapsed")
        cc[4].selectbox("Unit", list(RISER_UNITS), key=_slk(i, "unit"), label_visibility="collapsed",
                        on_change=_sl_unit_changed, args=(i,))
        cc[5].selectbox("End fitting", list(SL_BENDS), key=_slk(i, "end"), label_visibility="collapsed")
        S[_slk(i, "uprev")] = S[_slk(i, "unit")]
        if cc[6].button("Insert", key=f"sl_ins{i}", use_container_width=True):
            _sl_edit(i, "ins")
        if cc[7].button("Delete", key=f"sl_del{i}", use_container_width=True):
            _sl_edit(i, "del")
        i += 1
    if i > 1 and st.button(f"Remove member {member_no(i - 1)}", key="sl_rm"):
        S["sl_pending"] = {"sl_n": i - 1, _slk(i - 1, "len"): 0.0, _slk(i - 1, "type"): "Pipe",
                           _slk(i - 1, "unit"): "m", _slk(i - 1, "end"): "None", _slk(i - 1, "uprev"): "m"}
        st.rerun()


# ---------------------------------------------------------------- bottom ash slurry page
def slurry_page():
    S.setdefault("sl_pumps", 6);
    S.setdefault("sl_layout", "single");
    S.setdefault("sl_moc", "BASALT");
    S.setdefault("sl_nb", 250.0)
    S.setdefault("sl_kgv", True);
    S.setdefault("sl_wear", 6.0);
    S.setdefault("sl_hh", 35.0);
    S.setdefault("sl_conn", 12.0)
    S.setdefault("sl_ssb", "L10");
    S.setdefault("sl_copies", 1);
    S.setdefault("sl_unit", "mm")
    if "sl_pending" in S:  # applied before the widgets are created
        for k_, v_ in S.pop("sl_pending").items():
            S[k_] = v_
    with st.sidebar:
        st.number_input("Number of lines (multiplies the whole BOM)", min_value=1, step=1, key="sl_copies")
        st.number_input("Number of jet pumps (per line)", min_value=1, step=1, key="sl_pumps")
        st.radio("Pump discharge", ["single", "paired"], key="sl_layout", horizontal=True,
                 format_func=lambda
                     k: "Each pump has its own line" if k == "single" else "2 pumps join one line (lateral)")
        st.radio("Pipe", ["BASALT", "IS"], key="sl_moc", horizontal=True,
                 format_func=lambda k: "Cast basalt" if k == "BASALT" else "IS pipe (steel)")
        st.number_input("Main pipe size NB (jet pump, KGV)", min_value=50.0, step=25.0, key="sl_nb")
        st.checkbox("One KGV for each jet pump", key="sl_kgv")
        if S["sl_moc"] != "BASALT":
            st.radio("Steel-steel connection qty", ["L10", "RUN"], key="sl_ssb",
                     format_func=lambda k: "Total length / 10" if k == "L10" else "Per straight run (length / 12 m)")
        st.selectbox("Length unit for new members", list(RISER_UNITS), key="sl_unit")
        st.number_input("Jet pump wear piece (ft)", min_value=0.0, step=1.0, key="sl_wear")
        st.number_input("H-H connection every (m)", min_value=1.0, step=5.0, key="sl_hh")
        st.number_input("Connection per straight length (m)", min_value=1.0, step=1.0, key="sl_conn")
    st.markdown('<div class="bigimg"><img alt="Piping BOM - Bottom Ash Slurry System" src="data:image/svg+xml;base64,'
                + base64.b64encode(BANNER_SVG.replace("@@SUB@@", "BOTTOM ASH SLURRY SYSTEM").encode("utf-8")).decode(
        "ascii") + '"></div>',
                unsafe_allow_html=True)
    _components_tabs()
    t1, t2, t3 = st.tabs(["1  Jet pumps and pipe line", "2  BOM", "3  Output: PDF and Excel"])
    with t1:
        st.subheader("Pipe line from jet pump to ash slurry sump")
        slurry_upload()
        slurry_members()
    route = [r for r in _sl_rows() if r["length"] > 0]
    rows, info = slurry_bom(S["sl_nb"], S["sl_pumps"], S["sl_layout"], S["sl_moc"], route, kgv=S["sl_kgv"],
                            wear_ft=S["sl_wear"],
                            hh_m=S["sl_hh"], conn_m=S["sl_conn"], ss_basis=S["sl_ssb"], copies=S["sl_copies"])
    with t2:
        c = st.columns(4)
        c[0].metric("Jet pumps", int(S["sl_pumps"]) * int(S["sl_copies"]));
        c[1].metric("Pipe lines", info["lines"])
        c[2].metric("Pipe per line (m)", f'{info["pipe_m_line"]:.1f}');
        c[3].metric("Total pipe (m)", f'{info["pipe_m_total"]:.1f}')
        if rows:
            st.dataframe(pd.DataFrame(
                [[i, r["item_drawing"], r["item_number"], r["qty"], r["desc"]] for i, r in enumerate(rows, 1)],
                columns=["Drawing Line Number", "Item Drawing", "Item Number", "Quantity", "Description"]),
                         hide_index=True, use_container_width=True)
        else:
            st.info("Enter the pipe members in tab 1.")
    with t3:
        if rows:
            base = (S.get("name") or "ash_slurry").replace(" ", "_")
            meta = (
                f"Project: {S.get('name', '')} | Bottom ash slurry | {'Cast basalt' if S['sl_moc'] == 'BASALT' else 'IS pipe'} | "
                f"{int(S['sl_pumps']) * int(S['sl_copies'])} jet pumps | {info['lines']} pipe lines | {datetime.date.today().strftime('%d-%m-%Y')}")
            o1, o2 = st.columns(2)
            o1.download_button("Download PDF", data=slurry_pdf(rows, meta), type="primary",
                               file_name=f"{base}_slurry_BOM.pdf", mime="application/pdf")
            o2.download_button("Download Excel", data=slurry_xlsx(rows), type="primary",
                               file_name=f"{base}_slurry_BOM.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        else:
            st.info("Enter the pipe members in tab 1.")


# ---------------------------------------------------------------- BA slurry pump page
BP_MAX = 30
BP_CASES = {1: "Ash dyke", 2: "Dewatering bin"}


def _bpk(c, i, f):
    return f"bp{c}m{i}_{f}"


def _bp_blank(c):
    return dict(side="Discharge", type="Pipe", size=float(S["bp_nb"]), len=0.0, unit=S["bp_unit"], end="None")


def _bp_get(c, i):
    d = _bp_blank(c)
    for f, k in (("side", "side"), ("type", "type"), ("size", "size"), ("len", "len"), ("unit", "unit"),
                 ("end", "end")):
        d[k] = S.get(_bpk(c, i, f), d[k])
    return d


def _bp_rows(c):
    out = []
    for i in range(BP_MAX):
        if _bpk(c, i, "len") not in S:
            break
        d = _bp_get(c, i)
        out.append(dict(side=d["side"], type=d["type"], size=float(d["size"] or 0), length=float(d["len"] or 0),
                        unit=d["unit"], end=d["end"]))
    return out


def _bp_pend(c, rows, n):
    pend = {f"bp{c}_n": n}
    for k in range(BP_MAX):
        r = rows[k] if k < len(rows) else _bp_blank(c)
        pend.update({_bpk(c, k, "side"): r["side"], _bpk(c, k, "type"): r["type"], _bpk(c, k, "size"): r["size"],
                     _bpk(c, k, "len"): r["len"],
                     _bpk(c, k, "unit"): r["unit"], _bpk(c, k, "end"): r["end"], _bpk(c, k, "uprev"): r["unit"]})
    return pend


def _bp_edit(c, i, mode):
    rows = [_bp_get(c, k) for k in range(min(BP_MAX, S.get(f"bp{c}_n", 1)))]
    if mode == "ins":
        ref = rows[i] if i < len(rows) else _bp_blank(c)
        rows.insert(i, dict(ref, len=0.0, end="None", type="Pipe"))
    elif i < len(rows):
        rows.pop(i)
    rows = rows[:BP_MAX] or [_bp_blank(c)]
    S["bp_pending"] = _bp_pend(c, rows,
                               min(BP_MAX, len(rows) + (1 if rows[-1]["len"] > 0 and len(rows) < BP_MAX else 0)))
    st.rerun()


def _bp_unit_changed(c, i):
    new, old = S.get(_bpk(c, i, "unit"), "m"), S.get(_bpk(c, i, "uprev"), "m")
    if new != old and new in RISER_UNITS and old in RISER_UNITS:
        S[_bpk(c, i, "len")] = round(float(S.get(_bpk(c, i, "len"), 0) or 0) * RISER_UNITS[old] / RISER_UNITS[new], 6)
    S[_bpk(c, i, "uprev")] = new


def bp_members(c):
    S.setdefault(f"bp{c}_n", 1)
    W = [0.45, 1.05, 0.95, 0.95, 1.25, 0.85, 1.35, 0.8, 0.8]
    for c_, t_ in zip(st.columns(W), ["Member", "Side", "Type", "Size NB", "Length", "Unit", "End fitting", "", ""]):
        c_.caption(t_)
    i = 0
    while i < BP_MAX:
        if i >= S[f"bp{c}_n"]:
            if i > 0 and S.get(_bpk(c, i - 1, "len"), 0) and S[_bpk(c, i - 1, "len")] > 0:
                S[f"bp{c}_n"] = i + 1
            else:
                break
        prev = (lambda f, dflt: S.get(_bpk(c, i - 1, f), dflt)) if i > 0 else (lambda f, dflt: dflt)
        S.setdefault(_bpk(c, i, "side"), prev("side", "Discharge"));
        S.setdefault(_bpk(c, i, "type"), "Pipe")
        S.setdefault(_bpk(c, i, "size"), prev("size", S["bp_nb"]));
        S.setdefault(_bpk(c, i, "len"), 0.0)
        S.setdefault(_bpk(c, i, "unit"), prev("unit", S["bp_unit"]));
        S.setdefault(_bpk(c, i, "end"), "None")
        S.setdefault(_bpk(c, i, "uprev"), S[_bpk(c, i, "unit")])
        cc = st.columns(W)
        cc[0].markdown(f"**{member_no(i)}**")
        cc[1].selectbox("Side", BP_SIDES, key=_bpk(c, i, "side"), label_visibility="collapsed")
        cc[2].selectbox("Type", ["Pipe", "Riser"], key=_bpk(c, i, "type"), label_visibility="collapsed")
        cc[3].number_input("Size", min_value=0.0, step=25.0, key=_bpk(c, i, "size"), label_visibility="collapsed")
        cc[4].number_input("Length", min_value=0.0, step=1.0, format="%.3f", key=_bpk(c, i, "len"),
                           label_visibility="collapsed")
        cc[5].selectbox("Unit", list(RISER_UNITS), key=_bpk(c, i, "unit"), label_visibility="collapsed",
                        on_change=_bp_unit_changed, args=(c, i))
        cc[6].selectbox("End fitting", list(SL_BENDS), key=_bpk(c, i, "end"), label_visibility="collapsed")
        S[_bpk(c, i, "uprev")] = S[_bpk(c, i, "unit")]
        if cc[7].button("Insert", key=f"sl_ins_bp{c}_{i}", use_container_width=True):
            _bp_edit(c, i, "ins")
        if cc[8].button("Delete", key=f"sl_del_bp{c}_{i}", use_container_width=True):
            _bp_edit(c, i, "del")
        i += 1


def bp_upload(c):
    _msg = S.pop(f"bp{c}_msg", None)
    if _msg:
        st.success(_msg)
    with st.expander("Upload pipe routing / pipe program"):
        f = st.file_uploader("Pipe routing / pipe program (.xlsx, .csv, .txt, .pdf)",
                             type=["xlsx", "xls", "csv", "txt", "pdf"], key=f"bp{c}_up")
        c1, c2, c3 = st.columns(3)
        mode = c1.radio("Existing members", ["Replace", "Append"], horizontal=True, key=f"bp{c}_upmode")
        side = c2.radio("Rows read from file are", BP_SIDES, index=1, horizontal=True, key=f"bp{c}_upside")
        allc = c3.checkbox("Include Air / Branch rows", key=f"bp{c}_upall")
        if f is None:
            return
        try:
            df = pd.DataFrame(columns=MEMBER_COLS)
            if f.name.lower().endswith(".pdf"):
                df, _dn = read_dim_drawing(f.getvalue(), float(S["bp_nb"]))
            if not len(df):
                df, _n = read_pipe_file(f.name, f.getvalue(), float(S["bp_nb"]), bool(allc))
            _bm = {"Bend": "90 deg bend", "Bend90": "90 deg bend", "Bend45": "45 deg bend", "Bend30": "30 deg bend"}
            df = df.copy();
            df["end"] = [_bm.get(e, "None") for e in df["end"]];
            df.insert(0, "side", side)
        except Exception as ex:
            st.error(f"Could not read the file: {ex}")
            return
        if not len(df):
            st.warning("Nothing could be read from this file. Add the pipes in the table below, then press Fill.")
            df = pd.DataFrame(
                [dict(side=side, type="Pipe", size=float(S["bp_nb"]), length=0.0, unit="m", end="None", to_size=0.0,
                      note="")])
        ed = st.data_editor(df, num_rows="dynamic", hide_index=True, key=f"bpue{c}_{f.name}_{f.size}",
                            column_config={"side": st.column_config.SelectboxColumn("Side", options=BP_SIDES),
                                           "type": st.column_config.SelectboxColumn("Type", options=MEMBER_TYPES),
                                           "size": st.column_config.NumberColumn("Size NB", min_value=0.0, step=25.0),
                                           "length": st.column_config.NumberColumn("Length", min_value=0.0),
                                           "unit": st.column_config.SelectboxColumn("Unit", options=list(RISER_UNITS)),
                                           "end": st.column_config.SelectboxColumn("End fitting",
                                                                                   options=list(SL_BENDS)),
                                           "to_size": None, "note": None})
        if st.button(f"Fill {BP_CASES[c].lower()} pipe line ({len(ed)} rows)", key=f"bp{c}_fill", type="primary"):
            new = ed.copy()
            new["length"] = pd.to_numeric(new["length"], errors="coerce").fillna(0.0)
            new["size"] = pd.to_numeric(new["size"], errors="coerce").fillna(0.0)
            new = new[new["length"] > 0]
            if not len(new):
                st.error("No row has a length, so nothing was filled.")
                return
            recs = [dict(side=r["side"] if r["side"] in BP_SIDES else "Discharge",
                         type=r["type"] if r["type"] in ("Pipe", "Riser") else "Pipe",
                         size=float(r["size"]) or float(S["bp_nb"]), len=float(r["length"]), unit=r["unit"] or "m",
                         end=r["end"] if r["end"] in SL_BENDS else "None") for _, r in new.iterrows()]
            if mode == "Append":
                recs = [dict(side=r["side"], type=r["type"], size=r["size"], len=r["length"], unit=r["unit"],
                             end=r["end"])
                        for r in _bp_rows(c) if r["length"] > 0] + recs
            recs = recs[:BP_MAX]
            pend = _bp_pend(c, recs, len(recs))
            pend[
                f"bp{c}_msg"] = f"Filled {len(recs)} member(s). Check the side (suction / discharge), the order and the end fittings."
            S["bp_pending"] = pend
            st.rerun()


BT_MAX = 20
BT_F = ("side", "size", "len", "e90", "e45", "e30", "eb")


def _bt_blank():
    return dict(side="Discharge", size=float(S["bp_nb"]), len=0.0, e90=0, e45=0, e30=0, eb=-1)


def _bt_get(c, i):
    d = _bt_blank()
    for f in BT_F:
        d[f] = S.get(f"bp{c}tr{i}_{f}", d[f])
    return d


def _bt_edit(c, i, mode):
    rows = [_bt_get(c, k) for k in range(min(BT_MAX, S.get(f"bp{c}_tn", 1)))]
    if mode == "ins":
        rows.insert(i, dict(_bt_get(c, i), len=0.0, e90=0, e45=0, e30=0, eb=-1))
    elif i < len(rows):
        rows.pop(i)
    rows = rows[:BT_MAX] or [_bt_blank()]
    pend = {f"bp{c}_tn": min(BT_MAX, len(rows) + (1 if rows[-1]["len"] > 0 and len(rows) < BT_MAX else 0))}
    for k in range(BT_MAX):
        r = rows[k] if k < len(rows) else _bt_blank()
        pend.update({f"bp{c}tr{k}_{f}": r[f] for f in BT_F})
    S["bp_pending"] = pend
    st.rerun()


def bp_totals(c):
    """Total length and total elbows entered as rows (a row per side / size), with Insert and Delete for every row."""
    S.setdefault(f"bp{c}_tn", 1)
    W = [1.0, 0.9, 1.2, 0.8, 0.8, 0.8, 1.1, 0.8, 0.8]
    for c_, t_ in zip(st.columns(W),
                      ["Side", "Size NB", "Total length (m)", "90 deg", "45 deg", "30 deg", "In basalt (-1 auto)", "",
                       ""]):
        c_.caption(t_)
    i = 0
    while i < BT_MAX:
        if i >= S[f"bp{c}_tn"]:
            if i > 0 and S.get(f"bp{c}tr{i - 1}_len", 0) and S[f"bp{c}tr{i - 1}_len"] > 0:
                S[f"bp{c}_tn"] = i + 1
            else:
                break
        k = lambda f: f"bp{c}tr{i}_{f}"
        d0 = _bt_get(c, i - 1) if i > 0 else _bt_blank()
        S.setdefault(k("side"), d0["side"]);
        S.setdefault(k("size"), d0["size"]);
        S.setdefault(k("len"), 0.0)
        S.setdefault(k("e90"), 0);
        S.setdefault(k("e45"), 0);
        S.setdefault(k("e30"), 0);
        S.setdefault(k("eb"), -1)
        cc = st.columns(W)
        cc[0].selectbox("Side", BP_SIDES, key=k("side"), label_visibility="collapsed")
        cc[1].number_input("Size", min_value=0.0, step=25.0, key=k("size"), label_visibility="collapsed")
        cc[2].number_input("Length", min_value=0.0, step=1.0, format="%.3f", key=k("len"), label_visibility="collapsed")
        cc[3].number_input("90", min_value=0, step=1, key=k("e90"), label_visibility="collapsed")
        cc[4].number_input("45", min_value=0, step=1, key=k("e45"), label_visibility="collapsed")
        cc[5].number_input("30", min_value=0, step=1, key=k("e30"), label_visibility="collapsed")
        cc[6].number_input("Basalt elbows", min_value=-1, step=1, key=k("eb"), label_visibility="collapsed")
        if cc[7].button("Insert", key=f"sl_ins_bt{c}_{i}", use_container_width=True):
            _bt_edit(c, i, "ins")
        if cc[8].button("Delete", key=f"sl_del_bt{c}_{i}", use_container_width=True):
            _bt_edit(c, i, "del")
        i += 1


def _bp_totals(c):
    if S.get(f"bp{c}_mode", "Members") != "Totals":
        return None
    out = []
    for i in range(BT_MAX):
        if f"bp{c}tr{i}_len" not in S:
            break
        d = _bt_get(c, i)
        out.append(dict(side=d["side"], size=d["size"], length_m=d["len"], e90=d["e90"], e45=d["e45"], e30=d["e30"],
                        eb=d["eb"]))
    return out


def bapump_page():
    for k_, v_ in dict(bp_copies=1, bp_pumps=3, bp_nb=250.0, bp_unit="mm", bp_conn="SS", bp_blen=20.0, bp_ksuc=True,
                       bp_kdis=True,
                       bp_hh=35.0, bp_cn=12.0, bp_ss=True).items():
        S.setdefault(k_, v_)
    if "bp_pending" in S:  # applied before the widgets are created
        for k_, v_ in S.pop("bp_pending").items():
            S[k_] = v_
    with st.sidebar:
        st.number_input("Number of lines (multiplies each BOM)", min_value=1, step=1, key="bp_copies")
        st.number_input("Pumps in series (ash dyke)", min_value=1, step=1, key="bp_pumps")
        st.number_input("Default pipe size NB (mm)", min_value=50.0, step=25.0, key="bp_nb")
        st.radio("Pump inlet / outlet connection", ["SS", "SB"], key="bp_conn",
                 format_func=lambda k: "Steel to steel" if k == "SS" else "Steel to cast basalt")
        st.number_input("Cast basalt pipe up to (m), each side of pump", min_value=0.0, step=1.0, key="bp_blen")
        st.checkbox("Manual KGV on pump suction", key="bp_ksuc")
        st.checkbox("KGV at every pump discharge", key="bp_kdis")
        st.checkbox("Steel-steel connection on MS pipe (length / 10)", key="bp_ss")
        st.selectbox("Length unit for new members", list(RISER_UNITS), key="bp_unit")
        st.number_input("H-H connection every (m)", min_value=1.0, step=5.0, key="bp_hh")
        st.number_input("Cast basalt connection per straight length (m)", min_value=1.0, step=1.0, key="bp_cn")
    st.markdown('<div class="bigimg"><img alt="Piping BOM - BA Slurry Pump System" src="data:image/svg+xml;base64,'
                + base64.b64encode(BANNER_SVG.replace("@@SUB@@", "BA SLURRY PUMP SYSTEM").encode("utf-8")).decode(
        "ascii") + '"></div>',
                unsafe_allow_html=True)
    _components_tabs()
    t1, t2, t3, t4 = st.tabs(["1  To ash dyke", "2  To dewatering bin", "3  BOM", "4  Output: PDF and Excel"])
    for c, tb in ((1, t1), (2, t2)):
        with tb:
            st.subheader(f"BA slurry to {BP_CASES[c].lower()}: " + (
                f"{int(S['bp_pumps'])} pump(s) in series, all running" if c == 1 else "one pump running"))
            st.radio("Entry", ["Members", "Totals"], key=f"bp{c}_mode", horizontal=True,
                     format_func=lambda
                         k: "Pipe members (step by step)" if k == "Members" else "Total length and total elbows")
            if S.get(f"bp{c}_mode", "Members") == "Totals":
                bp_totals(c)
            else:
                bp_upload(c)
                bp_members(c)
    res = {}
    for c in (1, 2):
        route = [r for r in _bp_rows(c) if r["length"] > 0]
        res[c] = bapump_bom(S["bp_nb"], S["bp_pumps"] if c == 1 else 1, route, copies=S["bp_copies"],
                            totals=_bp_totals(c), basalt_len=S["bp_blen"], hh_m=S["bp_hh"],
                            conn_m=S["bp_cn"], ss_ms=S["bp_ss"], pump_conn=S["bp_conn"], kgv_suc=S["bp_ksuc"],
                            kgv_dis=S["bp_kdis"])
    with t3:
        for c in (1, 2):
            rows, info = res[c]
            st.subheader(f"BOM: BA slurry to {BP_CASES[c].lower()}")
            m = st.columns(4)
            m[0].metric("Pumps", info["pumps"] * int(S["bp_copies"]));
            m[1].metric("Total pipe (m)", f'{info["pipe_m"]:.1f}')
            m[2].metric("Cast basalt (m)", f'{info["basalt_m"]:.1f}');
            m[3].metric("MS ERW (m)", f'{info["ms_m"]:.1f}')
            if rows:
                st.dataframe(pd.DataFrame(
                    [[i, r["item_drawing"], r["item_number"], r["qty"], r["desc"]] for i, r in enumerate(rows, 1)],
                    columns=["Drawing Line Number", "Item Drawing", "Item Number", "Quantity", "Description"]),
                             hide_index=True, use_container_width=True)
            else:
                st.info("Enter the pipe members in the tab for this case.")
    with t4:
        cases = [(BP_CASES[c], res[c][0]) for c in (1, 2) if res[c][0]]
        if cases:
            base = (S.get("name") or "ba_slurry").replace(" ", "_")
            meta = (
                f"Project: {S.get('name', '')} | BA slurry pump system | {int(S['bp_pumps'])} pump(s) in series (ash dyke), 1 pump (dewatering bin) | "
                f"lines: {int(S['bp_copies'])} | {datetime.date.today().strftime('%d-%m-%Y')}")
            o1, o2 = st.columns(2)
            o1.download_button("Download PDF", data=bapump_pdf(cases, meta), type="primary",
                               file_name=f"{base}_BA_slurry_pump_BOM.pdf", mime="application/pdf")
            o2.download_button("Download Excel", data=bapump_xlsx(cases), type="primary",
                               file_name=f"{base}_BA_slurry_pump_BOM.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        else:
            st.info("Enter the pipe members in tabs 1 and 2.")


# ----------------------------------------------------------------- sidebar
with st.sidebar:
    st.text_input("Project name", key="name")
    st.radio("System", list(SYSTEMS), key="system", format_func=lambda k: SYSTEMS[k], horizontal=False,
             help="Pressure system: route starts with a TEE below the vessel(s). "
                  "DEPAC: route starts with the vessel top discharge elbows (2 x 30 deg) and a lateral.")
if S["system"] == "SLURRY":
    slurry_page()
    st.stop()
if S["system"] == "BAPUMP":
    bapump_page()
    st.stop()
with st.sidebar:
    if S["system"] == "DEPAC":
        with st.expander("DEPAC: shared options, working lines, silos", expanded=True):
            st.caption(
                "Branch lines (sets A and B) are set in the tab 1 Branch lines; the pipes after them in tabs 2 / 3 (Conveying pipe run A / B).")
            st.number_input("Steel pipe piece (mm)", min_value=0.0, step=50.0, key="depac_piece",
                            help="At every DEPAC vessel outlet: two 30 deg bends back to back, a steel pipe piece, then a lateral.")
            st.checkbox("One lateral per DEPAC vessel", key="branch_latv",
                        help="Each vessel outlet gets its own lateral (otherwise one lateral per branch).")
            st.checkbox("One lateral at the end of every branch line", key="branch_endlat",
                        help="The lateral's outlet B carries the KGV, so that KGV is the branch-end KGV (not counted twice).")
            st.checkbox("One KGV at the end of every branch line", key="branch_kgv",
                        help="Used when there is no end lateral. With an end lateral, its KGV is the branch-end KGV.")
            st.checkbox("Working line(s) after the branches", key="work_mode",
                        help="Extra pipe lines counted into the total pipe length and the BOM.")
            if S["work_mode"]:
                st.number_input("Number of working lines", min_value=1, step=1, key="work_lines")
                st.number_input("Length of each working line (m)", min_value=0.0, step=1.0, key="work_len")
                st.number_input("Working line size NB (0 = same as the route)", min_value=0.0, step=25.0, key="work_sz")
                st.radio("Working line direction", ["H", "V"], key="work_or", horizontal=True,
                         format_func=lambda k: "Horizontal" if k == "H" else "Vertical")
            st.checkbox("Silo area after the lateral", key="silo_mode",
                        help="After the riser a lateral splits the line to the silos: (silos - 1) laterals; after the lateral each silo gets 2 x 45 deg elbows and a pipe leg.")
            if S["silo_mode"]:
                st.number_input("Number of silos", min_value=1, step=1, key="silos")
                st.number_input("Pipe length from the split to each silo (m)", min_value=0.0, step=1.0, key="silo_leg")
                st.number_input("Silo line size NB (0 = same as the route)", min_value=0.0, step=25.0, key="silo_sz")
    st.radio("Pipe material", ["CI", "IS", "AS"], key="moc", horizontal=True,
             format_func=lambda k:
             {"CI": "CI (IS 1536 Cl. D)", "IS": "IS (MS ERW 1239/3589)", "AS": "ASTM A106 Gr.B Sch.80"}[k],
             help="CI = cast iron IS 1536 Class D. IS = MS ERW IS 1239 / 3589. ASTM = A106 Gr.B Sch. 80 seamless; "
                  "ASTM follows exactly the same rules as IS steel pipe.")
    st.checkbox("Include Durite wear pieces", key="wear",
                help="Master switch: wear pieces at laterals (after the KGV) and, if ticked below, after bends.")
    st.checkbox("Wear piece after each 90 deg bend", key="wear_bend", disabled=not S["wear"],
                help="One Durite wear piece after each direction change. Untick to leave the bends without wear pieces.")
    st.number_input("CI pipe standard length (m)", min_value=0.0, step=0.5, key="std_ci")
    st.number_input("Steel pipe standard length (m) - IS or ASTM", min_value=0.0, step=0.5, key="std_is")
    st.radio("Expansion joints", ["THERMAL", "SPACING"], key="ej_mode", horizontal=True,
             format_func=lambda k: "From temperature" if k == "THERMAL" else "Min. spacing",
             help="From temperature: expansion = table value per 100 ft x actual run length, then short or long stroke "
                  "joints are selected. Min. spacing: one joint per N metres of pipe.")
    if S["ej_mode"] == "THERMAL":
        st.number_input("Operating temperature (deg F)", min_value=-20.0, max_value=800.0, step=5.0, key="temp_f",
                        help="Default for every run. You can set a different temperature per run in the Dashboard tab.")
        st.radio("Table lookup", ["NEXT", "INTERP"], key="ej_lookup",
                 format_func=lambda
                     k: "Next higher table row (conservative)" if k == "NEXT" else "Interpolate between rows")
        with st.expander("Expansion joint selection rules"):
            st.number_input("No joint below (mm)", min_value=0.0, step=1.0, key="ej_trig")
            st.number_input("Short stroke 2.5 in up to (mm)", min_value=0.0, step=5.0, key="ej_ss")
            st.number_input("Long stroke 4.5 in up to (mm)", min_value=0.0, step=5.0, key="ej_ls",
                            help="Above this, long joints are added for each full amount and the remainder is "
                                 "covered by a short or long joint (110 mm = 1 long + 1 short).")
    else:
        st.number_input("Expansion joint spacing, IS (m, 0 = off)", min_value=0.0, step=1.0, key="ejs")
        if S["system"] == "DEPAC":
            st.number_input("DEPAC: expansion joint spacing, CI pipe (m, 0 = off)", min_value=0.0, step=1.0,
                            key="ejs_ci",
                            help="Distance to be provided. Left at 0, no expansion joints are added to CI pipe.")
    st.divider()
    up_proj = st.file_uploader("Open project (.pbom)", type=["pbom", "json"], key="up_proj")
    if up_proj is not None and st.button("Load project"):
        try:
            d = json.loads(up_proj.getvalue().decode("utf-8"))
            S["pending"] = dict(
                **members_state(pd.DataFrame(d["members"]).reindex(columns=MEMBER_COLS) if d.get("members")
                                else pd.DataFrame(columns=MEMBER_COLS), "a"),
                **members_state(pd.DataFrame(d["members_b"]).reindex(columns=MEMBER_COLS) if d.get("members_b")
                                else pd.DataFrame(columns=MEMBER_COLS), "b"),
                vessels=d.get("vessels", 1), vessels_b=d.get("vessels_b", 1), copies_a=d.get("copies_a", 1),
                copies_b=d.get("copies_b", 1), ves_out=d.get("vessel_outlet_size", 0.0), esp_a=d.get("esp_a", "-"),
                esp_b=d.get("esp_b", "-"), depac_piece=d.get("depac_piece_mm", 500.0),
                name=d.get("name", "Project"),
                moc=("AS" if d.get("steel_spec") == "AS" and d.get("moc") == "IS" else d.get("moc", "CI")),
                wear=d.get("wear_piece", True), wear_bend=d.get("wear_bend", True),
                std_ci=d.get("std_len_ci", 4.0), std_is=d.get("std_len_is", 6.0),
                ejs=d.get("exp_joint_spacing", 0.0), scale=d.get("scale", 0.001), analysis=None,
                system=d.get("system", "PRESSURE"), ejs_ci=d.get("exp_joint_spacing_ci", 0.0),
                branch_mode=d.get("branch_mode", False), branch_lines=d.get("branch_lines", 1),
                branch_vessels=d.get("branch_vessels", 1), branch_kgv=d.get("branch_end_kgv", True),
                branch_len=d.get("branch_length_m", 15.0), branch_sz=d.get("branch_size", 0.0),
                branch_latv=d.get("branch_lat_vessel", True), branch_endlat=d.get("branch_end_lat", True),
                bB_mode=d.get("branchB_mode", False), bB_lines=d.get("branchB_lines", 1),
                bB_vessels=d.get("branchB_vessels", 1), bB_len=d.get("branchB_length_m", 15.0),
                bB_sz=d.get("branchB_size", 0.0), work_mode=d.get("work_mode", False),
                work_lines=d.get("work_lines", 1), work_len=d.get("work_length_m", 0.0),
                work_sz=d.get("work_size", 0.0), work_or=d.get("work_orient", "H"),
                silo_mode=d.get("silo_mode", False), silos=d.get("silos", 2),
                silo_leg=d.get("silo_leg_m", 0.0), silo_sz=d.get("silo_size", 0.0),
                ej_mode=d.get("ej_mode", "SPACING"), temp_f=d.get("temp_f", 160.0),
                ej_lookup=d.get("ej_lookup", "NEXT"), ej_trig=d.get("ej_trigger_mm", 10.0),
                ej_ss=d.get("ej_ss_max_mm", 50.0), ej_ls=d.get("ej_ls_max_mm", 100.0),
                )
            st.rerun()
        except Exception as ex:
            st.error(f"Could not open project: {ex}")


def branch_form(name, mode, lines_, ves_, len_, sz_, esp_opts, esp_key):
    """One branch-line set (A or B) of the DEPAC system."""
    _title(f"Branch lines, set {name}")
    st.checkbox(f"Use branch line set {name}", key=mode,
                help="Short vertical branch lines under the DEPAC vessels: vessels, one lateral per vessel, a vertical pipe "
                     "and an end lateral / KGV. The branch lines of a set merge into its conveying pipe run (A or B).")
    if S[mode]:
        b0, b1, b2, b3, b4 = st.columns([1.1, 1, 1, 1, 1])
        b0.selectbox(f"ESP fields (set {name})", esp_opts, key=esp_key,
                     help="Set A: fields 1-3 or 1-4. Set B: 4-9 / 4-10 (after 1-3) or 5-9 / 5-10 (after 1-4). Label only.")
        b1.number_input("Number of branch lines", min_value=1, step=1, key=lines_)
        b2.number_input("Vessels per branch", min_value=1, step=1, key=ves_)
        b3.number_input("Length of each branch line (m)", min_value=0.0, step=0.5, key=len_)
        b4.number_input("Branch line size NB (mm)", min_value=0.0, step=25.0, key=sz_,
                        help="Size of the branch line pipe, its bends, laterals and KGV. 0 = same as the first conveying member.")


def upload_form():
    """Upload a pipe routing / pipe program: read size and length (and end fittings) and fill the member table of run A or B."""
    _msg = S.pop("up_msg", None)
    if _msg:
        st.success(_msg)
    with st.expander("Upload pipe routing / pipe program", expanded=bool(S.get("up_pipe") is not None)):
        st.caption(
            "Excel (.xlsx) or .csv with columns such as Size NB, Length, Unit, Type (Pipe / Riser), End fitting, Remarks; "
            "a pipe schedule printout (# | I.D. | O.D. | LENGTH Ft); "
            "or a PDF / .txt whose text or markups carry the lengths (for example '39 m', '55 ft', 'DN200'). "
            "You review the table, then fill it into the members.")
        f = st.file_uploader("Pipe routing / pipe program", type=["xlsx", "xls", "csv", "txt", "pdf"], key="up_pipe")
        c1, c2, c3 = st.columns(3)
        tgt = c1.radio("Fill into", ["Run A", "Run B"], horizontal=True, key="up_tgt") if S[
                                                                                              "system"] == "DEPAC" else "Run A"
        mode = c2.radio("Existing members", ["Replace", "Append"], horizontal=True, key="up_mode")
        dsz = c3.number_input("Default size NB", min_value=0.0, step=25.0, key="up_dsz")
        allc = st.checkbox("Include Air / Branch rows", key="up_all")
        if f is None:
            return
        try:
            df, notes = read_pipe_file(f.name, f.getvalue(), float(dsz), bool(allc))
        except Exception as ex:
            st.error(f"Could not read the file: {ex}")
            return
        if not len(df):
            st.warning(
                "Nothing could be read from this file. Add the pipes in the table below (size, length, unit, end fitting), "
                "then press the button to fill the pipe run.")
            df = pd.DataFrame(
                [dict(type="Pipe", size=float(dsz), length=0.0, unit="m", end="Bend", to_size=0.0, note="")],
                columns=MEMBER_COLS)
        ed = st.data_editor(df, num_rows="dynamic", hide_index=True, key=f"upe_{f.name}_{f.size}",
                            column_config={"type": st.column_config.SelectboxColumn("Type", options=MEMBER_TYPES),
                                           "size": st.column_config.NumberColumn("Size NB", min_value=0.0, step=25.0),
                                           "length": st.column_config.NumberColumn("Length", min_value=0.0),
                                           "unit": st.column_config.SelectboxColumn("Unit", options=list(RISER_UNITS)),
                                           "end": st.column_config.SelectboxColumn("End fitting", options=END_FITTINGS),
                                           "to_size": st.column_config.NumberColumn("To NB", min_value=0.0),
                                           "note": None})
        _lbl = "Fill run A" if tgt == "Run A" else "Fill run B"
        if S["system"] != "DEPAC":
            _lbl = "Fill conveying line"
        if st.button(f"{_lbl} ({len(ed)} rows)", key="up_fill", type="primary"):
            g = "a" if tgt == "Run A" else "b"
            new = ed.copy()
            new["size"] = pd.to_numeric(new["size"], errors="coerce").fillna(0.0)
            new["length"] = pd.to_numeric(new["length"], errors="coerce").fillna(0.0)
            new["to_size"] = pd.to_numeric(new["to_size"], errors="coerce").fillna(0.0)
            new = new[(new["size"] > 0) & (new["length"] > 0)]
            if mode == "Append" and S.get("members" if g == "a" else "members_b") is not None:
                old = S["members" if g == "a" else "members_b"]
                old = old[(pd.to_numeric(old["size"], errors="coerce").fillna(0) > 0) & (
                            pd.to_numeric(old["length"], errors="coerce").fillna(0) > 0)]
                new = pd.concat([old, new], ignore_index=True)
            _n = len(new.head(MAXM))
            if _n == 0:
                st.error(
                    "No row has both a size and a length, so nothing was filled. Enter size and length in the table first.")
                return
            S["pending"] = dict(members_state(new.reindex(columns=MEMBER_COLS).head(MAXM), g),
                                up_msg=f"Filled {_n} member(s) into " + (
                                    "the conveying line" if S["system"] != "DEPAC" else tgt)
                                       + ": members 1 to " + str(_n) + ". Check them below and in the Dashboard.")
            st.rerun()


def member_form(g="a"):
    """Step-by-step member form of one conveying pipe run (g = a / b): member 1 is filled in first, then 2 appears, then 3 ..."""
    nkey = f"nshow_{g}"
    run = g.upper()
    ves_key = "vessels" if g == "a" else "vessels_b"
    S.setdefault(nkey, 1)
    br_on = S["system"] == "DEPAC" and S["branch_mode" if g == "a" else "bB_mode"]
    ck = "copies_a" if g == "a" else "copies_b"
    dep = S["system"] == "DEPAC"
    c_n, c_o, c_v, c_b1, c_b2 = st.columns([1, 1, 1, 0.9, 0.9])
    c_n.number_input(f"Number of lines ({run}1, {run}2 ...)" if dep else "Number of lines", min_value=1, step=1, key=ck)
    if not dep:
        c_o.number_input("Vessel outlet size NB", min_value=0.0, step=25.0, key="ves_out")
    if not br_on:
        c_v.number_input(f"Vessels, run {run}" if dep else "Number of vessels", min_value=1, step=1, key=ves_key)
    c_b1.markdown("<div style='height:1.7rem'></div>", unsafe_allow_html=True)
    c_b2.markdown("<div style='height:1.7rem'></div>", unsafe_allow_html=True)
    if c_b2.button(f"Clear run {run}", key=f"clr_{g}"):
        S["pending"] = members_state(pd.DataFrame(columns=MEMBER_COLS), g);
        st.rerun()
    W = [0.45, 1.1, 1.1, 1.2, 0.9, 1.3, 1.2]
    for c_, t_ in zip(st.columns(W),
                      ["Member", "Type", "Size NB (mm)", "Length", "Unit", "End fitting", "Expand / lateral to NB"]):
        c_.caption(t_)
    rows = []
    i = 0
    while i < MAXM:
        if i >= S[nkey]:
            if i > 0 and rows[-1]["size"] > 0 and rows[-1]["length"] > 0:
                S[nkey] = i + 1  # the next member appears once the previous one is filled in
            else:
                break
        if mkey(i, "len", g) not in S:  # defaults for a new member: same size / unit as the one before
            prev = rows[-1] if rows else None
            S[mkey(i, "type", g)] = "Pipe"
            S[mkey(i, "size", g)] = (
                prev["to_size"] if prev["end"] == "Expander" and prev["to_size"] else prev["size"]) if prev else 0.0
            S[mkey(i, "len", g)] = 0.0
            S[mkey(i, "unit", g)] = prev["unit"] if prev else "m"
            S[mkey(i, "end", g)] = "Bend"
            S[mkey(i, "to", g)] = 0.0
            S[mkey(i, "note", g)] = ""
        cc = st.columns(W)
        cc[0].markdown(f"**{member_no(i)}**")
        typ = cc[1].selectbox("Type", MEMBER_TYPES, key=mkey(i, "type", g), label_visibility="collapsed")
        sz = cc[2].number_input("Size", min_value=0.0, step=25.0, key=mkey(i, "size", g), label_visibility="collapsed")
        ln = cc[3].number_input("Length", min_value=0.0, step=1.0, key=mkey(i, "len", g), label_visibility="collapsed")
        un = cc[4].selectbox("Unit", list(RISER_UNITS), key=mkey(i, "unit", g), label_visibility="collapsed")
        en = cc[5].selectbox("End fitting", END_FITTINGS, key=mkey(i, "end", g), label_visibility="collapsed")
        if en in ("Expander", "Lateral"):
            to = cc[6].number_input("To NB", min_value=0.0, step=25.0, key=mkey(i, "to", g),
                                    label_visibility="collapsed",
                                    help="Expander: the larger size after it. Lateral: outlet size (0 = same).")
        else:
            to = 0.0
        nt = S.get(mkey(i, "note", g), "")  # note column is hidden; the value is kept
        rows.append(dict(type=typ, size=float(sz), length=float(ln), unit=un, end=en, to_size=float(to), note=nt))
        i += 1
    n = len(rows)
    if n > 1 and st.button(f"Remove member {member_no(n - 1)}", key=f"rm_{g}"):
        S["pending"] = {nkey: n - 1, mkey(n - 1, "len", g): 0.0, mkey(n - 1, "size", g): 0.0};
        st.rerun()
    st.caption(
        "Type: Pipe (horizontal) or Riser (vertical). A riser that steps in size is two members: the lower one ends with "
        "Expander (to NB), the next riser member carries the larger size. If the next member has a different size and the "
        "end fitting is not Expander, an expander is added automatically.")
    return pd.DataFrame(rows, columns=MEMBER_COLS)


PRESSURE_UI = S["system"] != "DEPAC"

_components_tabs()
hdr = st.container()  # page heading + project strip, filled further down, shown above the tabs
if PRESSURE_UI:
    # Pressure system: its own, simple window. One conveying line (members 1, 2, 3 ...) times the number of lines.
    t1, t2, t4 = st.tabs(["1  Pressure conveying line", "2  Dashboard", "3  Output: PDF and Excel"])
    with t1:
        st.subheader("Pressure system: conveying line")
        st.info(
            "The route starts with **one TEE below each vessel** (TEE quantity = number of vessels). Enter ONE conveying line as members **1, 2, 3 ...**: fill in 1, then 2 "
            "appears, and so on. Every member has the fitting at its END: Bend (two 45 deg elbows + optional wear piece), Lateral "
            "(KGV on outlet B) or Expander. Give the **number of lines** and the BOM multiplies the whole line by it. "
            "You can fill the members by hand, from an uploaded pipe routing / pipe program, or from both.")
        upload_form()
        S["members"] = member_form("a")
        st.divider()
        _title("Silos")
        st.checkbox("Silos", key="silo_mode",
                    help="Per line: silos - 1 laterals, each with one 45 deg elbow; the last silo gets no lateral, only two 45 deg bends. The total is multiplied by the number of lines.")
        if S["silo_mode"]:
            q1, q2, q3 = st.columns(3)
            q1.number_input("Number of silos", min_value=1, step=1, key="silos")
            q2.number_input("Silo pipe length (m)", min_value=0.0, step=1.0, key="silo_leg")
            q3.number_input("Silo size NB", min_value=0.0, step=25.0, key="silo_sz")
            _n = int(S["silos"])
            _L = int(S["copies_a"])
            st.caption(f"Per line: {_n} silo(s) = " + (
                f"{_n - 1} lateral(s) (one less than the number of silos), each with one 45 deg elbow, then the last "
                f"silo with two 45 deg bends and no lateral. " if _n > 1 else "one silo: two 45 deg bends, no lateral. ")
                       + f"With {_L} line(s) the total is {(_n - 1) * _L} lateral(s).")
    S["members_b"] = pd.DataFrame(columns=MEMBER_COLS)
    _ea, _wa = members_to_elements(S["members"], vessels=int(S["vessels"]), run="A", vessel_size=float(S["ves_out"]))
    _eb, _wb = [], []
else:
    tb, t1, t1b, t2, t4 = st.tabs(
        ["1  Branch lines", "2  Conveying pipe run A", "3  Conveying pipe run B", "4  Dashboard",
         "5  Output: PDF and Excel"])
    with tb:
        st.subheader("Branch lines")
        st.info(
            "Branch lines are kept **separate** from the conveying pipe runs. Set A and set B are the two sets of branch lines "
            "(for example ESP fields 1-3 / 1-4 and 4-9 / 4-10 / 5-9 / 5-10). The branch lines of set A merge into "
            "**conveying pipe run A**, those of set B into **conveying pipe run B** (next tabs).")
        branch_form("A", "branch_mode", "branch_lines", "branch_vessels", "branch_len", "branch_sz", ESP_A, "esp_a")
        st.divider()
        branch_form("B", "bB_mode", "bB_lines", "bB_vessels", "bB_len", "bB_sz", ESP_B, "esp_b")

    with t1:
        st.subheader("Conveying pipe run A" + ("" if S["esp_a"] == "-" else f"  (ESP fields {S['esp_a']})"))
        st.info(
            "The pipes after the branch lines of set A. Number them **1, 2, 3 ...** in the order of the route: fill in **1**, then **2** "
            "appears, then **3**, and so on. Every member has the fitting at its END: Bend (direction change), Lateral or Expander.")
        upload_form()
        S["members"] = member_form("a")

    with t1b:
        st.subheader("Conveying pipe run B" + ("" if S["esp_b"] == "-" else f"  (ESP fields {S['esp_b']})"))
        st.info(
            "A second, separate conveying pipe run (for example the other ESP fields), with its own members **1, 2, 3 ...** and end "
            "fittings. Leave it empty if there is only one run.")
        S["members_b"] = member_form("b")
    _ea, _wa = members_to_elements(S["members"], vessels=int(S["vessels"]), run="A")
    _eb, _wb = members_to_elements(S["members_b"], vessels=int(S["vessels_b"]), run="B")

top_els = _ea + _eb
member_warns = _wa + _wb
if not PRESSURE_UI:
    member_warns = member_warns + esp_warnings(S["esp_a"] if S["branch_mode"] else "-",
                                               S["esp_b"] if S["bB_mode"] else "-")
edited = els_to_df(top_els)
edited.insert(list(edited.columns).index("length_m"), "length_mm", (edited["length_m"] * 1000.0).round(2))

with t2:
    top = st.container()

ej_runs = None
with t2:
    if S["ej_mode"] == "THERMAL":
        st.subheader("Expansion joints (from temperature)")
        st.caption("One row per straight run of pipe (same size, no direction change, expander or fitting in between). "
                   "Type the actual run length in feet, the temperature (blank = the sidebar default) and the material "
                   "(Auto = Steel for IS pipe, NUV for CI pipe). You can add or delete rows.")
        _pp = Project(moc=S["moc"], temp_f=float(S["temp_f"]),
                      elements=df_to_els(edited.assign(
                          length_m=pd.to_numeric(edited["length_mm"], errors="coerce").fillna(0.0) / 1000.0)))
        _base = auto_runs(_pp)
        _sig = abs(
            hash(tuple((round(_fnum(r["size"])), r["location"], round(_fnum(r["length_ft"]), 1)) for r in _base)))
        _bdf = pd.DataFrame(
            [dict(route_row=int(_fnum(r.get("first"))), size=_fnum(r.get("size")), location=r.get("location", "Rack"),
                  material=r.get("material") or "Auto",
                  temp_f=(None if r.get("temp_f") in (None, "") else _fnum(r.get("temp_f"))),
                  length_ft=_fnum(r.get("length_ft"))) for r in _base],
            columns=["route_row", "size", "location", "material", "temp_f", "length_ft"])
        _edr = st.data_editor(
            _bdf, key=f"ejed{S['ver']}_{S['ej_reset']}_{_sig}", num_rows="dynamic", hide_index=True,
            disabled=["route_row"],
            column_config={
                "route_row": st.column_config.NumberColumn("Route row",
                                                           help="First route row of this run (0 = added by hand)"),
                "size": st.column_config.NumberColumn("Size NB (mm)", min_value=0, step=1),
                "location": st.column_config.SelectboxColumn("Location", options=["Rack", "Riser", "Vertical"]),
                "material": st.column_config.SelectboxColumn("Material", options=EJ_MATERIALS),
                "temp_f": st.column_config.NumberColumn("Temp (F)", min_value=-20.0, max_value=800.0, step=5.0,
                                                        help="Blank = sidebar temperature"),
                "length_ft": st.column_config.NumberColumn("Run length (ft)", min_value=0.0, step=1.0, format="%.2f")})
        if st.button("Recalculate runs from the route (discard my edits)"):
            S["ej_reset"] += 1;
            st.rerun()
        ej_runs = [dict(size=_fnum(r["size"]), location=r["location"] if isinstance(r["location"], str) else "Rack",
                        material=r["material"] if isinstance(r["material"], str) else "Auto",
                        temp_f=(None if pd.isna(r["temp_f"]) else float(r["temp_f"])),
                        length_ft=_fnum(r["length_ft"]), first=int(_fnum(r["route_row"]))) for _, r in _edr.iterrows()]

proj = Project(name=S["name"], moc=S["moc"], wear_piece=S["wear"], wear_bend=bool(S["wear_bend"]),
               std_len_ci=float(S["std_ci"]),
               std_len_is=float(S["std_is"]), exp_joint_spacing=float(S["ejs"]), scale=float(S["scale"]),
               system=S["system"], exp_joint_spacing_ci=float(S["ejs_ci"]),
               branch_mode=bool(S["branch_mode"]), branch_lines=int(S["branch_lines"]),
               branch_vessels=int(S["branch_vessels"]), branch_end_kgv=bool(S["branch_kgv"]),
               branch_length_m=float(S["branch_len"]), branch_size=float(S["branch_sz"]),
               branch_lat_vessel=bool(S["branch_latv"]), branch_end_lat=bool(S["branch_endlat"]),
               branchB_mode=bool(S["bB_mode"]), branchB_lines=int(S["bB_lines"]), branchB_vessels=int(S["bB_vessels"]),
               branchB_length_m=float(S["bB_len"]), branchB_size=float(S["bB_sz"]),
               work_mode=bool(S["work_mode"]), work_lines=int(S["work_lines"]), work_length_m=float(S["work_len"]),
               work_size=float(S["work_sz"]), work_orient=S["work_or"],
               silo_mode=bool(S["silo_mode"]), silos=int(S["silos"]), silo_leg_m=float(S["silo_leg"]),
               silo_size=float(S["silo_sz"]),
               members=S["members"].to_dict("records"), vessels=int(S["vessels"]),
               members_b=(S["members_b"].to_dict("records") if S["system"] == "DEPAC" else []),
               vessels_b=int(S["vessels_b"]),
               copies_a=int(S["copies_a"]), copies_b=(int(S["copies_b"]) if S["system"] == "DEPAC" else 1),
               vessel_outlet_size=float(S["ves_out"]),
               esp_a=S["esp_a"], esp_b=S["esp_b"], depac_piece_mm=float(S["depac_piece"]),
               ej_mode=S["ej_mode"], temp_f=float(S["temp_f"]), ej_lookup=S["ej_lookup"],
               ej_trigger_mm=float(S["ej_trig"]),
               ej_ss_max_mm=float(S["ej_ss"]), ej_ls_max_mm=float(S["ej_ls"]), ej_runs=ej_runs,
               elements=df_to_els(
                   edited.assign(length_m=pd.to_numeric(edited["length_mm"], errors="coerce").fillna(0.0) / 1000.0)))
fittings, detail, summ, warns = generate_bom(proj)
run_m = sum(e.length_m for e in expand_branches(proj).elements if e.kind == "PIPE")

_lay_on = True
if _lay_on:
    _lrows, _ltot = pipe_length_breakdown(proj, member_rows=(
        member_rows(S["members"], "A", "-", int(S["copies_a"]), True) if S["system"] != "DEPAC" else
        member_rows(S["members"], "A", S["esp_a"], int(S["copies_a"])) + member_rows(S["members_b"], "B", S["esp_b"],
                                                                                     int(S["copies_b"]))))

with st.sidebar:
    st.download_button("Save project (.pbom)", data=json.dumps(asdict(proj), indent=2).encode("utf-8"),
                       file_name=f"{proj.name or 'project'}.pbom", mime="application/json")

_lines = int(S["copies_a"]) + (int(S["copies_b"]) if proj.system == "DEPAC" else 0)
with hdr:
    st.markdown('<div class="bigimg"><img alt="Piping BOM - Conveying System" src="data:image/svg+xml;base64,'
                + base64.b64encode(
        BANNER_SVG.replace("@@SUB@@", ("DEPAC" if proj.system == "DEPAC" else "PRESSURE") + " CONVEYING SYSTEM").encode(
            "utf-8")).decode("ascii") + '"></div>', unsafe_allow_html=True)
with top:
    if proj.system == "DEPAC":
        st.info(
            "DEPAC vessel outlet: two 30 deg bends back to back, a steel pipe piece, then a lateral. Connections per vessel: "
            "5 x Bev-Steel and 1 x Bev-Bev. Branch lines are in tab 1, the conveying pipe runs A / B in tabs 2 / 3.")
    for w in member_warns:
        st.warning(w)
    for w in warns:
        st.warning(w)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Pipe run", f"{run_m:g} m")
    c2.metric("Pipe lengths", sum(f[3] for f in fittings if f[0].startswith("Pipe")))
    c3.metric("Fittings (excl. pipe)", sum(f[3] for f in fittings if not f[0].startswith("Pipe")))
    c4.metric("Joints", sum(c[2] for c in summ))
st.divider()
with t2:
    if proj.ej_mode == "THERMAL":
        st.subheader("Expansion joint selection")
        _ej = ej_rows(proj)
        if _ej:
            _edf = pd.DataFrame(
                [{"Run": r["run"], "Size NB": r["size"], "Location": r["location"], "Material": r["material"],
                  "Temp (F)": r["temp_f"], "Run (ft)": round(r["length_ft"], 2),
                  "Ex / 100 ft (mm)": round(r["rate"], 1), "Total expansion (mm)": round(r["total_mm"], 2),
                  'Short stroke 2.5"': r["ss"], 'Long stroke 4.5"': r["ls"]} for r in _ej])
            st.dataframe(_edf, hide_index=True, use_container_width=True)
            e1, e2, e3 = st.columns(3)
            e1.metric("Total run", f"{sum(r['length_ft'] for r in _ej):,.1f} ft")
            e2.metric('Short stroke joints (2.5")', sum(r["ss"] for r in _ej))
            e3.metric('Long stroke joints (4.5")', sum(r["ls"] for r in _ej))
            st.caption(
                f"Total expansion under {proj.ej_trigger_mm:g} mm: no joint. Up to {proj.ej_ss_max_mm:g} mm: 1 short stroke. "
                f"Up to {proj.ej_ls_max_mm:g} mm: 1 long stroke. Above that: long joints plus a short or long joint for the "
                "remainder (110 mm = 1 long + 1 short). Rates are the printed table values, in mm per 100 ft.")
        else:
            st.info("No pipe runs yet.")
    left, right = st.columns([1.15, 1])
    with left:
        st.subheader("Fittings and pipe")
        st.dataframe(pd.DataFrame(fittings, columns=["Item", "Size NB", "MOC", "Qty", "Length (m)"])
                     .drop(columns=["MOC"]), hide_index=True)
    with right:
        st.subheader("Connections (joints)")
        if summ:
            st.dataframe(pd.DataFrame(summ, columns=["Joint", "Size NB", "Qty"]), hide_index=True)
    with st.expander("Joint detail (where each joint is)"):
        st.dataframe(pd.DataFrame(detail, columns=["#", "Element", "Size", "Location", "Joint"]), hide_index=True)
    with st.expander("Interactive dashboard view (same data)"):
        if proj.system == "DEPAC":
            st.info(
                "The interactive HTML dashboard uses the Pressure system rules only. For DEPAC use the tables above, the PDF and the Excel.")
        else:
            if proj.ej_mode == "THERMAL":
                st.caption(
                    "This interactive view uses the minimum-spacing rule for expansion joints. The temperature-based "
                    "joints are in the tables, the PDF and the Excel.")
            try:
                import streamlit.components.v1 as components

                components.html(make_bytes(export_dashboard, ".html", proj).decode("utf-8"), height=1500,
                                scrolling=True)
            except Exception as ex:
                st.info(f"Embedded dashboard unavailable ({ex}).")

# ====================================================================
# 4. OUTPUT : PDF and Excel
# ====================================================================
with t4:
    st.subheader("Output")
    base = (proj.name or "piping_bom").replace(" ", "_")
    extra = dict(source="", counts=[], members=[], svgs=[])
    if _lay_on:
        extra["lengths"] = [list(r) for r in _lrows] + [["TOTAL", None, None, _ltot]]
    S.setdefault("item_nos", {});
    S.setdefault("incl", {});
    S.setdefault("drawings", {})
    use_flg = bool(S.get("use_flg", True))
    li = line_items(proj, S["item_nos"], S["incl"], S["drawings"], flanges=use_flg)
    if not li:
        st.info("No BOM yet. Enter the pipe members in tab 1.")
    else:
        extra["bom"] = [[r_["Item Drawing"], r_["Item Number"], r_["Quantity"], r_["Description"]]
                        for r_ in li if S["incl"].get(r_["Description"], "Yes") == "Yes"]
    XL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    o1, o2 = st.columns(2)
    with o1:
        st.markdown("**PDF report**  \nDiagram, extracted data, route, fittings, joints.")
        try:
            st.download_button("Download PDF", data=make_bytes(export_pdf, ".pdf", proj, extra=extra), type="primary",
                               file_name=f"{base}_BOM.pdf", mime="application/pdf")
        except Exception as ex:
            st.error(f"PDF: {ex}")
    with o2:
        st.markdown("**Excel BOM, standard format**  \nSummary, fittings and joints for CI and IS, extracted data.")
        try:
            st.download_button("Download Excel", data=make_bytes(export_xlsx, ".xlsx", proj, extra=extra),
                               type="primary",
                               file_name=f"{base}_BOM.xlsx", mime=XL)
        except Exception as ex:
            st.error(f"Excel: {ex}")

    with st.expander("Excel BOM in your own format"):
        st.caption("Upload your Excel BOM format. The BOM is written under your header row and keeps your formatting. "
                   "Cells with {{project}}, {{date}}, {{moc}}, {{spec}} or {{pipe_run}} are filled in.")
        tpl = st.file_uploader("Your Excel BOM format (.xlsx)", type=["xlsx"], key="tpl")
        if tpl is not None:
            data = tpl.getvalue()
            try:
                det = detect_template(data)
                sheet = st.selectbox("Sheet", list(det))
                hrow = st.number_input("Header row", min_value=1, value=int(det[sheet]["row"]), step=1,
                                       key=f"hr_{tpl.name}_{sheet}")
                heads = headers_of(data, sheet, int(hrow))
                opts = ["(skip)"] + list(heads.values());
                lookup = {v: k for k, v in heads.items()}
                st.markdown("**Match your columns to BOM fields**")
                cols = st.columns(3);
                mapping = {}
                for i, (fld, lab) in enumerate(FIELDS):
                    guess = det[sheet]["map"].get(fld) if int(hrow) == det[sheet]["row"] else None
                    idx = opts.index(heads[guess]) if guess in heads else 0
                    ch = cols[i % 3].selectbox(lab, opts, index=idx, key=f"map_{fld}_{tpl.name}_{sheet}_{int(hrow)}")
                    if ch != "(skip)":
                        mapping[fld] = lookup[ch]
                f1, f2, f3 = st.columns(3)
                inc_conn = f1.checkbox("Include connections (joints)", value=True)
                secs = f2.checkbox("Add section heading rows", value=True)
                clr = f3.checkbox("Clear old rows under header", value=True)
                if "desc" not in mapping:
                    st.warning("Map the Description column to continue.")
                else:
                    lines, _ = bom_lines(proj, inc_conn, secs)
                    meta = dict(project=proj.name, date=datetime.date.today().strftime("%d-%m-%Y"), moc=proj.moc,
                                spec=MOC_TEXT[proj.moc], pipe_run=f"{run_m:g}")
                    out = fill_template(data, sheet, int(hrow), mapping, lines, meta, clr)
                    st.download_button("Download BOM in my format (.xlsx)", data=out, type="primary",
                                       file_name=f"{base}_BOM_{MOC_LABEL[proj.moc]}_myformat.xlsx", mime=XL)
            except Exception as ex:
                st.error(f"Could not use this template: {ex}")
    st.divider()
    cA, cB = st.columns(2)
    with cA:
        if proj.system == "DEPAC":
            st.caption("Standalone HTML dashboard: Pressure system only.")
        else:
            try:
                st.download_button("Standalone web dashboard (.html)", data=make_bytes(export_dashboard, ".html", proj),
                                   file_name=f"{base}_dashboard.html", mime="text/html")
            except Exception as ex:
                st.error(f"Dashboard: {ex}")
    with cB:
        st.download_button("CSV", data=make_bytes(export_csv, ".csv", proj), file_name=f"{base}.csv", mime="text/csv")
