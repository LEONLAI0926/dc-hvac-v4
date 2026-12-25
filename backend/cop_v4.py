import json
import os

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
COP_V4_PATH = os.path.join(BASE_DIR, "data", "cop_library_v4.json")

_COP_V4_CACHE = None


def load_cop_v4() -> dict:
    global _COP_V4_CACHE
    if _COP_V4_CACHE is None:
        with open(COP_V4_PATH, "r", encoding="utf-8") as f:
            _COP_V4_CACHE = json.load(f)
    return _COP_V4_CACHE


def _interp_1d(x: float, xs: list, ys: list) -> float:
    if not xs:
        return 0.0
    if x <= xs[0]:
        return float(ys[0])
    if x >= xs[-1]:
        return float(ys[-1])
    # Binary search / linear scan (lists are short: 10~44 items)
    for i in range(len(xs) - 1):
        if xs[i] <= x <= xs[i + 1]:
            dx = xs[i + 1] - xs[i]
            if dx <= 0:
                return float(ys[i])
            t = (x - xs[i]) / dx
            return float(ys[i]) + t * (float(ys[i + 1]) - float(ys[i]))
    return float(ys[-1])


def lookup_dx_dual_cop(t_water_in: float) -> float:
    """17-point real measured water-cooled DX dual-source COP (17~33C, includes compressor + indoor fan)."""
    lib = load_cop_v4()["dx_dual"]
    return _interp_1d(t_water_in, lib["temps"], lib["cops"])


def lookup_multi_fp_cop(vendor: str, tdb: float, eff_lr: float = 1.0) -> float:
    """4-vendor multi-fluoropump COP (100% curve + part-load efficiency boost)."""
    vendors = load_cop_v4()["multi_fp_vendors"]
    vd = vendors.get(vendor, vendors["参考机型A"])
    base = _interp_1d(tdb, vd["temps"], vd["cops"])
    # Part-load / hot-standby gain calibrated to Huizhou measured hot-standby ratio (~1.12x at 80%, ~1.18x at 70%)
    if eff_lr < 0.99:
        boost = 1.0 + min(0.28, (1.0 - eff_lr) * 0.62)
        return base * boost
    return base


def lookup_shu_cop(vendor: str, tdb: float, load_pct: float) -> float:
    """Bilinear interpolation on 4-vendor SHU 200kW real matrix (-2..41C x 40..100% load)."""
    vendors = load_cop_v4()["shu_vendors"]
    vd = vendors.get(vendor, vendors["参考机型A"])
    temps = vd["temps"]
    lps = vd["load_pcts"]
    mat = vd["cop_by_load"]

    lp = max(float(lps[0]), min(float(lps[-1]), float(load_pct)))
    # Find bracketing load_pcts
    lo_lp = lps[0]
    hi_lp = lps[-1]
    for i in range(len(lps) - 1):
        if lps[i] <= lp <= lps[i + 1]:
            lo_lp, hi_lp = lps[i], lps[i + 1]
            break
    c_lo = _interp_1d(tdb, temps, mat[str(lo_lp)])
    if hi_lp == lo_lp:
        return c_lo
    c_hi = _interp_1d(tdb, temps, mat[str(hi_lp)])
    w = (lp - lo_lp) / (hi_lp - lo_lp)
    return c_lo + w * (c_hi - c_lo)


def _eval_iec_profile(prof: dict, tdb: float, twb: float):
    """Evaluate single IEC/AHU unit (in_fan_kw, out_fan_kw, pump_kw, comp_kw, water_kgh, mode_idx)."""
    in_fan = float(prof["in_fan_kw"])
    if tdb <= float(prof["dry_tdb_max"]):
        xs = [p[0] for p in prof["dry_curve"]]
        ys = [p[1] for p in prof["dry_curve"]]
        out_fan = _interp_1d(tdb, xs, ys)
        return in_fan, out_fan, 0.0, 0.0, 0.0, 0  # dry
    elif twb < float(prof["dx_twb_min"]):
        xs = [p[0] for p in prof["wet_curve"]]
        out_fan = _interp_1d(twb, xs, [p[1] for p in prof["wet_curve"]])
        w_kgh = _interp_1d(twb, xs, [p[2] for p in prof["wet_curve"]])
        return in_fan, out_fan, float(prof["pump_kw"]), 0.0, max(0.0, w_kgh), 1  # wet-only
    else:
        xs = [p[0] for p in prof["dx_curve"]]
        out_fan = _interp_1d(twb, xs, [p[1] for p in prof["dx_curve"]])
        comp = _interp_1d(twb, xs, [p[2] for p in prof["dx_curve"]])
        w_kgh = _interp_1d(twb, xs, [p[3] for p in prof["dx_curve"]])
        # Gentle extrapolation if twb exceeds max Xiamen bin
        if twb > xs[-1]:
            comp += (twb - xs[-1]) * 3.8
            w_kgh += (twb - xs[-1]) * 12.0
        return in_fan, out_fan, float(prof["pump_kw"]), max(0.0, comp), max(0.0, w_kgh), 2  # wet+DX


def eval_iec_ahu_unit(tdb: float, twb: float, unit_load_ratio: float):
    """
    Evaluate per-250kW-unit IEC/AHU power & water at arbitrary unit_load_ratio (0.50 ~ 1.00),
    interpolating smoothly between real measured 100% (250kW) and 80% (200kW) profiles.
    Returns: (cap_kw, in_fan_kw, out_fan_kw, pump_kw, comp_kw, water_kgh, mode_idx)
    """
    profs = load_cop_v4()["iec_ahu"]["profiles"]
    p100 = profs["100"]
    p80 = profs["80"]
    r = max(0.50, min(1.00, float(unit_load_ratio)))
    cap_kw = 250.0 * r

    if r >= 0.999:
        fi, fo, wp, cp, w, m = _eval_iec_profile(p100, tdb, twb)
        return cap_kw, fi, fo, wp, cp, w, m
    if abs(r - 0.80) < 0.005:
        fi, fo, wp, cp, w, m = _eval_iec_profile(p80, tdb, twb)
        return cap_kw, fi, fo, wp, cp, w, m
    if r > 0.80:
        w1 = (r - 0.80) / 0.20
        a = _eval_iec_profile(p80, tdb, twb)
        b = _eval_iec_profile(p100, tdb, twb)
        return (
            cap_kw,
            a[0] + w1 * (b[0] - a[0]),
            a[1] + w1 * (b[1] - a[1]),
            a[2] + w1 * (b[2] - a[2]),
            a[3] + w1 * (b[3] - a[3]),
            a[4] + w1 * (b[4] - a[4]),
            b[5] if w1 >= 0.5 else a[5],
        )
    # r < 0.80: scale gently from 80% profile via fan affinity & linear load
    a = _eval_iec_profile(p80, tdb, twb)
    scale = r / 0.80
    return (
        cap_kw,
        a[0] * (scale ** 1.8),
        a[1] * (scale ** 1.6),
        a[2],
        a[3] * scale,
        a[4] * scale,
        a[5],
    )
