"""Source-image quality preflight and resolution-aware placement (V1.2.1).

Effective resolution = source pixels per inch of slide, after the crop needed
to fill the placement box (cover-fit). A 16:9 slide shown full-screen on a
1920-px display is ~144 px per slide-inch, so:

  SHARP       >= 144 ppi   holds up full-screen / projected
  ACCEPTABLE  110 - 144    fine on a laptop screen; slightly soft projected
  SOFT        80 - 110     visibly soft when enlarged - flag
  POOR        < 80         avoid at this size

Images are embedded byte-for-byte (python-pptx does not re-encode), cropping
uses non-destructive srcRect, and aspect ratio is never distorted.
"""
import hashlib, os
from PIL import Image

SHARP, ACCEPTABLE, SOFT = 144, 110, 80
FULL_BLEED_MIN = 130          # below this a full-bleed cover is replaced by a framed cover
SLIDE_W, SLIDE_H = 13.333, 7.5


def verdict(ppi):
    if ppi >= SHARP:
        return "SHARP"
    if ppi >= ACCEPTABLE:
        return "ACCEPTABLE"
    if ppi >= SOFT:
        return "SOFT"
    return "POOR"


def px(path):
    with Image.open(path) as im:
        return im.size


def sha1(path):
    return hashlib.sha1(open(path, "rb").read()).hexdigest()


def eff_ppi(size, box_w, box_h):
    w, h = size
    return min(w / box_w, h / box_h)


def crop_pct(size, box_w, box_h):
    ar, bar = size[0] / size[1], box_w / box_h
    return round(100 * (1 - min(ar, bar) / max(ar, bar)), 1)


def fit_box(size, max_w, max_h, min_ppi=SHARP, min_frac=0.62, ar_slack=1.35):
    """Choose a placement box no larger than max_w x max_h whose aspect is close to the
    source (limits cropping) and that is shrunk toward min_ppi, but not below min_frac
    of the largest candidate. Returns (w, h, ppi)."""
    iar, mar = size[0] / size[1], max_w / max_h
    ar = min(max(iar, mar / ar_slack), mar * ar_slack)
    w = min(max_w, max_h * ar); h = w / ar
    ppi = eff_ppi(size, w, h)
    if ppi < min_ppi:
        k = max(ppi / min_ppi, min_frac)
        w, h = w * k, h * k
        ppi = eff_ppi(size, w, h)
    return round(w, 3), round(h, 3), ppi


def record(path, role, slide, box_w, box_h, layout, base=""):
    size = px(path)
    p = eff_ppi(size, box_w, box_h)
    return {"file": os.path.relpath(path, base) if base else os.path.basename(path), "role": role, "slide": slide,
            "px": f"{size[0]}×{size[1]}", "box_in": f"{box_w:.2f}×{box_h:.2f}", "ppi": round(p),
            "verdict": verdict(p), "crop_pct": crop_pct(size, box_w, box_h), "layout": layout, "sha1": sha1(path)}


def candidates(a, base, roles):
    out = []
    for ph in (a.get("deck") or {}).get("photos", []):
        fp = os.path.join(base, ph.get("path", ""))
        if ph.get("role") in roles and os.path.exists(fp):
            out.append((ph, fp, px(fp)))
    return out


def pick_cover(a, base):
    """Best exterior/cover image by full-bleed effective resolution; ties favour role 'cover'."""
    c = candidates(a, base, ("cover", "exterior"))
    if not c:
        return None
    c.sort(key=lambda t: (eff_ppi(t[2], SLIDE_W, SLIDE_H), t[0].get("role") == "cover"), reverse=True)
    ph, fp, size = c[0]
    fb = eff_ppi(size, SLIDE_W, SLIDE_H)
    return {"photo": ph, "path": fp, "size": size, "full_bleed_ppi": fb, "full_bleed": fb >= FULL_BLEED_MIN}


def preflight(a, base):
    """Pixel inventory + planned-placement verdicts, for the checkpoint and checklist."""
    rows, flags = [], []
    photos = (a.get("deck") or {}).get("photos", [])
    if not photos:
        return rows, ["No property photos supplied: typographic cover, no photo panels."]
    cov = pick_cover(a, base)
    for ph in photos:
        fp = os.path.join(base, ph.get("path", ""))
        if not os.path.exists(fp):
            flags.append(f"{ph.get('path')}: file not found.")
            continue
        size = px(fp)
        fb = eff_ppi(size, SLIDE_W, SLIDE_H)
        rows.append({"file": ph["path"], "role": ph.get("role"), "px": f"{size[0]}×{size[1]}",
                     "full_bleed_ppi": round(fb), "max_sharp_width_in": round(size[0] / SHARP, 1),
                     "synthetic": bool(ph.get("synthetic"))})
    if cov and not cov["full_bleed"]:
        w = cov["size"][0]
        flags.append(f"Best exterior ({os.path.basename(cov['path'])}, {cov['size'][0]}×{cov['size'][1]} px) gives "
                     f"~{cov['full_bleed_ppi']:.0f} ppi full-bleed; a framed cover will be used. "
                     f"A ≥2,000-px-wide exterior allows a sharp full-bleed cover.")
    small = [r for r in rows if r["role"] != "cover" and int(r["px"].split("×")[0]) < 1000]
    if small:
        flags.append(f"{len(small)} image(s) under 1,000 px wide ({', '.join(os.path.basename(r['file']) for r in small)}); "
                     f"placed at ≤{max(r['max_sharp_width_in'] for r in small):.1f} in wide to limit softness.")
    return rows, flags
