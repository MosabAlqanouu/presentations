#!/usr/bin/env python3
"""Build a Jothor Alataa (جذور العطاء) appeal post from a JSON config.

Usage:  python3 make_post.py config.json

Config keys (paths are relative to the config file):
  background      (required) photo for the full frame (tents, camp, rubble...)
  bg_crop         optional [left, top, right, bottom] pixel box to crop the background
                  first (use it to drop phone-screenshot bars)
  bg_position     CSS object-position, default "50% 50%"
  subject         optional photo of a person (child, family) to cut out and place in front
  subject_crop    optional [l, t, r, b] crop applied before the cutout
  subject_width   px width of the cutout inside the 1000px frame, default 620
  subject_bottom  px from the frame bottom, default 70 (raise it if the button covers the face;
                  negative values push a full-body photo's legs below the frame)
  subject_left    horizontal centre of the person in % of the frame, default 50
  badge           default "غـزة"
  t1              small top line
  t2              big headline; use a list for several lines
  sub             one supporting line under the headline
  button          call-to-action, e.g. "تبرّع الآن"
  whatsapp        default "+970597127081"
  rain            true/false, faint rain streaks (default true; turn off if the photo is dry
                  and the post talks about rain - don't fake weather the photo doesn't show)
  hearts          true/false, the white heart line (default true; off for disaster scenes)
  bg_filter       extra CSS filter for the background, e.g. "saturate(.7) hue-rotate(-8deg)"
  Highlight a number or word in t2 with [[...]], e.g. "[[226 ألف]] نازح" -> red pill.
  source          small credit line bottom-left for a statistic, e.g. "المصدر: الأمم المتحدة OCHA"
  output          output PNG path (1080x1350)
"""
import json, os, shutil, subprocess, sys, tempfile, html

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "..", "assets")


def cutout(src, dst, crop=None):
    from PIL import Image
    import numpy as np
    from rembg import remove, new_session
    from scipy import ndimage
    im = Image.open(src).convert("RGB")
    if crop:
        im = im.crop(tuple(crop))
    out = remove(im, session=new_session("isnet-general-use"), alpha_matting=True)
    a = np.array(out)
    m = a[..., 3] > 40
    lab, n = ndimage.label(m)
    if n:
        sizes = ndimage.sum(m, lab, range(1, n + 1))
        keep = ndimage.binary_fill_holes(lab == (int(np.argmax(sizes)) + 1))
        keep = ndimage.binary_dilation(keep, iterations=2)
        a[..., 3] = np.where(keep, a[..., 3], 0)
    o = Image.fromarray(a)
    o.crop(o.getbbox()).save(dst)


def main(cfg_path):
    cfg = json.load(open(cfg_path, encoding="utf-8"))
    base = os.path.dirname(os.path.abspath(cfg_path))
    p = lambda x: x if os.path.isabs(x) else os.path.join(base, x)
    work = tempfile.mkdtemp(prefix="jothor_")
    for f in os.listdir(ASSETS):
        if f != "template.html":
            shutil.copy(os.path.join(ASSETS, f), work)

    from PIL import Image
    bg = Image.open(p(cfg["background"])).convert("RGB")
    if cfg.get("bg_crop"):
        bg = bg.crop(tuple(cfg["bg_crop"]))
    bg.save(os.path.join(work, "bg.jpg"), quality=95)

    has_subject = bool(cfg.get("subject"))
    subject_tag = ""
    if has_subject:
        cutout(p(cfg["subject"]), os.path.join(work, "subject.png"), cfg.get("subject_crop"))
        subject_tag = '<img class="subject" src="subject.png" alt="">'

    t2 = cfg.get("t2", "")
    lines = t2 if isinstance(t2, list) else [t2]
    import re as _re
    hl = lambda t: _re.sub(r"\[\[(.+?)\]\]", r'<span class="hl">\1</span>', html.escape(t))
    t2_html = "<br>".join(hl(l) for l in lines)
    longest = max(len(l.replace("[[", "").replace("]]", "")) for l in lines) if lines else 0
    t2_size = 84 if longest <= 22 else 72 if longest <= 27 else 62
    sub_top = 290 + int(t2_size * 1.22 * len(lines)) + 12
    sub = cfg.get("sub", "")
    sub_size = 34 if len(sub) <= 48 else 30 if len(sub) <= 55 else 27

    rep = {
        "BACKGROUND": "bg.jpg",
        "BG_POSITION": cfg.get("bg_position", "50% 50%"),
        # blurred + darker behind a cut-out person; sharper when the photo itself is the story
        "BG_BLUR": "2" if has_subject else "0",
        "BG_BRIGHTNESS": ".85" if has_subject else ".95",
        "BG_FILTER_EXTRA": cfg.get("bg_filter", ""),
        "SOURCE": html.escape(cfg.get("source", "")),
        "SRC_TOP": str(sub_top + 62),
        "SRC_DISPLAY": "block" if cfg.get("source") else "none",
        "LOOP_DISPLAY": "block" if cfg.get("hearts", True) else "none",
        "RAIN_DISPLAY": "block" if cfg.get("rain", True) else "none",
        "SUBJECT_TAG": subject_tag,
        "SUBJECT_WIDTH": str(cfg.get("subject_width", 620)),
        "SUBJECT_BOTTOM": str(cfg.get("subject_bottom", 70)),
        "BADGE": html.escape(cfg.get("badge", "غـزة")),
        "T1": html.escape(cfg.get("t1", "")),
        "T2": t2_html,
        "T2_SIZE": str(t2_size),
        "SUB_TOP": str(sub_top),
        "SUB": html.escape(sub),
        "SUB_SIZE": str(sub_size),
        "SUBJECT_LEFT": str(cfg.get("subject_left", 50)),
        "BUTTON": html.escape(cfg.get("button", "تبرّع الآن")),
        "WHATSAPP": html.escape(cfg.get("whatsapp", "+970597127081")),
    }
    tpl = open(os.path.join(ASSETS, "template.html"), encoding="utf-8").read()
    for k, v in rep.items():
        tpl = tpl.replace("{{%s}}" % k, v)
    page = os.path.join(work, "index.html")
    open(page, "w", encoding="utf-8").write(tpl)

    out = p(cfg.get("output", "jothor-post.png"))
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    js = (
        "const {chromium}=require('playwright');(async()=>{const b=await chromium.launch();"
        "const pg=await b.newPage({viewport:{width:1080,height:1350},deviceScaleFactor:2});"
        "await pg.goto('file://'+process.argv[1]);await pg.evaluate(()=>document.fonts.ready);"
        "await pg.waitForTimeout(300);await pg.screenshot({path:process.argv[2]});await b.close();})();"
    )
    subprocess.run(["node", "-e", js, page, out], check=True)
    print(out)
    print("work dir (edit index.html there for one-off tweaks):", work)


if __name__ == "__main__":
    main(sys.argv[1])
