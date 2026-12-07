---
name: jothor-design
description: Make social-media appeal posts for the Jothor Alataa charity (جذور العطاء) in Gaza in its approved house style - rounded photo frame, logo card at the top, red "غزة" badge, white heart line, green donate button, WhatsApp pill. Use when the user asks for a design, post, poster or appeal (مناشدة، تصميم، بوست) for جذور العطاء - orphan sponsorship, tents, tarps (شوادر), food, water, winter aid, etc.
---

# Jothor Alataa appeal posts (تصاميم جذور العطاء)

One fixed, approved layout (1080x1350, 4:5 for Facebook/Instagram). Only the photo and
the words change between campaigns. Do not redesign it; the user approved this look.

Layout, top to bottom:
1. White logo card hanging from the top edge (the real logo, `assets/logo.png`; never retype the name instead).
2. Red badge `غـزة` with a heart pin, top right.
3. `t1` - small white line (the situation).
4. `t2` - big bold headline, 1-2 lines (the appeal).
5. `sub` - one short supporting line (who suffers and how).
6. The photo: a real field photo fills the frame; optionally a person (usually a child) cut out and placed in front.
7. Green button `#3BB34A` with the call to action.
8. White WhatsApp pill: `واتساب: +970597127081`.
Brand colours: green `#3BB34A`, red `#E52521`, black, white. Font: Cairo (bundled).

## Photos

- Use the user's own real photos from the field. Ask for them if none were sent.
  Never use another organisation's campaign photo, and avoid AI-generated "beneficiaries":
  donors are being shown a real need.
- Phone screenshots are fine: pass `bg_crop` / `subject_crop` to cut off the
  status bar, date bar and thumbnail strip (find the photo's pixel box first with PIL;
  screenshots are usually 1320 px wide).
- Keep the person's colours as they are (the user asked for this); only the background is toned down.
- Background with no person: the photo shows sharp (good for a scene that tells the story itself,
  e.g. flooded tents). With a person: the background is slightly blurred and darkened.

## Making a post

1. Write a config JSON next to the photos (see `examples/`):

```json
{
  "background": "photos/tents.png",
  "bg_crop": [0, 1066, 1320, 1800],
  "bg_position": "50% 50%",
  "subject": "photos/child.png",
  "subject_crop": [0, 150, 1320, 2500],
  "subject_width": 470,
  "subject_bottom": -90,
  "t1": "مياه الأمطار تتسرّب إلى الخيام",
  "t2": ["شادرٌ واحد", "يحمي عائلة من المطر"],
  "sub": "عائلات نازحة تحتاج شوادر تحمي خيامها المهترئة",
  "button": "تبرّع بشادر الآن",
  "output": "shawader-gaza.png"
}
```

2. Run: `python3 <skill>/scripts/make_post.py config.json`
   Needs Python with Pillow, numpy, scipy, `rembg[cpu]` (only when there is a `subject`), and
   Node with Playwright + Chromium. Install what is missing (`pip install "rembg[cpu]"`).
3. Look at the PNG (downscale to ~540 px wide and view it) and fix, by editing the config only:
   - The button must not cover the person's face: raise `subject_bottom` or reduce `subject_width`.
   - The person's head must not run into the `sub` line: lower `subject_bottom` / reduce width.
   - A full-body photo: use a negative `subject_bottom` so the legs go below the frame.
   - `bg_position` picks which part of a landscape photo shows (`"30% 50%"` = more of the left side).
   - Keep `t2` lines short (≤ ~22 chars each); keep `sub` to one line (≤ ~50 chars). The script
     shrinks the type for longer text, but shorter Arabic copy reads better.
4. Send the PNG to the user. Make one separate post per need (tents, tarps, food...) unless asked otherwise.

## Numbers and statistics

A real number pushes people to give: highlight it in `t2` with `[[...]]` (red pill) and set `source`
(a small credit line under the text). Only use figures from a named, published source
(UN OCHA, UNRWA, WHO...), found with a web search at the time, and say which in `source`.
Never invent or round up figures. A dry photo with a rain message: keep `rain: false`
(don't fake weather) and turn `hearts` off for disaster scenes. See `examples/rain-stat.json`.

## Copy guidance (Arabic)

Dignified and honest: show the real hardship (cold, rain, flooded tents, children without a provider)
without exaggeration or invented numbers. Pattern that worked:
- Orphans: t1 `بكفالتك الشهرية` / t2 `تصبح العائلة والدفء` + `ليتيم في خيام غزة` /
  sub `فقدوا أحد والديهم أو كليهما.. ولا معيل لهم في برد الشتاء` / button `اكفل يتيمًا الآن`
- Tents: t1 `الشتاء قاسٍ.. والخيام لا تحمي` / t2 `أهل غزة بحاجة` + `إلى خيام تؤويهم` / button `تبرّع بخيمة الآن`
- Tarps: as in the example above.

## Files

- `assets/template.html` - the layout with `{{PLACEHOLDERS}}`; change it only to change the house style for every post.
- `assets/logo.png` - the official logo (cropped). `assets/*.woff2` - Cairo font.
- `scripts/make_post.py` - cut-out, fill-in and render.
- `examples/*.json` - the approved posts (orphans, tents, tarps, rain + statistic).
