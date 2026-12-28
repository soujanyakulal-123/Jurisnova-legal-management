"""One-time recolor: old navy/gold palette -> JurisNova Legal Plum palette.
Run once from inside the static folder:  python recolor.py
(The files delivered with this script are already recolored, so you only need it for other pages.)"""
import glob, re
MAP = {
 "#16365c": "#3E263F", "#0f2744": "#2F1D30", "#13233d": "#241526", "#1f3556": "#3A2A3C",
 "#18304f": "#33223A", "#1d4a7e": "#573A59", "#1f5290": "#3E263F", "#c9a94f": "#B49A65",
 "#b3923a": "#9C8452", "#d8bb63": "#C7B084", "#1c2430": "#29272B", "#5b7fa8": "#88758A",
 "#f5f7fb": "#F7F5F0", "#e6edf8": "#F3EEF3", "#dfe8f6": "#EDE7EC", "#e5e8ee": "#E6DFE6",
 "#6b7686": "#6E6272", "#5b6573": "#6E6272", "#3b4656": "#3D3640", "#8d99ae": "#A895AB",
}
for f in glob.glob("*.html") + glob.glob("*.js") + glob.glob("*.css"):
    t = open(f, encoding="utf-8").read()
    for old, new in MAP.items():
        t = re.sub(re.escape(old), new, t, flags=re.I)
    t = t.replace("rgba(22,54,92", "rgba(62,38,63").replace("rgba(201,169,79", "rgba(180,154,101")
    open(f, "w", encoding="utf-8").write(t)
print("done")