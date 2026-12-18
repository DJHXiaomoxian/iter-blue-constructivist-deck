"""inklab backgrounds. python3 -I render_k.py <torus|torus_sec|paper> <out_dir> [signal_hex]
paper     : still PNG — warm paper, soft vignette, fine multiply grain
torus     : 10 s seamless loop — the ITER vessel as a D-section torus wireframe (ink, depth-faded) with a magnetic
            field line (q = 3) and a travelling plasma head in the signal colour; spins 120° per loop → no seam
torus_sec : same machine, huge and faint, behind section dividers / closing page"""
import sys, os, math, subprocess
import numpy as np, cairo
from PIL import Image

STYLE, OUT = sys.argv[1], sys.argv[2]
SIG = sys.argv[3] if len(sys.argv) > 3 else "004EA1"
W, H, FPS, T = 1920, 1080, 30, 10.0
N = int(FPS * T); TAU = 2 * math.pi
def hexc(h, a=1.0): return (int(h[0:2], 16) / 255, int(h[2:4], 16) / 255, int(h[4:6], 16) / 255, a)


def paper_base():
    yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
    d = np.sqrt(((xx - W * .5) / (W * .6)) ** 2 + ((yy - H * .45) / (H * .475)) ** 2)
    t = np.clip((d - .45) / .55, 0, 1)[..., None]
    img = np.array([246, 245, 242], np.float32) * (1 - t) + np.array([232, 230, 225], np.float32) * t
    g = np.random.default_rng(4).normal(0, 1, (H, W)).astype(np.float32)
    g = (g - g.min()) / (g.max() - g.min())
    img *= (1 - 0.055 * (1 - g))[..., None]
    return np.clip(img, 0, 255).astype(np.uint8)


BASE = paper_base()
if STYLE == "paper":
    Image.fromarray(BASE).save(f"{OUT}/k_paper.png"); print("done paper"); sys.exit()

CFG = {"torus": dict(x=1300, y=560, s=345, a=1.0, tilt=1.05), "torus_sec": dict(x=960, y=600, s=640, a=.16, tilt=1.4)}[STYLE]
Rm, Am, KAP, DEL, NP, NT, Q = 1.0, .36, 1.7, .33, 36, 13, 3.0


def pt(phi, t, ct, st, cs, ss):
    r = Rm + Am * math.cos(t + DEL * math.sin(t)); z = KAP * Am * math.sin(t)
    x, y = r * math.cos(phi), r * math.sin(phi)
    x1, y1 = x * cs - y * ss, x * ss + y * cs
    y2, z2 = y1 * ct - z * st, y1 * st + z * ct
    f = 4.2 / (4.2 + y2)
    return x1 * f, -z2 * f, y2


def frame(tn):
    s = cairo.ImageSurface(cairo.FORMAT_RGB24, W, H); g = cairo.Context(s)
    src = np.zeros((H, W, 4), np.uint8); src[..., :3] = BASE[..., ::-1]
    np.copyto(np.ndarray((H, W, 4), np.uint8, s.get_data()), src); s.mark_dirty()
    c = CFG; tilt = c["tilt"] + 0.04 * math.sin(TAU * tn); sp = TAU / 3 * tn
    ct, st, cs, ss = math.cos(tilt), math.sin(tilt), math.cos(sp), math.sin(sp)
    g.translate(c["x"], c["y"]); g.scale(c["s"], c["s"]); g.set_line_cap(cairo.LINE_CAP_ROUND)
    for i in range(NP):                      # poloidal D sections, every 4th heavy
        phi = i / NP * TAU; major = i % 4 == 0
        P = pt(phi, 0, ct, st, cs, ss); g.set_line_width((1.6 if major else .8) / c["s"])
        for j in range(1, 57):
            Qp = pt(phi, j / 56 * TAU, ct, st, cs, ss)
            a = max(.04, min(1, (1.25 - (P[2] + Qp[2]) * .5) / 2.3))
            g.set_source_rgba(.067, .067, .067, a * c["a"] * (.95 if major else .42))
            g.move_to(P[0], P[1]); g.line_to(Qp[0], Qp[1]); g.stroke(); P = Qp
    g.set_line_width(.7 / c["s"])
    for i in range(NT):                      # toroidal rings
        t = i / NT * TAU; P = pt(0, t, ct, st, cs, ss)
        for j in range(1, 97):
            Qp = pt(j / 96 * TAU, t, ct, st, cs, ss)
            a = max(.03, min(1, (1.25 - (P[2] + Qp[2]) * .5) / 2.3))
            g.set_source_rgba(.067, .067, .067, a * c["a"] * .45)
            g.move_to(P[0], P[1]); g.line_to(Qp[0], Qp[1]); g.stroke(); P = Qp
    base = TAU * tn; L = 220                  # field line q = 3 with a travelling plasma head
    for j in range(L):
        tt = base - j * .045
        p1 = pt(tt / Q, tt, ct, st, cs, ss); p2 = pt((tt - .045) / Q, tt - .045, ct, st, cs, ss)
        g.set_source_rgba(*hexc(SIG, (1 - j / L) ** 2 * c["a"])); g.set_line_width((2.2 * (1 - j / L) + .4) / c["s"])
        g.move_to(p1[0], p1[1]); g.line_to(p2[0], p2[1]); g.stroke()
    Hh = pt(base / Q, base, ct, st, cs, ss)
    g.set_source_rgba(*hexc(SIG, c["a"])); g.arc(Hh[0], Hh[1], 5 / c["s"], 0, TAU); g.fill()
    return np.ndarray((H, W, 4), np.uint8, s.get_data())[..., [2, 1, 0]].copy()


name = f"k_{STYLE}"
if os.environ.get("PREVIEW"):
    Image.fromarray(frame(.2)).resize((960, 540)).save(f"pvk_{STYLE}.png"); sys.exit()
enc = subprocess.Popen(["ffmpeg", "-loglevel", "error", "-y", "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{W}x{H}", "-r", str(FPS), "-i", "-",
                        "-c:v", "libx264", "-preset", "veryfast", "-crf", "19", "-pix_fmt", "yuv420p", "-profile:v", "high", "-level", "4.1", "-g", "300",
                        "-movflags", "+faststart", f"{OUT}/{name}.mp4"], stdin=subprocess.PIPE)
for i in range(N):
    f = frame(i / N)
    if i == 0: Image.fromarray(f).save(f"{OUT}/{name}.png")
    enc.stdin.write(f.tobytes())
enc.stdin.close(); enc.wait(); print("done", STYLE)