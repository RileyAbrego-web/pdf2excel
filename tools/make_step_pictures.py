"""Draws the 3-step install pictures for the download page (site/img/*.svg)
and, with --png, e-mail-friendly PNG copies (needs Playwright).

    python tools/make_step_pictures.py --png
"""

import sys
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / "site" / "img"
W, H, PW = 1200, 430, 400            # canvas and panel width
GREEN, INK, MUTED, LINE = "#107c41", "#16201b", "#5c6b63", "#d5ddd8"
FONT = "-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif"


def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def text(x, y, t, size=16, weight=400, fill=INK, anchor="start"):
    return (f'<text x="{x}" y="{y}" font-family="{FONT}" font-size="{size}" font-weight="{weight}" '
            f'fill="{fill}" text-anchor="{anchor}">{esc(t)}</text>')


def rect(x, y, w, h, fill="#fff", stroke=LINE, r=10, sw=1.5, extra=""):
    return f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{r}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}" {extra}/>'


def highlight(x, y, w, h):
    """The green ring that says 'click here'."""
    return (rect(x - 6, y - 6, w + 12, h + 12, fill="none", stroke=GREEN, r=12, sw=4) +
            f'<circle cx="{x + w + 4}" cy="{y + h + 4}" r="14" fill="{GREEN}"/>'
            f'<path transform="translate({x + w - 1},{y + h - 5})" '
            f'd="M0 0 L0 15 L4 11.5 L6.8 17.5 L9.2 16.4 L6.5 10.6 L11.5 10.6 Z" fill="#fff"/>')


def button(x, y, w, h, label, primary=False, hl=False):
    s = rect(x, y, w, h, fill=GREEN if primary else "#fff", stroke=GREEN if primary else "#b8c3bd", r=7)
    s += text(x + w / 2, y + h / 2 + 6, label, 16, 600, "#fff" if primary else INK, "middle")
    return s + (highlight(x, y, w, h) if hl else "")


def panel(i, title, body):
    x = i * PW
    head = (f'<g transform="translate({x},0)">' + rect(14, 14, PW - 28, H - 28, fill="#f7f9f8", stroke=LINE, r=18)
            + f'<circle cx="52" cy="56" r="20" fill="{GREEN}"/>' + text(52, 63, str(i + 1), 20, 700, "#fff", "middle")
            + text(84, 63, title, 20, 700))
    arrow = "" if i == 2 else (f'<path d="M{PW - 8} {H / 2} l16 0" stroke="{GREEN}" stroke-width="4"/>'
                               f'<path d="M{PW + 6} {H / 2 - 9} l10 9 l-10 9" fill="none" stroke="{GREEN}" stroke-width="4"/>')
    return head + body + "</g>" + f'<g>{arrow}</g>'


def window(x, y, w, h, title="", dark_bar=False):
    bar = "#e9eeeb" if not dark_bar else "#0b5394"
    s = rect(x, y, w, h, fill="#fff", stroke="#c9d2cd", r=10)
    s += f'<path d="M{x} {y + 10} a10 10 0 0 1 10 -10 h{w - 20} a10 10 0 0 1 10 10 v20 h{-w} z" fill="{bar}"/>'
    if title:
        s += text(x + 14, y + 21, title, 13, 600, "#fff" if dark_bar else MUTED)
    return s


def mac_window(x, y, w, h, title=""):
    s = rect(x, y, w, h, fill="#fff", stroke="#c9d2cd", r=12)
    s += f'<path d="M{x} {y + 12} a12 12 0 0 1 12 -12 h{w - 24} a12 12 0 0 1 12 12 v18 h{-w} z" fill="#eceff1"/>'
    for k, c in enumerate(("#ff5f57", "#febc2e", "#28c840")):
        s += f'<circle cx="{x + 18 + k * 18}" cy="{y + 15}" r="6" fill="{c}"/>'
    if title:
        s += text(x + w / 2, y + 20, title, 13, 600, MUTED, "middle")
    return s


def app_icon(x, y, size=64):
    return (rect(x, y, size, size, fill=GREEN, stroke=GREEN, r=size * 0.22) +
            f'<path d="M{x + size * .28} {y + size * .28} L{x + size * .72} {y + size * .72} M{x + size * .72} '
            f'{y + size * .28} L{x + size * .28} {y + size * .72}" stroke="#fff" stroke-width="{size * .11}" stroke-linecap="round"/>')


def file_icon(x, y, label, color="#5c6b63"):
    return (f'<path d="M{x} {y} h38 l16 16 v52 h-54 z" fill="#fff" stroke="{color}" stroke-width="2.5"/>'
            f'<path d="M{x + 38} {y} v16 h16" fill="none" stroke="{color}" stroke-width="2.5"/>'
            + text(x + 27, y + 50, label, 11, 700, color, "middle"))


def caption(t):
    return text(PW / 2 - 14, H - 40, t, 15, 400, MUTED, "middle")


def svg(panels):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {W} {H}" width="{W}" height="{H}">'
            f'<rect width="{W}" height="{H}" fill="#fff"/>' + "".join(panels) + "</svg>")


# ------------------------------------------------------------------ Windows
def windows():
    p1 = (window(40, 100, 320, 200, "Downloads")
          + file_icon(64, 140, "EXE", "#0078d4")
          + text(132, 160, "PDF2Excel-Windows-", 15, 600) + text(132, 180, "Setup.exe", 15, 600)
          + text(132, 202, "70 MB · Done", 13, 400, MUTED)
          + button(132, 228, 120, 38, "Open file", hl=True)
          + caption("Open the file you downloaded"))
    p2 = (rect(40, 96, 320, 214, fill="#0b5394", stroke="#0b5394", r=10)
          + text(60, 134, "Windows protected your PC", 19, 700, "#fff")
          + text(60, 162, "An unrecognized app was", 14, 400, "#dce8f5")
          + text(60, 180, "prevented from starting.", 14, 400, "#dce8f5")
          + text(60, 212, "More info", 15, 700, "#ffffff")
          + f'<path d="M60 216 h68" stroke="#fff" stroke-width="1.5"/>'
          + highlight(58, 198, 72, 20)
          + rect(214, 254, 128, 38, fill="#0b5394", stroke="#fff", r=4)
          + text(278, 279, "Run anyway", 15, 600, "#fff", "middle")
          + highlight(214, 254, 128, 38)
          + caption("Click “More info”, then “Run anyway”"))
    p3 = (window(40, 96, 320, 214, "PDF to Excel Setup")
          + app_icon(64, 140, 56)
          + text(136, 160, "Ready to install", 17, 700)
          + text(136, 182, "PDF to Excel", 14, 400, MUTED)
          + button(140, 254, 96, 38, "Back")
          + button(246, 254, 96, 38, "Next", primary=True, hl=True)
          + caption("Click Next until it says Finish"))
    return svg([panel(0, "Open", p1), panel(1, "Allow it", p2), panel(2, "Install", p3)])


# ------------------------------------------------------------------ Mac
def mac():
    p1 = (mac_window(40, 96, 320, 214, "PDF to Excel")
          + app_icon(78, 170, 64) + text(110, 256, "PDF2Excel", 13, 600, INK, "middle")
          + f'<path d="M160 202 h70" stroke="{GREEN}" stroke-width="5" stroke-dasharray="10 7"/>'
          + f'<path d="M226 190 l16 12 l-16 12 z" fill="{GREEN}"/>'
          + rect(256, 168, 70, 60, fill="#5aa9f5", stroke="#3f8fe0", r=8)
          + rect(256, 160, 30, 14, fill="#5aa9f5", stroke="#3f8fe0", r=4)
          + text(291, 256, "Applications", 13, 600, INK, "middle")
          + caption("Drag the app into Applications"))
    p2 = (rect(60, 90, 280, 228, fill="#fff", stroke="#c9d2cd", r=16)
          + app_icon(170, 106, 56)
          + text(200, 194, "“PDF2Excel” Not Opened", 16, 700, INK, "middle")
          + text(200, 218, "Apple could not verify it…", 13, 400, MUTED, "middle")
          + button(84, 240, 232, 34, "Done", primary=True, hl=True)
          + text(200, 302, "Move to Trash", 13, 400, MUTED, "middle")
          + caption("Open the app; when warned, click Done"))
    p3 = (mac_window(30, 92, 340, 222, "Privacy & Security")
          + text(52, 148, "Security", 15, 700)
          + text(52, 176, "“PDF2Excel” was blocked to", 14, 400, MUTED)
          + text(52, 194, "protect your Mac.", 14, 400, MUTED)
          + button(216, 216, 132, 36, "Open Anyway", hl=True)
          + text(52, 284, "System Settings › Privacy & Security", 12, 400, MUTED)
          + caption("In Settings, click “Open Anyway”"))
    return svg([panel(0, "Install", p1), panel(1, "First open", p2), panel(2, "Allow it", p3)])


# ------------------------------------------------------------------ Linux
def linux():
    p1 = (window(40, 100, 320, 200, "Downloads")
          + file_icon(70, 140, "TAR.GZ", "#7a4fb5")
          + f'<path d="M140 176 h50" stroke="{GREEN}" stroke-width="5"/><path d="M186 164 l16 12 l-16 12 z" fill="{GREEN}"/>'
          + rect(222, 148, 84, 62, fill="#f3c969", stroke="#d9ab3f", r=8)
          + rect(222, 140, 36, 14, fill="#f3c969", stroke="#d9ab3f", r=4)
          + text(264, 236, "PDF2Excel-Linux", 13, 600, INK, "middle")
          + highlight(62, 132, 70, 84)
          + caption("Double-click the file to extract it"))
    p2 = (rect(40, 96, 320, 214, fill="#1e1e1e", stroke="#1e1e1e", r=10)
          + text(60, 130, "Terminal", 13, 600, "#9aa59f")
          + text(60, 176, "$ cd PDF2Excel-Linux", 16, 400, "#d4d4d4")
          + text(60, 208, "$ ./install.sh", 18, 700, "#7ee787")
          + text(60, 240, "Installed. Launch “PDF to Excel”", 14, 400, "#9aa59f")
          + highlight(58, 190, 134, 26)
          + caption("In that folder, run ./install.sh"))
    p3 = (window(40, 96, 320, 214, "Applications")
          + app_icon(170, 136, 60) + text(200, 222, "PDF to Excel", 15, 700, INK, "middle")
          + highlight(150, 128, 100, 104)
          + caption("Open it from your app menu"))
    return svg([panel(0, "Extract", p1), panel(1, "Install", p2), panel(2, "Open", p3)])


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    pics = {"steps-windows": windows(), "steps-mac": mac(), "steps-linux": linux()}
    for name, content in pics.items():
        (OUT / f"{name}.svg").write_text(content, encoding="utf-8")
    if "--png" in sys.argv:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            b = p.chromium.launch()
            page = b.new_page(viewport={"width": W, "height": H}, device_scale_factor=2)
            for name in pics:
                page.goto((OUT / f"{name}.svg").as_uri())
                page.screenshot(path=str(OUT / f"{name}.png"))
            b.close()
    print("wrote", ", ".join(sorted(p.name for p in OUT.iterdir())))


if __name__ == "__main__":
    main()
