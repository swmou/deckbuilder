"""Render a .pptx to per-slide JPGs for the visual-critique pass.

Usage:
    python render.py examples/hldi_deck.pptx
    python render.py mydeck.pptx --dpi 150

Requires LibreOffice (`soffice`) and Poppler (`pdftoppm`) on PATH:
    macOS:   brew install --cask libreoffice ; brew install poppler
    Ubuntu:  sudo apt install libreoffice poppler-utils
    Windows: install LibreOffice; pdftoppm via poppler for Windows

Produces slide-1.jpg, slide-2.jpg, ... next to the deck. Then open them and walk the
visual-critique checklist in docs/deck-generation.md. (The agent can run this step but
can't see the images — that's the human vision step.)
"""
import argparse
import os
import shutil
import subprocess
import sys


def _need(tool):
    if shutil.which(tool) is None:
        sys.exit(f"error: '{tool}' not found on PATH. See header of render.py for install notes.")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--dpi", type=int, default=150)
    args = ap.parse_args()

    _need("soffice")
    _need("pdftoppm")
    if not os.path.exists(args.pptx):
        sys.exit(f"error: no such file: {args.pptx}")

    workdir = os.path.dirname(os.path.abspath(args.pptx)) or "."
    base = os.path.splitext(os.path.basename(args.pptx))[0]
    pdf = os.path.join(workdir, base + ".pdf")

    subprocess.run(["soffice", "--headless", "--convert-to", "pdf",
                    "--outdir", workdir, args.pptx], check=True)
    # clear stale jpgs
    for f in os.listdir(workdir):
        if f.startswith("slide-") and f.endswith(".jpg"):
            os.remove(os.path.join(workdir, f))
    subprocess.run(["pdftoppm", "-jpeg", "-r", str(args.dpi), pdf,
                    os.path.join(workdir, "slide")], check=True)

    shots = sorted(f for f in os.listdir(workdir)
                   if f.startswith("slide-") and f.endswith(".jpg"))
    print(f"rendered {len(shots)} slides in {workdir}/")
    for s in shots:
        print("  ", os.path.join(workdir, s))
    print("\nNow open these and walk the visual-critique checklist in "
          "docs/deck-generation.md.")


if __name__ == "__main__":
    main()
