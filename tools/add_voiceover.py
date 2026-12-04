#!/usr/bin/env python3
"""Turn the weekly AI Briefing slide plus an English voice-over MP3 into
(1) an MP4 (the slide as the picture, the voice-over as the sound) and
(2) a copy of the slide with that MP4 embedded as a small "Voice-over" player.

Usage:
  python3 tools/add_voiceover.py "AI Briefing slide DATE.pptx" voiceover.mp3 \
      "AI Briefing voice-over DATE.mp4" "AI Briefing slide DATE.pptx"

The output pptx may be the same path as the input (it is rewritten in place).
Needs: soffice, pdftoppm, ffmpeg, ffprobe, python-pptx, Pillow.
The voice-over is sped up 1.2x (SPEED) and must end up at 60 seconds or less
(MAX_SECONDS): it plays at the very end of "The Best AI is Yet to Come!".
If it is longer, nothing is written and the script exits with an error, so
shorten the voice-over script and generate it again.
Keeps the MP4 small (well under 1 MB) so it fits the OneDrive upload limit of
the Microsoft 365 connector.
Added 4 December 2026 at Ton's request; 1.2x speed and 60 s cap the same day.
"""
import os, shutil, subprocess, sys, tempfile
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation

EMOJI_FONT = "/usr/share/fonts/truetype/noto/NotoColorEmoji.ttf"
BOLD_FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
BLUE = (43, 80, 224)
SPEED = 1.2
MAX_SECONDS = 60.0


def run(cmd):
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)


def render_slide(pptx, tmp):
    """Render slide 1 to a 1920x1080 PNG, and repaint the headphones emoji
    that LibreOffice draws as an empty box."""
    run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, pptx])
    pdf = os.path.join(tmp, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    run(["pdftoppm", "-png", "-r", "200", "-scale-to-x", "1920", "-scale-to-y", "1080",
         "-singlefile", pdf, os.path.join(tmp, "slide")])
    png = os.path.join(tmp, "slide.png")
    prs = Presentation(pptx)
    k = 1920 / prs.slide_width
    img = Image.open(png).convert("RGB")
    for sh in prs.slides[0].shapes:
        if sh.has_text_frame and sh.text_frame.text.strip() == "\U0001F3A7" and os.path.exists(EMOJI_FONT):
            x, y, w, h = [int(v * k) for v in (sh.left, sh.top, sh.width, sh.height)]
            bg = img.getpixel((max(x - 3, 0), max(y - 3, 0)))
            # LibreOffice can draw the emoji as two boxes, the second one just below
            ImageDraw.Draw(img).rectangle([x, y, x + w, y + int(h * 1.6)], fill=bg)
            em = Image.new("RGBA", (136, 128), (0, 0, 0, 0))
            ImageDraw.Draw(em).text((0, 0), "\U0001F3A7", font=ImageFont.truetype(EMOJI_FONT, 109),
                                    embedded_color=True)
            em = em.crop(em.getbbox())
            side = int(min(w, h) * 0.8)
            em = em.resize((side, side), Image.LANCZOS)
            img.paste(em, (x + (w - side) // 2, y + (h - side) // 2), em)
    img.save(png)
    return png


def make_poster(tmp, seconds):
    img = Image.new("RGB", (1280, 720), BLUE)
    d = ImageDraw.Draw(img)
    d.ellipse([500, 120, 780, 400], fill="white")
    d.polygon([(600, 185), (600, 335), (720, 260)], fill=BLUE)
    f = ImageFont.truetype(BOLD_FONT, 92)
    t = "Voice-over"
    w = d.textlength(t, font=f)
    d.text(((1280 - w) / 2, 470), t, font=f, fill="white")
    p = os.path.join(tmp, "poster.png")
    img.save(p)
    return p


def main(pptx, mp3, out_mp4, out_pptx):
    tmp = tempfile.mkdtemp()
    try:
        src = float(subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration",
                                    "-of", "csv=p=0", mp3], capture_output=True, text=True).stdout)
        if src / SPEED > MAX_SECONDS:
            sys.exit(f"voice-over is {src:.1f} s, {src / SPEED:.1f} s at {SPEED}x: over {MAX_SECONDS:.0f} s. "
                     "Shorten the script and generate it again.")
        png = render_slide(pptx, tmp)
        run(["ffmpeg", "-y", "-loop", "1", "-framerate", "2", "-i", png, "-i", mp3,
             "-af", f"atempo={SPEED}",
             "-c:v", "libx264", "-preset", "veryfast", "-tune", "stillimage", "-crf", "28",
             "-pix_fmt", "yuv420p", "-r", "2", "-c:a", "aac", "-b:a", "48k", "-ac", "1",
             "-shortest", "-movflags", "+faststart", out_mp4])
        dur = float(subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration",
                                    "-of", "csv=p=0", out_mp4], capture_output=True, text=True).stdout)
        poster = make_poster(tmp, dur)
        prs = Presentation(pptx)
        slide = prs.slides[0]
        for sh in list(slide.shapes):  # replace an earlier voice-over, never stack two
            if sh.name == "Voice-over":
                sh._element.getparent().remove(sh._element)
        w = 1600200
        h = w * 9 // 16
        mv = slide.shapes.add_movie(out_mp4, 5600700, 5257800, w, h,
                                    poster_frame_image=poster, mime_type="video/mp4")
        mv.name = "Voice-over"
        prs.save(out_pptx + ".tmp.pptx")
        shutil.move(out_pptx + ".tmp.pptx", out_pptx)
        print(f"saved {out_mp4} ({os.path.getsize(out_mp4)} bytes, {dur:.1f} s) and {out_pptx} "
              f"({os.path.getsize(out_pptx)} bytes)")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    if len(sys.argv) != 5:
        sys.exit(__doc__)
    main(*sys.argv[1:])
