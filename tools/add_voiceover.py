#!/usr/bin/env python3
"""Turn the weekly AI Briefing slide plus an English voice-over MP3 into
(1) an MP4 (the slide as the picture, the voice-over as the sound) and
(2) a copy of the slide with that MP4 embedded as a hidden player: it starts by
    itself when the slide opens, and clicking the QR code plays it again from
    the start. Nothing of the player is visible on the slide.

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
Added 4 December 2026 at Ton's request; 1.2x speed, 60 s cap, autoplay and the
QR-code trigger (instead of a visible blue button) the same day.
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


def set_timing(slide, mv_id, qr_id, dur_ms):
    """Voice-over starts by itself when the slide opens, and a click on the QR code
    plays it again from the start. Replaces the slide's whole animation timing
    (the template slide has no animations of its own)."""
    from lxml import etree
    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    play = lambda i, preset, node: (
        f'<p:par><p:cTn id="{i}" presetID="{preset}" presetClass="mediacall" presetSubtype="0" '
        f'fill="hold" nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        f'<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="{i + 1}" dur="{dur_ms}" fill="hold"/>'
        f'<p:tgtEl><p:spTgt spid="{mv_id}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>')
    xml = (
        f'<p:timing xmlns:p="{P}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
        # main sequence: start automatically when the slide opens
        '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
        '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>'
        '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
        '<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        + play(5, 1, "afterEffect") +
        '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
        '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
        # trigger: click the QR code to play from the start
        '<p:seq concurrent="1" nextAc="seek"><p:cTn id="7" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">'
        f'<p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{qr_id}"/></p:tgtEl></p:cond></p:stCondLst>'
        '<p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>'
        '<p:par><p:cTn id="8" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        '<p:par><p:cTn id="9" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        + play(10, 1, "clickEffect") +
        '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
        f'<p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{qr_id}"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
        # the media node itself, hidden while not playing
        '<p:video><p:cMediaNode vol="80000" showWhenStopped="0"><p:cTn id="12" fill="hold" display="0">'
        '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
        '<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn>'
        f'<p:tgtEl><p:spTgt spid="{mv_id}"/></p:tgtEl></p:cMediaNode></p:video>'
        '</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')
    sld = slide._element
    for t in sld.findall(f"{{{P}}}timing"):
        sld.remove(t)
    new = etree.fromstring(xml)
    ext = sld.find(f"{{{P}}}extLst")  # timing must come before extLst
    if ext is not None:
        ext.addprevious(new)
    else:
        sld.append(new)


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
        # The QR code is the square picture on the slide.
        qr = [sh for sh in slide.shapes if sh.shape_type == 13 and sh.width > 0
              and abs(sh.width - sh.height) < sh.width * 0.05]
        if len(qr) != 1:
            sys.exit(f"expected exactly one square QR picture on the slide, found {len(qr)}")
        qr = qr[0]
        # Hidden player: tucked behind the QR card (bottom of the z-order) and hidden
        # when not playing, so nothing of it is visible on the slide.
        w = qr.width
        h = w * 9 // 16
        mv = slide.shapes.add_movie(out_mp4, qr.left, qr.top, w, h,
                                    poster_frame_image=poster, mime_type="video/mp4")
        mv.name = "Voice-over"
        tree = slide.shapes._spTree
        tree.remove(mv._element)
        tree.insert(2, mv._element)  # right after nvGrpSpPr and grpSpPr: behind everything
        set_timing(slide, mv.shape_id, qr.shape_id, int(dur * 1000))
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
