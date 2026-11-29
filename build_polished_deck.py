"""Build MindSpace_Final_Presentation.pptx and MindSpace_Final_Presentation.pdf source HTML.

- Minimal Warm Palette: Warm Ivory (#FBF8F3), Deep Warm Brown (#2C1E16 / #5D4A3E),
  Muted Terracotta (#C46243 / #F7EAE4 / #E3D6C8). Zero bright blue, lavender, or neon.
- Embeds the exact uploaded official PW logo (pw_logo.jpg, 900x900) in the top-right corner
  of EVERY slide alongside 'PW Institute of Innovation' and 'Pune'.
- Preserves middle slides (2-9) from MindSpace_Pitch_Deck.pptx while elevating Slide 1 and Slide 10.
"""

from __future__ import annotations

import os
import zipfile
from xml.sax.saxutils import escape

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOGO_PATH = os.path.join(BASE_DIR, "pw_logo.jpg")
PPTX_PATH = os.path.join(BASE_DIR, "MindSpace_Final_Presentation.pptx")
HTML_PATH = os.path.join(BASE_DIR, "MindSpace_Final_Slides.html")

SLIDE_W = 12192000  # 13.333 in
SLIDE_H = 6858000   # 7.5 in
INCH = 914400

# Minimal Warm Palette: Warm Ivory + Deep Warm Brown + Muted Terracotta
C_IVORY = "FBF8F3"
C_LINEN = "F4EDE3"
C_SAND = "EAE0D2"
C_WHITE = "FFFFFF"
C_BROWN = "2C1E16"
C_BROWN_SOFT = "5D4A3E"
C_BROWN_MUTED = "7A6659"
C_TERRA = "C46243"
C_TERRA_DARK = "9E482D"
C_TERRA_SOFT = "F7EAE4"
C_TERRA_BORDER = "DFB8A9"
C_BORDER = "E2D6C8"


def emu(inches: float) -> int:
    return int(round(inches * INCH))


def _p_xml(
    lines: list[tuple[str, float, bool, str]],
    align: str = "l",
    space_after_pt: int = 5,
    font_name: str = "Georgia",
    body_font: str = "Calibri",
) -> str:
    out: list[str] = []
    for idx, (text, size_pt, bold, color) in enumerate(lines):
        sz = int(round(size_pt * 100))
        b = "1" if bold else "0"
        face = font_name if (idx == 0 and size_pt >= 20) else body_font
        out.append(
            f'<a:p>'
            f'<a:pPr algn="{align}"><a:spcAft><a:spcPts val="{space_after_pt * 100}"/></a:spcAft></a:pPr>'
            f'<a:r>'
            f'<a:rPr lang="en-US" sz="{sz}" b="{b}" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{face}"/>'
            f'</a:rPr>'
            f'<a:t>{escape(text)}</a:t>'
            f'</a:r>'
            f'</a:p>'
        )
    return "".join(out)


def sp_rect(
    sid: int,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_hex: str,
    border_hex: str | None = None,
    rounded: bool = True,
    lines: list[tuple[str, float, bool, str]] | None = None,
    align: str = "l",
    valign: str = "t",
    pad_x: float = 0.18,
    pad_y: float = 0.14,
    space_after_pt: int = 4,
    border_pt: float = 1.0,
    radius_val: int = 5000,
) -> str:
    prst = "roundRect" if rounded else "rect"
    av = f'<a:avLst><a:gd name="adj" fmla="val {radius_val}"/></a:avLst>' if rounded else "<a:avLst/>"
    ln = (
        f'<a:ln w="{int(border_pt * 12700)}"><a:solidFill><a:srgbClr val="{border_hex}"/></a:solidFill></a:ln>'
        if border_hex
        else '<a:ln><a:noFill/></a:ln>'
    )
    body = _p_xml(lines or [("", 10, False, C_BROWN)], align=align, space_after_pt=space_after_pt)
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="Shape {sid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}">{av}</a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>{ln}'
        f'</p:spPr>'
        f'<p:txBody>'
        f'<a:bodyPr wrap="square" anchor="{valign}" lIns="{emu(pad_x)}" rIns="{emu(pad_x)}" tIns="{emu(pad_y)}" bIns="{emu(pad_y)}"/>'
        f'<a:lstStyle/>{body}'
        f'</p:txBody>'
        f'</p:sp>'
    )


def sp_circle(
    sid: int,
    x: float,
    y: float,
    d: float,
    fill_hex: str,
    border_hex: str | None = None,
    lines: list[tuple[str, float, bool, str]] | None = None,
    border_pt: float = 1.5,
) -> str:
    ln = (
        f'<a:ln w="{int(border_pt * 12700)}"><a:solidFill><a:srgbClr val="{border_hex}"/></a:solidFill></a:ln>'
        if border_hex
        else '<a:ln><a:noFill/></a:ln>'
    )
    body = _p_xml(lines or [("", 10, False, C_BROWN)], align="ctr", space_after_pt=2)
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="Circle {sid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(d)}" cy="{emu(d)}"/></a:xfrm>'
        f'<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>{ln}'
        f'</p:spPr>'
        f'<p:txBody>'
        f'<a:bodyPr wrap="square" anchor="ctr" lIns="50000" rIns="50000" tIns="30000" bIns="30000"/>'
        f'<a:lstStyle/>{body}'
        f'</p:txBody>'
        f'</p:sp>'
    )


def sp_text(
    sid: int,
    x: float,
    y: float,
    w: float,
    h: float,
    lines: list[tuple[str, float, bool, str]],
    align: str = "l",
    valign: str = "t",
    space_after_pt: int = 4,
    font_name: str = "Georgia",
) -> str:
    body = _p_xml(lines, align=align, space_after_pt=space_after_pt, font_name=font_name)
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="Text {sid}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>'
        f'</p:spPr>'
        f'<p:txBody>'
        f'<a:bodyPr wrap="square" anchor="{valign}" lIns="0" rIns="0" tIns="0" bIns="0"/>'
        f'<a:lstStyle/>{body}'
        f'</p:txBody>'
        f'</p:sp>'
    )


def sp_pw_logo_block(start_id: int = 90) -> list[str]:
    """Consistent top-right PW Logo + 'PW Institute of Innovation' / 'Pune' on EVERY slide."""
    return [
        # Clean white pill card in top-right corner
        sp_rect(
            start_id, 9.25, 0.18, 3.53, 0.58, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[("", 8, False, C_BROWN)], pad_x=0.06, pad_y=0.04, border_pt=1.0, radius_val=10000
        ),
        # Institution Name & City horizontally aligned beside the logo
        sp_text(
            start_id + 1, 9.35, 0.21, 2.75, 0.52,
            [
                ("PW Institute of Innovation", 10.5, True, C_BROWN),
                ("Pune", 9.0, True, C_TERRA),
            ],
            align="r", valign="ctr", space_after_pt=1, font_name="Calibri"
        ),
        # Exact uploaded PW logo image (900x900 -> 1:1 square, 0.46in x 0.46in, zero distortion)
        (
            f'<p:pic>'
            f'<p:nvPicPr>'
            f'<p:cNvPr id="{start_id + 2}" name="PW Official Logo"/>'
            f'<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
            f'<p:nvPr/>'
            f'</p:nvPicPr>'
            f'<p:blipFill>'
            f'<a:blip r:embed="rId3"/>'
            f'<a:stretch><a:fillRect/></a:stretch>'
            f'</p:blipFill>'
            f'<p:spPr>'
            f'<a:xfrm><a:off x="{emu(12.21)}" y="{emu(0.24)}"/><a:ext cx="{emu(0.46)}" cy="{emu(0.46)}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'</p:spPr>'
            f'</p:pic>'
        ),
    ]


def middle_header_footer(kicker: str, title: str, slide_num: int, total: int = 10) -> list[str]:
    return [
        # Top warm terracotta + deep brown strip
        sp_rect(2, 0, 0, 10.2, 0.07, C_BROWN, rounded=False, pad_x=0, pad_y=0),
        sp_rect(3, 10.2, 0, 3.133, 0.07, C_TERRA, rounded=False, pad_x=0, pad_y=0),
        # Kicker pill on top-left
        sp_rect(
            4, 0.6, 0.28, 4.4, 0.30, C_TERRA_SOFT, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[(kicker.upper(), 9, True, C_TERRA_DARK)], align="l", valign="ctr",
            pad_x=0.14, pad_y=0.02, space_after_pt=0, radius_val=12000
        ),
        # Slide Title positioned cleanly below top-right PW badge (y=0.88 > badge bottom 0.76)
        sp_text(
            5, 0.6, 0.88, 12.13, 0.46,
            [(title, 21, True, C_BROWN)], space_after_pt=0, font_name="Georgia"
        ),
        # Divider
        sp_rect(6, 0.6, 1.40, 12.13, 0.018, C_BORDER, rounded=False, pad_x=0, pad_y=0),
        # Footer
        sp_rect(7, 0.6, 7.03, 12.13, 0.015, C_BORDER, rounded=False, pad_x=0, pad_y=0),
        sp_text(
            8, 0.6, 7.09, 9.8, 0.25,
            [("THE QUIET COLLECTIVE  •  MindSpace — Your Quiet Corner on Campus.  •  NERDS ROOM PS 05", 9, False, C_BROWN_MUTED)],
            space_after_pt=0, font_name="Calibri"
        ),
        sp_text(
            9, 11.4, 7.09, 1.33, 0.25,
            [(f"{slide_num} / {total}", 9, True, C_TERRA)], align="r", space_after_pt=0, font_name="Calibri"
        ),
    ] + sp_pw_logo_block(90)


def build_slides() -> list[tuple[str, list[str], str]]:
    slides: list[tuple[str, list[str], str]] = []

    # ---------------------------------------------------------
    # SLIDE 1 — EXCEPTIONAL COVER SLIDE
    # ---------------------------------------------------------
    s1 = [
        # Top subtle accent bar
        sp_rect(2, 0, 0, 10.2, 0.07, C_BROWN, rounded=False, pad_x=0, pad_y=0),
        sp_rect(3, 10.2, 0, 3.133, 0.07, C_TERRA, rounded=False, pad_x=0, pad_y=0),
        # Left subtle terracotta vertical margin accent
        sp_rect(4, 0, 0.07, 0.12, 7.43, C_TERRA, rounded=False, pad_x=0, pad_y=0),

        # Hackathon + PS pill top-left
        sp_rect(
            5, 0.72, 0.34, 5.45, 0.36, C_LINEN, border_hex=C_BORDER, rounded=True,
            lines=[("NERDS ROOM — IMPACT-DRIVEN HACKATHON  •  PS 05", 9.5, True, C_BROWN_SOFT)],
            align="ctr", valign="ctr", pad_x=0.14, pad_y=0.02, space_after_pt=0, radius_val=12000
        ),

        # Team Name clearly visible above MindSpace
        sp_text(
            6, 0.72, 1.16, 6.8, 0.34,
            [("THE QUIET COLLECTIVE", 12.5, True, C_TERRA)], space_after_pt=0, font_name="Calibri"
        ),
        sp_rect(7, 0.72, 1.50, 1.25, 0.035, C_TERRA, rounded=False, pad_x=0, pad_y=0),

        # Hero Title — Visual Center of Attention
        sp_text(
            8, 0.72, 1.66, 7.1, 1.15,
            [("MindSpace", 58, True, C_BROWN)], space_after_pt=0, font_name="Georgia"
        ),
        # Prominent Tagline & Supporting Description
        sp_text(
            9, 0.72, 2.86, 7.0, 0.50,
            [("Your Quiet Corner on Campus.", 24, True, C_TERRA)], space_after_pt=0, font_name="Georgia"
        ),
        sp_text(
            10, 0.72, 3.46, 6.9, 0.45,
            [("A student community that supports everyday well-being.", 15, False, C_BROWN_SOFT)],
            space_after_pt=0, font_name="Calibri"
        ),

        # Presenter & Institutional Metadata Card (2x2 clean grid)
        sp_rect(
            11, 0.72, 4.35, 6.95, 2.38, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[("", 10, False, C_BROWN)], pad_x=0, pad_y=0, radius_val=4500
        ),
        sp_rect(12, 0.72, 4.35, 6.95, 0.06, C_TERRA, rounded=False, pad_x=0, pad_y=0),
        sp_text(
            13, 0.98, 4.58, 3.1, 0.85,
            [("PRESENTED BY", 8.5, True, C_TERRA), ("Abhijeet Raj", 14, True, C_BROWN)],
            space_after_pt=3, font_name="Calibri"
        ),
        sp_text(
            14, 4.25, 4.58, 3.25, 0.85,
            [("INSTITUTION", 8.5, True, C_TERRA), ("PW Institute of Innovation, Pune", 13, True, C_BROWN)],
            space_after_pt=3, font_name="Calibri"
        ),
        sp_rect(15, 0.98, 5.48, 6.42, 0.015, C_BORDER, rounded=False, pad_x=0, pad_y=0),
        sp_text(
            16, 0.98, 5.65, 3.35, 0.85,
            [("HACKATHON", 8.5, True, C_BROWN_MUTED), ("NERDS ROOM — IMPACT-DRIVEN HACKATHON", 11.5, True, C_BROWN)],
            space_after_pt=3, font_name="Calibri"
        ),
        sp_text(
            17, 4.25, 5.65, 3.25, 0.85,
            [("PROBLEM STATEMENT", 8.5, True, C_BROWN_MUTED), ("PS 05 — Students · Emotional Well-Being", 11.5, True, C_BROWN)],
            space_after_pt=3, font_name="Calibri"
        ),

        # Right Editorial Visual: Architectural "Quiet Corner" Sanctuary Motif
        sp_rect(
            18, 8.15, 1.18, 4.58, 5.55, C_LINEN, border_hex=C_BORDER, rounded=True,
            lines=[("", 10, False, C_BROWN)], pad_x=0, pad_y=0, radius_val=6000
        ),
        # Outer warm circle: Campus Community
        sp_circle(19, 8.68, 1.56, 3.52, C_WHITE, border_hex=C_BORDER, lines=[("", 10, False, C_BROWN)], border_pt=1.5),
        # Middle terracotta ring: Safe Peer Belonging
        sp_circle(20, 9.10, 1.98, 2.68, C_TERRA_SOFT, border_hex=C_TERRA, lines=[("", 10, False, C_BROWN)], border_pt=2.0),
        # Inner sanctuary circle: Quiet Corner
        sp_circle(
            21, 9.56, 2.44, 1.76, C_BROWN, border_hex=C_TERRA,
            lines=[("Quiet", 16, True, C_IVORY), ("Corner", 16, True, C_TERRA_SOFT)], border_pt=2.0
        ),
        # Three understated sanctuary pillars below concentric visual
        sp_rect(
            22, 8.45, 5.38, 1.24, 0.95, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[("Connect", 11.5, True, C_BROWN), ("Openly", 10.5, False, C_TERRA)],
            align="ctr", valign="ctr", pad_x=0.06, pad_y=0.04, space_after_pt=2
        ),
        sp_rect(
            23, 9.82, 5.38, 1.24, 0.95, C_WHITE, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[("Express", 11.5, True, C_BROWN), ("Safely", 10.5, False, C_TERRA)],
            align="ctr", valign="ctr", pad_x=0.06, pad_y=0.04, space_after_pt=2
        ),
        sp_rect(
            24, 11.19, 5.38, 1.24, 0.95, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[("Grow", 11.5, True, C_BROWN), ("Gently", 10.5, False, C_TERRA)],
            align="ctr", valign="ctr", pad_x=0.06, pad_y=0.04, space_after_pt=2
        ),
    ] + sp_pw_logo_block(90)

    n1 = (
        "Hello judges! I am Abhijeet Raj from PW Institute of Innovation, Pune, representing The Quiet Collective. "
        "We are presenting MindSpace — Your Quiet Corner on Campus, built for PS 05: Students' Emotional Well-Being. "
        "It is a calm, student-first community ecosystem designed for ordinary campus life—not just emergencies."
    )
    slides.append((C_IVORY, s1, n1))

    # ---------------------------------------------------------
    # SLIDE 2 — PROBLEM UNDERSTANDING (PRESERVED CONTENT, WARM PALETTE)
    # ---------------------------------------------------------
    s2 = middle_header_footer("Problem Understanding  •  20% Weight", "Why Student Well-Being Needs an Everyday Campus Space", 2)
    s2 += [
        sp_rect(
            10, 0.6, 1.62, 5.9, 3.92, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("What College Students Actually Face", 17, True, C_BROWN),
                ("•  Loneliness in huge lecture halls & new hostels", 12.5, False, C_BROWN_SOFT),
                ("•  Imposter syndrome: 'Everyone knows coding except me'", 12.5, False, C_BROWN_SOFT),
                ("•  Financial, family & career uncertainty", 12.5, False, C_BROWN_SOFT),
                ("•  Introverts & shy students fear judgment if they speak up", 12.5, False, C_BROWN_SOFT),
                ("•  Hesitation to visit campus counsellors until a crisis hits", 12.5, False, C_BROWN_SOFT),
            ], space_after_pt=10
        ),
        sp_rect(
            11, 6.83, 1.62, 5.9, 3.92, C_TERRA_SOFT, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[
                ("Why Current Apps Fail Students", 17, True, C_TERRA_DARK),
                ("•  Crisis-only tools: students open them only when breaking down", 12.5, False, C_BROWN),
                ("•  Passive mood logs: ask 'how are you?' and leave you alone", 12.5, False, C_BROWN),
                ("•  Public social media adds comparison, likes & toxic comments", 12.5, False, C_BROWN),
                ("•  Addictive streaks create guilt when you miss a day", 12.5, False, C_BROWN),
                ("•  Anonymous boards without moderation quickly become hurtful", 12.5, False, C_BROWN),
            ], space_after_pt=10
        ),
        sp_rect(
            12, 0.6, 5.80, 12.13, 0.98, C_LINEN, border_hex=C_TERRA, rounded=True,
            lines=[
                ("Core Insight: Students need a low-pressure digital space they return to in ordinary weeks—where feeling heard leads directly to safe peers, practical calm, or human support.", 13, True, C_BROWN)
            ], valign="ctr", space_after_pt=0
        ),
    ]
    n2 = (
        "Student stress isn't only about exams—it's loneliness in crowded lecture halls, homesickness, "
        "career anxiety, and feeling afraid to speak up. Existing wellness apps only get opened in crises or just log "
        "a mood without offering a real next step."
    )
    slides.append((C_IVORY, s2, n2))

    # ---------------------------------------------------------
    # SLIDE 3 — OUR SOLUTION: 5 PILLARS (PRESERVED CONTENT)
    # ---------------------------------------------------------
    s3 = middle_header_footer("Our Solution", "MindSpace: 5 Connected Pillars Built Around Real Student Needs", 3)
    pillars = [
        ("1. Mood Pop-Up -> Action", "Opens with an optional check-in and adapts the Home page with personalized next steps right away.", C_TERRA_SOFT, C_TERRA),
        ("2. Campus Connect", "Topic-based student circles (1st-Year Adjustment, Hostel Life, Hobbies, Study Balance) & campus meetups.", C_WHITE, C_BORDER),
        ("3. Anonymous Lounge", "Zero name, zero profile, rotating alias—built for introverts to unburden safely under an AI Kindness Shield.", C_LINEN, C_BROWN_MUTED),
        ("4. Introvert Micro-Buddies", "Match for quiet library study, 15-min walks, or beginner coding—plus no-streak weekly campus challenges.", C_WHITE, C_BORDER),
        ("5. Private AI & Counsellors", "Private reflection companion, personal growth timeline, Quick Hide privacy button, & 1-click counsellor/helpline access.", C_TERRA_SOFT, C_TERRA_BORDER),
    ]
    for idx, (pt, pd, bg, brd) in enumerate(pillars):
        col = idx % 3
        row = idx // 3
        w = 3.88 if row == 0 else 5.93
        x = 0.6 + col * 4.12 if row == 0 else 0.6 + col * 6.20
        y = 1.65 if row == 0 else 4.30
        s3.append(
            sp_rect(
                10 + idx, x, y, w, 2.40, bg, border_hex=brd, rounded=True,
                lines=[(pt, 16, True, C_BROWN), (pd, 13, False, C_BROWN_SOFT)], space_after_pt=10
            )
        )
    n3 = (
        "MindSpace brings five pillars together on one campus platform: welcome mood pop-up, Campus Connect, "
        "zero-identity Anonymous Lounge, introvert-friendly micro-buddies, and private AI reflection plus 1-click campus counsellors."
    )
    slides.append((C_IVORY, s3, n3))

    # ---------------------------------------------------------
    # SLIDE 4 — MOOD POP-UP -> HOME RECOMMENDATIONS (PRESERVED)
    # ---------------------------------------------------------
    s4 = middle_header_footer("Innovation & Usability  •  15% Weight", "From Passive Mood Logging to Instant Personalized Recommendations", 4)
    s4 += [
        sp_rect(
            10, 0.6, 1.62, 3.85, 1.48, C_BROWN, rounded=True,
            lines=[
                ("STEP 1: Welcome Pop-Up", 12, True, C_TERRA_SOFT),
                ("'How are you feeling today?'", 15, True, C_IVORY),
                ("5 gentle options + Skip button", 11.5, False, C_SAND),
            ], space_after_pt=5
        ),
        sp_rect(
            11, 4.70, 1.62, 3.92, 1.48, C_WHITE, border_hex=C_TERRA, rounded=True,
            lines=[
                ("STEP 2: Mood-to-Action Engine", 12, True, C_TERRA),
                ("Understands current energy & need", 14, True, C_BROWN),
                ("Never scores, diagnoses, or forces sharing", 11.5, False, C_BROWN_SOFT),
            ], space_after_pt=5
        ),
        sp_rect(
            12, 8.87, 1.62, 3.86, 1.48, C_TERRA_SOFT, border_hex=C_TERRA, rounded=True,
            lines=[
                ("STEP 3: Smart Home Page", 12, True, C_TERRA_DARK),
                ("Tailored cards appear instantly", 14, True, C_BROWN),
                ("1-click path into the right MindSpace room", 11.5, False, C_BROWN_SOFT),
            ], space_after_pt=5
        ),
        sp_rect(
            13, 0.6, 3.38, 5.93, 1.58, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("If Student Picks: Lonely / Left Out", 14, True, C_TERRA),
                ("-> Suggests Quiet Study / Chai Buddy + First-Year Adjustment Circle + Casual Campus Meetup.", 12, False, C_BROWN_SOFT),
            ], space_after_pt=6
        ),
        sp_rect(
            14, 6.80, 3.38, 5.93, 1.58, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("If Student Picks: Overwhelmed / Stressed", 14, True, C_TERRA_DARK),
                ("-> Suggests Anonymous Lounge to vent safely + 2-Min Thought Sorter + Counsellor booking.", 12, False, C_BROWN_SOFT),
            ], space_after_pt=6
        ),
        sp_rect(
            15, 0.6, 5.18, 5.93, 1.58, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("If Student Picks: Anxious About Studies", 14, True, C_BROWN),
                ("-> Suggests breaking 1 coding/exam worry into a 20-min step + Study Balance Circle.", 12, False, C_BROWN_SOFT),
            ], space_after_pt=6
        ),
        sp_rect(
            16, 6.80, 5.18, 5.93, 1.58, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("If Student Picks: Calm & Steady (or Tired)", 14, True, C_TERRA),
                ("-> Calm: Weekend Hobby Challenge & cheering peers. Tired: Low-energy walk & gentle unwind.", 12, False, C_BROWN_SOFT),
            ], space_after_pt=6
        ),
    ]
    n4 = (
        "When a student opens MindSpace, a gentle pop-up asks how they feel today—with a skip button. "
        "Instead of dumping a chart on them, our Mood-to-Action engine immediately updates the first page with practical next steps."
    )
    slides.append((C_IVORY, s4, n4))

    # ---------------------------------------------------------
    # SLIDE 5 — DUAL COMMUNITY SPACES (PRESERVED CONTENT)
    # ---------------------------------------------------------
    s5 = middle_header_footer("Belonging + Psychological Safety", "Dual Community Spaces: Open Campus Connect & Zero-Identity Lounge", 5)
    s5 += [
        sp_rect(
            10, 0.6, 1.62, 5.93, 3.76, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("Campus Connect (Everyday Community)", 17, True, C_BROWN),
                ("•  Topic circles: 1st-Year Adjustment, Hostel Life, Hobbies, Studies", 12, False, C_BROWN_SOFT),
                ("•  Uses chosen nickname or campus profile", 12, False, C_BROWN_SOFT),
                ("•  Supportive reactions only: 'Me too' & 'Rooting for you'", 12, False, C_BROWN_SOFT),
                ("•  Share club events like 'Chai & Sketching at 5 PM'", 12, False, C_BROWN_SOFT),
            ], space_after_pt=9
        ),
        sp_rect(
            11, 6.80, 1.62, 5.93, 3.76, C_LINEN, border_hex=C_TERRA, rounded=True,
            lines=[
                ("Anonymous Lounge (Safe Space for Introverts)", 17, True, C_TERRA_DARK),
                ("•  Zero name, zero email, zero profile link stored in DB", 12, False, C_BROWN),
                ("•  Every post receives a fresh alias (e.g., 'Quiet Cloud #34')", 12, False, C_BROWN),
                ("•  Built for shy students who fear peer judgment", 12, False, C_BROWN),
                ("•  Peers send calm 'I hear you' support—no DMs, no stalking", 12, False, C_BROWN),
            ], space_after_pt=9
        ),
        sp_rect(
            12, 0.6, 5.62, 12.13, 1.15, C_TERRA_SOFT, border_hex=C_TERRA, rounded=True,
            lines=[
                ("Always-On Protection Layer (AI Kindness Shield + Distress Safety)", 14, True, C_TERRA_DARK),
                ("Pre-post moderation blocks bullying/insults before publishing  •  1-click Report hides harmful posts  •  Distress keywords trigger a calm Tele-MANAS (14416) & Campus Counsellor card without diagnosing.", 11.5, False, C_BROWN),
            ], space_after_pt=5
        ),
    ]
    n5 = (
        "Students need an open Campus Connect space to make friends over hobbies, AND a completely anonymous lounge "
        "where zero personal info is stored so shy students can let stress out safely under an AI Kindness Shield."
    )
    slides.append((C_IVORY, s5, n5))

    # ---------------------------------------------------------
    # SLIDE 6 — MICRO-BUDDIES, PRIVATE GROWTH & QUICK HIDE (PRESERVED)
    # ---------------------------------------------------------
    s6 = middle_header_footer("Everyday Engagement Without Pressure", "Introvert Micro-Buddies, Private Growth & Hostel-Ready Privacy", 6)
    s6 += [
        sp_rect(
            10, 0.6, 1.65, 3.88, 5.05, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("Introvert Micro-Buddies", 16, True, C_TERRA),
                ("No loud mixers required. Match 1-on-1 for low-pressure activities:", 12, False, C_BROWN_SOFT),
                ("•  Quiet Library Study", 12, True, C_BROWN),
                ("•  15-Minute Evening Walk", 12, True, C_BROWN),
                ("•  Beginner Python / Java Practice", 12, True, C_BROWN),
                ("•  Chai & Music Break", 12, True, C_BROWN),
                ("Plus no-streak group challenges (e.g., Campus Golden Hour Photo Walk).", 12, False, C_BROWN_SOFT),
            ], space_after_pt=9
        ),
        sp_rect(
            11, 4.72, 1.65, 3.88, 5.05, C_LINEN, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[
                ("Private AI Reflection & Growth", 16, True, C_BROWN),
                ("•  Private-by-default journal + AI companion", 12, False, C_BROWN_SOFT),
                ("•  Validates feelings & asks 1 gentle reflective question", 12, False, C_BROWN_SOFT),
                ("•  Personal Growth Timeline shows your own weekly patterns", 12, False, C_BROWN_SOFT),
                ("•  Example: 'Evening walks helped you feel steadier this week'", 12, False, C_TERRA_DARK),
                ("•  Strictly private—never ranked or shared", 12, True, C_BROWN),
            ], space_after_pt=9
        ),
        sp_rect(
            12, 8.84, 1.65, 3.89, 5.05, C_TERRA_SOFT, border_hex=C_TERRA, rounded=True,
            lines=[
                ("Quick Hide & Verified Support", 16, True, C_BROWN),
                ("•  Quick Hide Mode: 1 click switches screen to a neutral study sheet if someone walks by in a hostel or lab", 12, False, C_BROWN),
                ("•  Verified Counsellor Booking: pick slot & request confidential session", 12, False, C_BROWN),
                ("•  24x7 Helplines always 1 click away (Tele-MANAS 14416, Kiran)", 12, False, C_BROWN),
            ], space_after_pt=9
        ),
    ]
    n6 = (
        "Three thoughtful details make MindSpace usable every day: Micro-Buddies designed for introverts, "
        "a private AI reflection timeline without rankings, and a Quick Hide button for shared hostel rooms plus 1-click counsellor access."
    )
    slides.append((C_IVORY, s6, n6))

    # ---------------------------------------------------------
    # SLIDE 7 — RESPONSIBLE DESIGN (PRESERVED)
    # ---------------------------------------------------------
    s7 = middle_header_footer("Responsible Design  •  10% Weight", "Strict Safeguards: Built for Student Safety, Never Manipulation", 7)
    guards = [
        ("NEVER Diagnose", "MindSpace never labels mental-health conditions or replaces doctors. AI only reflects gently and connects students to qualified humans.", C_TERRA_SOFT, C_TERRA),
        ("NEVER Rank or Compare", "No public follower counts, no popularity leaderboards, and no emotional scores comparing students.", C_WHITE, C_BORDER),
        ("NEVER Use Addictive Hooks", "Zero daily streaks, zero guilt notifications, zero screen-time traps. Students return because it genuinely helps.", C_WHITE, C_BORDER),
        ("Consent & Data Ownership", "Nickname mode by default, zero-identity Anonymous Lounge DB, Quick Hide Mode, plus 1-click Export & Delete All Data.", C_LINEN, C_TERRA_BORDER),
    ]
    for idx, (gt, gd, bg, brd) in enumerate(guards):
        col = idx % 2
        row = idx // 2
        s7.append(
            sp_rect(
                10 + idx, 0.6 + col * 6.20, 1.72 + row * 2.58, 5.93, 2.32, bg, border_hex=brd, rounded=True,
                lines=[(gt, 17, True, C_BROWN), (gd, 13, False, C_BROWN_SOFT)], space_after_pt=10
            )
        )
    n7 = (
        "Responsible design is 10% of the rubric: MindSpace never diagnoses, never ranks students, "
        "never uses addictive streaks, and gives every student one-click control to export or delete their data."
    )
    slides.append((C_IVORY, s7, n7))

    # ---------------------------------------------------------
    # SLIDE 8 — ARCHITECTURE & WORKING SOFTWARE (PRESERVED)
    # ---------------------------------------------------------
    s8 = middle_header_footer("Working Software  •  25% Weight", "Lightweight, Low-Bandwidth Full-Stack Architecture", 8)
    s8 += [
        sp_rect(
            10, 0.6, 1.65, 3.85, 3.72, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("1. Frontend (Web App)", 16, True, C_TERRA),
                ("HTML5 + CSS3 + Vanilla JS", 13, True, C_BROWN),
                ("•  Fast on weak hostel Wi-Fi (tiny bundle, zero heavy bloat)", 12, False, C_BROWN_SOFT),
                ("•  Mood check-in modal, 6 clean views, Quick Hide toggle", 12, False, C_BROWN_SOFT),
                ("•  Accessible, calm color contrast", 12, False, C_BROWN_SOFT),
            ], space_after_pt=8
        ),
        sp_rect(
            11, 4.74, 1.65, 3.85, 3.72, C_LINEN, border_hex=C_TERRA, rounded=True,
            lines=[
                ("2. Python Backend & AI", 16, True, C_BROWN),
                ("Python 3 REST API", 13, True, C_TERRA),
                ("•  Mood-to-Action recommender", 12, False, C_BROWN),
                ("•  AI Kindness Shield (anti-bullying)", 12, False, C_BROWN),
                ("•  Distress-keyword helpline nudge", 12, False, C_BROWN),
                ("•  Gemini AI reflection + offline fallback", 12, False, C_BROWN),
            ], space_after_pt=8
        ),
        sp_rect(
            12, 8.88, 1.65, 3.85, 3.72, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("3. Privacy-Separated DB", 16, True, C_TERRA_DARK),
                ("SQLite Persistence", 13, True, C_BROWN),
                ("•  Campus posts, buddies & bookings persist cleanly", 12, False, C_BROWN_SOFT),
                ("•  Anonymous table stores ZERO user ID, name, or email", 12, True, C_BROWN),
                ("•  1-click JSON export & wipe", 12, False, C_BROWN_SOFT),
            ], space_after_pt=8
        ),
        sp_rect(
            13, 0.6, 5.65, 12.13, 1.08, C_BROWN, rounded=True,
            lines=[
                ("End-to-End Working Prototype Ready to Demo Live: Real database, real moderation blocking, real anonymous posting, live mood recommendations, and counsellor booking.", 12.5, True, C_IVORY)
            ], valign="ctr", space_after_pt=0
        ),
    ]
    n8 = (
        "Our working prototype uses a fast, low-bandwidth web frontend paired with a Python backend and SQLite database. "
        "The anonymous messages table physically contains no user ID or name column."
    )
    slides.append((C_IVORY, s8, n8))

    # ---------------------------------------------------------
    # SLIDE 9 — FEASIBILITY, SAAS & IMPACT (PRESERVED)
    # ---------------------------------------------------------
    s9 = middle_header_footer("Impact & Feasibility  •  30% Combined Weight", "Sustainable Campus SaaS Model & Real-World Outcome Metrics", 9)
    s9 += [
        sp_rect(
            10, 0.6, 1.65, 5.93, 5.05, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("Campus-First Sustainability (B2B SaaS)", 17, True, C_TERRA),
                ("100% Free for Students Forever", 14, True, C_BROWN),
                ("Colleges & Universities subscribe for:", 12, False, C_BROWN_SOFT),
                ("•  Private verified campus space & student club hubs", 12, False, C_BROWN),
                ("•  Moderation & campus counsellor scheduling tools", 12, False, C_BROWN),
                ("•  Anonymized Campus Wellness Insights:", 12, True, C_TERRA_DARK),
                ("   e.g., 'Week before mid-sems: high 1st-year academic stress' -> college schedules peer doubt-clearing & wellness breaks.", 12, False, C_BROWN_SOFT),
            ], space_after_pt=8
        ),
        sp_rect(
            11, 6.80, 1.65, 5.93, 5.05, C_LINEN, border_hex=C_TERRA, rounded=True,
            lines=[
                ("How We Measure Real Impact", 17, True, C_BROWN),
                ("Outcomes—NOT screen time or downloads", 14, True, C_TERRA_DARK),
                ("•  Repeat voluntary participation across ordinary weeks", 12, False, C_BROWN),
                ("•  Supportive peer connections & Micro-Buddies formed", 12, False, C_BROWN),
                ("•  Counsellor & helpline help-seeking pathways accessed", 12, False, C_BROWN),
                ("•  Student-reported sense of campus belonging", 12, False, C_BROWN),
                ("Rollout: Start with 1st-year pilot -> expand across all college departments -> multi-campus SaaS.", 12, True, C_TERRA_DARK),
            ], space_after_pt=8
        ),
    ]
    n9 = (
        "Colleges pay an institutional subscription for their private campus hub, counsellor coordination, and anonymized "
        "Campus Wellness Insights, keeping student access free forever. Impact is measured through real belonging and help-seeking."
    )
    slides.append((C_IVORY, s9, n9))

    # ---------------------------------------------------------
    # SLIDE 10 — MEMORABLE FINAL CLOSING SLIDE
    # ---------------------------------------------------------
    s10 = [
        # Top subtle accent bar matching deck
        sp_rect(2, 0, 0, 10.2, 0.07, C_BROWN, rounded=False, pad_x=0, pad_y=0),
        sp_rect(3, 10.2, 0, 3.133, 0.07, C_TERRA, rounded=False, pad_x=0, pad_y=0),
        # Calm architectural bottom border
        sp_rect(4, 0, 7.38, 13.333, 0.12, C_TERRA, rounded=False, pad_x=0, pad_y=0),

        # Soft sanctuary framing backdrop in center
        sp_rect(
            5, 1.15, 1.05, 11.03, 5.85, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[("", 10, False, C_BROWN)], pad_x=0, pad_y=0, radius_val=4500
        ),
        sp_rect(6, 1.15, 1.05, 11.03, 0.08, C_TERRA, rounded=False, pad_x=0, pad_y=0),

        # Team Name badge
        sp_rect(
            7, 5.15, 1.42, 3.03, 0.34, C_TERRA_SOFT, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[("THE QUIET COLLECTIVE", 10, True, C_TERRA_DARK)],
            align="ctr", valign="ctr", pad_x=0.1, pad_y=0.02, space_after_pt=0, radius_val=12000
        ),

        # Brand Name & Tagline
        sp_text(
            8, 1.5, 1.92, 10.33, 0.86,
            [("MindSpace", 46, True, C_BROWN)], align="ctr", space_after_pt=0, font_name="Georgia"
        ),
        sp_text(
            9, 1.5, 2.80, 10.33, 0.44,
            [("Your Quiet Corner on Campus.", 20, True, C_TERRA)], align="ctr", space_after_pt=0, font_name="Georgia"
        ),

        # Emotionally Resonant Quote Sanctuary Card
        sp_rect(
            10, 2.05, 3.48, 9.23, 1.48, C_LINEN, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[(
                "“Every student deserves a place to belong, a space to express, and support when they need it.”",
                18.5, False, C_BROWN
            )],
            align="ctr", valign="ctr", pad_x=0.35, pad_y=0.18, space_after_pt=0, radius_val=4500
        ),

        # Three quiet pillar chips
        sp_rect(
            11, 3.35, 5.18, 2.05, 0.38, C_TERRA_SOFT, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[("Place to Belong", 10.5, True, C_TERRA_DARK)],
            align="ctr", valign="ctr", pad_x=0.08, pad_y=0.02, space_after_pt=0, radius_val=12000
        ),
        sp_rect(
            12, 5.64, 5.18, 2.05, 0.38, C_TERRA_SOFT, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[("Space to Express", 10.5, True, C_TERRA_DARK)],
            align="ctr", valign="ctr", pad_x=0.08, pad_y=0.02, space_after_pt=0, radius_val=12000
        ),
        sp_rect(
            13, 7.93, 5.18, 2.05, 0.38, C_TERRA_SOFT, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[("Support Without Pressure", 10.5, True, C_TERRA_DARK)],
            align="ctr", valign="ctr", pad_x=0.08, pad_y=0.02, space_after_pt=0, radius_val=12000
        ),

        # Presenter & Institution Closing Line
        sp_rect(14, 4.2, 5.80, 4.93, 0.015, C_BORDER, rounded=False, pad_x=0, pad_y=0),
        sp_text(
            15, 2.0, 5.98, 9.33, 0.36,
            [("Presented by: Abhijeet Raj", 13.5, True, C_BROWN)], align="ctr", space_after_pt=0, font_name="Calibri"
        ),
        sp_text(
            16, 2.0, 6.34, 9.33, 0.32,
            [("PW Institute of Innovation, Pune", 11.5, False, C_BROWN_SOFT)], align="ctr", space_after_pt=0, font_name="Calibri"
        ),
    ] + sp_pw_logo_block(90)

    n10 = (
        "Thank you judges. Remember MindSpace — Your Quiet Corner on Campus, by The Quiet Collective: "
        "because every student deserves a place to belong, a space to express, and support when they need it. "
        "I am Abhijeet Raj from PW Institute of Innovation, Pune, and I am ready for your questions and live demo."
    )
    slides.append((C_IVORY, s10, n10))

    return slides


def _slide_xml(bg_hex: str, shapes: list[str]) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld>'
        f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        '<p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        + "".join(shapes)
        + '</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        '</p:sld>'
    )


def _notes_xml(notes_text: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>'
        f'<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>{escape(notes_text)}</a:t></a:r></a:p>'
        '</p:txBody></p:sp>'
        '</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        '</p:notes>'
    )


def write_pptx(out_path: str) -> None:
    slides = build_slides()
    n = len(slides)

    with open(LOGO_PATH, "rb") as f:
        logo_bytes = f.read()

    overrides = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    for i in range(1, n + 1):
        overrides.append(
            f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        )
        overrides.append(
            f'<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
        )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
        + "".join(overrides)
        + '</Types>'
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        '</Relationships>'
    )

    pres_rels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>',
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
    ]
    sld_ids = []
    for i in range(1, n + 1):
        rid = f"rId{3 + i}"
        pres_rels.append(
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
        )
        sld_ids.append(f'<p:sldId id="{255 + i}" r:id="{rid}"/>')

    pres_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(pres_rels)
        + '</Relationships>'
    )

    presentation_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        '<p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>'
        f'<p:sldIdLst>{"".join(sld_ids)}</p:sldIdLst>'
        f'<p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}" type="screen16x9"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        '</p:presentation>'
    )

    slide_master_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
        '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '</p:spTree></p:cSld>'
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
        '</p:sldMaster>'
    )

    slide_master_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        '</Relationships>'
    )

    slide_layout_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">'
        '<p:cSld name="Blank"><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
    )

    slide_layout_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
        '</Relationships>'
    )

    notes_master_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '</p:spTree></p:cSld>'
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '</p:notesMaster>'
    )

    notes_master_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        '</Relationships>'
    )

    theme_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="MindSpaceWarm">'
        '<a:themeElements>'
        '<a:clrScheme name="MindSpaceWarm">'
        '<a:dk1><a:srgbClr val="2C1E16"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="5D4A3E"/></a:dk2><a:lt2><a:srgbClr val="FBF8F3"/></a:lt2>'
        '<a:accent1><a:srgbClr val="C46243"/></a:accent1><a:accent2><a:srgbClr val="9E482D"/></a:accent2>'
        '<a:accent3><a:srgbClr val="DFB8A9"/></a:accent3><a:accent4><a:srgbClr val="F4EDE3"/></a:accent4>'
        '<a:accent5><a:srgbClr val="7A6659"/></a:accent5><a:accent6><a:srgbClr val="E2D6C8"/></a:accent6>'
        '<a:hlink><a:srgbClr val="C46243"/></a:hlink><a:folHlink><a:srgbClr val="9E482D"/></a:folHlink>'
        '</a:clrScheme>'
        '<a:fontScheme name="MindSpaceWarm"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>'
        '<a:fmtScheme name="MindSpaceWarm"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>'
        '</a:themeElements></a:theme>'
    )

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("ppt/presentation.xml", presentation_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", slide_master_xml)
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", slide_master_rels)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", slide_layout_xml)
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", slide_layout_rels)
        zf.writestr("ppt/notesMasters/notesMaster1.xml", notes_master_xml)
        zf.writestr("ppt/notesMasters/_rels/notesMaster1.xml.rels", notes_master_rels)
        zf.writestr("ppt/theme/theme1.xml", theme_xml)
        zf.writestr("ppt/media/pw_logo.jpg", logo_bytes)

        for i, (bg, shapes, notes) in enumerate(slides, start=1):
            zf.writestr(f"ppt/slides/slide{i}.xml", _slide_xml(bg, shapes))
            zf.writestr(
                f"ppt/slides/_rels/slide{i}.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{i}.xml"/>'
                '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/pw_logo.jpg"/>'
                '</Relationships>',
            )
            zf.writestr(f"ppt/notesSlides/notesSlide{i}.xml", _notes_xml(notes))
            zf.writestr(
                f"ppt/notesSlides/_rels/notesSlide{i}.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>'
                f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{i}.xml"/>'
                '</Relationships>',
            )


def write_html_deck(out_path: str) -> None:
    """Write matching 16:9 HTML deck using exact uploaded pw_logo.jpg for PDF export."""
    pw_badge = """
    <div class="pw-badge">
      <div class="pw-text">
        <div class="pw-inst">PW Institute of Innovation</div>
        <div class="pw-city">Pune</div>
      </div>
      <img src="pw_logo.jpg" alt="PW Institute of Innovation Logo" class="pw-img" />
    </div>
    """

    def mid_hdr(kicker: str, title: str) -> str:
        return f"""
        <div class="topbar"></div>
        {pw_badge}
        <div class="kicker">{escape(kicker)}</div>
        <h1 class="slide-title">{escape(title)}</h1>
        <div class="divider"></div>
        """

    def mid_ftr(num: int) -> str:
        return f"""
        <div class="ftr">
          <span>THE QUIET COLLECTIVE &bull; MindSpace — Your Quiet Corner on Campus. &bull; NERDS ROOM PS 05</span>
          <strong>{num} / 10</strong>
        </div>
        """

    html = f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>MindSpace — Final Presentation</title>
<style>
  @page {{ size: 13.333in 7.5in; margin: 0; }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background: #ded6cb;
    color: #2C1E16;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}
  .slide {{
    width: 13.333in;
    height: 7.5in;
    position: relative;
    overflow: hidden;
    page-break-after: always;
    background: #FBF8F3;
    padding: 0.30in 0.60in 0.34in 0.60in;
    display: flex;
    flex-direction: column;
  }}
  .slide:last-child {{ page-break-after: auto; }}
  .topbar {{
    position: absolute; top: 0; left: 0; right: 0; height: 0.07in;
    background: #2C1E16;
  }}
  .topbar::after {{
    content: ""; position: absolute; top: 0; right: 0; width: 23.5%; height: 0.07in;
    background: #C46243;
  }}
  .pw-badge {{
    position: absolute; top: 0.18in; right: 0.55in;
    height: 0.58in; padding: 0.05in 0.10in 0.05in 0.16in;
    background: #FFFFFF; border: 1px solid #E2D6C8; border-radius: 10px;
    display: flex; align-items: center; gap: 0.12in; z-index: 10;
  }}
  .pw-text {{ text-align: right; line-height: 1.15; }}
  .pw-inst {{ font-size: 10.5pt; font-weight: 700; color: #2C1E16; white-space: nowrap; }}
  .pw-city {{ font-size: 9pt; font-weight: 700; color: #C46243; }}
  .pw-img {{ width: 0.46in; height: 0.46in; object-fit: contain; display: block; flex-shrink: 0; }}

  .kicker {{
    display: inline-block; align-self: flex-start;
    padding: 0.05in 0.16in; border-radius: 999px;
    background: #F7EAE4; border: 1px solid #DFB8A9; color: #9E482D;
    font-size: 9pt; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase;
    margin-bottom: 0.28in;
  }}
  .slide-title {{
    font-family: Georgia, "Times New Roman", serif;
    font-size: 21pt; font-weight: 700; color: #2C1E16; margin-bottom: 0.10in;
  }}
  .divider {{ height: 1.5px; background: #E2D6C8; margin-bottom: 0.20in; }}
  .content {{ flex: 1; display: flex; flex-direction: column; }}
  .ftr {{
    border-top: 1px solid #E2D6C8; padding-top: 0.07in; margin-top: auto;
    display: flex; justify-content: space-between; font-size: 9pt; color: #7A6659;
  }}
  .ftr strong {{ color: #C46243; }}

  .card {{ background: #FFFFFF; border: 1px solid #E2D6C8; border-radius: 14px; padding: 0.18in 0.22in; }}
  .card-linen {{ background: #F4EDE3; border: 1px solid #DFB8A9; border-radius: 14px; padding: 0.18in 0.22in; }}
  .card-terra {{ background: #F7EAE4; border: 1px solid #DFB8A9; border-radius: 14px; padding: 0.18in 0.22in; }}
  .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 0.24in; }}
  .grid-3 {{ display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 0.24in; }}
  .soft {{ color: #5D4A3E; }}
  .terra {{ color: #C46243; }}
  .terra-dark {{ color: #9E482D; }}
  h3 {{ font-size: 16pt; font-weight: 700; margin-bottom: 0.10in; }}
  .b-list {{ list-style: none; font-size: 12pt; line-height: 1.55; color: #5D4A3E; }}
  .b-list li {{ margin-bottom: 0.06in; }}
</style>
</head>
<body>

<!-- SLIDE 1 -->
<section class="slide" style="padding:0.34in 0.60in 0.40in 0.72in; border-left: 0.12in solid #C46243;">
  <div class="topbar"></div>
  {pw_badge}
  <div style="display:flex; gap:0.45in; flex:1; align-items:stretch;">
    <div style="width:60%; display:flex; flex-direction:column;">
      <div style="display:inline-block; align-self:flex-start; background:#F4EDE3; border:1px solid #E2D6C8; border-radius:999px; padding:0.06in 0.18in; font-size:9.5pt; font-weight:700; color:#5D4A3E; letter-spacing:0.04em; margin-bottom:0.42in;">
        NERDS ROOM — IMPACT-DRIVEN HACKATHON &bull; PS 05
      </div>
      <div style="font-size:12.5pt; font-weight:700; letter-spacing:0.12em; color:#C46243; margin-bottom:0.08in;">THE QUIET COLLECTIVE</div>
      <div style="width:1.25in; height:3px; background:#C46243; margin-bottom:0.18in;"></div>
      <div style="font-family:Georgia, serif; font-size:58pt; font-weight:700; color:#2C1E16; line-height:1.02; margin-bottom:0.16in;">MindSpace</div>
      <div style="font-family:Georgia, serif; font-size:24pt; font-weight:700; color:#C46243; margin-bottom:0.10in;">Your Quiet Corner on Campus.</div>
      <div style="font-size:15pt; color:#5D4A3E; margin-bottom:0.40in;">A student community that supports everyday well-being.</div>

      <div style="background:#FFFFFF; border:1px solid #E2D6C8; border-top:4px solid #C46243; border-radius:14px; padding:0.20in 0.24in; margin-top:auto;">
        <div style="display:grid; grid-template-columns:1fr 1fr; gap:0.18in; padding-bottom:0.14in; border-bottom:1px solid #E2D6C8; margin-bottom:0.14in;">
          <div>
            <div style="font-size:8.5pt; font-weight:700; color:#C46243; letter-spacing:0.06em; margin-bottom:3px;">PRESENTED BY</div>
            <div style="font-size:14pt; font-weight:700; color:#2C1E16;">Abhijeet Raj</div>
          </div>
          <div>
            <div style="font-size:8.5pt; font-weight:700; color:#C46243; letter-spacing:0.06em; margin-bottom:3px;">INSTITUTION</div>
            <div style="font-size:13pt; font-weight:700; color:#2C1E16;">PW Institute of Innovation, Pune</div>
          </div>
        </div>
        <div style="display:grid; grid-template-columns:1fr 1fr; gap:0.18in;">
          <div>
            <div style="font-size:8.5pt; font-weight:700; color:#7A6659; letter-spacing:0.06em; margin-bottom:3px;">HACKATHON</div>
            <div style="font-size:11.5pt; font-weight:700; color:#2C1E16;">NERDS ROOM — IMPACT-DRIVEN HACKATHON</div>
          </div>
          <div>
            <div style="font-size:8.5pt; font-weight:700; color:#7A6659; letter-spacing:0.06em; margin-bottom:3px;">PROBLEM STATEMENT</div>
            <div style="font-size:11.5pt; font-weight:700; color:#2C1E16;">PS 05 — Students &middot; Emotional Well-Being</div>
          </div>
        </div>
      </div>
    </div>

    <div style="width:40%; margin-top:0.75in; background:#F4EDE3; border:1px solid #E2D6C8; border-radius:18px; padding:0.30in; display:flex; flex-direction:column; align-items:center; justify-content:space-between;">
      <div style="width:3.4in; height:3.4in; border-radius:50%; background:#FFFFFF; border:1.5px solid #E2D6C8; display:flex; align-items:center; justify-content:center;">
        <div style="width:2.55in; height:2.55in; border-radius:50%; background:#F7EAE4; border:2px solid #C46243; display:flex; align-items:center; justify-content:center;">
          <div style="width:1.68in; height:1.68in; border-radius:50%; background:#2C1E16; border:2px solid #C46243; display:flex; flex-direction:column; align-items:center; justify-content:center; text-align:center;">
            <span style="font-family:Georgia, serif; font-size:17pt; font-weight:700; color:#FBF8F3;">Quiet</span>
            <span style="font-family:Georgia, serif; font-size:17pt; font-weight:700; color:#F7EAE4;">Corner</span>
          </div>
        </div>
      </div>
      <div class="grid-3" style="gap:0.12in; width:100%;">
        <div class="card" style="text-align:center; padding:0.12in 0.06in;"><b style="display:block; font-size:11.5pt;">Connect</b><span class="terra" style="font-size:10.5pt;">Openly</span></div>
        <div class="card" style="text-align:center; padding:0.12in 0.06in; border-color:#DFB8A9;"><b style="display:block; font-size:11.5pt;">Express</b><span class="terra" style="font-size:10.5pt;">Safely</span></div>
        <div class="card" style="text-align:center; padding:0.12in 0.06in;"><b style="display:block; font-size:11.5pt;">Grow</b><span class="terra" style="font-size:10.5pt;">Gently</span></div>
      </div>
    </div>
  </div>
</section>

<!-- SLIDE 2 -->
<section class="slide">
  {mid_hdr("Problem Understanding • 20% Weight", "Why Student Well-Being Needs an Everyday Campus Space")}
  <div class="content">
    <div class="grid-2" style="flex:1;">
      <div class="card">
        <h3>What College Students Actually Face</h3>
        <ul class="b-list">
          <li>&bull;&nbsp; Loneliness in huge lecture halls &amp; new hostels</li>
          <li>&bull;&nbsp; Imposter syndrome: &lsquo;Everyone knows coding except me&rsquo;</li>
          <li>&bull;&nbsp; Financial, family &amp; career uncertainty</li>
          <li>&bull;&nbsp; Introverts &amp; shy students fear judgment if they speak up</li>
          <li>&bull;&nbsp; Hesitation to visit campus counsellors until a crisis hits</li>
        </ul>
      </div>
      <div class="card-terra">
        <h3 class="terra-dark">Why Current Apps Fail Students</h3>
        <ul class="b-list" style="color:#2C1E16;">
          <li>&bull;&nbsp; Crisis-only tools: students open them only when breaking down</li>
          <li>&bull;&nbsp; Passive mood logs: ask &lsquo;how are you?&rsquo; and leave you alone</li>
          <li>&bull;&nbsp; Public social media adds comparison, likes &amp; toxic comments</li>
          <li>&bull;&nbsp; Addictive streaks create guilt when you miss a day</li>
          <li>&bull;&nbsp; Anonymous boards without moderation quickly become hurtful</li>
        </ul>
      </div>
    </div>
    <div class="card-linen" style="border-color:#C46243; margin-top:0.20in; padding:0.16in 0.22in;">
      <strong style="font-size:12.5pt;">Core Insight: Students need a low-pressure digital space they return to in ordinary weeks—where feeling heard leads directly to safe peers, practical calm, or human support.</strong>
    </div>
  </div>
  {mid_ftr(2)}
</section>

<!-- SLIDE 3 -->
<section class="slide">
  {mid_hdr("Our Solution", "MindSpace: 5 Connected Pillars Built Around Real Student Needs")}
  <div class="content" style="gap:0.22in;">
    <div class="grid-3" style="flex:1;">
      <div class="card-terra" style="border-color:#C46243;"><h3>1. Mood Pop-Up &rarr; Action</h3><p class="soft" style="font-size:12.5pt; line-height:1.45;">Opens with an optional check-in and adapts the Home page with personalized next steps right away.</p></div>
      <div class="card"><h3>2. Campus Connect</h3><p class="soft" style="font-size:12.5pt; line-height:1.45;">Topic-based student circles (1st-Year Adjustment, Hostel Life, Hobbies, Study Balance) &amp; campus meetups.</p></div>
      <div class="card-linen" style="border-color:#7A6659;"><h3>3. Anonymous Lounge</h3><p class="soft" style="font-size:12.5pt; line-height:1.45;">Zero name, zero profile, rotating alias—built for introverts to unburden safely under an AI Kindness Shield.</p></div>
    </div>
    <div class="grid-2" style="flex:1;">
      <div class="card"><h3>4. Introvert Micro-Buddies</h3><p class="soft" style="font-size:12.5pt; line-height:1.45;">Match for quiet library study, 15-min walks, or beginner coding—plus no-streak weekly campus challenges.</p></div>
      <div class="card-terra"><h3>5. Private AI &amp; Counsellors</h3><p class="soft" style="font-size:12.5pt; line-height:1.45;">Private reflection companion, personal growth timeline, Quick Hide privacy button, &amp; 1-click counsellor/helpline access.</p></div>
    </div>
  </div>
  {mid_ftr(3)}
</section>

<!-- SLIDE 4 -->
<section class="slide">
  {mid_hdr("Innovation & Usability • 15% Weight", "From Passive Mood Logging to Instant Personalized Recommendations")}
  <div class="content" style="gap:0.20in;">
    <div class="grid-3">
      <div class="card" style="background:#2C1E16; color:#FBF8F3; border-color:#2C1E16;">
        <div style="font-size:11pt; font-weight:700; color:#F7EAE4; margin-bottom:4px;">STEP 1: Welcome Pop-Up</div>
        <div style="font-size:14.5pt; font-weight:700; margin-bottom:4px;">&lsquo;How are you feeling today?&rsquo;</div>
        <div style="font-size:11pt; color:#EAE0D2;">5 gentle options + Skip button</div>
      </div>
      <div class="card" style="border-color:#C46243;">
        <div class="terra" style="font-size:11pt; font-weight:700; margin-bottom:4px;">STEP 2: Mood-to-Action Engine</div>
        <div style="font-size:14pt; font-weight:700; margin-bottom:4px;">Understands current energy &amp; need</div>
        <div class="soft" style="font-size:11pt;">Never scores, diagnoses, or forces sharing</div>
      </div>
      <div class="card-terra" style="border-color:#C46243;">
        <div class="terra-dark" style="font-size:11pt; font-weight:700; margin-bottom:4px;">STEP 3: Smart Home Page</div>
        <div style="font-size:14pt; font-weight:700; margin-bottom:4px;">Tailored cards appear instantly</div>
        <div class="soft" style="font-size:11pt;">1-click path into the right MindSpace room</div>
      </div>
    </div>
    <div class="grid-2" style="flex:1;">
      <div class="card"><h4 class="terra" style="font-size:13.5pt; margin-bottom:6px;">If Student Picks: Lonely / Left Out</h4><p class="soft" style="font-size:11.5pt; line-height:1.45;">&rarr; Suggests Quiet Study / Chai Buddy + First-Year Adjustment Circle + Casual Campus Meetup.</p></div>
      <div class="card"><h4 class="terra-dark" style="font-size:13.5pt; margin-bottom:6px;">If Student Picks: Overwhelmed / Stressed</h4><p class="soft" style="font-size:11.5pt; line-height:1.45;">&rarr; Suggests Anonymous Lounge to vent safely + 2-Min Thought Sorter + Counsellor booking.</p></div>
      <div class="card"><h4 style="font-size:13.5pt; margin-bottom:6px;">If Student Picks: Anxious About Studies</h4><p class="soft" style="font-size:11.5pt; line-height:1.45;">&rarr; Suggests breaking 1 coding/exam worry into a 20-min step + Study Balance Circle.</p></div>
      <div class="card"><h4 class="terra" style="font-size:13.5pt; margin-bottom:6px;">If Student Picks: Calm &amp; Steady (or Tired)</h4><p class="soft" style="font-size:11.5pt; line-height:1.45;">&rarr; Calm: Weekend Hobby Challenge &amp; cheering peers. Tired: Low-energy walk &amp; gentle unwind.</p></div>
    </div>
  </div>
  {mid_ftr(4)}
</section>

<!-- SLIDE 5 -->
<section class="slide">
  {mid_hdr("Belonging + Psychological Safety", "Dual Community Spaces: Open Campus Connect & Zero-Identity Lounge")}
  <div class="content">
    <div class="grid-2" style="flex:1;">
      <div class="card">
        <h3>Campus Connect (Everyday Community)</h3>
        <ul class="b-list">
          <li>&bull;&nbsp; Topic circles: 1st-Year Adjustment, Hostel Life, Hobbies, Studies</li>
          <li>&bull;&nbsp; Uses chosen nickname or campus profile</li>
          <li>&bull;&nbsp; Supportive reactions only: &lsquo;Me too&rsquo; &amp; &lsquo;Rooting for you&rsquo;</li>
          <li>&bull;&nbsp; Share club events like &lsquo;Chai &amp; Sketching at 5 PM&rsquo;</li>
        </ul>
      </div>
      <div class="card-linen" style="border-color:#C46243;">
        <h3 class="terra-dark">Anonymous Lounge (Safe Space for Introverts)</h3>
        <ul class="b-list" style="color:#2C1E16;">
          <li>&bull;&nbsp; Zero name, zero email, zero profile link stored in DB</li>
          <li>&bull;&nbsp; Every post receives a fresh alias (e.g., &lsquo;Quiet Cloud #34&rsquo;)</li>
          <li>&bull;&nbsp; Built for shy students who fear peer judgment</li>
          <li>&bull;&nbsp; Peers send calm &lsquo;I hear you&rsquo; support—no DMs, no stalking</li>
        </ul>
      </div>
    </div>
    <div class="card-terra" style="border-color:#C46243; margin-top:0.20in; padding:0.16in 0.22in;">
      <div class="terra-dark" style="font-size:13pt; font-weight:700; margin-bottom:4px;">Always-On Protection Layer (AI Kindness Shield + Distress Safety)</div>
      <div style="font-size:11pt;">Pre-post moderation blocks bullying/insults before publishing &bull; 1-click Report hides harmful posts &bull; Distress keywords trigger a calm Tele-MANAS (14416) &amp; Campus Counsellor card without diagnosing.</div>
    </div>
  </div>
  {mid_ftr(5)}
</section>

<!-- SLIDE 6 -->
<section class="slide">
  {mid_hdr("Everyday Engagement Without Pressure", "Introvert Micro-Buddies, Private Growth & Hostel-Ready Privacy")}
  <div class="content">
    <div class="grid-3" style="flex:1;">
      <div class="card">
        <h3 class="terra">Introvert Micro-Buddies</h3>
        <p class="soft" style="font-size:11.5pt; margin-bottom:10px;">No loud mixers required. Match 1-on-1 for low-pressure activities:</p>
        <ul class="b-list" style="color:#2C1E16; font-weight:700;">
          <li>&bull;&nbsp; Quiet Library Study</li>
          <li>&bull;&nbsp; 15-Minute Evening Walk</li>
          <li>&bull;&nbsp; Beginner Python / Java Practice</li>
          <li>&bull;&nbsp; Chai &amp; Music Break</li>
        </ul>
        <p class="soft" style="font-size:11pt; margin-top:10px;">Plus no-streak group challenges (e.g., Campus Golden Hour Photo Walk).</p>
      </div>
      <div class="card-linen">
        <h3>Private AI Reflection &amp; Growth</h3>
        <ul class="b-list">
          <li>&bull;&nbsp; Private-by-default journal + AI companion</li>
          <li>&bull;&nbsp; Validates feelings &amp; asks 1 gentle reflective question</li>
          <li>&bull;&nbsp; Personal Growth Timeline shows your own weekly patterns</li>
          <li class="terra-dark">&bull;&nbsp; Example: &lsquo;Evening walks helped you feel steadier this week&rsquo;</li>
          <li><strong style="color:#2C1E16;">&bull;&nbsp; Strictly private—never ranked or shared</strong></li>
        </ul>
      </div>
      <div class="card-terra" style="border-color:#C46243;">
        <h3>Quick Hide &amp; Verified Support</h3>
        <ul class="b-list" style="color:#2C1E16;">
          <li>&bull;&nbsp; Quick Hide Mode: 1 click switches screen to a neutral study sheet if someone walks by in a hostel or lab</li>
          <li>&bull;&nbsp; Verified Counsellor Booking: pick slot &amp; request confidential session</li>
          <li>&bull;&nbsp; 24x7 Helplines always 1 click away (Tele-MANAS 14416, Kiran)</li>
        </ul>
      </div>
    </div>
  </div>
  {mid_ftr(6)}
</section>

<!-- SLIDE 7 -->
<section class="slide">
  {mid_hdr("Responsible Design • 10% Weight", "Strict Safeguards: Built for Student Safety, Never Manipulation")}
  <div class="content">
    <div class="grid-2" style="flex:1;">
      <div class="card-terra" style="border-color:#C46243;"><h3>NEVER Diagnose</h3><p class="soft" style="font-size:12.5pt; line-height:1.5;">MindSpace never labels mental-health conditions or replaces doctors. AI only reflects gently and connects students to qualified humans.</p></div>
      <div class="card"><h3>NEVER Rank or Compare</h3><p class="soft" style="font-size:12.5pt; line-height:1.5;">No public follower counts, no popularity leaderboards, and no emotional scores comparing students.</p></div>
      <div class="card"><h3>NEVER Use Addictive Hooks</h3><p class="soft" style="font-size:12.5pt; line-height:1.5;">Zero daily streaks, zero guilt notifications, zero screen-time traps. Students return because it genuinely helps.</p></div>
      <div class="card-linen"><h3>Consent &amp; Data Ownership</h3><p class="soft" style="font-size:12.5pt; line-height:1.5;">Nickname mode by default, zero-identity Anonymous Lounge DB, Quick Hide Mode, plus 1-click Export &amp; Delete All Data.</p></div>
    </div>
  </div>
  {mid_ftr(7)}
</section>

<!-- SLIDE 8 -->
<section class="slide">
  {mid_hdr("Working Software • 25% Weight", "Lightweight, Low-Bandwidth Full-Stack Architecture")}
  <div class="content">
    <div class="grid-3" style="flex:1;">
      <div class="card">
        <h3 class="terra">1. Frontend (Web App)</h3>
        <div style="font-size:12.5pt; font-weight:700; margin-bottom:10px;">HTML5 + CSS3 + Vanilla JS</div>
        <ul class="b-list">
          <li>&bull;&nbsp; Fast on weak hostel Wi-Fi (tiny bundle, zero heavy bloat)</li>
          <li>&bull;&nbsp; Mood check-in modal, 6 clean views, Quick Hide toggle</li>
          <li>&bull;&nbsp; Accessible, calm color contrast</li>
        </ul>
      </div>
      <div class="card-linen" style="border-color:#C46243;">
        <h3>2. Python Backend &amp; AI</h3>
        <div class="terra" style="font-size:12.5pt; font-weight:700; margin-bottom:10px;">Python 3 REST API</div>
        <ul class="b-list" style="color:#2C1E16;">
          <li>&bull;&nbsp; Mood-to-Action recommender</li>
          <li>&bull;&nbsp; AI Kindness Shield (anti-bullying)</li>
          <li>&bull;&nbsp; Distress-keyword helpline nudge</li>
          <li>&bull;&nbsp; Gemini AI reflection + offline fallback</li>
        </ul>
      </div>
      <div class="card">
        <h3 class="terra-dark">3. Privacy-Separated DB</h3>
        <div style="font-size:12.5pt; font-weight:700; margin-bottom:10px;">SQLite Persistence</div>
        <ul class="b-list">
          <li>&bull;&nbsp; Campus posts, buddies &amp; bookings persist cleanly</li>
          <li><strong style="color:#2C1E16;">&bull;&nbsp; Anonymous table stores ZERO user ID, name, or email</strong></li>
          <li>&bull;&nbsp; 1-click JSON export &amp; wipe</li>
        </ul>
      </div>
    </div>
    <div class="card" style="background:#2C1E16; border-color:#2C1E16; color:#FBF8F3; margin-top:0.20in; padding:0.16in 0.22in;">
      <strong style="font-size:12pt;">End-to-End Working Prototype Ready to Demo Live: Real database, real moderation blocking, real anonymous posting, live mood recommendations, and counsellor booking.</strong>
    </div>
  </div>
  {mid_ftr(8)}
</section>

<!-- SLIDE 9 -->
<section class="slide">
  {mid_hdr("Impact & Feasibility • 30% Combined Weight", "Sustainable Campus SaaS Model & Real-World Outcome Metrics")}
  <div class="content">
    <div class="grid-2" style="flex:1;">
      <div class="card">
        <h3 class="terra">Campus-First Sustainability (B2B SaaS)</h3>
        <div style="font-size:13.5pt; font-weight:700; margin-bottom:8px;">100% Free for Students Forever</div>
        <p class="soft" style="font-size:11.5pt; margin-bottom:8px;">Colleges &amp; Universities subscribe for:</p>
        <ul class="b-list" style="color:#2C1E16;">
          <li>&bull;&nbsp; Private verified campus space &amp; student club hubs</li>
          <li>&bull;&nbsp; Moderation &amp; campus counsellor scheduling tools</li>
          <li><strong class="terra-dark">&bull;&nbsp; Anonymized Campus Wellness Insights:</strong><br/><span class="soft" style="font-size:11pt;">e.g., &lsquo;Week before mid-sems: high 1st-year academic stress&rsquo; &rarr; college schedules peer doubt-clearing &amp; wellness breaks.</span></li>
        </ul>
      </div>
      <div class="card-linen" style="border-color:#C46243;">
        <h3>How We Measure Real Impact</h3>
        <div class="terra-dark" style="font-size:13.5pt; font-weight:700; margin-bottom:8px;">Outcomes—NOT screen time or downloads</div>
        <ul class="b-list" style="color:#2C1E16;">
          <li>&bull;&nbsp; Repeat voluntary participation across ordinary weeks</li>
          <li>&bull;&nbsp; Supportive peer connections &amp; Micro-Buddies formed</li>
          <li>&bull;&nbsp; Counsellor &amp; helpline help-seeking pathways accessed</li>
          <li>&bull;&nbsp; Student-reported sense of campus belonging</li>
          <li><strong class="terra-dark">Rollout: Start with 1st-year pilot &rarr; expand across all college departments &rarr; multi-campus SaaS.</strong></li>
        </ul>
      </div>
    </div>
  </div>
  {mid_ftr(9)}
</section>

<!-- SLIDE 10 -->
<section class="slide" style="padding:0.34in 0.60in 0.25in 0.60in;">
  <div class="topbar"></div>
  {pw_badge}
  <div style="position:absolute; left:0; right:0; bottom:0; height:0.12in; background:#C46243;"></div>
  <div style="flex:1; display:flex; align-items:center; justify-content:center; padding-top:0.45in;">
    <div style="width:11.0in; background:#FFFFFF; border:1px solid #E2D6C8; border-top:6px solid #C46243; border-radius:18px; padding:0.34in 0.55in; text-align:center; display:flex; flex-direction:column; align-items:center;">
      <div style="background:#F7EAE4; border:1px solid #DFB8A9; border-radius:999px; padding:0.05in 0.20in; font-size:10pt; font-weight:700; letter-spacing:0.10em; color:#9E482D; margin-bottom:0.16in;">THE QUIET COLLECTIVE</div>
      <div style="font-family:Georgia, serif; font-size:46pt; font-weight:700; color:#2C1E16; line-height:1.05; margin-bottom:0.08in;">MindSpace</div>
      <div style="font-family:Georgia, serif; font-size:20pt; font-weight:700; color:#C46243; margin-bottom:0.24in;">Your Quiet Corner on Campus.</div>
      <div style="width:9.2in; background:#F4EDE3; border:1px solid #DFB8A9; border-radius:14px; padding:0.24in 0.36in; font-family:Georgia, serif; font-size:18.5pt; line-height:1.4; color:#2C1E16; margin-bottom:0.22in;">
        &ldquo;Every student deserves a place to belong, a space to express, and support when they need it.&rdquo;
      </div>
      <div style="display:flex; gap:0.22in; margin-bottom:0.24in;">
        <span style="background:#F7EAE4; border:1px solid #DFB8A9; border-radius:999px; padding:0.06in 0.22in; font-size:10.5pt; font-weight:700; color:#9E482D;">Place to Belong</span>
        <span style="background:#F7EAE4; border:1px solid #DFB8A9; border-radius:999px; padding:0.06in 0.22in; font-size:10.5pt; font-weight:700; color:#9E482D;">Space to Express</span>
        <span style="background:#F7EAE4; border:1px solid #DFB8A9; border-radius:999px; padding:0.06in 0.22in; font-size:10.5pt; font-weight:700; color:#9E482D;">Support Without Pressure</span>
      </div>
      <div style="width:4.8in; height:1px; background:#E2D6C8; margin-bottom:0.14in;"></div>
      <div style="font-size:13.5pt; font-weight:700; color:#2C1E16; margin-bottom:3px;">Presented by: Abhijeet Raj</div>
      <div style="font-size:11.5pt; color:#5D4A3E;">PW Institute of Innovation, Pune</div>
    </div>
  </div>
</section>

</body>
</html>
"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)


if __name__ == "__main__":
    write_pptx(PPTX_PATH)
    write_html_deck(HTML_PATH)
    print("Created:", PPTX_PATH)
    print("Created:", HTML_PATH)
