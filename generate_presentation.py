"""Generate MindSpace_PS05_Presentation.pptx and MindSpace_PS05_Slides.html.

Follows every requirement of the NERDS ROOM Impact-Driven Hackathon (PS 05):
- Palette: Deep Professional Blue (#0B4B8C), Fresh Green (#6BBF3B),
  White/Light Grey (#FFFFFF / #F4F7FA), Soft Blue (#EBF3FC), Subtle Lavender (#EFEBFB).
- 16:9 widescreen (13.333in x 7.5in) with embedded structured Speaker Notes on every slide.
- Zero invented statistics, partnerships, counsellor names, or completed-code claims.
"""

from __future__ import annotations

import os
import zipfile
from xml.sax.saxutils import escape

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PPTX_PATH = os.path.join(BASE_DIR, "MindSpace_PS05_Presentation.pptx")
HTML_PATH = os.path.join(BASE_DIR, "MindSpace_PS05_Slides.html")

SLIDE_W = 12192000  # 13.333 in
SLIDE_H = 6858000   # 7.5 in
INCH = 914400

# Nerds Room + Calm Well-being Palette
C_BLUE_DARK = "073262"
C_BLUE = "0B4B8C"
C_BLUE_SOFT = "EBF3FC"
C_BLUE_BORDER = "C7DCF4"
C_GREEN = "6BBF3B"
C_GREEN_DARK = "4E9626"
C_GREEN_SOFT = "EFF8E8"
C_GREEN_BORDER = "CBE8B8"
C_LAVENDER = "6457A6"
C_LAVENDER_SOFT = "EFEBFB"
C_LAVENDER_BORDER = "D5CCF2"
C_BG_LIGHT = "F4F7FA"
C_WHITE = "FFFFFF"
C_INK = "142438"
C_MUTED = "4B5E75"
C_BORDER = "D9E2EC"
C_WARN_SOFT = "FFF7EA"
C_WARN_BORDER = "F2D399"
C_WARN_TEXT = "8C5608"


def emu(inches: float) -> int:
    return int(round(inches * INCH))


def _p_xml(
    lines: list[tuple[str, int, bool, str]],
    align: str = "l",
    space_after_pt: int = 5,
    font_name: str = "Calibri",
) -> str:
    out: list[str] = []
    for text, size_pt, bold, color in lines:
        sz = size_pt * 100
        b = "1" if bold else "0"
        out.append(
            f'<a:p>'
            f'<a:pPr algn="{align}"><a:spcAft><a:spcPts val="{space_after_pt * 100}"/></a:spcAft></a:pPr>'
            f'<a:r>'
            f'<a:rPr lang="en-US" sz="{sz}" b="{b}" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{font_name}"/>'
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
    lines: list[tuple[str, int, bool, str]] | None = None,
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
    body = _p_xml(lines or [("", 10, False, C_INK)], align=align, space_after_pt=space_after_pt)
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="Rect {sid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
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
    lines: list[tuple[str, int, bool, str]] | None = None,
    border_pt: float = 1.5,
) -> str:
    ln = (
        f'<a:ln w="{int(border_pt * 12700)}"><a:solidFill><a:srgbClr val="{border_hex}"/></a:solidFill></a:ln>'
        if border_hex
        else '<a:ln><a:noFill/></a:ln>'
    )
    body = _p_xml(lines or [("", 10, False, C_INK)], align="ctr", space_after_pt=2)
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="Circle {sid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(d)}" cy="{emu(d)}"/></a:xfrm>'
        f'<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>{ln}'
        f'</p:spPr>'
        f'<p:txBody>'
        f'<a:bodyPr wrap="square" anchor="ctr" lIns="70000" rIns="70000" tIns="40000" bIns="40000"/>'
        f'<a:lstStyle/>{body}'
        f'</p:txBody>'
        f'</p:sp>'
    )


def sp_arrow(
    sid: int,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_hex: str,
    direction: str = "right",
) -> str:
    prst = "rightArrow" if direction == "right" else "downArrow"
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="Arrow {sid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>'
        f'<a:ln><a:noFill/></a:ln>'
        f'</p:spPr>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>'
        f'</p:sp>'
    )


def sp_text(
    sid: int,
    x: float,
    y: float,
    w: float,
    h: float,
    lines: list[tuple[str, int, bool, str]],
    align: str = "l",
    valign: str = "t",
    space_after_pt: int = 4,
) -> str:
    body = _p_xml(lines, align=align, space_after_pt=space_after_pt)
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


def chrome_header_footer(kicker: str, title: str, slide_num: int, total: int = 10) -> list[str]:
    return [
        # Top dual-tone bar (Nerds Room Blue + Fresh Green)
        sp_rect(2, 0, 0, 10.6, 0.08, C_BLUE, rounded=False, pad_x=0, pad_y=0),
        sp_rect(3, 10.6, 0, 2.733, 0.08, C_GREEN, rounded=False, pad_x=0, pad_y=0),
        # Kicker badge
        sp_rect(
            4, 0.6, 0.28, 4.4, 0.30, C_BLUE_SOFT, border_hex=C_BLUE_BORDER, rounded=True,
            lines=[(kicker.upper(), 9, True, C_BLUE)], align="l", valign="ctr",
            pad_x=0.14, pad_y=0.02, space_after_pt=0, radius_val=12000
        ),
        # Brand mark top-right
        sp_text(
            5, 9.5, 0.28, 3.23, 0.30,
            [("MindSpace  •  PS 05", 10, True, C_BLUE)], align="r", valign="ctr", space_after_pt=0
        ),
        # Title
        sp_text(
            6, 0.6, 0.66, 12.13, 0.56,
            [(title, 24, True, C_INK)], space_after_pt=0
        ),
        # Divider
        sp_rect(7, 0.6, 1.28, 12.13, 0.02, C_BORDER, rounded=False, pad_x=0, pad_y=0),
        # Footer line & brand
        sp_rect(8, 0.6, 7.02, 12.13, 0.015, C_BORDER, rounded=False, pad_x=0, pad_y=0),
        sp_text(
            9, 0.6, 7.09, 9.5, 0.26,
            [("MindSpace — Your Quiet Corner on Campus.  |  NERDS ROOM Impact-Driven Hackathon", 9, False, C_MUTED)],
            space_after_pt=0
        ),
        sp_text(
            10, 11.4, 7.09, 1.33, 0.26,
            [(f"Slide {slide_num} / {total}", 9, True, C_BLUE)], align="r", space_after_pt=0
        ),
    ]


def build_deck_content() -> list[tuple[str, list[str], str]]:
    slides: list[tuple[str, list[str], str]] = []

    # ---------------------------------------------------------
    # SLIDE 1 — THE FIRST IMPRESSION (COVER)
    # ---------------------------------------------------------
    s1 = [
        # Left green vertical accent + subtle right visual panel
        sp_rect(2, 0, 0, 0.16, 7.5, C_GREEN, rounded=False, pad_x=0, pad_y=0),
        sp_rect(3, 8.2, 0, 5.133, 7.5, "0A3C72", rounded=False, pad_x=0, pad_y=0),
        # Top Hackathon Pill
        sp_rect(
            4, 0.75, 0.72, 5.35, 0.38, "124F91", border_hex="2E6FB5", rounded=True,
            lines=[("NERDS ROOM  •  IMPACT-DRIVEN HACKATHON", 10, True, C_WHITE)],
            align="ctr", valign="ctr", pad_x=0.14, pad_y=0.02, space_after_pt=0, radius_val=14000
        ),
        sp_rect(
            5, 0.75, 1.22, 4.15, 0.34, "165B43", border_hex=C_GREEN, rounded=True,
            lines=[("PS 05 — STUDENTS · EMOTIONAL WELL-BEING", 9, True, "DFF4D1")],
            align="ctr", valign="ctr", pad_x=0.12, pad_y=0.02, space_after_pt=0, radius_val=14000
        ),
        # Hero Title & Tagline
        sp_text(6, 0.75, 1.85, 7.2, 1.05, [("MindSpace", 52, True, C_WHITE)], space_after_pt=0),
        sp_text(7, 0.75, 2.95, 7.1, 0.55, [("Your Quiet Corner on Campus.", 24, True, C_GREEN)], space_after_pt=0),
        sp_text(
            8, 0.75, 3.60, 6.9, 0.75,
            [("A Student Community That Supports Everyday Well-Being", 16, False, "DCE8F7")],
            space_after_pt=0
        ),
        # Philosophy bar
        sp_rect(
            9, 0.75, 4.72, 6.9, 1.25, "0E437D", border_hex="2C69AA", rounded=True,
            lines=[
                ("OUR PHILOSOPHY", 9, True, C_GREEN),
                ("A student should have a place to connect openly, express themselves privately, and seek support without pressure or judgement.", 13, False, C_WHITE),
            ], space_after_pt=6
        ),
        # Minimal Visual Right Side: Welcoming Campus + Peaceful Personal Space Diagram
        sp_circle(10, 9.0, 1.1, 3.55, "114D8C", border_hex="2D6BB0", lines=[("", 10, False, C_WHITE)], border_pt=1.5),
        sp_circle(11, 9.48, 1.58, 2.58, "175B9E", border_hex=C_GREEN, lines=[("", 10, False, C_WHITE)], border_pt=2.0),
        sp_circle(
            12, 9.95, 2.05, 1.64, C_WHITE, border_hex=C_GREEN,
            lines=[("Quiet", 14, True, C_BLUE), ("Corner", 14, True, C_GREEN_DARK)], border_pt=2.5
        ),
        # 4 orbiting campus pillars on right
        sp_rect(
            13, 8.65, 5.05, 1.98, 0.72, "124F91", border_hex="3878BC", rounded=True,
            lines=[("Belonging", 12, True, C_WHITE), ("Peer Circles", 10, False, "CFE2F7")],
            align="ctr", valign="ctr", pad_x=0.1, pad_y=0.06, space_after_pt=2
        ),
        sp_rect(
            14, 10.82, 5.05, 1.98, 0.72, "124F91", border_hex=C_GREEN, rounded=True,
            lines=[("Privacy", 12, True, C_GREEN), ("Anonymous & Private", 10, False, "CFE2F7")],
            align="ctr", valign="ctr", pad_x=0.1, pad_y=0.06, space_after_pt=2
        ),
        sp_rect(
            15, 8.65, 5.95, 1.98, 0.72, "124F91", border_hex="A599E9", rounded=True,
            lines=[("Reflection", 12, True, "DFDAFA"), ("Self-Understanding", 10, False, "CFE2F7")],
            align="ctr", valign="ctr", pad_x=0.1, pad_y=0.06, space_after_pt=2
        ),
        sp_rect(
            16, 10.82, 5.95, 1.98, 0.72, "124F91", border_hex="3878BC", rounded=True,
            lines=[("Support", 12, True, C_WHITE), ("Verified Counsellors", 10, False, "CFE2F7")],
            align="ctr", valign="ctr", pad_x=0.1, pad_y=0.06, space_after_pt=2
        ),
        sp_text(
            17, 0.75, 6.75, 7.0, 0.35,
            [("Proposed Student-First Wellness Ecosystem  •  Built for Real-World Campus Impact", 10, False, "A6C3E4")],
            space_after_pt=0
        ),
    ]
    n1 = (
        "OPENING PITCH: Hello judges! Today we present MindSpace — Your Quiet Corner on Campus, designed for PS 05: "
        "Students' Emotional Well-Being. Most student wellness platforms are only opened during a crisis. MindSpace is a "
        "student-first ecosystem built for ordinary campus life—giving students a safe place to connect openly, express "
        "themselves privately, and reach verified support without pressure or judgement.\n"
        "MAIN POINT: MindSpace balances open campus belonging with protected personal and anonymous spaces.\n"
        "TRANSITION: To understand why this balance matters, let's look at what students actually experience every day."
    )
    slides.append((C_BLUE_DARK, s1, n1))

    # ---------------------------------------------------------
    # SLIDE 2 — UNDERSTANDING THE PROBLEM (20% WEIGHT)
    # ---------------------------------------------------------
    s2 = chrome_header_footer("Problem Understanding  •  20% Judging Weight", "Understanding the Problem Beyond Examination Stress", 2)
    s2 += [
        # Left: Problem Map (6 Everyday Pressures)
        sp_rect(
            11, 0.6, 1.48, 7.25, 4.15, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[("Everyday Pressures Shaping Student Well-Being", 15, True, C_BLUE)],
            pad_x=0.22, pad_y=0.16, space_after_pt=6
        ),
        sp_rect(
            12, 0.85, 2.02, 3.25, 1.02, C_BLUE_SOFT, border_hex=C_BLUE_BORDER, rounded=True,
            lines=[("Loneliness & Isolation", 12, True, C_INK), ("Feeling disconnected even inside crowded lecture halls & hostels.", 10, False, C_MUTED)],
            pad_x=0.14, pad_y=0.10, space_after_pt=3
        ),
        sp_rect(
            13, 4.32, 2.02, 3.25, 1.02, C_LAVENDER_SOFT, border_hex=C_LAVENDER_BORDER, rounded=True,
            lines=[("Identity & Confidence", 12, True, C_INK), ("Self-doubt, fitting in, and fear of peer judgement.", 10, False, C_MUTED)],
            pad_x=0.14, pad_y=0.10, space_after_pt=3
        ),
        sp_rect(
            14, 0.85, 3.22, 3.25, 1.02, C_WARN_SOFT, border_hex=C_WARN_BORDER, rounded=True,
            lines=[("Financial Pressure", 12, True, C_INK), ("Carrying worries about fees, family sacrifice, and living costs.", 10, False, C_MUTED)],
            pad_x=0.14, pad_y=0.10, space_after_pt=3
        ),
        sp_rect(
            15, 4.32, 3.22, 3.25, 1.02, C_BLUE_SOFT, border_hex=C_BLUE_BORDER, rounded=True,
            lines=[("Relationships", 12, True, C_INK), ("Navigating friendships, family expectations, and conflicts.", 10, False, C_MUTED)],
            pad_x=0.14, pad_y=0.10, space_after_pt=3
        ),
        sp_rect(
            16, 0.85, 4.42, 3.25, 1.02, C_LAVENDER_SOFT, border_hex=C_LAVENDER_BORDER, rounded=True,
            lines=[("Career Uncertainty", 12, True, C_INK), ("Constant anxiety over skills, internships, and future paths.", 10, False, C_MUTED)],
            pad_x=0.14, pad_y=0.10, space_after_pt=3
        ),
        sp_rect(
            17, 4.32, 4.42, 3.25, 1.02, C_GREEN_SOFT, border_hex=C_GREEN_BORDER, rounded=True,
            lines=[("The Need to Belong", 12, True, C_INK), ("Wanting trusted community without forced social performance.", 10, False, C_MUTED)],
            pad_x=0.14, pad_y=0.10, space_after_pt=3
        ),
        # Right: Why Isolated Wellness Tools Fail
        sp_rect(
            18, 8.1, 1.48, 4.63, 4.15, C_WHITE, border_hex=C_BLUE, rounded=True, border_pt=1.5,
            lines=[
                ("Why Isolated Tools Fall Short", 15, True, C_BLUE),
                ("Crisis-Only Usage", 12, True, C_INK),
                ("Apps that focus only on emergencies feel heavy and get ignored during normal college weeks.", 10, False, C_MUTED),
                ("Isolated Mood Logs & Reminders", 12, True, C_INK),
                ("Recording a mood or one-off meditation task without next steps leaves students alone with their feelings.", 10, False, C_MUTED),
                ("No Safe Middle Ground", 12, True, C_INK),
                ("Shy or introverted students hesitate to post struggles under real names—yet need real belonging.", 10, False, C_MUTED),
            ],
            pad_x=0.22, pad_y=0.16, space_after_pt=5
        ),
        # Bottom Takeaway Banner
        sp_rect(
            19, 0.6, 5.85, 12.13, 0.95, C_BLUE_SOFT, border_hex=C_BLUE, rounded=True,
            lines=[
                ("CORE INSIGHT FROM THE PROBLEM STATEMENT", 9, True, C_BLUE),
                ("Students need a positive, trusted digital space they have a genuine reason to return to throughout ordinary life—not addictive streaks or forced disclosure.", 13, True, C_INK),
            ],
            valign="ctr", pad_x=0.22, pad_y=0.10, space_after_pt=3
        ),
    ]
    n2 = (
        "WHAT TO EXPLAIN: Student emotional well-being isn't just about exam week. As the problem statement highlights, "
        "it is shaped by loneliness, identity, financial pressure, relationships, career uncertainty, and the everyday need to belong. "
        "When tools rely only on isolated mood logs, reminder pings, or one-off meditation tasks, students only touch them in a crisis.\n"
        "MAIN POINT: Students need an everyday, low-pressure space that gives them a genuine reason to return.\n"
        "TRANSITION: This reveals a clear structural gap in how campus support platforms are designed."
    )
    slides.append((C_BG_LIGHT, s2, n2))

    # ---------------------------------------------------------
    # SLIDE 3 — THE GAP & OPPORTUNITY
    # ---------------------------------------------------------
    s3 = chrome_header_footer("The Gap & Opportunity", "Balancing Belonging, Privacy & Support in One Campus Space", 3)
    s3 += [
        sp_rect(
            11, 0.6, 1.48, 12.13, 0.72, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("The Design Gap: Students need meaningful social connection AND protected ways to express personal struggles—without forcing one mode on everyone.", 13, True, C_INK)
            ],
            valign="ctr", pad_x=0.22, pad_y=0.08, space_after_pt=0
        ),
    ]
    modes = [
        (
            "1. Public Campus Interaction",
            "Open Profile • Everyday Connection",
            "Join clubs, ask academic questions, share small wins, and find classmates for events and hobbies.",
            "Builds visible campus belonging.",
            C_BLUE_SOFT, C_BLUE, C_BLUE_BORDER
        ),
        (
            "2. Private Personal Reflection",
            "Private by Default • Self-Understanding",
            "Write diary notes, answer optional guided prompts, and view personal growth patterns over weeks.",
            "Supports quiet self-awareness.",
            C_GREEN_SOFT, C_GREEN_DARK, C_GREEN_BORDER
        ),
        (
            "3. Anonymous Peer Expression",
            "Separate Environment • Introvert-Friendly",
            "Express academic pressure, loneliness, or overthinking without displaying real names, photos, or student IDs.",
            "Lowers fear of social judgement.",
            C_LAVENDER_SOFT, C_LAVENDER, C_LAVENDER_BORDER
        ),
        (
            "4. Access to Human Support",
            "Verified Pathways • No AI Replacement",
            "Move smoothly from everyday peer support to verified campus counsellors and location-appropriate urgent help.",
            "Ensures real care when needed.",
            C_WARN_SOFT, C_WARN_TEXT, C_WARN_BORDER
        ),
    ]
    for i, (mt, msub, mdesc, mfoot, bg, hdr_col, brd) in enumerate(modes):
        col = i % 2
        row = i // 2
        x = 0.6 + col * 6.2
        y = 2.42 + row * 2.22
        s3.append(
            sp_rect(
                12 + i, x, y, 5.93, 2.0, C_WHITE, border_hex=brd, rounded=True, border_pt=1.5,
                lines=[
                    (mt, 16, True, hdr_col),
                    (msub, 10, True, C_MUTED),
                    (mdesc, 12, False, C_INK),
                    (f"Outcome: {mfoot}", 11, True, hdr_col),
                ],
                pad_x=0.22, pad_y=0.14, space_after_pt=5
            )
        )
        # Left vertical color tab on each card
        s3.append(sp_rect(20 + i, x, y + 0.14, 0.09, 1.72, hdr_col, rounded=False, pad_x=0, pad_y=0))

    n3 = (
        "WHAT TO EXPLAIN: Introverted students and socially active students have very different comfort levels. "
        "Some want to join a photography club or study group openly; others cannot talk about academic or family stress "
        "if their real name is visible. Instead of forcing one format, MindSpace cleanly separates four distinct modes: "
        "public campus interaction, private personal reflection, anonymous peer expression, and verified human support.\n"
        "MAIN POINT: Separating these four modes lets every student participate at their own comfort level.\n"
        "TRANSITION: Let's see how MindSpace connects all four into one unified ecosystem."
    )
    slides.append((C_BG_LIGHT, s3, n3))

    # ---------------------------------------------------------
    # SLIDE 4 — INTRODUCING MINDSPACE (ECOSYSTEM DIAGRAM)
    # ---------------------------------------------------------
    s4 = chrome_header_footer("Our Solution", "Introducing MindSpace: A Unified Student Well-Being Ecosystem", 4)
    s4 += [
        # Center Hub Circle
        sp_circle(
            11, 5.05, 2.55, 3.23, C_BLUE_DARK, border_hex=C_GREEN,
            lines=[
                ("MindSpace", 24, True, C_WHITE),
                ("Your Quiet Corner", 12, True, C_GREEN),
                ("on Campus", 12, True, C_GREEN),
                ("Student-First Ecosystem", 10, False, "CFE2F7"),
            ],
            border_pt=3.0
        ),
        # 4 Connecting Cards around Hub
        sp_rect(
            12, 0.6, 1.65, 3.95, 2.15, C_BLUE_SOFT, border_hex=C_BLUE, rounded=True, border_pt=1.5,
            lines=[
                ("1. Belonging", 16, True, C_BLUE),
                ("Campus Community & Interest Circles", 11, True, C_INK),
                ("Everyday topics—coding, music, sports, hobbies, and 1st-year adjustment—give students reasons to return.", 11, False, C_MUTED),
            ],
            pad_x=0.2, pad_y=0.16, space_after_pt=5
        ),
        sp_rect(
            13, 8.78, 1.65, 3.95, 2.15, C_LAVENDER_SOFT, border_hex=C_LAVENDER, rounded=True, border_pt=1.5,
            lines=[
                ("2. Meaningful Interaction", 16, True, C_LAVENDER),
                ("Anonymous Space & Find a Buddy", 11, True, C_INK),
                ("Open buddy discovery for library study or walks, plus a protected anonymous space for honest peer support.", 11, False, C_MUTED),
            ],
            pad_x=0.2, pad_y=0.16, space_after_pt=5
        ),
        sp_rect(
            14, 0.6, 4.35, 3.95, 2.15, C_GREEN_SOFT, border_hex=C_GREEN_DARK, rounded=True, border_pt=1.5,
            lines=[
                ("3. Self-Understanding", 16, True, C_GREEN_DARK),
                ("Mood Check-In & Private Reflection", 11, True, C_INK),
                ("Optional check-ins gently tailor the dashboard; private notes & weekly timelines reveal personal growth.", 11, False, C_MUTED),
            ],
            pad_x=0.2, pad_y=0.16, space_after_pt=5
        ),
        sp_rect(
            15, 8.78, 4.35, 3.95, 2.15, C_WARN_SOFT, border_hex=C_WARN_BORDER, rounded=True, border_pt=1.5,
            lines=[
                ("4. Access to Support", 16, True, C_WARN_TEXT),
                ("Verified Counsellors & Resources", 11, True, C_INK),
                ("Clear pathways to verified campus counsellors, appointment requests, and appropriate urgent help.", 11, False, C_MUTED),
            ],
            pad_x=0.2, pad_y=0.16, space_after_pt=5
        ),
        # Connecting arrows
        sp_arrow(16, 4.62, 2.55, 0.42, 0.28, C_BLUE, "right"),
        sp_arrow(17, 4.62, 5.25, 0.42, 0.28, C_GREEN_DARK, "right"),
        sp_arrow(18, 8.28, 2.55, 0.42, 0.28, C_LAVENDER, "right"),
        sp_arrow(19, 8.28, 5.25, 0.42, 0.28, C_WARN_TEXT, "right"),
    ]
    n4 = (
        "WHAT TO EXPLAIN: Understandable in 20 seconds: MindSpace connects the four exact outcomes requested by PS 05—"
        "Belonging, Meaningful Interaction, Self-Understanding, and Access to Support—around one unified campus hub.\n"
        "MAIN POINT: MindSpace is not seven disconnected widgets; every part guides the student gently toward connection, clarity, or care.\n"
        "TRANSITION: Now let's look closely at the seven core features inside this ecosystem."
    )
    slides.append((C_BG_LIGHT, s4, n4))

    # ---------------------------------------------------------
    # SLIDE 5 — THE CORE EXPERIENCE (7 FEATURES, HIGHLIGHTING 1 & 3)
    # ---------------------------------------------------------
    s5 = chrome_header_footer("The Core Experience", "Seven Connected Features (Highlighting Mood Guidance & Anonymous Space)", 5)
    s5 += [
        # Top Row: Spotlight Features 1 & 3 (Larger visual emphasis)
        sp_rect(
            11, 0.6, 1.45, 5.92, 2.65, C_BLUE_SOFT, border_hex=C_BLUE, rounded=True, border_pt=2.0,
            lines=[
                ("KEY DIFFERENTIATOR  •  FEATURE 1", 9, True, C_BLUE),
                ("Mood Check-In & Personalized Dashboard", 15, True, C_INK),
                ("Optional prompt: 'How are you feeling today?' (Happy, Good, Just okay, Sad, Anxious, Stressed, Lonely, Overwhelmed, Excited, or Prefer not to say).", 10.5, False, C_INK),
                ("•  Stressed -> breathing exercise, private reflection, supportive peers", 10, False, C_MUTED),
                ("•  Lonely -> welcoming interest circles, buddy discovery, events", 10, False, C_MUTED),
                ("•  Supportive & non-diagnostic; private by default with deletion control.", 10, True, C_BLUE),
            ],
            pad_x=0.20, pad_y=0.14, space_after_pt=4
        ),
        sp_rect(
            12, 6.81, 1.45, 5.92, 2.65, C_LAVENDER_SOFT, border_hex=C_LAVENDER, rounded=True, border_pt=2.0,
            lines=[
                ("KEY DIFFERENTIATOR  •  FEATURE 3", 9, True, C_LAVENDER),
                ("Dedicated Anonymous Space", 15, True, C_INK),
                ("Built for introverts & students uncomfortable with public disclosure—no real names, profile photos, or student IDs shown to peers.", 10.5, False, C_INK),
                ("•  Topic rooms for academic pressure, loneliness, overthinking & friendships", 10, False, C_MUTED),
                ("•  Mutual-consent anonymous 1-on-1 chats + supportive peer replies", 10, False, C_MUTED),
                ("•  Privacy technically enforced, with honest moderation & safety exceptions.", 10, True, C_LAVENDER),
            ],
            pad_x=0.20, pad_y=0.14, space_after_pt=4
        ),
        # Bottom Row: 5 Complementary Ecosystem Cards
    ]
    bottom_feats = [
        ("2. Campus Community", "Normal student profiles to share experiences, ask academic questions, celebrate wins & join campus events.", C_BLUE),
        ("4. Private Reflection", "Private diary, optional guided prompts, weekly growth timelines & optional non-diagnostic AI thought helper.", C_GREEN_DARK),
        ("5. Interest Circles", "Student-led spaces for Coding, Gaming, Music, Sports, Photography, Books, Startups & College Adjustment.", C_BLUE),
        ("6. Find a Buddy", "Discover peers for library study, coding sessions, campus walks, events, group learning & shared hobbies.", C_GREEN_DARK),
        ("7. Support & Counselling", "Pathways to verified campus counsellors, booking requests & urgent help (clearly separated from placeholders).", C_WARN_TEXT),
    ]
    for i, (ft, fd, col) in enumerate(bottom_feats):
        x = 0.6 + i * 2.46
        s5.append(
            sp_rect(
                13 + i, x, 4.32, 2.30, 2.48, C_WHITE, border_hex=C_BORDER, rounded=True, border_pt=1.2,
                lines=[(ft, 12, True, col), (fd, 10, False, C_MUTED)],
                pad_x=0.14, pad_y=0.14, space_after_pt=6
            )
        )
        s5.append(sp_rect(20 + i, x + 0.14, 4.32, 2.02, 0.06, col, rounded=False, pad_x=0, pad_y=0))

    n5 = (
        "WHAT TO EXPLAIN: Here are all seven features working together. We highlight two key differentiators at the top: "
        "first, our optional Mood Check-in—including 'Prefer not to say'—which turns how a student feels into gentle, non-diagnostic "
        "suggestions on the dashboard. Second, our Anonymous Space, built specifically for introverted students with technically "
        "enforced separation and honest moderation limits. Below are the five supporting pillars: Campus Community, Private Reflection, "
        "Interest Circles, Find a Buddy, and Verified Support & Counselling.\n"
        "MAIN POINT: Every feature reinforces the others without forcing disclosure or competition.\n"
        "TRANSITION: Let's walk step-by-step through how a student experiences MindSpace."
    )
    slides.append((C_BG_LIGHT, s5, n5))

    # ---------------------------------------------------------
    # SLIDE 6 — HOW IT WORKS: STUDENT JOURNEY (FLOW DIAGRAM)
    # ---------------------------------------------------------
    s6 = chrome_header_footer("How It Works  •  User Journey", "Step-by-Step Student Journey (Always Optional, Never Forced)", 6)
    journey = [
        ("STEP 1", "Open MindSpace", "Student enters verified campus space with transparent privacy choices.", C_BLUE_SOFT, C_BLUE),
        ("STEP 2", "Optional Mood Check-In", "Answers 'How are you feeling today?' (10 options) OR clicks 'Prefer not to say' / Skip.", C_GREEN_SOFT, C_GREEN_DARK),
        ("STEP 3", "Personalized Dashboard", "Sees gentle, non-diagnostic activity suggestions matched to current mood or interests.", C_BLUE_SOFT, C_BLUE),
        ("STEP 4", "Choose Comfort Level", "Picks open Campus Community, Anonymous Space, or 100% Private Reflection.", C_LAVENDER_SOFT, C_LAVENDER),
        ("STEP 5", "Connect or Express", "Joins an Interest Circle, matches a Study/Walk Buddy, or shares anonymously.", C_GREEN_SOFT, C_GREEN_DARK),
        ("STEP 6", "Ongoing Growth & Care", "Revisits weekly reflections, campus projects, or 1-click verified counsellor pathways.", C_WARN_SOFT, C_WARN_TEXT),
    ]
    for i, (st_k, st_t, st_d, bg, brd) in enumerate(journey):
        col = i % 3
        row = i // 3
        x = 0.6 + col * 4.18
        y = 1.55 + row * 2.15
        s6.append(
            sp_rect(
                11 + i, x, y, 3.76, 1.78, bg, border_hex=brd, rounded=True, border_pt=1.5,
                lines=[(st_k, 9, True, brd), (st_t, 14, True, C_INK), (st_d, 11, False, C_MUTED)],
                pad_x=0.18, pad_y=0.14, space_after_pt=4
            )
        )
        if col < 2:
            s6.append(sp_arrow(20 + i, x + 3.81, y + 0.74, 0.32, 0.28, brd, "right"))
    s6.append(sp_arrow(26, 10.65, 3.40, 0.32, 0.36, C_BLUE, "down"))

    s6.append(
        sp_rect(
            27, 0.6, 5.82, 12.13, 0.98, C_WHITE, border_hex=C_BLUE, rounded=True,
            lines=[
                ("AUTONOMY GUARANTEE", 9, True, C_BLUE),
                ("Students can skip check-ins anytime, switch between open and anonymous participation, and edit or delete their private mood and reflection entries.", 12, True, C_INK),
            ],
            valign="ctr", pad_x=0.22, pad_y=0.10, space_after_pt=3
        )
    )
    n6 = (
        "WHAT TO EXPLAIN: Walk through the six steps from left to right. Notice Step 2: students can answer 'How are you feeling today?' "
        "or choose 'Prefer not to say' and skip right past it. In Step 3 and 4, they choose their own comfort level—open community, "
        "anonymous expression, or private reflection—and in Step 6, verified counsellor pathways remain visible whenever needed.\n"
        "MAIN POINT: Autonomy is built into the journey—students are never forced to disclose feelings or keep up a streak.\n"
        "TRANSITION: Now let's explain how we propose to build this safely and turn it into a working prototype."
    )
    slides.append((C_BG_LIGHT, s6, n6))

    # ---------------------------------------------------------
    # SLIDE 7 — TECHNOLOGY & SYSTEM ARCHITECTURE (25% WORKING SOFTWARE)
    # ---------------------------------------------------------
    s7 = chrome_header_footer("Working Software (25%) & Architecture", "Proposed System Architecture & Practical Hackathon Prototype Stack", 7)
    s7 += [
        # Top Pipeline (5 layers)
        sp_rect(
            11, 0.6, 1.48, 2.15, 1.32, C_BLUE_SOFT, border_hex=C_BLUE, rounded=True,
            lines=[("1. Student Interface", 12, True, C_BLUE), ("Accessible, responsive web UI (low-bandwidth friendly)", 10, False, C_INK)],
            pad_x=0.12, pad_y=0.12, space_after_pt=4
        ),
        sp_arrow(12, 2.79, 2.00, 0.24, 0.24, C_BLUE, "right"),
        sp_rect(
            13, 3.07, 1.48, 2.22, 1.32, C_WHITE, border_hex=C_BLUE, rounded=True,
            lines=[("2. Auth & Preferences", 12, True, C_BLUE), ("Campus verification, consent flags & role access control", 10, False, C_INK)],
            pad_x=0.12, pad_y=0.12, space_after_pt=4
        ),
        sp_arrow(14, 5.33, 2.00, 0.24, 0.24, C_BLUE, "right"),
        sp_rect(
            15, 5.61, 1.48, 2.22, 1.32, C_GREEN_SOFT, border_hex=C_GREEN_DARK, rounded=True,
            lines=[("3. Backend & APIs", 12, True, C_GREEN_DARK), ("Proposed: Python (FastAPI/Stdlib) or Node.js REST APIs", 10, False, C_INK)],
            pad_x=0.12, pad_y=0.12, space_after_pt=4
        ),
        sp_arrow(16, 7.87, 2.00, 0.24, 0.24, C_GREEN_DARK, "right"),
        sp_rect(
            17, 8.15, 1.48, 2.12, 1.32, C_WHITE, border_hex=C_LAVENDER, rounded=True,
            lines=[("4. Database", 12, True, C_LAVENDER), ("Proposed: PostgreSQL / SQLite with isolated privacy schemas", 10, False, C_INK)],
            pad_x=0.12, pad_y=0.12, space_after_pt=4
        ),
        sp_arrow(18, 10.31, 2.00, 0.24, 0.24, C_LAVENDER, "right"),
        sp_rect(
            19, 10.59, 1.48, 2.14, 1.32, C_LAVENDER_SOFT, border_hex=C_LAVENDER, rounded=True,
            lines=[("5. Feature Services", 12, True, C_LAVENDER), ("7 modular services powering the core journey", 10, False, C_INK)],
            pad_x=0.12, pad_y=0.12, space_after_pt=4
        ),
        # Bottom Left: 7 Feature Services
        sp_rect(
            20, 0.6, 3.05, 5.85, 2.75, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("Modular Feature Services (Proposed)", 14, True, C_BLUE),
                ("•  Campus Community Service (circles, posts, events, replies)", 11, False, C_INK),
                ("•  Anonymous Communication Service (alias tokens, mutual-consent 1:1)", 11, False, C_INK),
                ("•  Mood Recommendation Engine (rule-based supportive routing)", 11, False, C_INK),
                ("•  Private Reflection Service (user-owned diary + optional AI helper)", 11, False, C_INK),
                ("•  Events & Buddy Discovery Service (shared-interest matching)", 11, False, C_INK),
                ("•  Support Resources Service (verified vs. placeholder directory)", 11, False, C_INK),
                ("•  Moderation & Reporting Service (anti-bullying filter & escalations)", 11, False, C_INK),
            ],
            pad_x=0.2, pad_y=0.14, space_after_pt=4
        ),
        # Bottom Right: Strict Data & Privacy Separation
        sp_rect(
            21, 6.72, 3.05, 6.01, 2.75, C_BLUE_SOFT, border_hex=C_BLUE, rounded=True,
            lines=[
                ("Technical Privacy Separation (By Design)", 14, True, C_BLUE),
                ("Public Profile Data:", 11, True, C_INK),
                ("Campus name/nickname, interest circles & club participation.", 10.5, False, C_MUTED),
                ("Anonymous Participation:", 11, True, C_LAVENDER),
                ("Stored in a separate table/store without displaying student IDs or real profiles.", 10.5, False, C_MUTED),
                ("Private Reflections & Mood Logs:", 11, True, C_GREEN_DARK),
                ("Private by default, user-scoped access control & user-triggered deletion.", 10.5, False, C_MUTED),
            ],
            pad_x=0.2, pad_y=0.14, space_after_pt=4
        ),
        # Bottom Prototype Plan Banner
        sp_rect(
            22, 0.6, 5.98, 12.13, 0.85, C_GREEN_SOFT, border_hex=C_GREEN_DARK, rounded=True,
            lines=[
                ("PATH TO WORKING END-TO-END PROTOTYPE (25% JUDGING WEIGHT)", 9, True, C_GREEN_DARK),
                ("Core prototype scope: Responsive HTML/CSS/JS frontend + Python REST API + SQLite DB demonstrating live mood check-in, dashboard adaptation, campus circles, anonymous posting & support access.", 11.5, True, C_INK),
            ],
            valign="ctr", pad_x=0.2, pad_y=0.08, space_after_pt=2
        ),
    ]
    n7 = (
        "WHAT TO EXPLAIN: Working software carries 25% of the judging score, so we designed a realistic, modular architecture "
        "a student hackathon team can build end-to-end: a lightweight HTML/CSS/JS frontend, authentication & consent preferences, "
        "a Python or Node.js REST API, a relational database, and seven cleanly separated services. Most importantly, anonymous posts, "
        "private reflections, mood logs, and public profiles are technically separated in the database—not just hidden in the UI.\n"
        "MAIN POINT: This is a proposed architecture with a practical, buildable path to an end-to-end prototype.\n"
        "TRANSITION: That technical separation leads directly into our Responsible Design safeguards."
    )
    slides.append((C_BG_LIGHT, s7, n7))

    # ---------------------------------------------------------
    # SLIDE 8 — PRIVACY, SAFETY & RESPONSIBLE DESIGN (10% WEIGHT)
    # ---------------------------------------------------------
    s8 = chrome_header_footer("Responsible Design  •  10% Judging Weight", "Privacy, Safety & Ethics Built Into Every Layer", 8)
    s8 += [
        sp_rect(
            11, 0.6, 1.48, 3.88, 3.92, C_BLUE_SOFT, border_hex=C_BLUE, rounded=True, border_pt=1.5,
            lines=[
                ("Data Privacy & Control", 15, True, C_BLUE),
                ("•  Privacy by default for all mood & reflection entries", 11, False, C_INK),
                ("•  Optional mood check-ins (always skippable)", 11, False, C_INK),
                ("•  Explicit consent-based sharing", 11, False, C_INK),
                ("•  Data minimization (collect only what is needed)", 11, False, C_INK),
                ("•  Secure access controls & user deletion rights", 11, False, C_INK),
            ],
            pad_x=0.18, pad_y=0.16, space_after_pt=8
        ),
        sp_rect(
            12, 4.72, 1.48, 3.88, 3.92, C_LAVENDER_SOFT, border_hex=C_LAVENDER, rounded=True, border_pt=1.5,
            lines=[
                ("Safe & Honest Anonymity", 15, True, C_LAVENDER),
                ("•  Technical identity separation in Anonymous Space", 11, False, C_INK),
                ("•  Anti-bullying pre-filters & community moderation", 11, False, C_INK),
                ("•  1-click reporting & user blocking tools", 11, False, C_INK),
                ("•  Honest limitation: we never promise absolute anonymity due to safety & abuse moderation exceptions", 11, True, C_LAVENDER),
            ],
            pad_x=0.18, pad_y=0.16, space_after_pt=8
        ),
        sp_rect(
            13, 8.84, 1.48, 3.89, 3.92, C_WARN_SOFT, border_hex=C_WARN_BORDER, rounded=True, border_pt=1.5,
            lines=[
                ("Strict Red Lines (Never Violated)", 15, True, C_WARN_TEXT),
                ("•  NO mental-health diagnosis or medical advice", 11, True, C_INK),
                ("•  NO emotional-state leaderboards or rankings", 11, True, C_INK),
                ("•  NO addictive streaks or screen-time traps", 11, True, C_INK),
                ("•  NO AI claims to replace therapists", 11, True, C_INK),
                ("•  Verified human support pathways prioritized", 11, False, C_INK),
            ],
            pad_x=0.18, pad_y=0.16, space_after_pt=8
        ),
        sp_rect(
            14, 0.6, 5.62, 12.13, 1.18, C_WHITE, border_hex=C_GREEN_DARK, rounded=True,
            lines=[
                ("ACCESSIBILITY & HONESTY COMMITMENT", 9, True, C_GREEN_DARK),
                ("Designed for low-bandwidth campus access and screen readability. We never guarantee absolute safety; instead, we combine clear consent, active moderation, human counsellor escalation, and verified support links.", 12, False, C_INK),
            ],
            valign="ctr", pad_x=0.22, pad_y=0.10, space_after_pt=3
        ),
    ]
    n8 = (
        "WHAT TO EXPLAIN: Responsible design is 10% of the score and essential for student trust. "
        "We enforce privacy by default, optional check-ins, data minimization, anti-bullying moderation, and reporting/blocking. "
        "Crucially, we are honest with students: we enforce anonymous separation technically, but never falsely promise absolute "
        "anonymity because safety and severe-harm moderation exceptions exist. And we strictly avoid diagnosis, rankings, and streaks.\n"
        "MAIN POINT: Ethics and safety are structural rules, not afterthoughts.\n"
        "TRANSITION: Finally, let's see how MindSpace creates measurable impact and sustains itself across campuses."
    )
    slides.append((C_BG_LIGHT, s8, n8))

    # ---------------------------------------------------------
    # SLIDE 9 — IMPACT, FEASIBILITY & SUSTAINABILITY (20% + 10%)
    # ---------------------------------------------------------
    s9 = chrome_header_footer("Impact (20%) & Feasibility (10%)", "Measurable Outcomes & Sustainable Campus Rollout Model", 9)
    s9 += [
        # Left: Official Impact Measures
        sp_rect(
            11, 0.6, 1.48, 5.9, 4.15, C_WHITE, border_hex=C_GREEN_DARK, rounded=True, border_pt=1.5,
            lines=[
                ("Official Impact Outcomes (Projected, Not Fabricated)", 14, True, C_GREEN_DARK),
                ("Measured ethically with consent—never optimizing for screen time:", 10.5, False, C_MUTED),
                ("1. Repeat Voluntary Participation", 12, True, C_INK),
                ("Students returning naturally to circles, buddies, and reflections.", 10.5, False, C_MUTED),
                ("2. Supportive Connections Formed", 12, True, C_INK),
                ("Peer replies, shared hobby sessions, and consented buddy matches.", 10.5, False, C_MUTED),
                ("3. Help-Seeking Pathways Accessed", 12, True, C_INK),
                ("Students navigating to verified counsellors or support resources.", 10.5, False, C_MUTED),
                ("4. Student-Reported Sense of Belonging", 12, True, C_INK),
                ("Optional, anonymized periodic campus belonging check-ins.", 10.5, False, C_MUTED),
            ],
            pad_x=0.2, pad_y=0.14, space_after_pt=4
        ),
        # Right: Target Users, Rollout & SaaS Sustainability
        sp_rect(
            12, 6.83, 1.48, 5.9, 4.15, C_BLUE_SOFT, border_hex=C_BLUE, rounded=True, border_pt=1.5,
            lines=[
                ("Target Users, Rollout & Sustainability", 14, True, C_BLUE),
                ("Target Users:", 12, True, C_INK),
                ("College students, student clubs, campus wellness teams & qualified counsellors.", 10.5, False, C_MUTED),
                ("Potential SaaS / Sustainability Model:", 12, True, C_BLUE),
                ("Free for all students; institutional subscriptions for private campus spaces, moderation tools & counsellor coordination.", 10.5, False, C_INK),
                ("Practical Campus Rollout:", 12, True, C_INK),
                ("Phase 1: Single-campus student club & wellness pilot  ->  Phase 2: Verify local counsellors & gather feedback  ->  Phase 3: Multi-campus onboarding.", 10.5, False, C_MUTED),
            ],
            pad_x=0.2, pad_y=0.14, space_after_pt=5
        ),
        # Bottom Honesty Note
        sp_rect(
            13, 0.6, 5.82, 12.13, 0.95, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("DISTINCTION BETWEEN PROJECTED & MEASURED OUTCOMES", 9, True, C_BLUE),
                ("All metrics above represent proposed evaluation criteria to be validated during a real campus pilot—no fabricated user counts, survey numbers, or partnerships are claimed.", 11.5, False, C_INK),
            ],
            valign="ctr", pad_x=0.22, pad_y=0.10, space_after_pt=2
        ),
    ]
    n9 = (
        "WHAT TO EXPLAIN: Our impact framework directly uses the four official outcomes: repeat voluntary participation, "
        "supportive connections formed, help-seeking pathways accessed, and student-reported sense of belonging—all measured "
        "with consent, without vanity screen-time metrics or fabricated numbers. For sustainability, core access stays free for "
        "students while institutions subscribe for dedicated campus spaces, moderation tools, and counsellor coordination.\n"
        "MAIN POINT: Practical to pilot on one campus, sustainable to scale across colleges.\n"
        "TRANSITION: Let's close with the core idea we hope you remember from MindSpace."
    )
    slides.append((C_BG_LIGHT, s9, n9))

    # ---------------------------------------------------------
    # SLIDE 10 — THE CLOSING
    # ---------------------------------------------------------
    s10 = [
        sp_rect(2, 0, 0, 0.16, 7.5, C_GREEN, rounded=False, pad_x=0, pad_y=0),
        sp_rect(3, 13.173, 0, 0.16, 7.5, C_BLUE, rounded=False, pad_x=0, pad_y=0),
        # Subtle visual halo behind center
        sp_circle(4, 4.92, 0.65, 3.5, "0E437D", border_hex="215B99", lines=[("", 10, False, C_WHITE)], border_pt=1.5),
        sp_rect(
            5, 4.75, 0.92, 3.83, 0.36, "165B43", border_hex=C_GREEN, rounded=True,
            lines=[("PS 05  •  NERDS ROOM HACKATHON", 10, True, "DFF4D1")],
            align="ctr", valign="ctr", pad_x=0.1, pad_y=0.02, space_after_pt=0, radius_val=14000
        ),
        sp_text(
            6, 1.0, 1.55, 11.33, 1.05,
            [("MindSpace — Your Quiet Corner on Campus.", 38, True, C_WHITE)], align="ctr", space_after_pt=0
        ),
        sp_text(
            7, 1.5, 2.75, 10.33, 1.05,
            [(
                "“Because every student deserves a place to belong, a space to express, and support when they need it.”",
                22, True, C_GREEN
            )], align="ctr", space_after_pt=0
        ),
        # 3 Clean Value Pills
        sp_rect(
            8, 1.5, 4.35, 3.15, 1.15, "0E437D", border_hex="2E6FB5", rounded=True,
            lines=[("Connect Openly", 15, True, C_WHITE), ("Campus circles & shared hobbies", 11, False, "CFE2F7")],
            align="ctr", valign="ctr", pad_x=0.14, pad_y=0.10, space_after_pt=4
        ),
        sp_rect(
            9, 5.09, 4.35, 3.15, 1.15, "0E437D", border_hex=C_GREEN, rounded=True,
            lines=[("Express Safely", 15, True, C_GREEN), ("Private journal & anonymous space", 11, False, "CFE2F7")],
            align="ctr", valign="ctr", pad_x=0.14, pad_y=0.10, space_after_pt=4
        ),
        sp_rect(
            10, 8.68, 4.35, 3.15, 1.15, "0E437D", border_hex="A599E9", rounded=True,
            lines=[("Access Support", 15, True, "DFDAFA"), ("Verified counsellors, zero pressure", 11, False, "CFE2F7")],
            align="ctr", valign="ctr", pad_x=0.14, pad_y=0.10, space_after_pt=4
        ),
        sp_text(
            11, 1.2, 6.1, 10.93, 0.5,
            [(
                "Students do not need another platform demanding their attention. They need a positive, trusted space that gives them a genuine reason to return.",
                13, False, "DCE8F7"
            )], align="ctr", space_after_pt=0
        ),
        sp_text(
            12, 1.2, 6.85, 10.93, 0.3,
            [("Thank You  •  Ready for Questions & Prototype Walkthrough", 11, True, C_GREEN)],
            align="ctr", space_after_pt=0
        ),
    ]
    n10 = (
        "CLOSING PITCH: Students do not need another platform demanding their attention with streaks or noisy feeds. "
        "They need a positive, trusted space that gives them a genuine reason to return—MindSpace: Your Quiet Corner on Campus. "
        "Because every student deserves a place to belong, a space to express, and support when they need it. Thank you, and we welcome your questions!"
    )
    slides.append((C_BLUE_DARK, s10, n10))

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
    paras = []
    for line in notes_text.split("\n"):
        paras.append(
            f'<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>{escape(line)}</a:t></a:r></a:p>'
        )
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
        f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{"".join(paras)}</p:txBody></p:sp>'
        '</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        '</p:notes>'
    )


def write_pptx(out_path: str) -> None:
    slides = build_deck_content()
    n = len(slides)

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
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="MindSpace">'
        '<a:themeElements>'
        '<a:clrScheme name="MindSpace">'
        '<a:dk1><a:srgbClr val="142438"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="0B4B8C"/></a:dk2><a:lt2><a:srgbClr val="F4F7FA"/></a:lt2>'
        '<a:accent1><a:srgbClr val="0B4B8C"/></a:accent1><a:accent2><a:srgbClr val="6BBF3B"/></a:accent2>'
        '<a:accent3><a:srgbClr val="6457A6"/></a:accent3><a:accent4><a:srgbClr val="4E9626"/></a:accent4>'
        '<a:accent5><a:srgbClr val="8C5608"/></a:accent5><a:accent6><a:srgbClr val="4B5E75"/></a:accent6>'
        '<a:hlink><a:srgbClr val="0B4B8C"/></a:hlink><a:folHlink><a:srgbClr val="6457A6"/></a:folHlink>'
        '</a:clrScheme>'
        '<a:fontScheme name="MindSpace"><a:majorFont><a:latin typeface="Calibri"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>'
        '<a:fmtScheme name="MindSpace"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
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

        for i, (bg, shapes, notes) in enumerate(slides, start=1):
            zf.writestr(f"ppt/slides/slide{i}.xml", _slide_xml(bg, shapes))
            zf.writestr(
                f"ppt/slides/_rels/slide{i}.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{i}.xml"/>'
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
    """Write a crisp 16:9 HTML slide deck matching the PPTX for PDF export."""
    html = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>MindSpace — PS 05 Pitch Deck</title>
<style>
  @page { size: 13.333in 7.5in; margin: 0; }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: -apple-system, BlinkMacSystemFont, "Inter", "Segoe UI", Roboto, sans-serif;
    color: #142438;
    background: #d8e1ea;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }
  .slide {
    width: 13.333in;
    height: 7.5in;
    position: relative;
    overflow: hidden;
    page-break-after: always;
    background: #F4F7FA;
    padding: 0.30in 0.6in 0.45in 0.6in;
    display: flex;
    flex-direction: column;
  }
  .slide:last-child { page-break-after: auto; }
  .topbar {
    position: absolute; top: 0; left: 0; right: 0; height: 0.08in;
    background: linear-gradient(90deg, #0B4B8C 0%, #0B4B8C 79.5%, #6BBF3B 79.5%, #6BBF3B 100%);
  }
  .hdr { display: flex; justify-content: space-between; align-items: center; margin-top: 0.05in; }
  .kicker {
    display: inline-block; padding: 0.05in 0.16in; border-radius: 999px;
    background: #EBF3FC; border: 1px solid #C7DCF4; color: #0B4B8C;
    font-size: 9pt; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase;
  }
  .brand-mini { font-size: 10pt; font-weight: 700; color: #0B4B8C; }
  h1.title { font-size: 24pt; font-weight: 800; color: #142438; margin: 0.10in 0 0.08in 0; }
  .divider { height: 1.5px; background: #D9E2EC; margin-bottom: 0.18in; }
  .content { flex: 1; display: flex; flex-direction: column; }
  .ftr {
    border-top: 1px solid #D9E2EC; padding-top: 0.07in; margin-top: auto;
    display: flex; justify-content: space-between; font-size: 9pt; color: #4B5E75;
  }
  .ftr strong { color: #0B4B8C; }

  /* Cover & Closing dark theme */
  .dark-slide { background: #073262; color: #fff; padding: 0; }
  .cover-wrap { display: flex; width: 100%; height: 100%; }
  .cover-left { width: 61.5%; padding: 0.72in 0.6in 0.55in 0.75in; border-left: 0.16in solid #6BBF3B; display: flex; flex-direction: column; }
  .cover-right { width: 38.5%; background: #0A3C72; padding: 0.65in 0.45in; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 0.25in; }
  .pill-blue { display: inline-block; align-self: flex-start; padding: 0.07in 0.18in; border-radius: 999px; background: #124F91; border: 1px solid #2E6FB5; font-size: 9.5pt; font-weight: 700; letter-spacing: 0.05em; margin-bottom: 0.12in; }
  .pill-green { display: inline-block; align-self: flex-start; padding: 0.06in 0.16in; border-radius: 999px; background: #165B43; border: 1.5px solid #6BBF3B; color: #DFF4D1; font-size: 9pt; font-weight: 700; letter-spacing: 0.04em; margin-bottom: 0.35in; }
  .hero-name { font-size: 52pt; font-weight: 800; line-height: 1.05; margin-bottom: 0.14in; }
  .hero-tag { font-size: 24pt; font-weight: 700; color: #6BBF3B; margin-bottom: 0.12in; }
  .hero-sub { font-size: 16pt; color: #DCE8F7; margin-bottom: 0.38in; }
  .phil-box { background: #0E437D; border: 1px solid #2C69AA; border-radius: 14px; padding: 0.18in 0.22in; }
  .phil-lbl { font-size: 9pt; font-weight: 800; color: #6BBF3B; letter-spacing: 0.08em; margin-bottom: 0.06in; }
  .phil-txt { font-size: 13pt; line-height: 1.4; color: #fff; }
  .orbit-outer { width: 3.1in; height: 3.1in; border-radius: 50%; background: #114D8C; border: 1.5px solid #2D6BB0; display: flex; align-items: center; justify-content: center; }
  .orbit-mid { width: 2.3in; height: 2.3in; border-radius: 50%; background: #175B9E; border: 2px solid #6BBF3B; display: flex; align-items: center; justify-content: center; }
  .orbit-core { width: 1.48in; height: 1.48in; border-radius: 50%; background: #fff; border: 2.5px solid #6BBF3B; display: flex; flex-direction: column; align-items: center; justify-content: center; text-align: center; }
  .orbit-core b { color: #0B4B8C; font-size: 14pt; }
  .orbit-core span { color: #4E9626; font-size: 13pt; font-weight: 700; }
  .mini-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 0.16in; width: 100%; }
  .mini-pill { background: #124F91; border: 1px solid #3878BC; border-radius: 12px; padding: 0.12in; text-align: center; }
  .mini-pill b { display: block; font-size: 11.5pt; margin-bottom: 2px; }
  .mini-pill span { font-size: 9.5pt; color: #CFE2F7; }

  .card { background: #fff; border: 1px solid #D9E2EC; border-radius: 14px; padding: 0.18in 0.22in; }
  .grid-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 0.22in; }
  .grid-3 { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 0.22in; }
  .grid-5 { display: grid; grid-template-columns: repeat(5, 1fr); gap: 0.16in; }
  .banner { border-radius: 12px; padding: 0.14in 0.22in; margin-top: 0.18in; }
  .b-label { font-size: 9pt; font-weight: 800; letter-spacing: 0.06em; margin-bottom: 3px; text-transform: uppercase; }
  .muted { color: #4B5E75; }
  .blue-t { color: #0B4B8C; }
  .green-t { color: #4E9626; }
  .lav-t { color: #6457A6; }
  .warn-t { color: #8C5608; }
</style>
</head>
<body>

<!-- SLIDE 1 -->
<section class="slide dark-slide">
  <div class="cover-wrap">
    <div class="cover-left">
      <div class="pill-blue">NERDS ROOM • IMPACT-DRIVEN HACKATHON</div>
      <div class="pill-green">PS 05 — STUDENTS · EMOTIONAL WELL-BEING</div>
      <div class="hero-name">MindSpace</div>
      <div class="hero-tag">Your Quiet Corner on Campus.</div>
      <div class="hero-sub">A Student Community That Supports Everyday Well-Being</div>
      <div class="phil-box">
        <div class="phil-lbl">OUR PHILOSOPHY</div>
        <div class="phil-txt">A student should have a place to connect openly, express themselves privately, and seek support without pressure or judgement.</div>
      </div>
      <div style="margin-top:auto; font-size:10pt; color:#A6C3E4;">Proposed Student-First Wellness Ecosystem • Built for Real-World Campus Impact</div>
    </div>
    <div class="cover-right">
      <div class="orbit-outer"><div class="orbit-mid"><div class="orbit-core"><b>Quiet</b><span>Corner</span></div></div></div>
      <div class="mini-grid">
        <div class="mini-pill"><b>Belonging</b><span>Peer Circles</span></div>
        <div class="mini-pill" style="border-color:#6BBF3B;"><b style="color:#6BBF3B;">Privacy</b><span>Anonymous & Private</span></div>
        <div class="mini-pill" style="border-color:#A599E9;"><b style="color:#DFDAFA;">Reflection</b><span>Self-Understanding</span></div>
        <div class="mini-pill"><b>Support</b><span>Verified Counsellors</span></div>
      </div>
    </div>
  </div>
</section>

<!-- SLIDE 2 -->
<section class="slide">
  <div class="topbar"></div>
  <div class="hdr"><span class="kicker">Problem Understanding • 20% Judging Weight</span><span class="brand-mini">MindSpace • PS 05</span></div>
  <h1 class="title">Understanding the Problem Beyond Examination Stress</h1>
  <div class="divider"></div>
  <div class="content">
    <div style="display:grid; grid-template-columns: 1.58fr 1fr; gap:0.24in; flex:1;">
      <div class="card">
        <div style="font-size:15pt; font-weight:800; color:#0B4B8C; margin-bottom:0.14in;">Everyday Pressures Shaping Student Well-Being</div>
        <div class="grid-2" style="gap:0.14in;">
          <div class="card" style="background:#EBF3FC; border-color:#C7DCF4; padding:0.12in 0.14in;">
            <div style="font-size:12pt; font-weight:700; margin-bottom:3px;">Loneliness &amp; Isolation</div>
            <div class="muted" style="font-size:10pt;">Feeling disconnected even inside crowded lecture halls &amp; hostels.</div>
          </div>
          <div class="card" style="background:#EFEBFB; border-color:#D5CCF2; padding:0.12in 0.14in;">
            <div style="font-size:12pt; font-weight:700; margin-bottom:3px;">Identity &amp; Confidence</div>
            <div class="muted" style="font-size:10pt;">Self-doubt, fitting in, and fear of peer judgement.</div>
          </div>
          <div class="card" style="background:#FFF7EA; border-color:#F2D399; padding:0.12in 0.14in;">
            <div style="font-size:12pt; font-weight:700; margin-bottom:3px;">Financial Pressure</div>
            <div class="muted" style="font-size:10pt;">Carrying worries about fees, family sacrifice, and living costs.</div>
          </div>
          <div class="card" style="background:#EBF3FC; border-color:#C7DCF4; padding:0.12in 0.14in;">
            <div style="font-size:12pt; font-weight:700; margin-bottom:3px;">Relationships</div>
            <div class="muted" style="font-size:10pt;">Navigating friendships, family expectations, and conflicts.</div>
          </div>
          <div class="card" style="background:#EFEBFB; border-color:#D5CCF2; padding:0.12in 0.14in;">
            <div style="font-size:12pt; font-weight:700; margin-bottom:3px;">Career Uncertainty</div>
            <div class="muted" style="font-size:10pt;">Constant anxiety over skills, internships, and future paths.</div>
          </div>
          <div class="card" style="background:#EFF8E8; border-color:#CBE8B8; padding:0.12in 0.14in;">
            <div style="font-size:12pt; font-weight:700; margin-bottom:3px;">The Need to Belong</div>
            <div class="muted" style="font-size:10pt;">Wanting trusted community without forced social performance.</div>
          </div>
        </div>
      </div>
      <div class="card" style="border:1.5px solid #0B4B8C; display:flex; flex-direction:column; justify-content:space-between;">
        <div style="font-size:15pt; font-weight:800; color:#0B4B8C;">Why Isolated Tools Fall Short</div>
        <div><div style="font-size:12pt; font-weight:700;">Crisis-Only Usage</div><div class="muted" style="font-size:10pt;">Apps focused only on emergencies feel heavy and get ignored during normal college weeks.</div></div>
        <div><div style="font-size:12pt; font-weight:700;">Isolated Mood Logs &amp; Reminders</div><div class="muted" style="font-size:10pt;">Recording a mood or one-off meditation task without next steps leaves students alone with their feelings.</div></div>
        <div><div style="font-size:12pt; font-weight:700;">No Safe Middle Ground</div><div class="muted" style="font-size:10pt;">Shy or introverted students hesitate to post struggles under real names—yet need real belonging.</div></div>
      </div>
    </div>
    <div class="banner" style="background:#EBF3FC; border:1px solid #0B4B8C;">
      <div class="b-label blue-t">Core Insight from the Problem Statement</div>
      <div style="font-size:12.5pt; font-weight:700;">Students need a positive, trusted digital space they have a genuine reason to return to throughout ordinary life—not addictive streaks or forced disclosure.</div>
    </div>
  </div>
  <div class="ftr"><span>MindSpace — Your Quiet Corner on Campus. | NERDS ROOM Impact-Driven Hackathon</span><strong>Slide 2 / 10</strong></div>
</section>

<!-- SLIDE 3 -->
<section class="slide">
  <div class="topbar"></div>
  <div class="hdr"><span class="kicker">The Gap &amp; Opportunity</span><span class="brand-mini">MindSpace • PS 05</span></div>
  <h1 class="title">Balancing Belonging, Privacy &amp; Support in One Campus Space</h1>
  <div class="divider"></div>
  <div class="content">
    <div class="card" style="padding:0.12in 0.22in; margin-bottom:0.20in;">
      <strong style="font-size:12.5pt;">The Design Gap: Students need meaningful social connection AND protected ways to express personal struggles—without forcing one mode on everyone.</strong>
    </div>
    <div class="grid-2" style="flex:1; gap:0.22in;">
      <div class="card" style="border:1.5px solid #C7DCF4; border-left:0.1in solid #0B4B8C; display:flex; flex-direction:column; justify-content:space-between;">
        <div><div style="font-size:15pt; font-weight:800; color:#0B4B8C;">1. Public Campus Interaction</div><div class="muted" style="font-size:10pt; font-weight:700;">Open Profile • Everyday Connection</div></div>
        <div style="font-size:11.5pt;">Join clubs, ask academic questions, share small wins, and find classmates for events and hobbies.</div>
        <div class="blue-t" style="font-size:11pt; font-weight:700;">Outcome: Builds visible campus belonging.</div>
      </div>
      <div class="card" style="border:1.5px solid #CBE8B8; border-left:0.1in solid #4E9626; display:flex; flex-direction:column; justify-content:space-between;">
        <div><div style="font-size:15pt; font-weight:800; color:#4E9626;">2. Private Personal Reflection</div><div class="muted" style="font-size:10pt; font-weight:700;">Private by Default • Self-Understanding</div></div>
        <div style="font-size:11.5pt;">Write diary notes, answer optional guided prompts, and view personal growth patterns over weeks.</div>
        <div class="green-t" style="font-size:11pt; font-weight:700;">Outcome: Supports quiet self-awareness.</div>
      </div>
      <div class="card" style="border:1.5px solid #D5CCF2; border-left:0.1in solid #6457A6; display:flex; flex-direction:column; justify-content:space-between;">
        <div><div style="font-size:15pt; font-weight:800; color:#6457A6;">3. Anonymous Peer Expression</div><div class="muted" style="font-size:10pt; font-weight:700;">Separate Environment • Introvert-Friendly</div></div>
        <div style="font-size:11.5pt;">Express academic pressure, loneliness, or overthinking without displaying real names, photos, or student IDs.</div>
        <div class="lav-t" style="font-size:11pt; font-weight:700;">Outcome: Lowers fear of social judgement.</div>
      </div>
      <div class="card" style="border:1.5px solid #F2D399; border-left:0.1in solid #8C5608; display:flex; flex-direction:column; justify-content:space-between;">
        <div><div style="font-size:15pt; font-weight:800; color:#8C5608;">4. Access to Human Support</div><div class="muted" style="font-size:10pt; font-weight:700;">Verified Pathways • No AI Replacement</div></div>
        <div style="font-size:11.5pt;">Move smoothly from everyday peer support to verified campus counsellors and location-appropriate urgent help.</div>
        <div class="warn-t" style="font-size:11pt; font-weight:700;">Outcome: Ensures real care when needed.</div>
      </div>
    </div>
  </div>
  <div class="ftr"><span>MindSpace — Your Quiet Corner on Campus. | NERDS ROOM Impact-Driven Hackathon</span><strong>Slide 3 / 10</strong></div>
</section>

<!-- SLIDE 4 -->
<section class="slide">
  <div class="topbar"></div>
  <div class="hdr"><span class="kicker">Our Solution</span><span class="brand-mini">MindSpace • PS 05</span></div>
  <h1 class="title">Introducing MindSpace: A Unified Student Well-Being Ecosystem</h1>
  <div class="divider"></div>
  <div class="content" style="justify-content:center;">
    <div style="display:grid; grid-template-columns: 1fr 0.72in 3.1in 0.72in 1fr; align-items:center; gap:0.08in;">
      <div style="display:flex; flex-direction:column; gap:0.45in;">
        <div class="card" style="background:#EBF3FC; border:1.5px solid #0B4B8C;">
          <div style="font-size:16pt; font-weight:800; color:#0B4B8C;">1. Belonging</div>
          <div style="font-size:11pt; font-weight:700; margin:4px 0;">Campus Community &amp; Interest Circles</div>
          <div class="muted" style="font-size:11pt;">Everyday topics—coding, music, sports, hobbies, and 1st-year adjustment—give students reasons to return.</div>
        </div>
        <div class="card" style="background:#EFF8E8; border:1.5px solid #4E9626;">
          <div style="font-size:16pt; font-weight:800; color:#4E9626;">3. Self-Understanding</div>
          <div style="font-size:11pt; font-weight:700; margin:4px 0;">Mood Check-In &amp; Private Reflection</div>
          <div class="muted" style="font-size:11pt;">Optional check-ins gently tailor the dashboard; private notes &amp; weekly timelines reveal personal growth.</div>
        </div>
      </div>
      <div style="display:flex; flex-direction:column; gap:2.2in; align-items:center; font-size:24pt; color:#0B4B8C; font-weight:800;">
        <span>&rarr;</span><span style="color:#4E9626;">&rarr;</span>
      </div>
      <div style="width:3.05in; height:3.05in; border-radius:50%; background:#073262; border:3px solid #6BBF3B; display:flex; flex-direction:column; align-items:center; justify-content:center; text-align:center; padding:0.2in; margin:auto;">
        <div style="font-size:24pt; font-weight:800; color:#fff;">MindSpace</div>
        <div style="font-size:12pt; font-weight:700; color:#6BBF3B; margin:6px 0;">Your Quiet Corner<br/>on Campus</div>
        <div style="font-size:10pt; color:#CFE2F7;">Student-First Ecosystem</div>
      </div>
      <div style="display:flex; flex-direction:column; gap:2.2in; align-items:center; font-size:24pt; color:#6457A6; font-weight:800;">
        <span>&larr;</span><span style="color:#8C5608;">&larr;</span>
      </div>
      <div style="display:flex; flex-direction:column; gap:0.45in;">
        <div class="card" style="background:#EFEBFB; border:1.5px solid #6457A6;">
          <div style="font-size:16pt; font-weight:800; color:#6457A6;">2. Meaningful Interaction</div>
          <div style="font-size:11pt; font-weight:700; margin:4px 0;">Anonymous Space &amp; Find a Buddy</div>
          <div class="muted" style="font-size:11pt;">Open buddy discovery for library study or walks, plus a protected anonymous space for honest peer support.</div>
        </div>
        <div class="card" style="background:#FFF7EA; border:1.5px solid #F2D399;">
          <div style="font-size:16pt; font-weight:800; color:#8C5608;">4. Access to Support</div>
          <div style="font-size:11pt; font-weight:700; margin:4px 0;">Verified Counsellors &amp; Resources</div>
          <div class="muted" style="font-size:11pt;">Clear pathways to verified campus counsellors, appointment requests, and appropriate urgent help.</div>
        </div>
      </div>
    </div>
  </div>
  <div class="ftr"><span>MindSpace — Your Quiet Corner on Campus. | NERDS ROOM Impact-Driven Hackathon</span><strong>Slide 4 / 10</strong></div>
</section>

<!-- SLIDE 5 -->
<section class="slide">
  <div class="topbar"></div>
  <div class="hdr"><span class="kicker">The Core Experience</span><span class="brand-mini">MindSpace • PS 05</span></div>
  <h1 class="title">Seven Connected Features (Highlighting Mood Guidance &amp; Anonymous Space)</h1>
  <div class="divider"></div>
  <div class="content">
    <div class="grid-2" style="gap:0.24in; margin-bottom:0.20in;">
      <div class="card" style="background:#EBF3FC; border:2px solid #0B4B8C;">
        <div class="b-label blue-t">Key Differentiator • Feature 1</div>
        <div style="font-size:15pt; font-weight:800; margin-bottom:6px;">Mood Check-In &amp; Personalized Dashboard</div>
        <div style="font-size:10.5pt; margin-bottom:6px;">Optional prompt: <em>&ldquo;How are you feeling today?&rdquo;</em> (Happy, Good, Just okay, Sad, Anxious, Stressed, Lonely, Overwhelmed, Excited, or Prefer not to say).</div>
        <div class="muted" style="font-size:10pt; margin-bottom:3px;">&bull; Stressed &rarr; breathing exercise, private reflection, supportive peers</div>
        <div class="muted" style="font-size:10pt; margin-bottom:6px;">&bull; Lonely &rarr; welcoming interest circles, buddy discovery, events</div>
        <div class="blue-t" style="font-size:10pt; font-weight:700;">Supportive &amp; non-diagnostic; private by default with deletion control.</div>
      </div>
      <div class="card" style="background:#EFEBFB; border:2px solid #6457A6;">
        <div class="b-label lav-t">Key Differentiator • Feature 3</div>
        <div style="font-size:15pt; font-weight:800; margin-bottom:6px;">Dedicated Anonymous Space</div>
        <div style="font-size:10.5pt; margin-bottom:6px;">Built for introverts &amp; students uncomfortable with public disclosure—no real names, profile photos, or student IDs shown to peers.</div>
        <div class="muted" style="font-size:10pt; margin-bottom:3px;">&bull; Topic rooms for academic pressure, loneliness, overthinking &amp; friendships</div>
        <div class="muted" style="font-size:10pt; margin-bottom:6px;">&bull; Mutual-consent anonymous 1-on-1 chats + supportive peer replies</div>
        <div class="lav-t" style="font-size:10pt; font-weight:700;">Privacy technically enforced, with honest moderation &amp; safety exceptions.</div>
      </div>
    </div>
    <div class="grid-5" style="flex:1;">
      <div class="card" style="border-top:5px solid #0B4B8C;"><div class="blue-t" style="font-size:12pt; font-weight:800; margin-bottom:8px;">2. Campus Community</div><div class="muted" style="font-size:10pt;">Normal student profiles to share experiences, ask academic questions, celebrate wins &amp; join campus events.</div></div>
      <div class="card" style="border-top:5px solid #4E9626;"><div class="green-t" style="font-size:12pt; font-weight:800; margin-bottom:8px;">4. Private Reflection</div><div class="muted" style="font-size:10pt;">Private diary, optional guided prompts, weekly growth timelines &amp; optional non-diagnostic AI thought helper.</div></div>
      <div class="card" style="border-top:5px solid #0B4B8C;"><div class="blue-t" style="font-size:12pt; font-weight:800; margin-bottom:8px;">5. Interest Circles</div><div class="muted" style="font-size:10pt;">Student-led spaces for Coding, Gaming, Music, Sports, Photography, Books, Startups &amp; College Adjustment.</div></div>
      <div class="card" style="border-top:5px solid #4E9626;"><div class="green-t" style="font-size:12pt; font-weight:800; margin-bottom:8px;">6. Find a Buddy</div><div class="muted" style="font-size:10pt;">Discover peers for library study, coding sessions, campus walks, events, group learning &amp; shared hobbies.</div></div>
      <div class="card" style="border-top:5px solid #8C5608;"><div class="warn-t" style="font-size:12pt; font-weight:800; margin-bottom:8px;">7. Support &amp; Counselling</div><div class="muted" style="font-size:10pt;">Pathways to verified campus counsellors, booking requests &amp; urgent help (clearly separated from placeholders).</div></div>
    </div>
  </div>
  <div class="ftr"><span>MindSpace — Your Quiet Corner on Campus. | NERDS ROOM Impact-Driven Hackathon</span><strong>Slide 5 / 10</strong></div>
</section>

<!-- SLIDE 6 -->
<section class="slide">
  <div class="topbar"></div>
  <div class="hdr"><span class="kicker">How It Works • User Journey</span><span class="brand-mini">MindSpace • PS 05</span></div>
  <h1 class="title">Step-by-Step Student Journey (Always Optional, Never Forced)</h1>
  <div class="divider"></div>
  <div class="content">
    <div style="display:grid; grid-template-columns: 1fr 0.3in 1fr 0.3in 1fr; gap:0.14in; align-items:center;">
      <div class="card" style="background:#EBF3FC; border:1.5px solid #0B4B8C; min-height:1.75in;">
        <div class="b-label blue-t">Step 1</div>
        <div style="font-size:14pt; font-weight:800; margin:4px 0;">Open MindSpace</div>
        <div class="muted" style="font-size:11pt;">Student enters verified campus space with transparent privacy choices.</div>
      </div>
      <div style="text-align:center; font-size:20pt; font-weight:800; color:#0B4B8C;">&rarr;</div>
      <div class="card" style="background:#EFF8E8; border:1.5px solid #4E9626; min-height:1.75in;">
        <div class="b-label green-t">Step 2</div>
        <div style="font-size:14pt; font-weight:800; margin:4px 0;">Optional Mood Check-In</div>
        <div class="muted" style="font-size:11pt;">Answers &lsquo;How are you feeling today?&rsquo; (10 options) OR clicks &lsquo;Prefer not to say&rsquo; / Skip.</div>
      </div>
      <div style="text-align:center; font-size:20pt; font-weight:800; color:#4E9626;">&rarr;</div>
      <div class="card" style="background:#EBF3FC; border:1.5px solid #0B4B8C; min-height:1.75in;">
        <div class="b-label blue-t">Step 3</div>
        <div style="font-size:14pt; font-weight:800; margin:4px 0;">Personalized Dashboard</div>
        <div class="muted" style="font-size:11pt;">Sees gentle, non-diagnostic activity suggestions matched to current mood or interests.</div>
      </div>
    </div>
    <div style="text-align:right; padding-right:1.7in; font-size:20pt; font-weight:800; color:#0B4B8C; margin:0.05in 0;">&darr;</div>
    <div style="display:grid; grid-template-columns: 1fr 0.3in 1fr 0.3in 1fr; gap:0.14in; align-items:center;">
      <div class="card" style="background:#EFEBFB; border:1.5px solid #6457A6; min-height:1.75in;">
        <div class="b-label lav-t">Step 4</div>
        <div style="font-size:14pt; font-weight:800; margin:4px 0;">Choose Comfort Level</div>
        <div class="muted" style="font-size:11pt;">Picks open Campus Community, Anonymous Space, or 100% Private Reflection.</div>
      </div>
      <div style="text-align:center; font-size:20pt; font-weight:800; color:#6457A6;">&rarr;</div>
      <div class="card" style="background:#EFF8E8; border:1.5px solid #4E9626; min-height:1.75in;">
        <div class="b-label green-t">Step 5</div>
        <div style="font-size:14pt; font-weight:800; margin:4px 0;">Connect or Express</div>
        <div class="muted" style="font-size:11pt;">Joins an Interest Circle, matches a Study/Walk Buddy, or shares anonymously.</div>
      </div>
      <div style="text-align:center; font-size:20pt; font-weight:800; color:#4E9626;">&rarr;</div>
      <div class="card" style="background:#FFF7EA; border:1.5px solid #F2D399; min-height:1.75in;">
        <div class="b-label warn-t">Step 6</div>
        <div style="font-size:14pt; font-weight:800; margin:4px 0;">Ongoing Growth &amp; Care</div>
        <div class="muted" style="font-size:11pt;">Revisits weekly reflections, campus projects, or 1-click verified counsellor pathways.</div>
      </div>
    </div>
    <div class="banner" style="background:#fff; border:1.5px solid #0B4B8C; margin-top:0.22in;">
      <div class="b-label blue-t">Autonomy Guarantee</div>
      <div style="font-size:12pt; font-weight:700;">Students can skip check-ins anytime, switch between open and anonymous participation, and edit or delete their private mood and reflection entries.</div>
    </div>
  </div>
  <div class="ftr"><span>MindSpace — Your Quiet Corner on Campus. | NERDS ROOM Impact-Driven Hackathon</span><strong>Slide 6 / 10</strong></div>
</section>

<!-- SLIDE 7 -->
<section class="slide">
  <div class="topbar"></div>
  <div class="hdr"><span class="kicker">Working Software (25%) &amp; Architecture</span><span class="brand-mini">MindSpace • PS 05</span></div>
  <h1 class="title">Proposed System Architecture &amp; Practical Hackathon Prototype Stack</h1>
  <div class="divider"></div>
  <div class="content">
    <div style="display:grid; grid-template-columns: 1fr 0.25in 1fr 0.25in 1fr 0.25in 1fr 0.25in 1fr; align-items:center; gap:0.06in; margin-bottom:0.20in;">
      <div class="card" style="background:#EBF3FC; border:1.2px solid #0B4B8C; min-height:1.22in; padding:0.12in;"><div class="blue-t" style="font-size:11.5pt; font-weight:800; margin-bottom:4px;">1. Student Interface</div><div style="font-size:10pt;">Accessible, responsive web UI (low-bandwidth friendly)</div></div>
      <div style="text-align:center; font-weight:800; color:#0B4B8C;">&rarr;</div>
      <div class="card" style="border:1.2px solid #0B4B8C; min-height:1.22in; padding:0.12in;"><div class="blue-t" style="font-size:11.5pt; font-weight:800; margin-bottom:4px;">2. Auth &amp; Preferences</div><div style="font-size:10pt;">Campus verification, consent flags &amp; role access control</div></div>
      <div style="text-align:center; font-weight:800; color:#0B4B8C;">&rarr;</div>
      <div class="card" style="background:#EFF8E8; border:1.2px solid #4E9626; min-height:1.22in; padding:0.12in;"><div class="green-t" style="font-size:11.5pt; font-weight:800; margin-bottom:4px;">3. Backend &amp; APIs</div><div style="font-size:10pt;">Proposed: Python (FastAPI/Stdlib) or Node.js REST APIs</div></div>
      <div style="text-align:center; font-weight:800; color:#4E9626;">&rarr;</div>
      <div class="card" style="border:1.2px solid #6457A6; min-height:1.22in; padding:0.12in;"><div class="lav-t" style="font-size:11.5pt; font-weight:800; margin-bottom:4px;">4. Database</div><div style="font-size:10pt;">Proposed: PostgreSQL / SQLite with isolated privacy schemas</div></div>
      <div style="text-align:center; font-weight:800; color:#6457A6;">&rarr;</div>
      <div class="card" style="background:#EFEBFB; border:1.2px solid #6457A6; min-height:1.22in; padding:0.12in;"><div class="lav-t" style="font-size:11.5pt; font-weight:800; margin-bottom:4px;">5. Feature Services</div><div style="font-size:10pt;">7 modular services powering the core journey</div></div>
    </div>
    <div class="grid-2" style="gap:0.24in; flex:1;">
      <div class="card">
        <div class="blue-t" style="font-size:14pt; font-weight:800; margin-bottom:8px;">Modular Feature Services (Proposed)</div>
        <div style="font-size:10.5pt; line-height:1.5;">
          &bull; Campus Community Service (circles, posts, events, replies)<br/>
          &bull; Anonymous Communication Service (alias tokens, mutual-consent 1:1)<br/>
          &bull; Mood Recommendation Engine (rule-based supportive routing)<br/>
          &bull; Private Reflection Service (user-owned diary + optional AI helper)<br/>
          &bull; Events &amp; Buddy Discovery Service (shared-interest matching)<br/>
          &bull; Support Resources Service (verified vs. placeholder directory)<br/>
          &bull; Moderation &amp; Reporting Service (anti-bullying filter &amp; escalations)
        </div>
      </div>
      <div class="card" style="background:#EBF3FC; border-color:#0B4B8C;">
        <div class="blue-t" style="font-size:14pt; font-weight:800; margin-bottom:8px;">Technical Privacy Separation (By Design)</div>
        <div style="font-size:10.5pt; margin-bottom:8px;"><strong>Public Profile Data:</strong><br/><span class="muted">Campus name/nickname, interest circles &amp; club participation.</span></div>
        <div style="font-size:10.5pt; margin-bottom:8px;"><strong class="lav-t">Anonymous Participation:</strong><br/><span class="muted">Stored in a separate table/store without displaying student IDs or real profiles.</span></div>
        <div style="font-size:10.5pt;"><strong class="green-t">Private Reflections &amp; Mood Logs:</strong><br/><span class="muted">Private by default, user-scoped access control &amp; user-triggered deletion.</span></div>
      </div>
    </div>
    <div class="banner" style="background:#EFF8E8; border:1px solid #4E9626; margin-top:0.16in;">
      <div class="b-label green-t">Path to Working End-to-End Prototype (25% Judging Weight)</div>
      <div style="font-size:11.5pt; font-weight:700;">Core prototype scope: Responsive HTML/CSS/JS frontend + Python REST API + SQLite DB demonstrating live mood check-in, dashboard adaptation, campus circles, anonymous posting &amp; support access.</div>
    </div>
  </div>
  <div class="ftr"><span>MindSpace — Your Quiet Corner on Campus. | NERDS ROOM Impact-Driven Hackathon</span><strong>Slide 7 / 10</strong></div>
</section>

<!-- SLIDE 8 -->
<section class="slide">
  <div class="topbar"></div>
  <div class="hdr"><span class="kicker">Responsible Design • 10% Judging Weight</span><span class="brand-mini">MindSpace • PS 05</span></div>
  <h1 class="title">Privacy, Safety &amp; Ethics Built Into Every Layer</h1>
  <div class="divider"></div>
  <div class="content">
    <div class="grid-3" style="flex:1; gap:0.22in;">
      <div class="card" style="background:#EBF3FC; border:1.5px solid #0B4B8C; display:flex; flex-direction:column; gap:0.16in;">
        <div class="blue-t" style="font-size:15pt; font-weight:800;">Data Privacy &amp; Control</div>
        <div style="font-size:11pt; line-height:1.55;">
          &bull; Privacy by default for all mood &amp; reflection entries<br/><br/>
          &bull; Optional mood check-ins (always skippable)<br/><br/>
          &bull; Explicit consent-based sharing<br/><br/>
          &bull; Data minimization (collect only what is needed)<br/><br/>
          &bull; Secure access controls &amp; user deletion rights
        </div>
      </div>
      <div class="card" style="background:#EFEBFB; border:1.5px solid #6457A6; display:flex; flex-direction:column; gap:0.16in;">
        <div class="lav-t" style="font-size:15pt; font-weight:800;">Safe &amp; Honest Anonymity</div>
        <div style="font-size:11pt; line-height:1.55;">
          &bull; Technical identity separation in Anonymous Space<br/><br/>
          &bull; Anti-bullying pre-filters &amp; community moderation<br/><br/>
          &bull; 1-click reporting &amp; user blocking tools<br/><br/>
          <strong class="lav-t">&bull; Honest limitation: we never promise absolute anonymity due to safety &amp; abuse moderation exceptions</strong>
        </div>
      </div>
      <div class="card" style="background:#FFF7EA; border:1.5px solid #F2D399; display:flex; flex-direction:column; gap:0.16in;">
        <div class="warn-t" style="font-size:15pt; font-weight:800;">Strict Red Lines (Never Violated)</div>
        <div style="font-size:11pt; font-weight:700; line-height:1.55;">
          &bull; NO mental-health diagnosis or medical advice<br/><br/>
          &bull; NO emotional-state leaderboards or rankings<br/><br/>
          &bull; NO addictive streaks or screen-time traps<br/><br/>
          &bull; NO AI claims to replace therapists<br/><br/>
          <span style="font-weight:400;">&bull; Verified human support pathways prioritized</span>
        </div>
      </div>
    </div>
    <div class="banner" style="background:#fff; border:1.5px solid #4E9626;">
      <div class="b-label green-t">Accessibility &amp; Honesty Commitment</div>
      <div style="font-size:12pt;">Designed for low-bandwidth campus access and screen readability. We never guarantee absolute safety; instead, we combine clear consent, active moderation, human counsellor escalation, and verified support links.</div>
    </div>
  </div>
  <div class="ftr"><span>MindSpace — Your Quiet Corner on Campus. | NERDS ROOM Impact-Driven Hackathon</span><strong>Slide 8 / 10</strong></div>
</section>

<!-- SLIDE 9 -->
<section class="slide">
  <div class="topbar"></div>
  <div class="hdr"><span class="kicker">Impact (20%) &amp; Feasibility (10%)</span><span class="brand-mini">MindSpace • PS 05</span></div>
  <h1 class="title">Measurable Outcomes &amp; Sustainable Campus Rollout Model</h1>
  <div class="divider"></div>
  <div class="content">
    <div class="grid-2" style="flex:1; gap:0.24in;">
      <div class="card" style="border:1.5px solid #4E9626; display:flex; flex-direction:column; justify-content:space-between;">
        <div>
          <div class="green-t" style="font-size:14pt; font-weight:800; margin-bottom:4px;">Official Impact Outcomes (Projected, Not Fabricated)</div>
          <div class="muted" style="font-size:10.5pt;">Measured ethically with consent—never optimizing for screen time:</div>
        </div>
        <div><strong style="font-size:12pt;">1. Repeat Voluntary Participation</strong><div class="muted" style="font-size:10.5pt;">Students returning naturally to circles, buddies, and reflections.</div></div>
        <div><strong style="font-size:12pt;">2. Supportive Connections Formed</strong><div class="muted" style="font-size:10.5pt;">Peer replies, shared hobby sessions, and consented buddy matches.</div></div>
        <div><strong style="font-size:12pt;">3. Help-Seeking Pathways Accessed</strong><div class="muted" style="font-size:10.5pt;">Students navigating to verified counsellors or support resources.</div></div>
        <div><strong style="font-size:12pt;">4. Student-Reported Sense of Belonging</strong><div class="muted" style="font-size:10.5pt;">Optional, anonymized periodic campus belonging check-ins.</div></div>
      </div>
      <div class="card" style="background:#EBF3FC; border:1.5px solid #0B4B8C; display:flex; flex-direction:column; justify-content:space-between;">
        <div class="blue-t" style="font-size:14pt; font-weight:800;">Target Users, Rollout &amp; Sustainability</div>
        <div><strong style="font-size:12pt;">Target Users:</strong><div class="muted" style="font-size:10.5pt;">College students, student clubs, campus wellness teams &amp; qualified counsellors.</div></div>
        <div><strong class="blue-t" style="font-size:12pt;">Potential SaaS / Sustainability Model:</strong><div style="font-size:10.5pt;">Free for all students; institutional subscriptions for private campus spaces, moderation tools &amp; counsellor coordination.</div></div>
        <div><strong style="font-size:12pt;">Practical Campus Rollout:</strong><div class="muted" style="font-size:10.5pt;">Phase 1: Single-campus student club &amp; wellness pilot &rarr; Phase 2: Verify local counsellors &amp; gather feedback &rarr; Phase 3: Multi-campus onboarding.</div></div>
      </div>
    </div>
    <div class="banner" style="background:#fff; border:1px solid #D9E2EC;">
      <div class="b-label blue-t">Distinction Between Projected &amp; Measured Outcomes</div>
      <div style="font-size:11.5pt;">All metrics above represent proposed evaluation criteria to be validated during a real campus pilot—no fabricated user counts, survey numbers, or partnerships are claimed.</div>
    </div>
  </div>
  <div class="ftr"><span>MindSpace — Your Quiet Corner on Campus. | NERDS ROOM Impact-Driven Hackathon</span><strong>Slide 9 / 10</strong></div>
</section>

<!-- SLIDE 10 -->
<section class="slide dark-slide" style="border-left:0.16in solid #6BBF3B; border-right:0.16in solid #0B4B8C; padding:0.65in 1in; justify-content:center; align-items:center; text-align:center;">
  <div style="padding:0.06in 0.20in; border-radius:999px; background:#165B43; border:1.5px solid #6BBF3B; color:#DFF4D1; font-size:10pt; font-weight:700; margin-bottom:0.25in;">PS 05 • NERDS ROOM HACKATHON</div>
  <div style="font-size:38pt; font-weight:800; color:#fff; margin-bottom:0.22in;">MindSpace — Your Quiet Corner on Campus.</div>
  <div style="font-size:22pt; font-weight:700; color:#6BBF3B; max-width:9.5in; line-height:1.35; margin-bottom:0.45in;">&ldquo;Because every student deserves a place to belong, a space to express, and support when they need it.&rdquo;</div>
  <div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:0.35in; width:10in; margin-bottom:0.45in;">
    <div style="background:#0E437D; border:1.5px solid #2E6FB5; border-radius:14px; padding:0.20in;"><strong style="font-size:15pt; display:block; margin-bottom:4px;">Connect Openly</strong><span style="font-size:11pt; color:#CFE2F7;">Campus circles &amp; shared hobbies</span></div>
    <div style="background:#0E437D; border:1.5px solid #6BBF3B; border-radius:14px; padding:0.20in;"><strong style="font-size:15pt; color:#6BBF3B; display:block; margin-bottom:4px;">Express Safely</strong><span style="font-size:11pt; color:#CFE2F7;">Private journal &amp; anonymous space</span></div>
    <div style="background:#0E437D; border:1.5px solid #A599E9; border-radius:14px; padding:0.20in;"><strong style="font-size:15pt; color:#DFDAFA; display:block; margin-bottom:4px;">Access Support</strong><span style="font-size:11pt; color:#CFE2F7;">Verified counsellors, zero pressure</span></div>
  </div>
  <div style="font-size:13pt; color:#DCE8F7; max-width:9.5in; margin-bottom:0.35in;">Students do not need another platform demanding their attention. They need a positive, trusted space that gives them a genuine reason to return.</div>
  <div style="font-size:11pt; font-weight:700; color:#6BBF3B;">Thank You • Ready for Questions &amp; Prototype Walkthrough</div>
</section>

</body>
</html>
"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)


if __name__ == "__main__":
    write_pptx(PPTX_PATH)
    write_html_deck(HTML_PATH)
    print("Generated:", PPTX_PATH)
    print("Generated:", HTML_PATH)
