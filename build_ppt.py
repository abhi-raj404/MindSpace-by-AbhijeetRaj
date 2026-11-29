"""Generate MindSpace_Pitch_Deck.pptx (10-slide 16:9 PowerPoint with speaker notes) using Python stdlib."""

from __future__ import annotations

import os
import zipfile
from xml.sax.saxutils import escape

OUT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "MindSpace_Pitch_Deck.pptx")

# 16:9 widescreen dimensions in EMUs (1 inch = 914400 EMU)
SLIDE_W = 12192000  # 13.333 in
SLIDE_H = 6858000   # 7.5 in
INCH = 914400

# Calm, trustworthy MindSpace color palette
C_BG_CREAM = "FAF9F5"
C_BG_DARK = "0F3D4C"
C_TEAL = "1B6B63"
C_TEAL_LIGHT = "E3F2EE"
C_MINT = "D1EAE2"
C_CORAL = "D96B52"
C_CORAL_LIGHT = "FBECE8"
C_AMBER = "D99B26"
C_AMBER_LIGHT = "FDF5E2"
C_NAVY = "162936"
C_SLATE = "475569"
C_WHITE = "FFFFFF"
C_BORDER = "D5E2DE"
C_PURPLE_SOFT = "ECEAF8"
C_PURPLE = "5B4E96"


def emu(inches: float) -> int:
    return int(round(inches * INCH))


def _text_paragraphs_xml(
    lines: list[tuple[str, int, bool, str]],
    align: str = "l",
    space_after_pt: int = 6,
) -> str:
    """Build DrawingML <a:p> elements. Each item: (text, font_size_pt, bold, hex_color)."""
    out = []
    for text, size_pt, bold, color in lines:
        sz = size_pt * 100
        b_attr = "1" if bold else "0"
        out.append(
            f'<a:p>'
            f'<a:pPr algn="{align}"><a:spcAft><a:spcPts val="{space_after_pt * 100}"/></a:spcAft></a:pPr>'
            f'<a:r>'
            f'<a:rPr lang="en-US" sz="{sz}" b="{b_attr}" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="Calibri"/>'
            f'</a:rPr>'
            f'<a:t>{escape(text)}</a:t>'
            f'</a:r>'
            f'</a:p>'
        )
    return "".join(out)


def shape_rect(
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
    space_after_pt: int = 5,
) -> str:
    prst = "roundRect" if rounded else "rect"
    av_lst = '<a:avLst><a:gd name="adj" fmla="val 6000"/></a:avLst>' if rounded else "<a:avLst/>"
    ln_xml = (
        f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{border_hex}"/></a:solidFill></a:ln>'
        if border_hex
        else '<a:ln><a:noFill/></a:ln>'
    )
    body_xml = _text_paragraphs_xml(lines or [("", 11, False, C_NAVY)], align=align, space_after_pt=space_after_pt)
    l_ins, t_ins = emu(pad_x), emu(pad_y)
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="Shape {sid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}">{av_lst}</a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>'
        f'{ln_xml}'
        f'</p:spPr>'
        f'<p:txBody>'
        f'<a:bodyPr wrap="square" anchor="{valign}" lIns="{l_ins}" rIns="{l_ins}" tIns="{t_ins}" bIns="{t_ins}"/>'
        f'<a:lstStyle/>'
        f'{body_xml}'
        f'</p:txBody>'
        f'</p:sp>'
    )


def shape_text(
    sid: int,
    x: float,
    y: float,
    w: float,
    h: float,
    lines: list[tuple[str, int, bool, str]],
    align: str = "l",
    valign: str = "t",
    space_after_pt: int = 6,
) -> str:
    body_xml = _text_paragraphs_xml(lines, align=align, space_after_pt=space_after_pt)
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="Text {sid}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'<a:noFill/>'
        f'</p:spPr>'
        f'<p:txBody>'
        f'<a:bodyPr wrap="square" anchor="{valign}" lIns="0" rIns="0" tIns="0" bIns="0"/>'
        f'<a:lstStyle/>'
        f'{body_xml}'
        f'</p:txBody>'
        f'</p:sp>'
    )


def header_and_footer(kicker: str, title: str, slide_num: int, total: int = 10) -> list[str]:
    shapes = [
        # Top accent stripe
        shape_rect(2, 0, 0, 13.333, 0.08, C_TEAL, rounded=False, pad_x=0, pad_y=0),
        # Kicker pill
        shape_rect(
            3, 0.65, 0.32, 3.6, 0.34, C_TEAL_LIGHT, border_hex=None, rounded=True,
            lines=[(kicker.upper(), 10, True, C_TEAL)], align="l", valign="ctr", pad_x=0.14, pad_y=0.02, space_after_pt=0
        ),
        # Main slide title
        shape_text(
            4, 0.65, 0.72, 12.0, 0.65,
            [(title, 26, True, C_NAVY)], space_after_pt=0
        ),
        # Subtle divider
        shape_rect(5, 0.65, 1.42, 12.03, 0.02, C_BORDER, rounded=False, pad_x=0, pad_y=0),
        # Footer
        shape_text(
            6, 0.65, 7.05, 8.0, 0.3,
            [("MindSpace  •  PS 05: Everyday Campus Emotional Well-Being  •  Nerds Room Hackathon", 10, False, C_SLATE)],
            space_after_pt=0
        ),
        shape_text(
            7, 11.4, 7.05, 1.28, 0.3,
            [(f"{slide_num} / {total}", 10, True, C_TEAL)], align="r", space_after_pt=0
        ),
    ]
    return shapes


def build_slides() -> list[tuple[str, list[str], str]]:
    """Return list of (bg_hex, shapes_xml_list, speaker_notes)."""
    slides: list[tuple[str, list[str], str]] = []

    # SLIDE 1: Title Slide (Dark Hero)
    s1 = [
        shape_rect(2, 0, 0, 0.18, 7.5, C_TEAL, rounded=False, pad_x=0, pad_y=0),
        shape_rect(
            3, 0.9, 1.05, 4.9, 0.44, C_TEAL, rounded=True,
            lines=[("NERDS ROOM HACKATHON  •  PROBLEM STATEMENT 05", 11, True, C_WHITE)],
            align="ctr", valign="ctr", pad_x=0.14, pad_y=0.04, space_after_pt=0
        ),
        shape_text(
            4, 0.9, 1.8, 11.5, 1.2,
            [("MindSpace", 54, True, C_WHITE)], space_after_pt=0
        ),
        shape_text(
            5, 0.9, 3.0, 11.2, 0.7,
            [("Speak Freely. Connect Safely. Grow Gently.", 24, True, C_MINT)], space_after_pt=0
        ),
        shape_text(
            6, 0.9, 3.75, 10.6, 0.9,
            [(
                "A campus-first emotional well-being ecosystem that supports students through everyday college life—with mood-guided recommendations, open peer circles, a zero-identity Anonymous Lounge, and verified counsellor pathways.",
                15, False, "DCE9EC"
            )], space_after_pt=0
        ),
        shape_rect(
            7, 0.9, 5.2, 3.55, 1.15, "154F5E", border_hex="2E7D74", rounded=True,
            lines=[
                ("Mood-to-Action Home", 14, True, C_MINT),
                ("Instant helpful next steps right on login", 11, False, C_WHITE),
            ], space_after_pt=4
        ),
        shape_rect(
            8, 4.75, 5.2, 3.55, 1.15, "154F5E", border_hex="2E7D74", rounded=True,
            lines=[
                ("Dual Safe Spaces", 14, True, C_MINT),
                ("Campus Connect + Anonymous Lounge", 11, False, C_WHITE),
            ], space_after_pt=4
        ),
        shape_rect(
            9, 8.6, 5.2, 3.8, 1.15, "154F5E", border_hex="2E7D74", rounded=True,
            lines=[
                ("Zero-Pressure Design", 14, True, C_MINT),
                ("No streaks, no rankings, no medical diagnosis", 11, False, C_WHITE),
            ], space_after_pt=4
        ),
    ]
    n1 = (
        "Hello judges! We are presenting MindSpace for PS 05: Speak Freely, Connect Safely, Grow Gently. "
        "As first-year college students ourselves, we built a calm, campus-first platform that helps students "
        "with everyday emotional well-being—not just during emergencies."
    )
    slides.append((C_BG_DARK, s1, n1))

    # SLIDE 2: Problem Understanding (20%)
    s2 = header_and_footer("Problem Understanding  •  20% Weight", "Why Student Well-Being Needs an Everyday Campus Space", 2)
    s2 += [
        shape_rect(
            10, 0.65, 1.75, 5.85, 3.85, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("What College Students Actually Face", 18, True, C_NAVY),
                ("•  Loneliness in huge lecture halls & new hostels", 13, False, C_SLATE),
                ("•  Imposter syndrome: 'Everyone knows coding except me'", 13, False, C_SLATE),
                ("•  Financial, family & career uncertainty", 13, False, C_SLATE),
                ("•  Introverts & shy students fear judgment if they speak up", 13, False, C_SLATE),
                ("•  Hesitation to visit campus counsellors until a crisis hits", 13, False, C_SLATE),
            ], space_after_pt=10
        ),
        shape_rect(
            11, 6.83, 1.75, 5.85, 3.85, C_CORAL_LIGHT, border_hex="F2C9BF", rounded=True,
            lines=[
                ("Why Current Apps Fail Students", 18, True, C_CORAL),
                ("•  Crisis-only tools: students open them only when breaking down", 13, False, C_NAVY),
                ("•  Passive mood logs: ask 'how are you?' and leave you alone", 13, False, C_NAVY),
                ("•  Public social media adds comparison, likes & toxic comments", 13, False, C_NAVY),
                ("•  Addictive streaks create guilt when you miss a day", 13, False, C_NAVY),
                ("•  Anonymous boards without moderation quickly become hurtful", 13, False, C_NAVY),
            ], space_after_pt=10
        ),
        shape_rect(
            12, 0.65, 5.85, 12.03, 0.95, C_TEAL_LIGHT, border_hex=C_TEAL, rounded=True,
            lines=[
                ("Core Insight: Students need a low-pressure digital space they return to in ordinary weeks—where feeling heard leads directly to safe peers, practical calm, or human support.", 13, True, C_NAVY)
            ], valign="ctr", space_after_pt=0
        ),
    ]
    n2 = (
        "On Slide 2: Student stress isn't only about exams—it's loneliness in crowded lecture halls, homesickness, "
        "career anxiety, and feeling afraid to speak up. Existing wellness apps only get opened in crises or just log "
        "a mood without offering a real next step. Meanwhile, social media creates comparison and pressure."
    )
    slides.append((C_BG_CREAM, s2, n2))

    # SLIDE 3: Solution Overview
    s3 = header_and_footer("Our Solution", "MindSpace: 5 Connected Pillars Built Around Real Student Needs", 3)
    pillars = [
        ("1. Mood Pop-Up -> Action", "Opens with an optional check-in and adapts the Home page with personalized next steps right away.", C_TEAL_LIGHT, C_TEAL),
        ("2. Campus Connect", "Topic-based student circles (1st-Year Adjustment, Hostel Life, Hobbies, Study Balance) & campus meetups.", C_WHITE, C_BORDER),
        ("3. Anonymous Lounge", "Zero name, zero profile, rotating alias—built for introverts to unburden safely under an AI Kindness Shield.", C_PURPLE_SOFT, C_PURPLE),
        ("4. Introvert Micro-Buddies", "Match for quiet library study, 15-min walks, or beginner coding—plus no-streak weekly campus challenges.", C_WHITE, C_BORDER),
        ("5. Private AI & Counsellors", "Private reflection companion, personal growth timeline, Quick Hide privacy button, & 1-click counsellor/helpline access.", C_AMBER_LIGHT, C_AMBER),
    ]
    for idx, (pt, pd, bg, brd) in enumerate(pillars):
        col = idx % 3
        row = idx // 3
        w = 3.85 if row == 0 else 5.88
        x = 0.65 + col * 4.09 if row == 0 else 0.65 + col * 6.15
        y = 1.75 if row == 0 else 4.35
        s3.append(
            shape_rect(
                10 + idx, x, y, w, 2.35, bg, border_hex=brd, rounded=True,
                lines=[(pt, 16, True, C_NAVY), (pd, 13, False, C_SLATE)], space_after_pt=10
            )
        )
    n3 = (
        "MindSpace brings five pillars together on one campus platform: First, a welcome mood pop-up that guides your home page. "
        "Second, Campus Connect for everyday hobbies and adjustment. Third, a zero-identity Anonymous Lounge for shy students. "
        "Fourth, introvert-friendly micro-buddies. Fifth, a private AI reflection companion and 1-click campus counsellors."
    )
    slides.append((C_BG_CREAM, s3, n3))

    # SLIDE 4: Signature Feature 1 — Mood Pop-up -> Home Recommendations
    s4 = header_and_footer("Innovation & Usability  •  15% Weight", "From Passive Mood Logging to Instant Personalized Recommendations", 4)
    s4 += [
        shape_rect(
            10, 0.65, 1.72, 3.6, 1.45, C_TEAL, rounded=True,
            lines=[
                ("STEP 1: Welcome Pop-Up", 13, True, C_MINT),
                ("'How are you feeling today?'", 15, True, C_WHITE),
                ("5 gentle options + Skip button", 12, False, "DCE9EC"),
            ], space_after_pt=6
        ),
        shape_rect(
            11, 4.5, 1.72, 3.8, 1.45, C_WHITE, border_hex=C_TEAL, rounded=True,
            lines=[
                ("STEP 2: Mood-to-Action Engine", 13, True, C_TEAL),
                ("Understands current energy & need", 14, True, C_NAVY),
                ("Never scores, diagnoses, or forces sharing", 12, False, C_SLATE),
            ], space_after_pt=6
        ),
        shape_rect(
            12, 8.55, 1.72, 4.13, 1.45, C_TEAL_LIGHT, border_hex=C_TEAL, rounded=True,
            lines=[
                ("STEP 3: Smart Home Page", 13, True, C_TEAL),
                ("Tailored cards appear instantly", 14, True, C_NAVY),
                ("1-click path into the right MindSpace room", 12, False, C_SLATE),
            ], space_after_pt=6
        ),
        shape_rect(
            13, 0.65, 3.45, 5.85, 1.55, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("If Student Picks: Lonely / Left Out", 14, True, C_TEAL),
                ("-> Suggests Quiet Study / Chai Buddy + First-Year Adjustment Circle + Casual Campus Meetup.", 12, False, C_SLATE),
            ], space_after_pt=6
        ),
        shape_rect(
            14, 6.83, 3.45, 5.85, 1.55, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("If Student Picks: Overwhelmed / Stressed", 14, True, C_CORAL),
                ("-> Suggests Anonymous Lounge to vent safely + 2-Min Thought Sorter + Counsellor booking.", 12, False, C_SLATE),
            ], space_after_pt=6
        ),
        shape_rect(
            15, 0.65, 5.2, 5.85, 1.55, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("If Student Picks: Anxious About Studies", 14, True, C_PURPLE),
                ("-> Suggests breaking 1 coding/exam worry into a 20-min step + Study Balance Circle.", 12, False, C_SLATE),
            ], space_after_pt=6
        ),
        shape_rect(
            16, 6.83, 5.2, 5.85, 1.55, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("If Student Picks: Calm & Steady (or Tired)", 14, True, C_AMBER),
                ("-> Calm: Weekend Hobby Challenge & cheering peers. Tired: Low-energy walk & gentle unwind.", 12, False, C_SLATE),
            ], space_after_pt=6
        ),
    ]
    n4 = (
        "Here is our first signature flow: when a student opens MindSpace, a gentle pop-up asks how they feel today—with a skip button. "
        "Instead of dumping a chart on them, our Mood-to-Action engine immediately updates the first page with practical next steps tailored to that mood."
    )
    slides.append((C_BG_CREAM, s4, n4))

    # SLIDE 5: Signature Feature 2 — Dual Space Architecture
    s5 = header_and_footer("Belonging + Psychological Safety", "Dual Community Spaces: Open Campus Connect & Zero-Identity Lounge", 5)
    s5 += [
        shape_rect(
            10, 0.65, 1.72, 5.85, 3.7, C_TEAL_LIGHT, border_hex=C_TEAL, rounded=True,
            lines=[
                ("Campus Connect (Everyday Community)", 17, True, C_TEAL),
                ("•  Topic circles: 1st-Year Adjustment, Hostel Life, Hobbies, Studies", 12, False, C_NAVY),
                ("•  Uses chosen nickname or campus profile", 12, False, C_NAVY),
                ("•  Supportive reactions only: 'Me too' & 'Rooting for you'", 12, False, C_NAVY),
                ("•  Share club events like 'Chai & Sketching at 5 PM'", 12, False, C_NAVY),
            ], space_after_pt=9
        ),
        shape_rect(
            11, 6.83, 1.72, 5.85, 3.7, C_PURPLE_SOFT, border_hex=C_PURPLE, rounded=True,
            lines=[
                ("Anonymous Lounge (Safe Space for Introverts)", 17, True, C_PURPLE),
                ("•  Zero name, zero email, zero profile link stored in DB", 12, False, C_NAVY),
                ("•  Every post receives a fresh alias (e.g., 'Quiet Cloud #34')", 12, False, C_NAVY),
                ("•  Built for shy students who fear peer judgment", 12, False, C_NAVY),
                ("•  Peers send calm 'I hear you' support—no DMs, no stalking", 12, False, C_NAVY),
            ], space_after_pt=9
        ),
        shape_rect(
            12, 0.65, 5.65, 12.03, 1.15, C_WHITE, border_hex=C_CORAL, rounded=True,
            lines=[
                ("Always-On Protection Layer (AI Kindness Shield + Distress Safety)", 14, True, C_CORAL),
                ("Pre-post moderation blocks bullying/insults before publishing  •  1-click Report hides harmful posts  •  Distress keywords trigger a calm Tele-MANAS (14416) & Campus Counsellor card without diagnosing.", 12, False, C_SLATE),
            ], space_after_pt=5
        ),
    ]
    n5 = (
        "Why two spaces? Students need an open Campus Connect space to make friends over hobbies and everyday college life, "
        "but introverted students also need a completely anonymous lounge where zero personal info is stored so they can let stress out "
        "without worrying who will see it. Our AI Kindness Shield keeps both spaces free of bullying."
    )
    slides.append((C_BG_CREAM, s5, n5))

    # SLIDE 6: Introvert Micro-Buddies, Reflections & Quick Hide
    s6 = header_and_footer("Everyday Engagement Without Pressure", "Introvert Micro-Buddies, Private Growth & Hostel-Ready Privacy", 6)
    s6 += [
        shape_rect(
            10, 0.65, 1.75, 3.85, 4.85, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("Introvert Micro-Buddies", 16, True, C_TEAL),
                ("No loud mixers required. Match 1-on-1 for low-pressure activities:", 12, False, C_SLATE),
                ("•  Quiet Library Study", 12, True, C_NAVY),
                ("•  15-Minute Evening Walk", 12, True, C_NAVY),
                ("•  Beginner Python / Java Practice", 12, True, C_NAVY),
                ("•  Chai & Music Break", 12, True, C_NAVY),
                ("Plus no-streak group challenges (e.g., Campus Golden Hour Photo Walk).", 12, False, C_SLATE),
            ], space_after_pt=9
        ),
        shape_rect(
            11, 4.74, 1.75, 3.85, 4.85, C_TEAL_LIGHT, border_hex=C_TEAL, rounded=True,
            lines=[
                ("Private AI Reflection & Growth", 16, True, C_NAVY),
                ("•  Private-by-default journal + AI companion", 12, False, C_NAVY),
                ("•  Validates feelings & asks 1 gentle reflective question", 12, False, C_NAVY),
                ("•  Personal Growth Timeline shows your own weekly patterns", 12, False, C_NAVY),
                ("•  Example: 'Evening walks helped you feel steadier this week'", 12, False, C_TEAL),
                ("•  Strictly private—never ranked or shared", 12, True, C_NAVY),
            ], space_after_pt=9
        ),
        shape_rect(
            12, 8.83, 1.75, 3.85, 4.85, C_AMBER_LIGHT, border_hex=C_AMBER, rounded=True,
            lines=[
                ("Quick Hide & Verified Support", 16, True, C_NAVY),
                ("•  Quick Hide Mode: 1 click switches screen to a neutral study sheet if someone walks by in a hostel or lab", 12, False, C_NAVY),
                ("•  Verified Counsellor Booking: pick slot & request confidential session", 12, False, C_NAVY),
                ("•  24x7 Helplines always 1 click away (Tele-MANAS 14416, Kiran)", 12, False, C_NAVY),
            ], space_after_pt=9
        ),
    ]
    n6 = (
        "Three thoughtful details make MindSpace truly usable every day: Micro-Buddies designed for introverts, "
        "a private AI reflection timeline that spots what helps you without ranking anyone, and a Quick Hide button "
        "for shared hostel rooms plus one-click access to real campus counsellors."
    )
    slides.append((C_BG_CREAM, s6, n6))

    # SLIDE 7: Responsible Design (10% Weight)
    s7 = header_and_footer("Responsible Design  •  10% Weight", "Strict Safeguards: Built for Student Safety, Never Manipulation", 7)
    guards = [
        ("NEVER Diagnose", "MindSpace never labels mental-health conditions or replaces doctors. AI only reflects gently and connects students to qualified humans.", C_CORAL_LIGHT, C_CORAL),
        ("NEVER Rank or Compare", "No public follower counts, no popularity leaderboards, and no emotional scores comparing students.", C_TEAL_LIGHT, C_TEAL),
        ("NEVER Use Addictive Hooks", "Zero daily streaks, zero guilt notifications, zero screen-time traps. Students return because it genuinely helps.", C_PURPLE_SOFT, C_PURPLE),
        ("Consent & Data Ownership", "Nickname mode by default, zero-identity Anonymous Lounge DB, Quick Hide Mode, plus 1-click Export & Delete All Data.", C_AMBER_LIGHT, C_AMBER),
    ]
    for idx, (gt, gd, bg, brd) in enumerate(guards):
        col = idx % 2
        row = idx // 2
        s7.append(
            shape_rect(
                10 + idx, 0.65 + col * 6.15, 1.8 + row * 2.55, 5.88, 2.25, bg, border_hex=brd, rounded=True,
                lines=[(gt, 17, True, C_NAVY), (gd, 13, False, C_SLATE)], space_after_pt=10
            )
        )
    n7 = (
        "Responsible design is 10% of the rubric and central to our architecture: MindSpace never diagnoses, "
        "never ranks students, never uses addictive streaks, and gives every student one-click control to export or delete their data."
    )
    slides.append((C_BG_CREAM, s7, n7))

    # SLIDE 8: Architecture & Working Software (25%)
    s8 = header_and_footer("Working Software  •  25% Weight", "Lightweight, Low-Bandwidth Full-Stack Architecture", 8)
    s8 += [
        shape_rect(
            10, 0.65, 1.75, 3.8, 3.65, C_WHITE, border_hex=C_TEAL, rounded=True,
            lines=[
                ("1. Frontend (Web App)", 16, True, C_TEAL),
                ("HTML5 + CSS3 + Vanilla JS", 13, True, C_NAVY),
                ("•  Fast on weak hostel Wi-Fi (tiny bundle, zero heavy bloat)", 12, False, C_SLATE),
                ("•  Mood check-in modal, 6 clean views, Quick Hide toggle", 12, False, C_SLATE),
                ("•  Accessible, calm color contrast", 12, False, C_SLATE),
            ], space_after_pt=8
        ),
        shape_rect(
            11, 4.76, 1.75, 3.8, 3.65, C_TEAL_LIGHT, border_hex=C_TEAL, rounded=True,
            lines=[
                ("2. Python Backend & AI", 16, True, C_NAVY),
                ("Python 3 REST API", 13, True, C_TEAL),
                ("•  Mood-to-Action recommender", 12, False, C_NAVY),
                ("•  AI Kindness Shield (anti-bullying)", 12, False, C_NAVY),
                ("•  Distress-keyword helpline nudge", 12, False, C_NAVY),
                ("•  Gemini AI reflection + offline fallback", 12, False, C_NAVY),
            ], space_after_pt=8
        ),
        shape_rect(
            12, 8.87, 1.75, 3.8, 3.65, C_WHITE, border_hex=C_PURPLE, rounded=True,
            lines=[
                ("3. Privacy-Separated DB", 16, True, C_PURPLE),
                ("SQLite Persistence", 13, True, C_NAVY),
                ("•  Campus posts, buddies & bookings persist cleanly", 12, False, C_SLATE),
                ("•  Anonymous table stores ZERO user ID, name, or email", 12, True, C_NAVY),
                ("•  1-click JSON export & wipe", 12, False, C_SLATE),
            ], space_after_pt=8
        ),
        shape_rect(
            13, 0.65, 5.68, 12.03, 1.05, C_NAVY, rounded=True,
            lines=[
                ("End-to-End Working Prototype Ready to Demo Live: Real database, real moderation blocking, real anonymous posting, live mood recommendations, and counsellor booking.", 13, True, C_MINT)
            ], valign="ctr", space_after_pt=0
        ),
    ]
    n8 = (
        "Our working prototype uses a fast, low-bandwidth web frontend paired with a Python backend and SQLite database. "
        "Notice the privacy-by-design database split: the anonymous messages table physically contains no user ID or name column, "
        "and the reflection AI works offline out of the box with optional Gemini API enhancement."
    )
    slides.append((C_BG_CREAM, s8, n8))

    # SLIDE 9: Feasibility, SaaS & Impact (20% + 10%)
    s9 = header_and_footer("Impact & Feasibility  •  30% Combined Weight", "Sustainable Campus SaaS Model & Real-World Outcome Metrics", 9)
    s9 += [
        shape_rect(
            10, 0.65, 1.75, 5.85, 4.9, C_WHITE, border_hex=C_TEAL, rounded=True,
            lines=[
                ("Campus-First Sustainability (B2B SaaS)", 17, True, C_TEAL),
                ("100% Free for Students Forever", 14, True, C_NAVY),
                ("Colleges & Universities subscribe for:", 12, False, C_SLATE),
                ("•  Private verified campus space & student club hubs", 12, False, C_NAVY),
                ("•  Moderation & campus counsellor scheduling tools", 12, False, C_NAVY),
                ("•  Anonymized Campus Wellness Insights:", 12, True, C_TEAL),
                ("   e.g., 'Week before mid-sems: high 1st-year academic stress' -> college schedules peer doubt-clearing & wellness breaks.", 12, False, C_SLATE),
            ], space_after_pt=8
        ),
        shape_rect(
            11, 6.83, 1.75, 5.85, 4.9, C_TEAL_LIGHT, border_hex=C_TEAL, rounded=True,
            lines=[
                ("How We Measure Real Impact", 17, True, C_NAVY),
                ("Outcomes—NOT screen time or downloads", 14, True, C_CORAL),
                ("•  Repeat voluntary participation across ordinary weeks", 12, False, C_NAVY),
                ("•  Supportive peer connections & Micro-Buddies formed", 12, False, C_NAVY),
                ("•  Counsellor & helpline help-seeking pathways accessed", 12, False, C_NAVY),
                ("•  Student-reported sense of campus belonging", 12, False, C_NAVY),
                ("Rollout: Start with 1st-year pilot -> expand across all college departments -> multi-campus SaaS.", 12, True, C_TEAL),
            ], space_after_pt=8
        ),
    ]
    n9 = (
        "How does MindSpace stay free for students and scale? Colleges pay an institutional subscription for their private campus hub, "
        "counsellor coordination, and anonymized Campus Wellness Insights—helping administrators act proactively before exam stress spikes. "
        "We measure impact through real belonging and help-seeking, never screen time."
    )
    slides.append((C_BG_CREAM, s9, n9))

    # SLIDE 10: Live Demo Story & Closing
    s10 = header_and_footer("Live Prototype Walkthrough", "90-Second Demo Story: Meet Aarav (1st-Semester CS Student)", 10)
    demo_steps = [
        ("1. Mood Pop-Up", "Aarav opens MindSpace feeling 'Overwhelmed' in week 2 of college."),
        ("2. Smart Home", "Home immediately recommends Anonymous Lounge + 2-min reflection."),
        ("3. Anonymous Lounge", "Vents safely as 'Quiet Cloud #34'; AI Kindness Shield keeps it safe."),
        ("4. Reflection & Buddies", "Breaks coding worry into 1 small step & matches a Quiet Study Buddy."),
        ("5. Support & Privacy", "Checks 1-click Counsellor slot, Quick Hide mode & Campus Insights."),
    ]
    for idx, (st, sd) in enumerate(demo_steps):
        s10.append(
            shape_rect(
                10 + idx, 0.65 + idx * 2.43, 1.85, 2.28, 2.75, C_WHITE if idx % 2 == 0 else C_TEAL_LIGHT,
                border_hex=C_TEAL, rounded=True,
                lines=[(st, 14, True, C_TEAL), (sd, 12, False, C_NAVY)], space_after_pt=8
            )
        )
    s10.append(
        shape_rect(
            15, 0.65, 4.9, 12.03, 1.8, C_BG_DARK, rounded=True,
            lines=[
                ("MindSpace  —  Speak Freely. Connect Safely. Grow Gently.", 24, True, C_WHITE),
                ("Everyday belonging for students. Actionable wellness insights for campuses. Zero streaks, zero diagnosis.", 14, False, C_MINT),
                ("Thank You!  •  Ready for Live Demo & Questions", 14, True, C_CORAL_LIGHT),
            ], align="ctr", valign="ctr", space_after_pt=6
        )
    )
    n10 = (
        "Let's walk you through our live prototype using Aarav, a 1st-semester CS student. "
        "Thank you—and we would love to show you the live working website now!"
    )
    slides.append((C_BG_CREAM, s10, n10))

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

    content_types_overrides = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    for i in range(1, n + 1):
        content_types_overrides.append(
            f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        )
        content_types_overrides.append(
            f'<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
        )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(content_types_overrides)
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
    sld_id_lst = []
    for i in range(1, n + 1):
        rid = f"rId{3 + i}"
        pres_rels.append(
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
        )
        sld_id_lst.append(f'<p:sldId id="{255 + i}" r:id="{rid}"/>')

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
        f'<p:sldIdLst>{"".join(sld_id_lst)}</p:sldIdLst>'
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
        '<a:dk1><a:srgbClr val="162936"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="0F3D4C"/></a:dk2><a:lt2><a:srgbClr val="FAF9F5"/></a:lt2>'
        '<a:accent1><a:srgbClr val="1B6B63"/></a:accent1><a:accent2><a:srgbClr val="D96B52"/></a:accent2>'
        '<a:accent3><a:srgbClr val="5B4E96"/></a:accent3><a:accent4><a:srgbClr val="D99B26"/></a:accent4>'
        '<a:accent5><a:srgbClr val="2D7D6F"/></a:accent5><a:accent6><a:srgbClr val="475569"/></a:accent6>'
        '<a:hlink><a:srgbClr val="1B6B63"/></a:hlink><a:folHlink><a:srgbClr val="5B4E96"/></a:folHlink>'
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


if __name__ == "__main__":
    write_pptx(OUT_PATH)
    print(f"Created {OUT_PATH}")
