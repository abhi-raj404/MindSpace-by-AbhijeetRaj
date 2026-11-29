"""Build MindSpace_PuneHacks_Template.pptx and MindSpace_PuneHacks_Template.pdf.

Uses the exact official Pune Hacks by Nerds Room + PW Institute of Innovation
9-slide template backgrounds (slide_bg_cover.png & slide_bg_content.png) extracted
from the official PDF.
"""

from __future__ import annotations

import os
import zipfile
from xml.sax.saxutils import escape

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ASSETS_DIR = os.path.join(BASE_DIR, "template_assets")
BG_COVER_PATH = os.path.join(ASSETS_DIR, "slide_bg_cover.png")
BG_CONTENT_PATH = os.path.join(ASSETS_DIR, "slide_bg_content.png")
PPTX_PATH = os.path.join(BASE_DIR, "MindSpace_PuneHacks_Template.pptx")
HTML_PATH = os.path.join(BASE_DIR, "MindSpace_PuneHacks_Template.html")

SLIDE_W = 12192000  # 13.333 in
SLIDE_H = 6858000   # 7.5 in
INCH = 914400

# Clean warm palette harmonizing with the official textured paper template
C_CHARCOAL = "1C1A17"
C_BROWN = "2C1E16"
C_SOFT = "52463E"
C_TERRA = "C46243"
C_TERRA_DARK = "9E482D"
C_TERRA_SOFT = "F7EAE4"
C_TERRA_BORDER = "DFB8A9"
C_WHITE = "FFFFFF"
C_LINEN = "F6F1EA"
C_BORDER = "D8CFC4"


def emu(inches: float) -> int:
    return int(round(inches * INCH))


def _p_xml(
    lines: list[tuple[str, float, bool, str]],
    align: str = "l",
    space_after_pt: int = 5,
    title_font: str = "Georgia",
    body_font: str = "Calibri",
) -> str:
    out: list[str] = []
    for idx, (text, size_pt, bold, color) in enumerate(lines):
        sz = int(round(size_pt * 100))
        b = "1" if bold else "0"
        face = title_font if (idx == 0 and size_pt >= 20) else body_font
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


def sp_bg_image(rid: str = "rId3") -> str:
    return (
        '<p:pic>'
        '<p:nvPicPr>'
        '<p:cNvPr id="2" name="Template Background"/>'
        '<p:cNvPicPr><a:picLocks noChangeAspect="1" noMove="1" noResize="1"/></p:cNvPicPr>'
        '<p:nvPr/>'
        '</p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr>'
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{SLIDE_W}" cy="{SLIDE_H}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '</p:spPr>'
        '</p:pic>'
    )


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
    body = _p_xml(lines or [("", 10, False, C_CHARCOAL)], align=align, space_after_pt=space_after_pt)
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


def content_chrome(title: str, subtitle: str, slide_num: int) -> list[str]:
    return [
        sp_bg_image("rId3"),
        # Centered template title between the two official logos
        sp_text(
            3, 3.0, 0.36, 7.33, 0.56,
            [(title, 26, True, C_CHARCOAL)], align="ctr", space_after_pt=0
        ),
        sp_text(
            4, 2.5, 0.94, 8.33, 0.32,
            [(subtitle, 11.5, True, C_TERRA_DARK)], align="ctr", space_after_pt=0
        ),
        sp_rect(5, 5.5, 1.32, 2.33, 0.03, C_TERRA, rounded=False, pad_x=0, pad_y=0),
        # Clean footer
        sp_text(
            6, 0.65, 7.06, 9.5, 0.28,
            [("THE QUIET COLLECTIVE  •  MindSpace (PS 05)  •  PW Institute of Innovation, Pune", 9.5, False, C_SOFT)],
            space_after_pt=0
        ),
        sp_text(
            7, 11.4, 7.06, 1.28, 0.28,
            [(f"{slide_num} / 9", 9.5, True, C_TERRA_DARK)], align="r", space_after_pt=0
        ),
    ]


def build_slides() -> list[tuple[bool, list[str], str]]:
    """Return list of (is_cover, shapes, speaker_notes)."""
    slides: list[tuple[bool, list[str], str]] = []

    # 1. COVER SLIDE (Official Slide 1 background with NR + Pune Hacks + PW + Hand)
    s1 = [
        sp_bg_image("rId3"),
        # PS 05 Pill
        sp_rect(
            3, 0.85, 1.48, 4.35, 0.36, C_TERRA_SOFT, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[("PS 05 — STUDENTS · EMOTIONAL WELL-BEING", 9.5, True, C_TERRA_DARK)],
            align="ctr", valign="ctr", pad_x=0.10, pad_y=0.02, space_after_pt=0, radius_val=12000
        ),
        # Project Name & Tagline
        sp_text(4, 0.85, 2.02, 6.8, 1.05, [("MindSpace", 56, True, C_CHARCOAL)], space_after_pt=0),
        sp_text(5, 0.85, 3.12, 6.6, 0.48, [("Your Quiet Corner on Campus.", 22, True, C_TERRA)], space_after_pt=0),
        sp_text(
            6, 0.85, 3.66, 6.5, 0.42,
            [("A student community that supports everyday well-being.", 14, False, C_SOFT)],
            space_after_pt=0
        ),
        # Team & Presenter Card (Positioned safely left of bottom-right hand graphic)
        sp_rect(
            7, 0.85, 4.45, 6.15, 2.15, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[("", 10, False, C_CHARCOAL)], pad_x=0, pad_y=0, radius_val=4500
        ),
        sp_rect(8, 0.85, 4.45, 0.08, 2.15, C_TERRA, rounded=False, pad_x=0, pad_y=0),
        sp_text(
            9, 1.15, 4.65, 5.6, 1.75,
            [
                ("TEAM NAME", 8.5, True, C_TERRA),
                ("THE QUIET COLLECTIVE", 14, True, C_CHARCOAL),
                ("PRESENTED BY", 8.5, True, C_TERRA),
                ("Abhijeet Raj  •  PW Institute of Innovation, Pune", 13, True, C_BROWN),
            ],
            space_after_pt=6
        ),
    ]
    n1 = (
        "Hello judges! I am Abhijeet Raj from PW Institute of Innovation, Pune, representing The Quiet Collective. "
        "We are presenting MindSpace — Your Quiet Corner on Campus, built for PS 05: Students' Emotional Well-Being."
    )
    slides.append((True, s1, n1))

    # 2. PROBLEM STATEMENT
    s2 = content_chrome("Problem Statement", "What problem are we solving, and why is it important?", 2)
    s2 += [
        sp_rect(
            10, 0.65, 1.60, 5.88, 3.92, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("What Problem Are We Solving?", 17, True, C_BROWN),
                ("•  Student well-being is shaped not only by exam stress, but also by loneliness, identity, financial pressure, relationships, career uncertainty & the need to belong.", 12.5, False, C_SOFT),
                ("•  Many wellness apps are used only during a crisis because they rely on isolated mood logs, reminders, or one-off meditation tasks.", 12.5, False, C_SOFT),
                ("•  Introverted & shy students hesitate to share personal struggles under their real identity.", 12.5, False, C_SOFT),
            ], space_after_pt=10
        ),
        sp_rect(
            11, 6.80, 1.60, 5.88, 3.92, C_TERRA_SOFT, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[
                ("Why Is It Important?", 17, True, C_TERRA_DARK),
                ("•  Struggles happen throughout ordinary college weeks—not just before final exams.", 12.5, False, C_CHARCOAL),
                ("•  Passive mood logs ask how you feel and leave students alone with no real next step.", 12.5, False, C_CHARCOAL),
                ("•  Public social media adds comparison, popularity counts & toxic comments.", 12.5, False, C_CHARCOAL),
                ("•  Students need a positive, trusted campus space they have a genuine reason to return to—without addictive streaks or judgement.", 12.5, True, C_CHARCOAL),
            ], space_after_pt=9
        ),
        sp_rect(
            12, 0.65, 5.76, 12.03, 1.02, C_LINEN, border_hex=C_TERRA, rounded=True,
            lines=[
                ("PS 05 Core Need: Build an engaging, student-first emotional wellness ecosystem focused on belonging, meaningful interaction, self-understanding, and access to support.", 12.5, True, C_BROWN)
            ], valign="ctr", space_after_pt=0
        ),
    ]
    n2 = (
        "Student stress goes far beyond exam week—covering loneliness in crowded classes, financial worry, career anxiety, "
        "and fear of judgement. Existing tools only show up during crises or log moods passively. MindSpace bridges this gap."
    )
    slides.append((False, s2, n2))

    # 3. YOUR SOLUTION
    s3 = content_chrome("Your Solution", "What have we built, and how does it solve the problem?", 3)
    s3 += [
        sp_rect(
            10, 0.65, 1.58, 12.03, 1.15, C_WHITE, border_hex=C_TERRA, rounded=True,
            lines=[
                ("What We Built: MindSpace — An Independent, Campus-Isolated Student Well-Being Platform", 15.5, True, C_TERRA_DARK),
                ("A full-stack campus SaaS platform where each college runs in its own private campus space—turning optional mood check-ins into calming action, Campus Community, Zero-ID Anonymous Q&A, multi-turn AI reflection, Quiet Study Rooms, and k-anonymized wellness insights.", 11.8, False, C_CHARCOAL),
            ], space_after_pt=5
        ),
    ]
    sol_cards = [
        ("1. Campus-Isolated Belonging", "Separate campus spaces (Student, Club Lead, Wellness Team), Campus Community & Interest Circles with 'Me too' / 'Rooting for you'—zero popularity scores.", C_WHITE, C_BORDER),
        ("2. Zero-ID Anonymous Space", "Separated tables store zero user IDs or emails. Rotating aliases, 'Ask Without Judgement' Q&A & cryptographic token edit/delete keep shy students safe.", C_TERRA_SOFT, C_TERRA_BORDER),
        ("3. Reflection, Breathing & Quiet Study", "Multi-turn AI reflection chat, 'What Helped Me' private pattern cards, Guided Breathing Circle & Live 25-Min Quiet Study Room (no camera/mic).", C_LINEN, C_BORDER),
        ("4. K-Anonymized Insights & Care", "Campus Insights (>= 3 students per theme) alerts wellness teams early, paired with verified 24x7 helplines (Tele-MANAS 14416, Kiran) & Quick Hide.", C_WHITE, C_TERRA),
    ]
    for i, (st, sd, bg, brd) in enumerate(sol_cards):
        col = i % 2
        row = i // 2
        s3.append(
            sp_rect(
                11 + i, 0.65 + col * 6.15, 2.98 + row * 1.98, 5.88, 1.78, bg, border_hex=brd, rounded=True,
                lines=[(st, 15, True, C_BROWN), (sd, 11.5, False, C_SOFT)], space_after_pt=6
            )
        )
    n3 = (
        "MindSpace is an independent multi-campus platform: campus-isolated communities, zero-ID Anonymous Space with "
        "Ask Without Judgement, multi-turn private reflection & Quiet Study Rooms, plus k-anonymized Campus Wellness Insights."
    )
    slides.append((False, s3, n3))

    # 4. KEY FEATURES
    s4 = content_chrome("Key Features", "What We Built in the Live Application", 4)
    feats = [
        ("1. Adaptive Mood & Breathing Circle", "Optional check-in shows a light 1-line note on Happy/Calm days—and a 4-step Calming Reset + Breathing Circle (Start Exercise & Sound) when stressed.", C_TERRA_SOFT, C_TERRA),
        ("2. Campus Community & Full Edit Control", "Campus-scoped feeds & 8 Interest Circles with one-per-account toggle reactions, Edit/Delete on own posts & comments, Block/Report & exit feedback.", C_WHITE, C_BORDER),
        ("3. Zero-ID Anonymous Q&A", "Rotating aliases, 'Ask Without Judgement' filter, anti-bullying pre-filter, distress-helpline alert, Leave anytime & browser-claim edit/delete.", C_LINEN, C_TERRA_BORDER),
        ("4. Multi-Turn Reflection & Study Room", "Continuing AI reflection chat + 'What Helped Me' mood ribbon, Buddy Board with request withdrawal & a Live 25-Min Quiet Study Room.", C_WHITE, C_BORDER),
        ("5. Auth, 24h Demo & Campus Insights", "Unique Email + Username + Email-OTP Forgot Password, 24-hour auto-purging Demo Accounts, K-Anonymized Insights (>= 3), Quick Hide & Full Delete.", C_TERRA_SOFT, C_TERRA_BORDER),
    ]
    for idx, (ft, fd, bg, brd) in enumerate(feats):
        col = idx % 3
        row = idx // 3
        w = 3.85 if row == 0 else 5.88
        x = 0.65 + col * 4.09 if row == 0 else 0.65 + col * 6.15
        y = 1.60 if row == 0 else 4.30
        s4.append(
            sp_rect(
                10 + idx, x, y, w, 2.45, bg, border_hex=brd, rounded=True,
                lines=[(ft, 14.5, True, C_BROWN), (fd, 11.5, False, C_SOFT)], space_after_pt=7
            )
        )
    n4 = (
        "All five feature sets run live today: adaptive light/grounding mood resets, campus-scoped feeds with full post & comment "
        "edit/delete, zero-ID Ask Without Judgement, multi-turn reflection + Quiet Study Room, and Email-OTP + 24h demo + Campus Insights."
    )
    slides.append((False, s4, n4))

    # 5. DEMO / PRODUCT
    s5 = content_chrome("Demo / Product", "Product Flow: End-to-End Student Experience", 5)
    screens = [
        ("1. Independent Auth & Mood Popup", "Choose your campus & role—or try 24h Demo", "•  Email/Username login + Password eye + Instagram-style Email OTP reset", "•  24h ephemeral Demo auto-deletes after expiry; Mood check-in is optional", C_WHITE, C_TERRA),
        ("2. Campus & Zero-ID Anonymous", "Open connection or completely alias-only", "•  Campus Community & Circles: posts + comments editable/deletable by You", "•  Anonymous Space: Ask Without Judgement + rotating alias + Leave anytime", C_LINEN, C_BORDER),
        ("3. Multi-Turn Reflect & Quiet Study", "Continuing AI chat, patterns & silent co-work", "•  Private Reflection threads + 'What Helped Me' personal mood ribbon", "•  Buddy Board & Live 25-Min Quiet Study Room (no camera, no mic, no ranks)", C_WHITE, C_BORDER),
        ("4. Campus Insights & Safety Controls", "Institutional trends & student data ownership", "•  K-Anonymized (>= 3) Wellness Insights + Tele-MANAS 14416 helpline", "•  1-click Quick Hide screen privacy + Calm Still Mode + Full Export/Delete", C_TERRA_SOFT, C_TERRA_BORDER),
    ]
    for i, (st, ssub, b1, b2, bg, brd) in enumerate(screens):
        col = i % 2
        row = i // 2
        s5.append(
            sp_rect(
                10 + i, 0.65 + col * 6.15, 1.58 + row * 2.18, 5.88, 1.98, bg, border_hex=brd, rounded=True,
                lines=[(st, 15, True, C_TERRA_DARK), (ssub, 12, True, C_BROWN), (b1, 10.8, False, C_SOFT), (b2, 10.8, False, C_SOFT)],
                space_after_pt=5
            )
        )
    s5.append(
        sp_rect(
            14, 0.65, 5.96, 12.03, 0.86, C_BROWN, rounded=True,
            lines=[
                ("Live Interactive App: Multi-Campus Auth (OTP + 24h Demo) -> Mood Reset -> Campus & Anonymous Q&A -> Multi-Turn AI -> Study Room -> K-Anon Insights.", 11.5, True, C_WHITE)
            ], valign="ctr", space_after_pt=0
        )
    )
    n5 = (
        "Our live product covers four clear pillars: secure multi-campus auth with Email OTP & 24h Demo, campus & zero-ID anonymous "
        "communities with edit/delete, continuing AI reflection + 25-min Quiet Study Room, and k-anonymized Insights + Quick Hide."
    )
    slides.append((False, s5, n5))

    # 6. BUILD PROCESS
    s6 = content_chrome("Build Process", "Tools, Architecture & Real-World Iterations", 6)
    s6 += [
        sp_rect(
            10, 0.65, 1.60, 3.85, 4.95, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("Tools & Technologies", 16, True, C_TERRA_DARK),
                ("Frontend:", 12.5, True, C_BROWN),
                ("HTML5, CSS3 & Vanilla JS (SPA navigation, Web Audio chime, Still Mode)", 11, False, C_SOFT),
                ("Backend & Safety:", 12.5, True, C_BROWN),
                ("Python 3 REST API, Gemini / built-in multi-turn companion, SMTP / local OTP", 11, False, C_SOFT),
                ("Storage & Security:", 12.5, True, C_BROWN),
                ("25-table SQLite, PBKDF2 + Email OTP, SHA-256 anon tokens, 24h demo auto-purge", 11, False, C_SOFT),
            ], space_after_pt=5
        ),
        sp_rect(
            11, 4.74, 1.60, 3.85, 4.95, C_LINEN, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[
                ("Architecture & Isolation", 16, True, C_BROWN),
                ("1. Campus Scoping", 12, True, C_TERRA_DARK),
                ("Every feed, circle, study desk & insight isolated cleanly by campus_id", 11, False, C_SOFT),
                ("2. Privacy Separation", 12, True, C_TERRA_DARK),
                ("Public posts, zero-ID anonymous threads & private reflection_turns kept separate", 11, False, C_SOFT),
                ("3. Anti-Abuse & Controls", 12, True, C_TERRA_DARK),
                ("Unique emails, brute-force OTP lock, post/comment edit & cascade account delete", 11, False, C_SOFT),
            ], space_after_pt=5
        ),
        sp_rect(
            12, 8.83, 1.60, 3.85, 4.95, C_TERRA_SOFT, border_hex=C_TERRA, rounded=True,
            lines=[
                ("Key Iterations Built", 16, True, C_BROWN),
                ("•  Iter 1: Replaced single-college lock with independent Multi-Campus spaces & PS 05 roles.", 11, False, C_CHARCOAL),
                ("•  Iter 2: Simplified Home—1-line notes for good moods; Breathing Circle for stress.", 11, False, C_CHARCOAL),
                ("•  Iter 3: Upgraded single-reply journal to safe multi-turn reflection conversations.", 11, False, C_CHARCOAL),
                ("•  Iter 4: Added Unique Email, Email-OTP Forgot Password & 24h Demo Auto-Deletion.", 11, False, C_CHARCOAL),
            ], space_after_pt=7
        ),
    ]
    n6 = (
        "Built cleanly with zero heavy frameworks: Python 3 + 25-table SQLite + Vanilla JS SPA, featuring strict campus isolation, "
        "SHA-256 anonymous claim tokens, 6-digit Email OTP resets, and automatic 24-hour cleanup for temporary demo accounts."
    )
    slides.append((False, s6, n6))

    # 7. IMPACT & USE CASE
    s7 = content_chrome("Impact & Use Case", "Who will use it, and what is the real-world application?", 7)
    s7 += [
        sp_rect(
            10, 0.65, 1.60, 5.88, 5.00, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[
                ("Who Will Use It?", 17, True, C_TERRA_DARK),
                ("•  College Students: 1st-year freshers, hostelers, day scholars & introverted learners navigating adjustment and everyday stress.", 12, False, C_SOFT),
                ("•  Student Clubs & Peer Coordinators: Hosting low-pressure hobby circles, study sessions & quiet co-working rooms.", 12, False, C_SOFT),
                ("•  Campus Wellness Teams & Counsellors: Using live k-anonymized Campus Insights (>= 3) to reach cohorts early before crisis.", 12, False, C_SOFT),
                ("Sustainability (B2B SaaS): 100% free for students; any college can spin up an isolated Campus Space on our shared platform.", 11.8, True, C_BROWN),
            ], space_after_pt=9
        ),
        sp_rect(
            11, 6.80, 1.60, 5.88, 5.00, C_LINEN, border_hex=C_TERRA, rounded=True,
            lines=[
                ("Real-World Impact Measures", 17, True, C_BROWN),
                ("Measured ethically with consent—never screen time:", 12, True, C_TERRA_DARK),
                ("•  Repeat voluntary participation across ordinary weeks", 12, False, C_CHARCOAL),
                ("•  Supportive peer connections, Buddies & Quiet Study peers", 12, False, C_CHARCOAL),
                ("•  Anonymous 'Ask Without Judgement' Q&A easing silent stress", 12, False, C_CHARCOAL),
                ("•  Counsellor & 24x7 Tele-MANAS help-seeking pathways accessed", 12, False, C_CHARCOAL),
                ("•  Live K-Anonymized Campus Insights guide timely campus workshops before mid-sem exams.", 11.8, True, C_TERRA_DARK),
            ], space_after_pt=8
        ),
    ]
    n7 = (
        "MindSpace is an independent B2B campus SaaS platform—free for students, isolated per college, and already equipped with "
        "k-anonymized Campus Wellness Insights and student-owned privacy controls."
    )
    slides.append((False, s7, n7))

    # 8. FUTURE SCOPE
    s8 = content_chrome("Future Scope", "What can be scaled, and what are our next steps?", 8)
    scopes = [
        ("1. Campus Pilot & Verified Counsellors", "Launch a 1st-year pilot at PW Institute of Innovation, Pune replacing demo counsellor slots with verified staff & peer club leads.", C_TERRA_SOFT, C_TERRA),
        ("2. Regional Languages & Voice Support", "Add Hindi/Marathi/regional interface support and optional voice-to-text reflection for greater accessibility.", C_WHITE, C_BORDER),
        ("3. Institutional Domain Verification & SMTP", "Connect college .edu/.ac.in SSO verification and live campus mail servers for automated Email OTP onboarding.", C_LINEN, C_TERRA_BORDER),
        ("4. Lightweight Mobile PWA & Offline Sync", "Package as an installable low-data PWA so hostelers can journal offline and sync when back on campus Wi-Fi.", C_WHITE, C_BORDER),
    ]
    for idx, (st, sd, bg, brd) in enumerate(scopes):
        col = idx % 2
        row = idx // 2
        s8.append(
            sp_rect(
                10 + idx, 0.65 + col * 6.15, 1.65 + row * 2.58, 5.88, 2.30, bg, border_hex=brd, rounded=True,
                lines=[(st, 16, True, C_BROWN), (sd, 12.5, False, C_SOFT)], space_after_pt=10
            )
        )
    n8 = (
        "Next steps include piloting with verified campus counsellors, adding regional languages and low-bandwidth mobile access, "
        "launching anonymized campus trend dashboards, and scaling across universities."
    )
    slides.append((False, s8, n8))

    # 9. THANK YOU
    s9 = [
        sp_bg_image("rId3"),
        sp_rect(
            3, 1.45, 1.38, 10.43, 5.25, C_WHITE, border_hex=C_BORDER, rounded=True,
            lines=[("", 10, False, C_CHARCOAL)], pad_x=0, pad_y=0, radius_val=4500
        ),
        sp_rect(4, 1.45, 1.38, 10.43, 0.08, C_TERRA, rounded=False, pad_x=0, pad_y=0),
        sp_text(5, 1.8, 1.82, 9.73, 0.85, [("Thank You", 46, True, C_CHARCOAL)], align="ctr", space_after_pt=0),
        sp_text(6, 1.8, 2.75, 9.73, 0.45, [("MindSpace — Your Quiet Corner on Campus.", 20, True, C_TERRA)], align="ctr", space_after_pt=0),
        sp_rect(
            7, 2.35, 3.42, 8.63, 1.18, C_TERRA_SOFT, border_hex=C_TERRA_BORDER, rounded=True,
            lines=[("“Every student deserves a place to belong, a space to express, and support when they need it.”", 16.5, False, C_BROWN)],
            align="ctr", valign="ctr", pad_x=0.3, pad_y=0.14, space_after_pt=0
        ),
        sp_text(
            8, 2.0, 4.92, 9.33, 1.20,
            [
                ("THE QUIET COLLECTIVE", 11, True, C_TERRA_DARK),
                ("Presented by: Abhijeet Raj  •  PW Institute of Innovation, Pune", 13.5, True, C_CHARCOAL),
                ("NERDS ROOM — Pune Hacks  •  Problem Statement: PS 05", 11.5, False, C_SOFT),
            ],
            align="ctr", space_after_pt=6
        ),
    ]
    n9 = (
        "Thank you judges! I am Abhijeet Raj from PW Institute of Innovation, Pune, representing The Quiet Collective. "
        "We would love to answer your questions and show MindSpace live."
    )
    slides.append((False, s9, n9))

    return slides


def _slide_xml(shapes: list[str]) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld>'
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
    with open(BG_COVER_PATH, "rb") as f:
        bg_cover_bytes = f.read()
    with open(BG_CONTENT_PATH, "rb") as f:
        bg_content_bytes = f.read()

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
        '<Default Extension="png" ContentType="image/png"/>'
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
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="PuneHacks">'
        '<a:themeElements>'
        '<a:clrScheme name="PuneHacks">'
        '<a:dk1><a:srgbClr val="1C1A17"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="2C1E16"/></a:dk2><a:lt2><a:srgbClr val="FBF8F3"/></a:lt2>'
        '<a:accent1><a:srgbClr val="C46243"/></a:accent1><a:accent2><a:srgbClr val="9E482D"/></a:accent2>'
        '<a:accent3><a:srgbClr val="DFB8A9"/></a:accent3><a:accent4><a:srgbClr val="F6F1EA"/></a:accent4>'
        '<a:accent5><a:srgbClr val="52463E"/></a:accent5><a:accent6><a:srgbClr val="D8CFC4"/></a:accent6>'
        '<a:hlink><a:srgbClr val="C46243"/></a:hlink><a:folHlink><a:srgbClr val="9E482D"/></a:folHlink>'
        '</a:clrScheme>'
        '<a:fontScheme name="PuneHacks"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>'
        '<a:fmtScheme name="PuneHacks"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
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
        zf.writestr("ppt/media/bg_cover.png", bg_cover_bytes)
        zf.writestr("ppt/media/bg_content.png", bg_content_bytes)

        for i, (is_cover, shapes, notes) in enumerate(slides, start=1):
            bg_target = "../media/bg_cover.png" if is_cover else "../media/bg_content.png"
            zf.writestr(f"ppt/slides/slide{i}.xml", _slide_xml(shapes))
            zf.writestr(
                f"ppt/slides/_rels/slide{i}.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{i}.xml"/>'
                f'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{bg_target}"/>'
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
    def hdr(title: str, sub: str) -> str:
        return f"""
        <div class="t-title">{escape(title)}</div>
        <div class="t-sub">{escape(sub)}</div>
        <div class="t-rule"></div>
        """

    def ftr(num: int) -> str:
        return f"""
        <div class="ftr">
          <span>THE QUIET COLLECTIVE &bull; MindSpace (PS 05) &bull; PW Institute of Innovation, Pune</span>
          <strong>{num} / 9</strong>
        </div>
        """

    html = f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>MindSpace — Pune Hacks Official Template</title>
<style>
  @page {{ size: 13.333in 7.5in; margin: 0; }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    color: #1C1A17; background: #ccc;
    -webkit-print-color-adjust: exact; print-color-adjust: exact;
  }}
  .slide {{
    width: 13.333in; height: 7.5in; position: relative; overflow: hidden;
    page-break-after: always; display: flex; flex-direction: column;
    padding: 0.34in 0.65in 0.36in 0.65in;
    background-size: 100% 100%; background-repeat: no-repeat;
  }}
  .slide:last-child {{ page-break-after: auto; }}
  .bg-cover {{ background-image: url("template_assets/slide_bg_cover.png"); }}
  .bg-content {{ background-image: url("template_assets/slide_bg_content.png"); }}

  .t-title {{ font-family: Georgia, serif; font-size: 26pt; font-weight: 700; text-align: center; color: #1C1A17; margin-top: 0.02in; }}
  .t-sub {{ font-size: 11.5pt; font-weight: 700; text-align: center; color: #9E482D; margin-top: 0.06in; }}
  .t-rule {{ width: 2.3in; height: 3px; background: #C46243; margin: 0.10in auto 0.22in auto; }}
  .content {{ flex: 1; display: flex; flex-direction: column; }}
  .ftr {{ margin-top: auto; padding-top: 0.08in; display: flex; justify-content: space-between; font-size: 9.5pt; color: #52463E; }}
  .ftr strong {{ color: #9E482D; }}

  .card {{ background: rgba(255,255,255,0.96); border: 1px solid #D8CFC4; border-radius: 14px; padding: 0.18in 0.22in; }}
  .card-terra {{ background: rgba(247,234,228,0.96); border: 1px solid #DFB8A9; border-radius: 14px; padding: 0.18in 0.22in; }}
  .card-linen {{ background: rgba(246,241,234,0.96); border: 1px solid #D8CFC4; border-radius: 14px; padding: 0.18in 0.22in; }}
  .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 0.24in; }}
  .grid-3 {{ display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 0.24in; }}
  h3 {{ font-size: 16pt; font-weight: 700; margin-bottom: 0.10in; color: #2C1E16; }}
  .b-list {{ list-style: none; font-size: 12pt; line-height: 1.5; color: #52463E; }}
  .b-list li {{ margin-bottom: 0.07in; }}
</style>
</head>
<body>

<!-- SLIDE 1 -->
<section class="slide bg-cover" style="padding: 1.48in 0.85in 0.55in 0.85in;">
  <div style="display:inline-block; align-self:flex-start; background:#F7EAE4; border:1px solid #DFB8A9; border-radius:999px; padding:0.05in 0.18in; font-size:9.5pt; font-weight:700; color:#9E482D; margin-bottom:0.18in;">
    PS 05 — STUDENTS &middot; EMOTIONAL WELL-BEING
  </div>
  <div style="font-family:Georgia, serif; font-size:56pt; font-weight:700; color:#1C1A17; line-height:1.02; margin-bottom:0.10in;">MindSpace</div>
  <div style="font-family:Georgia, serif; font-size:22pt; font-weight:700; color:#C46243; margin-bottom:0.08in;">Your Quiet Corner on Campus.</div>
  <div style="font-size:14pt; color:#52463E; margin-bottom:0.35in;">A student community that supports everyday well-being.</div>
  <div style="width:6.15in; background:rgba(255,255,255,0.96); border:1px solid #D8CFC4; border-left:8px solid #C46243; border-radius:12px; padding:0.20in 0.28in;">
    <div style="font-size:8.5pt; font-weight:700; color:#C46243; letter-spacing:0.08em; margin-bottom:3px;">TEAM NAME</div>
    <div style="font-size:14pt; font-weight:700; color:#1C1A17; margin-bottom:0.12in;">THE QUIET COLLECTIVE</div>
    <div style="font-size:8.5pt; font-weight:700; color:#C46243; letter-spacing:0.08em; margin-bottom:3px;">PRESENTED BY</div>
    <div style="font-size:13pt; font-weight:700; color:#2C1E16;">Abhijeet Raj &bull; PW Institute of Innovation, Pune</div>
  </div>
</section>

<!-- SLIDE 2 -->
<section class="slide bg-content">
  {hdr("Problem Statement", "What problem are we solving, and why is it important?")}
  <div class="content">
    <div class="grid-2" style="flex:1;">
      <div class="card">
        <h3>What Problem Are We Solving?</h3>
        <ul class="b-list">
          <li>&bull;&nbsp; Student well-being is shaped not only by exam stress, but also by loneliness, identity, financial pressure, relationships, career uncertainty &amp; the need to belong.</li>
          <li>&bull;&nbsp; Many wellness apps are used only during a crisis because they rely on isolated mood logs, reminders, or one-off meditation tasks.</li>
          <li>&bull;&nbsp; Introverted &amp; shy students hesitate to share personal struggles under their real identity.</li>
        </ul>
      </div>
      <div class="card-terra">
        <h3 style="color:#9E482D;">Why Is It Important?</h3>
        <ul class="b-list" style="color:#1C1A17;">
          <li>&bull;&nbsp; Struggles happen throughout ordinary college weeks—not just before final exams.</li>
          <li>&bull;&nbsp; Passive mood logs ask how you feel and leave students alone with no real next step.</li>
          <li>&bull;&nbsp; Public social media adds comparison, popularity counts &amp; toxic comments.</li>
          <li><strong>&bull;&nbsp; Students need a positive, trusted campus space they have a genuine reason to return to—without addictive streaks or judgement.</strong></li>
        </ul>
      </div>
    </div>
    <div class="card-linen" style="border-color:#C46243; margin-top:0.20in; padding:0.16in 0.22in;">
      <strong style="font-size:12pt; color:#2C1E16;">PS 05 Core Need: Build an engaging, student-first emotional wellness ecosystem focused on belonging, meaningful interaction, self-understanding, and access to support.</strong>
    </div>
  </div>
  {ftr(2)}
</section>

<!-- SLIDE 3 -->
<section class="slide bg-content">
  {hdr("Your Solution", "What have we built, and how does it solve the problem?")}
  <div class="content" style="gap:0.20in;">
    <div class="card" style="border-color:#C46243;">
      <div style="font-size:15pt; font-weight:700; color:#9E482D; margin-bottom:6px;">What We Built: MindSpace — An Independent, Campus-Isolated Student Well-Being Platform</div>
      <div style="font-size:11.3pt; line-height:1.45;">A full-stack campus SaaS platform where each college runs in its own private campus space—turning optional mood check-ins into calming action, Campus Community, Zero-ID Anonymous Q&amp;A, multi-turn AI reflection, Quiet Study Rooms, and k-anonymized wellness insights.</div>
    </div>
    <div class="grid-2" style="flex:1;">
      <div class="card"><h3>1. Campus-Isolated Belonging</h3><p class="b-list">Separate campus spaces (Student, Club Lead, Wellness Team), Campus Community &amp; Interest Circles with &lsquo;Me too&rsquo; / &lsquo;Rooting for you&rsquo;—zero popularity scores.</p></div>
      <div class="card-terra"><h3>2. Zero-ID Anonymous Space</h3><p class="b-list" style="color:#1C1A17;">Separated tables store zero user IDs or emails. Rotating aliases, &lsquo;Ask Without Judgement&rsquo; Q&amp;A &amp; cryptographic token edit/delete keep shy students safe.</p></div>
      <div class="card-linen"><h3>3. Reflection, Breathing &amp; Quiet Study</h3><p class="b-list">Multi-turn AI reflection chat, &lsquo;What Helped Me&rsquo; private pattern cards, Guided Breathing Circle &amp; Live 25-Min Quiet Study Room (no camera/mic).</p></div>
      <div class="card" style="border-color:#C46243;"><h3>4. K-Anonymized Insights &amp; Care</h3><p class="b-list">Campus Insights (&ge; 3 students per theme) alerts wellness teams early, paired with verified 24x7 helplines (Tele-MANAS 14416, Kiran) &amp; Quick Hide.</p></div>
    </div>
  </div>
  {ftr(3)}
</section>

<!-- SLIDE 4 -->
<section class="slide bg-content">
  {hdr("Key Features", "What We Built in the Live Application")}
  <div class="content" style="gap:0.20in;">
    <div class="grid-3" style="flex:1;">
      <div class="card-terra" style="border-color:#C46243;"><h3>1. Adaptive Mood &amp; Breathing Circle</h3><p class="b-list" style="color:#1C1A17;">Optional check-in shows a light 1-line note on Happy/Calm days—and a 4-step Calming Reset + Breathing Circle (Start Exercise &amp; Sound) when stressed.</p></div>
      <div class="card"><h3>2. Campus Community &amp; Edit Control</h3><p class="b-list">Campus-scoped feeds &amp; 8 Interest Circles with one-per-account toggle reactions, Edit/Delete on own posts &amp; comments, Block/Report &amp; exit feedback.</p></div>
      <div class="card-linen"><h3>3. Zero-ID Anonymous Q&amp;A</h3><p class="b-list">Rotating aliases, &lsquo;Ask Without Judgement&rsquo; filter, anti-bullying pre-filter, distress-helpline alert, Leave anytime &amp; browser-claim edit/delete.</p></div>
    </div>
    <div class="grid-2" style="flex:1;">
      <div class="card"><h3>4. Multi-Turn Reflection &amp; Study Room</h3><p class="b-list">Continuing AI reflection chat + &lsquo;What Helped Me&rsquo; mood ribbon, Buddy Board with request withdrawal &amp; a Live 25-Min Quiet Study Room.</p></div>
      <div class="card-terra"><h3>5. Auth, 24h Demo &amp; Campus Insights</h3><p class="b-list" style="color:#1C1A17;">Unique Email + Username + Email-OTP Forgot Password, 24-hour auto-purging Demo Accounts, K-Anonymized Insights (&ge; 3), Quick Hide &amp; Full Delete.</p></div>
    </div>
  </div>
  {ftr(4)}
</section>

<!-- SLIDE 5 -->
<section class="slide bg-content">
  {hdr("Demo / Product", "Product Flow: End-to-End Student Experience")}
  <div class="content">
    <div class="grid-2" style="flex:1; gap:0.20in;">
      <div class="card" style="border-color:#C46243;"><h3 style="color:#9E482D;">1. Independent Auth &amp; Mood Popup</h3><div style="font-weight:700; margin-bottom:6px;">Choose your campus &amp; role—or try 24h Demo</div><ul class="b-list"><li>&bull; Email/Username login + Password eye + Instagram-style Email OTP reset</li><li>&bull; 24h ephemeral Demo auto-deletes after expiry; Mood check-in is optional</li></ul></div>
      <div class="card-linen"><h3>2. Campus &amp; Zero-ID Anonymous</h3><div style="font-weight:700; margin-bottom:6px;">Open connection or completely alias-only</div><ul class="b-list"><li>&bull; Campus Community &amp; Circles: posts + comments editable/deletable by You</li><li>&bull; Anonymous Space: Ask Without Judgement + rotating alias + Leave anytime</li></ul></div>
      <div class="card"><h3>3. Multi-Turn Reflect &amp; Quiet Study</h3><div style="font-weight:700; margin-bottom:6px;">Continuing AI chat, patterns &amp; silent co-work</div><ul class="b-list"><li>&bull; Private Reflection threads + &lsquo;What Helped Me&rsquo; personal mood ribbon</li><li>&bull; Buddy Board &amp; Live 25-Min Quiet Study Room (no camera, no mic, no ranks)</li></ul></div>
      <div class="card-terra"><h3>4. Campus Insights &amp; Safety Controls</h3><div style="font-weight:700; margin-bottom:6px;">Institutional trends &amp; student data ownership</div><ul class="b-list" style="color:#1C1A17;"><li>&bull; K-Anonymized (&ge; 3) Wellness Insights + Tele-MANAS 14416 helpline</li><li>&bull; 1-click Quick Hide screen privacy + Calm Still Mode + Full Export/Delete</li></ul></div>
    </div>
    <div class="card" style="background:#2C1E16; color:#fff; border-color:#2C1E16; margin-top:0.18in; padding:0.15in 0.22in;">
      <strong style="font-size:11.2pt;">Live Interactive App: Multi-Campus Auth (OTP + 24h Demo) &rarr; Mood Reset &rarr; Campus &amp; Anonymous Q&amp;A &rarr; Multi-Turn AI &rarr; Study Room &rarr; K-Anon Insights.</strong>
    </div>
  </div>
  {ftr(5)}
</section>

<!-- SLIDE 6 -->
<section class="slide bg-content">
  {hdr("Build Process", "Tools, Architecture & Real-World Iterations")}
  <div class="content">
    <div class="grid-3" style="flex:1;">
      <div class="card">
        <h3 style="color:#9E482D;">Tools &amp; Technologies</h3>
        <ul class="b-list">
          <li><strong>Frontend:</strong><br/>HTML5, CSS3 &amp; Vanilla JS (SPA navigation, Web Audio chime, Still Mode)</li>
          <li><strong>Backend &amp; Safety:</strong><br/>Python 3 REST API, Gemini / built-in multi-turn companion, SMTP / local OTP</li>
          <li><strong>Storage &amp; Security:</strong><br/>25-table SQLite, PBKDF2 + Email OTP, SHA-256 anon tokens, 24h demo auto-purge</li>
        </ul>
      </div>
      <div class="card-linen">
        <h3>Architecture &amp; Isolation</h3>
        <ul class="b-list">
          <li><strong style="color:#9E482D;">1. Campus Scoping</strong><br/>Every feed, circle, study desk &amp; insight isolated cleanly by campus_id</li>
          <li><strong style="color:#9E482D;">2. Privacy Separation</strong><br/>Public posts, zero-ID anonymous threads &amp; private reflection_turns kept separate</li>
          <li><strong style="color:#9E482D;">3. Anti-Abuse &amp; Controls</strong><br/>Unique emails, brute-force OTP lock, post/comment edit &amp; cascade account delete</li>
        </ul>
      </div>
      <div class="card-terra" style="border-color:#C46243;">
        <h3>Key Iterations Built</h3>
        <ul class="b-list" style="color:#1C1A17;">
          <li>&bull; Iter 1: Replaced single-college lock with independent Multi-Campus spaces &amp; PS 05 roles.</li>
          <li>&bull; Iter 2: Simplified Home—1-line notes for good moods; Breathing Circle for stress.</li>
          <li>&bull; Iter 3: Upgraded single-reply journal to safe multi-turn reflection conversations.</li>
          <li>&bull; Iter 4: Added Unique Email, Email-OTP Forgot Password &amp; 24h Demo Auto-Deletion.</li>
        </ul>
      </div>
    </div>
  </div>
  {ftr(6)}
</section>

<!-- SLIDE 7 -->
<section class="slide bg-content">
  {hdr("Impact & Use Case", "Who will use it, and what is the real-world application?")}
  <div class="content">
    <div class="grid-2" style="flex:1;">
      <div class="card">
        <h3 style="color:#9E482D;">Who Will Use It?</h3>
        <ul class="b-list">
          <li>&bull;&nbsp; College Students: 1st-year freshers, hostelers, day scholars &amp; introverted learners navigating adjustment and everyday stress.</li>
          <li>&bull;&nbsp; Student Clubs &amp; Peer Coordinators: Hosting low-pressure hobby circles, study sessions &amp; quiet co-working rooms.</li>
          <li>&bull;&nbsp; Campus Wellness Teams &amp; Counsellors: Using live k-anonymized Campus Insights (&ge; 3) to reach cohorts early before crisis.</li>
          <li><strong style="color:#2C1E16;">Sustainability (B2B SaaS): 100% free for students; any college can spin up an isolated Campus Space on our shared platform.</strong></li>
        </ul>
      </div>
      <div class="card-linen" style="border-color:#C46243;">
        <h3>Real-World Impact Measures</h3>
        <div style="font-size:12pt; font-weight:700; color:#9E482D; margin-bottom:10px;">Measured ethically with consent—never screen time:</div>
        <ul class="b-list" style="color:#1C1A17;">
          <li>&bull;&nbsp; Repeat voluntary participation across ordinary weeks</li>
          <li>&bull;&nbsp; Supportive peer connections, Buddies &amp; Quiet Study peers</li>
          <li>&bull;&nbsp; Anonymous &lsquo;Ask Without Judgement&rsquo; Q&amp;A easing silent stress</li>
          <li>&bull;&nbsp; Counsellor &amp; 24x7 Tele-MANAS help-seeking pathways accessed</li>
          <li><strong style="color:#9E482D;">&bull;&nbsp; Live K-Anonymized Campus Insights guide timely campus workshops before mid-sem exams.</strong></li>
        </ul>
      </div>
    </div>
  </div>
  {ftr(7)}
</section>

<!-- SLIDE 8 -->
<section class="slide bg-content">
  {hdr("Future Scope", "What can be scaled, and what are our next steps?")}
  <div class="content">
    <div class="grid-2" style="flex:1;">
      <div class="card-terra" style="border-color:#C46243;"><h3>1. Campus Pilot &amp; Verified Counsellors</h3><p class="b-list" style="color:#1C1A17;">Launch a 1st-year pilot at PW Institute of Innovation, Pune replacing demo counsellor slots with verified staff &amp; peer club leads.</p></div>
      <div class="card"><h3>2. Regional Languages &amp; Voice Support</h3><p class="b-list">Add Hindi/Marathi/regional interface support and optional voice-to-text reflection for greater accessibility.</p></div>
      <div class="card-linen"><h3>3. Institutional Domain Verification &amp; SMTP</h3><p class="b-list">Connect college .edu/.ac.in SSO verification and live campus mail servers for automated Email OTP onboarding.</p></div>
      <div class="card"><h3>4. Lightweight Mobile PWA &amp; Offline Sync</h3><p class="b-list">Package as an installable low-data PWA so hostelers can journal offline and sync when back on campus Wi-Fi.</p></div>
    </div>
  </div>
  {ftr(8)}
</section>

<!-- SLIDE 9 -->
<section class="slide bg-content" style="justify-content:center; align-items:center;">
  <div style="width:10.4in; background:rgba(255,255,255,0.97); border:1px solid #D8CFC4; border-top:7px solid #C46243; border-radius:18px; padding:0.40in 0.55in; text-align:center; margin-top:0.45in;">
    <div style="font-family:Georgia, serif; font-size:46pt; font-weight:700; color:#1C1A17; margin-bottom:0.10in;">Thank You</div>
    <div style="font-family:Georgia, serif; font-size:20pt; font-weight:700; color:#C46243; margin-bottom:0.24in;">MindSpace — Your Quiet Corner on Campus.</div>
    <div style="background:#F7EAE4; border:1px solid #DFB8A9; border-radius:14px; padding:0.22in 0.34in; font-family:Georgia, serif; font-size:16.5pt; color:#2C1E16; margin-bottom:0.26in;">
      &ldquo;Every student deserves a place to belong, a space to express, and support when they need it.&rdquo;
    </div>
    <div style="font-size:11pt; font-weight:700; letter-spacing:0.08em; color:#9E482D; margin-bottom:6px;">THE QUIET COLLECTIVE</div>
    <div style="font-size:13.5pt; font-weight:700; color:#1C1A17; margin-bottom:4px;">Presented by: Abhijeet Raj &bull; PW Institute of Innovation, Pune</div>
    <div style="font-size:11.5pt; color:#52463E;">NERDS ROOM — Pune Hacks &bull; Problem Statement: PS 05</div>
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
    print("Generated:", PPTX_PATH)
    print("Generated:", HTML_PATH)
