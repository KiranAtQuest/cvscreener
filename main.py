import os, io, re, json, asyncio
import psycopg2
from datetime import datetime, timedelta, timezone, date
from typing import List, Optional

import anthropic
import pdfplumber
from docx import Document
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable, Table, TableStyle
from fastapi import Cookie, Depends, FastAPI, UploadFile, File, Form, HTTPException, Response as FResponse
from fastapi.responses import Response, FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

import auth as _auth

app = FastAPI(title="CV Screener – Quest Alliance")

# ── Startup ────────────────────────────────────────────────────────────────────
@app.on_event("startup")
def startup():
    _auth.init_db()

# ── Auth routes ────────────────────────────────────────────────────────────────

@app.post("/api/auth/login")
async def login(
    username: str = Form(...),
    password: str = Form(...),
    response: FResponse = None,
):
    user = _auth.login_user(username, password)
    if not user:
        raise HTTPException(status_code=401, detail="Invalid username or password")
    token = _auth.make_token(user["username"], user["role"])
    resp = JSONResponse({"username": user["username"], "role": user["role"], "email": user["email"]})
    resp.set_cookie(
        "qs_token", token,
        httponly=True, samesite="lax", secure=False,  # set secure=True behind HTTPS
        max_age=_auth.JWT_EXPIRE_H * 3600,
    )
    return resp

@app.post("/api/auth/request-otp")
async def request_otp(username: str = Form(...)):
    user = _auth.get_user_by_username(username.strip())
    if not user or not user.get("email"):
        return JSONResponse({"ok": True})
    code = _auth.issue_otp(user["username"])
    try:
        loop = asyncio.get_event_loop()
        await loop.run_in_executor(
            None, _auth.send_otp_email, user["email"], user["username"], code
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Could not send email: {e}")
    return JSONResponse({"ok": True})

@app.post("/api/auth/verify-otp")
async def verify_otp(username: str = Form(...), code: str = Form(...)):
    user = _auth.get_user_by_username(username.strip())
    if not user:
        raise HTTPException(status_code=401, detail="Invalid code or code has expired.")
    if not _auth.verify_otp(user["username"], code.strip()):
        raise HTTPException(status_code=401, detail="Invalid code or code has expired.")
    token = _auth.make_token(user["username"], user["role"])
    resp = JSONResponse({"username": user["username"], "role": user["role"], "email": user["email"]})
    resp.set_cookie(
        "qs_token", token,
        httponly=True, samesite="lax", secure=False,
        max_age=_auth.JWT_EXPIRE_H * 3600,
    )
    return resp

@app.post("/api/auth/logout")
async def logout():
    resp = JSONResponse({"ok": True})
    resp.delete_cookie("qs_token")
    return resp

@app.get("/api/auth/me")
async def me(qs_token: Optional[str] = Cookie(default=None)):
    if not qs_token:
        raise HTTPException(status_code=401, detail="Not authenticated")
    user = _auth.get_current_user(qs_token)
    return {"username": user["username"], "role": user["role"], "email": user["email"]}

# ── Admin routes ───────────────────────────────────────────────────────────────

class NewUser(BaseModel):
    username: str
    email: str
    password: str
    role: str = "recruiter"

class UpdateUser(BaseModel):
    role: Optional[str] = None
    active: Optional[bool] = None
    password: Optional[str] = None

@app.get("/api/admin/users")
async def admin_list_users(qs_token: Optional[str] = Cookie(default=None)):
    _auth.require_admin(qs_token=qs_token)
    return _auth.list_users()

@app.post("/api/admin/users")
async def admin_create_user(body: NewUser, qs_token: Optional[str] = Cookie(default=None)):
    _auth.require_admin(qs_token=qs_token)
    try:
        uid = _auth.create_user(body.username, body.email, body.password, body.role)
    except psycopg2.errors.UniqueViolation:
        raise HTTPException(status_code=409, detail=f"Username '{body.username}' already exists.")
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
    return {"id": uid, "username": body.username}

@app.patch("/api/admin/users/{uid}")
async def admin_update_user(uid: int, body: UpdateUser, qs_token: Optional[str] = Cookie(default=None)):
    _auth.require_admin(qs_token=qs_token)
    fields = {k: v for k, v in body.model_dump().items() if v is not None}
    if fields:
        _auth.update_user(uid, **fields)
    return {"ok": True}

@app.delete("/api/admin/users/{uid}")
async def admin_delete_user(uid: int, qs_token: Optional[str] = Cookie(default=None)):
    _auth.require_admin(qs_token=qs_token)
    _auth.delete_user(uid)
    return {"ok": True}

@app.get("/api/admin/errors")
async def admin_get_errors(qs_token: Optional[str] = Cookie(default=None)):
    _auth.require_admin(qs_token=qs_token)
    return _auth.get_upload_errors()

class ErrorStatusUpdate(BaseModel):
    status: str = "resolved"

@app.patch("/api/admin/errors/{error_id}")
async def admin_update_error(error_id: int, body: ErrorStatusUpdate,
                              qs_token: Optional[str] = Cookie(default=None)):
    _auth.require_admin(qs_token=qs_token)
    _auth.update_error_status(error_id, body.status)
    return {"ok": True}

# ── Calibration notes routes ───────────────────────────────────────────────────

class CalibNote(BaseModel):
    note: str
    jd_hash: str = ""

@app.get("/api/jds")
async def list_jds(qs_token: Optional[str] = Cookie(default=None)):
    _auth.get_current_user(qs_token)
    return {"jds": _auth.list_jds()}

class SaveJdBody(BaseModel):
    role_title: str = ""
    jd_text: str

@app.post("/api/jds")
async def save_jd(body: SaveJdBody, qs_token: Optional[str] = Cookie(default=None)):
    user = _auth.get_current_user(qs_token)
    jd_id = _auth.save_jd(body.role_title.strip(), body.jd_text.strip(), user["username"])
    return {"id": jd_id}

@app.delete("/api/jds/{jd_id}")
async def delete_jd(jd_id: int, qs_token: Optional[str] = Cookie(default=None)):
    _auth.get_current_user(qs_token)
    _auth.delete_jd(jd_id)
    return {"ok": True}

@app.get("/api/calibration")
async def get_calibration(jd_hash: str = "", qs_token: Optional[str] = Cookie(default=None)):
    _auth.get_current_user(qs_token)
    return _auth.get_calibration_notes(jd_hash)

@app.post("/api/calibration")
async def add_calibration(body: CalibNote, qs_token: Optional[str] = Cookie(default=None)):
    user = _auth.get_current_user(qs_token)
    return _auth.add_calibration_note(body.note, user["username"], body.jd_hash)

@app.delete("/api/calibration/{note_id}")
async def delete_calibration(note_id: int, qs_token: Optional[str] = Cookie(default=None)):
    _auth.get_current_user(qs_token)
    _auth.delete_calibration_note(note_id)
    return {"ok": True}

# ── File parsing ───────────────────────────────────────────────────────────────

def _plain_error(filename: str, exc: Exception):
    msg = str(exc).lower()
    ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else "unknown"
    if "password" in msg or "encrypt" in msg:
        return (
            f"The file '{filename}' is password-protected and cannot be opened.",
            "Remove the password from the file before uploading. In Word/Acrobat go to File → Protect/Security and remove the password."
        )
    if "corrupt" in msg or "invalid" in msg or "bad" in msg:
        return (
            f"The file '{filename}' appears to be damaged or incomplete.",
            "Try re-saving from the original app (Word, Acrobat) and upload again."
        )
    if ext == "pdf":
        return (
            f"The PDF '{filename}' could not be read. It may be a scanned image without selectable text.",
            "Use an OCR tool (Adobe Acrobat, online2pdf.com) to convert the scanned PDF to text-based PDF before uploading."
        )
    if ext in ("doc", "docx"):
        return (
            f"The Word document '{filename}' could not be opened.",
            "Re-save the file as .docx in Microsoft Word or Google Docs, then upload again."
        )
    return (
        f"The file '{filename}' could not be read ({ext.upper()} format).",
        "Try converting the file to PDF or DOCX and uploading again. If the problem continues, contact your administrator."
    )

def extract_text_from_pdf(b: bytes) -> str:
    with pdfplumber.open(io.BytesIO(b)) as p:
        return "\n".join(pg.extract_text() or "" for pg in p.pages)

def extract_text_from_docx(b: bytes) -> str:
    return "\n".join(para.text for para in Document(io.BytesIO(b)).paragraphs)

def parse_bytes(b: bytes, name: str) -> str:
    n = name.lower()
    if n.endswith(".pdf"):            return extract_text_from_pdf(b)
    if n.endswith((".docx", ".doc")): return extract_text_from_docx(b)
    return b.decode("utf-8", errors="replace")

# ── Helpers ────────────────────────────────────────────────────────────────────

def candidate_key(r: dict) -> str:
    return r.get("filename") or r.get("name") or str(r.get("rank", ""))

def band(score: int):
    if score >= 85: return "strong",   "#E3F1FA", "#005A91", "#0075BC"
    if score >= 65: return "possible", "#FEF0DC", "#C76A0A", "#F7941D"
    return "weak", "#FDE7DE", "#C23A18", "#F15A29"

def get_api_key() -> str:
    key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not key:
        raise HTTPException(status_code=500, detail="ANTHROPIC_API_KEY not set on server.")
    return key

# ── Prompt ─────────────────────────────────────────────────────────────────────

def build_prompt(jd: str, competencies: str, cvs: dict, calibration: list,
                 past_examples: list = None) -> str:
    cv_block = "".join(
        f"\n---\nCV #{i} – {name}\n{text}\n"
        for i, (name, text) in enumerate(cvs.items(), 1)
    )
    calibration_block = ""
    if calibration:
        calibration_block = (
            "\n## Reviewer Calibration Notes\n"
            "Use these organisational preferences when scoring.\n"
            + "\n".join(f"- {ex}" for ex in calibration[-10:]) + "\n"
        )
    examples_block = ""
    if past_examples:
        lines = []
        for ex in past_examples[:15]:
            dec  = ex.get("final_decision", "").upper()
            score = ex.get("ai_score", "?")
            name  = ex.get("candidate_name", "Candidate")
            summ  = ex.get("summary", "")
            note  = ex.get("recruiter_note", "")
            line  = f"- {name} | AI score {score} → {dec}"
            if summ: line += f" | {summ[:120]}"
            if note: line += f" | Recruiter note: {note}"
            lines.append(line)
        examples_block = (
            "\n## Past Hiring Decisions for This Role (learn from these)\n"
            "These are real recruiter decisions for the same role. Calibrate your scoring "
            "so that candidates similar to SHORTLISTED examples score ≥65 and candidates "
            "similar to REJECTED examples score <65.\n"
            + "\n".join(lines) + "\n"
        )
    return f"""You are an expert HR screener for Quest Alliance, an NGO focused on youth skilling in India.

## Screening Process — Two Levels
This screening operates in two levels:

LEVEL 1 — FILTER (automatic): Candidates with an overall match score below 30 are junk
applications that do not meet minimum requirements and should not consume recruiter time.
Set "filtered": true for these candidates. Provide only minimal details for filtered candidates.

LEVEL 2 — RANK (for human review): Candidates scoring 30 or above are eligible and must be
ranked carefully for recruiter decision-making. Within eligible candidates:
  - Score 65–100: Strong/Possible match — recommend for shortlisting
  - Score 30–64: Weak match — eligible but recruiter should review carefully before deciding

## Job Description
{jd}

## Required Skill Competencies
{competencies or "(derive from JD)"}

## Universal Scoring Factor (applies to ALL roles)
Experience working with non-profit, NGO, social sector, or development organisations must be treated
as a significant positive signal for every candidate, regardless of role. Candidates with such
experience should score meaningfully higher (add 5-10 points to overall) than equally qualified
candidates without it. Reflect this in the "strengths" array and factor it into competency scores.
{calibration_block}{examples_block}
## Candidate CVs
{cv_block}

## Task
Review every candidate and return a JSON array sorted best-to-worst (highest overall score first,
filtered candidates at the end). Each object MUST have:
- "rank": integer from 1 (rank among ALL candidates including filtered)
- "filename": CV filename exactly as given
- "name": candidate's full name (extract from CV)
- "role": their current/most recent role title
- "years": integer years of total experience
- "location": city/state from CV
- "email": email address if present, else ""
- "phone": phone if present, else ""
- "overall": integer 0-100 match score
- "filtered": true if overall < 30 (Level 1 filter — junk application), else false
- "scores": array of 5 integers (one per competency) — empty array [] for filtered candidates
- "competency_labels": array of 5 strings (competency names) — empty array [] for filtered candidates
- "shortlisted": true if overall >= 65 AND filtered is false, else false
- "summary": for eligible candidates: 2-3 sentences that MUST reference specific role requirements from the JD and competencies — name the actual competency areas, relevant experience, and concrete evidence from the CV (organisations worked at, programmes managed, outcomes achieved). Do NOT write generic sentences like "has strong communication skills". For filtered: one sentence citing the specific minimum requirement they fail.
- "strengths": array of 2-4 short strings — empty [] for filtered candidates
- "gaps": array of 1-3 gap strings (for filtered, list the critical missing requirements)
- "flag": one-sentence verification note, or null
- "evidence": array of 2-3 objects with "label" and "text" — empty [] for filtered candidates
- "current_salary": candidate's current/last drawn salary as stated in the CV, or "" if not mentioned

Return ONLY the JSON array, no markdown fences."""

def extract_json(raw: str) -> list:
    cleaned = re.sub(r"^```[a-z]*\n?", "", raw.strip()).rstrip("` \n")
    if not cleaned.strip():
        cleaned = raw.strip()
    m = re.search(r'\[[\s\S]*\]', cleaned)
    if m:
        cleaned = m.group(0)
    return json.loads(cleaned)

# ── PDF export ─────────────────────────────────────────────────────────────────

def generate_pdf(results: list, role_title: str = "") -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=20*mm, rightMargin=20*mm,
                            topMargin=20*mm, bottomMargin=20*mm)
    QB = colors.HexColor("#0075BC")
    G, R = colors.HexColor("#2E7D32"), colors.HexColor("#C62828")
    LG   = colors.HexColor("#F5F5F5")
    def sty(name, **kw): return ParagraphStyle(name, **kw)
    T  = sty("T",  fontSize=22, textColor=colors.HexColor("#1A1A2E"), spaceAfter=2*mm, fontName="Helvetica-Bold")
    ST = sty("ST", fontSize=11, textColor=colors.gray, spaceAfter=6*mm, fontName="Helvetica")
    SC = sty("SC", fontSize=13, textColor=QB, spaceBefore=6*mm, spaceAfter=2*mm, fontName="Helvetica-Bold")
    NM = sty("NM", fontSize=12, textColor=colors.HexColor("#1A1A2E"), fontName="Helvetica-Bold", spaceAfter=1*mm)
    BD = sty("BD", fontSize=9,  textColor=colors.HexColor("#333"), fontName="Helvetica", spaceAfter=2*mm, leading=13)
    LB = sty("LB", fontSize=9,  textColor=colors.gray, fontName="Helvetica-Bold", spaceAfter=1*mm)
    FT = sty("FT", fontSize=8,  textColor=colors.gray, fontName="Helvetica-Oblique")

    sl  = [r for r in results if r.get("shortlisted")]
    no  = [r for r in results if not r.get("shortlisted")]
    date_str = datetime.now().strftime("%d %B %Y")
    story = [Paragraph("CV Screening Report", T)]
    role_part = f"Role: {role_title} · " if role_title else ""
    story.append(Paragraph(f"{role_part}Generated: {date_str} · Quest Alliance", ST))
    story.append(HRFlowable(width="100%", thickness=2, color=QB, spaceAfter=6*mm))
    hdr = Table([["Total Screened", "Shortlisted", "Not Shortlisted"]], colWidths=[55*mm]*3)
    hdr.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1),colors.HexColor("#1A1A2E")),
        ("TEXTCOLOR",(0,0),(-1,-1),colors.white),
        ("FONTNAME",(0,0),(-1,-1),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),10),
        ("ALIGN",(0,0),(-1,-1),"CENTER"),("VALIGN",(0,0),(-1,-1),"MIDDLE"),
        ("TOPPADDING",(0,0),(-1,-1),3*mm),("BOTTOMPADDING",(0,0),(-1,-1),3*mm),
    ]))
    summ = Table([[str(len(results)), str(len(sl)), str(len(no))]], colWidths=[55*mm]*3)
    summ.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#1A1A2E")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("FONTNAME",(0,0),(-1,-1),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),11),
        ("ALIGN",(0,0),(-1,-1),"CENTER"),("VALIGN",(0,0),(-1,-1),"MIDDLE"),
        ("TOPPADDING",(0,0),(-1,-1),4*mm),("BOTTOMPADDING",(0,0),(-1,-1),4*mm),
        ("BOX",(0,0),(-1,-1),.5,colors.lightgrey),("INNERGRID",(0,0),(-1,-1),.5,colors.lightgrey),
    ]))
    story.extend([hdr, summ, Spacer(1,8*mm)])

    def cblock(r, is_sl):
        sc = r.get("overall", 0)
        sl_label = "SHORTLISTED" if is_sl else "NOT SHORTLISTED"
        sl_color = G if is_sl else R
        story.append(Paragraph(f"#{r.get('rank','')} · {r.get('name', r.get('filename',''))}", NM))
        story.append(Paragraph(
            f'<font color="{sl_color.hexval()}">{sl_label}</font>  ·  Score: <b>{sc}/100</b>  ·  '
            f'{r.get("role","")}  ·  {r.get("location","")}', BD))
        story.append(Paragraph(r.get("summary",""), BD))
        ct = Table([[Paragraph("Strengths", LB), Paragraph("Gaps", LB)],
                    [Paragraph(" · ".join(r.get("strengths",[])) or "—", BD),
                     Paragraph(" · ".join(r.get("gaps",[])) or "—", BD)]],
                   colWidths=[82*mm, 82*mm])
        ct.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,0),LG),("VALIGN",(0,0),(-1,-1),"TOP"),
            ("LEFTPADDING",(0,0),(-1,-1),3*mm),("RIGHTPADDING",(0,0),(-1,-1),3*mm),
            ("TOPPADDING",(0,0),(-1,-1),2*mm),("BOTTOMPADDING",(0,0),(-1,-1),2*mm),
            ("BOX",(0,0),(-1,-1),.5,colors.lightgrey),("INNERGRID",(0,0),(-1,-1),.5,colors.lightgrey),
        ]))
        story.extend([ct, Spacer(1,5*mm),
                      HRFlowable(width="100%", thickness=.5, color=colors.lightgrey, spaceAfter=4*mm)])

    if sl:
        story.append(Paragraph(f"✓ Shortlisted ({len(sl)})", SC))
        story.append(HRFlowable(width="100%", thickness=1, color=G, spaceAfter=4*mm))
        for r in sl: cblock(r, True)
    if no:
        story.append(Paragraph(f"✗ Not Shortlisted ({len(no)})", SC))
        story.append(HRFlowable(width="100%", thickness=1, color=R, spaceAfter=4*mm))
        for r in no: cblock(r, False)
    story.append(Spacer(1,4*mm))
    story.append(Paragraph(
        "Generated by Quest CV Screener · Powered by Claude AI · "
        "Scores are AI-generated and should be used alongside human review.", FT))
    doc.build(story)
    return buf.getvalue()

# ── Excel export ───────────────────────────────────────────────────────────────

def generate_excel(results: list, role_title: str = "", history: dict = None, score_feedback: dict = None) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    score_feedback = score_feedback or {}
    wb = Workbook()

    BLUE  = "FF0075BC"; GREEN = "FF1B6E2E"; RED = "FFC62828"
    AMBER = "FFE65100"; LGREY = "FFF4F7FA"; WHITE = "FFFFFFFF"; DARK = "FF1A1A2E"
    COMP_HDR = "FF1565C0"

    hdr_font  = Font(name="Calibri", bold=True, color=WHITE, size=11)
    hdr_fill  = PatternFill("solid", fgColor=DARK)
    comp_fill = PatternFill("solid", fgColor=COMP_HDR)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin      = Side(style="thin", color="FFE4E9EF")
    border    = Border(left=thin, right=thin, top=thin, bottom=thin)

    eligible = [r for r in results if not r.get("filtered")]
    filtered = [r for r in results if r.get("filtered")]

    # Derive competency labels from first eligible candidate that has them
    comp_labels = []
    for r in eligible:
        lbs = r.get("competency_labels", [])
        if lbs:
            comp_labels = lbs
            break

    def comp_color(sc):
        if sc >= 70: return GREEN
        if sc >= 40: return AMBER
        return RED

    def band_color(sc):
        if sc >= 65: return GREEN
        if sc >= 30: return AMBER
        return RED

    # ── Sheet 1: Screening Results ──────────────────────────────────────────────
    ws = wb.active
    ws.title = "Screening Results"

    title_text = f"CV Screening Report — {role_title}" if role_title else "CV Screening Report"
    ws.append([title_text, "", "", "", "", "", f"Generated: {datetime.now().strftime('%d %B %Y')}"])
    ws["A1"].font = Font(name="Calibri", bold=True, size=14, color=BLUE)
    ws.merge_cells("A1:F1")
    ws["G1"].font = Font(name="Calibri", size=10, color="FF5E6675")
    ws["G1"].alignment = Alignment(horizontal="right")
    ws.append([f"Eligible for review: {len(eligible)}   |   Auto-filtered (below 30%): {len(filtered)}"])
    ws["A2"].font = Font(name="Calibri", size=10, color="FF5E6675")
    ws.append([])

    fixed_left  = ["Rank", "Name", "Current Role", "Yrs Exp", "Location",
                   "Overall Score (/100)", "Band", "Status"]
    fixed_right = ["Evidence from CV", "Strengths", "Gaps", "Fit Summary",
                   "Flag / Verify", "Email", "Phone", "Filename"]
    columns = fixed_left + [f"{lb}\n(/100)" for lb in comp_labels] + fixed_right

    ws.append(columns)
    hdr_row = ws.max_row
    for col_idx, _ in enumerate(columns, 1):
        is_comp = len(fixed_left) < col_idx <= len(fixed_left) + len(comp_labels)
        cell = ws.cell(row=hdr_row, column=col_idx)
        cell.font = hdr_font
        cell.fill = comp_fill if is_comp else hdr_fill
        cell.alignment = hdr_align
        cell.border = border
    ws.row_dimensions[hdr_row].height = 36

    for r in eligible + filtered:
        sc    = r.get("overall", 0)
        bname, _, _, _ = band(sc)
        sl    = r.get("shortlisted")
        is_f  = r.get("filtered", False)
        status = "Auto-filtered" if is_f else ("Shortlisted" if sl is True else "Rejected" if sl is False else "Pending")
        scores = r.get("scores", [])
        evidence_text = "\n".join(
            f"{ev.get('label','')}: {ev.get('text','')}"
            for ev in r.get("evidence", []) if ev.get("text")
        )
        row_vals = (
            [r.get("rank",""), r.get("name", r.get("filename","")),
             r.get("role",""), r.get("years",""), r.get("location",""),
             sc, bname.capitalize(), status]
            + [scores[i] if i < len(scores) else "" for i in range(len(comp_labels))]
            + [evidence_text,
               "; ".join(r.get("strengths",[])), "; ".join(r.get("gaps",[])),
               r.get("summary",""), r.get("flag","") or "",
               r.get("email",""), r.get("phone",""), r.get("filename","")]
        )
        ws.append(row_vals)
        data_row = ws.max_row

        for col_idx in range(1, len(columns)+1):
            cell = ws.cell(row=data_row, column=col_idx)
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            cell.border = border
            if data_row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LGREY)

        # Overall score: color-coded
        sc_cell = ws.cell(row=data_row, column=6)
        sc_cell.font = Font(name="Calibri", bold=True, color=WHITE, size=11)
        sc_cell.fill = PatternFill("solid", fgColor=band_color(sc))
        sc_cell.alignment = Alignment(horizontal="center", vertical="top")

        # Band cell
        b_cell = ws.cell(row=data_row, column=7)
        b_cell.font = Font(name="Calibri", bold=True, color=WHITE, size=10)
        b_cell.fill = PatternFill("solid", fgColor=band_color(sc))

        # Status cell
        st_cell = ws.cell(row=data_row, column=8)
        if sl is True:
            st_cell.font = Font(name="Calibri", bold=True, color=WHITE)
            st_cell.fill = PatternFill("solid", fgColor=GREEN)
        elif sl is False:
            st_cell.font = Font(name="Calibri", bold=True, color=WHITE)
            st_cell.fill = PatternFill("solid", fgColor=RED)
        elif is_f:
            st_cell.font = Font(name="Calibri", italic=True, color="FF888888")

        # Competency score cells: individually color-coded
        for i in range(len(comp_labels)):
            col_idx = len(fixed_left) + 1 + i
            cell = ws.cell(row=data_row, column=col_idx)
            if isinstance(cell.value, int):
                cell.font = Font(name="Calibri", bold=True, color=WHITE, size=10)
                cell.fill = PatternFill("solid", fgColor=comp_color(cell.value))
                cell.alignment = Alignment(horizontal="center", vertical="top")

    left_widths  = [5, 22, 22, 8, 16, 10, 10, 12]
    comp_widths  = [14] * len(comp_labels)
    right_widths = [45, 35, 28, 55, 30, 22, 14, 24]
    for i, w in enumerate(left_widths + comp_widths + right_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = f"A{hdr_row+1}"

    # ── Sheet 2: Evidence Detail ────────────────────────────────────────────────
    ws2 = wb.create_sheet("Evidence Detail")
    ws2.append([title_text, "", "", f"Generated: {datetime.now().strftime('%d %B %Y')}"])
    ws2["A1"].font = Font(name="Calibri", bold=True, size=13, color=BLUE)
    ws2.merge_cells("A1:C1")
    ws2.append(["Verbatim CV evidence supporting each candidate's score — for hiring manager review."])
    ws2["A2"].font = Font(name="Calibri", size=10, color="FF5E6675")
    ws2.append([])

    ev_cols = ["Candidate", "Overall Score", "Status", "Evidence Label", "Evidence from CV", "Strengths", "Gaps"]
    ws2.append(ev_cols)
    ev_hdr = ws2.max_row
    for col_idx in range(1, len(ev_cols)+1):
        cell = ws2.cell(row=ev_hdr, column=col_idx)
        cell.font = hdr_font; cell.fill = hdr_fill
        cell.alignment = hdr_align; cell.border = border
    ws2.row_dimensions[ev_hdr].height = 22

    for r in eligible:
        sc   = r.get("overall", 0)
        sl   = r.get("shortlisted")
        name = r.get("name", r.get("filename",""))
        status = "Shortlisted" if sl is True else "Rejected" if sl is False else "Pending"
        evidence  = r.get("evidence", [])
        strengths = "; ".join(r.get("strengths", []))
        gaps      = "; ".join(r.get("gaps", []))
        items = evidence if evidence else [{"label": "Summary", "text": r.get("summary","")}]
        for i, ev in enumerate(items):
            ws2.append([
                name      if i == 0 else "",
                sc        if i == 0 else "",
                status    if i == 0 else "",
                ev.get("label",""),
                ev.get("text",""),
                strengths if i == 0 else "",
                gaps      if i == 0 else "",
            ])
            row_idx = ws2.max_row
            for col_idx in range(1, len(ev_cols)+1):
                cell = ws2.cell(row=row_idx, column=col_idx)
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                cell.border = border

    for col, w in zip(["A","B","C","D","E","F","G"], [22, 8, 12, 22, 60, 35, 28]):
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = f"A{ev_hdr+1}"

    # ── Sheet 3: Status History ─────────────────────────────────────────────────
    if history:
        wh = wb.create_sheet("Status History")
        wh.append(["Candidate", "Action", "Timestamp"])
        for col_idx in range(1, 4):
            cell = wh.cell(row=1, column=col_idx)
            cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = hdr_align
        for e in sorted([e for v in history.values() for e in v], key=lambda e: e["ts"], reverse=True):
            wh.append([e.get("name",""), e.get("action","").capitalize(), e.get("ts","")])
            row_idx = wh.max_row
            for col_idx in range(1, 4):
                wh.cell(row=row_idx, column=col_idx).alignment = Alignment(horizontal="left", vertical="center")
                wh.cell(row=row_idx, column=col_idx).border = border
        for col, w in zip(["A","B","C"], [24, 16, 22]):
            wh.column_dimensions[col].width = w
        wh.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

@app.post("/api/parse-jd")
async def parse_jd(file: UploadFile = File(...), qs_token: Optional[str] = Cookie(default=None)):
    user = _auth.get_current_user(qs_token)
    try:
        b = await file.read()
        text = parse_bytes(b, file.filename)
        return {"text": text}
    except Exception as e:
        error_plain, fix_suggestion = _plain_error(file.filename, e)
        ext = file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else "unknown"
        try:
            _auth.log_upload_error(file.filename, ext, "JD upload", user["username"],
                                   type(e).__name__, error_plain, fix_suggestion)
        except Exception:
            pass
        raise HTTPException(status_code=400, detail=error_plain)


@app.post("/api/detect-competencies")
async def detect_competencies(jd: str = Form(...), qs_token: Optional[str] = Cookie(default=None)):
    _auth.get_current_user(qs_token)
    client = anthropic.Anthropic(api_key=get_api_key())
    msg = client.messages.create(
        model="claude-opus-4-8", max_tokens=300,
        messages=[{"role": "user", "content":
            f"Extract exactly 5 key skill competencies from this job description. "
            f"Return ONLY a JSON array of 5 short strings (3-5 words each), nothing else.\n\n{jd}"}]
    )
    raw = msg.content[0].text.strip()
    raw = re.sub(r"^```[a-z]*\n?", "", raw).rstrip("` \n")
    return {"competencies": json.loads(raw)}


@app.post("/api/screen")
async def screen(
    jd: str = Form(...),
    competencies: str = Form(""),
    calibration: str = Form("[]"),
    role_title: str = Form(""),
    files: List[UploadFile] = File(...),
    qs_token: Optional[str] = Cookie(default=None),
):
    user = _auth.get_current_user(qs_token)
    cvs = {}
    for f in files:
        try:
            cvs[f.filename] = parse_bytes(await f.read(), f.filename)
        except Exception as e:
            error_plain, fix_suggestion = _plain_error(f.filename, e)
            ext = f.filename.rsplit(".", 1)[-1].lower() if "." in f.filename else "unknown"
            try:
                _auth.log_upload_error(f.filename, ext, role_title or "unknown",
                                       user["username"], type(e).__name__, error_plain, fix_suggestion)
            except Exception:
                pass
            raise HTTPException(status_code=400, detail=error_plain)

    calib = json.loads(calibration)
    past_examples = _auth.get_screening_examples(role_title) if role_title else []

    client = anthropic.Anthropic(api_key=get_api_key())
    msg = client.messages.create(
        model="claude-opus-4-8", max_tokens=16000,
        messages=[{"role": "user", "content": build_prompt(jd, competencies, cvs, calib, past_examples)}]
    )
    truncated = msg.stop_reason == "max_tokens"
    raw = msg.content[0].text if msg.content else ""
    if not raw:
        raise HTTPException(status_code=502, detail="Claude returned an empty response.")
    try:
        results = extract_json(raw)
    except Exception as e:
        raise HTTPException(status_code=502, detail=f"Could not parse Claude response: {e}\n\n{raw[:500]}")
    return {"results": results, "truncated": truncated, "past_examples_used": len(past_examples)}


# ── Feedback / learning routes ─────────────────────────────────────────────────

class FeedbackExample(BaseModel):
    candidate_name: str
    ai_score: int
    final_decision: str   # "shortlisted" or "rejected"
    summary: str = ""
    strengths: str = ""
    gaps: str = ""
    recruiter_note: str = ""

class FeedbackBody(BaseModel):
    role_title: str
    examples: List[FeedbackExample]

@app.post("/api/feedback")
async def save_feedback(body: FeedbackBody, qs_token: Optional[str] = Cookie(default=None)):
    user = _auth.get_current_user(qs_token)
    if not body.role_title.strip():
        raise HTTPException(status_code=400, detail="role_title is required to save learning examples")
    _auth.save_screening_examples(
        body.role_title,
        [ex.model_dump() for ex in body.examples],
        user["username"],
    )
    return {"saved": len(body.examples), "role_title": body.role_title}

@app.get("/api/feedback/roles")
async def feedback_roles(qs_token: Optional[str] = Cookie(default=None)):
    _auth.get_current_user(qs_token)
    return _auth.list_example_roles()

@app.get("/api/feedback/{role_title}")
async def feedback_for_role(role_title: str, qs_token: Optional[str] = Cookie(default=None)):
    _auth.get_current_user(qs_token)
    return _auth.get_screening_examples(role_title)


class ExportBody(BaseModel):
    results: list
    role_title: str = ""
    history: dict = {}
    score_feedback: dict = {}


@app.post("/api/export/pdf")
async def export_pdf(body: ExportBody, qs_token: Optional[str] = Cookie(default=None)):
    _auth.get_current_user(qs_token)
    pdf = generate_pdf(body.results, body.role_title)
    filename = f"CV_Screening_{datetime.now().strftime('%Y-%m-%d')}.pdf"
    return Response(
        pdf,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/api/export/excel")
async def export_excel(body: ExportBody, qs_token: Optional[str] = Cookie(default=None)):
    _auth.get_current_user(qs_token)
    xlsx = generate_excel(body.results, body.role_title, body.history, body.score_feedback)
    filename = f"CV_Screening_{datetime.now().strftime('%Y-%m-%d')}.xlsx"
    return Response(
        xlsx,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# ── Zoho Recruit integration ───────────────────────────────────────────────────

def get_zoho_access_token() -> str:
    accounts_url = os.environ.get("ZOHO_ACCOUNTS_URL", "https://accounts.zoho.in")
    r = __import__("requests").post(
        f"{accounts_url}/oauth/v2/token",
        data={
            "grant_type": "refresh_token",
            "client_id":     os.environ.get("ZOHO_CLIENT_ID", ""),
            "client_secret": os.environ.get("ZOHO_CLIENT_SECRET", ""),
            "refresh_token": os.environ.get("ZOHO_REFRESH_TOKEN", ""),
        },
        timeout=30,
    )
    if not r.ok:
        raise HTTPException(status_code=502, detail=f"Zoho auth failed: {r.text[:200]}")
    data = r.json()
    if "access_token" not in data:
        raise HTTPException(status_code=502, detail=f"Zoho token missing: {data}")
    return data["access_token"]


@app.get("/api/zoho/debug-candidate")
async def zoho_debug_candidate(
    id: str = "",
    qs_token: Optional[str] = Cookie(default=None),
):
    """Return raw Zoho fields for one candidate ID — for debugging only."""
    _auth.require_admin(qs_token=qs_token)
    recruit_url = os.environ.get("ZOHO_RECRUIT_URL", "https://recruit.zoho.in")
    token = get_zoho_access_token()
    headers = {"Authorization": f"Zoho-oauthtoken {token}", "Accept": "application/json"}
    import requests as _req
    # Try COQL to join candidates with job openings
    query = f"SELECT id, Full_Name, Posting_Title FROM Candidates WHERE id = {id}"
    resp = _req.post(f"{recruit_url}/recruit/v2/coql", headers=headers,
                     json={"select_query": query}, timeout=20)
    return {"coql": {"status": resp.status_code, "body": resp.json() if resp.ok else resp.text[:400]}}


@app.get("/api/zoho/candidate-roles")
async def zoho_candidate_roles(
    ids: str = "",
    qs_token: Optional[str] = Cookie(default=None),
):
    """Given comma-separated Zoho candidate IDs, return {id: posting_title}."""
    _auth.get_current_user(qs_token)
    if not ids.strip():
        return {}
    id_list = [i.strip() for i in ids.split(",") if i.strip()]
    if not id_list:
        return {}

    recruit_url = os.environ.get("ZOHO_RECRUIT_URL", "https://recruit.zoho.in")
    token = get_zoho_access_token()
    headers = {"Authorization": f"Zoho-oauthtoken {token}", "Accept": "application/json"}

    mapping = {}
    import requests as _req
    from concurrent.futures import ThreadPoolExecutor, as_completed

    def fetch_one(cid):
        resp = _req.get(
            f"{recruit_url}/recruit/v2/Submissions/search",
            headers=headers,
            params={"criteria": f"(Candidate_Id:equals:{cid})", "fields": "Posting_Title", "per_page": 1},
            timeout=20,
        )
        if not resp.ok or resp.status_code == 204:
            return cid, ""
        data = resp.json().get("data", [])
        if data:
            return cid, data[0].get("Posting_Title") or ""
        return cid, ""

    with ThreadPoolExecutor(max_workers=10) as ex:
        futures = {ex.submit(fetch_one, cid): cid for cid in id_list}
        for fut in as_completed(futures):
            cid, title = fut.result()
            if title:
                mapping[cid] = title
    return mapping


# ── Google Drive integration ───────────────────────────────────────────────────

def get_drive_service():
    sa_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "")
    if not sa_json:
        raise HTTPException(status_code=500, detail="GOOGLE_SERVICE_ACCOUNT_JSON not configured on server.")
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    info = json.loads(sa_json)
    print(f"[drive] using service account: {info.get('client_email', 'unknown')}")
    creds = service_account.Credentials.from_service_account_info(
        info, scopes=["https://www.googleapis.com/auth/drive"]
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def load_salary_from_manifest(service) -> dict:
    """Fetch the most-recent CV_Download_Manifest CSV from Drive and return {candidate_id: salary}."""
    import csv as _csv
    folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "")
    if not folder_id:
        return {}
    try:
        from googleapiclient.http import MediaIoBaseDownload as _DL
        r = service.files().list(
            q=f"'{folder_id}' in parents and name contains 'Manifest' and trashed=false",
            fields="files(id,name,createdTime,mimeType,parents)",
            orderBy="createdTime desc",
            pageSize=20,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        files = r.get("files", [])
        # Sort newest first
        files.sort(key=lambda f: f.get("createdTime", ""), reverse=True)
        print(f"[salary-manifest] found {len(files)} manifest files: {[f['name'] for f in files]}")
        if not files:
            return {}
        # Try manifests newest-first; use first one that has a Current_Salary column
        for manifest_file in files:
            fid = manifest_file["id"]
            fname = manifest_file.get("name", "")
            mime = manifest_file.get("mimeType", "")
            print(f"[salary-manifest] trying {fname} (mime={mime})")
            buf = io.BytesIO()
            # Google Sheets files need export; plain CSV files use get_media
            if "vnd.google-apps" in mime:
                req = service.files().export_media(fileId=fid, mimeType="text/csv")
            else:
                req = service.files().get_media(fileId=fid, supportsAllDrives=True)
            dl = _DL(buf, req)
            while True:
                _, done = dl.next_chunk()
                if done:
                    break
            size = buf.tell()
            buf.seek(0)
            print(f"[salary-manifest] downloaded {size} bytes")
            reader = _csv.DictReader(io.TextIOWrapper(buf, encoding="utf-8-sig"))
            rows = list(reader)
            cols = list(rows[0].keys()) if rows else []
            print(f"[salary-manifest] rows={len(rows)} cols={cols}")
            if not rows:
                continue
            if "Current_Salary" not in cols:
                print(f"[salary-manifest] no Current_Salary column, skipping")
                continue
            mapping = {}
            for row in rows:
                cid = (row.get("Candidate_ID") or "").strip()
                sal = (row.get("Current_Salary") or "").strip()
                if cid and sal:
                    mapping[cid] = sal
            print(f"[salary-manifest] mapped {len(mapping)} candidates with salary")
            if mapping:
                return mapping
        return {}
    except Exception as exc:
        import traceback
        print(f"[load_salary_from_manifest] error: {exc}\n{traceback.format_exc()}")
        return {}


def load_manifest_map(service) -> dict:
    """Return {candidate_id: {salary, drive_url, cv_file_name}} from the most-recent manifest CSV."""
    import csv as _csv
    folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "")
    if not folder_id:
        return {}
    try:
        from googleapiclient.http import MediaIoBaseDownload as _DL
        r = service.files().list(
            q=f"'{folder_id}' in parents and name contains 'Manifest' and trashed=false",
            fields="files(id,name,createdTime,mimeType)",
            orderBy="createdTime desc", pageSize=20,
            supportsAllDrives=True, includeItemsFromAllDrives=True,
        ).execute()
        files = r.get("files", [])
        files.sort(key=lambda f: f.get("createdTime", ""), reverse=True)
        if not files:
            return {}
        # Use the newest manifest that has Candidate_ID column
        for manifest_file in files:
            fid = manifest_file["id"]
            mime = manifest_file.get("mimeType", "")
            buf = io.BytesIO()
            if "vnd.google-apps" in mime:
                req = service.files().export_media(fileId=fid, mimeType="text/csv")
            else:
                req = service.files().get_media(fileId=fid, supportsAllDrives=True)
            dl = _DL(buf, req)
            while True:
                _, done = dl.next_chunk()
                if done:
                    break
            buf.seek(0)
            reader = _csv.DictReader(io.TextIOWrapper(buf, encoding="utf-8-sig"))
            rows = list(reader)
            if not rows or "Candidate_ID" not in (rows[0].keys()):
                continue
            mapping = {}
            for row in rows:
                cid = (row.get("Candidate_ID") or "").strip()
                if not cid:
                    continue
                mapping[cid] = {
                    "salary": (row.get("Current_Salary") or "").strip(),
                    "drive_url": (row.get("Drive_URL") or "").strip(),
                    "cv_file_name": (row.get("CV_File_Name") or "").strip(),
                }
            if mapping:
                return mapping
        return {}
    except Exception as exc:
        print(f"[load_manifest_map] error: {exc}")
        return {}


def load_manifest_date_map(service) -> dict:
    """Return {cv_file_name: attachment_created_time_iso} from all manifest CSVs in Drive."""
    import csv as _csv
    folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "")
    if not folder_id:
        return {}
    try:
        from googleapiclient.http import MediaIoBaseDownload as _DL
        r = service.files().list(
            q=f"'{folder_id}' in parents and name contains 'Manifest' and trashed=false",
            fields="files(id,name,createdTime,mimeType)",
            orderBy="createdTime desc",
            pageSize=50,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        files = r.get("files", [])
        files.sort(key=lambda f: f.get("createdTime", ""), reverse=True)
        date_map: dict = {}
        for manifest_file in files:
            fid = manifest_file["id"]
            mime = manifest_file.get("mimeType", "")
            buf = io.BytesIO()
            if "vnd.google-apps" in mime:
                req = service.files().export_media(fileId=fid, mimeType="text/csv")
            else:
                req = service.files().get_media(fileId=fid, supportsAllDrives=True)
            dl = _DL(buf, req)
            while True:
                _, done = dl.next_chunk()
                if done:
                    break
            buf.seek(0)
            reader = _csv.DictReader(io.TextIOWrapper(buf, encoding="utf-8-sig"))
            for row in reader:
                fname = (row.get("CV_File_Name") or "").strip()
                atime = (row.get("Attachment_Created_Time") or "").strip()
                if fname and atime and fname not in date_map:
                    date_map[fname] = atime
        print(f"[manifest-date-map] built map with {len(date_map)} entries from {len(files)} manifests")
        return date_map
    except Exception as exc:
        import traceback
        print(f"[load_manifest_date_map] error: {exc}\n{traceback.format_exc()}")
        return {}


@app.get("/api/drive/debug")
async def drive_debug(qs_token: Optional[str] = Cookie(default=None)):
    """Return raw file count and mimeType breakdown for the Drive folder — admin only."""
    _auth.require_admin(qs_token=qs_token)
    folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "")
    service = get_drive_service()
    page = service.files().list(
        q=f"'{folder_id}' in parents and trashed=false",
        fields="files(id,name,mimeType,createdTime)",
        pageSize=1000,
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()
    files = page.get("files", [])
    from collections import Counter
    mime_counts = dict(Counter(f["mimeType"] for f in files))
    ext_counts  = dict(Counter(os.path.splitext(f["name"].lower())[1] for f in files))
    return {"total": len(files), "mime_types": mime_counts, "extensions": ext_counts,
            "sample": files[:5]}


@app.get("/api/drive/salary-map")
async def drive_salary_map(qs_token: Optional[str] = Cookie(default=None)):
    """Return {candidate_id: salary} from the most recent manifest CSV in Drive."""
    _auth.get_current_user(qs_token)
    service = get_drive_service()
    return load_salary_from_manifest(service)


@app.get("/api/drive/salary-map/debug")
async def drive_salary_map_debug(qs_token: Optional[str] = Cookie(default=None)):
    """Admin debug: show manifest files found and their columns."""
    _auth.require_admin(qs_token=qs_token)
    import csv as _csv
    from googleapiclient.http import MediaIoBaseDownload as _DL
    folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "")
    service = get_drive_service()
    results = service.files().list(
        q=f"'{folder_id}' in parents and name contains 'CV_Download_Manifest' and trashed=false",
        fields="files(id,name,createdTime,mimeType)",
        orderBy="createdTime desc",
        pageSize=5,
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()
    files = results.get("files", [])
    out = []
    for f in files:
        info = {"id": f["id"], "name": f["name"], "createdTime": f["createdTime"], "mimeType": f["mimeType"]}
        try:
            buf = io.BytesIO()
            if "vnd.google-apps" in f.get("mimeType", ""):
                req = service.files().export_media(fileId=f["id"], mimeType="text/csv")
            else:
                req = service.files().get_media(fileId=f["id"], supportsAllDrives=True)
            dl = _DL(buf, req)
            while True:
                _, done = dl.next_chunk()
                if done:
                    break
            buf.seek(0)
            reader = _csv.DictReader(io.TextIOWrapper(buf, encoding="utf-8-sig"))
            rows = list(reader)
            info["columns"] = list(rows[0].keys()) if rows else []
            info["row_count"] = len(rows)
            has_salary = "Current_Salary" in info["columns"]
            info["has_salary_column"] = has_salary
            if has_salary:
                filled = sum(1 for r in rows if (r.get("Current_Salary") or "").strip())
                info["rows_with_salary"] = filled
                info["sample_salaries"] = [r.get("Current_Salary","") for r in rows[:5]]
        except Exception as exc:
            info["error"] = str(exc)
        out.append(info)
    return {"manifests": out, "salary_map_size": len(load_salary_from_manifest(service))}


@app.get("/api/drive/files")
async def drive_list_files(
    from_date: str = "",
    to_date: str = "",
    qs_token: Optional[str] = Cookie(default=None),
):
    _auth.get_current_user(qs_token)
    folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "")
    if not folder_id:
        raise HTTPException(status_code=500, detail="GOOGLE_DRIVE_FOLDER_ID not configured on server.")

    # Defaults: last 90 days
    today = datetime.now(timezone.utc).date()
    if not from_date:
        from_date = (today - timedelta(days=90)).isoformat()
    if not to_date:
        to_date = today.isoformat()

    from_dt = datetime.fromisoformat(from_date)
    to_dt   = datetime.fromisoformat(to_date)

    ALLOWED_EXTS = {".pdf", ".doc", ".docx", ".rtf", ".odt", ".txt"}

    service = get_drive_service()
    print(f"[drive/files] folder_id={folder_id} from={from_date} to={to_date}")

    # Load manifest date map — Attachment_Created_Time is the real Zoho application date.
    # Drive createdTime = upload time (batch backfill made all files appear on the same day),
    # so we filter by manifest date instead and fall back to Drive createdTime only when missing.
    date_map = load_manifest_date_map(service)
    print(f"[drive/files] manifest date_map has {len(date_map)} entries")

    # Fetch ALL non-trashed CV files in the folder (no createdTime filter in the query)
    q = (
        f"'{folder_id}' in parents"
        f" and trashed = false"
        f" and mimeType != 'application/vnd.google-apps.folder'"
    )
    all_files = []
    page_token = None
    while True:
        kwargs = dict(
            q=q,
            fields="nextPageToken,files(id,name,createdTime,size,mimeType,parents)",
            orderBy="createdTime desc",
            pageSize=1000,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        if page_token:
            kwargs["pageToken"] = page_token
        page = service.files().list(**kwargs).execute()
        batch = page.get("files", [])
        all_files.extend(batch)
        print(f"[drive/files] page returned {len(batch)} files, total so far {len(all_files)}")
        page_token = page.get("nextPageToken")
        if not page_token:
            break

    # Filter to CV file extensions
    cv_files = [f for f in all_files
                if os.path.splitext(f.get("name", "").lower())[1] in ALLOWED_EXTS]

    # Apply date filter using manifest date only; files not in manifest are excluded
    # (Drive createdTime = upload time for backfilled files, not the real application date)
    def file_date(f):
        name = f.get("name", "")
        manifest_ts = date_map.get(name, "")
        if manifest_ts:
            try:
                return datetime.fromisoformat(manifest_ts.replace("Z", "+00:00")).date()
            except Exception:
                pass
        return None  # No manifest entry → exclude from date-filtered results

    in_range = []
    for f in cv_files:
        d = file_date(f)
        if d is not None and from_dt.date() <= d <= to_dt.date():
            f["manifest_date"] = d.isoformat()
            in_range.append(f)
    files = in_range
    print(f"[drive/files] total={len(all_files)} cv_files={len(cv_files)} in_range={len(files)}")
    return {"files": files, "from_date": from_date, "to_date": to_date,
            "count": len(files), "total_in_folder": len(all_files)}


class DriveScreenBody(BaseModel):
    jd: str
    competencies: str = ""
    calibration: list = []
    role_title: str = ""
    file_ids: List[str]


@app.post("/api/drive/screen")
async def drive_screen(body: DriveScreenBody, qs_token: Optional[str] = Cookie(default=None)):
    user = _auth.get_current_user(qs_token)
    folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "")
    if not folder_id:
        raise HTTPException(status_code=500, detail="GOOGLE_DRIVE_FOLDER_ID not configured on server.")

    service = get_drive_service()
    from googleapiclient.http import MediaIoBaseDownload

    cvs = {}
    for fid in body.file_ids:
        meta = service.files().get(fileId=fid, fields="id,name,mimeType", supportsAllDrives=True).execute()
        fname = meta.get("name", fid)
        buf = io.BytesIO()
        request = service.files().get_media(fileId=fid, supportsAllDrives=True)
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        try:
            cvs[fname] = parse_bytes(buf.getvalue(), fname)
        except Exception as e:
            error_plain, fix_suggestion = _plain_error(fname, e)
            ext = fname.rsplit(".", 1)[-1].lower() if "." in fname else "unknown"
            try:
                _auth.log_upload_error(fname, ext, body.role_title or "Drive import",
                                       user["username"], type(e).__name__, error_plain, fix_suggestion)
            except Exception:
                pass

    if not cvs:
        raise HTTPException(status_code=400, detail="No files could be read from Drive.")

    past_examples = _auth.get_screening_examples(body.role_title) if body.role_title else []
    client = anthropic.Anthropic(api_key=get_api_key())
    msg = client.messages.create(
        model="claude-opus-4-8", max_tokens=16000,
        messages=[{"role": "user", "content": build_prompt(
            body.jd, body.competencies, cvs, body.calibration, past_examples
        )}]
    )
    truncated = msg.stop_reason == "max_tokens"
    raw = msg.content[0].text if msg.content else ""
    if not raw:
        raise HTTPException(status_code=502, detail="Claude returned an empty response.")
    try:
        results = extract_json(raw)
    except Exception as e:
        raise HTTPException(status_code=502, detail=f"Could not parse Claude response: {e}\n\n{raw[:500]}")

    # Overlay salary and drive_url from manifest (Zoho data, more reliable than CV text extraction)
    manifest_map = load_manifest_map(service)
    if manifest_map:
        for r in results:
            fname = r.get("filename", "")
            # Filename format: {candidate_id}_{position}_{name}_{file}
            cid = fname.split("_")[0] if fname else ""
            if cid and cid in manifest_map:
                entry = manifest_map[cid]
                if entry.get("salary") and not r.get("current_salary"):
                    r["current_salary"] = entry["salary"]
                    r["salary_source"] = "zoho"
                if entry.get("drive_url") and not r.get("drive_url"):
                    r["drive_url"] = entry["drive_url"]

    # Auto-save screening results so stats are populated
    if results and body.role_title:
        try:
            _auth.save_screening_examples(body.role_title, results, user["username"])
        except Exception as _e:
            print(f"[drive/screen] warning: could not auto-save examples: {_e}")

    return {"results": results, "truncated": truncated, "past_examples_used": len(past_examples)}


# ── Stats ──────────────────────────────────────────────────────────────────────
@app.get("/api/stats")
async def get_stats(user: dict = Depends(_auth.get_current_user)):
    with _auth._conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT COUNT(*) AS total,
                  COUNT(*) FILTER (WHERE final_decision='SHORTLIST') AS shortlisted,
                  COUNT(*) FILTER (WHERE final_decision='MAYBE') AS maybe,
                  COUNT(*) FILTER (WHERE final_decision='REJECT') AS rejected,
                  ROUND(AVG(ai_score)::numeric, 1) AS avg_score,
                  COUNT(*) FILTER (WHERE created_at >= NOW() - INTERVAL '7 days') AS last_7d,
                  COUNT(*) FILTER (WHERE created_at >= NOW() - INTERVAL '30 days') AS last_30d,
                  COUNT(*) FILTER (WHERE created_at::date = CURRENT_DATE) AS today
                FROM screening_examples
            """)
            totals = dict(cur.fetchone() or {})

            cur.execute("""
                SELECT role_title, COUNT(*) AS count
                FROM screening_examples
                GROUP BY role_title ORDER BY count DESC LIMIT 10
            """)
            by_role = [dict(r) for r in cur.fetchall()]

            cur.execute("""
                SELECT TO_CHAR(created_at::date,'YYYY-MM-DD') AS day, COUNT(*) AS count
                FROM screening_examples
                WHERE created_at >= NOW() - INTERVAL '14 days'
                GROUP BY day ORDER BY day
            """)
            daily = [dict(r) for r in cur.fetchall()]

            cur.execute("""
                SELECT candidate_name, role_title, ai_score, final_decision, created_at
                FROM screening_examples ORDER BY created_at DESC LIMIT 10
            """)
            recent = [dict(r) for r in cur.fetchall()]

            cur.execute("SELECT COUNT(*) AS n FROM saved_jds")
            jd_count = (cur.fetchone() or {}).get("n", 0)

            cur.execute("""
                SELECT created_by, COUNT(*) AS count
                FROM screening_examples
                GROUP BY created_by ORDER BY count DESC LIMIT 10
            """)
            by_user = [dict(r) for r in cur.fetchall()]

    for row in recent:
        if row.get("created_at"):
            row["created_at"] = row["created_at"].isoformat()

    return {
        "totals": totals,
        "by_role": by_role,
        "daily": daily,
        "recent": recent,
        "jd_count": int(jd_count),
        "by_user": by_user,
    }


# ── Serve frontend ─────────────────────────────────────────────────────────────
app.mount("/static", StaticFiles(directory="static"), name="static")

@app.get("/")
async def root():
    return FileResponse("static/index.html")
