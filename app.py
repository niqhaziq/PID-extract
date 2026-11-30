"""Technical Bid Evaluation (TBE) Assistant

Upload a criteria Excel + one or more bidder proposals (vector PDF).
Gemini reads each proposal and fills in what the bidder offers for every
requirement. The result is the SAME criteria Excel with extra columns per bidder.
"""
import io
import json
import math
import re
import time

import fitz  # PyMuPDF - reads text from PDFs
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------
# SETTINGS YOU MAY WANT TO CHANGE
# ----------------------------------------------------------------------
DEFAULT_MODEL = "gemini-2.5-flash"

STATUSES = ["Compliant", "Deviation", "Non-compliant", "Provided", "Not found", "Unclear"]
STATUS_FILL = {
    "Compliant": "C6EFCE",
    "Provided": "DDEBF7",
    "Deviation": "FFEB9C",
    "Non-compliant": "FFC7CE",
    "Not found": "D9D9D9",
    "Unclear": "F8CBAD",
}
RESULT_COLS = ["Row", "Item", "Path", "Requirement", "Offer", "Status", "Ref", "Evidence"]


# ----------------------------------------------------------------------
# 1. READING THE CRITERIA EXCEL
# ----------------------------------------------------------------------
def clean(v):
    """Turn any cell value into tidy one-line text."""
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""


def shorten(text, n=70):
    return text if len(text) <= n else text[: n - 1] + "…"


def detect_layout(ws):
    """Find the header row and the 'Item No' / 'Description' columns."""
    for r in range(1, min(ws.max_row, 40) + 1):
        for c in range(1, min(ws.max_column, 12) + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip().lower() in (
                "description", "requirement", "requirements", "specification"
            ):
                top = bottom = r
                for rng in ws.merged_cells.ranges:  # header may span 2 rows
                    if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
                        top, bottom = rng.min_row, rng.max_row
                return {"item_col": c - 1 if c > 1 else 0, "desc_col": c,
                        "header_top": top, "header_bottom": bottom}
    return {"item_col": 1, "desc_col": 2, "header_top": 1, "header_bottom": 1}


SECTION_RE = re.compile(r"^[A-Z](\.\d+)*$")      # B, B.1, C.1.1
LETTER_RE = re.compile(r"^[a-z]{1,2}\)$")         # a) b) i)


def parse_criteria(ws, layout):
    """Return (requirements, groups).

    A 'requirement' is a row we ask the AI about (a row with no sub-items).
    A 'group' is a heading row (it has sub-items below it).
    Each requirement carries its 'path' (the headings above it) so the AI
    knows which equipment / section it belongs to.
    """
    parsed, num, letter_open = [], 0, False
    for r in range(layout["first_row"], ws.max_row + 1):
        raw = ws.cell(r, layout["item_col"]).value if layout["item_col"] else None
        # numbering: whole numbers or "=A15+1" style formulas. These sit one level
        # deeper when they follow a lettered heading such as "a) Layout".
        if isinstance(raw, (int, float)) and not isinstance(raw, bool):
            num, code = int(raw), str(int(raw))
            level = 6 if letter_open else 5
        elif isinstance(raw, str) and raw.startswith("="):
            num += 1
            code = str(num)
            level = 6 if letter_open else 5
        else:
            code = clean(raw)
            if not code:
                level = 4
            elif SECTION_RE.match(code):
                level = 1 + code.count(".")
            elif LETTER_RE.match(code):
                level = 5
            else:
                level = 6
            if level <= 4:
                letter_open = False
            elif level == 5:
                letter_open = True
        text = clean(ws.cell(r, layout["desc_col"]).value)
        if text:
            parsed.append({"row": r, "code": code, "text": text, "level": level})

    reqs, groups, stack = [], [], []
    for i, p in enumerate(parsed):
        while stack and stack[-1][0] >= p["level"]:
            stack.pop()
        path = " > ".join(t for _, t in stack)
        is_group = i + 1 < len(parsed) and parsed[i + 1]["level"] > p["level"]
        entry = {"row": p["row"], "code": p["code"], "text": p["text"], "path": path}
        (groups if is_group else reqs).append(entry)
        stack.append((p["level"], shorten(f'{p["code"]} {p["text"]}'.strip(), 90)))
    return reqs, groups


# ----------------------------------------------------------------------
# 2. READING THE BIDDER PDFs
# ----------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def extract_pdf(file_bytes):
    """Return ([(page_no, text), ...], [pages_without_text], total_pages)."""
    doc = fitz.open(stream=file_bytes, filetype="pdf")
    pages, empty = [], []
    for i, page in enumerate(doc, start=1):
        t = page.get_text("text", sort=True).strip()
        if t:
            pages.append((i, t))
        else:
            empty.append(i)
    return pages, empty, len(doc)


def assemble_proposal(files):
    """Join all PDFs of one bidder into one text with page markers."""
    parts, total_pages, empty_info = [], 0, []
    for f in files:
        pages, empty, n = extract_pdf(f.getvalue())
        name = re.sub(r"\.pdf$", "", f.name, flags=re.I)[:40]
        total_pages += n
        if empty:
            empty_info.append(f"{f.name}: pages {empty[:15]}{'…' if len(empty) > 15 else ''}")
        for pno, t in pages:
            parts.append(f"\n[[{name} | page {pno}]]\n{t}")
    return "".join(parts), total_pages, empty_info


# ----------------------------------------------------------------------
# 3. ASKING GEMINI
# ----------------------------------------------------------------------
def build_prompt(title, proposal, batch):
    lines = []
    for rq in batch:
        where = f"[{rq['path']}] " if rq["path"] else ""
        lines.append(f"id={rq['row']} | {where}{rq['code']} {rq['text']}".strip())
    return (
        "You are a senior technical bid evaluator.\n\n"
        f"EVALUATION CONTEXT: {title}\n\n"
        "Below is the text extracted from the bidder's proposal (PDF). "
        "Page markers look like [[file | page N]].\n\n"
        "=== BIDDER PROPOSAL START ===\n" + proposal + "\n=== BIDDER PROPOSAL END ===\n\n"
        "TASK: For EACH requirement below, find what the bidder offers in the proposal.\n"
        "Each line is: id | [section path] item text. The section path shows which "
        "equipment / section the item belongs to (for example MAIN vs SECONDARY unit).\n\n"
        "REQUIREMENTS:\n" + "\n".join(lines) + "\n\n"
        "RULES:\n"
        "1. Use ONLY the proposal text above. Never guess and never use outside knowledge.\n"
        "2. If the proposal gives one common value for several units, use it and mention that.\n"
        "3. offer = short statement of what the bidder offers (value with units, standard, "
        "model, or Yes/No plus a few words). Empty string if not found.\n"
        "4. status = exactly one of:\n"
        "   Compliant     - proposal clearly meets the requirement (all SHALL conditions).\n"
        "   Deviation     - proposal offers something different, partial, optional or with exceptions.\n"
        "   Non-compliant - proposal clearly states it does not meet the requirement.\n"
        "   Provided      - the criteria row only asks for data (no required value) and the bidder gave it.\n"
        "   Not found     - the proposal does not mention it.\n"
        "   Unclear       - mentioned but ambiguous or contradictory.\n"
        "5. ref = file and page where found, e.g. \"Offer p.12\" (several allowed). Empty if not found.\n"
        "6. evidence = short verbatim quote (max 30 words) copied from the proposal. Empty if not found.\n"
        "7. Return ONLY a JSON array with one object for EVERY id, keys: "
        "\"id\", \"offer\", \"status\", \"ref\", \"evidence\"."
    )


def call_gemini(client, model, prompt, log, max_tries=5):
    from google.genai import types  # imported here so the app starts even if missing

    last = None
    for attempt in range(max_tries):
        try:
            resp = client.models.generate_content(
                model=model.replace("models/", ""),
                contents=prompt,
                config=types.GenerateContentConfig(
                    temperature=0.0, response_mime_type="application/json"
                ),
            )
            text = resp.text
            if text:
                return text
            last = RuntimeError("Empty answer from Gemini")
        except Exception as e:  # noqa: BLE001
            last = e
            msg = str(e)
            temporary = any(k in msg for k in ("429", "RESOURCE_EXHAUSTED", "500", "503", "504", "UNAVAILABLE", "overloaded"))
            if not temporary:
                raise
        wait = 25 * (attempt + 1)
        log(f"Gemini is busy or rate-limited. Waiting {wait}s then retrying ({attempt + 1}/{max_tries})…")
        time.sleep(wait)
    raise last


def parse_ai_json(text):
    t = re.sub(r"^```(?:json)?|```$", "", text.strip(), flags=re.M).strip()
    try:
        data = json.loads(t)
    except json.JSONDecodeError:
        a, b = t.find("["), t.rfind("]")
        if a == -1 or b == -1:
            raise
        data = json.loads(t[a: b + 1])
    if isinstance(data, dict):  # {"results": [...]}
        data = next((v for v in data.values() if isinstance(v, list)), [data])
    return data


def norm_status(s):
    s = clean(s).lower()
    for st_ in STATUSES:
        if s == st_.lower():
            return st_
    if s in ("complies", "compliant with requirement", "yes", "met"):
        return "Compliant"
    if s in ("not compliant", "no"):
        return "Non-compliant"
    if s in ("not stated", "not mentioned", "missing", "not provided"):
        return "Not found"
    return "Unclear"


FATAL_RE = re.compile(r"API key|API_KEY|PERMISSION_DENIED|NOT_FOUND|INVALID_ARGUMENT|\b(400|403|404)\b")


def evaluate_bidder(client, model, title, proposal, reqs, batch_size, pause, log, tick):
    """Ask Gemini for every requirement, in batches. Returns {row: answer}."""
    answers = {}
    for i in range(0, len(reqs), batch_size):
        batch = reqs[i: i + batch_size]
        err, by_id = "", {}
        try:
            raw = call_gemini(client, model, build_prompt(title, proposal, batch), log)
            for it in parse_ai_json(raw):
                try:
                    by_id[int(str(it.get("id")).strip())] = it
                except (ValueError, AttributeError):
                    pass
        except Exception as e:  # noqa: BLE001
            if FATAL_RE.search(str(e)):
                raise
            err = str(e)[:200]
        for rq in batch:
            it = by_id.get(rq["row"])
            if it:
                answers[rq["row"]] = {
                    "Offer": clean(it.get("offer")),
                    "Status": norm_status(it.get("status")),
                    "Ref": clean(it.get("ref")),
                    "Evidence": clean(it.get("evidence")),
                }
            else:
                answers[rq["row"]] = {"Offer": "", "Status": "Unclear", "Ref": "",
                                      "Evidence": f"No answer from AI. {err}".strip()}
        tick()
        if i + batch_size < len(reqs) and pause:
            time.sleep(pause)
    return answers


def results_to_df(reqs, answers):
    rows = []
    for rq in reqs:
        a = answers.get(rq["row"], {})
        rows.append({
            "Row": rq["row"], "Item": rq["code"], "Path": rq["path"], "Requirement": rq["text"],
            "Offer": a.get("Offer", ""), "Status": a.get("Status", "Unclear"),
            "Ref": a.get("Ref", ""), "Evidence": a.get("Evidence", ""),
        })
    return pd.DataFrame(rows, columns=RESULT_COLS)


# ----------------------------------------------------------------------
# 4. WRITING THE OUTPUT EXCEL
# ----------------------------------------------------------------------
def build_workbook(ctx, results):
    """Copy of the original criteria sheet + 4 columns per bidder + Summary sheet."""
    wb = load_workbook(io.BytesIO(ctx["crit_bytes"]))
    ws = wb[ctx["sheet"]]
    lay = ctx["layout"]
    top, bottom, first = lay["header_top"], lay["header_bottom"], lay["first_row"]

    side = Side(style="thin", color="999999")
    border = Border(left=side, right=side, top=side, bottom=side)
    head_fill = PatternFill("solid", fgColor="D9E1F2")
    labels = ["Bidder's Offer", "Status", "Ref. (page)", "Evidence (quote)"]
    widths = [45, 15, 16, 50]

    def head(cell, text):
        cell.value = text
        cell.font = Font(bold=True)
        cell.fill = head_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    status_col = {}
    col = lay["desc_col"] + 1
    for name, df in results.items():
        if bottom > top:  # two-row header: bidder name on top, labels below
            ws.merge_cells(start_row=top, start_column=col, end_row=top, end_column=col + 3)
            head(ws.cell(top, col), name)
            for k in range(1, 4):
                ws.cell(top, col + k).border = border
            for k, lab in enumerate(labels):
                head(ws.cell(bottom, col + k), lab)
        else:
            for k, lab in enumerate(labels):
                head(ws.cell(top, col + k), f"{name} - {lab}")
        for k, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(col + k)].width = w

        for rec in df.to_dict("records"):
            r = int(rec["Row"])
            vals = [rec["Offer"], rec["Status"], rec["Ref"], rec["Evidence"]]
            lines = 1
            for k, v in enumerate(vals):
                v = "" if v is None else str(v)
                try:
                    c = ws.cell(r, col + k, v)
                except AttributeError:  # merged cell - skip
                    continue
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.border = border
                if k == 1 and v in STATUS_FILL:
                    c.fill = PatternFill("solid", fgColor=STATUS_FILL[v])
                    c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
                lines = max(lines, math.ceil(len(v) / max(widths[k] * 1.1, 1)))
            cur = ws.row_dimensions[r].height
            if cur is not None and lines * 15 > cur:
                ws.row_dimensions[r].height = min(lines * 15, 250)
        status_col[name] = get_column_letter(col + 1)
        col += 4

    # ---- Summary sheet (counts are live formulas) ----
    sm = wb.create_sheet("TBE Summary")
    sm["A1"] = "TBE SUMMARY - AI first pass. An engineer must verify every line against the proposals."
    sm["A1"].font = Font(bold=True)
    for j, h in enumerate(["Bidder"] + STATUSES + ["Total"], start=1):
        head(sm.cell(3, j), h)
    last = ws.max_row
    sheet_ref = ws.title.replace("'", "''")
    for i, (name, L) in enumerate(status_col.items(), start=4):
        sm.cell(i, 1, name).border = border
        rng = f"'{sheet_ref}'!${L}${first}:${L}${last}"
        for j, s in enumerate(STATUSES, start=2):
            c = sm.cell(i, j, f'=COUNTIF({rng},"{s}")')
            c.border = border
            c.alignment = Alignment(horizontal="center")
        t = sm.cell(i, len(STATUSES) + 2, f"=SUM(B{i}:{get_column_letter(len(STATUSES) + 1)}{i})")
        t.border = border
        t.alignment = Alignment(horizontal="center")
    sm.column_dimensions["A"].width = 28
    for j in range(2, len(STATUSES) + 3):
        sm.column_dimensions[get_column_letter(j)].width = 15

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ----------------------------------------------------------------------
# 5. THE WEB PAGE
# ----------------------------------------------------------------------
def get_api_key():
    try:
        key = st.secrets.get("GEMINI_API_KEY", "")
    except Exception:  # noqa: BLE001  (no secrets file)
        key = ""
    if key:
        st.sidebar.success("Gemini key found in Secrets")
        return key
    return st.sidebar.text_input("Gemini API key", type="password",
                                 help="Or save it in Streamlit Secrets as GEMINI_API_KEY")


@st.cache_data(ttl=3600, show_spinner=False)
def list_gemini_models(api_key):
    from google import genai

    client = genai.Client(api_key=api_key)
    names = []
    for m in client.models.list():
        n = (m.name or "").replace("models/", "")
        acts = getattr(m, "supported_actions", None) or []
        low = n.lower()
        if "generateContent" not in acts or not low.startswith("gemini"):
            continue
        if any(x in low for x in ("embedding", "image", "tts", "live", "audio", "robotics", "computer", "learnlm")):
            continue
        names.append(n)
    return sorted(names, key=lambda n: ("flash" not in n, n))


def main():
    st.set_page_config(page_title="TBE Assistant", layout="wide")
    st.title("Technical Bid Evaluation Assistant")
    st.caption("Upload the criteria Excel and each bidder's proposal (vector PDF). "
               "Gemini fills in the bidder's offer for every requirement. "
               "This is a first-pass draft - always verify against the proposals.")

    # ---------------- sidebar ----------------
    with st.sidebar:
        st.header("Settings")
        api_key = get_api_key()
        model = DEFAULT_MODEL
        if api_key:
            try:
                models = list_gemini_models(api_key)
                if models:
                    model = st.selectbox("Gemini model", models,
                                         index=models.index(DEFAULT_MODEL) if DEFAULT_MODEL in models else 0)
                else:
                    model = st.text_input("Gemini model", DEFAULT_MODEL)
            except Exception as e:  # noqa: BLE001
                st.warning(f"Could not list models ({str(e)[:80]}). Check the key.")
                model = st.text_input("Gemini model", DEFAULT_MODEL)
        batch_size = st.number_input("Requirements per AI call", 5, 80, 40,
                                     help="Bigger = fewer calls (good for free-tier limits).")
        pause = st.number_input("Pause between AI calls (seconds)", 0, 120, 15)
        test_n = st.number_input("TEST RUN: only first N requirements (0 = all)", 0, 1000, 10,
                                 help="Start small to check results and cost before a full run.")
        max_chars = st.number_input("Max proposal size per bidder (characters)", 100_000, 4_000_000, 800_000,
                                    step=100_000, help="About 4 characters = 1 token. Longer text is cut.")

    # ---------------- step 1 ----------------
    st.header("1. Evaluation criteria (Excel)")
    crit = st.file_uploader("Criteria Excel (.xlsx)", type=["xlsx"], key="crit")
    reqs, ctx_new = [], None
    if crit:
        crit_bytes = crit.getvalue()
        try:
            wb = load_workbook(io.BytesIO(crit_bytes))
        except Exception as e:  # noqa: BLE001
            st.error(f"Cannot open this Excel file: {e}")
            st.stop()
        sheet = wb.sheetnames[0]
        if len(wb.sheetnames) > 1:
            sheet = st.selectbox("Sheet", wb.sheetnames)
        ws = wb[sheet]
        det = detect_layout(ws)
        with st.expander("Column layout (auto-detected - change only if the preview below looks wrong)"):
            c1, c2, c3, c4 = st.columns(4)
            item_col = c1.number_input("Item No column (0 = none)", 0, 30, det["item_col"], key=f"ic_{sheet}")
            desc_col = c2.number_input("Description column", 1, 30, det["desc_col"], key=f"dc_{sheet}")
            h_top = c3.number_input("Header first row", 1, 200, det["header_top"], key=f"ht_{sheet}")
            h_bot = c4.number_input("Header last row", 1, 200, det["header_bottom"], key=f"hb_{sheet}")
        layout = {"item_col": int(item_col), "desc_col": int(desc_col),
                  "header_top": int(h_top), "header_bottom": int(max(h_bot, h_top)),
                  "first_row": int(max(h_bot, h_top)) + 1}
        reqs, groups = parse_criteria(ws, layout)
        intro = [clean(ws.cell(r, max(layout["item_col"], 1)).value) for r in range(1, layout["header_top"])]
        title = shorten(" | ".join(t for t in intro if t), 500) or "Technical bid evaluation"
        st.success(f"{len(reqs)} requirements found (+ {len(groups)} headings). "
                   "Headings are not sent to the AI.")
        st.dataframe(pd.DataFrame(reqs).rename(columns={"row": "Row", "code": "Item", "path": "Path", "text": "Requirement"}),
                     height=250, hide_index=True)
        ctx_new = {"crit_bytes": crit_bytes, "sheet": sheet, "layout": layout,
                   "title": title, "file": crit.name}

    # ---------------- step 2 ----------------
    st.header("2. Bidder proposals (vector PDFs)")
    n_bid = int(st.number_input("Number of bidders", 1, 8, 2))
    bidders = []
    for i in range(n_bid):
        c1, c2 = st.columns([1, 3])
        name = c1.text_input("Bidder name", value=f"Bidder {chr(65 + i)}", key=f"bn{i}").strip() or f"Bidder {chr(65 + i)}"
        files = c2.file_uploader(f"PDF file(s) for {name}", type="pdf", accept_multiple_files=True, key=f"bf{i}")
        if files:
            with st.spinner(f"Reading {name}…"):
                text, pages, empty = assemble_proposal(files)
            c2.caption(f"{len(files)} file(s), {pages} pages, ~{len(text) // 4:,} tokens of text"
                       + (f" - cut to {max_chars:,} characters" if len(text) > max_chars else ""))
            if empty:
                c2.warning("No text on: " + "; ".join(empty) + " (scanned image? the AI cannot read these)")
            bidders.append((name, text[: int(max_chars)]))

    # ---------------- step 3 ----------------
    st.header("3. Run")
    ready = bool(api_key and reqs and bidders)
    if not ready:
        st.info("Needs: Gemini API key (sidebar), a criteria Excel, and at least one bidder PDF.")
    if st.button("Run evaluation", type="primary", disabled=not ready):
        todo = reqs[: int(test_n)] if test_n else reqs
        from google import genai

        client = genai.Client(api_key=api_key)
        n_calls = len(bidders) * math.ceil(len(todo) / int(batch_size))
        bar, note = st.progress(0.0), st.empty()
        done = [0]

        def tick():
            done[0] += 1
            bar.progress(min(done[0] / n_calls, 1.0))

        ai, seen = {}, set()
        try:
            for name, text in bidders:
                label = name if name not in seen else f"{name} (2)"
                seen.add(name)
                note.info(f"Evaluating {label}: {len(todo)} requirements…")
                ans = evaluate_bidder(client, model, ctx_new["title"], text, todo,
                                      int(batch_size), int(pause), lambda m: note.warning(m), tick)
                ai[label] = results_to_df(todo, ans)
        except Exception as e:  # noqa: BLE001
            st.error(f"Gemini error: {e}")
            st.stop()
        note.success("Done. Review the tables below, then download the Excel.")
        st.session_state["ai"], st.session_state["final"] = ai, {}
        st.session_state["ctx"] = ctx_new

    # ---------------- step 4 ----------------
    if st.session_state.get("ai"):
        st.header("4. Review and download")
        ai, final = st.session_state["ai"], st.session_state["final"]
        tabs = st.tabs(list(ai) + ["Summary"])
        for tab, name in zip(tabs, ai):
            with tab:
                st.caption("You can edit Offer, Status, Ref and Evidence directly in the table.")
                final[name] = st.data_editor(
                    ai[name], key=f"ed_{name}", hide_index=True,
                    disabled=["Row", "Item", "Path", "Requirement"],
                    column_config={
                        "Status": st.column_config.SelectboxColumn(options=STATUSES, required=True),
                        "Row": st.column_config.NumberColumn(width="small"),
                        "Item": st.column_config.TextColumn(width="small"),
                    },
                )
        with tabs[-1]:
            summary = pd.DataFrame(
                [{"Bidder": n, **{s: int((d["Status"] == s).sum()) for s in STATUSES}, "Total": len(d)}
                 for n, d in final.items()]
            )
            st.dataframe(summary, hide_index=True)

        results = {n: final.get(n, ai[n]) for n in ai}
        data = build_workbook(st.session_state["ctx"], results)
        stem = re.sub(r"\.xlsx$", "", st.session_state["ctx"]["file"], flags=re.I)
        st.download_button("Download evaluated Excel", data=data, file_name=f"{stem}_evaluated.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary")


if __name__ == "__main__":
    main()
