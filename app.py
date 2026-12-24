import io, json
import streamlit as st
from docx import Document
from docx.oxml.ns import qn
from pptx import Presentation
from google import genai
from google.genai import types, errors

TEXT_MODELS = ["gemini-3.8-flash", "gemini-3.5-flash-lite"]  # second is the backup
TTS_MODEL = "gemini-3.8-flash-tts"
STRICT = ("Use ONLY the supplied material. Never add outside facts. "
          "If something is not in the material, say it is not there.")

st.set_page_config(page_title="StudyDesk", page_icon="📓", layout="wide")


def get_client():
    api_key = st.secrets["GEMINI_API_KEY"].strip()

    if not api_key or api_key == "YOUR_API_KEY":
        raise ValueError("Gemini API key is missing or invalid.")

    return genai.Client(api_key=api_key)

def ask(contents, as_json=False, **extra):
    cfg = dict(system_instruction=STRICT, **extra)
    if as_json:
        cfg["response_mime_type"] = "application/json"
    config = types.GenerateContentConfig(**cfg)
    for i, model in enumerate(TEXT_MODELS):
        try:
            res = get_client().models.generate_content(model=model, contents=contents, config=config)
            break
        except errors.APIError as e:
            # busy, over quota or unavailable: try the backup model
            if e.code not in (404, 429, 500, 503) or i == len(TEXT_MODELS) - 1:
                raise
    if not res.text:
        raise ValueError("The model returned no text. Try again or use a smaller input.")
    return json.loads(res.text) if as_json else res.text


def read_file(f):
    """Turn an upload into something Gemini can read."""
    data, name = f.getvalue(), f.name.lower()
    if name.endswith(".pdf"):
        return types.Part.from_bytes(data=data, mime_type="application/pdf")
    if name.endswith(".docx"):
        text = "\n".join(para_text(p) for p in all_paragraphs(Document(io.BytesIO(data))))
    elif name.endswith(".pptx"):
        lines = []
        for slide in Presentation(io.BytesIO(data)).slides:
            for sh in slide.shapes:
                if sh.has_text_frame:
                    lines.append(sh.text_frame.text)
                elif sh.has_table:
                    lines += [c.text for r in sh.table.rows for c in r.cells]
        text = "\n".join(lines)
    else:
        text = data.decode("utf-8", errors="ignore")
    if not text.strip():
        raise ValueError("No readable text found in this file.")
    return f"MATERIAL:\n{text}"


# ---------- Word editing helpers (format is preserved) ----------
def all_paragraphs(doc):
    roots = [doc.element.body]
    for s in doc.sections:
        for part in (s.header, s.footer):
            if not part.is_linked_to_previous:
                roots.append(part._element)
    return [p for r in roots for p in r.iter(qn("w:p"))]


def para_text(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def replace_in_paragraph(p, old, new):
    nodes = list(p.iter(qn("w:t")))
    start = para_text(p).find(old)
    if not old or start < 0:
        return False
    end, pos, placed = start + len(old), 0, False
    for t in nodes:
        txt = t.text or ""
        a, b = pos, pos + len(txt)
        pos = b
        if b <= start or a >= end:
            continue
        before = txt[:max(start - a, 0)]
        after = txt[end - a:] if end < b else ""
        t.text = before + ("" if placed else new) + after
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        placed = True
    return True


def plan_edits(doc, instruction):
    numbered = "\n".join(f"[{i}] {para_text(p)}"
                         for i, p in enumerate(all_paragraphs(doc)) if para_text(p).strip())
    prompt = f"""You edit official documents. Make ONLY the change requested.
Do not fix grammar, rephrase, or add anything that was not asked for.
Return JSON: a list of {{"id": int, "old": "exact text copied from that paragraph",
"new": "replacement"}}. Keep "old" as short as possible but unique inside its paragraph.
If the request is unclear or the target is not found, return [].

REQUEST: {instruction}

DOCUMENT:
{numbered}"""
    return ask(prompt, as_json=True)


def make_audio(turns):
    voices = {"Host": "Puck", "Guest": "Kore"}
    parts = [{"text": t["text"], "speech_metadata": {"speaker": t["speaker"]}} for t in turns]
    res = get_client().models.generate_content(
        model=TTS_MODEL,
        contents=[{"role": "user", "parts": parts}],
        config={"response_modalities": ["AUDIO"], "speech_config": {
            "multi_speaker_voice_config": {"speaker_voice_configs": [
                {"speaker": s, "voice_config": {"prebuilt_voice_config": {"voice_name": v}}}
                for s, v in voices.items()]}}})
    return res.candidates[0].content.parts[0].inline_data.data



# ---------- Design ----------
CSS = """<style>
@import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@600;700&family=Nunito:wght@400;600;700&display=swap');
.stApp {background: linear-gradient(160deg,#F7F1E6 0%,#EFE3CF 100%); color:#3E2F24;}
.stApp p, .stApp li, .stApp label, .stApp input, .stApp textarea, .stApp button
  {font-family:'Nunito',sans-serif; font-size:1.18rem;}
.stApp h1, .stApp h2, .stApp h3 {font-family:'Playfair Display',serif; color:#4A3426;}
.stApp h2 {font-size:2.3rem;}
[data-testid="stSidebar"] {background:#E5D4B8;}
.stButton button, .stDownloadButton button, .stFormSubmitButton button
  {background:#7A5A40; color:#FFF9EF; border:0; border-radius:30px; padding:.6rem 1.8rem;}
.stButton button p, .stDownloadButton button p, .stFormSubmitButton button p {color:#FFF9EF;}
.stButton button:hover, .stDownloadButton button:hover, .stFormSubmitButton button:hover
  {background:#5C4230; color:#fff;}
[data-testid="stFileUploaderDropzone"] {background:#FBF6EC; border:2px dashed #B89B77; border-radius:18px;}
[data-testid="stForm"] {background:#FBF6EC; border-radius:18px; border:1px solid #D8C3A0;}
.hero {display:flex; align-items:center; justify-content:space-between; gap:1rem; flex-wrap:wrap;
  background:#FBF6EC; border:1px solid #D8C3A0; border-radius:120px 24px 24px 24px; padding:1.5rem 3rem;}
.hero .title {font-family:'Playfair Display',serif; font-size:3.2rem; font-weight:700;}
</style>"""

ART = """<svg width="220" height="150" viewBox="0 0 220 150" aria-hidden="true">
<circle cx="150" cy="70" r="62" fill="#E8D5B5"/>
<path d="M30 45 Q70 28 108 48 V128 Q70 108 30 125Z" fill="#FFFDF8" stroke="#7A5A40" stroke-width="3"/>
<path d="M108 48 Q146 28 186 45 V125 Q146 108 108 128Z" fill="#FFFDF8" stroke="#7A5A40" stroke-width="3"/>
<path d="M44 62 Q68 54 94 64 M44 80 Q68 72 94 82 M122 64 Q148 54 172 62 M122 82 Q148 72 172 80"
 fill="none" stroke="#B89B77" stroke-width="4" stroke-linecap="round"/>
<path d="M190 130 Q196 92 214 80 Q216 112 190 130 M190 130 Q176 108 180 90 Q196 104 190 130" fill="#9CAF88"/>
</svg>"""


def header():
    st.markdown(CSS, unsafe_allow_html=True)
    art = ART.replace("\n", " ")
    st.markdown(f'<div class="hero"><div><div class="title">StudyDesk</div>'
                f'<p>Listen, revise, ask and edit, all at one calm desk.</p></div>{art}</div>',
                unsafe_allow_html=True)


def test_connection():
    if st.sidebar.button("Test AI connection"):
        try:
            ask("Reply with the word OK.")
            st.sidebar.success("Connected")
        except Exception as e:
            st.sidebar.error(explain(e))


def explain(e):
    text = str(e)
    for sign, tip in (("API key", "Your API key was rejected. Create a new one and update Secrets."),
                      ("429", "Free limit reached. Wait a while, then try a smaller file or shorter video."),
                      ("404", "A model is not available to your key."),
                      ("403", "Your key or the video does not have permission."),
                      ("503", "Google's server is busy. Try again in a minute.")):
        if sign in text:
            return f"{tip}\n\nDetails: {text}"
    return f"Something went wrong: {text}"


# ---------- Pages ----------
def podcast_page():
    st.header("Long video to short podcast")
    url = st.text_input("Public YouTube link")
    minutes = st.slider("Podcast length (minutes)", 2, 6, 3)
    lang = st.selectbox("Language", ["English", "Urdu", "Pashto"])
    if st.button("Create podcast") and url:
        with st.spinner("Watching the video. Long videos take several minutes..."):
            video = types.Part(file_data=types.FileData(file_uri=url.strip()))
            out = ask([video, f"""Return JSON: {{"summary": "bullet summary in markdown",
"turns": [{{"speaker": "Host" or "Guest", "text": "spoken words"}}]}}.
The turns form a podcast of about {minutes * 140} words. Write everything in {lang}."""],
                      as_json=True, media_resolution="MEDIA_RESOLUTION_LOW")
            st.session_state.pod = out
            st.session_state.pop("audio", None)
        with st.spinner("Recording the audio..."):
            st.session_state.audio = make_audio(out["turns"])
    if "pod" in st.session_state:
        if "audio" in st.session_state:
            st.audio(st.session_state.audio, format="audio/wav")
            st.download_button("Download audio", st.session_state.audio, "podcast.wav")
        st.markdown(st.session_state.pod["summary"])
        with st.expander("Script"):
            for t in st.session_state.pod["turns"]:
                st.write(f"**{t['speaker']}:** {t['text']}")


def upload(key):
    f = st.file_uploader("Upload PDF, Word, PowerPoint or text",
                         type=["pdf", "docx", "pptx", "txt"], key=key)
    return f


def quiz_page():
    st.header("Exam preparation")
    f = upload("quiz_file")
    n = st.slider("Number of MCQs", 5, 50, 10)
    level = st.radio("Difficulty", ["Easy", "Medium", "Hard"], horizontal=True)
    if f and st.button("Make quiz"):
        with st.spinner("Writing questions..."):
            st.session_state.quiz = ask([read_file(f), f"""Write {n} {level} MCQs.
Return JSON: a list of {{"q": str, "options": [4 strings], "answer": index 0-3,
"why": short explanation from the material}}."""], as_json=True)
            st.session_state.quiz_id = st.session_state.get("quiz_id", 0) + 1
    quiz = st.session_state.get("quiz")
    if quiz:
        with st.form("quiz_form"):
            picks = [st.radio(f"{i + 1}. {q['q']}", q["options"], index=None,
                              key=f"q{st.session_state.quiz_id}_{i}")
                     for i, q in enumerate(quiz)]
            done = st.form_submit_button("Check answers")
        if done:
            score = 0
            for i, (q, p) in enumerate(zip(quiz, picks)):
                right = q["options"][q["answer"]]
                score += p == right
                if p != right:
                    st.error(f"Q{i + 1}: correct answer is {right}. {q['why']}")
            st.success(f"Score: {score} / {len(quiz)}")


def notes_page():
    st.header("Notes and flashcards")
    f = upload("notes_file")
    kind = st.radio("Make", ["Summary", "Study notes", "Flashcards", "Likely exam questions"],
                    horizontal=True)
    if f and st.button("Generate"):
        with st.spinner("Working..."):
            st.session_state.notes = ask(
                [read_file(f), f"Create: {kind}. Use simple language and markdown."])
    if "notes" in st.session_state:
        st.markdown(st.session_state.notes)
        st.download_button("Download", st.session_state.notes, "notes.md")


def chat_page():
    st.header("Chat with your file")
    f = upload("chat_file")
    if not f:
        return
    if st.session_state.get("chat_name") != f.file_id:
        st.session_state.chat_name, st.session_state.chat = f.file_id, []
    for role, msg in st.session_state.chat:
        st.chat_message(role).markdown(msg)
    q = st.chat_input("Ask about this file")
    if q:
        st.chat_message("user").markdown(q)
        history = "\n".join(f"{r}: {m}" for r, m in st.session_state.chat[-6:])
        with st.spinner("Reading..."):
            answer = ask([read_file(f), f"Earlier chat:\n{history}\n\nQuestion: {q}"])
        st.chat_message("assistant").markdown(answer)
        st.session_state.chat += [("user", q), ("assistant", answer)]


def editor_page():
    st.header("Minutes editor")
    st.caption("Word (.docx) only. Only the text you approve is changed.")
    f = st.file_uploader("Upload minutes", type=["docx"])
    instruction = st.text_area(
        "What should change?",
        placeholder="Example: In agenda point 3, change the date from 5 May to 12 May.")
    if not f:
        return
    key = (f.file_id, instruction)
    if st.button("Find changes") and instruction.strip():
        with st.spinner("Locating the text..."):
            edits = plan_edits(Document(io.BytesIO(f.getvalue())), instruction)
            st.session_state.plan = (key, edits)
    saved = st.session_state.get("plan")
    if not saved or saved[0] != key:
        return
    if not saved[1]:
        st.warning("Nothing matched. Name the agenda point, person or exact words to change.")
        return
    chosen = []
    for i, e in enumerate(saved[1]):
        st.markdown("**Before:**")
        st.code(e["old"], language=None)
        st.markdown("**After:**")
        st.code(e["new"] or "(removed)", language=None)
        if st.checkbox("Apply this change", value=True, key=f"e{i}_{hash(key)}"):
            chosen.append(e)
    doc = Document(io.BytesIO(f.getvalue()))
    paras = all_paragraphs(doc)
    applied = sum(0 <= e["id"] < len(paras) and replace_in_paragraph(paras[e["id"]], e["old"], e["new"])
                  for e in chosen)
    if applied < len(chosen):
        st.warning("Some changes could not be matched and were skipped.")
    if applied:
        out = io.BytesIO()
        doc.save(out)
        st.download_button(f"Download edited file ({applied} change(s))",
                           out.getvalue(), "edited_" + f.name)


PAGES = {"🎧 Video to podcast": podcast_page, "📝 Exam quiz": quiz_page,
         "📚 Notes and flashcards": notes_page, "💬 Chat with file": chat_page,
         "✏️ Minutes editor": editor_page}

header()
st.sidebar.title("📓 StudyDesk")
choice = st.sidebar.radio("Choose a tool", list(PAGES))
if "GEMINI_API_KEY" not in st.secrets:
    st.error("Add GEMINI_API_KEY in the app's Secrets (see README).")
    st.stop()
test_connection()
try:
    PAGES[choice]()
except Exception as err:
    st.error(explain(err))
