import io
import os
import re
import time
from typing import Iterator

from dotenv import load_dotenv
from docx import Document
from fpdf import FPDF
from fpdf.fonts import TextStyle
from google import genai
from google.genai import errors as genai_errors
from google.genai import types
import markdown as md_lib
from pypdf import PdfReader
import streamlit as st

load_dotenv()

st.set_page_config(
    page_title="AI Study Notes & Q&A Assistant",
    page_icon="📚",
    layout="wide",
)

MAX_INPUT_CHARS = 20_000
MAX_PDF_BYTES = 10 * 1024 * 1024  # 10 MB safety cap for Streamlit Cloud memory & latency
REQUEST_TIMEOUT_MS = 35_000

MODELS_BALANCED = (
    "gemini-3.6-flash",
    "gemini-3.5-flash-lite",
    "gemini-3.5-flash",
    "gemini-4-hydrogen",
)
MODELS_FAST = (
    "gemini-3.5-flash-lite",
    "gemini-3.6-flash",
    "gemini-3.5-flash",
    "gemini-4-hydrogen",
)

MODE_INSTRUCTIONS = {
    "Full Study Pack (Summary + Key Points + Q&A)": (
        "Include three clear Markdown sections:\n"
        "1. **Concise Summary** (simple, easy to revise)\n"
        "2. **Key Takeaways** (crisp bullet points)\n"
        "3. **Important Exam Questions & Answers** (4-5 short & conceptual Q&As)"
    ),
    "Short Summary Only": (
        "Provide a clear, concise **Summary** in 1-2 short paragraphs plus a brief 3-bullet "
        "**Quick Revision** recap."
    ),
    "Key Bullet Points": (
        "Extract the most important concepts, definitions, formulas, and facts as well-structured "
        "Markdown **bullet points** grouped by topic."
    ),
    "Exam Q&A Practice": (
        "Generate **5-7 high-yield exam questions and concise model answers** (mixing conceptual "
        "and short-answer questions) based strictly on the material."
    ),
}


def get_api_key() -> str | None:
    """Resolve GEMINI_API_KEY from environment (.env) or Streamlit Cloud secrets."""
    env_key = os.getenv("GEMINI_API_KEY")
    if env_key and env_key.strip():
        return env_key.strip()
    try:
        secret_key = st.secrets.get("GEMINI_API_KEY")
        if secret_key:
            return str(secret_key).strip()
    except Exception:
        pass
    return None


@st.cache_resource(show_spinner=False)
def get_client(api_key: str) -> genai.Client:
    """Cache the Gemini client across Streamlit reruns and disable slow SDK retries."""
    return genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(
            timeout=REQUEST_TIMEOUT_MS,
            retry_options=types.HttpRetryOptions(attempts=1),
        ),
    )


@st.cache_data(show_spinner=False, max_entries=16)
def extract_text_from_file(file_bytes: bytes, file_ext: str) -> tuple[str, bool]:
    """Extract bounded text from uploaded file bytes. Returns (text, was_truncated)."""
    if file_ext in (".txt", ".md"):
        text = file_bytes.decode("utf-8", errors="ignore").strip()
        return text[:MAX_INPUT_CHARS], len(text) > MAX_INPUT_CHARS

    if file_ext == ".docx":
        doc = Document(io.BytesIO(file_bytes))
        parts: list[str] = []
        total_len = 0
        for p in doc.paragraphs:
            txt = p.text.strip()
            if not txt:
                continue
            parts.append(txt)
            total_len += len(txt) + 1
            if total_len >= MAX_INPUT_CHARS:
                break
        if not parts:
            for table in doc.tables:
                for row in table.rows:
                    row_txt = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
                    if row_txt:
                        parts.append(row_txt)
                        total_len += len(row_txt) + 1
                        if total_len >= MAX_INPUT_CHARS:
                            break
                if total_len >= MAX_INPUT_CHARS:
                    break
        joined = "\n".join(parts)
        return joined[:MAX_INPUT_CHARS], len(joined) > MAX_INPUT_CHARS or total_len >= MAX_INPUT_CHARS

    if file_ext == ".pdf":
        reader = PdfReader(io.BytesIO(file_bytes))
        pages_text: list[str] = []
        total_len = 0
        truncated = False
        for page in reader.pages:
            txt = page.extract_text()
            if txt and txt.strip():
                cleaned = txt.strip()
                pages_text.append(cleaned)
                total_len += len(cleaned) + 2
                if total_len >= MAX_INPUT_CHARS:
                    truncated = True
                    break
        joined = "\n\n".join(pages_text)
        return joined[:MAX_INPUT_CHARS], truncated or len(joined) > MAX_INPUT_CHARS

    return "", False


def build_contents(mode: str, study_text: str, pdf_bytes: bytes | None):
    mode_guide = MODE_INSTRUCTIONS.get(mode, MODE_INSTRUCTIONS["Full Study Pack (Summary + Key Points + Q&A)"])
    instruction_text = (
        "You are a helpful academic study assistant for engineering students.\n"
        "Analyze the provided study material and respond clearly in structured Markdown.\n\n"
        f"Requested Mode: {mode}\n"
        f"{mode_guide}"
    )
    if pdf_bytes is not None:
        return [
            types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"),
            instruction_text,
        ]
    return f'{instruction_text}\n\nStudy Notes:\n"""\n{study_text}\n"""'


def build_config(is_pdf: bool) -> types.GenerateContentConfig:
    config_kwargs = {
        "temperature": 0.3,
        "max_output_tokens": 2500,
        "thinking_config": types.ThinkingConfig(thinking_level="LOW"),
    }
    if is_pdf:
        config_kwargs["media_resolution"] = types.MediaResolution.MEDIA_RESOLUTION_LOW
    return types.GenerateContentConfig(**config_kwargs)


def open_stream_with_fallback(
    client: genai.Client,
    models: tuple[str, ...],
    contents,
    config: types.GenerateContentConfig,
) -> tuple[str | None, Iterator[str] | None, list[str]]:
    """Try models in order without blocking sleeps; return live text iterator on first token."""
    errors_log: list[str] = []

    def _try_once(model_list: tuple[str, ...]) -> tuple[str | None, Iterator[str] | None, bool]:
        auth_failed = False
        for model_name in model_list:
            try:
                stream = client.models.generate_content_stream(
                    model=model_name,
                    contents=contents,
                    config=config,
                )
                first_text = ""
                for chunk in stream:
                    txt = getattr(chunk, "text", None)
                    if txt:
                        first_text = txt
                        break

                if not first_text:
                    errors_log.append(f"{model_name}: Empty response stream")
                    continue

                def _text_iter(first: str = first_text, rest=stream) -> Iterator[str]:
                    yield first
                    for next_chunk in rest:
                        chunk_txt = getattr(next_chunk, "text", None)
                        if chunk_txt:
                            yield chunk_txt

                return model_name, _text_iter(), False
            except genai_errors.APIError as e:
                errors_log.append(f"{model_name}: APIError {e.code} - {e.message}")
                if e.code in (401, 403):
                    auth_failed = True
                    break
            except Exception as e:
                errors_log.append(f"{model_name}: {type(e).__name__} - {e}")
        return None, None, auth_failed

    model_used, text_iter, auth_failed = _try_once(models)
    if text_iter is not None or auth_failed:
        return model_used, text_iter, errors_log

    # Single brief retry on the two fastest models for transient 503/429 spikes
    time.sleep(0.8)
    model_used, text_iter, _ = _try_once(models[:2])
    return model_used, text_iter, errors_log


_LATIN1_REPLACEMENTS = str.maketrans({
    "•": "-",
    "◦": "-",
    "▪": "-",
    "—": "--",
    "–": "-",
    "’": "'",
    "‘": "'",
    "“": '"',
    "”": '"',
    "…": "...",
    "→": "->",
    "←": "<-",
    "↔": "<->",
    "⇒": "=>",
    "≤": "<=",
    "≥": ">=",
    "≠": "!=",
    "≈": "~=",
    "×": "x",
    "÷": "/",
    "±": "+/-",
    "°": " deg",
    "²": "^2",
    "³": "^3",
    "Ω": "Ohm",
    "μ": "u",
    "α": "alpha",
    "β": "beta",
    "γ": "gamma",
    "Δ": "Delta",
    "π": "pi",
    "θ": "theta",
    "λ": "lambda",
    "Σ": "Sigma",
    "√": "sqrt",
    "∞": "inf",
})

_FONT_BUNDLES = (
    {
        "regular": "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "bold": "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "italic": "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
        "bold_italic": "/usr/share/fonts/truetype/dejavu/DejaVuSans-BoldOblique.ttf",
        "mono": "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
    },
    {
        "regular": "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "bold": "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "italic": "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf",
        "bold_italic": "/usr/share/fonts/truetype/liberation/LiberationSans-BoldItalic.ttf",
        "mono": "/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf",
    },
    {
        "regular": r"C:\Windows\Fonts\arial.ttf",
        "bold": r"C:\Windows\Fonts\arialbd.ttf",
        "italic": r"C:\Windows\Fonts\ariali.ttf",
        "bold_italic": r"C:\Windows\Fonts\arialbi.ttf",
        "mono": r"C:\Windows\Fonts\consola.ttf",
    },
)


def _strip_non_bmp(text: str) -> str:
    """Remove emojis/astral characters unsupported by standard desktop/Linux TTF fonts."""
    return re.sub(r"[\U00010000-\U0010ffff]", "", text)


def _to_latin1_safe(text: str) -> str:
    return _strip_non_bmp(text).translate(_LATIN1_REPLACEMENTS).encode("latin-1", "replace").decode("latin-1")


class _StudyNotesPDF(FPDF):
    def __init__(self, mode_label: str, body_font: str, has_ttf: bool) -> None:
        super().__init__()
        self.mode_label = mode_label if has_ttf else _to_latin1_safe(mode_label)
        self.body_font = body_font

    def header(self) -> None:
        if self.page_no() == 1:
            self.set_font(self.body_font, "B", 16)
            self.set_text_color(15, 23, 42)
            self.cell(0, 8, "AI Study Notes & Q&A Assistant", new_x="LMARGIN", new_y="NEXT")
            self.set_font(self.body_font, "", 9.5)
            self.set_text_color(71, 85, 105)
            self.cell(0, 5, self.mode_label, new_x="LMARGIN", new_y="NEXT")
            self.set_draw_color(203, 213, 225)
            y = self.get_y() + 2
            self.line(self.l_margin, y, self.w - self.r_margin, y)
            self.ln(6)
        else:
            self.set_font(self.body_font, "", 8.5)
            self.set_text_color(148, 163, 184)
            self.cell(0, 5, f"AI Study Notes - {self.mode_label}", align="R", new_x="LMARGIN", new_y="NEXT")
            self.ln(2)

    def footer(self) -> None:
        self.set_y(-13)
        self.set_font(self.body_font, "", 8.5)
        self.set_text_color(148, 163, 184)
        self.cell(0, 8, f"Page {self.page_no()} of {{nb}}", align="C")


def _select_font_bundle() -> dict[str, str] | None:
    for bundle in _FONT_BUNDLES:
        if os.path.exists(bundle["regular"]):
            return bundle
    return None


def _register_pdf_fonts(pdf: FPDF, bundle: dict[str, str] | None) -> tuple[str, str]:
    if bundle is not None:
        body_font = "StudySans"
        pdf.add_font(body_font, "", bundle["regular"])
        pdf.add_font(body_font, "B", bundle["bold"] if os.path.exists(bundle["bold"]) else bundle["regular"])
        pdf.add_font(body_font, "I", bundle["italic"] if os.path.exists(bundle["italic"]) else bundle["regular"])
        pdf.add_font(
            body_font,
            "BI",
            bundle["bold_italic"] if os.path.exists(bundle["bold_italic"]) else bundle["regular"],
        )
        if os.path.exists(bundle["mono"]):
            mono_font = "StudyMono"
            pdf.add_font(mono_font, "", bundle["mono"])
        else:
            mono_font = body_font
        return body_font, mono_font
    return "helvetica", "courier"


@st.cache_data(show_spinner=False, max_entries=16)
def markdown_to_pdf_bytes(markdown_text: str, mode_label: str) -> bytes:
    """Render structured Markdown study notes into a formatted PDF byte payload."""
    bundle = _select_font_bundle()
    has_ttf = bundle is not None

    pdf = _StudyNotesPDF(
        mode_label=mode_label,
        body_font="StudySans" if has_ttf else "helvetica",
        has_ttf=has_ttf,
    )
    body_font, mono_font = _register_pdf_fonts(pdf, bundle)
    pdf.alias_nb_pages()
    pdf.set_margins(18, 16, 18)
    pdf.set_auto_page_break(auto=True, margin=18)
    pdf.add_page()
    pdf.set_font(body_font, size=10.5)

    clean_md = _strip_non_bmp(markdown_text) if has_ttf else _to_latin1_safe(markdown_text)
    html_body = md_lib.markdown(clean_md, extensions=["extra", "sane_lists"])

    tag_styles = {
        "h1": TextStyle(font_family=body_font, font_style="B", font_size_pt=15, color="#0F172A", t_margin=5, b_margin=2),
        "h2": TextStyle(font_family=body_font, font_style="B", font_size_pt=13, color="#1E3A8A", t_margin=4, b_margin=2),
        "h3": TextStyle(font_family=body_font, font_style="B", font_size_pt=11.5, color="#1D4ED8", t_margin=3, b_margin=1.5),
        "h4": TextStyle(font_family=body_font, font_style="B", font_size_pt=10.5, color="#334155", t_margin=2, b_margin=1),
        "p": TextStyle(font_family=body_font, font_size_pt=10.5, color="#1F2937", b_margin=2.5),
        "li": TextStyle(font_family=body_font, font_size_pt=10.5, color="#1F2937", b_margin=1.5),
        "code": TextStyle(font_family=mono_font, font_size_pt=9.5, color="#0F172A", fill_color="#F1F5F9"),
        "pre": TextStyle(font_family=mono_font, font_size_pt=9, color="#0F172A", fill_color="#F8FAFC", t_margin=2, b_margin=2),
        "blockquote": TextStyle(
            font_family=body_font, font_style="I", font_size_pt=10.5, color="#334155", l_margin=6, t_margin=2, b_margin=2
        ),
    }

    pdf.write_html(
        html_body,
        font_family=body_font,
        li_prefix_color=(37, 99, 235),
        ul_bullet_char="-" if not has_ttf else "disc",
        table_line_separators=True,
        tag_styles=tag_styles,
        warn_on_tags_not_matching=False,
    )
    return bytes(pdf.output())


def render_pdf_download(markdown_text: str, mode_label: str) -> None:
    pdf_data = markdown_to_pdf_bytes(markdown_text, mode_label)
    st.download_button(
        label="Download Output (.pdf)",
        data=pdf_data,
        file_name="study_notes_output.pdf",
        mime="application/pdf",
    )


st.title("📚 AI Study Notes & Q&A Assistant")
st.caption("Gen AI Virtual Internship Project | Summarize, Extract Key Points & Generate Exam Q&A")

api_key = get_api_key()
if not api_key:
    st.error(
        "GEMINI_API_KEY not found. Set it in `.env` locally or in Streamlit Cloud **App settings → Secrets**."
    )
    st.stop()

client = get_client(api_key)

col1, col2 = st.columns([1, 1])

with col1:
    st.subheader("1. Study Material Input")
    tab_upload, tab_paste = st.tabs(["Upload File", "Paste Notes"])

    uploaded_text = ""
    pdf_bytes: bytes | None = None
    file_too_large = False
    was_truncated = False

    with tab_upload:
        uploaded_file = st.file_uploader(
            "Upload a study file (.txt, .md, .pdf, .docx)",
            type=["txt", "md", "pdf", "docx"],
        )
        if uploaded_file is not None:
            raw_bytes = uploaded_file.getvalue()
            file_ext = os.path.splitext(uploaded_file.name)[1].lower()

            if file_ext == ".pdf" and len(raw_bytes) > MAX_PDF_BYTES:
                file_too_large = True
                st.error("PDF exceeds 10 MB limit. Please upload a smaller or split PDF.")
            else:
                uploaded_text, was_truncated = extract_text_from_file(raw_bytes, file_ext)
                if file_ext == ".pdf" and len(uploaded_text) < 30:
                    pdf_bytes = raw_bytes
                    st.info("Scanned/image PDF detected — sending PDF directly to Gemini.")
                elif uploaded_text:
                    cap_note = f" (capped at {MAX_INPUT_CHARS:,} for speed)" if was_truncated else ""
                    st.caption(f"Extracted characters: {len(uploaded_text):,}{cap_note}")

    with tab_paste:
        pasted_text = st.text_area(
            "Or paste your lecture notes / topic text directly:",
            height=180,
            placeholder="Paste notes, textbook excerpts, or concepts here...",
        ).strip()

    study_text = uploaded_text if uploaded_text else pasted_text[:MAX_INPUT_CHARS]

    mode = st.selectbox(
        "Select Output Type:",
        list(MODE_INSTRUCTIONS.keys()),
    )

    speed_mode = st.radio(
        "Model Priority:",
        ["Balanced & Fast (Recommended)", "Maximum Speed"],
        horizontal=True,
    )

    generate_btn = st.button(
        "Generate Study Material",
        type="primary",
        use_container_width=True,
        disabled=file_too_large,
    )

with col2:
    st.subheader("2. Generated Output")
    if generate_btn:
        if not study_text and not pdf_bytes:
            st.warning("Please upload a study file or paste some notes first.")
        else:
            models = MODELS_FAST if speed_mode == "Maximum Speed" else MODELS_BALANCED
            contents = build_contents(mode, study_text, pdf_bytes)
            config = build_config(is_pdf=pdf_bytes is not None)

            t0 = time.perf_counter()
            with st.spinner("Connecting to Gemini..."):
                used_model, text_stream, errors_log = open_stream_with_fallback(
                    client, models, contents, config
                )

            if text_stream is not None and used_model is not None:
                output_text = st.write_stream(text_stream)
                elapsed = time.perf_counter() - t0
                if isinstance(output_text, str) and output_text.strip():
                    st.session_state["generated_output"] = output_text
                    st.session_state["generated_mode"] = mode
                    st.session_state["generated_meta"] = f"Generated with `{used_model}` in {elapsed:.1f}s"
                    st.caption(st.session_state["generated_meta"])
                    render_pdf_download(output_text, mode)
                else:
                    st.error("Received an empty response. Please try again.")
            else:
                st.error("All tried models are currently busy or unavailable. Please try again shortly.")
                with st.expander("Technical Error Details"):
                    for err in errors_log:
                        st.code(err)
    elif st.session_state.get("generated_output"):
        st.markdown(st.session_state["generated_output"])
        if st.session_state.get("generated_meta"):
            st.caption(st.session_state["generated_meta"])
        render_pdf_download(
            st.session_state["generated_output"],
            st.session_state.get("generated_mode", "Study Notes"),
        )
