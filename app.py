import io
import os
import re
import time
from typing import Iterator

from dotenv import load_dotenv
from docx import Document
from docx.shared import Inches, Pt, RGBColor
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
    initial_sidebar_state="collapsed",
)


def inject_custom_css() -> None:
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

        html, body, [class*="css"] {
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        }

        /* Hide default Streamlit header/footer clutter */
        #MainMenu {visibility: hidden;}
        footer {visibility: hidden;}
        header[data-testid="stHeader"] {
            background: transparent;
        }

        .block-container {
            padding-top: 1.6rem;
            padding-bottom: 2.5rem;
            max-width: 1280px;
        }

        /* Hero Banner */
        .hero-banner {
            background: linear-gradient(135deg, #0f172a 0%, #1e1b4b 55%, #312e81 100%);
            border: 1px solid rgba(129, 140, 248, 0.28);
            border-radius: 18px;
            padding: 1.75rem 2rem;
            margin-bottom: 1.5rem;
            box-shadow: 0 12px 32px rgba(15, 23, 42, 0.25);
            position: relative;
            overflow: hidden;
        }
        .hero-banner::after {
            content: "";
            position: absolute;
            top: -40%;
            right: -10%;
            width: 320px;
            height: 320px;
            background: radial-gradient(circle, rgba(99, 102, 241, 0.32) 0%, transparent 70%);
            pointer-events: none;
        }
        .hero-badge {
            display: inline-block;
            background: rgba(99, 102, 241, 0.22);
            color: #c7d2fe;
            border: 1px solid rgba(165, 180, 252, 0.35);
            font-size: 0.78rem;
            font-weight: 600;
            letter-spacing: 0.04em;
            text-transform: uppercase;
            padding: 0.28rem 0.75rem;
            border-radius: 999px;
            margin-bottom: 0.65rem;
        }
        .hero-title {
            color: #ffffff;
            font-size: 1.95rem;
            font-weight: 700;
            margin: 0 0 0.35rem 0;
            line-height: 1.2;
        }
        .hero-subtitle {
            color: #cbd5e1;
            font-size: 0.98rem;
            margin: 0;
        }

        /* Section Headers inside Cards */
        .panel-header {
            display: flex;
            align-items: center;
            gap: 0.55rem;
            font-size: 1.12rem;
            font-weight: 700;
            margin-bottom: 0.85rem;
            padding-bottom: 0.6rem;
            border-bottom: 1px solid rgba(148, 163, 184, 0.22);
        }
        .step-pill {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 24px;
            height: 24px;
            border-radius: 7px;
            background: linear-gradient(135deg, #4f46e5, #7c3aed);
            color: #ffffff;
            font-size: 0.8rem;
            font-weight: 700;
        }

        /* Bordered Containers as Sleek Cards */
        div[data-testid="stVerticalBlockBorderWrapper"] {
            border-radius: 16px !important;
            border: 1px solid rgba(148, 163, 184, 0.24) !important;
            box-shadow: 0 6px 24px rgba(15, 23, 42, 0.08) !important;
            padding: 0.35rem !important;
            transition: border-color 0.2s ease, box-shadow 0.2s ease;
        }
        div[data-testid="stVerticalBlockBorderWrapper"]:hover {
            border-color: rgba(99, 102, 241, 0.45) !important;
        }

        /* File Uploader Styling */
        section[data-testid="stFileUploaderDropzone"] {
            border: 1.5px dashed rgba(99, 102, 241, 0.5) !important;
            border-radius: 12px !important;
            background: rgba(99, 102, 241, 0.04) !important;
            transition: all 0.2s ease;
        }
        section[data-testid="stFileUploaderDropzone"]:hover {
            border-color: #6366f1 !important;
            background: rgba(99, 102, 241, 0.09) !important;
        }

        /* Primary Generate Button */
        div.stButton > button[kind="primary"] {
            background: linear-gradient(135deg, #4f46e5 0%, #6366f1 50%, #7c3aed 100%) !important;
            color: #ffffff !important;
            border: none !important;
            border-radius: 12px !important;
            padding: 0.65rem 1.25rem !important;
            font-weight: 600 !important;
            font-size: 0.98rem !important;
            letter-spacing: 0.01em;
            box-shadow: 0 6px 18px rgba(79, 70, 229, 0.35) !important;
            transition: transform 0.16s ease, box-shadow 0.16s ease !important;
        }
        div.stButton > button[kind="primary"]:hover {
            transform: translateY(-2px);
            box-shadow: 0 10px 24px rgba(79, 70, 229, 0.48) !important;
        }
        div.stButton > button[kind="primary"]:active {
            transform: translateY(0px);
        }

        /* Download Buttons */
        div.stDownloadButton > button {
            border-radius: 10px !important;
            border: 1px solid rgba(99, 102, 241, 0.38) !important;
            font-weight: 600 !important;
            font-size: 0.85rem !important;
            transition: all 0.16s ease !important;
        }
        div.stDownloadButton > button:hover {
            border-color: #6366f1 !important;
            background: rgba(99, 102, 241, 0.12) !important;
            transform: translateY(-1px);
        }

        /* Empty Output Placeholder Card */
        .empty-state-box {
            border: 1.5px dashed rgba(148, 163, 184, 0.35);
            border-radius: 14px;
            padding: 2.4rem 1.5rem;
            text-align: center;
            background: rgba(148, 163, 184, 0.04);
            margin-top: 0.5rem;
        }
        .empty-icon {
            font-size: 2.3rem;
            margin-bottom: 0.6rem;
        }
        .empty-title {
            font-size: 1.05rem;
            font-weight: 600;
            margin-bottom: 0.35rem;
        }
        .empty-desc {
            font-size: 0.88rem;
            opacity: 0.78;
            max-width: 380px;
            margin: 0 auto 1rem auto;
            line-height: 1.5;
        }
        .feature-chips {
            display: flex;
            flex-wrap: wrap;
            justify-content: center;
            gap: 0.45rem;
        }
        .chip {
            font-size: 0.76rem;
            font-weight: 500;
            padding: 0.25rem 0.65rem;
            border-radius: 999px;
            background: rgba(99, 102, 241, 0.12);
            border: 1px solid rgba(99, 102, 241, 0.28);
        }

        /* Metadata Pill */
        .meta-badge {
            display: inline-block;
            margin-top: 0.6rem;
            margin-bottom: 0.4rem;
            padding: 0.25rem 0.7rem;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 500;
            background: rgba(16, 185, 129, 0.12);
            border: 1px solid rgba(16, 185, 129, 0.32);
            color: #10b981;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


MAX_INPUT_CHARS = 20_000
MAX_PDF_BYTES = 10 * 1024 * 1024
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
    return genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(
            timeout=REQUEST_TIMEOUT_MS,
            retry_options=types.HttpRetryOptions(attempts=1),
        ),
    )


@st.cache_data(show_spinner=False, max_entries=16)
def extract_text_from_file(file_bytes: bytes, file_ext: str) -> tuple[str, bool]:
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

    def _strip_cell_tags(match: re.Match) -> str:
        tag = match.group(1)
        attrs = match.group(2) or ""
        inner = match.group(3)
        plain = re.sub(r"<[^>]+>", "", inner)
        return f"<{tag}{attrs}>{plain}</{tag}>"

    html_body = re.sub(
        r"<(td|th)(\s[^>]*)?>(.+?)</\1>",
        _strip_cell_tags,
        html_body,
        flags=re.DOTALL,
    )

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


_INLINE_MD_RE = re.compile(r"(`[^`\n]+`|\*\*[^*\n]+?\*\*|\*[^*\n]+?\*)")
_MD_LINK_RE = re.compile(r"\[([^\]]+)\]\(([^)]+)\)")


def _strip_inline_md(text: str) -> str:
    text = _MD_LINK_RE.sub(r"\1 (\2)", text)
    text = re.sub(r"`([^`\n]+)`", r"\1", text)
    text = re.sub(r"\*\*([^*\n]+?)\*\*", r"\1", text)
    text = re.sub(r"\*([^*\n]+?)\*", r"\1", text)
    return text


def _add_formatted_runs(paragraph, text: str) -> None:
    clean_text = _MD_LINK_RE.sub(r"\1 (\2)", text)
    for token in _INLINE_MD_RE.split(clean_text):
        if not token:
            continue
        if token.startswith("**") and token.endswith("**") and len(token) > 4:
            run = paragraph.add_run(token[2:-2])
            run.bold = True
        elif token.startswith("*") and token.endswith("*") and len(token) > 2:
            run = paragraph.add_run(token[1:-1])
            run.italic = True
        elif token.startswith("`") and token.endswith("`") and len(token) > 2:
            run = paragraph.add_run(token[1:-1])
            run.font.name = "Consolas"
            run.font.size = Pt(9.5)
        else:
            paragraph.add_run(token)


@st.cache_data(show_spinner=False, max_entries=16)
def markdown_to_docx_bytes(markdown_text: str, mode_label: str) -> bytes:
    doc = Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)

    title_p = doc.add_heading("AI Study Notes & Q&A Assistant", level=0)
    title_p.paragraph_format.space_after = Pt(2)
    sub_p = doc.add_paragraph()
    sub_run = sub_p.add_run(mode_label)
    sub_run.italic = True
    sub_run.font.size = Pt(10)
    sub_run.font.color.rgb = RGBColor(100, 116, 139)
    sub_p.paragraph_format.space_after = Pt(10)

    lines = markdown_text.splitlines()
    i = 0
    in_code = False
    code_lines: list[str] = []

    while i < len(lines):
        raw = lines[i]
        stripped = raw.strip()

        if stripped.startswith("```"):
            if not in_code:
                in_code = True
                code_lines = []
            else:
                in_code = False
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Inches(0.25)
                r = p.add_run("\n".join(code_lines))
                r.font.name = "Consolas"
                r.font.size = Pt(9.5)
            i += 1
            continue

        if in_code:
            code_lines.append(raw)
            i += 1
            continue

        if not stripped or re.fullmatch(r"[-*_]{3,}", stripped):
            i += 1
            continue

        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r"^\|?[\s:|-]+\|[\s:|-]*$", lines[i + 1].strip()):
            table_rows: list[list[str]] = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row_line = lines[i].strip().strip("|")
                if not re.fullmatch(r"[\s:|-]+", row_line):
                    table_rows.append([cell.strip() for cell in row_line.split("|")])
                i += 1
            if table_rows:
                num_cols = max(len(r) for r in table_rows)
                table = doc.add_table(rows=len(table_rows), cols=num_cols)
                table.style = "Table Grid"
                for r_idx, row_vals in enumerate(table_rows):
                    for c_idx in range(num_cols):
                        cell_val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                        cell_p = table.cell(r_idx, c_idx).paragraphs[0]
                        _add_formatted_runs(cell_p, cell_val)
                        if r_idx == 0:
                            for run in cell_p.runs:
                                run.bold = True
                doc.add_paragraph().paragraph_format.space_after = Pt(2)
            continue

        heading_match = re.match(r"^(#{1,4})\s+(.+)$", stripped)
        if heading_match:
            level = min(len(heading_match.group(1)), 4)
            h = doc.add_heading("", level=level)
            _add_formatted_runs(h, heading_match.group(2).strip())
            i += 1
            continue

        if stripped.startswith(">"):
            quote_txt = stripped.lstrip(">").strip()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.3)
            _add_formatted_runs(p, quote_txt)
            for run in p.runs:
                run.italic = True
            i += 1
            continue

        bullet_match = re.match(r"^(\s*)[-*•]\s+(.+)$", raw)
        if bullet_match:
            indent_spaces = len(bullet_match.group(1).replace("\t", "  "))
            style = "List Bullet 2" if indent_spaces >= 2 else "List Bullet"
            p = doc.add_paragraph(style=style)
            _add_formatted_runs(p, bullet_match.group(2).strip())
            i += 1
            continue

        num_match = re.match(r"^\s*\d+[.)]\s+(.+)$", raw)
        if num_match:
            p = doc.add_paragraph(style="List Number")
            _add_formatted_runs(p, num_match.group(1).strip())
            i += 1
            continue

        p = doc.add_paragraph()
        _add_formatted_runs(p, stripped)
        i += 1

    if in_code and code_lines:
        p = doc.add_paragraph()
        r = p.add_run("\n".join(code_lines))
        r.font.name = "Consolas"
        r.font.size = Pt(9.5)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


@st.cache_data(show_spinner=False, max_entries=16)
def markdown_to_md_bytes(markdown_text: str, mode_label: str) -> bytes:
    doc_md = (
        f"# AI Study Notes & Q&A Assistant\n\n"
        f"**Mode:** {mode_label}\n\n"
        f"---\n\n"
        f"{markdown_text.strip()}\n"
    )
    return doc_md.encode("utf-8")


@st.cache_data(show_spinner=False, max_entries=16)
def markdown_to_txt_bytes(markdown_text: str, mode_label: str) -> bytes:
    out_lines = [
        "AI STUDY NOTES & Q&A ASSISTANT",
        f"Mode: {mode_label}",
        "=" * 56,
        "",
    ]
    in_code = False

    for raw in markdown_text.splitlines():
        stripped = raw.strip()
        if stripped.startswith("```"):
            in_code = not in_code
            out_lines.append("-" * 40)
            continue
        if in_code:
            out_lines.append(f"    {raw}")
            continue
        if not stripped:
            if out_lines and out_lines[-1] != "":
                out_lines.append("")
            continue
        if re.fullmatch(r"[-*_]{3,}", stripped):
            out_lines.append("-" * 40)
            continue

        heading_match = re.match(r"^(#{1,4})\s+(.+)$", stripped)
        if heading_match:
            lvl = len(heading_match.group(1))
            title = _strip_inline_md(heading_match.group(2).strip())
            if out_lines and out_lines[-1] != "":
                out_lines.append("")
            if lvl <= 2:
                out_lines.append(title.upper())
                out_lines.append("-" * min(len(title), 56))
            else:
                out_lines.append(f"{title}:")
            continue

        if stripped.startswith("|"):
            row_line = stripped.strip("|")
            if re.fullmatch(r"[\s:|-]+", row_line):
                continue
            cells = [_strip_inline_md(c.strip()) for c in row_line.split("|")]
            out_lines.append("  " + " | ".join(cells))
            continue

        if stripped.startswith(">"):
            out_lines.append("  | " + _strip_inline_md(stripped.lstrip(">").strip()))
            continue

        bullet_match = re.match(r"^(\s*)[-*•]\s+(.+)$", raw)
        if bullet_match:
            indent = "    " if len(bullet_match.group(1).replace("\t", "  ")) >= 2 else "  "
            marker = "*" if indent == "    " else "-"
            out_lines.append(f"{indent}{marker} {_strip_inline_md(bullet_match.group(2).strip())}")
            continue

        num_match = re.match(r"^\s*(\d+[.)])\s+(.+)$", raw)
        if num_match:
            out_lines.append(f"  {num_match.group(1)} {_strip_inline_md(num_match.group(2).strip())}")
            continue

        out_lines.append(_strip_inline_md(stripped))

    return ("\n".join(out_lines).strip() + "\n").encode("utf-8")


def render_export_buttons(markdown_text: str, mode_label: str) -> None:
    st.markdown("---")
    st.caption("Download formatted study guide:")
    c_pdf, c_docx, c_md, c_txt = st.columns(4)
    with c_pdf:
        st.download_button(
            label="📄 PDF",
            data=markdown_to_pdf_bytes(markdown_text, mode_label),
            file_name="study_notes_output.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
    with c_docx:
        st.download_button(
            label="📝 DOCX",
            data=markdown_to_docx_bytes(markdown_text, mode_label),
            file_name="study_notes_output.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    with c_md:
        st.download_button(
            label="📑 MD",
            data=markdown_to_md_bytes(markdown_text, mode_label),
            file_name="study_notes_output.md",
            mime="text/markdown",
            use_container_width=True,
        )
    with c_txt:
        st.download_button(
            label="📃 TXT",
            data=markdown_to_txt_bytes(markdown_text, mode_label),
            file_name="study_notes_output.txt",
            mime="text/plain",
            use_container_width=True,
        )


# Apply Custom Styling & Hero Header
inject_custom_css()

st.markdown(
    """
    <div class="hero-banner">
        <span class="hero-badge">Gen AI Virtual Internship Project</span>
        <h1 class="hero-title">📚 AI Study Notes &amp; Q&amp;A Assistant</h1>
        <p class="hero-subtitle">
            Transform lecture notes, PDFs, and documents into concise summaries, key takeaways, and exam-ready Q&amp;A.
        </p>
    </div>
    """,
    unsafe_allow_html=True,
)

api_key = get_api_key()
if not api_key:
    st.error(
        "GEMINI_API_KEY not found. Set it in `.env` locally or in Streamlit Cloud **App settings → Secrets**."
    )
    st.stop()

client = get_client(api_key)

col1, col2 = st.columns([1, 1.15], gap="large")

with col1:
    with st.container(border=True):
        st.markdown(
            '<div class="panel-header"><span class="step-pill">1</span> Study Material Input</div>',
            unsafe_allow_html=True,
        )
        tab_upload, tab_paste = st.tabs(["📁 Upload File", "✍️ Paste Notes"])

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

        st.markdown("<div style='height: 0.35rem;'></div>", unsafe_allow_html=True)
        mode = st.selectbox(
            "Select Output Type:",
            list(MODE_INSTRUCTIONS.keys()),
        )

        speed_mode = st.radio(
            "Model Priority:",
            ["Balanced & Fast (Recommended)", "Maximum Speed"],
            horizontal=True,
        )

        st.markdown("<div style='height: 0.35rem;'></div>", unsafe_allow_html=True)
        generate_btn = st.button(
            "✨ Generate Study Material",
            type="primary",
            use_container_width=True,
            disabled=file_too_large,
        )

with col2:
    with st.container(border=True):
        st.markdown(
            '<div class="panel-header"><span class="step-pill">2</span> Generated Study Guide</div>',
            unsafe_allow_html=True,
        )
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
                        st.session_state["generated_meta"] = f"⚡ Generated with {used_model} in {elapsed:.1f}s"
                        st.markdown(
                            f'<span class="meta-badge">{st.session_state["generated_meta"]}</span>',
                            unsafe_allow_html=True,
                        )
                        render_export_buttons(output_text, mode)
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
                st.markdown(
                    f'<span class="meta-badge">{st.session_state["generated_meta"]}</span>',
                    unsafe_allow_html=True,
                )
            render_export_buttons(
                st.session_state["generated_output"],
                st.session_state.get("generated_mode", "Study Notes"),
            )
        else:
            st.markdown(
                """
                <div class="empty-state-box">
                    <div class="empty-icon">🎓</div>
                    <div class="empty-title">Your AI Study Guide Will Appear Here</div>
                    <p class="empty-desc">
                        Upload a lecture PDF, Word document, or paste your notes on the left, choose an output format, and click <b>Generate Study Material</b>.
                    </p>
                    <div class="feature-chips">
                        <span class="chip">📝 Concise Summaries</span>
                        <span class="chip">🎯 Key Takeaways</span>
                        <span class="chip">❓ Exam Q&amp;A</span>
                        <span class="chip">📥 PDF / DOCX / MD Export</span>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )