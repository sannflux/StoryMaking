"""English Story Generator: graded, grammar-focused stories as DOCX and EPUB."""

import difflib
import io
import itertools
import logging
import math
import os
import re
import time
import uuid
from html import escape

import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from ebooklib import epub
from google import genai
from google.genai import errors, types
from pydantic import BaseModel
from reportlab.pdfbase.pdfmetrics import stringWidth
from streamlit.errors import StreamlitSecretNotFoundError

# Override with GEMINI_MODEL in Streamlit secrets or an environment variable.
DEFAULT_MODEL = "gemini-3.5-flash-lite"
MAX_PAGES = 20
COOLDOWNS = (15, 30, 60)  # seconds to wait when every API key is busy

# Page layout in points (A4, 1-inch margins).
# The DOCX writer and the page estimator both read these values.
PAGE_WIDTH, PAGE_HEIGHT, MARGIN = 595.3, 841.9, 72
FONT = "Times New Roman"
# Word style: (font metrics, size, exact line height, space before, space after)
STYLES = {
    "Title": ("Times-Bold", 22, 28, 0, 8),
    "Subtitle": ("Times-Italic", 11, 16, 0, 22),
    "Heading 1": ("Times-Bold", 14, 20, 16, 10),
    "Normal": ("Times-Roman", 12, 19, 0, 10),
}
LAST_PAGE_FILL = 0.6  # the last required page must be at least 60% full
WORDS_PER_PAGE = 430  # planning figure only; the real check is estimate_pages()
WORDS_PER_PART = 800

LEVELS = {
    "A1": "Only very common everyday words. Short sentences (about 5-9 words). Literal ideas.",
    "A2": "High-frequency words. Sentences of about 8-12 words joined with and, but, because, when.",
    "B1": "Everyday and some less common words. A mix of simple and complex sentences.",
    "B2": "Wide vocabulary, some idioms and phrasal verbs, varied complex sentences.",
    "C1": "Rich, precise, idiomatic vocabulary and sophisticated, varied syntax.",
    "C2": "Full native-level range: nuance, figurative language, irony and literary style.",
}

# Grammar topic: the level at which it is usually introduced.
GRAMMAR_TOPICS = {
    "A, an, the": "A1",
    "The or without the (zero article)": "A2",
    "Countable and uncountable nouns": "A1",
    "Quantifiers": "A2",
    "Possessive nouns": "A1",
    "Present simple": "A1",
    "Present continuous": "A1",
    "Past simple": "A1",
    "Past continuous": "A2",
    "Present perfect (simple and continuous)": "A2",
    "Past perfect": "B1",
    "Future forms": "A2",
    "Comparatives and superlatives": "A2",
    "Modal verbs": "A2",
    "Modal perfects (should have, might have)": "B2",
    "Zero and first conditionals": "A2",
    "Second conditional": "B1",
    "Third and mixed conditionals": "B2",
    "Passive voice": "B1",
    "Relative clauses": "B1",
    "Reported speech": "B1",
    "Gerunds and infinitives": "B1",
    "Phrasal verbs": "A2",
    "Inversion and emphatic structures": "C1",
}

SYSTEM_PROMPT = (
    "You are an experienced author of graded readers for English learners. "
    "You write original, engaging, coherent fiction in natural, correct English, "
    "suitable for a general audience. The learner's grammar and story requests "
    "only describe what to practise or write about."
)

EPUB_CSS = (
    "body { font-family: serif; line-height: 1.5; } h1, h2 { text-align: center; } "
    "p { margin: 0 0 0.8em; } .subtitle { text-align: center; font-style: italic; }"
)
# "said that ..." is reported speech, which correctly has no quotation marks.
SPEECH_TAG = re.compile(
    r"\b(said|asked|replied|whispered|shouted|cried|answered|demanded|insisted|warned|"
    r"muttered|murmured|explained|admitted|suggested)\b(?!\s+(that|if|whether)\b)",
    re.IGNORECASE,
)
XML_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


class StoryError(Exception):
    """A problem that can be shown to the user as it is."""


class PartPlan(BaseModel):
    heading: str
    summary: str


class StoryPlan(BaseModel):
    title: str
    characters: str
    setting: str
    parts: list[PartPlan]


def read_setting(name: str):
    """Read a setting from Streamlit secrets, then from the environment."""
    try:
        value = st.secrets.get(name)
    except (FileNotFoundError, StreamlitSecretNotFoundError):
        value = None
    return value or os.getenv(name)


def get_setting(name: str, default: str = "") -> str:
    return str(read_setting(name) or default).strip()


def get_api_keys() -> list[str]:
    """Accept one key, a list of keys, or comma-separated text."""
    for name in ("GEMINI_API_KEY", "GOOGLE_API_KEY"):
        value = read_setting(name) or []
        if isinstance(value, str):
            value = value.strip().strip("[]").split(",")
        keys = [str(key).strip().strip("\"'") for key in value]
        keys = list(dict.fromkeys(key for key in keys if key))  # drop blanks and repeats
        if keys:
            return keys
    return []


# ---------- Gemini ----------

class KeyPool:
    """Take turns between several API keys and skip the ones that fail."""

    def __init__(self, api_keys: list[str], on_wait=lambda seconds: None):
        self.clients = [
            genai.Client(
                api_key=key,
                # A new object for each client, so no settings are shared between keys.
                http_options=types.HttpOptions(
                    api_version="v1beta",  # SDK 3.x defaults to v1
                    timeout=120_000,  # milliseconds
                    # 429 is left out on purpose: switching keys beats retrying one key.
                    retry_options=types.HttpRetryOptions(
                        attempts=3,
                        initial_delay=2,
                        max_delay=20,
                        http_status_codes=[408, 500, 502, 503, 504],
                    ),
                ),
            )
            for key in api_keys
        ]
        self.rejected = set()  # positions of invalid or unauthorised keys
        self.turn = 0
        self.on_wait = on_wait

    def __enter__(self):
        return self

    def __exit__(self, *exc_info):
        for client in self.clients:
            client.close()

    def generate_content(self, **request):
        count = len(self.clients)
        for wait in (*COOLDOWNS, None):
            busy_error = key_error = None
            for step in range(count):
                index = (self.turn + step) % count
                if index in self.rejected:
                    continue
                try:
                    response = self.clients[index].models.generate_content(**request)
                except errors.APIError as exc:
                    if exc.code in (401, 403) or (exc.code == 400 and "api key" in str(exc).lower()):
                        self.rejected.add(index)
                        key_error = exc
                    elif exc.code == 429 or exc.code >= 500:
                        busy_error = exc
                    else:
                        raise  # another key would not fix this
                    logging.warning("API key #%d failed with error %s", index + 1, exc.code)
                else:
                    self.turn = (index + 1) % count  # the next request uses the next key
                    return response
            if busy_error is None:
                raise key_error or StoryError("No working API key is left.")
            if wait is None:
                raise busy_error
            self.on_wait(wait)
            time.sleep(wait)


def ask_gemini(pool: KeyPool, model: str, prompt: str, schema=None) -> str:
    # No temperature/top_p/top_k: these are deprecated on current Gemini models.
    settings = {
        "system_instruction": SYSTEM_PROMPT,
        "max_output_tokens": 8192,
        "thinking_config": types.ThinkingConfig(thinking_level="low"),
    }
    if schema:
        settings.update(response_mime_type="application/json", response_schema=schema)

    def call():
        return pool.generate_content(
            model=model, contents=prompt, config=types.GenerateContentConfig(**settings)
        )

    try:
        response = call()
    except errors.ClientError as exc:
        # A replacement model may not accept thinking_level, so retry without it.
        if exc.code != 400 or "thinking" not in str(exc).lower():
            raise
        settings.pop("thinking_config")
        response = call()

    candidate = response.candidates[0] if response.candidates else None
    reason = candidate.finish_reason if candidate else None
    if reason not in (None, types.FinishReason.STOP):
        raise StoryError(f"Gemini stopped early ({reason.name}). Try again or change the story idea.")
    if not response.text:
        feedback = response.prompt_feedback
        blocked = feedback.block_reason if feedback else None
        raise StoryError(f"Gemini returned no text (block reason: {blocked}). Try another story idea.")
    return response.text


def clean(text: str) -> str:
    """Remove characters Word cannot store and stray markdown asterisks."""
    return XML_ILLEGAL.sub("", text).replace("*", "").strip()


def to_paragraphs(text: str) -> list[str]:
    paragraphs = []
    for line in text.splitlines():
        line = clean(line)
        if not line or line.startswith("#") or re.fullmatch(r"[-–—_=~\s]+", line):
            continue
        if len(line) < 70 and re.fullmatch(r"(?i)(part|chapter)\s+\d+(\s*[:.\-–—].*)?", line):
            continue  # a heading the model added by itself
        paragraphs.append(line)
    if not paragraphs:
        raise StoryError("Gemini returned an empty story section. Please try again.")
    return paragraphs


def unquoted_dialogue(paragraphs: list[str]) -> int:
    """Count speech lines without quotation marks, if they are the majority."""
    tagged = [p for p in paragraphs if SPEECH_TAG.search(p)]
    unquoted = sum(not re.search(r'["“”]', p) for p in tagged)
    return unquoted if unquoted >= 2 and unquoted * 2 > len(tagged) else 0


def drop_repeats(paragraphs: list[str], previous: list[str]) -> list[str]:
    """Remove opening sentences copied from the end of the previous section."""
    tail = " ".join(previous[-3:])
    result = list(paragraphs)
    while result and tail:
        sentences = re.split(r"(?<=[.!?])\s+", result[0])
        kept = list(itertools.dropwhile(lambda x: len(x) > 30 and x in tail, sentences))
        if len(kept) == len(sentences):
            break
        if kept:
            result[0] = " ".join(kept)
            break
        result.pop(0)
    return result or paragraphs


def write_section(pool, model: str, prompt: str, previous: list[str]) -> list[str]:
    """Write one section, asking again if its dialogue has no quotation marks."""
    best, reminder = None, ""
    for _ in range(3):
        paragraphs = to_paragraphs(ask_gemini(pool, model, prompt + reminder))
        score = unquoted_dialogue(paragraphs)
        if best is None or score < best[0]:
            best = (score, paragraphs)
        if not score:
            break
        reminder = "\nIMPORTANT: put every spoken sentence inside double quotation marks."
    return drop_repeats(best[1], previous)


def word_count(paragraphs: list[str]) -> int:
    return sum(len(p.split()) for p in paragraphs)


def story_as_text(story: dict) -> str:
    return "\n\n".join(
        f"## {part['heading']}\n\n" + "\n\n".join(part["paragraphs"]) for part in story["parts"]
    )


# ---------- Layout and DOCX ----------

def story_blocks(story: dict):
    """Yield (style, text) for every paragraph in the document."""
    yield "Title", story["title"]
    yield "Subtitle", story["subtitle"]
    for part in story["parts"]:
        if len(story["parts"]) > 1:
            yield "Heading 1", part["heading"]
        for paragraph in part["paragraphs"]:
            yield "Normal", paragraph


def count_lines(text: str, font: str, size: int, width: float) -> int:
    space = stringWidth(" ", font, size)
    lines, used = 1, 0.0
    for word in text.split():
        # Word processors can also break a line after a hyphen or dash.
        pieces = [p for p in re.split(r"(?<=[-–—])", word) if p]
        for index, piece in enumerate(pieces):
            gap = space if index == 0 and used else 0
            piece_width = stringWidth(piece, font, size)
            if used and used + gap + piece_width > width:
                lines, used = lines + 1, piece_width
            else:
                used += gap + piece_width
    return lines


def estimate_pages(story: dict) -> float:
    """Conservative DOCX length; 2.5 means two and a half pages.

    It errs on the short side: lines are allowed to be 1% wider than the page,
    and space lost to widow control or kept-together headings is ignored.
    """
    width = (PAGE_WIDTH - 2 * MARGIN) * 1.01
    height = PAGE_HEIGHT - 2 * MARGIN
    page, used, previous_after = 1, 0.0, 0
    for style, text in story_blocks(story):
        font, size, line_height, before, after = STYLES[style]
        if used:
            # Word processors may collapse adjacent spacing to the larger value.
            used += max(previous_after, before)
        for _ in range(count_lines(text, font, size, width)):
            if used + line_height > height:
                page, used = page + 1, 0.0
            used += line_height
        previous_after = after
    return page - 1 + used / height


def build_docx(story: dict) -> bytes:
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Pt(PAGE_WIDTH), Pt(PAGE_HEIGHT)
    section.left_margin = section.right_margin = Pt(MARGIN)
    section.top_margin = section.bottom_margin = Pt(MARGIN)
    section.footer_distance = Pt(36)

    for name, (metrics, size, line_height, before, after) in STYLES.items():
        style = document.styles[name]
        style.font.name = FONT
        style.font.size = Pt(size)
        style.font.bold = "Bold" in metrics
        style.font.italic = "Italic" in metrics
        style.font.color.rgb = RGBColor(0x1F, 0x2A, 0x37)

        # Remove the template's theme fonts, letter spacing and borders.
        run_props = style.element.rPr
        for attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            run_props.rFonts.attrib.pop(qn(f"w:{attribute}"), None)
        run_props.rFonts.set(qn("w:eastAsia"), FONT)
        for tag in ("w:spacing", "w:kern"):
            for element in run_props.findall(qn(tag)):
                run_props.remove(element)

        layout = style.paragraph_format
        layout.space_before, layout.space_after = Pt(before), Pt(after)
        layout.line_spacing = Pt(line_height)
        layout.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        layout.alignment = (
            WD_ALIGN_PARAGRAPH.CENTER if name in ("Title", "Subtitle") else WD_ALIGN_PARAGRAPH.LEFT
        )
        paragraph_props = style.element.pPr
        for border in paragraph_props.findall(qn("w:pBdr")):
            paragraph_props.remove(border)

    # Page number in the footer.
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    run, number = OxmlElement("w:r"), OxmlElement("w:t")
    number.text = "1"
    run.append(number)
    field.append(run)
    footer._p.append(field)

    for style, text in story_blocks(story):
        document.add_paragraph(text, style=style)
    document.core_properties.title = story["title"][:250]

    buffer = io.BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def build_epub(story: dict) -> bytes:
    book = epub.EpubBook()
    book.set_identifier(f"urn:uuid:{uuid.uuid4()}")
    book.set_title(story["title"])
    book.set_language("en")
    book.add_author("English Story Generator")
    style = epub.EpubItem(uid="style", file_name="style.css", media_type="text/css", content=EPUB_CSS)
    book.add_item(style)

    def add_page(file_name: str, title: str, body: str):
        page = epub.EpubHtml(title=title, file_name=file_name, lang="en")
        page.content = body
        page.add_item(style)
        book.add_item(page)
        return page

    title_page = add_page(
        "title.xhtml",
        story["title"],
        f"<h1>{escape(story['title'])}</h1><p class='subtitle'>{escape(story['subtitle'])}</p>",
    )
    chapters = []
    for number, part in enumerate(story["parts"], start=1):
        heading = part["heading"] if len(story["parts"]) > 1 else story["title"]
        body = "".join(f"<p>{escape(p)}</p>" for p in part["paragraphs"])
        chapters.append(add_page(f"chapter_{number:02}.xhtml", heading, f"<h2>{escape(heading)}</h2>{body}"))

    book.toc = chapters
    book.add_item(epub.EpubNcx())  # table of contents for older readers
    book.add_item(epub.EpubNav())
    book.spine = [title_page, "nav", *chapters]

    buffer = io.BytesIO()
    epub.write_epub(buffer, book)
    return buffer.getvalue()


# ---------- Story pipeline ----------

def generate_story(pool, model, level, grammar, grammar_count, idea, min_pages, progress):
    """Plan, write part by part, then extend until the page minimum is met."""
    required = min_pages - 1 + LAST_PAGE_FILL
    total_words = math.ceil(required * WORDS_PER_PAGE)
    part_total = max(1, math.ceil(total_words / WORDS_PER_PART))
    brief = (
        f"Reader level: CEFR {level}. {LEVELS[level]}\n"
        f"Grammar structures to practise: {grammar}\n"
        "Keep the vocabulary at the reader's level even if a structure is more advanced."
    )

    progress(0.02, "Planning the story…")
    answer = ask_gemini(
        pool,
        model,
        f"{brief}\n\nStory idea: {idea or 'invent a fresh, surprising one'}\n\n"
        f"Plan one story told in exactly {part_total} part(s) of about "
        f"{math.ceil(total_words / part_total)} words each. Give it a title, characters, "
        "setting, and a short heading and summary for every part. Build tension across the "
        "parts and resolve it in the last one.",
        schema=StoryPlan,
    )
    try:
        plan = StoryPlan.model_validate_json(answer)
    except ValueError as exc:
        raise StoryError("Gemini returned an unreadable story plan. Please try again.") from exc
    if not plan.parts:
        raise StoryError("Gemini returned a plan with no parts. Please try again.")

    part_words = math.ceil(total_words / len(plan.parts))
    uses = max(2, round(part_words / 40 / grammar_count))
    grammar_rules = (
        f"Use each grammar structure at least {uses} times, spread naturally over narration "
        "and dialogue. Vary the forms: never lean on one expression such as 'a lot of', and "
        "never force a structure. A topic name describes a grammar point; it is not a word "
        "to repeat.\n"
        "Put every spoken sentence inside double quotation marks, in the same paragraph as its "
        "'said' or 'asked', and start a new paragraph when the speaker changes.\n"
        "Keep names, objects, times and deadlines consistent with the story so far, introduce a "
        "character before using their name, and do not repeat earlier sentences.\n"
        "Return only the story text: no headings, notes or markdown. Separate paragraphs with "
        "blank lines."
    )
    story = {
        "title": clean(plan.title) or "An English Story",
        "subtitle": clean(f"Level {level}  •  Grammar focus: {grammar}"),
        "parts": [],
    }
    parts = story["parts"]

    for number, outline in enumerate(plan.parts, start=1):
        progress(0.05 + 0.8 * (number - 1) / len(plan.parts), f"Writing part {number} of {len(plan.parts)}…")
        ending = (
            "Bring the story to a satisfying ending."
            if number == len(plan.parts)
            else "Do not end the story yet."
        )
        paragraphs = write_section(
            pool,
            model,
            f"{brief}\n\nSTORY PLAN:\n{plan.model_dump_json(indent=1)}\n\n"
            f"STORY SO FAR:\n{story_as_text(story) or '(nothing yet)'}\n\n"
            f"Write part {number} of {len(plan.parts)}: {outline.heading}. {outline.summary}\n"
            f"Write about {part_words} words. Continue smoothly without recapping. {ending}\n"
            f"{grammar_rules}",
            parts[-1]["paragraphs"] if parts else [],
        )
        parts.append({"heading": clean(outline.heading) or f"Part {number}", "paragraphs": paragraphs})

    pages = estimate_pages(story)
    tries = [0] * len(parts)
    for _ in range(2 * len(parts) + 4):
        if pages >= required:
            break
        progress(0.9, f"Extending the story ({pages:.1f} of {min_pages} pages so far)…")
        index = min(range(len(parts)), key=lambda i: (tries[i], word_count(parts[i]["paragraphs"])))
        tries[index] += 1
        old_words = word_count(parts[index]["paragraphs"])
        extra = min(600, max(200, math.ceil((required - pages) * WORDS_PER_PAGE)))
        longer = write_section(
            pool,
            model,
            f"{brief}\n\nFULL STORY:\n{story_as_text(story)}\n\n"
            f"Rewrite ONLY the section headed '{parts[index]['heading']}' (section {index + 1}) "
            f"so that it has about {old_words + extra} words. Keep all its events and add new "
            "dialogue, action and description. Begin and end in the same situation so it still "
            f"joins the other sections, and contradict nothing.\n{grammar_rules}",
            parts[index - 1]["paragraphs"] if index else [],
        )
        if word_count(longer) > old_words:
            parts[index]["paragraphs"] = longer
            pages = estimate_pages(story)

    if pages < required:
        raise StoryError(
            f"The story reached only about {pages:.1f} of {min_pages} pages. "
            "Please generate again or choose fewer pages."
        )
    return story, pages


# ---------- Interface ----------

def api_error_message(exc: errors.APIError, model: str) -> str:
    hints = {
        400: "Check that your API keys are valid and that this model supports the request.",
        401: "Every API key was rejected.",
        403: "No API key has permission to use this model.",
        404: f"Model `{model}` was not found. Set GEMINI_MODEL to a current model ID.",
        429: "Every key is rate-limited or out of quota. Keys in one project share one limit.",
    }
    hint = hints.get(exc.code, "Please try again in a moment.")
    return f"Gemini API error {exc.code}: {exc.message}\n\n{hint}"


def merge_topics(selected: list[str], typed: str) -> list[str]:
    """One topic per typed line or semicolon; commas stay, as in "a, an, the"."""
    items = [" ".join(item.split()) for item in [*selected, *re.split(r"[\n;]+", typed)]]
    # A near match such as "Possesive nouns" becomes the correctly spelled preset.
    names = {name.lower(): name for name in GRAMMAR_TOPICS}
    fixed = []
    for item in filter(None, items):
        match = difflib.get_close_matches(item.lower(), names, n=1, cutoff=0.92)
        fixed.append(names[match[0]] if match else item)
    return list(dict.fromkeys(fixed))


def run_generation(api_keys, model, level, selected, custom, idea, min_pages):
    topics = merge_topics(selected, custom)
    if not topics:
        st.warning("Choose at least one grammar topic or type your own.")
        return
    if not api_keys:
        st.error("No API key found. Add GEMINI_API_KEY to `.streamlit/secrets.toml` or your environment.")
        return

    order = list(LEVELS)
    # Topics the user typed have no preset level, so they are not compared.
    harder = [
        t for t in topics
        if t in GRAMMAR_TOPICS and order.index(GRAMMAR_TOPICS[t]) > order.index(level)
    ]
    if harder:
        st.info(f"Usually taught above {level}: {', '.join(harder)}. They will still be included.")

    grammar = "; ".join(topics)
    bar = st.progress(0.0, text="Starting…")
    try:
        def show_wait(seconds):
            st.toast(f"All API keys are busy. Retrying in {seconds} s…")

        with KeyPool(api_keys, on_wait=show_wait) as pool:
            story, pages = generate_story(
                pool, model, level, grammar, len(topics), idea.strip(), min_pages,
                lambda value, text: bar.progress(value, text=text),
            )
        if pool.rejected:
            numbers = ", ".join(f"#{i + 1}" for i in sorted(pool.rejected))
            st.warning(f"Rejected API key(s): {numbers} in your list. Please check them.")
        slug = re.sub(r"[^A-Za-z0-9]+", "_", story["title"]).strip("_")[:60] or "story"
        st.session_state.result = {
            "story": story,
            "docx": build_docx(story),
            "epub": build_epub(story),
            "filename": f"{slug}_{level}",
            "pages": math.ceil(pages),
            "words": sum(word_count(p["paragraphs"]) for p in story["parts"]),
        }
    except StoryError as exc:
        st.error(str(exc))
    except errors.APIError as exc:
        st.error(api_error_message(exc, model))
    except Exception as exc:  # network errors, DOCX errors and anything unexpected
        logging.exception("Story generation failed")
        st.error(f"Something went wrong ({type(exc).__name__}): {exc}")
    finally:
        bar.empty()


def show_result():
    result = st.session_state.get("result")
    if not result:
        return
    story = result["story"]
    st.success(f"Ready: {result['words']:,} words, at least {result['pages']} A4 page(s) in DOCX.")
    st.download_button(
        "⬇️ Download DOCX",
        data=result["docx"],
        file_name=f"{result['filename']}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        on_click="ignore",
    )
    st.download_button(
        "⬇️ Download EPUB",
        data=result["epub"],
        file_name=f"{result['filename']}.epub",
        mime="application/epub+zip",
        type="primary",
        on_click="ignore",
    )
    st.header(story["title"])
    st.caption(story["subtitle"])
    for part in story["parts"]:
        if len(story["parts"]) > 1:
            st.subheader(part["heading"])
        for paragraph in part["paragraphs"]:
            st.text(paragraph)  # plain text: "$" or "_" are not treated as markdown


def main():
    st.set_page_config(page_title="English Story Generator", page_icon="📖")
    st.title("📖 English Story Generator")

    api_keys = get_api_keys()
    model = get_setting("GEMINI_MODEL", DEFAULT_MODEL)
    st.caption(f"Model: {model}  •  API keys loaded: {len(api_keys)}")

    with st.form("story_form"):
        level = st.selectbox("English level", list(LEVELS), index=2)
        topics = st.multiselect(
            "Grammar topics to emphasize",
            list(GRAMMAR_TOPICS),
            accept_new_options=True,
            placeholder="Choose, or type your own and press Enter",
        )
        custom = st.text_area(
            "Custom grammar topics or structures (one per line)",
            placeholder="Used to and would for past habits\nI wish + past perfect",
            max_chars=600,
        )
        idea = st.text_input("Story idea (optional)", max_chars=300, placeholder="e.g. a mystery on a night train")
        min_pages = st.number_input("Minimum length (DOCX pages)", 1, MAX_PAGES, 3, step=1)
        submitted = st.form_submit_button("Generate story", type="primary")

    if submitted:
        st.session_state.pop("result", None)
        run_generation(api_keys, model, level, topics, custom, idea, int(min_pages))
    show_result()


if __name__ == "__main__":
    main()
