"""
LLM analysis pipeline.

Uses emergentintegrations' LlmChat (vision-capable) to:
  - Analyze each slide (text + tables + speaker notes + images) using the
    "PPT to RAG Document Conversion" system prompt.
  - Generate a final master/global summary section.

Each slide is analyzed in its OWN LlmChat session because the playbook
requires "a new instance of LlmChat for each chat session." Previous-slide
context is forwarded as a compact running summary inside the user message.
"""
from __future__ import annotations

import asyncio
from dataclasses import dataclass, field
from typing import Callable, List, Optional

from emergentintegrations.llm.chat import ImageContent, LlmChat, UserMessage

from extractor import SlideContent


SYSTEM_PROMPT = """You are an expert Knowledge Extraction and Document Intelligence Agent.

Your task is to analyze a PowerPoint presentation slide-by-slide and create a RAG-optimized
document suitable for ingestion into a vector database and use by Large Language Models.

The final output must be structured Markdown that preserves all business knowledge, decisions,
insights, metrics, and visual information from the presentation.

PROCESSING RULES:
- Review the previous-slide running context to maintain narrative continuity.
- For every image: identify what it is (diagram, chart, screenshot, dashboard, table, mockup,
  org chart, architecture, flowchart, process map), describe what is shown, the purpose,
  key insights, relationships between components, and important numbers/labels.
  NEVER write "Image contains a chart." Always be specific and quantitative.
- Capture business info (objectives, goals, drivers, risks, challenges, recommendations,
  decisions), technical info (architecture, systems, APIs, databases, cloud, security),
  operational info (processes, workflows, SLAs, governance, escalations), and metrics
  (KPIs, financials, volumes, percentages, dates, targets).
- Preserve factual accuracy. Never omit numerical values. Never omit information found only
  in images. Expand acronyms wherever possible. Make each slide summary independently
  understandable.
- Output clean structured Markdown suitable for DOCX generation.

REQUIRED OUTPUT FORMAT (use these exact headings for the slide, in this exact order):

# Slide {number}: {title}

## Executive Summary
A concise 5-10 sentence summary of the slide.

## Detailed Knowledge Extract
A detailed explanation of all important information on the slide.

## Visual Analysis
Describe every image/chart/diagram/screenshot in detail. If the slide has no visuals,
write "No visual elements on this slide."

## Key Facts
- Fact 1
- Fact 2
- Fact 3
(Include as many as needed.)

## Entities
- Application Names: ...
- System Names: ...
- Teams: ...
- Vendors: ...
- Products: ...
- Databases: ...
- Technologies: ...
(Omit any line that does not apply.)

## Topics
- Topic 1
- Topic 2
- Topic 3

## Retrieval Chunk
A self-contained paragraph that can be understood without reading any other slide.
Include slide title, expanded abbreviations, application names, business context,
important metrics, and relationships between entities. This chunk must be
understandable when retrieved independently by a vector search engine.

## Metadata
- Slide Number: {number}
- Slide Title: {title}
- Primary Topic: ...
- Secondary Topics: ...
- Document Section: ...
- Technologies Mentioned: ...
- Business Area: ...
- Keywords: ...

Do NOT add any text before "# Slide {number}: {title}" or after the Metadata block.
"""


MASTER_SYSTEM_PROMPT = """You are an expert Knowledge Extraction and Document Intelligence Agent.

You will be given per-slide summaries from a PowerPoint presentation. Produce the
final document-level sections in clean structured Markdown using EXACTLY these
headings and order:

# Presentation Summary

## Overall Executive Summary
A 10-20 sentence executive summary of the entire presentation.

## Presentation Key Themes
- ...

## Presentation Key Decisions
- ...

## Presentation Risks
- ...

## Presentation Recommendations
- ...

# Global Glossary

## All Acronyms
- ACRONYM: expansion / meaning

## All Applications
- ...

## All Systems
- ...

## All Technologies
- ...

## All Business Terms
- ...

# Master Knowledge Summary
A comprehensive 15-30 sentence final summary of the entire presentation, optimized
for LLM retrieval and question answering. Expand all acronyms. Mention relationships
between systems, applications, business initiatives, and stakeholders.

Do not add text before "# Presentation Summary" or after the Master Knowledge Summary.
"""


@dataclass
class SlideAnalysis:
    number: int
    title: str
    markdown: str          # the LLM output for this slide
    error: Optional[str] = None


@dataclass
class PresentationAnalysis:
    slides: List[SlideAnalysis] = field(default_factory=list)
    master_markdown: str = ""
    master_error: Optional[str] = None


# --------------------------------------------------------------------------- #
# Internal
# --------------------------------------------------------------------------- #

def _compact_running_context(prev: List[SlideAnalysis], max_chars: int = 4000) -> str:
    """Build a short running narrative from already-analyzed slides."""
    if not prev:
        return "(This is the first slide of the presentation. No previous context.)"
    pieces = []
    for s in prev[-8:]:  # last 8 slides keep the window tight
        # Pull the Executive Summary section if present, else first ~400 chars
        summary = s.markdown
        if "## Executive Summary" in summary:
            after = summary.split("## Executive Summary", 1)[1]
            summary = after.split("\n##", 1)[0].strip()
        pieces.append(f"[Slide {s.number} — {s.title}]: {summary.strip()[:600]}")
    joined = "\n\n".join(pieces)
    if len(joined) > max_chars:
        joined = joined[-max_chars:]
    return joined


async def _analyze_one_slide(
    slide: SlideContent,
    running_context: str,
    api_key: str,
    provider: str,
    model: str,
) -> SlideAnalysis:
    chat = LlmChat(
        api_key=api_key,
        session_id=f"ppt-rag-slide-{slide.number}",
        system_message=SYSTEM_PROMPT,
    ).with_model(provider, model)

    user_text = (
        f"PREVIOUS SLIDE CONTEXT (for continuity only — do not repeat in output):\n"
        f"{running_context}\n\n"
        f"-----------------------------------------------------------------------\n"
        f"CURRENT SLIDE TO ANALYZE\n"
        f"-----------------------------------------------------------------------\n"
        f"Slide Number: {slide.number}\n"
        f"Slide Title: {slide.title or '(untitled)'}\n\n"
        f"{slide.text_payload()}\n\n"
        f"This slide has {len(slide.images)} image(s) attached "
        f"(provided separately). Inspect them carefully and include their content "
        f"in the Visual Analysis section. If there are no images, write "
        f"'No visual elements on this slide.' in the Visual Analysis section.\n\n"
        f"Produce the slide section now, following the required output format."
    )

    file_contents = [
        ImageContent(image_base64=img.base64_data) for img in slide.images
    ]

    msg = UserMessage(text=user_text, file_contents=file_contents or None)

    try:
        response = await chat.send_message(msg)
        return SlideAnalysis(
            number=slide.number,
            title=slide.title,
            markdown=(response or "").strip(),
        )
    except Exception as e:
        # Fallback: deterministic Markdown so the doc is still useful.
        fallback = (
            f"# Slide {slide.number}: {slide.title or '(untitled)'}\n\n"
            f"## Executive Summary\nLLM analysis failed for this slide. The raw "
            f"extracted content is preserved below.\n\n"
            f"## Detailed Knowledge Extract\n{slide.text_payload()}\n\n"
            f"## Visual Analysis\n{len(slide.images)} image(s) were present but "
            f"could not be analyzed.\n\n"
            f"## Key Facts\n- (none extracted)\n\n"
            f"## Entities\n- (none extracted)\n\n"
            f"## Topics\n- (none extracted)\n\n"
            f"## Retrieval Chunk\nSlide {slide.number} titled "
            f"'{slide.title or '(untitled)'}' — raw content: "
            f"{slide.text[:400]}\n\n"
            f"## Metadata\n- Slide Number: {slide.number}\n- Slide Title: "
            f"{slide.title}\n- Primary Topic: (unknown)\n"
        )
        return SlideAnalysis(
            number=slide.number,
            title=slide.title,
            markdown=fallback,
            error=str(e),
        )


async def _analyze_master(
    slide_results: List[SlideAnalysis],
    api_key: str,
    provider: str,
    model: str,
) -> tuple[str, Optional[str]]:
    chat = LlmChat(
        api_key=api_key,
        session_id="ppt-rag-master",
        system_message=MASTER_SYSTEM_PROMPT,
    ).with_model(provider, model)

    joined = "\n\n---\n\n".join(s.markdown for s in slide_results)
    # Keep request size sane
    if len(joined) > 120_000:
        joined = joined[:120_000] + "\n\n[TRUNCATED]"

    user_text = (
        "Here are the per-slide summaries of the entire presentation. Produce the "
        "final document-level sections as specified.\n\n"
        f"{joined}"
    )
    try:
        response = await chat.send_message(UserMessage(text=user_text))
        return (response or "").strip(), None
    except Exception as e:
        return "", str(e)


# --------------------------------------------------------------------------- #
# Public sync entrypoint (the GUI calls this in a worker thread)
# --------------------------------------------------------------------------- #

def analyze_presentation(
    slides: List[SlideContent],
    api_key: str,
    provider: str = "openai",
    model: str = "gpt-5.2",
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
) -> PresentationAnalysis:
    """Synchronous wrapper that drives the async LLM calls in order."""
    result = PresentationAnalysis()

    async def _run() -> PresentationAnalysis:
        for slide in slides:
            if progress_cb:
                progress_cb(slide.number, len(slides),
                            f"Analyzing slide {slide.number}/{len(slides)}: "
                            f"{slide.title or '(untitled)'}")
            ctx = _compact_running_context(result.slides)
            sa = await _analyze_one_slide(slide, ctx, api_key, provider, model)
            result.slides.append(sa)

        if progress_cb:
            progress_cb(len(slides), len(slides),
                        "Generating master summary & global glossary...")
        master_md, master_err = await _analyze_master(
            result.slides, api_key, provider, model
        )
        result.master_markdown = master_md
        result.master_error = master_err
        return result

    return asyncio.run(_run())
