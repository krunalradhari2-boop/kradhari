# PPT → RAG DOCX Converter

A **standalone Python desktop utility** that turns any PowerPoint (`.pptx`) into a
**RAG-optimized Word document** (`.docx`) for ingestion into vector databases and
LLM retrieval pipelines.

It uses an OpenAI vision-capable model (default: **GPT-5.2**) to analyze each
slide — including its embedded images, charts, tables, and speaker notes — and
produces a structured Markdown-style DOCX with the exact sections required by
your RAG prompt template:

- Per-slide: Executive Summary · Detailed Knowledge Extract · Visual Analysis · Key Facts · Entities · Topics · Retrieval Chunk · Metadata
- Presentation-level: Overall Executive Summary · Key Themes · Key Decisions · Risks · Recommendations
- Global Glossary (Acronyms, Applications, Systems, Technologies, Business Terms)
- Master Knowledge Summary

---

## 1. Install

```bash
cd ppt_to_rag
pip install -r requirements.txt

# The emergentintegrations package lives on Emergent's index:
pip install emergentintegrations \
    --extra-index-url https://d33sy5i8bnduwe.cloudfront.net/simple/
```

> Python ≥ 3.10 recommended. Tkinter ships with the standard Python installer
> on Windows/macOS. On Debian/Ubuntu install it with `sudo apt install python3-tk`.

## 2. Run

```bash
python main.py
```

A window opens:

1. **Input .pptx** — pick your PowerPoint file.
2. **Output .docx** — pick where to save the result.
3. **LLM settings**
   - ✅ *Use Emergent Universal LLM Key* (default) — no setup required, uses your
     Emergent credits.
   - ❌ Uncheck it to paste **your own** OpenAI / Anthropic / Gemini API key.
4. **Model** — defaults to `openai / gpt-5.2`. You can switch to GPT-5.4,
   GPT-4o, Claude Sonnet 4.6, or Gemini 3.x.
5. Click **Convert to DOCX**. Progress + a slide-by-slide log are shown live.

Your preferences (provider, model, custom key, toggle state) are saved to
`~/.ppt_to_rag/config.json` so you don't have to re-enter them.

## 3. How it works

```
.pptx  ──►  extractor.py    extracts text, tables, charts, speaker notes,
                             and base64-encoded images (PNG/JPEG only, ≤1600px)
        ──►  analyzer.py    runs slide-by-slide vision analysis through
                             emergentintegrations.LlmChat, then generates a
                             final master summary + glossary
        ──►  generator.py   renders the structured Markdown into a styled .docx
        ──►  output.docx
```

- **Visual content is described, never just labeled.** Charts, dashboards,
  diagrams, screenshots, mockups — all are interpreted with their numbers and
  relationships preserved.
- **Each slide section is self-contained**, with an explicit *Retrieval Chunk*
  paragraph designed for vector search.
- **Cross-slide context** is forwarded so later slides can expand references
  rather than say "the migration continues."

## 4. Switching from the Emergent key to your own

In the GUI, uncheck *Use Emergent Universal LLM Key*, paste your provider's key
(starts with `sk-…` for OpenAI, `sk-ant-…` for Anthropic, etc.), and choose a
matching model. The key is stored locally in `~/.ppt_to_rag/config.json`.

## 5. File layout

```
ppt_to_rag/
├── main.py           # Tkinter GUI
├── extractor.py      # python-pptx based slide content extraction
├── analyzer.py       # emergentintegrations + GPT-5.2 vision pipeline
├── generator.py      # python-docx renderer
├── requirements.txt
└── README.md
```
