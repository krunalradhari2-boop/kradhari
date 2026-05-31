"""
PPT → RAG DOCX Converter — Tkinter GUI

Standalone desktop utility. Pick a .pptx, choose an output .docx, optionally
override the LLM API key & model, click Convert.

Run:
    python main.py
"""
from __future__ import annotations

import os
import sys
import json
import threading
import traceback
from pathlib import Path
from tkinter import (
    Tk, StringVar, BooleanVar, END, DISABLED, NORMAL,
    filedialog, messagebox, ttk, Text, scrolledtext, W, E, N, S
)

# Local imports
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from extractor import extract_slides  # noqa: E402
from analyzer import analyze_presentation  # noqa: E402
from generator import build_docx  # noqa: E402


# ---------- Config persistence ---------- #
CONFIG_DIR = Path.home() / ".ppt_to_rag"
CONFIG_PATH = CONFIG_DIR / "config.json"
DEFAULT_EMERGENT_KEY = "sk-emergent-f62AeEfF2617e3e3e7"

# Available model choices presented in the GUI
MODELS = [
    ("openai", "gpt-5.2"),
    ("openai", "gpt-5.4"),
    ("openai", "gpt-5.4-mini"),
    ("openai", "gpt-4o"),
    ("openai", "gpt-4o-mini"),
    ("anthropic", "claude-sonnet-4-6"),
    ("gemini",   "gemini-3.1-pro-preview"),
    ("gemini",   "gemini-3-flash-preview"),
]


def load_config() -> dict:
    if CONFIG_PATH.exists():
        try:
            return json.loads(CONFIG_PATH.read_text())
        except Exception:
            return {}
    return {}


def save_config(cfg: dict) -> None:
    try:
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        CONFIG_PATH.write_text(json.dumps(cfg, indent=2))
    except Exception:
        pass


# --------------------------------------------------------------------------- #
# GUI
# --------------------------------------------------------------------------- #

class App:
    def __init__(self, root: Tk) -> None:
        self.root = root
        root.title("PPT → RAG DOCX Converter")
        root.geometry("780x620")
        root.minsize(720, 560)

        self.cfg = load_config()
        self.worker: threading.Thread | None = None

        # State vars
        self.input_var = StringVar(value="")
        self.output_var = StringVar(value="")
        self.use_emergent_var = BooleanVar(
            value=self.cfg.get("use_emergent", True)
        )
        self.api_key_var = StringVar(
            value=self.cfg.get("custom_api_key", "")
        )
        saved_provider = self.cfg.get("provider", "openai")
        saved_model = self.cfg.get("model", "gpt-5.2")
        self.model_combo_var = StringVar(value=f"{saved_provider} / {saved_model}")

        self._build_ui()
        self._apply_emergent_toggle()

    # ---------- UI ---------- #
    def _build_ui(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        pad = {"padx": 10, "pady": 6}

        title = ttk.Label(
            self.root,
            text="PPT → RAG DOCX Converter",
            font=("Calibri", 18, "bold"),
        )
        title.grid(row=0, column=0, columnspan=3, sticky=W, **pad)

        subtitle = ttk.Label(
            self.root,
            text="Analyze a PowerPoint slide-by-slide and export a "
                 "RAG-optimized Word document.",
            foreground="#555555",
        )
        subtitle.grid(row=1, column=0, columnspan=3, sticky=W, padx=10)

        # --- File selection ---
        ttk.Label(self.root, text="Input .pptx:").grid(
            row=2, column=0, sticky=W, **pad)
        in_entry = ttk.Entry(self.root, textvariable=self.input_var)
        in_entry.grid(row=2, column=1, sticky=W + E, **pad)
        ttk.Button(self.root, text="Browse…",
                   command=self._pick_input).grid(row=2, column=2, **pad)

        ttk.Label(self.root, text="Output .docx:").grid(
            row=3, column=0, sticky=W, **pad)
        out_entry = ttk.Entry(self.root, textvariable=self.output_var)
        out_entry.grid(row=3, column=1, sticky=W + E, **pad)
        ttk.Button(self.root, text="Save as…",
                   command=self._pick_output).grid(row=3, column=2, **pad)

        # --- LLM settings ---
        llm_frame = ttk.LabelFrame(self.root, text="LLM settings")
        llm_frame.grid(row=4, column=0, columnspan=3,
                       sticky=W + E, padx=10, pady=10)
        llm_frame.columnconfigure(1, weight=1)

        ttk.Checkbutton(
            llm_frame,
            text="Use Emergent Universal LLM Key (default)",
            variable=self.use_emergent_var,
            command=self._apply_emergent_toggle,
        ).grid(row=0, column=0, columnspan=3, sticky=W, padx=8, pady=6)

        ttk.Label(llm_frame, text="Custom API key:").grid(
            row=1, column=0, sticky=W, padx=8, pady=4)
        self.api_entry = ttk.Entry(
            llm_frame, textvariable=self.api_key_var, show="*")
        self.api_entry.grid(row=1, column=1, sticky=W + E, padx=8, pady=4)
        self.show_key_btn = ttk.Button(
            llm_frame, text="Show", width=6, command=self._toggle_show_key
        )
        self.show_key_btn.grid(row=1, column=2, padx=8, pady=4)

        ttk.Label(llm_frame, text="Model:").grid(
            row=2, column=0, sticky=W, padx=8, pady=4)
        self.model_combo = ttk.Combobox(
            llm_frame,
            textvariable=self.model_combo_var,
            state="readonly",
            values=[f"{p} / {m}" for p, m in MODELS],
        )
        self.model_combo.grid(row=2, column=1, columnspan=2,
                              sticky=W + E, padx=8, pady=4)

        hint = ttk.Label(
            llm_frame,
            text="When using your own key, it must match the chosen provider "
                 "(OpenAI / Anthropic / Gemini).",
            foreground="#777777",
        )
        hint.grid(row=3, column=0, columnspan=3, sticky=W, padx=8, pady=(0, 8))

        # --- Action row ---
        self.convert_btn = ttk.Button(
            self.root, text="Convert to DOCX", command=self._start_conversion
        )
        self.convert_btn.grid(row=5, column=0, sticky=W, padx=10, pady=6)

        self.open_btn = ttk.Button(
            self.root, text="Open Output Folder",
            command=self._open_output_folder, state=DISABLED,
        )
        self.open_btn.grid(row=5, column=1, sticky=W, padx=10, pady=6)

        # --- Progress ---
        self.progress = ttk.Progressbar(
            self.root, mode="determinate", maximum=100, value=0
        )
        self.progress.grid(row=6, column=0, columnspan=3,
                           sticky=W + E, padx=10, pady=(4, 0))
        self.status_var = StringVar(value="Ready.")
        ttk.Label(self.root, textvariable=self.status_var,
                  foreground="#333333").grid(
            row=7, column=0, columnspan=3, sticky=W, padx=10
        )

        # --- Log ---
        log_frame = ttk.LabelFrame(self.root, text="Log")
        log_frame.grid(row=8, column=0, columnspan=3,
                       sticky=W + E + N + S, padx=10, pady=10)
        self.log = scrolledtext.ScrolledText(
            log_frame, height=12, wrap="word", state=DISABLED,
            font=("Consolas", 9),
        )
        self.log.pack(fill="both", expand=True, padx=4, pady=4)

        # Grid weights
        self.root.columnconfigure(1, weight=1)
        self.root.rowconfigure(8, weight=1)

    # ---------- UI helpers ---------- #
    def _toggle_show_key(self) -> None:
        if self.api_entry.cget("show") == "":
            self.api_entry.config(show="*")
            self.show_key_btn.config(text="Show")
        else:
            self.api_entry.config(show="")
            self.show_key_btn.config(text="Hide")

    def _apply_emergent_toggle(self) -> None:
        if self.use_emergent_var.get():
            self.api_entry.state(["disabled"])
        else:
            self.api_entry.state(["!disabled"])

    def _pick_input(self) -> None:
        path = filedialog.askopenfilename(
            title="Select a PowerPoint file",
            filetypes=[("PowerPoint files", "*.pptx"), ("All files", "*.*")],
        )
        if path:
            self.input_var.set(path)
            # Suggest output path
            if not self.output_var.get():
                out = str(Path(path).with_suffix("")) + "_RAG.docx"
                self.output_var.set(out)

    def _pick_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Save DOCX as",
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
        )
        if path:
            self.output_var.set(path)

    def _open_output_folder(self) -> None:
        out = self.output_var.get()
        if not out:
            return
        folder = os.path.dirname(out) or "."
        try:
            if sys.platform.startswith("win"):
                os.startfile(folder)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                os.system(f'open "{folder}"')
            else:
                os.system(f'xdg-open "{folder}"')
        except Exception as e:
            self._log(f"Could not open folder: {e}")

    def _log(self, msg: str) -> None:
        self.log.configure(state=NORMAL)
        self.log.insert(END, msg + "\n")
        self.log.see(END)
        self.log.configure(state=DISABLED)

    # ---------- Conversion driver ---------- #
    def _start_conversion(self) -> None:
        in_path = self.input_var.get().strip()
        out_path = self.output_var.get().strip()
        if not in_path or not os.path.isfile(in_path):
            messagebox.showerror("Missing input",
                                 "Please choose a valid .pptx input file.")
            return
        if not out_path:
            messagebox.showerror("Missing output",
                                 "Please choose an output .docx path.")
            return
        if not out_path.lower().endswith(".docx"):
            out_path += ".docx"
            self.output_var.set(out_path)

        use_emergent = self.use_emergent_var.get()
        api_key = (
            DEFAULT_EMERGENT_KEY if use_emergent
            else self.api_key_var.get().strip()
        )
        if not api_key:
            messagebox.showerror(
                "Missing API key",
                "Provide a custom API key or enable the Emergent Universal LLM Key.",
            )
            return

        try:
            provider, model = self.model_combo_var.get().split(" / ")
        except ValueError:
            provider, model = "openai", "gpt-5.2"

        # Persist non-secret prefs
        cfg = {
            "use_emergent": use_emergent,
            "provider": provider,
            "model": model,
        }
        if not use_emergent:
            cfg["custom_api_key"] = self.api_key_var.get().strip()
        save_config(cfg)

        # Disable UI while working
        self.convert_btn.config(state=DISABLED)
        self.open_btn.config(state=DISABLED)
        self.progress.config(value=0)
        self.log.configure(state=NORMAL)
        self.log.delete("1.0", END)
        self.log.configure(state=DISABLED)
        self.status_var.set("Starting…")

        self.worker = threading.Thread(
            target=self._run_pipeline,
            args=(in_path, out_path, api_key, provider, model),
            daemon=True,
        )
        self.worker.start()

    def _run_pipeline(
        self,
        in_path: str,
        out_path: str,
        api_key: str,
        provider: str,
        model: str,
    ) -> None:
        try:
            self._ui(lambda: self.status_var.set("Extracting slides…"))
            self._log(f"[1/3] Reading {os.path.basename(in_path)}")
            slides = extract_slides(in_path)
            if not slides:
                raise RuntimeError("No slides found in the presentation.")
            total = len(slides)
            self._log(f"      Found {total} slide(s).")
            for s in slides:
                self._log(
                    f"      - Slide {s.number}: '{s.title or '(untitled)'}' "
                    f"(text={len(s.text)} chars, tables={len(s.tables)}, "
                    f"charts={len(s.charts)}, images={len(s.images)})"
                )

            self._ui(lambda: self.progress.config(maximum=total + 1, value=0))
            self._log(f"[2/3] Analyzing with {provider}/{model} "
                      f"(this may take a while)…")

            def progress_cb(current: int, total_: int, msg: str) -> None:
                self._log(f"      {msg}")
                self._ui(lambda: self.progress.config(value=current))
                self._ui(lambda: self.status_var.set(msg))

            analysis = analyze_presentation(
                slides=slides,
                api_key=api_key,
                provider=provider,
                model=model,
                progress_cb=progress_cb,
            )
            errs = [s for s in analysis.slides if s.error]
            if errs:
                self._log(f"      {len(errs)} slide(s) had LLM errors "
                          f"(fallback content used).")

            self._ui(lambda: self.status_var.set("Building DOCX…"))
            self._log(f"[3/3] Writing {out_path}")
            build_docx(
                analysis=analysis,
                source_pptx_path=in_path,
                output_path=out_path,
                model_label=f"{provider}/{model}",
            )
            self._log("Done.")
            self._ui(lambda: self.progress.config(value=self.progress["maximum"]))
            self._ui(lambda: self.status_var.set(f"Saved: {out_path}"))
            self._ui(lambda: self.open_btn.config(state=NORMAL))
            self._ui(lambda: messagebox.showinfo(
                "Conversion complete",
                f"RAG document saved to:\n{out_path}"
            ))
        except Exception as e:
            err_msg = str(e)
            tb = traceback.format_exc()
            self._log("ERROR: " + err_msg)
            self._log(tb)
            self._ui(lambda m=err_msg: self.status_var.set(f"Failed: {m}"))
            self._ui(lambda m=err_msg: messagebox.showerror(
                "Conversion failed", m
            ))
        finally:
            self._ui(lambda: self.convert_btn.config(state=NORMAL))

    # ---------- Thread-safe UI helpers ---------- #
    def _ui(self, fn) -> None:
        self.root.after(0, fn)


def main() -> None:
    root = Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
