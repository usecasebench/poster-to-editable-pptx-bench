# Poster to Editable PPTX Benchmark (Kochi Craft Lab)

![Slide 2 comparison across 5 free AI slide tools](images/slide-02-comparison.jpg)

A reproducible single-run benchmark testing whether free-tier AI presentation tools can split one dense **3×2 bilingual poster** (English + Malayalam, 6 numbered panels, 35 text checkpoints) into **6 separate portrait 9:16 editable PowerPoint slides** — without flattening text into images or cropping pieces of the input poster.

Full interactive report (side-by-side viewer for all 6 slides, judge notes, and direct `.pptx` downloads):
- English: https://usecasebench.com/benchmarks/poster-to-editable-pptx/
- 简体中文: https://usecasebench.com/zh/benchmarks/poster-to-editable-pptx/
- 日本語: https://usecasebench.com/ja/benchmarks/poster-to-editable-pptx/
- 한국어: https://usecasebench.com/ko/benchmarks/poster-to-editable-pptx/
- Español: https://usecasebench.com/es/benchmarks/poster-to-editable-pptx/

## Scoreboard (Tested 2026-12-19, Scored 2026-12-26)

Every tool ran once on its free tier with the exact same image (`data/input-collage-kochi-craft-lab.png`) and the same 193-word prompt (`data/prompt.txt`), with zero manual edits afterward.

| Tool (Free Tier) | Looks (/50) | Editable (/20) | Text (/10) | Portrait (/10) | Download (/10) | Total (/100) | Time | Free Credits |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | :--- |
| **Gamma 5** | 34 | 17 | 9 | 10 | 9 | **79** | 2m 20s | 247 / 400 (62%) |
| **Manus 2.0** (Lite) | 25 | 19 | 9 | 10 | 10 | **73** | 14m 00s | 197 / 1300 (15%) |
| **NotebookLM** | 46 | 0 | 9 | 5 | 7 | **67** | 2m 35s | Not shown |
| **Canva Cora** (Alpha) | 21 | 12 | 9 | 10 | 10 | **62** | 1m 35s | Not shown |
| **Genspark** (AI Slides) | 15 | 6 | 6 | 10 | 0 | **37** | 5m 00s | Free export blocked |

## What `inspect_pptx_forensics.py` Found Inside the Raw `.pptx` XML

Opening the downloaded `.pptx` files as ZIP archives shows four completely different rendering architectures behind the slides:

| Output File | Size | Orientation (W/H) | `ppt/media/` Files | Text Boxes | Tables | Pictures | Image-Filled Shapes (`<a:fillRect>` Crops) | Vector Shapes | XML Text Recall (35 items) |
| :--- | ---: | :--- | ---: | ---: | ---: | ---: | ---: | ---: | :--- |
| [`gamma-5-output.pptx`](https://usecasebench.com/artifacts/poster-to-editable-pptx/gamma-5-output.pptx) | 4.89 MB | Portrait (`0.563`) | 7 (6 art + 1 badge) | 44 | 2 | 6 | 0 (0) | 29 | 34/35 (29/29 EN, 5/6 ML) |
| [`manus-2-lite-output.pptx`](https://usecasebench.com/artifacts/poster-to-editable-pptx/manus-2-lite-output.pptx) | 94.2 KB | Portrait (`0.562`) | 0 | 50 | 1 | 0 | 0 (0) | 295 | 34/35 (29/29 EN, 5/6 ML) |
| [`notebooklm-output.pptx`](https://usecasebench.com/artifacts/poster-to-editable-pptx/notebooklm-output.pptx) | 10.18 MB | Landscape (`1.778`) | 6 full-slide PNGs | 0 | 0 | 6 | 0 (0) | 0 | 0/35 (all text rasterized) |
| [`canva-cora-output.pptx`](https://usecasebench.com/artifacts/poster-to-editable-pptx/canva-cora-output.pptx) | 4.58 MB | Portrait (`0.562`) | 1 (4.5 MB input copy) | 45 | 1 | 0 | 6 (6 negative crops) | 26 | 31/35 (26/29 EN, 5/6 ML) |

*(Genspark's free tier blocks `.pptx` download behind an upgrade prompt, so no file was produced.)*

A few findings only show up once you inspect the OOXML directly:
- **Canva Cora** saved a single `1536×1536` PNG (`ppt/media/image1.png`, 4.5 MB) and referenced that exact image across all 6 slides with negative `<a:fillRect>` stretch offsets (for example `l="-111765" t="-16923" r="-111764" b="-306153"` on Slide 2) to crop windows out of the original poster. Three English labels (`DEC 21–22`, `Wheel Throwing`, `OPEN LAWN`) exist only inside those cropped bitmaps, not as editable text.
- **Manus 2.0** embedded zero images (`ppt/media/` is empty) and assembled all 6 illustrations from 295 native PowerPoint shapes, producing a 94.2 KB deck where every object is editable but the art drops to flat geometry.
- **NotebookLM** produced the closest visual match to the collage (46/50 on looks), yet every slide is a single `16:9` full-bleed PNG with zero text boxes.
- **Gamma 5** generated 6 new JPEG illustrations (`663–992 KB` each) alongside 44 editable text boxes and 2 native tables, plus a removable `12.8 KB` corner badge (`ppt/media/image-1002-1.png`).

## Repository Layout

```text
.
├── data/
│   ├── input-collage-kochi-craft-lab.png   # 1536x1536 original synthetic 3x2 poster (4.7 MB)
│   ├── prompt.txt                          # Exact 193-word prompt sent to all 5 tools
│   ├── checkpoints-35.json                 # 35 ground-truth strings (29 EN + 6 Malayalam)
│   └── run-log.json                        # Full timing, credits, scores, and blind judge notes
├── images/
│   ├── slide-02-comparison.jpg             # Side-by-side Slide 2 visual strip
│   └── poster-to-gamma-overview.jpg        # Input poster vs Gamma 5 6-slide output
├── results/
│   ├── gamma-5-output.forensics.json       # Deterministic OOXML output for Gamma 5
│   ├── manus-2-lite-output.forensics.json  # Deterministic OOXML output for Manus 2.0
│   ├── notebooklm-output.forensics.json    # Deterministic OOXML output for NotebookLM
│   └── canva-cora-output.forensics.json    # Deterministic OOXML output for Canva Cora
└── scripts/
    ├── inspect_pptx_forensics.py           # Zero-LLM OOXML & text recall evaluator
    └── download_outputs.sh                 # Downloads the 4 .pptx outputs and runs forensics
```

## Reproduce Locally

```bash
pip install -r requirements.txt

# Fetch the 4 original .pptx outputs from usecasebench.com and run forensics
bash scripts/download_outputs.sh

# Or evaluate any new .pptx deck generated from data/input-collage-kochi-craft-lab.png + data/prompt.txt
python3 scripts/inspect_pptx_forensics.py path/to/your-deck.pptx data/checkpoints-35.json out.forensics.json
```

## Known Limitations & Disclosures

- **Rubric revisions**: The scoring weights were revised three times after inspecting the outputs; the current rubric (Looks 50 / Editable 20 / Text 10 / Portrait 10 / Download 10) was finalized on December 26, 2026. Under Version 1 weights, Manus 2.0 led (95 vs Gamma 5's 91). All four weight tables are preserved in `data/run-log.json`.
- **AI blind judging**: The 50-point Looks score comes from three separate Claude sub-agents shown rendered slides in shuffled order with tool names and corner watermarks masked. Same-vendor models agree tightly; inspect the raw images and `.pptx` files yourself before relying on the visual score.
- **Single free-tier run**: Each tool ran once on December 19, 2026. Outputs are non-deterministic and tool versions change quickly.
- **Genspark extra step**: Before generating, Genspark prompted for a visual style choice; we selected its recommended `Mix` option.

## License

Code, scripts, JSON records, and the synthetic Kochi Craft Lab test poster are released under the [MIT License](LICENSE). Third-party `.pptx` outputs hosted on `usecasebench.com` are provided solely as benchmark evidence for verification.
