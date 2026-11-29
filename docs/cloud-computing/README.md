# VARI Sahayak — Cloud Computing course deliverables

| File | What it is |
|---|---|
| `VARI-Sahayak-IEEE-Paper.docx` / `.pdf` | IEEE-format paper (two-column, 6 pages) |
| `VARI-Sahayak-Cloud-Presentation.pptx` / `.pdf` | 12-slide deck with speaker notes |
| `VARI-Sahayak-Presentation-Guide-and-Script.docx` / `.pdf` | Who presents what, full script, demo plan, viva Q&A |

Team: Tanmay Pramod Chaudhari, Rohan Gangaram Kokatare, Pavan Sanjay Mundhe, Siddhant Santosh Gaikwad.
Guide: Prof. Sayali Kulkarni Belhe, Dept. of CSE (AI & ML), VIT Pune.

## Rebuilding

The generators in `build-tools/` need Python with `python-docx` and `matplotlib`, and Node with
`pptxgenjs@3.12.0`. Unit-test counts are read from `app/build/test-results/testDebugUnitTest`, so run
`gradlew.bat :app:testDebugUnitTest` first. Paths at the top of each script point at the original
working folders and may need adjusting.

```bash
python build_ieee.py      # paper
python slide_figures.py   # figures used by the deck
node build_deck.js        # deck
python build_guide.py     # presentation guide
```

Latency figures in the paper were measured against the live Supabase project and LiveKit Cloud on
29 Nov 2026 from Pune (12 requests per endpoint).
