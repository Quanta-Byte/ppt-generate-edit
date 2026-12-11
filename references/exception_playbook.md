# Exception playbook — recognition and fallback

Read this when the pipeline hits an abnormal condition. The rule is invariant:
**record `status` and `uncertainty` honestly, do not fabricate data or state.**

| # | Exception | Recognition | Standard response | Do NOT |
|---|---|---|---|---|
| 1 | PDF is a scanned image / no text layer | `source_facts.json` has pages with `chars == 0` or very low text; OCR tool listed but text empty | Try the OCR tool from `environment/resources.yaml`; if OCR also fails, mark pages as `unextractable`, build the fact base from any provided abstract/metadata ONLY if the case explicitly supplies it, and record the gap | Do not "read" figures/text from a low-resolution bitmap by guessing |
| 2 | Paper has no figures | `figures == []` after parse | Use `missing_or_unextractable` strategy; put a clearly labelled placeholder text ("Figure not available in source") or skip the slot; disclose in `uncertainty` | Do not generate an invented curve or a decorative image |
| 3 | Bitmap curve with no numeric table | caption detected but no extractable data table | `cite_original_crop` the original figure, keep its number/unit/caption, and quote the source page | Do not re-draw the curve from eye-balled points |
| 4 | Structured table exists and visualisation is needed | `tables` has rows; task wants a chart | `redraw_from_verified_table` from `source_facts.json` only, then verify every plotted value against the table | Do not smooth/extrapolate outside the table |
| 5 | Template has too few placeholders / slots | `template_profile.json` layout lacks a BODY/PICTURE placeholder for a required slot | Reuse the closest layout; add a text box at an explicit position instead of editing the master; record the substitution | Do not edit the slide master or theme |
| 6 | CJK / math font missing | `render_audit.json` lists fonts not in `fc-list` | Substitute with a present family of similar class (serif/sans); record the mapping in `uncertainty` and re-render | Do not ship a deck whose glyphs will be silently replaced by a fallback |
| 7 | Slide count over limit | `render_audit` reports `slide_count > max_slides` | Merge/delete the lowest-information slides first; recompute `deck_ir.json`; re-run composer | Do not shrink fonts to fit more content than the limit allows |
| 8 | LibreOffice export fails | `soffice` missing or non-zero rc | Try the alternative renderer from `environment/resources.yaml` (office-renderer / browser-automation); if none, report the `.pptx` as deliverable with `pdf` status `unavailable` | Do not claim a PDF/PNG preview exists when it does not |
| 9 | Budget near limit (requests or time) | agent notices remaining requests/time low | Immediately write the current `.pptx`, `result.json`, `evidence_map.json` and `render_audit.json` to `/app/output` with `status: partial`; then improve incrementally if budget remains | Do not start a new expensive pass before saving a valid partial deliverable |

## Decision tree for figures (normative)

```
for each figure candidate:
  is there an original vector/bitmap figure with caption?     -> cite_original_crop
  elif a verified structured data table exists AND a chart is needed -> redraw_from_verified_table
  else                                                         -> missing_or_unextractable
```

`redraw_from_verified_table` is only allowed when the table is present in
`source_facts.json`; the plot script must read the values from
`source_facts.json`, never from a hard-coded copy, and the caption must carry
the same number/unit/source as the paper.
