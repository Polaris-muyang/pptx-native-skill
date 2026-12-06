# Editing Existing PowerPoint Decks

Set `SKILL_DIR` to the absolute path of the skill directory. Run the commands from the working directory holding your input files, and use a separate output path. PowerShell uses `$SKILL_DIR`; the commands below also work in Bash.

## Inspect

```bash
python "$SKILL_DIR/scripts/slide_text.py" "source.pptx"
python "$SKILL_DIR/scripts/thumbnail.py" "template.potx" "work/template-thumbs"
```

Read speaker notes and identify the target slide by its displayed position. A slide's filename can differ from its position in `ppt/presentation.xml`. Thumbnail labels show the slide part name and mark hidden slides. The renderer uses PowerPoint on Windows when available and can fall back to LibreOffice plus Poppler. Use `--backend powerpoint` to require PowerPoint or `--backend libreoffice` to choose the fallback directly.

## Make targeted changes

```bash
python "$SKILL_DIR/scripts/unpack.py" "source.pptx" "work/package"
# Edit the relevant XML and relationships under work/package.
python "$SKILL_DIR/scripts/repack.py" "work/package" "work/edited.pptx"
python "$SKILL_DIR/scripts/verify_deck.py" "work/edited.pptx" --original "source.pptx" --text-out "work/edited.md" --render-dir "work/preview"
```

- Keep the extension consistent with the package type. For template edits use `.potx` throughout. Unpack uses a new directory. Repack publishes a new file by default. Pass `--force` when replacing a previous output is intended.
- For copy edits, identify the shape by `p:cNvPr/@id` or name. Change the corresponding `a:t` nodes within the original `a:r` runs. Preserve character and paragraph styles (`a:rPr`, `a:pPr`, and `a:endParaRPr`) and use `xml:space="preserve"` when leading or trailing whitespace matters. Bullets belong in paragraph properties.
- Keep all existing namespaces and relationship IDs for surviving elements. For image replacement, update its relationship or assign a new media part when the old image is shared across slides.
- When removing a shape or group, check its child shape IDs and remove the corresponding animation effects, targets, build entries and trigger references. Preserve unrelated animation branches. If the whole slide no longer needs animation, removing its `p:timing` block is simpler.
- Use `add_slide.py` for duplication within an unpacked deck, with the original slide part filename. After structural deletion, `clean.py` can remove orphaned parts. Run verification after the final repack.

## Select, split or merge slides

```bash
python "$SKILL_DIR/scripts/split_merge.py" split "source.pptx" "work/selected.pptx" --slides "4,1-2"
python "$SKILL_DIR/scripts/split_merge.py" split "source.pptx" "work/single-slides" --each
python "$SKILL_DIR/scripts/split_merge.py" merge "work/combined.pptx" "first.pptx" "second.pptx"
python "$SKILL_DIR/scripts/verify_deck.py" "work/combined.pptx" --render-dir "work/combined-preview"
```

Slide numbers are 1-based and selection order becomes output order. Each source deck in a merge must use the same slide dimensions. The merge preserves slide-level parts including editable shapes, timing, charts and workbooks, media, layouts, slide masters, themes, hyperlinks and speaker notes. When several decks have different notes masters the result uses the first available notes master. The first deck supplies presentation-level settings such as embedded fonts and custom shows. Merge clears section boundaries. Out-of-order splits clear sections, and split removes normal hyperlinks to excluded slides. Verify Morph and any navigation after changing slide order.

## Choose verification checks

```bash
python "$SKILL_DIR/scripts/verify_deck.py" "work/edited.pptx" --strict --min-image-px 256
python "$SKILL_DIR/scripts/verify_deck.py" "work/edited.pptx" --render-dir "work/native" --backend powerpoint --com
```

- Structural validation always gates `verify_deck.py`. Add `--strict` to fail on editable-content findings. `--allow-no-editable-text` keeps intentionally blank and image-only slides advisory. `--min-image-px 0` disables the resolution threshold.
- Pass `--morph-manifest morph.json` to check intended pairs. The file contains 1-based triples, for example `[[1, 2, "ProductHero"]]`. Check the result in slide show when the transition's appearance matters.
- `--render-dir` produces slide images and a contact sheet. `--com` independently requires desktop PowerPoint to read animation sequences and transitions. The JSON result records the backend and any failures. Review references, text fit and visual appearance on the rendered slides.
