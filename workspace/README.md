# PPT Remap Workspace

Place your files here, then ask Cursor to run `remap_to_template`.

## Folder structure

```
workspace/
├── input/
│   ├── old/              ← Put your OLD presentations here (.pptx)
│   └── templates/        ← Put your NEW templates here (.potx / .pptx)
├── output/               ← Remapped files are saved here
└── .remap_assets/        ← Temporary images during remap (auto-created)
```

## Quick start

1. Copy your old deck to `input/old/`, e.g. `input/old/my-talk.pptx`
2. Copy your template to `input/templates/`, e.g. `input/templates/corporate.potx`
3. In Cursor, say:

> Use remap_to_template:
> - old_pptx: workspace/input/old/my-talk.pptx
> - template_pptx: workspace/input/templates/corporate.potx
> - output_pptx: workspace/output/my-talk-remapped.pptx
> - open_in_powerpoint: true

## Optional: manual layout overrides

If a slide picks the wrong layout, pass `layout_mapping` as JSON:

```json
{"1": "Title Slide", "5": "Two Content", "8": "Title and Content"}
```

Use `analyze_template` first to see exact layout names in your template.

## What gets migrated

| Content | Supported |
|---------|-----------|
| Title text | Yes |
| Body / bullet text | Yes |
| Speaker notes | Yes |
| Images | Best-effort (when template has picture placeholders) |
| Charts / SmartArt / animations | No — review manually in PowerPoint |

## Tips

- Close the old file in PowerPoint before remapping (avoids file locks).
- Always review `output/` in PowerPoint after remapping.
- Keep originals in `input/old/` — output never overwrites input.
