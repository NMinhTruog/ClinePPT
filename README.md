# ClinePPT

Convert a technical Markdown document into a polished PowerPoint deck with Python.

## Usage

```powershell
python -m pip install -r requirements.txt
python md_to_ppt.py SCG.md -o SCG_ai_theme.pptx --theme ai-pastel
```

The default mode generates a multi-slide deck. A one-slide poster mode is also available:

```powershell
python md_to_ppt.py SCG.md -o SCG-poster.pptx --mode poster
```

Available themes:

- `ai-pastel`: light AI/corporate style with soft gradients, dotted tech texture, and airy cards.
- `technical`: compact technical style.

Mermaid diagrams are rendered with `mmdc` when available. If `mmdc` is not installed globally, the script falls back to:

```powershell
npx -y @mermaid-js/mermaid-cli
```
