<p align="center">
  <h1 align="center">📝 PPText</h1>
  <p align="center"><strong>Write PowerPoints like you write Markdown.</strong></p>
  <p align="center">
    <em>A Beamer-like tool that turns simple text files into polished <code>.pptx</code> presentations.</em>
  </p>
</p>

<p align="center">
  <a href="#installation">Installation</a> •
  <a href="#quick-start">Quick Start</a> •
  <a href="#syntax-reference">Syntax</a> •
  <a href="#templates">Templates</a> •
  <a href="#for-llms">For LLMs</a>
</p>

---

## Why PPText?

PowerPoint is great for presenting. **Terrible for writing.**

PPText lets you focus on *content* using a familiar Markdown-like syntax, then compiles it into a real `.pptx` file — with your own template if you want.

```
# My Awesome Talk           →  🖥️ Title slide
## A subtitle

# Key Points                →  🖥️ Content slide
- First point
- Second point **in bold**
  - Sub-point in *italic*

## Intermission              →  🖥️ Section header
```

**No GUI. No mouse. No drag-and-drop.** Just text in, slides out.

---

## Installation

```bash
git clone https://github.com/yourname/PPText.git
cd PPText
python -m venv .venv
.venv\Scripts\activate      # Windows
# source .venv/bin/activate  # macOS/Linux
pip install -e .
```

---

## Quick Start

**1.** Create a file `talk.pptxt`:

```markdown
---
title: Quarterly Review
author: Jane Doe
---

# Quarterly Review
## Q1 2026

# Highlights
- Revenue up **23%**
- Launched *3 new products*
- Team grew to `42` people
  - Engineering doubled

## Deep Dive

# Revenue Breakdown

| Region        | Revenue | Growth |
|---------------|---------|--------|
| Europe        | €2.1M   | +18%   |
| North America | $3.4M   | +27%   |
| Asia Pacific  | ¥890M   | +31%   |

# Next Steps
- Scale infrastructure
- Hire 10 more engineers
- Launch v2.0 in **July**

# Thank You!
```

**2.** Compile:

```bash
pptext talk.pptxt
```

**3.** Open `talk.pptx` 🎉

---

## Syntax Reference

### Front-matter (optional YAML header)

```yaml
---
title: My Presentation
author: Author Name
date: 2026-03-26
template: my_template.pptx   # optional: use your own PowerPoint template
---
```

### Slides

| Syntax | Result |
|---|---|
| `# Title` | New slide with title |
| `## Subtitle` | Subtitle (right after `#`) or section header (standalone) |
| `---` | Explicit slide break |

### Text formatting

| Syntax | Result |
|---|---|
| `**bold**` | **bold** |
| `*italic*` | *italic* |
| `***both***` | ***bold + italic*** |
| `` `code` `` | `monospace` (Consolas) |

### Bullet lists

```markdown
- Level 0
  - Level 1 (2 spaces)
    - Level 2 (4 spaces)
```

### Images

```markdown
![optional caption](path/to/image.png)
```

### Tables

```markdown
| Name  | Score |
|-------|-------|
| Alice | 95    |
| Bob   | 87    |
```

> **Tip:** Alignment doesn't matter — `|Alice|95|` works just as well.

### Code blocks

````markdown
```python
def hello():
    print("Hello, PPText!")
```
````

### Speaker notes

```markdown
# My Slide

Visible content here.

???
These notes are only visible in presenter mode.
Perfect for reminders and talking points.
```

---

## Templates

Use any `.pptx` file as a template. PPText automatically maps your content to the right layouts (title slide, section header, content, blank).

```bash
# List available layouts in a template
pptext --layouts -t my_company.pptx

# Compile with a template
pptext talk.pptxt -t my_company.pptx
```

You can also set the template directly in the front-matter:

```yaml
---
template: templates/my_company.pptx
---
```

---

## CLI Reference

```
pptext <file.pptxt>                        # → file.pptx
pptext <file.pptxt> -o output.pptx         # custom output name
pptext <file.pptxt> -t template.pptx       # use a template
pptext --layouts [-t template.pptx]        # list available layouts
pptext --version                           # show version
```

---

## For LLMs

PPText is **designed to be LLM-friendly**. The syntax is pure Markdown — something every language model already knows how to generate. This makes it trivial to build AI-powered slide generation:

```python
from pptext.parser import parse
from pptext.generator import generate

pptxt_source = """
# AI-Generated Slides
- Point one
- Point two
"""

doc = parse(pptxt_source)
generate(doc, "output.pptx")
```

No complex API, no XML manipulation, no binary formats. Just generate text → get slides.

---

## Example

A full example is available in [`examples/demo.pptxt`](examples/demo.pptxt):

```bash
pptext examples/demo.pptxt
```

---

## License

MIT

---

<p align="center">
  <sub>Stop dragging text boxes. Start writing slides.</sub>
</p>
