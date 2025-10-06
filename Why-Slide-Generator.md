As analysts and data scientists, we live in notebooks and scripts. But our stakeholders live in presentations. Every week we need to translate tables, charts and insights into polished slides for decision makers. Existing tools make that hand‑off painful:

* **Screenshots, not slides:** Many Markdown‑to‑PPTX tools flatten your content into images. That looks okay on day one, but it’s useless when you need to edit a number, apply a theme, or highlight an outlier. You end up retyping tables and rebuilding slides by hand.
* **Unpredictable layouts:** Other converters promise editable PowerPoint files but guess at sizes and positions. Large tables spill onto new slides, captions drift down the page, and charts are resized arbitrarily. You still need to open PowerPoint and fix each slide.
* **Low‑level APIs:** Libraries like `python‑pptx` give you total control – and total responsibility. You’re writing layout math, tweaking coordinates, and managing fonts just to get a simple slide. The code is brittle and time‑consuming; each report becomes a mini engineering project.

I built Slide Generator to eliminate these headaches. It lets you write your deck in plain Markdown or Jinja templates, referencing figures and DataFrames directly. Slide Generator measures your content in a browser, applies your theme, and emits fully editable PowerPoint/Google Slides that look exactly like your preview. No manual positioning, no copy‑pasting, no styling inconsistencies – just native slides that reflect your analysis and are easy to iterate on.

## What It Does

Slide Generator bridges the gap between content and presentation. 

You write simple, readable Markdown with a few extras —
- `#` , `##`, `###` for headings
- `~~strikethrough~~` for ~~strikethrough~~
- `**bold**` for **bold**, `*italic*` for *italic*
- `:::columns` to lay out multiple columns on one slide
- ...

and Slide Generator produces native PowerPoint and Google Slides.

Under the hood it determines the right size and position for each element and recreates them as native slide objects. The result is a **business‑ready deck** that respects your intent and stays easy to edit.

- **Predictable layout**: Multi‑column slides with proper spacing and alignment. Headings stay with their content; tables and figures fit neatly on the slide.
- **Styled text and native tables**: Markdown formatting (bold, italic, highlights, call‑outs) becomes true PPTX text. Tables remain editable with per‑cell styling (colors, number formats) rather than flattened images.
- **Scaled figures that respect space**: Charts and images scale automatically to the available width/height, preserving aspect ratios and avoiding overlaps.
- **Notebook‑friendly workflow**: From a Jupyter notebook, preview each slide inline and iterate on your content before exporting — no copy‑paste, no manual re‑styling. This makes it easy to automate standardized reporting decks.

## Who It’s For
- Data scientists and analysts who routinely turn notebooks into presentations and want automation without sacrificing control
- Consultants and researchers producing repetitive client slides who want to streamline their workflow
- ML platform builders and reporting engineers embedding analytics outputs into polished decks (including AI agents that author decks)
- Anyone who wants both control and automation when generating professional slide decks directly from analysis
  
## Writing Slides (One Consistent Example)

We’ll use one consistent example throughout: an analyst‑clear “Q2 Highlights” slide with a title, one line of context, a segment share chart, a small segment table, and a short caption — all on the same slide.

### 1) From a Markdown file

If you already have the figure and components ready, you can use this Markdown to define what lives on the slide:

```markdown
# Q2 Highlights
:::columns
:::column
![Caption: Share increased across segments; follow‑up in appendix.|0.75x](assets/chart_pie.png)
:::
:::column
| Segment | % |
|---------|---|
| Complete | 55 |
| In‑Progress | 35 |
| Blocked | 10 |
:::
:::

```

What you wrote here:
- Regular Markdown for headings, text, and tables
- An image with simple sizing (relative to available width/height)
- Columns to keep related content side‑by‑side

### 2) From notebooks (you rarely write Markdown by hand)

The manual notebook→PPT workflow is slow: save figures, export CSVs, paste into slides, re‑style, then tweak page by page. With Slide Generator you reference chart functions and DataFrames you already have — and see the slide preview immediately.

Assume `create_share_chart()` (returns a chart) and `segments` (a DataFrame) are defined in earlier cells. The slide content is simply:
```jinja2
{% figure "create_share_chart" width=0.75 caption="Share increased across segments; follow‑up in appendix" %}
{% table "segments" %}
```

When you’re happy with the preview, export the deck with one command. You can also sort tables, highlight cells/columns based on rules, and format numbers with filters (`| pct`, `| money`) — all declaratively.

Notebook example (minimal)
```python
import pandas as pd
import matplotlib.pyplot as plt
from slide_generator.notebook import SlideNotebook

def create_sales_chart():
    q = ['Q1','Q2','Q3','Q4']; sales=[85,92,78,95]; target=[80,85,85,90]
    fig, ax = plt.subplots(figsize=(8,5))
    ax.plot(q, sales, 'o-', label='Sales'); ax.plot(q, target, 's--', label='Target'); ax.legend()
    return fig

regional = pd.DataFrame({
    'Region':['North','South','East','West'],
    'Revenue':[1_200_000,950_000,1_100_000,800_000],
    'Growth':[0.125,0.083,0.152,0.067]  # decimals
})

nb = SlideNotebook(output_dir='output', theme='default')
nb.new_slide("""
# Quarterly Performance

{% figure "create_sales_chart" width=0.8 caption="Quarterly sales vs targets" %}

{% table "regional" 
   order_by="Revenue" desc=true
   style={ 'columns': { 'Growth': ['percent','blue'] } }
%}

Revenue growth overall: {{ 0.152 | pct }}  
Top region revenue: {{ 1_200_000 | money }}
""")
nb.save_sync('output/notebook_quarterly.pptx')
```

What this does
- Renders your chart function at 80% width with a caption
- Sorts the table by Revenue; formats the Growth column as percentages in blue
- Uses `| pct` and `| money` filters for quick number formatting in text

The JINJA-like syntax (`{{ 0.152 | pct }}` and `style={ 'columns': { 'Growth': ['percent','blue'] } }`) saves you from writing a few lines of code just to format a column or some number to your desired format, and you are also spared from 'polluting' your perfect dataframe with extra columns that exist only for styled display texts. 

## How this differs from common tools

Many common slide tools fall short when you need editable PPTX slides with layouts that fit your needs:
- Image‑based PPTX exporters render each slide as a picture.  You can’t edit text, adjust column widths, or highlight a cell; you end up recreating tables and charts by hand.
- Template‑driven converters (like `Pandoc`→PPTX) apply a style but guess at placement; large tables spill onto the next slide, captions drift and figure sizes become unpredictable.
- Low‑level libraries like `python‑pptx` give full control but require manual “layout math”: dozens of lines of code to position and style each element, with little reusability.
- Markdown slide frameworks (`Reveal.js`, `Marp`, `Slidev`) target HTML or PDF. Their PPTX export is image‑based or lacks control over native PowerPoint features.

### Comparison at a glance

| Capability | Slide Generator | Pandoc → PPTX | Marp / Slidev | python‑pptx | LibreOffice UNO |
|---|---|---|---|---|---|
| Output type | Native PPTX / Google Slides | Native PPTX | PPTX with slide images (not editable text) | Native PPTX | Native PPTX |
| Layout control | Measured; predictable | Style template (“reference PPTX”) maps text/headers; limited placement | Fixed images; no element control | All manual | All manual |
| Mixed content (charts + tables) | Reliable side‑by‑side | Often stacked or misplaced | As images only | Manual code | Manual code |
| Image size/position | Precise by column/slide | Limited; auto placement | Fixed images | Manual code | Manual code |
| Table column widths | Fit content (measured) | Auto‑guessed | N/A (images) | Manual code | Manual code |
| Theme control | One CSS drives the whole deck | Reference PPTX for styles; layout best effort | Theme files (images) | Manual code | Manual code |
| Notebook → slides | Built‑in helpers for charts/tables | Possible via wrappers/scripts | Possible via wrappers/scripts | Manual code | Manual code |
| Google Slides | Direct API | Export → Import | Export → Import | Manual API | Manual API |

Terms explained
- “Reference PPTX”: a PowerPoint file Pandoc uses to style text/headings. It sets look‑and‑feel but offers little control over element placement.
- “Wrappers/scripts”: extra glue you write to connect notebooks to slide generation (e.g., saving charts to files, invoking converters, post‑processing tables/images).

### Why Pandoc’s “reference PPTX” isn’t enough for analysts

Pandoc is excellent for styling text via a reference PowerPoint file (“reference PPTX”). It sets fonts/colors/headings — but offers little control over where elements land on a slide.

As a result, tables often have awkward column widths, elements can stack or misalign across templates, and your intended layout can fall apart. Slide Generator keeps tables measured and aligned, ensures figures scale to available space, and keeps captions close to their visuals.

### Why simple Markdown directives instead of low‑level python‑pptx

#### The boilerplate code to use `python-pptx`
python‑pptx is a great library, but direct usage means writing boilerplate to place and format every element — code you’ll likely throw away per deck. 

For the example above, if we were to use `python-pptx` to create that page, the end code would look something like this:
```python
from pptx import Presentation
from pptx.util import Inches

prs = Presentation(); slide = prs.slides.add_slide(prs.slide_layouts[6])
# Picture on the left
slide.shapes.add_picture("examples/assets/chart_pie.png", Inches(0.7), Inches(1.0), width=Inches(4.0))
# Table on the right
rows, cols = 4, 2
tbl = slide.shapes.add_table(rows, cols, Inches(5.1), Inches(1.0), Inches(4.0), Inches(3.0)).table
tbl.cell(0,0).text, tbl.cell(0,1).text = "Segment", "%"
tbl.cell(1,0).text, tbl.cell(1,1).text = "Complete", "55"
tbl.cell(2,0).text, tbl.cell(2,1).text = "In‑Progress", "35"
tbl.cell(3,0).text, tbl.cell(3,1).text = "Blocked", "10"
prs.save("output/manual_demo.pptx")
```

Note that all the measurements on this page (where to place the image, and the column widths, all in exact inches) require multiple rounds of trial and error to avoid overlap and keep the layout readable. Worse still, adding styled text (bold/highlight/color/italic) or defining different font sizes per element adds even more code. This low‑level control makes end‑to‑end automation impractical — you end up re‑implementing a layout engine for each deck.


#### A few simple Markdown directives are repeatable and faster.

Instead, Slide Generator uses a few Markdown directives to describe what belongs on a slide. Inspired by Markdown syntax (and extended by popular tooling), it relies on short, readable patterns that describe slides at a high level (what), not how to place shapes (how).
- You keep writing Markdown; we add these directives to express intent:
  - Headings, paragraphs, lists → normal Markdown
  - Tables → normal Markdown tables (become native PPT tables)
  - Images with sizing → `![Caption|0.8x](path.png)` or `|0.6y` for height
  - Columns → `:::columns … :::column … :::`
  - Call‑outs → `!!! note "Title" …`
  - Notebook helpers (optional) → `{% figure "create_chart" width=0.8 %}`, `{% table "df" order_by="…" %}`

This describes the slide at a glance. Slide Generator determines placement and sizing and produces native, editable slides that match the intent — without hand‑placing shapes in code.


## When To Use Slide Generator

- You need editable decks with reliable layout, not screenshots.
- You want a Markdown/Notebook → PPTX pipeline with consistent theming.
- You care about columns with mixed content (images/tables) and pagination that doesn’t split sections awkwardly.

## When Another Tool May Suffice

- You only need an image‑based .pptx → Marp/Slidev are very fast.
- You’re producing a linear, simple deck with light formatting → Pandoc may be enough, especially if you don’t care about precise layout.
