---
name: generate-mass-theme
description: >-
  Automatically generates the Catholic liturgical 16:9 theme divider image for the upcoming Sunday Mass and optionally rebuilds the 16:9 PowerPoint presentation using mass_template_16x9.pptx. Trigger when the user mentions "theme image", "make image", "new image", "generate image", "make mass", "update mass", "full mass", or asks for the week's liturgical background picture.
---

# Generate Catholic Mass Theme Image & Presentation

This skill automates creating a 16:9 Catholic liturgical divider image for the upcoming Sunday Mass and optionally rebuilding `mass_presentation.pptx` from `mass_template_16x9.pptx` (keeping `mass_template.pptx` only as a 4:3 backup), with 36pt Arial as the default body text size and full-width main text body boxes across content slides.

## Workflow Steps

### Step 1: Determine the Target Date & Liturgical Info
Read the target date from `mass_setup.csv` (`date;YYYY-MM-DD` at the top of the file) if present, falling back to the upcoming Sunday otherwise. Run a quick python check to get the date, liturgical title, Responsorial Psalm, and weekly Lectionary theme & Scripture readings (from `webapp/lectionary.json`):
```bash
python3 -c "
import datetime
from generate_mass_ppt import parse_setup_csv, get_upcoming_sunday, fetch_liturgical_info, get_liturgical_cycle_letter, resolve_lectionary_theme
setup = parse_setup_csv('mass_setup.csv')
target = None
if setup.get('date'):
    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y', '%Y/%m/%d'):
        try:
            target = datetime.datetime.strptime(setup['date'].strip(), fmt).date()
            break
        except ValueError:
            pass
if target is None:
    target = get_upcoming_sunday()
title, psalm = fetch_liturgical_info(target)
cycle = get_liturgical_cycle_letter(target)
lec = resolve_lectionary_theme(title, target)
print(f'Date: {target} ({target.strftime(\"%A\")}, Year {cycle})')
print(f'Title: {title}')
print(f'Psalm: {psalm}')
if lec:
    print(f'Theme: {lec[\"theme\"]}')
    print(f'Readings: {lec[\"readings\"]}')
"
```

Use the resolved Gospel and First Reading themes for that Sunday (Year A, B, or C).

### Step 2: Invoke the `image-generator` Subagent
Use the `invoke_subagent` tool with `typeName="image-generator"`, `role="Liturgical Image Designer"`, and a structured prompt following these strict visual guidelines:

1. **Aspect Ratio**: 16:9 (will be used as a divider slide in a 16:9 PowerPoint presentation using `mass_template_16x9.pptx`).
2. **Subject Matter**: A serene, reverent, and artistic biblical depiction capturing the central theme of the Sunday readings (e.g., the Heavenly Banquet, the Good Shepherd, Living Water, etc.).
3. **Lighting & Color**: Soft divine light, cinematic depth, warm golden light and liturgical colors appropriate for the season (Ordinary Time: warm greens and gold; Advent: violet/purple and soft dawn; Lent: violet and solemn desert light; Easter/Christmas: radiant white and gold).
4. **STRICT RULE - NO TEXT**: **NO text, NO words, NO letters, NO typography, NO watermarks** anywhere on the image.
5. **Output Destination**: Save the generated image to `assets/divider_theme.png`. *(Note: If the subagent saves the image in the artifact directory, copy and convert it to `assets/divider_theme.png`)*.

Example subagent invocation prompt:
```text
Generate a 16:9 Catholic liturgical divider slide background image for the [Sunday Title] ([Year Cycle], [Date]).

Theme & Readings:
- Gospel: [Gospel Reference & Theme]
- First Reading: [Reading Reference & Theme]
- Responsorial Psalm: [Psalm Refrain]

Visual Style Guidelines:
- Aspect ratio: 16:9
- A serene, reverent, and artistic biblical depiction of [Theme Details].
- NO text, NO words, NO letters, NO typography on the image.
- High quality, cinematic lighting, warm golden and subtle liturgical tones.

Save the generated image directly to assets/divider_theme.png.
```

### Step 3: Check If Presentation Rebuild Was Requested
If the user requested updating or generating the presentation (e.g. phrases like `"make mass"`, `"update mass"`, `"full mass"`, or if they asked to regenerate):
Run:
```bash
python3 generate_mass_ppt.py
```
*(Note: `generate_mass_ppt.py` uses `mass_template_16x9.pptx` by default with 36pt Arial body text, full-width body text boxes, and `assets/_assets/_hymn_end_banner.png` as the end-of-hymn banner, and automatically updates `webapp/history.json` AND embeds `DEFAULT_MASS_HISTORY` into `webapp/index.html` so offline/local and GitHub Pages deployments both stay up to date without caching issues).*

If hymns or assets were added or changed, also run:
```bash
python3 sync_catalog.py
```

### Step 4: Final Confirmation & Auto-Deploy
1. Verify `assets/divider_theme.png` exists.
2. If `generate_mass_ppt.py` was executed, verify the generated `.pptx` presentation was created, `webapp/history.json` was updated, and `webapp/index.html` contains the embedded entry.
3. Automatically commit and push webapp updates so GitHub Pages deploys seamlessly without manual user intervention:
```bash
git add webapp/ assets/divider_theme.png mass_setup.csv generate_mass_ppt.py sync_catalog.py .agents/
git commit -m "Update mass presentation, history, and theme for [Sunday Title]"
git push origin main
```
4. Present a concise summary to the user:
   - Target Sunday date and liturgical title.
   - Scriptural theme depicted in the image.
   - Clickable link to the updated files: `assets/divider_theme.png` and the generated PowerPoint file (e.g. `[Title] y[Cycle] [Year].pptx`).
   - Confirmation that GitHub Pages has been updated and deployed.
