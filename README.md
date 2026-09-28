# PowerPoint Theme Color Changer

A small Python script that swaps one color for another across a PowerPoint template's **slide master and layouts**. It's useful when rebranding a deck template and you don't want to recolor every placeholder shape by hand.

## Requirements

- Python 3.8+
- [python-pptx](https://python-pptx.readthedocs.io/)

```bash
pip install python-pptx
```

## Usage

```bash
python main.py
```

The script asks for three things:

```
Enter path to .pptx file: /path/to/deck.pptx
Enter old color (format '#RRGGBB' or 'R,G,B'): #1F4E79
Enter new color (format '#RRGGBB' or 'R,G,B'): 123,175,212
```

It saves the result next to the original as `UPDATED_<filename>.pptx`. Your original file is left untouched.

## What gets changed

For every slide master and every layout under it, the script replaces the old color with the new one on:

- **Shapes** with a solid RGB fill, including shapes nested inside groups
- **Backgrounds** with a solid RGB fill

Only exact color matches are replaced.

## Limitations

- **Text color, lines/outlines, gradients, and picture fills** are not changed.
- **Theme colors** (e.g. "Accent 1") are skipped. Only explicitly set RGB colors are matched.
- **Individual slides** are not edited, only the master and layouts. Slides that override the layout with their own colors keep them.
