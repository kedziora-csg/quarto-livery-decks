"""Check a two-column pptx slide with a picture under text in a column (engine-common.lua's
is_grid(), grid-pptx.lua's flow, then pptx_steps/grid.py and figures.py).

    python3 -m pytest tests/test_picture_under_text.py

pandoc's pptx writer demotes a columns slide whose column holds text and then a picture or table to
its Comparison layout: the text before the shape squeezed into a small heading box, the text after
it dropped. is_grid() counts such a column (mixes_text()), when the grid draws the shape, so the
slide is flattened into marker paragraphs and grid.py stacks each column as HTML and the PDF do:
its text boxes, then the picture at the column's width, then the text after it. A code block keeps
its monospace runs and its lines there; an executed cell's code beside its plot counts as text. A
column of only a picture beside a column of text stays pandoc's Two Content (columns.py frames it);
a linked picture under text, which the grid does not draw, stays pandoc's too. A column's code is
fit to its text box before the column is measured (code_blocks.fit_box()), so a block of long
lines above a picture leaves the picture its room, and a deck's own `monofont:` is a code face, its
block one paragraph of lines. grid-pptx.lua runs under plain pandoc, the steps in a subprocess
under ncar's LIVERY_DIR. Needs pandoc ($QUARTO_PANDOC).
"""

import re
import shutil
import subprocess

import pytest

from pptx.util import Inches

from conftest import ENGINE, ROOT, flat, pandoc_exe, run_steps

NCAR = ROOT / "liveries" / "ncar"
FILTER = ENGINE / "grid-pptx.lua"
COLS = ":::: {{.columns}}\n::: {{.column width=\"46%\"}}\n{}\n:::\n::: {{.column width=\"54%\"}}\n{}\n:::\n::::\n\n"
CELL = ("::: {.cell}\n```python\nplot()\n```\n::: {.cell-output .cell-output-display}\n"
        "![](t_files/figure-pptx/cell-1-output-1.png)\n:::\n:::\n")
MD = ("## Under code\n\n" + COLS.format("```bash\nnumactl --cpunodebind=0 \\\n  ./step\n```\n\n- A bullet\n\n![](p.png)",
                                         "- Right one\n- Right two\n\n![The caption](p.png)\n\nA line after.")
      + "## Echoed cell\n\n" + COLS.format(CELL, "- Right")
      + "## Picture alone\n\n" + COLS.format("- Left one\n- Left two", "![](p.png)")
      + "## Linked under text\n\n" + COLS.format("- Left", "- Right\n\n[![](p.png)](https://example.org)"))


@pytest.fixture(scope="module")
def deck(tmp_path_factory):
    tmp = tmp_path_factory.mktemp("picture-under")
    shutil.copy(ROOT / "decks" / "quickstart" / "screenshots" / "hero.png", tmp / "p.png")
    (tmp / "t_files" / "figure-pptx").mkdir(parents=True)
    shutil.copy(tmp / "p.png", tmp / "t_files" / "figure-pptx" / "cell-1-output-1.png")
    out = tmp / "t.pptx"
    r = subprocess.run([pandoc_exe(), "--lua-filter", str(FILTER), "--reference-doc", str(NCAR / "template.pptx"),
                        "-o", str(out)], input=MD, text=True, cwd=tmp, check=True, capture_output=True)
    shutil.rmtree(tmp / "t_files")   # an executed plot is gone from disk when the steps run
    steps = run_steps(out, ["slide_layout", "columns", "grid"], NCAR)
    from pptx import Presentation
    return r.stderr + steps.stderr, Presentation(str(out))


def slide(prs, title):
    return next(s for s in prs.slides if s.shapes.title is not None and s.shapes.title.text == title)


def pictures(s):
    return [sh for sh in flat(s.shapes) if sh.shape_type == 13]


def holding(s, text):
    return next(sh for sh in flat(s.shapes) if sh.has_text_frame and text in sh.text_frame.text)


def test_one_slide_each(deck):
    """Nothing split or dropped: four slides, no Comparison warning, no marker left."""
    err, prs = deck
    titles = [s.shapes.title.text for s in prs.slides]
    assert titles == ["Under code", "Echoed cell", "Picture alone", "Linked under text"], titles
    assert re.findall(r"slide (\d+): columns laid out on 'Comparison'", err) == ["4"], err   # the linked one only
    assert all("⟦" not in s._element.xml for s in prs.slides), "a marker left"


def test_picture_under_text(deck):
    """Each column stacks: the code and the bullet above the left picture, the bullets above the
    right one, its caption and the line after it under it; the columns side by side."""
    _, prs = deck
    s = slide(prs, "Under code")
    assert s.slide_layout.name != "Comparison", s.slide_layout.name
    left, right = sorted(pictures(s), key=lambda p: p.left)
    assert left.left + left.width <= right.left, "the columns overlap"
    code, bullet = holding(s, "numactl"), holding(s, "A bullet")
    assert code.top + code.height <= left.top and bullet.top + bullet.height <= left.top, "the left text under its picture"
    assert holding(s, "Right two").top < right.top, "the right bullets under their picture"
    after = holding(s, "A line after.")
    assert after.top >= right.top + right.height, "the line after the picture is not under it"
    assert holding(s, "The caption").top >= right.top + right.height, "the caption"


def test_code_survives(deck):
    """The code block's runs stay monospace and its two lines stay two lines."""
    from pptx.oxml.ns import qn
    _, prs = deck
    box = holding(slide(prs, "Under code"), "numactl")
    code = [p for p in box.text_frame.paragraphs if p.text.strip() and p.text != "A bullet"]
    text = "\n".join(p.text for p in code)
    breaks = sum(len(p._p.findall(qn("a:br"))) for p in code)
    assert len(code) + breaks >= 2 and "./step" in text and "numactl" in text, text
    fonts = {r.font.name for p in code for r in p.runs if r.text.strip()}
    assert fonts and all(f and re.search(r"mono|courier|consol|menlo|code", f, re.I) for f in fonts), fonts


def test_echoed_cell(deck):
    """An executed cell's code beside its plot: the code above the plot, the plot's bytes drawn."""
    _, prs = deck
    s = slide(prs, "Echoed cell")
    (pic,) = pictures(s)
    assert holding(s, "plot()").top < pic.top, "the cell's code under its plot"


def test_picture_alone_stays_pandocs(deck):
    """A column of only a picture is pandoc's Two Content, framed by columns.py."""
    _, prs = deck
    s = slide(prs, "Picture alone")
    assert s.slide_layout.name == "Two Content", s.slide_layout.name
    assert len(pictures(s)) == 1


def test_linked_stays_pandocs(deck):
    """A linked picture under text: the grid does not draw it, so the slide stays pandoc's."""
    err, prs = deck
    s = slide(prs, "Linked under text")
    assert s.slide_layout.name != "Two Content" and len(pictures(s)) == 1, s.slide_layout.name
    assert "Comparison" in err, err


LONG = "\n".join(f"numactl --cpunodebind={k} --membind={k} ./st.sh {k}" for k in range(8))   # 44 characters a line
CODE_MD = "## Long code\n\n" + COLS.format("```bash\n" + LONG + "\n```\n\n![](p.png)", "- Right one\n- Right two")


@pytest.fixture(scope="module")
def long_code(tmp_path_factory):
    """The long-code slide through pptx_post.py, its code in the deck's own monofont (Menlo)."""
    tmp = tmp_path_factory.mktemp("long-code")
    shutil.copy(ROOT / "decks" / "quickstart" / "screenshots" / "hero.png", tmp / "p.png")
    out = tmp / "t.pptx"
    subprocess.run([pandoc_exe(), "--lua-filter", str(FILTER), "--reference-doc", str(NCAR / "template.pptx"),
                    "-M", "monofont=Menlo", "-o", str(out)], input=CODE_MD, text=True, cwd=tmp, check=True, capture_output=True)
    r = run_steps(out, None, NCAR)
    from pptx import Presentation
    return r.stdout + r.stderr, Presentation(str(out)).slides[0]


def test_code_leaves_the_picture_room(long_code):
    """Eight long code lines above a picture: the code fit to the column before it is measured, so
    the picture keeps a real height (it was squeezed to PIC_FLOOR, about a third of an inch) and
    sits under the code; no warning that the column ran out of room."""
    err, s = long_code
    (pic,) = pictures(s)
    code = holding(s, "numactl")
    # unfit, the code's lines wrapped at the body size: 0.59 x 0.33 in; fit, about 1.6 x 0.9 in
    assert pic.height > Inches(0.75) and pic.width > Inches(1.4), (pic.width / 914400, pic.height / 914400)
    assert code.top + code.height <= pic.top, "the picture over the code"
    assert "need more room than it has" not in err, err


def test_deck_monofont_is_code(long_code):
    """A deck's `monofont:` (Menlo) block stays one paragraph of lines (a:br), single-spaced, at no
    more than the code size, not a paragraph a line."""
    from pptx.oxml.ns import qn
    _, s = long_code
    box = holding(s, "numactl")
    paras = [p for p in box.text_frame.paragraphs if "numactl" in p.text]
    assert len(paras) == 1 and len(paras[0]._p.findall(qn("a:br"))) == 7, [p.text for p in paras]
    runs = [r for r in paras[0].runs if r.text.strip()]
    assert {r.font.name for r in runs} == {"Menlo"}, {r.font.name for r in runs}
    assert all(r.font.size is not None and r.font.size.pt <= 10 for r in runs), {r.font.size for r in runs}
