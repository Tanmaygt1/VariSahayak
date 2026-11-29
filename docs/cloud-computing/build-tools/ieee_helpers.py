def set_run_font(run, size=10, bold=None, italic=None, mono=False, small_caps=False):
    run.font.name = MONO if mono else FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    name = MONO if mono else FONT
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(a), name)
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if small_caps:
        run.font.small_caps = True


TOKEN = re.compile(r"(`[^`]+`|\*[^*]+\*|\{ref:[^}]+\})")


def add_rich(p, text, size=10, bold=False, italic=False):
    """`code`, *italic* and {ref:key,key} markup."""
    for part in TOKEN.split(text):
        if not part:
            continue
        if part.startswith("`"):
            r = p.add_run(part[1:-1])
            set_run_font(r, size - 1, bold, italic, mono=True)
        elif part.startswith("{ref:"):
            r = p.add_run(cite(part[5:-1]))
            set_run_font(r, size, bold, italic)
        elif part.startswith("*") and len(part) > 2:
            r = p.add_run(part[1:-1])
            set_run_font(r, size, bold, True)
        else:
            r = p.add_run(part)
            set_run_font(r, size, bold, italic)
    return p


def fmt(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, first=0.0, keep=False, left=0.0, hanging=0.0):
    pf = p.paragraph_format
    p.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.0
    if hanging:
        pf.left_indent = Inches(left + hanging)
        pf.first_line_indent = Inches(-hanging)
    else:
        pf.first_line_indent = Inches(first)
        if left:
            pf.left_indent = Inches(left)
    pf.keep_with_next = keep
    pf.widow_control = True
    return p


def set_cols(section, num, space_in=0.25):
    sectPr = section._sectPr
    cols = sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sectPr.append(cols)
    cols.set(qn("w:num"), str(num))
    cols.set(qn("w:space"), str(int(space_in * 1440)))


def page_setup(section):
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(0.625)
    section.right_margin = Inches(0.625)
    section.header_distance = Inches(0.3)
    section.footer_distance = Inches(0.4)


def no_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "nil")
        b.append(e)
    tblPr.append(b)


def ieee_table_borders(table):
    """IEEE look: rules at top, under the header row, and at the bottom only."""
    tblPr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge, val in (("top", "single"), ("bottom", "single"), ("left", "nil"),
                      ("right", "nil"), ("insideH", "nil"), ("insideV", "nil")):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), val)
        if val == "single":
            e.set(qn("w:sz"), "6")
            e.set(qn("w:color"), "000000")
        b.append(e)
    tblPr.append(b)
    for cell in table.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        tb = OxmlElement("w:tcBorders")
        bot = OxmlElement("w:bottom")
        bot.set(qn("w:val"), "single")
        bot.set(qn("w:sz"), "4")
        bot.set(qn("w:color"), "000000")
        tb.append(bot)
        tcPr.append(tb)


def cell_margins(table, lr=60, tb=20):
    tblPr = table._tbl.tblPr
    m = OxmlElement("w:tblCellMar")
    for side, v in (("top", tb), ("bottom", tb), ("left", lr), ("right", lr)):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:w"), str(v))
        e.set(qn("w:type"), "dxa")
        m.append(e)
    tblPr.append(m)


# ---------------------------------------------------------------- document parts
doc = Document()
normal = doc.styles["Normal"]
normal.font.name = FONT
normal.font.size = Pt(10)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

for name, size, sc, italic in (("Heading 1", 10, True, False), ("Heading 2", 10, False, True)):
    st = doc.styles[name]
    st.font.name = FONT
    st.font.size = Pt(size)
    st.font.bold = False
    st.font.italic = italic
    st.font.small_caps = sc
    st.font.color.rgb = RGBColor(0, 0, 0)
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in list(rf.attrib):
        del rf.attrib[a]
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)

sec0 = doc.sections[0]
page_setup(sec0)
set_cols(sec0, 1)

counters = {"sec": 0, "sub": 0, "fig": 0, "tab": 0, "eq": 0}
ROMAN = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"]


def H1(title):
    counters["sec"] += 1
    counters["sub"] = 0
    p = doc.add_paragraph(style="Heading 1")
    fmt(p, WD_ALIGN_PARAGRAPH.CENTER, before=8, after=4, keep=True)
    r = p.add_run(f"{ROMAN[counters['sec'] - 1]}. {title}")
    set_run_font(r, 10, False, False, small_caps=True)


def H1_plain(title):
    p = doc.add_paragraph(style="Heading 1")
    fmt(p, WD_ALIGN_PARAGRAPH.CENTER, before=8, after=4, keep=True)
    r = p.add_run(title)
    set_run_font(r, 10, False, False, small_caps=True)


def H2(title):
    counters["sub"] += 1
    p = doc.add_paragraph(style="Heading 2")
    fmt(p, WD_ALIGN_PARAGRAPH.LEFT, before=4, after=2, keep=True)
    r = p.add_run(f"{chr(64 + counters['sub'])}. {title}")
    set_run_font(r, 10, False, True)


def P(text, first=0.125, after=0):
    p = doc.add_paragraph()
    fmt(p, first=first, after=after)
    add_rich(p, text)
    return p


def BULLETS(items):
    for it in items:
        p = doc.add_paragraph()
        fmt(p, hanging=0.14, left=0.1)
        r = p.add_run("•\t")
        set_run_font(r, 10)
        p.paragraph_format.tab_stops.add_tab_stop(Inches(0.24))
        add_rich(p, it)


def EQ(expr_runs):
    counters["eq"] += 1
    p = doc.add_paragraph()
    fmt(p, WD_ALIGN_PARAGRAPH.LEFT, before=3, after=3)
    ts = p.paragraph_format.tab_stops
    ts.add_tab_stop(Inches(COL_W / 2), WD_TAB_ALIGNMENT.CENTER)
    ts.add_tab_stop(Inches(COL_W), WD_TAB_ALIGNMENT.RIGHT)
    r = p.add_run("\t")
    set_run_font(r)
    for txt, it in expr_runs:
        r = p.add_run(txt)
        set_run_font(r, 10, False, it)
    r = p.add_run(f"\t({counters['eq']})")
    set_run_font(r)
    return counters["eq"]


def FIG(path, caption, width=COL_W - 0.05):
    counters["fig"] += 1
    p = doc.add_paragraph()
    fmt(p, WD_ALIGN_PARAGRAPH.CENTER, before=6, after=2, keep=True)
    p.add_run().add_picture(path, width=Inches(width))
    c = doc.add_paragraph()
    fmt(c, WD_ALIGN_PARAGRAPH.JUSTIFY, after=8)
    r = c.add_run(f"Fig. {counters['fig']}.  ")
    set_run_font(r, 8)
    add_rich(c, caption, size=8)
    return counters["fig"]


def TABLE(title, header, rows, widths, align=None):
    counters["tab"] += 1
    cap = doc.add_paragraph()
    fmt(cap, WD_ALIGN_PARAGRAPH.CENTER, before=6, after=0, keep=True)
    r = cap.add_run(f"TABLE {ROMAN[counters['tab'] - 1]}")
    set_run_font(r, 8)
    cap2 = doc.add_paragraph()
    fmt(cap2, WD_ALIGN_PARAGRAPH.CENTER, after=3, keep=True)
    r = cap2.add_run(title)
    set_run_font(r, 8, small_caps=True)

    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    ieee_table_borders(t)
    cell_margins(t)
    for ri, row in enumerate([header] + rows):
        for ci, val in enumerate(row):
            cell = t.rows[ri].cells[ci]
            cell.width = Inches(widths[ci])
            p = cell.paragraphs[0]
            a = WD_ALIGN_PARAGRAPH.LEFT
            if align and align[ci] == "c":
                a = WD_ALIGN_PARAGRAPH.CENTER
            fmt(p, a)
            if ri == 0:
                rr = p.add_run(val)
                set_run_font(rr, 8, bold=True)
            else:
                add_rich(p, val, size=8)
    spacer = doc.add_paragraph()
    fmt(spacer, after=4)
    spacer.paragraph_format.line_spacing = Pt(4)
    return counters["tab"]


