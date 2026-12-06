from shadowoffice.slides_widget import SlidesWidget, render_slide


def test_slides_edit_undo_roundtrip(app, tmp_path):
    w = SlidesWidget()
    n0 = len(w.deck["slides"])
    w.add_slide("Title and content")
    w.add_shape("ellipse")
    assert len(w.deck["slides"]) == n0 + 1 and w.modified
    p = str(tmp_path / "a.pptx")
    w.save_file(p)
    assert not w.modified
    v = SlidesWidget()
    v.open_file(p)
    assert len(v.deck["slides"]) == n0 + 1
    assert any(i["type"] == "shape" for s in v.deck["slides"] for i in s["items"])
    before = sum(len(x["items"]) for x in w.deck["slides"])
    w.undo()
    assert sum(len(x["items"]) for x in w.deck["slides"]) == before - 1


def test_slides_pdf_and_render(app, tmp_path):
    w = SlidesWidget()
    w.add_slide("Two columns")
    assert not render_slide(w.deck, 0, 320).isNull()
    out = tmp_path / "a.pdf"
    w.export_pdf(str(out))
    assert out.read_bytes()[:4] == b"%PDF"


def test_slides_snapshot_opens(app, tmp_path):
    w = SlidesWidget()
    p = str(tmp_path / "r.pptx")
    w.snapshot(p)
    v = SlidesWidget()
    v.open_file(p)
    assert len(v.deck["slides"]) == len(w.deck["slides"])
