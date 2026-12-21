"""Headless tests of selection/approval and UI commands; no visual layout testing."""
import io
from pathlib import Path
import queue
import random
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from PIL import Image
from word_image_compressor import Picture, compress_picture, get_app_class

try:
    import tkinter as tk
except ImportError:
    tk = None


class Widget:
    def __init__(self):
        self.options = {}
    def configure(self, **options):
        self.options.update(options)
    def stop(self):
        pass
    def grid_remove(self):
        pass
    def focus_set(self):
        pass


class Tree(Widget):
    def __init__(self):
        super().__init__()
        self.rows = {}
        self.selection_ids = ()
        self.focus_id = ""
        self.headers = {}
    def get_children(self):
        return tuple(self.rows)
    def yview(self):
        return (0., 1.)
    def yview_moveto(self, value):
        pass
    def delete(self, *rows):
        self.rows.clear()
        self.selection_ids = ()
    def insert(self, parent, position, iid, values):
        self.rows[iid] = values
    def selection_set(self, row):
        self.selection_ids = (row,)
    def selection(self):
        return self.selection_ids
    def focus(self, row=None):
        if row is not None:
            self.focus_id = row
        return self.focus_id
    def heading(self, key, **values):
        self.headers[key] = values
    def see(self, row):
        pass
    def focus_set(self):
        pass
    def identify_region(self, x, y):
        return "cell"
    def identify_column(self, x):
        return "#1"
    def identify_row(self, y):
        return self.get_children()[y]


class Root:
    def after(self, delay, callback):
        return "timer"


@unittest.skipIf(tk is None, "Tkinter unavailable")
class InterfaceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp.name)
        self.interp = tk.Tcl()
        App = get_app_class()
        self.app = a = App.__new__(App)
        a.root = Root()
        a.tree = Tree()
        a.checked, a.kept = {0, 2}, set()
        a.current = 1
        a.busy = a.dirty = a.refreshing = False
        a.sort_key, a.descending = "original", True
        a.headings = dict(checked="☐", name="Изображение", original="До", result="После", saving="Экономия", decision="Решение")
        a.input_controls, a.png_controls = [], []
        a.events = queue.Queue()
        for name in ("selection_info", "summary", "decision", "status", "query"):
            setattr(a, name, tk.StringVar(master=self.interp))
        for name, value in (("kind", "Все форматы"), ("state", "Все результаты"), ("minimum", "0"),
                            ("png_mode", "Без потерь"), ("edge", "Не уменьшать"), ("jpeg_background", "#ffffff")):
            setattr(a, name, tk.StringVar(master=self.interp, value=value))
        a.convert_png = tk.BooleanVar(master=self.interp, value=False)
        a.quality = tk.DoubleVar(master=self.interp, value=75)
        a.png_level = tk.IntVar(master=self.interp, value=9)
        for name in ("compress_button", "commit_button", "yes_button", "no_button", "bulk_button", "open_button", "background_button", "progress"):
            setattr(a, name, Widget())
        self.logs = []
        a.emit = lambda text, *args: self.logs.append(text)
        a.preview = lambda **kwargs: None
        jpg = io.BytesIO()
        Image.frombytes("RGB", (320, 240), random.Random(12).randbytes(320*240*3)).save(jpg, "JPEG", quality=98)
        png = io.BytesIO()
        Image.new("RGBA", (180, 120), (40, 100, 160, 120)).save(png, "PNG", compress_level=0)
        a.pictures = [Picture("word/media/one.jpg", jpg.getvalue(), "JPEG", 320, 240),
                      Picture("word/media/two.jpg", jpg.getvalue(), "JPEG", 320, 240),
                      Picture("word/media/three.png", png.getvalue(), "PNG", 180, 120)]
        for p in a.pictures:
            p.result = compress_picture(p, 50)
        a.source = self.folder / "input.docx"
        with ZipFile(a.source, "w") as archive:
            archive.writestr("[Content_Types].xml", b"<Types/>")
            archive.writestr("word/document.xml", b"<document>Unchanged</document>")
            for p in a.pictures:
                archive.writestr(p.name, p.original)
        a.backup = self.folder / "backup.docx"
        a.backup.write_bytes(a.source.read_bytes())
        # Execute worker functions synchronously, then use the real event consumer.
        def run(work, done, total=None):
            a.busy = True
            a.update_actions()
            a.events.put((done, work(), None))
            a.poll()
        a.run = run
        a.refresh()

    def tearDown(self):
        self.temp.cleanup()

    def test_preview_approval_does_not_approve_checked_batch(self):
        a = self.app
        a.approve(True)
        self.assertTrue(a.pictures[1].approved)
        self.assertFalse(a.pictures[0].approved)
        self.assertFalse(a.pictures[2].approved)
        self.assertEqual(a.checked, {0, 2})
        self.assertIn("1 изменение", a.commit_button.options["text"])

    def test_checkbox_does_not_change_approval_or_preview(self):
        a = self.app
        a.pictures[0].approved = True
        a.toggle_checked(0)
        self.assertNotIn(0, a.checked)
        self.assertTrue(a.pictures[0].approved)
        self.assertEqual(a.current, 1)

    def test_decision_advances_in_visible_order(self):
        a = self.app
        rows = list(a.tree.get_children())
        a.current = int(rows[0])
        a.approve(True)
        self.assertEqual(a.current, int(rows[1]))
        a.approve(False)
        self.assertEqual(a.current, int(rows[2]))
        a.approve(False)
        self.assertEqual(a.current, int(rows[2]))

    def test_arrow_keys_navigate_and_apply_decisions(self):
        from types import SimpleNamespace
        a = self.app
        a.canvases = []
        rows = list(a.tree.get_children())
        a.current = int(rows[0])
        def press(key, widget=None, state=0):
            return a.arrow_key(SimpleNamespace(keysym=key, widget=widget or a.tree, state=state))
        self.assertEqual(press("Down"), "break")
        self.assertEqual(a.current, int(rows[1]))
        press("Up")
        self.assertEqual(a.current, int(rows[0]))
        press("Left")
        self.assertTrue(a.pictures[int(rows[0])].approved)
        self.assertEqual(a.current, int(rows[1]))
        press("Right")
        self.assertIn(int(rows[1]), a.kept)
        self.assertEqual(a.current, int(rows[2]))
        press("Left", widget=Widget())
        press("Left", state=4)
        self.assertFalse(a.pictures[int(rows[2])].approved)

    def test_shift_checkbox_selects_range_in_sorted_order(self):
        from types import SimpleNamespace
        a = self.app
        a.checked.clear()
        a.click_check(SimpleNamespace(x=0, y=0, state=0))
        a.click_check(SimpleNamespace(x=0, y=2, state=1))
        self.assertEqual(a.checked, {0, 1, 2})
        a.click_check(SimpleNamespace(x=0, y=0, state=0))
        a.click_check(SimpleNamespace(x=0, y=2, state=1))
        self.assertEqual(a.checked, set())

    def test_mouse_wheel_zoom_direction(self):
        from types import SimpleNamespace
        calls = []
        self.app.regular_zoom_step = tk.BooleanVar(master=self.interp, value=True)
        self.app.step_zoom = lambda index, direction, **kwargs: calls.append((index, direction, kwargs))
        self.app.wheel_zoom(SimpleNamespace(delta=120, x=20, y=30), 0)
        self.app.wheel_zoom(SimpleNamespace(delta=-120, x=40, y=50), 1)
        self.app.wheel_zoom(SimpleNamespace(x=1, y=2), 0, 1)
        self.app.wheel_zoom(SimpleNamespace(delta=0), 0)
        self.assertEqual(calls, [(0, 1, {"anchor": (0, 20, 30), "regular": True}),
                                 (1, -1, {"anchor": (1, 40, 50), "regular": True}),
                                 (0, 1, {"anchor": (0, 1, 2), "regular": True})])

    def test_regular_zoom_step_and_limits(self):
        a = self.app
        a.zooms = [tk.StringVar(master=self.interp, value="100%"), tk.StringVar(master=self.interp, value="100%")]
        a.change_zoom = lambda index, anchor=None: None
        a.step_zoom(0, 1, regular=True)
        self.assertEqual(a.zooms[0].get(), "120%")
        a.step_zoom(0, -1, regular=True)
        self.assertEqual(a.zooms[0].get(), "100%")
        a.zooms[0].set("800%")
        a.step_zoom(0, 1, regular=True)
        self.assertEqual(a.zooms[0].get(), "800%")
        a.zooms[0].set("10%")
        a.step_zoom(0, -1, regular=True)
        self.assertEqual(a.zooms[0].get(), "10%")

    def test_settings_wheel_scrolls_in_both_directions(self):
        from types import SimpleNamespace
        calls = []
        self.app.settings_canvas = SimpleNamespace(yview_scroll=lambda amount, units: calls.append((amount, units)))
        for num, delta in ((0, -120), (0, 1), (4, 0), (5, 0), (0, 0)):
            self.assertEqual(self.app.scroll_settings(SimpleNamespace(num=num, delta=delta)), "break")
        self.assertEqual(calls, [(1, "units"), (-1, "units"), (-1, "units"), (1, "units")])

    def test_settings_scrollregion_clamps_when_sections_collapse(self):
        class Canvas(Widget):
            def __init__(self):
                super().__init__()
                self.content_height = 600
                self.position = None
            def bbox(self, tag):
                return (0, 0, 260, self.content_height)
            def winfo_height(self):
                return 400
            def yview_moveto(self, position):
                self.position = position

        canvas = self.app.settings_canvas = Canvas()
        self.app.update_settings_scrollregion()
        self.assertEqual(canvas.options["scrollregion"], (0, 0, 260, 600))
        self.assertIsNone(canvas.position)
        canvas.content_height = 300
        self.app.update_settings_scrollregion()
        self.assertEqual(canvas.options["scrollregion"], (0, 0, 260, 400))
        self.assertEqual(canvas.position, 0)

    def test_memory_indicator_uses_process_resident_memory(self):
        from types import SimpleNamespace
        a = self.app
        a.memory_info = tk.StringVar(master=self.interp)
        a.process = SimpleNamespace(memory_info=lambda: SimpleNamespace(rss=2 * 1024**2))
        a.update_memory()
        self.assertIn("2.00", a.memory_info.get())

    def test_table_toggle_restores_sash_and_filters(self):
        class Panel(Widget):
            visible = True
            def __str__(self):
                return "table"
            def grid_remove(self):
                self.visible = False
            def grid(self):
                self.visible = True
        class Split:
            def __init__(self):
                self.visible = True
                self.position = 180
            def panes(self):
                return ("table", "body") if self.visible else ("body",)
            def sashpos(self, index, *value):
                if value:
                    self.position = value[0]
                return self.position
            def forget(self, table):
                self.visible = False
            def insert(self, index, table, **kwargs):
                self.visible = True
        a = self.app
        a.table, a.filters, a.main_split = Panel(), Panel(), Split()
        a.table_button, a.canvases = Widget(), [Widget()]
        a.root.after_idle = lambda callback: callback()
        a.toggle_table()
        self.assertFalse(a.main_split.visible)
        self.assertFalse(a.filters.visible)
        a.main_split.position = 300
        a.toggle_table()
        self.assertTrue(a.main_split.visible)
        self.assertTrue(a.filters.visible)
        self.assertEqual(a.main_split.position, 180)

    def test_drag_preview_respects_synchronization(self):
        from types import SimpleNamespace
        class Canvas(Widget):
            def __init__(self):
                super().__init__()
                self.calls = []
                self.preview_bounds = (0, 0, 100, 100)
            def bbox(self, tag):
                return (0, 0, 100, 100)
            def scan_mark(self, x, y):
                self.calls.append(("mark", x, y))
            def scan_dragto(self, x, y, gain):
                self.calls.append(("drag", x, y, gain))

        a = self.app
        a.canvases = [Canvas(), Canvas()]
        a.render_preview_canvas = lambda index: None
        a.sync = tk.BooleanVar(master=self.interp, value=True)
        a.start_drag(SimpleNamespace(x=20, y=30), 0)
        a.drag_preview(SimpleNamespace(x=25, y=40), 0)
        a.end_drag(None, 0)
        for canvas in a.canvases:
            self.assertEqual(canvas.calls, [("mark", 20, 30), ("drag", 25, 40, 1)])
        a.sync.set(False)
        a.start_drag(SimpleNamespace(x=10, y=15), 1)
        a.drag_preview(SimpleNamespace(x=12, y=16), 1)
        a.end_drag(None, 1)
        self.assertEqual(len(a.canvases[0].calls), 2)
        self.assertEqual(a.canvases[1].calls[-2:], [("mark", 10, 15), ("drag", 12, 16, 1)])

    def test_preview_renders_only_visible_image_area(self):
        class Canvas:
            preview_bounds = (0, 0, 8000, 8000)
            preview_source = Image.new("RGB", (1000, 1000), "red")
            def canvasx(self, x):
                return 1000 + x
            def canvasy(self, y):
                return 2000 + y
            def winfo_width(self):
                return 300
            def winfo_height(self):
                return 200
            def delete(self, tag):
                pass
            def create_image(self, *args, **kwargs):
                self.image_position = args

        a = self.app
        canvas = Canvas()
        a.canvases = [canvas]
        a.photos = [None]
        a.limit_preview = tk.BooleanVar(master=self.interp, value=True)
        with patch.object(canvas.preview_source, "resize", wraps=canvas.preview_source.resize) as resize, \
             patch("PIL.ImageTk.PhotoImage", return_value=object()):
            a.render_preview_canvas(0)
        self.assertEqual(resize.call_args.args[0], (300, 200))
        self.assertEqual(resize.call_args.kwargs["box"], (125, 250, 162.5, 275))
        self.assertEqual(canvas.image_position, (1000, 2000))

    def test_hidden_checked_items_remain_explicit_and_are_processed(self):
        a = self.app
        a.query.set("two")
        a.refresh()
        self.assertEqual(a.tree.get_children(), ("1",))
        self.assertIn("скрыто фильтром: 2", a.selection_info.get())
        before = a.pictures[1].result
        a.compress()
        self.assertEqual(a.pictures[1].result, before)
        self.assertTrue(any("one.jpg" in line and "Готово" in line for line in self.logs))
        self.assertTrue(any("three.png" in line and "Готово" in line for line in self.logs))
        self.assertEqual(a.checked, {0, 2})
        self.assertFalse(a.busy)

    def test_repeat_compression_resets_only_processed_decisions(self):
        a = self.app
        a.pictures[0].approved = a.pictures[1].approved = True
        a.kept.add(2)
        a.compress()
        self.assertFalse(a.pictures[0].approved)
        self.assertTrue(a.pictures[1].approved)
        self.assertNotIn(2, a.kept)
        self.assertTrue(a.dirty)
        self.assertIn("Одобрено 1 из 3", a.summary.get())

    def test_keep_original_is_a_distinct_filterable_decision(self):
        a = self.app
        a.approve(False)
        self.assertIn(1, a.kept)
        self.assertFalse(a.pictures[1].approved)
        a.state.set("Оставлен оригинал")
        a.refresh()
        self.assertEqual(a.tree.get_children(), ("1",))
        a.approve(True)
        self.assertNotIn(1, a.kept)
        self.assertEqual(a.tree.get_children(), ())
        self.assertIsNone(a.current)
        self.assertEqual(a.commit_button.options["state"], "normal")

    def test_check_all_visible_preserves_hidden_choices(self):
        a = self.app
        a.query.set("two")
        a.refresh()
        a.check_visible(True)
        self.assertEqual(a.checked, {0, 1, 2})
        a.check_visible(False)
        self.assertEqual(a.checked, {0, 2})

    def test_busy_commands_cannot_change_selections_or_decisions(self):
        a = self.app
        a.busy = True
        a.check_visible(True)
        a.toggle_current()
        a.approve(True)
        a.approve_checked(True)
        a.compress()
        self.assertEqual(a.checked, {0, 2})
        self.assertFalse(any(p.approved for p in a.pictures))

    def test_larger_result_cannot_be_approved(self):
        a = self.app
        a.pictures[1].result = a.pictures[1].original + b"bigger"
        a.refresh()
        a.approve(True)
        self.assertFalse(a.pictures[1].approved)
        self.assertEqual(a.yes_button.options["state"], "disabled")
        self.assertEqual(a.commit_button.options["state"], "disabled")

    def test_bulk_acceptance_and_save_include_hidden_approved_not_checked(self):
        a = self.app
        a.approve_checked(True)
        self.assertTrue(a.pictures[0].approved)
        self.assertTrue(a.pictures[2].approved)
        a.query.set("two")
        a.checked.clear()
        a.refresh()
        self.assertIn("Одобрено 2 из 3", a.summary.get())
        self.assertEqual(a.compress_button.options["state"], "disabled")
        self.assertEqual(a.commit_button.options["state"], "normal")
        output = self.folder / "saved.docx"
        with patch("tkinter.filedialog.asksaveasfilename", return_value=str(output)), patch("tkinter.messagebox.showinfo"):
            a.commit()
        self.assertFalse(a.dirty)
        with ZipFile(output) as archive:
            self.assertEqual(archive.read(a.pictures[0].name), a.pictures[0].result)
            self.assertEqual(archive.read(a.pictures[2].name), a.pictures[2].result)
            self.assertEqual(archive.read(a.pictures[1].name), a.pictures[1].original)


if __name__ == "__main__":
    unittest.main()
