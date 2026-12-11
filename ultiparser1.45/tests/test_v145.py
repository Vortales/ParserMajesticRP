#!/usr/bin/env python3
"""Тесты v1.45: полный обход страниц темы и целостность JSON/OCR.

Покрывают жалобу по теме «Постановления Федерального Расследовательского
Бюро» (3367869): парсер видел только первую страницу и не переходил на
/page-2; картинки-сканы оставались без OCR; post_id не сохранялся в JSON;
картинки внутри спойлеров не попадали в OCR-очередь.
"""

import importlib.machinery
import importlib.util
import sys
import types
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC_PATH = ROOT / "ultiparser1.45.py"
SRC = SRC_PATH.read_text(encoding="utf-8")


def _ensure_stub(name):
    """Заглушка для тяжёлых/недоступных зависимостей (нужна только для тестов)."""
    if importlib.util.find_spec(name) is None:
        m = types.ModuleType(name)
        m.__spec__ = importlib.machinery.ModuleSpec(name, None)
        sys.modules[name] = m


def _load_parser():
    """Импорт парсера. На машине без tkinter/requests/docx подставляем заглушки."""
    _ensure_stub("requests")
    for mod in ("selenium", "easyocr", "cryptography", "PIL"):
        _ensure_stub(mod)

    if importlib.util.find_spec("docx") is None:
        dx = types.ModuleType("docx")
        dx.__spec__ = importlib.machinery.ModuleSpec("docx", None)
        dx.__path__ = []
        dx.Document = lambda *a, **k: None
        sh = types.ModuleType("docx.shared")
        sh.__spec__ = importlib.machinery.ModuleSpec("docx.shared", None)
        sh.Inches = sh.Pt = lambda *a, **k: None
        en = types.ModuleType("docx.enum")
        en.__spec__ = importlib.machinery.ModuleSpec("docx.enum", None)
        et = types.ModuleType("docx.enum.text")
        et.__spec__ = importlib.machinery.ModuleSpec("docx.enum.text", None)
        et.WD_ALIGN_PARAGRAPH = et.WD_LINE_SPACING = object()
        ox = types.ModuleType("docx.oxml")
        ox.__spec__ = importlib.machinery.ModuleSpec("docx.oxml", None)
        ox.__path__ = []
        ox.OxmlElement = lambda *a, **k: None
        ns = types.ModuleType("docx.oxml.ns")
        ns.__spec__ = importlib.machinery.ModuleSpec("docx.oxml.ns", None)
        ns.qn = lambda x: x
        ox.ns = ns
        dx.shared, dx.enum, dx.oxml = sh, en, ox
        sys.modules.update({"docx": dx, "docx.shared": sh, "docx.enum": en,
                            "docx.enum.text": et, "docx.oxml": ox, "docx.oxml.ns": ns})

    try:
        import tkinter  # noqa: F401
    except Exception:
        tk = types.ModuleType("tkinter")
        tk.__spec__ = importlib.machinery.ModuleSpec("tkinter", None)
        tk.__path__ = []

        class _Any:
            def __init__(self, *a, **k):
                pass

            def __getattr__(self, n):
                return _Any()

            def __call__(self, *a, **k):
                return _Any()

        class _Var:
            def __init__(self, *a, **k):
                self._v = a[0] if a else k.get("value")

            def get(self):
                return self._v

            def set(self, v):
                self._v = v

        for n in ("Tk", "Toplevel", "Frame", "Label", "Button", "Entry", "Text",
                  "Canvas", "Menu", "Checkbutton", "Radiobutton", "Listbox",
                  "Scrollbar", "PhotoImage", "LabelFrame", "PanedWindow",
                  "Spinbox", "Scale", "OptionMenu"):
            setattr(tk, n, _Any)
        for n in ("StringVar", "BooleanVar", "IntVar", "DoubleVar"):
            setattr(tk, n, _Var)
        tk.TclError = type("TclError", (Exception,), {})
        tk.END = "end"
        subs = {}
        ttk = types.ModuleType("tkinter.ttk")
        for n in ("Notebook", "Frame", "Label", "Button", "Entry", "Treeview",
                  "Combobox", "Progressbar", "Scrollbar", "Style", "LabelFrame",
                  "Checkbutton", "Radiobutton", "Separator", "Spinbox"):
            setattr(ttk, n, _Any)
        msg = types.ModuleType("tkinter.messagebox")
        for n in ("showinfo", "showerror", "showwarning", "askyesno",
                  "askokcancel", "askquestion"):
            setattr(msg, n, lambda *a, **k: True)
        st = types.ModuleType("tkinter.scrolledtext")
        st.ScrolledText = _Any
        fd = types.ModuleType("tkinter.filedialog")
        for n in ("askdirectory", "askopenfilename", "asksaveasfilename",
                  "askopenfilenames"):
            setattr(fd, n, lambda *a, **k: "")
        tk.ttk, tk.messagebox, tk.scrolledtext, tk.filedialog = ttk, msg, st, fd
        subs.update({"tkinter": tk, "tkinter.ttk": ttk, "tkinter.messagebox": msg,
                     "tkinter.scrolledtext": st, "tkinter.filedialog": fd})
        sys.modules.update(subs)

    spec = importlib.util.spec_from_file_location("ultiparser_v145", SRC_PATH)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


class TestV145Source(unittest.TestCase):
    def test_version_145(self):
        self.assertIn('PARSER_VERSION = "1.45.1"', SRC)

    def test_full_topic_is_default(self):
        # Главная причина бага: режим по умолчанию был "single" —
        # тема парсилась только со страницы 1, /page-2 игнорировалась.
        self.assertIn('SEL_DEFAULT_PAGE_MODE = "full"', SRC)
        self.assertIn("self.v_page_mode = tk.StringVar(value=SEL_DEFAULT_PAGE_MODE)", SRC)
        self.assertNotIn('self.v_page_mode = tk.StringVar(value="single")', SRC)

    def test_first_post_only_off_by_default(self):
        self.assertIn("DEFAULT_FIRST_POST_ONLY = False", SRC)

    def test_page_mode_persisted(self):
        self.assertIn('"selective_page_mode"', SRC)
        self.assertIn('self.app.project.save_config({"selective_page_mode": self.v_page_mode.get()})', SRC)

    def test_post_id_and_parsed_at_saved(self):
        self.assertIn('item["post_id"] = post["post_id"]', SRC)
        self.assertIn('item["thread_links"] = list(_tl)', SRC)
        self.assertIn("parsed_at=time.strftime", SRC)

    def test_ocr_enabled_with_selection(self):
        # Клик по [Выбор] включает и OCR, иначе картинки остаются ocr_pending
        self.assertIn("self._set_ocr_recursive(iid, new_val)", SRC)

    def test_nested_images_recursion(self):
        self.assertIn("def iter_image_blocks(", SRC)
        self.assertIn("def get_block_by_path(", SRC)
        self.assertIn("for b_path, b in iter_image_blocks(post.get(\"blocks\", [])):", SRC)

    def test_unread_normalized(self):
        self.assertIn(r"if re.search(r'/(unread|latest)/?$'", SRC)

    def test_dfs_children_full(self):
        self.assertIn('_pm = "full" if is_child else page_mode_val', SRC)

    def test_image_url_unescape(self):
        self.assertIn("import html as html_lib", SRC)
        self.assertIn("c = html_lib.unescape(c)", SRC)


class TestV145Functional(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()
        cls.base = ("https://forum.majestic-rp.ru/threads/"
                    "postanovleniya-federal-nogo-rassledovatel-skogo-byuro.3367869/")

    def _soup(self, html):
        from bs4 import BeautifulSoup
        return BeautifulSoup(html, self.m.BS_PARSER)

    def test_page_number_of(self):
        self.assertEqual(self.m._page_number_of(self.base), 1)
        self.assertEqual(self.m._page_number_of(self.base + "page-6"), 6)

    def test_next_page_url_standard(self):
        html = ('<nav class="pageNav"><a class="pageNav-jump pageNav-jump--next" '
                'href="%spage-2">Вперед</a></nav>' % self.base)
        self.assertEqual(self.m.next_page_url(self._soup(html), self.base), self.base + "page-2")

    def test_next_page_url_fallback_numbers(self):
        # Кнопки «Вперед» нет, но есть номера страниц — берём минимальную > текущей
        html = ('<nav class="pageNav"><ul class="pageNav-main">'
                '<li class="pageNav-page pageNav-page--current"><a href="%s">1</a></li>'
                '<li class="pageNav-page pageNav-page--later"><a href="%spage-2">2</a></li>'
                '<li class="pageNav-page pageNav-page--later"><a href="%spage-6">6</a></li>'
                '</ul></nav>' % (self.base, self.base, self.base))
        self.assertEqual(self.m.next_page_url(self._soup(html), self.base), self.base + "page-2")
        self.assertIsNone(self.m.next_page_url(self._soup(html), self.base + "page-6"))

    def test_total_pages(self):
        html = ('<nav class="pageNav"><input class="js-pageJumpPage" max="6" value="4">'
                '<a class="pageNav-jump pageNav-jump--next" href="%spage-2">Вперед</a></nav>' % self.base)
        self.assertEqual(self.m.thread_total_pages(self._soup(html)), 6)

    def test_image_only_post_has_block(self):
        # Пост, состоящий только из картинки в bbImageWrapper, не должен быть пустым
        html = ('<article class="message" data-content="post-10576835">'
                '<div class="message-body"><div class="bbWrapper">'
                '<div class="bbImageWrapper"><img src="./local_files/d2S08.png" '
                'data-url="https://i.yapx.ru/d2S08.png" alt="d2S08.png"></div>'
                '</div></div></article>')
        posts = self.m.extract_posts(self._soup(html), base=self.base)
        self.assertEqual(len(posts), 1)
        self.assertEqual(posts[0]["post_id"], "post-10576835")
        self.assertEqual(len(posts[0]["blocks"]), 1)
        self.assertEqual(posts[0]["blocks"][0]["src"], "https://i.yapx.ru/d2S08.png")

    def test_image_url_ampersand_decoded(self):
        html = ('<article class="message" data-content="post-1"><div class="message-body">'
                '<div class="bbWrapper"><div class="bbImageWrapper">'
                '<img src="https://images.example.com/a.jpg?imw=512&amp;imh=142">'
                '</div></div></div></article>')
        posts = self.m.extract_posts(self._soup(html), base=self.base)
        self.assertEqual(posts[0]["blocks"][0]["src"],
                         "https://images.example.com/a.jpg?imw=512&imh=142")

    def test_build_topic_json_keeps_post_id(self):
        data = {"title": "T", "url": self.base, "posts": [
            {"author": "A", "date": "D", "post_id": "post-42",
             "thread_links": [self.base + "page-2"],
             "blocks": [{"type": "paragraph", "text": "x"}]}]}
        payload = self.m.build_topic_json({"url": self.base}, data, is_new=True,
                                          parsed_at="2026-11-30 12:00:00")
        post = payload["posts"][0]
        self.assertEqual(post["post_id"], "post-42")
        self.assertEqual(post["thread_links"], [self.base + "page-2"])
        self.assertEqual(payload["parsed_at"], "2026-11-30 12:00:00")

    def test_iter_image_blocks_nested(self):
        blocks = [
            {"type": "paragraph", "text": "вступление"},
            {"type": "spoiler", "title": "Спойлер", "blocks": [
                {"type": "image", "src": "https://example.com/1.png"}]},
        ]
        found = list(self.m.iter_image_blocks(blocks))
        self.assertEqual(len(found), 1)
        path, blk = found[0]
        self.assertEqual(path, [1, 0])
        self.assertEqual(blk["src"], "https://example.com/1.png")
        container = self.m.get_block_by_path(blocks, path)
        self.assertIs(container, blocks[1]["blocks"])

    def test_iter_image_blocks_deep_spoiler(self):
        blocks = [{"type": "spoiler", "blocks": [
            {"type": "spoiler", "blocks": [
                {"type": "image", "src": "u"}]}]}]
        paths = [p for p, _ in self.m.iter_image_blocks(blocks)]
        self.assertEqual(paths, [[0, 0, 0]])


class TestV145PaginationLoop(unittest.TestCase):
    """Регрессия: на последней странице пагинация уходила 4→5→6→4…"""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()
        cls.root = ("https://forum.majestic-rp.ru/threads/"
                    "postanovleniya-federal-nogo-rassledovatel-skogo-byuro.3367869")

    def _page_html(self, num, total=6, next_num=None):
        def href(n):
            return self.root + "/" if n == 1 else f"{self.root}/page-{n}"
        # Окно номеров как у XenForo на последней странице: 1, 4, 5, 6
        nums = [1, 4, 5, 6] if num >= 4 else [1, 2, 3, 6]
        lis = "".join(
            f'<li class="pageNav-page"><a href="{href(n)}">{n}</a></li>' for n in nums
        )
        nxt = (f'<a class="pageNav-jump pageNav-jump--next" href="{href(next_num)}">'
               f'Вперед</a>') if next_num else ""
        return (
            f'<html><body><nav class="pageNav"><ul class="pageNav-main">{lis}</ul>'
            f'{nxt}<input class="js-pageJumpPage" max="{total}" value="{num}"></nav>'
            f'<article class="message" data-content="post-{num}001">'
            f'<div class="message-body"><div class="bbWrapper">'
            f'<p>Страница {num}</p></div></div></article></body></html>'
        )

    def test_last_page_has_no_next(self):
        soup = self._soup_page(self._page_html(6, next_num=None))
        self.assertIsNone(self.m.next_page_url(soup, self.root + "/page-6"))

    def _soup_page(self, html):
        from bs4 import BeautifulSoup
        return BeautifulSoup(html, self.m.BS_PARSER)

    def test_current_page_taken_from_url_not_root(self):
        # На page-6 номера 1,4,5,6: следующих страниц нет
        soup = self._soup_page(self._page_html(6))
        self.assertIsNone(self.m.next_page_url(soup, self.root + "/page-6"))
        # А с page-4 должна быть page-5
        soup4 = self._soup_page(self._page_html(4, next_num=5))
        self.assertEqual(self.m.next_page_url(soup4, self.root + "/page-4"),
                         self.root + "/page-5")

    def test_full_topic_parses_each_page_once(self):
        """6 страниц должны быть загружены ровно по одному разу (без цикла)."""
        pages = {}
        for n in range(1, 7):
            url = self.root + "/" if n == 1 else f"{self.root}/page-{n}"
            pages[url] = self._page_html(n, next_num=(n + 1 if n < 6 else None))
        calls = []

        class FakeHttp:
            def get(self, url, *a, **k):
                u = url.split("#")[0].rstrip("/") or url
                calls.append(u)
                return pages.get(u) or pages.get(u + "/")

        res = self.m.parse_thread_content(FakeHttp(), {"url": self.root + "/", "title": "T"},
                                          first_post_only=False, max_pages=100)
        self.assertEqual(res["pages_processed"], 6)
        self.assertEqual(res["total_pages"], 6)
        self.assertEqual(len(res["posts"]), 6)
        # Каждая страница запрошена ровно один раз
        self.assertEqual(len(calls), 6, calls)
        self.assertEqual(len(set(calls)), 6, calls)
        self.assertFalse(any("page-7" in c for c in calls), calls)


if __name__ == "__main__":
    unittest.main(verbosity=2)
