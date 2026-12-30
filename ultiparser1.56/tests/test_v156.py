#!/usr/bin/env python3
"""Тесты v1.46: полный обход страниц темы и целостность JSON/OCR.

Покрывают жалобу по теме «Постановления Федерального Расследовательского
Бюро» (3367869): парсер видел только первую страницу и не переходил на
/page-2; картинки-сканы оставались без OCR; post_id не сохранялся в JSON;
картинки внутри спойлеров не попадали в OCR-очередь.
"""

import copy
import importlib.machinery
import importlib.util
import sys
import types
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC_PATH = ROOT / "ultiparser1.56.py"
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

    spec = importlib.util.spec_from_file_location("ultiparser_v146", SRC_PATH)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


class TestV145Source(unittest.TestCase):
    def test_version_145(self):
        self.assertIn('PARSER_VERSION = "1.56"', SRC)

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


class TestV146Pipeline(unittest.TestCase):
    """v1.46: конвейер страницы → скачивание → OCR без ожидания этапов."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()
        cls.root = ("https://forum.majestic-rp.ru/threads/"
                    "test-topic.1000000")

    # ---------- исходники ----------
    def test_stages_exist(self):
        for needle in ("img_download_queue = queue.Queue()",
                       "def img_download_worker():",
                       "img_pool_threads = [threading.Thread(target=img_download_worker, daemon=True) for _ in range(3)]",
                       "def prefetch_image_file(block: dict, ctx: dict) -> dict:"):
            self.assertIn(needle, SRC)

    def test_images_enqueued_per_page(self):
        self.assertIn("def _on_page(info):", SRC)
        self.assertIn("on_page=_on_page", SRC)
        self.assertIn("enqueue_images_for_post(", SRC)
        # картинки ставятся в очередь скачивания, а не сразу в OCR
        self.assertIn("img_download_queue.put(", SRC)

    def test_ocr_lock(self):
        self.assertIn("_OCR_ENGINE_LOCK = threading.RLock()", SRC)
        self.assertIn("with _OCR_ENGINE_LOCK:", SRC)

    def test_docs_and_links_immediate(self):
        self.assertIn("enqueue_docs_now(pg_docs", SRC)
        self.assertIn("enqueue_children_now(pg_forum", SRC)

    def test_dfs_links_first(self):
        self.assertIn("thread_queue.appendleft(", SRC)

    # ---------- функционал ----------
    def _page_html(self, num, total=3, next_num=None):
        def href(n):
            return self.root + "/" if n == 1 else f"{self.root}/page-{n}"
        nxt = (f'<a class="pageNav-jump pageNav-jump--next" href="{href(next_num)}">'
               f'Вперед</a>') if next_num else ""
        img = ('<div class="bbImageWrapper"><img data-url="https://img.example/'
               f'p{num}.png" alt="p{num}.png"></div>') if num == 2 else ""
        return (
            f'<html><body><nav class="pageNav">'
            f'<a href="{href(1)}">1</a><a href="{href(2)}">2</a>'
            f'<a href="{href(3)}">3</a>{nxt}'
            f'<input class="js-pageJumpPage" max="{total}" value="{num}"></nav>'
            f'<article class="message" data-content="post-{num}001">'
            f'<div class="message-body"><div class="bbWrapper">'
            f'<p>Страница {num}</p>{img}'
            f'<a href="{self.root}/page-9">лишняя</a>'
            f'</div></div></article></body></html>'
        )

    def test_on_page_called_for_each_page(self):
        pages = {}
        for n in range(1, 4):
            url = self.root + "/" if n == 1 else f"{self.root}/page-{n}"
            pages[url] = self._page_html(n, next_num=(n + 1 if n < 3 else None))

        class FakeHttp:
            def get(self, url, *a, **k):
                return pages.get(url.split("#")[0])

        seen = []

        def on_page(info):
            seen.append((info["page_num"], len(info["page_posts"]),
                         [b.get("type") for p in info["page_posts"]
                          for b in p.get("blocks", [])]))

        res = self.m.parse_thread_content(FakeHttp(), {"url": self.root + "/", "title": "T"},
                                          first_post_only=False, on_page=on_page)
        self.assertEqual([x[0] for x in seen], [1, 2, 3])
        self.assertEqual(res["posts"][0]["post_id"], "post-1001")
        # на 2-й странице есть картинка — колбэк получает её сразу
        self.assertIn("image", seen[1][2])

    def test_on_page_stop(self):
        pages = {self.root + "/": self._page_html(1, next_num=2),
                 self.root + "/page-2": self._page_html(2, next_num=3)}

        class FakeHttp:
            def get(self, url, *a, **k):
                return pages.get(url.split("#")[0])

        calls = []
        self.m.parse_thread_content(FakeHttp(), {"url": self.root + "/", "title": "T"},
                                    first_post_only=False,
                                    on_page=lambda info: calls.append(info["page_num"]) or True)
        self.assertEqual(calls, [1])

    def test_prefetch_downloads_without_ocr(self):
        import base64
        import tempfile
        # 1x1 PNG
        png = base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")
        calls = []

        def fetcher(url, proxy_url=""):
            calls.append(url)
            return png, "test"

        with tempfile.TemporaryDirectory() as td:
            ctx = {"images_dir": Path(td), "fetcher": fetcher}
            st = self.m.prefetch_image_file({"src": "https://img.example/a.png"}, ctx)
            self.assertEqual(st["status"], "ready")
            self.assertTrue(Path(st["img_path"]).is_file())
            self.assertEqual(Path(st["img_path"]).read_bytes(), png)
            # OCR не запускался: кэша распознавания нет
            self.assertFalse(list(Path(td).glob("*.v143.txt")))
            # повторный вызов — без повторного скачивания
            st2 = self.m.prefetch_image_file({"src": "https://img.example/a.png"}, ctx)
            self.assertEqual(st2["status"], "ready")
            self.assertEqual(len(calls), 1)

    def test_prefetch_dead_on_failure(self):
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            ctx = {"images_dir": Path(td), "fetcher": lambda *a, **k: None,
                   "cookies": []}
            # подменяем сетевой fallback, чтобы тест не ходил в интернет
            old = self.m._download_image_bytes
            self.m._download_image_bytes = lambda *a, **k: None
            try:
                st = self.m.prefetch_image_file({"src": "https://img.example/bad.png"}, ctx)
            finally:
                self.m._download_image_bytes = old
            self.assertEqual(st["status"], "dead")
            self.assertTrue(list(Path(td).glob("*.dead")))


class TestV146OcrPreservation(unittest.TestCase):
    """Конвейер не должен затирать OCR, дописанный фоновыми потоками."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def _post(self, pending=True):
        return {"post_id": "post-1", "blocks": [
            {"type": "paragraph", "text": "x"},
            {"type": "spoiler", "blocks": [
                {"type": "image", "src": "https://img/1.png",
                 "ocr_text": None if pending else "", "ocr_pending": pending}]},
        ]}

    def test_merge_ocr_into_posts(self):
        posts = [self._post(pending=True)]
        payload = {"posts": [{"post_id": "post-1", "blocks": [
            {"type": "paragraph", "text": "x"},
            {"type": "spoiler", "blocks": [
                {"type": "image", "src": "https://img/1.png", "ocr_text": "РАСПОЗНАНО"}]},
        ]}]}
        moved = self.m.merge_ocr_into_posts(posts, payload)
        self.assertEqual(moved, 1)
        img = posts[0]["blocks"][1]["blocks"][0]
        self.assertEqual(img["ocr_text"], "РАСПОЗНАНО")
        self.assertNotIn("ocr_pending", img)

    def test_merge_ocr_ignores_other_posts(self):
        posts = [self._post(pending=True)]
        payload = {"posts": [{"post_id": "post-2", "blocks": [
            {"type": "image", "src": "https://img/1.png", "ocr_text": "ЧУЖОЙ"}]}]}
        self.assertEqual(self.m.merge_ocr_into_posts(posts, payload), 0)
        self.assertIsNone(posts[0]["blocks"][1]["blocks"][0]["ocr_text"])

    def test_merge_ocr_does_not_overwrite(self):
        posts = [self._post(pending=True)]
        posts[0]["blocks"][1]["blocks"][0]["ocr_text"] = "СВОЙ"
        payload = {"posts": [{"post_id": "post-1", "blocks": [
            {"type": "spoiler", "blocks": [
                {"type": "image", "src": "https://img/1.png", "ocr_text": "НОВЫЙ"}]}]}]}
        self.assertEqual(self.m.merge_ocr_into_posts(posts, payload), 0)
        self.assertEqual(posts[0]["blocks"][1]["blocks"][0]["ocr_text"], "СВОЙ")


class TestV146RequestDelay(unittest.TestCase):
    """v1.46.1: настраиваемая пауза перед запросом к форуму."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def test_defaults(self):
        http = self.m.HttpClient()
        self.assertEqual(http.page_delay_min, self.m.PAGE_DELAY_MIN)
        self.assertEqual(http.page_delay_max, self.m.PAGE_DELAY_MAX)

    def test_apply(self):
        http = self.m.HttpClient()
        a, b = http.apply_request_delays(1, 2)
        self.assertEqual((a, b), (1.0, 2.0))
        self.assertEqual(http.page_delay_min, 1.0)
        self.assertEqual(http.page_delay_max, 2.0)
        # быстрый путь ~40%
        self.assertAlmostEqual(http.fast_delay_min, 0.4)
        self.assertAlmostEqual(http.fast_delay_max, 0.8)

    def test_swap_and_clamp(self):
        http = self.m.HttpClient()
        a, b = http.apply_request_delays(9, 2)
        self.assertEqual((a, b), (2.0, 9.0))
        a, b = http.apply_request_delays(-5, 999)
        self.assertEqual(a, 0.0)
        self.assertEqual(b, 180.0)

    def test_bad_values_fallback(self):
        http = self.m.HttpClient()
        a, b = http.apply_request_delays("abc", None)
        self.assertEqual((a, b), (self.m.PAGE_DELAY_MIN, self.m.PAGE_DELAY_MAX))

    def test_ui_and_config(self):
        # v1.52: скорость задаётся в отдельном окне и хранится в config["speed"]
        self.assertIn('"speed": dict(cfg)', SRC)
        self.assertIn("class SpeedWindow", SRC)
        self.assertIn("def _show_speed_window", SRC)
        self.assertIn("apply_speed_raw", SRC)
        self.assertIn("random.uniform(self.page_delay_min, self.page_delay_max)", SRC)
        self.assertIn("random.uniform(self.fast_delay_min, self.fast_delay_max)", SRC)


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




class TestV147OcrLab(unittest.TestCase):
    """v1.47: профиль OCR, метрика сходства и лаборатория калибровки."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def setUp(self):
        import shutil
        import tempfile

        self._shutil = shutil
        self.tmp = tempfile.mkdtemp(prefix="ocrlab_")
        self._old_root = self.m.SERVERS_ROOT
        self.m.SERVERS_ROOT = Path(self.tmp)
        self.m._OCR_PROFILE_CACHE["mtime"] = None
        self.m._OCR_PROFILE_CACHE["profile"] = None

    def tearDown(self):
        self.m.SERVERS_ROOT = self._old_root
        self.m._OCR_PROFILE_CACHE["mtime"] = None
        self.m._OCR_PROFILE_CACHE["profile"] = None
        self._shutil.rmtree(self.tmp, ignore_errors=True)

    # ── профиль ──
    def test_defaults(self):
        prof = self.m.load_ocr_profile()
        self.assertEqual(prof["engine"], "easyocr")
        self.assertIn("proc", prof["passes"])
        self.assertEqual(prof["easyocr"]["allowlist"], "with_space")
        # профиля на диске ещё нет — файл не создаётся при чтении
        self.assertFalse((Path(self.tmp) / self.m.OCR_PROFILE_FILE).exists())

    def test_save_and_load_roundtrip(self):
        prof = self.m.load_ocr_profile()
        prof["name"] = "test-profile"
        prof["easyocr"]["link_threshold"] = 0.77
        prof["preprocess"]["upscale"] = 2.5
        path = self.m.save_ocr_profile(prof)
        self.assertTrue(path.is_file())

        loaded = self.m.load_ocr_profile(force=True)
        self.assertEqual(loaded["name"], "test-profile")
        self.assertAlmostEqual(loaded["easyocr"]["link_threshold"], 0.77)
        self.assertAlmostEqual(loaded["preprocess"]["upscale"], 2.5)
        # отсутствующие ключи дополняются дефолтами
        self.assertIn("min_conf", loaded["easyocr"])

    def test_allowlist_modes(self):
        # v1.47: пробел обязателен, иначе текст склеивается
        self.assertIn(" ", self.m.OCR_ALLOWLIST_WITH_SPACE)
        self.assertNotIn(" ", self.m.OCR_ALLOWLIST_NO_SPACE)
        self.assertEqual(self.m.ocr_allowlist({"easyocr": {"allowlist": "with_space"}}),
                         self.m.OCR_ALLOWLIST_WITH_SPACE)
        self.assertEqual(self.m.ocr_allowlist({"easyocr": {"allowlist": "no_space"}}),
                         self.m.OCR_ALLOWLIST_NO_SPACE)
        self.assertIsNone(self.m.ocr_allowlist({"easyocr": {"allowlist": "none"}}))
        params = self.m.ocr_readtext_params(self.m.load_ocr_profile())
        self.assertNotIn("min_conf", params)
        self.assertIn(" ", params["allowlist"])

    # ── метрика ──
    def test_normalize(self):
        self.assertEqual(self.m.normalize_ocr_text("  Ёлка,  ДОМ!\n"), "елка дом")

    def test_similarity_exact_and_glued(self):
        ref = "ОФИС ГЕНЕРАЛЬНОГО ПРОКУРОРА"
        self.assertGreater(self.m.ocr_similarity(ref, ref), 0.99)
        glued = "ОФИСАГЕНЕРАЛЬНОГОПРОКУРОРА"
        self.assertLess(self.m.ocr_similarity(ref, glued), 0.7)
        self.assertGreater(self.m.ocr_similarity(ref, ""), 0.0 - 1)  # не падает
        self.assertEqual(self.m.ocr_similarity(ref, ""), 0.0)

    def test_variants_include_space_fix(self):
        variants = self.m.ocr_lab_variants(self.m.load_ocr_profile())
        names = [n for n, _ in variants]
        self.assertGreaterEqual(len(variants), 8)
        self.assertTrue(any("allowlist" in n for n in names))
        self.assertTrue(any("Tesseract" in n for n in names))
        for _name, prof in variants:
            self.assertIn("preprocess", prof)
            self.assertIn("easyocr", prof)

    # ── предобработка по параметрам ──
    def test_preprocess_opts(self):
        try:
            from PIL import Image
        except Exception:
            self.skipTest("Pillow не установлен")
        img = Image.new("RGB", (300, 300), "white")
        out, applied = self.m._ocr_preprocess_image(
            img, {"upscale": 1.0, "contrast": 1.0, "sharpness": 1.0,
                  "median3": False, "border": 0, "exif": False})
        self.assertEqual(out.size, (300, 300))
        out2, _ = self.m._ocr_preprocess_image(
            img, {"upscale": 2.0, "contrast": 1.0, "sharpness": 1.0,
                  "median3": False, "border": 10, "exif": False})
        self.assertEqual(out2.size, (620, 620))

    def test_preprocess_invert(self):
        try:
            from PIL import Image
        except Exception:
            self.skipTest("Pillow не установлен")
        img = Image.new("RGB", (60, 60), "white")
        out, applied = self.m._ocr_preprocess_image(
            img, {"invert": True, "invert_auto": False, "upscale": 1.0,
                  "contrast": 1.0, "sharpness": 1.0, "median3": False,
                  "border": 0, "exif": False})
        self.assertIn("invert", applied)
        self.assertLess(out.convert("L").getpixel((0, 0)), 10)

    def test_image_bytes_empty(self):
        diag = {}
        self.assertEqual(self.m._ocr_image_bytes(b"", diag=diag), "")
        self.assertEqual(diag["error"], "no_data")

    def test_image_bytes_broken(self):
        diag = {}
        self.assertEqual(self.m._ocr_image_bytes(b"not-an-image", diag=diag), "")
        self.assertTrue(str(diag.get("error", "")).startswith("pil_open_failed"))

    def test_readtext_uses_profile_and_keeps_spaces(self):
        """Параметры профиля доходят до readtext, пробел не вырезается allowlist."""
        try:
            import numpy as np
        except Exception:
            self.skipTest("numpy не установлен")

        class FakeReader:
            def __init__(self):
                self.kwargs = None

            def readtext(self, img, **kw):
                self.kwargs = kw
                return [([[0, 0], [120, 0], [120, 20], [0, 20]],
                         "ОФИС ГЕНЕРАЛЬНОГО", 0.90),
                        ([[0, 30], [120, 30], [120, 50], [0, 50]],
                         "ПРОКУРОРА", 0.80)]

        prof = self.m.load_ocr_profile()
        prof["easyocr"]["link_threshold"] = 0.66
        reader = FakeReader()
        text, conf, n = self.m._ocr_readtext(
            reader, np.zeros((60, 140, 3), dtype=np.uint8),
            params=self.m.ocr_readtext_params(prof))
        self.assertIn(" ", reader.kwargs["allowlist"])
        self.assertAlmostEqual(reader.kwargs["link_threshold"], 0.66)
        self.assertEqual(n, 2)
        self.assertEqual(text.replace("\n", " "), "ОФИС ГЕНЕРАЛЬНОГО ПРОКУРОРА")
        self.assertGreater(conf, 0.8)

    def test_image_bytes_applies_profile_passes(self):
        """Профиль управляет проходами и параметрами readtext в основном OCR."""
        try:
            import io
            import numpy  # noqa: F401
            from PIL import Image
        except Exception:
            self.skipTest("Pillow/numpy не установлены")

        buf = io.BytesIO()
        Image.new("RGB", (200, 100), "white").save(buf, format="PNG")
        captured = []

        class FakeReader:
            def readtext(self, img, **kw):
                captured.append(kw)
                return [([[0, 0], [60, 0], [60, 12], [0, 12]], "ТЕСТ ТЕКСТ", 0.90)]

        old_getter = self.m._get_ocr_reader
        self.m._get_ocr_reader = lambda: FakeReader()
        try:
            prof = self.m.load_ocr_profile()
            prof["passes"] = ["proc", "orig"]
            diag = {}
            text = self.m._ocr_image_bytes(buf.getvalue(), diag=diag, profile=prof)
        finally:
            self.m._get_ocr_reader = old_getter

        self.assertEqual(text.strip(), "ТЕСТ ТЕКСТ")
        self.assertEqual(len(captured), 2)          # ровно проходы из профиля
        self.assertIn(" ", captured[0]["allowlist"])
        self.assertIn("proc", diag.get("passes", ""))
        self.assertIn("orig", diag.get("passes", ""))
        self.assertEqual(diag.get("engine"), "EasyOCR")

    def test_aggregate_scores(self):
        results = [
            ("a.jpg", "вар A", "текст", 0.90, 2.0, 100, {}, 0.10, 0.20),
            ("b.jpg", "вар A", "текст", 0.70, 4.0, 90, {}, 0.20, 0.30),
            ("c.jpg", "вар A", "текст", None, 1.0, 0, {}, None, None),  # без эталона
            ("a.jpg", "вар B", "текст", 0.50, 1.0, 50, {}, 0.40, 0.60),
            ("b.jpg", "вар B", "текст", 0.60, 1.0, 50, {}, 0.30, 0.50),
            ("c.jpg", "вар B", "текст", 0.40, 1.0, 50, {}, 0.50, 0.70),
        ]
        ranked = self.m.ocr_aggregate_scores(results)
        self.assertEqual([r["name"] for r in ranked], ["вар A", "вар B"])
        self.assertAlmostEqual(ranked[0]["score"], 0.80)
        self.assertEqual(ranked[0]["n"], 2)               # только 2 с эталоном
        self.assertAlmostEqual(ranked[0]["cer"], 0.15)
        self.assertAlmostEqual(ranked[0]["wer"], 0.25)
        self.assertAlmostEqual(ranked[1]["score"], 0.50)
        self.assertEqual(ranked[1]["n"], 3)
        self.assertEqual(self.m.ocr_aggregate_scores([]), [])

    def test_error_rates(self):
        ref = "ОФИС ГЕНЕРАЛЬНОГО ПРОКУРОРА"
        self.assertEqual(self.m.ocr_error_rates(ref, ref), (0.0, 0.0))
        cer, wer = self.m.ocr_error_rates(ref, "ОФИСАГЕНЕРАЛЬНОГОПРОКУРОРА")
        self.assertGreater(cer, 0.05)
        self.assertGreaterEqual(wer, 2 / 3)   # два слова из трёх не совпали
        # пустой эталон/результат не роняют расчёт
        self.assertEqual(self.m.ocr_error_rates("", ""), (0.0, 0.0))
        self.assertEqual(self.m.ocr_error_rates("", "текст"), (1.0, 1.0))

    def test_clipboard_shortcuts(self):
        """v1.47.1: Ctrl+C/V работают при русской раскладке."""
        lab = self.m.OcrLabWindow
        self.assertEqual(lab._CLIP_KEYS.get("v"), "paste")
        self.assertEqual(lab._CLIP_KEYS.get("c"), "copy")
        self.assertEqual(lab._CLIP_KEYS.get("x"), "cut")
        self.assertEqual(lab._CLIP_KEYS.get("a"), "select_all")
        # кириллические keysym'ы русской раскладки
        self.assertEqual(lab._CLIP_KEYS.get("cyrillic_em"), "paste")   # М
        self.assertEqual(lab._CLIP_KEYS.get("cyrillic_es"), "copy")    # С
        self.assertEqual(lab._CLIP_KEYS.get("cyrillic_che"), "cut")    # Ч
        self.assertEqual(lab._CLIP_KEYS.get("cyrillic_ef"), "select_all")  # Ф
        # Windows VK-коды не зависят от раскладки
        self.assertEqual(lab._CLIP_VK.get(86), "paste")
        self.assertEqual(lab._CLIP_VK.get(67), "copy")
        for frag in ("_bind_clipboard", "<Shift-Insert>", "<Control-Insert>",
                     "Копировать   Ctrl+C", "Вставить     Ctrl+V",
                     "action.capitalize()"):
            self.assertIn(frag, SRC)

    def test_clip_action_generates_events(self):
        class FakeWidget:
            def __init__(self):
                self.events = []
                self.selected = None

            def event_generate(self, ev):
                self.events.append(ev)

            def selection_range(self, a, b):
                self.selected = (a, b)

            def icursor(self, pos):
                pass

        w = FakeWidget()
        self.assertEqual(self.m.OcrLabWindow._clip_action(None, w, "paste"), "break")
        self.assertEqual(w.events, ["<<Paste>>"])
        self.m.OcrLabWindow._clip_action(None, w, "copy")
        self.assertEqual(w.events[-1], "<<Copy>>")
        self.m.OcrLabWindow._clip_action(None, w, "select_all")
        self.assertEqual(w.selected, (0, "end"))

    # ── v1.48: параллельный авто-поиск ──
    def test_random_profile_in_ranges(self):
        import random as _r
        rng = _r.Random(1234)
        prof = self.m.ocr_random_profile(self.m.load_ocr_profile(), rng)
        pre, eo = prof["preprocess"], prof["easyocr"]
        self.assertIn(pre["upscale"], self.m.OCR_SEARCH_UPSCALES)
        self.assertIn(pre["border"], self.m.OCR_SEARCH_BORDERS)
        for key in ("contrast", "sharpness"):
            lo, hi = self.m.OCR_SEARCH_RANGES[key]
            self.assertGreaterEqual(pre[key], lo)
            self.assertLessEqual(pre[key], hi)
        for key in self.m.OCR_SEARCH_NUM_KEYS:
            lo, hi = self.m.OCR_SEARCH_RANGES[key]
            self.assertGreaterEqual(eo[key], lo)
            self.assertLessEqual(eo[key], hi)
        self.assertIn(eo["allowlist"], ("with_space", "no_space", "none"))
        self.assertIn(prof["engine"], ("easyocr", "tesseract"))
        self.assertTrue(prof["passes"])

    def test_mutate_profile_keeps_structure(self):
        import random as _r
        rng = _r.Random(7)
        base = self.m.load_ocr_profile()
        for _ in range(50):
            prof = self.m.ocr_mutate_profile(base, rng)
            self.assertIn("preprocess", prof)
            self.assertIn("easyocr", prof)
            self.assertIn("passes", prof)
            lo, hi = self.m.OCR_SEARCH_RANGES["link_threshold"]
            self.assertGreaterEqual(prof["easyocr"]["link_threshold"], lo)
            self.assertLessEqual(prof["easyocr"]["link_threshold"], hi)

    def test_describe_profile(self):
        desc = self.m.ocr_describe_profile(self.m.load_ocr_profile())
        self.assertIn("eng=easyocr", desc)
        self.assertIn("al=with_space", desc)
        self.assertIn("p=proc", desc)
        self.assertIn("m3=", desc)
        self.assertLess(len(desc), 160)

    def test_mutation_never_returns_same_profile(self):
        """v1.52: мутация обязана менять набор — иначе это выброшенный прогон."""
        import random as _r
        rng = _r.Random(11)
        cur = self.m.load_ocr_profile()
        for _ in range(300):
            nxt = self.m.ocr_mutate_profile(cur, rng)
            self.assertNotEqual(self.m.ocr_profile_fingerprint(nxt),
                                self.m.ocr_profile_fingerprint(cur))
            cur = nxt

    def test_fingerprint_ignores_name_and_calibration(self):
        import copy as _c
        base = self.m.load_ocr_profile()
        other = _c.deepcopy(base)
        other["name"] = "live: другое имя"
        other["calibration"] = {"score": 0.5, "live": True}
        self.assertEqual(self.m.ocr_profile_fingerprint(base),
                         self.m.ocr_profile_fingerprint(other))

    def test_parallel_search_reaches_target(self):
        """Контроллер+воркеры: находят вариант 100 % и останавливаются сами."""
        import queue as _q
        import threading as _th
        import time as _time
        import types as _types
        import random as _r

        ref = "ОФИС ГЕНЕРАЛЬНОГО ПРОКУРОРА"
        subset = [{"path": f"/tmp/img{i}.png", "ref": ref} for i in range(3)]

        class FakeLab:
            def __init__(self):
                self._search_stop = _th.Event()
                self._search_q = _q.Queue()
                self._search_res = _q.Queue()
                self._img_cache = {it["path"]: b"img" for it in subset}
                self._search_t0 = _time.time()
                self.rows = []
                self.finished = []
                self.errors = []
                self.v_target = _types.SimpleNamespace(get=lambda: "99")

            def after(self, _delay, fn):
                fn()

            def _search_row(self, cid, cand, best=False, mean=None, partial=False):
                self.rows.append((cid, best, mean))

            def _search_progress(self, *a, **k):
                pass

            def _search_finished(self, best, attempts, images):
                self.finished.append((best, attempts, images))

            def _apply_live_best(self, prof, mean, cid=None):
                pass

            def _error(self, msg):
                self.errors.append(msg)

        fake = FakeLab()
        old_ocr = self.m._ocr_image_bytes
        old_rng = self.m.random.Random

        def fake_ocr(data, diag=None, profile=None):
            # v1.52: качество растёт монотонно вместе с link_threshold —
            # пошаговому подъёму есть за что цепляться.
            lt = float(((profile or {}).get("easyocr") or {}).get("link_threshold", 0.3))
            extra = int(round(max(0.0, 0.5 - lt) * 20))
            return ref + " Х" * extra

        self.m._ocr_image_bytes = fake_ocr
        self.m.random.Random = lambda *a, **k: old_rng(42)
        try:
            workers = [_th.Thread(target=self.m.OcrLabWindow._search_worker, args=(fake,),
                                  daemon=True) for _ in range(2)]
            for w in workers:
                w.start()
            self.m.OcrLabWindow._search_controller(
                fake, subset, self.m.load_ocr_profile(), self.m.load_ocr_profile(),
                0.99, 40, 2)
            fake._search_stop.set()
            fake._search_q.put(None)
            for w in workers:
                w.join(timeout=2.0)
        finally:
            self.m._ocr_image_bytes = old_ocr
            self.m.random.Random = old_rng

        self.assertFalse(fake.errors)
        self.assertEqual(len(fake.finished), 1)
        best, attempts, images = fake.finished[0]
        self.assertIsNotNone(best)
        self.assertGreaterEqual(best["mean"], 0.99)
        self.assertEqual(images, 3)
        self.assertGreater(attempts, 0)
        self.assertTrue(any(r[1] for r in fake.rows))   # есть строка «★ ЛУЧШИЙ»

    def test_parallel_search_honours_limit(self):
        import queue as _q
        import threading as _th
        import time as _time
        import types as _types

        subset = [{"path": f"/tmp/b{i}.png", "ref": "ТЕКСТ"} for i in range(2)]

        class FakeLab:
            def __init__(self):
                self._search_stop = _th.Event()
                self._search_q = _q.Queue()
                self._search_res = _q.Queue()
                self._img_cache = {it["path"]: b"img" for it in subset}
                self._search_t0 = _time.time()
                self.rows = []
                self.finished = []
                self.v_target = _types.SimpleNamespace(get=lambda: "100")

            def after(self, _delay, fn):
                fn()

            def _search_row(self, cid, cand, best=False, mean=None, partial=False):
                self.rows.append((cid, best, mean))

            def _search_progress(self, *a, **k):
                pass

            def _search_finished(self, best, attempts, images):
                self.finished.append((best, attempts, images))

            def _apply_live_best(self, prof, mean, cid=None):
                pass

            def _error(self, msg):
                raise AssertionError(msg)

        fake = FakeLab()
        old_ocr = self.m._ocr_image_bytes

        def fake_ocr(data, diag=None, profile=None):
            return "СОВСЕМ ДРУГОЙ ТЕКСТ"

        self.m._ocr_image_bytes = fake_ocr
        try:
            w = _th.Thread(target=self.m.OcrLabWindow._search_worker, args=(fake,), daemon=True)
            w.start()
            self.m.OcrLabWindow._search_controller(
                fake, subset, self.m.load_ocr_profile(), self.m.load_ocr_profile(),
                1.0, 6, 1)
            fake._search_stop.set()
            fake._search_q.put(None)
            w.join(timeout=2.0)
        finally:
            self.m._ocr_image_bytes = old_ocr

        self.assertEqual(len(fake.finished), 1)
        best, attempts, _images = fake.finished[0]
        self.assertIsNotNone(best)
        self.assertLessEqual(attempts, 6)
        self.assertLess(best["mean"], 0.99)

    def test_live_apply_saves_profile(self):
        """v1.49: новый лучший вариант сразу становится рабочим профилем."""
        class FakeVar:
            def __init__(self, v):
                self.v = v

            def get(self):
                return self.v

        class FakeLabel:
            def configure(self, **k):
                pass

        fake = object.__new__(self.m.OcrLabWindow)
        fake.v_apply_now = FakeVar(True)
        fake.lbl_profile = FakeLabel()
        fake._profile_to_fields = lambda prof: None
        fake._log = lambda msg: None
        fake._mirror_to_config = lambda prof: None

        prof = self.m.load_ocr_profile()
        prof["easyocr"]["link_threshold"] = 0.71
        self.m.OcrLabWindow._apply_live_best(fake, prof, 0.97, 3)

        saved = self.m.load_ocr_profile(force=True)
        self.assertAlmostEqual(saved["calibration"]["score"], 0.97)
        self.assertTrue(saved["calibration"]["live"])
        self.assertAlmostEqual(saved["easyocr"]["link_threshold"], 0.71)

        # галочка выключена — профиль не перезаписывается
        fake.v_apply_now = FakeVar(False)
        prof2 = self.m.load_ocr_profile()
        prof2["easyocr"]["link_threshold"] = 0.11
        self.m.OcrLabWindow._apply_live_best(fake, prof2, 0.50, 4)
        saved2 = self.m.load_ocr_profile(force=True)
        self.assertAlmostEqual(saved2["easyocr"]["link_threshold"], 0.71)

    def test_search_scores_mean_over_all_images(self):
        """v1.52: показатель варианта — среднее по ВСЕМ картинкам, не по одной."""
        import queue as _q
        import threading as _th
        import time as _time
        import types as _types

        ref = "ОФИС ГЕНЕРАЛЬНОГО ПРОКУРОРА"
        subset = [{"path": f"/tmp/m{i}.png", "ref": ref} for i in range(4)]

        class FakeLab:
            def __init__(self):
                self._search_stop = _th.Event()
                self._search_q = _q.Queue()
                self._search_res = _q.Queue()
                self._img_cache = {it["path"]: f"img{i}".encode()
                                   for i, it in enumerate(subset)}
                self._search_t0 = _time.time()
                self.rows = []
                self.finished = []
                self.v_target = _types.SimpleNamespace(get=lambda: "99")

            def after(self, _delay, fn):
                fn()

            def _search_row(self, cid, cand, best=False, mean=None, partial=False):
                self.rows.append((cid, best, mean, partial))

            def _search_progress(self, *a, **k):
                pass

            def _search_finished(self, best, attempts, images):
                self.finished.append((best, attempts, images))

            def _apply_live_best(self, prof, mean, cid=None):
                pass

            def _error(self, msg):
                raise AssertionError(msg)

        fake = FakeLab()
        old_ocr = self.m._ocr_image_bytes

        def fake_ocr(data, diag=None, profile=None):
            # только первая картинка распознана идеально, остальные — нет
            return ref if data == b"img0" else "СОВСЕМ ДРУГОЙ ТЕКСТ"

        self.m._ocr_image_bytes = fake_ocr
        try:
            w = _th.Thread(target=self.m.OcrLabWindow._search_worker, args=(fake,), daemon=True)
            w.start()
            self.m.OcrLabWindow._search_controller(
                fake, subset, self.m.load_ocr_profile(), self.m.load_ocr_profile(),
                0.99, 3, 2)
            fake._search_stop.set()
            fake._search_q.put(None)
            w.join(timeout=2.0)
        finally:
            self.m._ocr_image_bytes = old_ocr

        best, attempts, images = fake.finished[0]
        self.assertEqual(images, 4)
        # среднее по 4 картинкам: одна идеальная, три плохих
        self.assertGreater(best["mean"], 0.25)
        self.assertLess(best["mean"], 0.60)     # не 1.0, как было бы по лучшей картинке
        self.assertTrue(any(r[3] for r in fake.rows))    # были промежуточные «⏳»

    def _run_search_with(self, standing, fake_ocr, limit=6, target=0.99, n=2):
        """Вспомогательный запуск контроллера с фейковым OCR."""
        import queue as _q
        import threading as _th
        import time as _time
        import types as _types

        ref = "ОФИС ГЕНЕРАЛЬНОГО ПРОКУРОРА"
        subset = [{"path": f"/tmp/s{i}.png", "ref": ref} for i in range(n)]

        class FakeLab:
            def __init__(self):
                self._search_stop = _th.Event()
                self._search_q = _q.Queue()
                self._search_res = _q.Queue()
                self._img_cache = {it["path"]: b"img" for it in subset}
                self._search_t0 = _time.time()
                self.rows = []
                self.finished = []
                self.live = []
                self.v_target = _types.SimpleNamespace(get=lambda: "99")

            def after(self, _delay, fn):
                fn()

            def _search_row(self, cid, cand, best=False, mean=None, partial=False):
                self.rows.append((cid, best, mean, copy.deepcopy(cand.get("prof"))))

            def _search_progress(self, *a, **k):
                pass

            def _search_finished(self, best, attempts, images):
                self.finished.append((best, attempts, images))

            def _apply_live_best(self, prof, mean, cid=None):
                self.live.append((cid, mean))

            def _error(self, msg):
                raise AssertionError(msg)

        fake = FakeLab()
        old_ocr = self.m._ocr_image_bytes
        self.m._ocr_image_bytes = fake_ocr
        try:
            w = _th.Thread(target=self.m.OcrLabWindow._search_worker, args=(fake,), daemon=True)
            w.start()
            self.m.OcrLabWindow._search_controller(
                fake, subset, standing, standing, target, limit, 2)
            fake._search_stop.set()
            fake._search_q.put(None)
            w.join(timeout=2.0)
        finally:
            self.m._ocr_image_bytes = old_ocr
        return fake

    def test_baseline_better_is_not_overwritten(self):
        """v1.52: если текущий профиль лучше найденных — ничего не перезаписываем."""
        ref = "ОФИС ГЕНЕРАЛЬНОГО ПРОКУРОРА"
        standing = self.m.load_ocr_profile()
        standing["easyocr"]["link_threshold"] = 0.95

        def fake_ocr(data, diag=None, profile=None):
            lt = float((profile or {}).get("easyocr", {}).get("link_threshold", 0.3))
            return ref if lt >= 0.9 else "ОФИСАГЕНЕРАЛЬНОГОПРОКУРОРА"

        fake = self._run_search_with(standing, fake_ocr, limit=6)

        best, attempts, images = fake.finished[0]
        self.assertAlmostEqual(best["mean"], 1.0, places=3)
        self.assertEqual(best["cid"], 0)          # победил текущий профиль
        self.assertEqual(fake.live, [])           # ничего не применяли/не писали
        self.assertTrue(any(r[0] == 0 for r in fake.rows))   # базовая строка есть

    def test_better_than_baseline_is_applied(self):
        """v1.52: вариант лучше базового — применяется; хуже — игнорируется."""
        ref = "ОФИС ГЕНЕРАЛЬНОГО ПРОКУРОРА"
        standing = self.m.load_ocr_profile()
        standing["easyocr"]["link_threshold"] = 0.20

        def fake_ocr(data, diag=None, profile=None):
            lt = float((profile or {}).get("easyocr", {}).get("link_threshold", 0.3))
            extra = int(round(max(0.0, 0.5 - lt) * 20))
            return ref + " Х" * extra

        fake = self._run_search_with(standing, fake_ocr, limit=300)

        best, _attempts, _images = fake.finished[0]
        self.assertGreater(best["mean"], 0.99)
        self.assertNotEqual(best["cid"], 0)
        self.assertTrue(fake.live)                # хотя бы одно применение
        self.assertGreater(fake.live[-1][1], 0.5)

    # ── v1.52: пошаговый подъём ──
    def test_step_param_moves_one_number(self):
        prof = self.m.load_ocr_profile()
        prof["preprocess"]["contrast"] = 1.10
        up = self.m.ocr_step_param(prof, "contrast", +1, 0.05)
        down = self.m.ocr_step_param(prof, "contrast", -1, 0.05)
        self.assertAlmostEqual(up["preprocess"]["contrast"], 1.15)
        self.assertAlmostEqual(down["preprocess"]["contrast"], 1.05)
        # остальные параметры не тронуты
        self.assertEqual(up["easyocr"], prof["easyocr"])
        self.assertEqual(up["preprocess"]["sharpness"],
                         prof["preprocess"]["sharpness"])

    def test_step_param_boundary_and_discrete(self):
        prof = self.m.load_ocr_profile()
        prof["preprocess"]["contrast"] = 1.8          # верх диапазона 0.9..1.8
        self.assertIsNone(self.m.ocr_step_param(prof, "contrast", +1, 0.05))
        prof["preprocess"]["upscale"] = 1.5
        self.assertEqual(self.m.ocr_step_param(prof, "upscale", +1)["preprocess"]["upscale"], 1.75)
        self.assertEqual(self.m.ocr_step_param(prof, "upscale", -1)["preprocess"]["upscale"], 1.25)
        prof["easyocr"]["allowlist"] = "with_space"
        self.assertEqual(self.m.ocr_step_param(prof, "allowlist", +1)["easyocr"]["allowlist"],
                         "no_space")
        prof["preprocess"]["median3"] = True
        self.assertFalse(self.m.ocr_step_param(prof, "median3", +1)["preprocess"]["median3"])

    def test_step_param_changes_exactly_one_parameter(self):
        base = self.m.load_ocr_profile()

        def leaves(prof):
            out = {}
            for sect in ("easyocr", "preprocess"):
                for k, v in (prof.get(sect) or {}).items():
                    out[f"{sect}.{k}"] = v
            out["engine"] = prof.get("engine")
            out["passes"] = tuple(prof.get("passes") or [])
            return out

        for key in self.m.OCR_HILL_ORDER:
            prof = self.m.ocr_step_param(base, key, +1, self.m.ocr_hill_step_size(key))
            if prof is None:
                continue
            a, b = leaves(base), leaves(prof)
            changed = [k for k in a if a[k] != b[k]]
            self.assertEqual(len(changed), 1, f"{key}: изменилось {changed}")

    def test_hill_search_moves_numbers_and_keeps_best(self):
        """Каждая проба — сдвиг одного параметра; хуже — откат, лучше — применение."""
        ref = "ОФИС ГЕНЕРАЛЬНОГО ПРОКУРОРА"
        standing = self.m.load_ocr_profile()
        standing["easyocr"]["link_threshold"] = 0.20

        def fake_ocr(data, diag=None, profile=None):
            lt = float((profile or {}).get("easyocr", {}).get("link_threshold", 0.3))
            extra = int(round(max(0.0, 0.5 - lt) * 20))
            return ref + " Х" * extra

        fake = self._run_search_with(standing, fake_ocr, limit=300)
        best, attempts, _images = fake.finished[0]
        self.assertGreater(attempts, 1)
        self.assertGreater(best["mean"], 0.99)
        self.assertGreater(best["prof"]["easyocr"]["link_threshold"], 0.30)
        self.assertTrue(fake.live)
        # средние у применённых вариантов только растут
        means = [m for _cid, m in fake.live]
        self.assertEqual(means, sorted(means))
        # профили проб реально отличаются числами
        lts = {round((p or {}).get("easyocr", {}).get("link_threshold", -1), 2)
               for _cid, _best, _mean, p in fake.rows if p}
        self.assertGreater(len(lts), 1)

    # ── исходники/UI ──
    def test_source_ui(self):
        self.assertIn('PARSER_VERSION = "1.56"', SRC)
        self.assertIn("class OcrLabWindow", SRC)
        self.assertIn("🔬 OCR-лаборатория", SRC)
        self.assertIn("def _show_ocr_lab", SRC)
        self.assertIn("Авто-калибровка", SRC)
        self.assertIn("применять лучший сразу", SRC)
        self.assertIn("_apply_live_best", SRC)
        self.assertIn("ocr_similarity", SRC)
        # v1.52: единое окно скорости + пауза между разделами
        self.assertIn("⏱ Скорость", SRC)
        self.assertIn('SPEED["topic_min"]', SRC)
        self.assertIn("self._apply_delay_settings(save=True, log=False)", SRC)
        # «Тихий режим» ×3 и потолок ×4 удалены
        self.assertNotIn("stealth_mult", SRC)
        self.assertNotIn("FAST_BACKOFF_MAX_MULT", SRC)



class TestV152Speed(unittest.TestCase):
    """v1.52: окно скорости, адаптивный темп и защита выбранных серверов."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def setUp(self):
        self._saved = dict(self.m.SPEED)

    def tearDown(self):
        self.m.apply_speed_raw(self._saved)

    # ── настройки скорости ───────────────────────────────────
    def test_normalize_clamps_and_swaps(self):
        cfg = self.m.normalize_speed({
            "request_min": 5, "request_max": 1,
            "page_min": 10, "page_max": 2,
            "topic_min": -3, "topic_max": 4,
            "adaptive_step": 9, "adaptive_backoff": -1,
            "adaptive_ok_run": 0,
        })
        self.assertEqual((cfg["request_min"], cfg["request_max"]), (1.0, 5.0))
        self.assertEqual((cfg["page_min"], cfg["page_max"]), (2.0, 10.0))
        self.assertEqual((cfg["topic_min"], cfg["topic_max"]), (0.0, 4.0))
        self.assertLessEqual(cfg["adaptive_step"], 0.5)
        self.assertGreaterEqual(cfg["adaptive_backoff"], 0.01)
        self.assertEqual(cfg["adaptive_ok_run"], 1)

    def test_apply_speed_raw_updates_global(self):
        self.m.apply_speed_raw({"request_min": 2, "request_max": 3,
                                "page_min": 4, "page_max": 5,
                                "topic_min": 6, "topic_max": 7})
        self.assertEqual(self.m.SPEED["request_min"], 2.0)
        self.assertEqual(self.m.SPEED["topic_max"], 7.0)

    def test_limiter_accelerates_and_backs_off(self):
        self.m.apply_speed_raw({"request_min": 1.0, "request_max": 4.0,
                                "adaptive": True, "adaptive_step": 0.1,
                                "adaptive_backoff": 0.2, "adaptive_ok_run": 2})
        rate = self.m._RateLimiter()
        self.assertAlmostEqual(rate.interval(), 4.0)   # старт — осторожный
        rate.report(True)
        rate.report(True)                              # серия успехов → быстрее
        fast = rate.interval()
        self.assertLess(fast, 4.0)
        rate.report(False)                             # блокировка → откат
        self.assertGreater(rate.interval(), fast)
        self.assertLessEqual(rate.interval(), 4.0)

    def test_limiter_manual_mode_keeps_min(self):
        self.m.apply_speed_raw({"request_min": 1.5, "request_max": 3.0,
                                "adaptive": False})
        rate = self.m._RateLimiter()
        self.assertAlmostEqual(rate.interval(), 1.5)
        for _ in range(20):
            rate.report(True)
        self.assertAlmostEqual(rate.interval(), 1.5)

    # ── принадлежность серверу ───────────────────────────────
    def test_server_allowed_keeps_unknown_owner(self):
        """Регрессия: выбранный вручную раздел вне дерева сервера не блокируется."""
        m = self.m
        self.assertTrue(m.server_allowed("", ["https://f.ru/forums/a.1"]))
        self.assertTrue(m.server_allowed("https://f.ru/forums/a.1",
                                         ["https://f.ru/forums/a.1"]))
        self.assertFalse(m.server_allowed("https://f.ru/forums/b.2",
                                          ["https://f.ru/forums/a.1"]))
        self.assertTrue(m.server_allowed("https://f.ru/forums/b.2", []))

    def test_url_under_prefix(self):
        m = self.m
        self.assertTrue(m.url_under_prefix("https://f.ru/forums/a.1/threads/x.3/",
                                           "https://f.ru/forums/a.1"))
        self.assertFalse(m.url_under_prefix("https://f.ru/forums/b.2/",
                                            "https://f.ru/forums/a.1"))
        self.assertEqual(
            m.owner_server_url("https://f.ru/forums/a.1b.2/x",
                               ["https://f.ru/forums/a.1", "https://f.ru/forums/a.1b.2"]),
            "https://f.ru/forums/a.1b.2")

    def test_stage2_skips_nodes_of_unselected_server(self):
        m = self.m
        a = types.SimpleNamespace(url="https://f.ru/forums/a.1/", title="A", _tree_iid=None)
        b = types.SimpleNamespace(url="https://f.ru/forums/b.2/", title="B", _tree_iid=None)
        a_child = types.SimpleNamespace(url="https://f.ru/forums/a.1/sub.3/",
                                        title="A sub", _tree_iid="a-sub")
        b_child = types.SimpleNamespace(url="https://f.ru/forums/b.2/sub.4/",
                                        title="B sub", _tree_iid="b-sub")

        class Var:
            def get(self):
                return True

        class Tree:
            def parent(self, _iid):
                return ""

        fake = types.SimpleNamespace(
            _checks={"a-sub": Var(), "b-sub": Var()},
            _nmap={"a-sub": a_child, "b-sub": b_child},
            tree=Tree(),
            _server_root_nodes=lambda: [a, b],
            _is_anchor_node=lambda node: False,
        )
        fake._node_server_url = types.MethodType(m.App._node_server_url, fake)

        free = types.SimpleNamespace(url="https://f.ru/forums/obshchie-pravila.9/",
                                     title="Общие правила", _tree_iid="free")
        fake._checks["free"] = Var()
        fake._nmap["free"] = free

        selected = m.App._selected_nodes_for_stage2(fake, [a])
        self.assertEqual(sorted(n.title for n in selected), ["A sub", "Общие правила"])

    def test_stage2_source_has_scanner_guard(self):
        self.assertIn("сервер не выбран для обработки", SRC)
        self.assertIn("allowed_prefixes", SRC)
        self.assertIn("другой сервер — пропуск", SRC)


class TestV152AdaptiveSource(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def test_scanner_log_takes_one_argument(self):
        """Регрессия: Scanner.log — колбэк с одним аргументом, уровень не передаём."""
        import re
        for line in SRC.splitlines():
            if "self.log(" in line:
                self.assertIsNone(
                    re.search(r',\s*["\'](warn|info|ok|err|debug)["\']', line), line)

    def test_adaptive_has_no_hardcoded_multipliers(self):
        self.assertNotIn("×3", SRC)
        self.assertNotIn("×4", SRC)
        self.assertNotIn("Тихий режим", SRC)
        self.assertIn("adaptive_backoff", SRC)
        self.assertIn("def report(self, ok: bool)", SRC)



class TestV152ForumPagination(unittest.TestCase):
    """v1.52: раздел не должен ходить по кругу на последней странице."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def _html(self, num, total=3, next_href=None):
        links = "".join(
            (f'<span class="pageNav-page"><a href="https://f.ru/forums/sect.1/page-{n}">{n}</a></span>'
             if n > 1 else
             '<span class="pageNav-page"><a href="https://f.ru/forums/sect.1">1</a></span>')
            for n in range(1, total + 1))
        nxt = (f'<a class="pageNav-jump--next" href="{next_href}">Дальше</a>'
               if next_href else "")
        tpl = '<div data-page-url="https://f.ru/forums/sect.1/page-%page%"></div>'
        return f'<html><nav class="pageNav">{links}{nxt}</nav>{tpl}</html>'

    def _next(self, num, total=3, next_href=None, url=None):
        soup = self.m.BeautifulSoup(self._html(num, total, next_href), self.m.BS_PARSER)
        url = url or (f"https://f.ru/forums/sect.1/page-{num}" if num > 1
                      else "https://f.ru/forums/sect.1")
        return self.m.next_page_url(soup, url)

    def test_last_page_has_no_next(self):
        self.assertIsNone(self._next(3, url="https://f.ru/forums/sect.1/page-3"))

    def test_first_page_goes_to_second(self):
        nxt = self._next(1)
        self.assertTrue(nxt and nxt.endswith("/page-2"), nxt)

    def test_middle_page_goes_forward(self):
        nxt = self._next(2, url="https://f.ru/forums/sect.1/page-2")
        self.assertTrue(nxt and nxt.endswith("/page-3"), nxt)

    def test_scanner_pagination_stops_on_last_page(self):
        m = self.m
        old = dict(m.SPEED)
        m.apply_speed_raw({**old, "page_min": 0, "page_max": 0})
        pages = {
            "https://f.ru/forums/sect.1": self._html(
                1, next_href="https://f.ru/forums/sect.1/page-2"),
            "https://f.ru/forums/sect.1/page-2": self._html(
                2, next_href="https://f.ru/forums/sect.1/page-3"),
            "https://f.ru/forums/sect.1/page-3": self._html(3),
        }
        calls = []

        class FakeHttp:
            def get(self, url, **kw):
                calls.append(url)
                return pages.get(url)

        try:
            sc = m.Scanner.__new__(m.Scanner)
            sc.http = FakeHttp()
            sc.emitter = None
            sc.emitter_parent = None
            sc.abort = types.SimpleNamespace(is_set=lambda: False)
            sc.log = lambda s: None
            soup = m.BeautifulSoup(pages["https://f.ru/forums/sect.1"], m.BS_PARSER)
            m.Scanner._collect_thread_titles(
                sc, soup, "https://f.ru", "https://f.ru/forums/sect.1")
        finally:
            m.apply_speed_raw(old)

        # первая страница уже передана готовой — догружаются только 2 и 3
        self.assertEqual(len(calls), 2, calls)
        self.assertEqual(calls[-1], "https://f.ru/forums/sect.1/page-3")


class TestV152ForeignServer(unittest.TestCase):
    """v1.52: Этап 2 не должен уходить в сервер, не выбранный для обработки.

    Разделы XenForo живут по плоским URL (`/forums/slug.ID/`), поэтому
    принадлежность серверу по префиксу URL не определяется. Настоящая
    иерархия есть только в «хлебных крошках» страницы — по ним и считаем.
    """

    MEMPHIS = "https://f.ru/forums/memphis.1/"
    DETROIT = "https://f.ru/forums/detroit.2/"

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def _soup(self, crumbs, title=""):
        links = "".join(f'<li class="crumb"><a href="{u}">{u}</a></li>' for u in crumbs)
        return self.m.BeautifulSoup(
            f'<html><head><title>{title}</title></head><body>'
            f'<ul class="breadcrumb">{links}</ul></body></html>',
            self.m.BS_PARSER)

    # ── владелец страницы по крошкам ──────────────────────────
    def test_owner_from_page_uses_breadcrumbs(self):
        m = self.m
        soup = self._soup(["https://f.ru/",
                           self.DETROIT,
                           "https://f.ru/forums/iskovye-zayavleniya.1426/"])
        own = m.owner_from_page(soup, "https://f.ru/forums/iskovye-zayavleniya.1426/",
                                [self.MEMPHIS, self.DETROIT])
        self.assertEqual(m.norm_url(own), m.norm_url(self.DETROIT))

    def test_owner_from_page_is_empty_without_crumbs(self):
        """Нет крошек → владелец неизвестен (такой раздел не блокируем)."""
        m = self.m
        soup = self._soup([])
        self.assertEqual(
            m.owner_from_page(soup, "https://f.ru/forums/obshchie-pravila.9/",
                              [self.MEMPHIS, self.DETROIT]), "")

    def test_breadcrumb_urls_absolute(self):
        m = self.m
        soup = self.m.BeautifulSoup(
            '<ul class="breadcrumb"><li><a href="/">Форум</a></li>'
            '<li><a href="/forums/detroit.2/">Detroit</a></li></ul>',
            m.BS_PARSER)
        urls = [m.norm_url(u) for u in m.breadcrumb_urls(soup, "https://f.ru")]
        self.assertIn("https://f.ru/forums/detroit.2", urls)

    # ── DFS: чужой сервер не сканируется ──────────────────────
    def _scanner(self, pages, log):
        m = self.m

        class FakeHttp:
            def get(self, url, **kw):
                return pages.get(url, "")

        sc = m.Scanner.__new__(m.Scanner)
        sc.http = FakeHttp()
        sc.emitter = None
        sc.emitter_parent = None
        sc.abort = types.SimpleNamespace(is_set=lambda: False)
        sc.log = log.append
        sc.progress = lambda s: None
        sc.debug = lambda s: None
        sc.project_dir = Path(".")
        sc._visited = set()
        import threading
        sc._vlock = threading.Lock()
        sc.disappeared_selected_threads = []
        sc.new_threads_found = []
        sc.foreign_nodes = []
        sc._fetch_soup = lambda url, **kw: m.BeautifulSoup(pages.get(url, ""), m.BS_PARSER)
        self.collected = []
        sc._collect_thread_titles = (
            lambda *a, **kw: (self.collected.append(a[2] if len(a) > 2 else ""), [])[1]
        )
        return sc

    def test_scan_deep_skips_foreign_server_by_breadcrumbs(self):
        m = self.m
        root = m.Node(self.MEMPHIS, "Memphis")
        foreign = m.Node("https://f.ru/forums/iskovye-zayavleniya.1426/",
                         "Рассмотренные исковые заявления")
        root.children.append(foreign)

        pages = {
            self.MEMPHIS: str(self._soup(["https://f.ru/", self.MEMPHIS])),
            foreign.url: str(self._soup(["https://f.ru/", self.DETROIT, foreign.url])),
        }
        log = []
        sc = self._scanner(pages, log)
        old = dict(m.SPEED)
        m.apply_speed_raw({**old, "topic_min": 0, "topic_max": 0,
                           "page_min": 0, "page_max": 0})
        try:
            m.Scanner.scan_deep(
                sc, [root], owner_map={}, azb_map={},
                allowed_prefixes=[self.MEMPHIS],
                server_prefixes=[self.MEMPHIS, self.DETROIT])
        finally:
            m.apply_speed_raw(old)

        self.assertEqual(self.collected, [self.MEMPHIS],
                         "сканируется только выбранный сервер")
        self.assertTrue(any("другой сервер" in s for s in log), log)
        self.assertEqual(root.children, [], "чужой раздел вырезан из дерева")
        self.assertFalse(any("Рассмотренные исковые заявления" == n.title
                             for n in m.flatten_nodes([root])))

    def test_scan_deep_keeps_own_section(self):
        m = self.m
        root = m.Node(self.MEMPHIS, "Memphis")
        own = m.Node("https://f.ru/forums/iskovye-zayavleniya.1426/",
                     "Исковые заявления")
        root.children.append(own)

        pages = {
            self.MEMPHIS: str(self._soup(["https://f.ru/", self.MEMPHIS])),
            own.url: str(self._soup(["https://f.ru/", self.MEMPHIS, own.url])),
        }
        log = []
        sc = self._scanner(pages, log)
        old = dict(m.SPEED)
        m.apply_speed_raw({**old, "topic_min": 0, "topic_max": 0,
                           "page_min": 0, "page_max": 0})
        try:
            m.Scanner.scan_deep(
                sc, [root], owner_map={}, azb_map={},
                allowed_prefixes=[self.MEMPHIS],
                server_prefixes=[self.MEMPHIS, self.DETROIT])
        finally:
            m.apply_speed_raw(old)

        self.assertEqual(len(self.collected), 2, self.collected)
        self.assertIn(own.url, self.collected)
        self.assertEqual([n.title for n in root.children], ["Исковые заявления"])

    # ── Этап 1: категория не забирает чужие подразделы ─────────
    def test_find_subforums_stops_at_next_category(self):
        """Общий wrapper соседних категорий не должен давать дубли разделов."""
        m = self.m
        html = (
            '<div id="wrap">'
            '<a class="uix_categoryTitle" href="/#cat-1">Memphis</a>'
            '<div class="node"><div class="node-title">'
            '<a href="/forums/memphis.1/">Memphis</a></div></div>'
            '<a class="uix_categoryTitle" href="/#cat-2">Detroit</a>'
            '<div class="node"><div class="node-title">'
            '<a href="/forums/detroit.2/">Detroit</a></div></div>'
            '</div>'
        )
        soup = m.BeautifulSoup(html, m.BS_PARSER)
        cats = m.find_subforums(soup, "https://f.ru")
        self.assertEqual([c.title for c in cats], ["Memphis", "Detroit"])
        self.assertEqual([ch.url for ch in cats[0].children],
                         ["https://f.ru/forums/memphis.1"])
        self.assertEqual([ch.url for ch in cats[1].children],
                         ["https://f.ru/forums/detroit.2"])


class TestV153Pdf(unittest.TestCase):
    """v1.53: PDF собирается встроенным движком с настоящим текстовым слоем.

    Регрессия: прежний «аварийный» генератор писал CID-коды в шрифт без
    FontFile2 — в просмотрщике получались кракозябры, текст не копировался
    и не распознавался, а 4 pt превращались в 10 pt и 356 страниц.
    """

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def _text(self, n=400):
        return ("Статья 1. Проверка распознаваемости кириллицы в PDF. " * n)

    def _docx(self):
        m = self.m
        g = m.DocxGen()
        for i in range(40):
            g.add(f"Статья {i}. Проверка мелкого шрифта и кириллицы. " * 3)
        g.flatten()
        out = ROOT / "tests" / "_tmp_v154.docx"
        g.save(out)
        self.addCleanup(lambda: out.unlink(missing_ok=True))
        return out

    # ── встроенный движок ─────────────────────────────────────
    def test_pdf_has_cyrillic_text_layer(self):
        m = self.m
        out = Path("/tmp/_v154_layer.pdf")
        self.assertTrue(m.build_pdf_from_text(self._text(80), out, size=4))
        data = out.read_bytes()
        self.assertTrue(data.startswith(b"%PDF"))
        try:
            import pypdfium2 as pdfium
        except Exception:
            self.skipTest("pypdfium2 не установлен")
        pdf = pdfium.PdfDocument(str(out))
        page_text = pdf[0].get_textpage().get_text_range()
        self.assertIn("Статья", page_text)
        self.assertIn("распознаваемости", page_text)
        # раньше здесь были CID-коды вида \x04\x1e
        self.assertFalse(page_text.startswith("\x04"))
        out.unlink(missing_ok=True)

    def test_text_to_pdf_bytes_valid(self):
        m = self.m
        data = m.text_to_pdf_bytes(self._text(20), size=4)
        self.assertTrue(data.startswith(b"%PDF"))
        self.assertGreater(len(data), 1000)
        self.assertIn(b"/Count", data)

    def test_four_pt_is_more_compact_than_five(self):
        m = self.m
        text = self._text(3000)
        p4, p5 = Path("/tmp/_v153_4.pdf"), Path("/tmp/_v153_5.pdf")
        self.assertTrue(m.build_pdf_from_text(text, p4, size=4))
        self.assertTrue(m.build_pdf_from_text(text, p5, size=5))
        import re
        n4 = int(re.findall(rb"/Count (\d+)", p4.read_bytes())[-1])
        n5 = int(re.findall(rb"/Count (\d+)", p5.read_bytes())[-1])
        self.assertLess(n4, n5, (n4, n5))
        p4.unlink(missing_ok=True)
        p5.unlink(missing_ok=True)

    def test_convert_docx_builtin_reports_engine(self):
        m = self.m
        docx = self._docx()
        pdf = docx.with_suffix(".pdf")
        self.addCleanup(lambda: pdf.unlink(missing_ok=True))
        self.assertTrue(m.convert_docx_to_pdf(docx, pdf, engine="builtin"))
        self.assertEqual(m.last_pdf_engine(), "builtin")
        self.assertTrue(pdf.read_bytes().startswith(b"%PDF"))
        self.assertGreater(pdf.stat().st_size, 1000)

    def test_stale_pdf_is_not_taken_for_result(self):
        """Старый битый .pdf не должен «проходить» проверку после конвертации."""
        m = self.m
        docx = self._docx()
        pdf = docx.with_suffix(".pdf")
        pdf.write_bytes(b"not a pdf at all")
        self.addCleanup(lambda: pdf.unlink(missing_ok=True))
        self.assertTrue(m.convert_docx_to_pdf(docx, pdf, engine="builtin"))
        self.assertTrue(pdf.read_bytes().startswith(b"%PDF"))

    def test_pdf_presets(self):
        m = self.m
        self.assertEqual(m.PDF_PRESETS["compact"]["size"], 4.0)
        self.assertEqual(m.PDF_PRESETS["readable"]["size"], 5.0)
        self.assertEqual(m.PDF_PRESETS["ocr"]["columns"], 2)
        self.assertIn(m.PDF_ENGINE_DEFAULT, ("builtin", "word", "libreoffice", "auto"))

    def test_no_legacy_cid_font(self):
        """Прежний битый CID-шрифт без FontFile2 больше не генерируется."""
        self.assertNotIn("/CIDFontType2 /BaseFont /Arial", SRC)
        self.assertNotIn("max_chars = 95", SRC)
        self.assertIn("charSpace=tracking", SRC)


class TestV153Typography(unittest.TestCase):
    """v1.53: типографика docx под кегль 4 pt."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def test_constants_for_small_size(self):
        m = self.m
        self.assertEqual(m.DOC_SIZE, 4)
        self.assertEqual(m.DOC_FONT, "Arial")
        self.assertGreaterEqual(m.DOC_LS, 1.05)
        self.assertGreaterEqual(m.DOC_MARGIN, 0.6)
        self.assertGreater(m.DOC_TRACKING, 0)

    def test_docx_is_a4_with_tracking_and_left_align(self):
        import zipfile
        m = self.m
        g = m.DocxGen()
        g.add("Статья 1. Проверка. " * 50)
        g.flatten()
        out = ROOT / "tests" / "_tmp_v154_type.docx"
        g.save(out)
        self.addCleanup(lambda: out.unlink(missing_ok=True))
        with zipfile.ZipFile(out) as z:
            doc = z.read("word/document.xml").decode("utf-8")
            styles = z.read("word/styles.xml").decode("utf-8")
        # A4: 210 мм = 11906 twips
        self.assertIn('w:w="11906"', doc)
        self.assertIn('w:sz w:val="8"', styles)          # 8 полупунктов = 4 pt
        self.assertIn("Arial", styles)
        self.assertIn("w:kerning", styles)               # кернинг выключен
        self.assertIn("w:spacing w:val", styles)         # трекинг в стиле
        self.assertIn('w:jc w:val="left"', styles)


class TestV154Glue(unittest.TestCase):
    """v1.54: склейка «…задержанияСтатья 15 …» не попадает в документ."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def test_split_glued_headings(self):
        m = self.m
        got = m.split_glued_headings(
            "Глава III. Процесс задержанияСтатья 15 Задержание")
        self.assertEqual(
            got, ["Глава III. Процесс задержания", "Статья 15 Задержание"])

        got = m.split_glued_headings(
            "Глава I. Гражданское законодательствоСтатья 1. Основные начала")
        self.assertEqual(len(got), 2)
        self.assertTrue(got[1].startswith("Статья 1."))

        got = m.split_glued_headings(
            "Комментарий к статье 12.7 настоящего Кодекса:Приложение №1")
        self.assertEqual(len(got), 2)
        self.assertTrue(got[1].startswith("Приложение №1"))

        got = m.split_glued_headings(
            "Департаментом национальной безопасностиПримечание 2: Сотрудникам")
        self.assertEqual(got[0], "Департаментом национальной безопасности")
        self.assertTrue(got[1].startswith("Примечание 2:"))

        got = m.split_glued_headings("лицензией Пара-МедикаИсключение к примечанию 1:")
        self.assertEqual(got[0], "лицензией Пара-Медика")
        self.assertTrue(got[1].startswith("Исключение к примечанию"))

    def test_no_false_positive(self):
        m = self.m
        src = "В соответствии со статьей 15 настоящего Кодекса лицо задерживается."
        self.assertEqual(m.split_glued_headings(src), [src])
        src2 = "Статья 16. Задержание подозреваемого"
        self.assertEqual(m.split_glued_headings(src2), [src2])

    def test_body_to_blocks_separates_sibling_divs(self):
        m = self.m
        html = (
            '<div class="bbWrapper">'
            "<div><b>Глава III. Процесс задержания</b></div>"
            "<div><b>Статья 15 Задержание</b></div>"
            "<div>ч. 1. Задержание — это мера.</div>"
            "</div>")
        body = m.BeautifulSoup(html, "lxml").select_one(".bbWrapper")
        blocks = m.body_to_blocks(body)
        texts = [b.get("text") for b in blocks if b.get("type") == "paragraph"]
        self.assertEqual(texts, [
            "Глава III. Процесс задержания",
            "Статья 15 Задержание",
            "ч. 1. Задержание — это мера.",
        ])

    def test_blocks_to_lines_repairs_saved_json(self):
        m = self.m
        blocks = [{
            "type": "paragraph",
            "text": "Глава III. Процесс задержанияСтатья 15 Задержание",
        }]
        self.assertEqual(m.blocks_to_lines(blocks), [
            "Глава III. Процесс задержания",
            "Статья 15 Задержание",
        ])


class TestV154Integrity(unittest.TestCase):
    """v1.54: аудит нумерации частей и запись замечаний в «Ошибки.txt»."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def test_detects_missing_part(self):
        lines = [
            "Статья 16. Задержание подозреваемого",
            "ч. 1. Лицо может быть задержано",
            "ч. 3. Если лицо находится в маске",
        ]
        stats = self.m.audit_document_lines(lines, "тест")
        self.assertEqual(stats["articles"], 1)
        self.assertEqual(stats["parts"], 2)
        self.assertTrue(any("ч. 2" in x for x in stats["issues"]), stats["issues"])

    def test_clean_document_has_no_issues(self):
        lines = [
            "Статья 1. Тест",
            "ч. 1. Раз",
            "ч. 2. Два",
            "Статья 2. Тест 2",
            "ч. 1. Три",
        ]
        stats = self.m.audit_document_lines(lines, "тест")
        self.assertEqual(stats["issues"], [])

    def test_article_with_text_on_heading_line_is_not_empty(self):
        # «Статья 17.2 Передача задержанного… При вызове…» — заголовок и текст
        # в одной строке; такая статья не должна считаться пустой.
        lines = [
            "Статья 17.2 Передача задержанного сотрудниками Weazel News. "
            + "При вызове по факту задержания прибывшие сотрудники обязаны " * 3,
            "Статья 18 Субъекты задержания",
            "ч. 1. В процессе задержания участвуют:",
        ]
        stats = self.m.audit_document_lines(lines, "тест")
        self.assertFalse(any("17.2" in x for x in stats["issues"]), stats["issues"])

    def test_report_appends_without_overwrite(self):
        m = self.m
        out = ROOT / "tests" / "_tmp_v154_errors.txt"
        out.write_text("СТАРЫЙ ЛОГ\n", encoding="utf-8")
        self.addCleanup(lambda: out.unlink(missing_ok=True))
        stats = {"articles": 1, "parts": 2}
        m.report_integrity_issues("Док", stats,
                                  ["Статья 16: пропущена ч. 2"], path=out)
        m.report_integrity_issues("Док", stats,
                                  ["Статья 17: нет текста"], path=out)
        txt = out.read_text(encoding="utf-8")
        self.assertTrue(txt.startswith("СТАРЫЙ ЛОГ"))
        self.assertEqual(txt.count("ЦЕЛОСТНОСТЬ ТЕКСТА"), 2)


class TestV154PdfTextLayer(unittest.TestCase):
    """v1.54: проверка, что из PDF извлекается корректный текст (для ИИ)."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def test_default_layout_unchanged(self):
        # Размер страницы и кегль по умолчанию не менялись.
        self.assertIn("A4", SRC)
        self.assertEqual(self.m.DOC_SIZE, 4)

    def test_text_layer_report(self):
        try:
            import pypdfium2  # noqa: F401
        except Exception:
            self.skipTest("pypdfium2 не установлен")
        if not getattr(self.m, "HAS_REPORTLAB", False):
            self.skipTest("reportlab не установлен")

        out = Path("/tmp/_v154_layer_check.pdf")
        self.assertTrue(
            self.m.build_pdf_from_text("Статья 16. Проверка. " * 200, out, size=4))
        self.addCleanup(lambda: out.unlink(missing_ok=True))
        rep = self.m.pdf_text_layer_report(out)
        self.assertIsNotNone(rep)
        self.assertGreaterEqual(rep["pages"], 1)
        self.assertGreater(rep["chars"], 1000)
        self.assertEqual(rep["empty_pages"], [])
        self.assertEqual(rep["bad_chars"], 0)

    def test_pdf_paragraphs_split_headings(self):
        m = self.m
        parts = m._pdf_paragraphs(
            "Конец абзаца.\nСтатья 16. Задержание подозреваемого\nч. 1. Текст.")
        self.assertEqual(parts, [
            "Конец абзаца.",
            "Статья 16. Задержание подозреваемого",
            "ч. 1. Текст.",
        ])

    def test_heading_is_not_split_across_lines(self):
        try:
            import pypdfium2 as pdfium
        except Exception:
            self.skipTest("pypdfium2 не установлен")
        if not getattr(self.m, "HAS_REPORTLAB", False):
            self.skipTest("reportlab не установлен")
        out = Path("/tmp/_v154_heading.pdf")
        self.assertTrue(self.m.build_pdf_from_text(
            "Конец абзаца, который заканчивается словом структур.\n"
            "Статья 16. Задержание подозреваемого\nч. 1. Текст.",
            out, size=4))
        self.addCleanup(lambda: out.unlink(missing_ok=True))
        t = pdfium.PdfDocument(str(out))[0].get_textpage().get_text_range()
        # Раньше перенос разрывал заголовок: «…структур. Статья» + «16. …»
        self.assertIn("Статья 16. Задержание подозреваемого", t)

    def test_creator_carries_version(self):
        self.assertIn('c.setCreator(f"ultiparser {PARSER_VERSION}")', SRC)


class TestV155FlexiblePdf(unittest.TestCase):
    """v1.55: дробный кегль, лимит страниц и разбиение на части."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def test_pdf_settings_from_config_smoke(self):
        m = self.m

        class _P:
            def __init__(self, cfg):
                self._cfg = cfg

            def load_config(self):
                return dict(self._cfg)

        app = m.App.__new__(m.App)
        app.project = _P({})
        cfg = m.App._pdf_settings_from_config(app)
        self.assertEqual(cfg["page_limit"], 0)
        self.assertEqual(cfg["limit_mode"], "shrink")
        self.assertEqual(cfg["documents_mode"], "single")
        self.assertGreaterEqual(cfg["size"], m.PDF_SIZE_MIN)

        app.project = _P({"pdf_page_limit": "abc", "pdf_size": "4,5",
                          "pdf_limit_mode": "???", "documents_mode": "split"})
        cfg2 = m.App._pdf_settings_from_config(app)
        self.assertEqual(cfg2["page_limit"], 0)
        self.assertEqual(cfg2["size"], 4.5)
        self.assertEqual(cfg2["limit_mode"], "shrink")
        self.assertEqual(cfg2["documents_mode"], "split")

    def test_parse_pdf_size_accepts_comma_and_dot(self):
        m = self.m
        self.assertEqual(m.parse_pdf_size("4,5"), 4.5)
        self.assertEqual(m.parse_pdf_size("4.5"), 4.5)
        self.assertEqual(m.parse_pdf_size(" 6 "), 6.0)
        self.assertIsNone(m.parse_pdf_size("abc"))
        self.assertEqual(m.parse_pdf_size("", 4.0), 4.0)
        self.assertEqual(m.parse_pdf_size("0", 4.0), 4.0)
        self.assertEqual(m.parse_pdf_size("100"), m.PDF_SIZE_MAX)
        self.assertEqual(m.parse_pdf_size("1"), m.PDF_SIZE_MIN)

    def test_size_constants(self):
        m = self.m
        self.assertEqual(m.PDF_SIZE_MIN, 2.0)
        self.assertEqual(m.PDF_SIZE_MAX, 12.0)
        self.assertIn("shrink", m.PDF_LIMIT_MODES)
        self.assertIn("split", m.PDF_LIMIT_MODES)
        self.assertGreaterEqual(m.PDF_AI_PAGE_HINT, 20)

    def test_split_text_into_parts(self):
        m = self.m
        text = "\n".join(f"Строка {i}. " + "текст " * 20 for i in range(100))
        parts = m.split_text_into_parts(text, 4)
        self.assertEqual(len(parts), 4)
        self.assertTrue(all(p.strip() for p in parts))
        # содержимое не теряется
        self.assertEqual("".join(parts).replace("\n", ""),
                         text.replace("\n", ""))
        self.assertEqual(m.split_text_into_parts(text, 1), [text])

    def test_split_single_long_paragraph(self):
        # docx после flatten() — один длинный абзац без переводов строк.
        m = self.m
        text = "Предложение номер один. " * 5000
        parts = m.split_text_into_parts(text, 3)
        self.assertEqual(len(parts), 3)
        self.assertEqual("".join(parts), text)
        self.assertTrue(all(len(p) > 1000 for p in parts), [len(p) for p in parts])

    def test_float_size_changes_page_count(self):
        try:
            import pypdfium2  # noqa: F401
        except Exception:
            self.skipTest("pypdfium2 не установлен")
        if not getattr(self.m, "HAS_REPORTLAB", False):
            self.skipTest("reportlab не установлен")
        m = self.m
        text = ("Статья 1. Проверка дробного кегля. " * 2500)
        counts = {}
        for size in (4.0, 4.5, 5.0):
            out = Path(f"/tmp/_v155_{size}.pdf")
            self.assertTrue(m.build_pdf_from_text(text, out, size=size))
            self.addCleanup(lambda p=out: p.unlink(missing_ok=True))
            counts[size] = m.pdf_page_count(out)
            self.assertIsNotNone(counts[size])
        self.assertLessEqual(counts[4.0], counts[4.5])
        self.assertLessEqual(counts[4.5], counts[5.0])

    def test_page_count_helper(self):
        try:
            from reportlab.pdfgen import canvas  # noqa: F401
        except Exception:
            self.skipTest("reportlab не установлен")
        out = Path("/tmp/_v155_pages.pdf")
        self.assertTrue(self.m.build_pdf_from_text("Тест. " * 2000, out, size=5))
        self.addCleanup(lambda: out.unlink(missing_ok=True))
        self.assertGreaterEqual(self.m.pdf_page_count(out), 1)


class TestV156DocumentSplit(unittest.TestCase):
    """v1.56: отдельные документы (уставы/регламенты) + общая Законодательная база."""

    @classmethod
    def setUpClass(cls):
        cls.m = _load_parser()

    def test_default_plan_matches_1txt(self):
        m = self.m
        plan = m.normalize_document_plan(m.DOCUMENT_PLAN_DEFAULT)
        names = [it["name"] for it in plan["items"]]
        self.assertEqual(names, ["Устав LSPD", "Устав LSCSD", "Регламент ОГП",
                                 "Устав FIB", "Законодательная база"])

    def test_plan_from_config_fallback(self):
        m = self.m
        plan = m.document_plan_from_config({})
        self.assertEqual(len(plan["items"]), 5)
        custom = {"items": [{"name": "Свой документ", "match": ["устав"]}]}
        plan2 = m.document_plan_from_config({"document_plan": custom})
        self.assertEqual(len(plan2["items"]), 1)
        self.assertEqual(plan2["items"][0]["name"], "Свой документ")

    def _threads(self):
        return [
            {"title": "Устав Департамента полиции Лос-Сантос",
             "url": "u1", "section": "Los-Santos Police Department"},
            {"title": "Внутренний устав Los Santos County Sheriff Department",
             "url": "u2", "section": "Sheriff Department"},
            {"title": "Регламент подачи обращений в Офис Генерального прокурора штата San-Andreas",
             "url": "u3", "section": "Прокуратура"},
            {"title": "Устав Federal Investigation Bureau",
             "url": "u4", "section": "Federal Investigation Bureau"},
            {"title": "Уголовный Кодекс штата Сан-Андреас",
             "url": "u5", "section": "Законодательная база"},
            {"title": "Закон \"О полиции\"",
             "url": "u6", "section": "Законодательная база"},
            {"title": "Отмененный законопроект \"О чём-то\"",
             "url": "u7", "section": "Законодательная база"},
        ]

    def test_group_threads_into_documents(self):
        m = self.m
        groups, rest = m.group_threads_into_documents(
            self._threads(), m.DOCUMENT_PLAN_DEFAULT, "Majestic РП | Memphis")
        by_name = {g["name"]: [t["url"] for t in g["threads"]] for g in groups}
        self.assertEqual(by_name["Устав LSPD"], ["u1"])
        self.assertEqual(by_name["Устав LSCSD"], ["u2"])
        self.assertEqual(by_name["Устав FIB"], ["u4"])
        zb = by_name["Законодательная база"]
        self.assertIn("u5", zb)
        self.assertIn("u6", zb)
        self.assertNotIn("u7", zb)           # отменённые игнорируются
        self.assertEqual([t["url"] for t in rest], ["u7"])
        self.assertEqual(by_name["Регламент ОГП"], ["u3"])

    def test_rest_name_creates_extra_document(self):
        m = self.m
        plan = {"items": [{"name": "Только уставы", "match": ["устав"]}],
                "rest_name": "Прочее — {server}"}
        groups, rest = m.group_threads_into_documents(self._threads(), plan, "Memphis")
        names = [g["name"] for g in groups]
        self.assertIn("Только уставы", names)
        self.assertIn("Прочее — Memphis", names)
        self.assertEqual(len(rest), 4)   # 7 тем минус три «устава»

    def test_thread_matches_document(self):
        m = self.m
        item = {"name": "x", "match": ["устав", "sheriff"], "section": [], "exclude": []}
        self.assertTrue(m.thread_matches_document(
            {"title": "Внутренний Устав Sheriff Department"}, item))
        self.assertFalse(m.thread_matches_document(
            {"title": "Устав Департамента полиции"}, item))
        empty = {"name": "y", "match": [], "section": [], "exclude": []}
        self.assertFalse(m.thread_matches_document({"title": "что угодно"}, empty))
        # раздел — только непосредственный родитель; вложенные не захватываем
        zb = {"name": "z", "match": [], "section": ["законодательная база"], "exclude": []}
        self.assertTrue(m.thread_matches_document(
            {"title": "Закон о полиции", "section": "Законодательная база"}, zb))
        self.assertFalse(m.thread_matches_document(
            {"title": "Закон о полиции", "section": "Отмененные законопроекты",
             "section_path": "Government / Законодательная база / Отмененные законопроекты"}, zb))

    def test_build_section_paths_keys_by_id(self):
        m = self.m
        root = m.Node("u0", "Majestic РП | Memphis")
        gov = m.Node("u1", "Government")
        zb = m.Node("u2", "Законодательная база")
        root.children = [gov]
        gov.children = [zb]
        paths = m.build_section_paths([root])
        self.assertEqual(paths[id(zb)][-1], "Законодательная база")
        self.assertEqual(paths[id(zb)], ("Majestic РП | Memphis", "Government",
                                         "Законодательная база"))
        # ключи — id(node), а не iid дерева (регрессия: раздел всегда пустой)
        self.assertIn(id(zb), paths)
        self.assertNotIn("THR::1::2", paths)

    def test_collect_uses_node_id_for_section(self):
        # регрессия: section_paths.get(parent_iid) давал пустой раздел
        import inspect
        src = inspect.getsource(self.m.App._collect_checked_threads)
        self.assertIn("section_paths.get(id(node))", src)

    def test_prompt_only_in_zakonodatelnaya_baza(self):
        m = self.m
        plan = m.normalize_document_plan(m.DOCUMENT_PLAN_DEFAULT)
        with_prompt = [it["name"] for it in plan["items"] if it["prompt"]]
        self.assertEqual(with_prompt, ["Законодательная база"])

        groups, _ = m.group_threads_into_documents(
            self._threads(), m.DOCUMENT_PLAN_DEFAULT, "Memphis")
        flags = {g["name"]: g["prompt"] for g in groups}
        self.assertTrue(flags["Законодательная база"])
        self.assertFalse(flags["Устав LSPD"])
        self.assertFalse(flags["Устав LSCSD"])
        self.assertFalse(flags["Устав FIB"])
        self.assertFalse(flags["Регламент ОГП"])

    def test_docx_without_prompt_has_no_prompt_text(self):
        m = self.m
        lines = ["ЗАГОЛОВОК", "СЕРВЕР: Memphis", "", "Статья 1. Текст закона."]
        plain = Path("/tmp/_v156_plain.docx")
        withp = Path("/tmp/_v156_prompt.docx")
        m.build_selective_docx("", lines).save(plain)
        m.build_selective_docx("ПРОМТ-МАРКЕР-123", lines).save(withp)
        self.addCleanup(lambda: [p.unlink(missing_ok=True) for p in (plain, withp)])
        self.assertNotIn("ПРОМТ-МАРКЕР-123", m.extract_text_from_docx(plain))
        self.assertIn("ПРОМТ-МАРКЕР-123", m.extract_text_from_docx(withp))

    def test_pdf_lines_wrap_within_margins(self):
        """v1.56: в PDF строки переносятся по ширине, ничего не вылезает за поля."""
        try:
            import pypdfium2 as pdfium
        except Exception:
            self.skipTest("pypdfium2 не установлен")
        if not getattr(self.m, "HAS_REPORTLAB", False):
            self.skipTest("reportlab не установлен")
        m = self.m
        out = Path("/tmp/_v156_wrap.pdf")
        self.addCleanup(lambda: out.unlink(missing_ok=True))
        text = ("Очень длинная строка без переносов, проверяем ширину. " * 1500)
        self.assertTrue(m.build_pdf_from_text(
            text, out, size=5, columns=1, margin_cm=0.8, leading_pct=1.08))
        doc = pdfium.PdfDocument(str(out))
        page = doc[0]
        width, _ = page.get_size()
        right_margin = width - 0.8 / 2.54 * 72      # 0.8 см в пунктах
        tp = page.get_textpage()
        for i in range(tp.count_chars()):
            _, _, r, _ = tp.get_charbox(i)
            self.assertLessEqual(r, right_margin + 2.0)

    def test_selective_docx_flat_and_clean(self):
        """Основная копия — один абзац (куча), clean_ — с абзацами."""
        m = self.m
        lines = ["Устав LSPD", "СЕРВЕР: Majestic РП | Memphis",
                 "Статья 1. Текст один.",
                 "Статья 2. Ссылка https://forum.majestic-rp.ru/threads/a_b_c.123"]
        flat = m.build_selective_docx("", lines, flat=True)
        flat.save("/tmp/_v156_flat.docx")
        clean = m.build_selective_docx("", lines, flat=False)
        clean.save("/tmp/_v156_clean.docx", clean=True)
        import docx as _docx
        d1 = _docx.Document("/tmp/_v156_flat.docx")
        d2 = _docx.Document("/tmp/_v156_clean.docx")
        self.addCleanup(lambda: [Path(x).unlink(missing_ok=True)
                                 for x in ("/tmp/_v156_flat.docx", "/tmp/_v156_clean.docx")])
        self.assertEqual(len(d1.paragraphs), 1)
        self.assertGreaterEqual(len(d2.paragraphs), 4)
        # «_» в ссылках при схлопывании не вычищается.
        self.assertIn("a_b_c", d1.paragraphs[0].text)

    def test_pdf_paragraphs_keep_heap(self):
        """Схлопнутый текст (без «\\n») остаётся одной кучей."""
        m = self.m
        parts = m._pdf_paragraphs(
            "Статья 1. Первая. Статья 2. Вторая. Глава II. Третья.")
        self.assertEqual(len(parts), 1)

    def test_pdf_paragraphs_split_structured_text(self):
        m = self.m
        parts = m._pdf_paragraphs(
            "Статья 1. Первая.\nСтатья 2. Вторая.\nГлава II. Третья.")
        self.assertGreaterEqual(len(parts), 3)
        self.assertTrue(any(p.startswith("Статья 2.") for p in parts))

    def test_glyph_normalization(self):
        m = self.m
        self.assertEqual(m.normalize_text("Глава Ⅰ. Пункт Ⅴ"), "Глава I. Пункт V")
        self.assertIn("•", m.normalize_text("★ метка"))
        self.assertEqual(m.normalize_text("а\u2011б"), "а-б")

    def test_pdf_from_flat_docx_wraps(self):
        try:
            import pypdfium2  # noqa: F401
        except Exception:
            self.skipTest("pypdfium2 не установлен")
        m = self.m
        line = "Статья %d. " + "Очень длинный текст статьи для проверки переноса. " * 8
        lines = [line % i for i in range(1, 40)]
        doc = m.build_selective_docx("", lines, flat=True)
        doc.save("/tmp/_v156_flat_long.docx")
        out = Path("/tmp/_v156_flat_long.pdf")
        self.addCleanup(lambda: [Path(x).unlink(missing_ok=True)
                                 for x in ("/tmp/_v156_flat_long.docx", str(out))])
        self.assertTrue(m.convert_docx_to_pdf(
            Path("/tmp/_v156_flat_long.docx"), out, size=5, columns=1, margin_cm=0.8))
        ov = m.pdf_text_overflow(out, margin_cm=0.8)
        self.assertIsNotNone(ov)
        self.assertEqual(ov["overflow"], 0)

    def test_rebuild_document_from_selected_topics(self):
        """Этап 4: состав документа из манифеста и пересборка по темам."""
        import json
        import tempfile
        import docx as _docx

        m = self.m
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            docs = root / "Серверы" / "Memphis" / "Документы"
            docs.mkdir(parents=True)
            topics = root / "Темы"
            topics.mkdir()

            items = [("Тема один", "Статья 1. Первая."),
                     ("Тема два", "Статья 2. Вторая.")]
            threads = []
            for i, (title, text) in enumerate(items, 1):
                url = f"https://forum.majestic-rp.ru/threads/t{i}.{i}/"
                (topics / (m.safe_name(title) + ".json")).write_text(json.dumps({
                    "format": "ultiparser-topic/1", "title": title, "url": url,
                    "posts": [{"blocks": [{"type": "text", "text": text}]}],
                }, ensure_ascii=False), encoding="utf-8")
                threads.append({"title": title, "url": url})

            docx_path = docs / "Устав LSPD.docx"
            docx_path.write_bytes(b"x")
            self.assertTrue(m.save_documents_manifest(docs, "Memphis", [{
                "name": "Устав LSPD", "file": docx_path.name, "prompt": False,
                "threads": threads,
            }]))

            comp = m.collect_documents_composition(root, ["Memphis"])
            self.assertEqual(len(comp), 1)
            self.assertEqual(len(comp[0]["threads"]), 2)

            ok, n = m.rebuild_document_docx(
                docx_path, [threads[0]], "Memphis",
                search_dirs=[topics], markup=True)
            self.assertTrue(ok)
            self.assertEqual(n, 1)

            text = _docx.Document(str(docx_path)).paragraphs[0].text
            self.assertIn("Первая", text)
            self.assertNotIn("Вторая", text)
            clean = _docx.Document(str(docs / "clean_Устав LSPD.docx"))
            self.assertGreater(len(clean.paragraphs), 1)

    def test_manifest_recovered_from_clean_docx(self):
        """Нет _состав.json — состав берётся из clean_<имя>.docx."""
        import tempfile
        import docx as _docx

        m = self.m
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            docs = root / "Серверы" / "Memphis" / "Документы"
            docs.mkdir(parents=True)
            (docs / "Устав LSPD.docx").write_bytes(b"x")
            clean = _docx.Document()
            for ln in ["Устав LSPD", "СЕРВЕР: Majestic РП | Memphis", "",
                       "тема создана 01.01.2026", "{", "Тема один",
                       "https://forum.majestic-rp.ru/threads/t1.1/",
                       "Статья 1. Первая.", "}", "=" * 50,
                       "тема создана 02.01.2026", "{", "Тема два",
                       "https://forum.majestic-rp.ru/threads/t2.2/",
                       "Статья 2. Вторая.", "}"]:
                clean.add_paragraph(ln)
            clean.save(str(docs / "clean_Устав LSPD.docx"))

            th = m.manifest_from_clean_docx(docs, "Устав LSPD")
            self.assertEqual([t["title"] for t in th], ["Тема один", "Тема два"])

            comp = m.collect_documents_composition(root, ["Memphis"])
            self.assertEqual(len(comp), 1)
            self.assertEqual(len(comp[0]["threads"]), 2)
            self.assertFalse(comp[0]["prompt"])

    def test_direct_thread_from_url(self):
        """«Выборочно»: прямая ссылка + стартовая страница."""
        m = self.m
        t = m.direct_thread_from_url(
            "https://forum.majestic-rp.ru/threads/ustav-lspd.3747460/", 1)
        self.assertEqual(t["url"], "https://forum.majestic-rp.ru/threads/ustav-lspd.3747460")
        self.assertTrue(t["direct"])

        t = m.direct_thread_from_url(
            "https://forum.majestic-rp.ru/threads/ustav-lspd.3747460/page-5", 2)
        self.assertTrue(t["url"].endswith("/page-2"))

        t = m.direct_thread_from_url(
            "https://forum.majestic-rp.ru/threads/ustav-lspd.3747460/post-123?x=1#p", 3)
        self.assertTrue(t["url"].endswith("/page-3"))
        self.assertNotIn("/post-", t["url"])

        t = m.direct_thread_from_url("forum.majestic-rp.ru/threads/a.1", 1)
        self.assertEqual(t["url"], "https://forum.majestic-rp.ru/threads/a.1")
        self.assertIsNone(m.direct_thread_from_url(
            "https://forum.majestic-rp.ru/forums/razdel.5/", 1))

    def test_parse_thread_content_end_page(self):
        """Диапазон страниц: с указанной по указанную."""
        m = self.m

        class FakeHTTP:
            def __init__(self):
                self.calls = []

            def get(self, url, retries=2, emitter=None, parent_id=None):
                self.calls.append(m._page_number_of(url))
                return self._page(m._page_number_of(url))

            def get_cookies(self):
                return {}

            @staticmethod
            def _page(n, total=5):
                nxt = (f'<a class="pageNav-jump pageNav-jump--next" '
                       f'href="/threads/test.1/page-{n+1}">Next</a>') if n < total else ""
                return (f'<html><head><title>Тест</title></head><body>'
                        f'<h1 class="p-title-value">Тестовая тема</h1>'
                        f'<div class="block-body"><article class="message" data-content="post-{n}">'
                        f'<div class="message-userContent"><div class="bbWrapper">Пост {n}.</div>'
                        f'</div></article></div>{nxt}<!-- ' + "x" * 600 + ' --></body></html>')

        http = FakeHTTP()
        data = m.parse_thread_content(
            http, {"url": "https://forum.majestic-rp.ru/threads/test.1/page-2",
                   "title": "Тест"}, False, end_page=3)
        self.assertEqual(http.calls, [2, 3])
        self.assertEqual(int(data.get("pages_processed") or 0), 2)

        http2 = FakeHTTP()
        m.parse_thread_content(
            http2, {"url": "https://forum.majestic-rp.ru/threads/test.1/", "title": "Тест"}, False)
        self.assertEqual(http2.calls, [1, 2, 3, 4, 5])

    def test_prompts_folder_names(self):
        m = self.m
        self.assertEqual(m.prompts_folder_names("Законодательная база"), ("ПРОМТ", "ЗБ"))
        self.assertEqual(m.prompts_folder_names("Регламент ОГП"), ("РЕГЛАМЕНТ ОГП", "РОГП"))
        self.assertEqual(m.prompts_folder_names("Устав FIB"), ("УСТАВ FIB", "УFIB"))
        self.assertEqual(m.prompts_folder_names("Устав NG"), ("УСТАВ NG", "УNG"))

    def test_prompts_archive_layout(self):
        """Этап 4: prompts.7z со структурой prompts.7z."""
        import tempfile
        import zipfile
        m = self.m
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            docs = root / "Серверы" / "Memphis" / "Документы"
            docs.mkdir(parents=True)
            for n in ("Законодательная база", "Устав LSPD", "Устав LSCSD",
                      "Устав FIB", "Регламент ОГП"):
                (docs / (n + ".docx")).write_bytes(b"docx")
                (docs / (n + ".enc")).write_bytes(b"enc:" + n.encode())
            (docs / "clean_Устав LSPD.docx").write_bytes(b"x")

            names = [a for a, _ in m.collect_prompts_entries(root, ["Memphis"])]
            self.assertIn("prompts/Memphis/ПРОМТ/ЗБ.enc", names)
            self.assertIn("prompts/Memphis/РЕГЛАМЕНТ ОГП/РОГП.enc", names)
            self.assertIn("prompts/Memphis/УСТАВ FIB/УFIB.enc", names)
            self.assertIn("prompts/Memphis/УСТАВ LSCSD/УLSCSD.enc", names)
            self.assertIn("prompts/Memphis/УСТАВ LSPD/УLSPD.enc", names)
            self.assertIn("prompts/Memphis_ПРОМТ.pdfenc", names)
            self.assertFalse(any("clean_" in n for n in names))

            arc = m.build_prompts_archive(root, ["Memphis"])
            self.assertIsNotNone(arc)
            self.assertTrue(arc.is_file())
            if arc.suffix == ".7z":
                try:
                    import py7zr
                except Exception:
                    return
                with py7zr.SevenZipFile(arc) as z:
                    got = set(z.getnames())
            else:
                with zipfile.ZipFile(arc) as z:
                    got = set(z.namelist())
            self.assertEqual(got, set(names))

    def test_document_markup(self):
        m = self.m
        out = m.markup_document_lines([
            "Устав LSPD", "СЕРВЕР: Majestic РП | Memphis", "",
            "Глава I. Основные положения",
            "Статья 8.5. Текст.",
            "ч. 2 Сотрудникам запрещается:",
            "Примечание 1: под иными данными",
            "=== СТАТЬЯ 1 ===",
        ])
        self.assertTrue(out[0].startswith("РАЗМЕТКА:"))
        self.assertIn("=== ГЛАВА I === Основные положения", out)
        self.assertIn("=== СТАТЬЯ 8.5 === Текст.", out)
        self.assertIn("=== ч. 2 === Сотрудникам запрещается:", out)
        self.assertIn("=== ПРИМЕЧАНИЕ 1 === под иными данными", out)
        self.assertEqual(out.count("=== СТАТЬЯ 1 ==="), 1)

    def test_markup_survives_flatten(self):
        m = self.m
        lines = m.markup_document_lines([
            "Глава I. Основные положения",
            "Статья 1. Устав — свод норм.",
            "ч. 1. Текст части.",
        ])
        doc = m.build_selective_docx("", lines, flat=True)
        doc.save("/tmp/_v156_marked.docx")
        self.addCleanup(lambda: Path("/tmp/_v156_marked.docx").unlink(missing_ok=True))
        import docx as _docx
        text = _docx.Document("/tmp/_v156_marked.docx").paragraphs[0].text
        self.assertIn("=== ГЛАВА I ===", text)
        self.assertIn("=== СТАТЬЯ 1 ===", text)
        self.assertIn("=== ч. 1 ===", text)

    def test_limit_mode_none(self):
        m = self.m
        self.assertIn("none", m.PDF_LIMIT_MODES)
        self.assertEqual(m.PDF_LIMIT_MODES["none"], "ничего не делать")

        class _P:
            def load_config(self):
                return {"pdf_limit_mode": "none"}

        app = m.App.__new__(m.App)
        app.project = _P()
        cfg = m.App._pdf_settings_from_config(app)
        self.assertEqual(cfg["limit_mode"], "none")

    def test_prompt_inherited_when_config_has_no_flag(self):
        """Старый конфиг без ключа prompt: ЗБ всё равно получает промт."""
        m = self.m
        cfg = {"document_plan": {"items": [
            {"name": "Устав LSPD", "match": ["устав департамента полиции"]},
            {"name": "Законодательная база", "section": ["законодательная база"]},
        ]}}
        plan = m.document_plan_from_config(cfg)
        flags = {it["name"]: it["prompt"] for it in plan["items"]}
        self.assertTrue(flags["Законодательная база"])
        self.assertFalse(flags["Устав LSPD"])

    def test_pdf_text_overflow_helper(self):
        try:
            import pypdfium2  # noqa: F401
        except Exception:
            self.skipTest("pypdfium2 не установлен")
        m = self.m
        out = Path("/tmp/_v156_overflow.pdf")
        self.addCleanup(lambda: out.unlink(missing_ok=True))
        self.assertTrue(m.build_pdf_from_text(
            "Проверка переносов строк. " * 500, out, size=5, columns=1,
            margin_cm=0.8))
        ov = m.pdf_text_overflow(out, margin_cm=0.8)
        self.assertIsNotNone(ov)
        self.assertEqual(ov["overflow"], 0)

    def test_split_mode_constants(self):
        m = self.m
        self.assertEqual(m.DOCUMENTS_MODE_SPLIT, "split")
        self.assertEqual(m.DOCUMENTS_MODE_SINGLE, "single")
        self.assertEqual(m.DOCUMENTS_DIRNAME, "Документы")


if __name__ == "__main__":
    unittest.main(verbosity=2)
