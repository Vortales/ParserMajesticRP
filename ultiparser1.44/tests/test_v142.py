#!/usr/bin/env python3
"""Тесты функционала v1.42: Обработка страниц /page-N (выбор режима), слияние постов в общий JSON темы и безопасная атомарная запись для Windows."""

import unittest
import re
from pathlib import Path
from bs4 import BeautifulSoup

SRC_PATH = Path(__file__).resolve().parent.parent / "ultiparser1.42.py"
SRC = SRC_PATH.read_text(encoding="utf-8")

class TestV142(unittest.TestCase):
    def test_version_142(self):
        self.assertIn('PARSER_VERSION = "1.42"', SRC)

    def test_post_id_and_merge_mechanism(self):
        # Проверяем наличие post_id и функции слияния постов темы
        self.assertIn("def merge_thread_posts(existing_posts: list, new_posts: list) -> list:", SRC)
        self.assertIn('post_id = f"post-{m_dc.group(1)}"', SRC)
        self.assertIn('post_dict["post_id"] = post_id', SRC)

    def test_page_mode_ui_options(self):
        # Проверяем наличие радиокнопок режима страниц в GUI Выборочного парсера
        self.assertIn("self.v_page_mode = tk.StringVar(value=\"single\")", SRC)
        self.assertIn('text="Только указанную страницу"', SRC)
        self.assertIn('text="Всю тему целиком (все страницы)"', SRC)
        self.assertIn('text="С указанной страницы и до конца"', SRC)

    def test_parse_thread_content_pagination(self):
        # Проверяем поддержку single_page_only и max_pages=10000
        self.assertIn("single_page_only: bool = False", SRC)
        self.assertIn("max_pages: int = 10000", SRC)
        self.assertIn("if single_page_only:", SRC)

    def test_windows_atomic_file_lock_retry(self):
        # Проверяем безопасный retry-цикл и уникальный UUID для tmp файлов на Windows
        self.assertIn("uuid.uuid4().hex[:8]", SRC)
        self.assertIn("os.path.normcase(os.path.abspath(str(json_path)))", SRC)
        self.assertIn("for attempt in range(8):", SRC)

    def test_merge_posts_logic(self):
        # Тестируем непосредственно алгоритм слияния постов
        import sys
        # Извлекаем функцию merge_thread_posts
        local_scope = {}
        exec("def merge_thread_posts(existing_posts: list, new_posts: list) -> list:\n" +
             SRC.split("def merge_thread_posts(existing_posts: list, new_posts: list) -> list:")[1].split("def merge_preserve_state")[0],
             local_scope)
        merge_fn = local_scope["merge_thread_posts"]

        existing = [
            {"post_id": "post-101", "author": "User1", "date": "01.01.2025", "blocks": ["text1"]},
            {"post_id": "post-102", "author": "User2", "date": "01.01.2025", "blocks": ["text2_old"]},
        ]
        new = [
            {"post_id": "post-102", "author": "User2", "date": "01.01.2025", "blocks": ["text2_new"]},
            {"post_id": "post-103", "author": "User3", "date": "02.01.2025", "blocks": ["text3"]},
        ]
        merged = merge_fn(existing, new)
        self.assertEqual(len(merged), 3)
        self.assertEqual(merged[0]["post_id"], "post-101")
        self.assertEqual(merged[1]["blocks"], ["text2_new"])  # обновлен
        self.assertEqual(merged[2]["post_id"], "post-103")    # добавлен

    def test_extract_posts_with_post_id(self):
        # Тестируем извлечение post_id из HTML XenForo
        html = """
        <article class="message message--post" data-content="post-3344163" id="js-post-3344163">
            <div class="message-inner">
                <div class="message-name"><span class="username">Lawyer</span></div>
                <time title="12.05.2024">12.05.2024</time>
                <div class="message-body"><div class="bbWrapper">Постановление №1</div></div>
            </div>
        </article>
        """
        local_scope = {"BeautifulSoup": BeautifulSoup, "re": re, "urljoin": lambda b, h: h}
        # Заглушка для body_to_blocks
        local_scope["body_to_blocks"] = lambda el, base: [{"type": "text", "text": el.get_text(strip=True)}]
        
        exec("def extract_posts(soup, base=''):\n" +
             SRC.split("def extract_posts(soup: BeautifulSoup, base: str = \"\"):")[1].split("def _extract_real_image_url")[0],
             local_scope)
        extract_fn = local_scope["extract_posts"]
        soup = BeautifulSoup(html, "html.parser")
        posts = extract_fn(soup, base="https://forum.majestic-rp.ru")
        self.assertEqual(len(posts), 1)
        self.assertEqual(posts[0]["post_id"], "post-3344163")
        self.assertEqual(posts[0]["author"], "Lawyer")

if __name__ == "__main__":
    unittest.main()
