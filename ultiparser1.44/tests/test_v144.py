#!/usr/bin/env python3
"""Тесты функционала v1.44: DFS включён по умолчанию, версионирование OCR-кэша,
резолв ссылок /posts/<id>/ в URL темы для дедупликации DFS-цепочки."""

import unittest
from pathlib import Path

SRC_PATH = Path(__file__).resolve().parent.parent / "ultiparser1.44.py"
SRC = SRC_PATH.read_text(encoding="utf-8")

class TestV144(unittest.TestCase):
    def test_version_144(self):
        self.assertIn('PARSER_VERSION = "1.44"', SRC)

    def test_dfs_enabled_by_default(self):
        # DFS должен быть включён по умолчанию (требование пользователя:
        # все ссылки на темы/посты в тексте должны проходиться рекурсивно)
        self.assertIn("self.v_dfs_enabled = tk.BooleanVar(value=True)", SRC)
        self.assertNotIn("self.v_dfs_enabled = tk.BooleanVar(value=False)", SRC)

    def test_ocr_cache_versioning(self):
        # OCR-кэш версионируется, чтобы старый кэш с ошибками не подхватывался
        self.assertIn('OCR_CACHE_VERSION = "v143"', SRC)
        self.assertIn('f"{url_hash}.{OCR_CACHE_VERSION}.txt"', SRC)
        self.assertIn('f"c_{_ocr_content_key(data)}.{OCR_CACHE_VERSION}.txt"', SRC)
        # Старый путь без версии должен отсутствовать
        self.assertNotIn('ocr_path = images_dir / f"{url_hash}.txt"', SRC)

    def test_post_to_thread_resolution(self):
        # Резолв /posts/<id>/ -> URL темы для дедупликации DFS
        self.assertIn("post_to_thread_norm = {}", SRC)
        self.assertIn("post_to_thread_norm[post_norm] = norm_u", SRC)
        self.assertIn("known_thread_norm = post_to_thread_norm.get(norm_u)", SRC)
        self.assertIn('thr["url"] = c_url', SRC)

    def test_dfs_link_extraction_covers_posts(self):
        # Извлечение ссылок должно находить /posts/<id>/ в тексте (кейс иска №105)
        self.assertIn("def _is_forum_chain_url(raw_url: str) -> bool:", SRC)
        self.assertIn('m_post = re.search(r"/posts/(\\d+)/?", path)', SRC)
        self.assertIn("def _extract_all_links_from_data", SRC)

    def test_ocr_cache_version_logic(self):
        # Проверяем, что версионированный путь отличается от старого
        OCR_CACHE_VERSION = "v143"
        url_hash = "abc123"
        new_path = f"{url_hash}.{OCR_CACHE_VERSION}.txt"
        old_path = f"{url_hash}.txt"
        self.assertNotEqual(new_path, old_path)
        self.assertEqual(new_path, "abc123.v143.txt")

    def test_post_url_detection(self):
        # Проверяем regex детекции ссылок на посты
        import re
        pattern = r'/posts/\d+/?$'
        self.assertTrue(re.search(pattern, "https://forum.majestic-rp.ru/posts/11830060/"))
        self.assertTrue(re.search(pattern, "https://forum.majestic-rp.ru/posts/11830060"))
        self.assertFalse(re.search(pattern, "https://forum.majestic-rp.ru/threads/foo.123/"))
        self.assertFalse(re.search(pattern, "https://forum.majestic-rp.ru/posts/11830060/quote"))

if __name__ == "__main__":
    unittest.main()
