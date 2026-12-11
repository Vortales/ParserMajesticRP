#!/usr/bin/env python3
"""Тесты функционала v1.43: Улучшенное распознавание OCR (предобработка, параметры EasyOCR, multi-pass, Tesseract fallback)."""

import unittest
from pathlib import Path

SRC_PATH = Path(__file__).resolve().parent.parent / "ultiparser1.43.py"
SRC = SRC_PATH.read_text(encoding="utf-8")

class TestV143(unittest.TestCase):
    def test_version_143(self):
        self.assertIn('PARSER_VERSION = "1.43"', SRC)

    def test_preprocess_exists(self):
        self.assertIn("def _ocr_preprocess_image(img):", SRC)
        self.assertIn("ImageOps.exif_transpose", SRC)
        self.assertIn("ImageEnhance.Contrast", SRC)
        self.assertIn("ImageFilter.MedianFilter", SRC)
        self.assertIn("ImageOps.expand", SRC)
        self.assertIn("ImageOps.invert", SRC)

    def test_readtext_params(self):
        self.assertIn("def _ocr_readtext(reader, np_img", SRC)
        self.assertIn("text_threshold=0.6", SRC)
        self.assertIn("low_text=0.3", SRC)
        self.assertIn("link_threshold=0.3", SRC)
        self.assertIn("mag_ratio=1.5", SRC)
        self.assertIn('decoder="beamsearch"', SRC)
        self.assertIn("allowlist=", SRC)
        self.assertIn("detail=1", SRC)
        self.assertIn("paragraph=False", SRC)

    def test_multipass_and_fallback(self):
        self.assertIn("def _ocr_tesseract_fallback", SRC)
        self.assertIn("pytesseract", SRC)
        self.assertIn("rot180", SRC)
        self.assertIn("best_conf", SRC)
        self.assertIn("diag[\"preprocess\"]", SRC)
        self.assertIn("diag[\"confidence\"]", SRC)

    def test_old_params_removed(self):
        # Старый вызов detail=0, paragraph=True должен отсутствовать в _ocr_image_bytes
        self.assertNotIn("detail=0, paragraph=True", SRC)

    def test_preprocess_logic(self):
        # Проверяем логику предобработки на синтетическом изображении
        from PIL import Image
        import io
        # Создаём тёмное изображение (белый текст на чёрном) 200x100
        img = Image.new("RGB", (200, 100), color="black")
        local_scope = {}
        # Извлекаем функцию предобработки
        code = SRC.split("def _ocr_preprocess_image(img):")[1].split("def _ocr_readtext")[0]
        exec("def _ocr_preprocess_image(img):" + code, local_scope)
        proc, applied = local_scope["_ocr_preprocess_image"](img)
        # Должна быть инверсия + апскейл + рамка
        self.assertIn("invert", applied)
        self.assertTrue(any("upscale" in a for a in applied))
        self.assertIn("border20", applied)
        self.assertGreater(proc.width, 200)

    def test_readtext_sorting(self):
        # Проверяем сортировку блоков по y/x и фильтр уверенности
        local_scope = {}
        code = SRC.split("def _ocr_readtext(reader, np_img")[1].split("def _ocr_tesseract_fallback")[0]
        exec("def _ocr_readtext(reader, np_img" + code, local_scope)
        fn = local_scope["_ocr_readtext"]

        class FakeReader:
            def readtext(self, img, **kw):
                # Два блока: нижний и верхний, плюс мусор с низкой уверенностью
                return [
                    ([[10, 100], [100, 100], [100, 120], [10, 120]], "нижняя строка", 0.9),
                    ([[10, 10], [100, 10], [100, 30], [10, 30]], "верхняя строка", 0.85),
                    ([[0, 0], [10, 0], [10, 10], [0, 10]], "мусор", 0.1),
                ]

        import numpy as np
        text, conf, n = fn(FakeReader(), np.zeros((10, 10, 3), dtype=np.uint8))
        self.assertEqual(n, 2)  # мусор отфильтрован
        self.assertIn("верхняя строка", text)
        self.assertIn("нижняя строка", text)
        # Верхняя строка должна идти первой
        self.assertLess(text.index("верхняя"), text.index("нижняя"))
        self.assertGreater(conf, 0.8)

if __name__ == "__main__":
    unittest.main()
