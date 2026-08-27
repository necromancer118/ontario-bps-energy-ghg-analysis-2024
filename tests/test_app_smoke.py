from __future__ import annotations

import unittest
from pathlib import Path

from streamlit.testing.v1 import AppTest


APP_PATH = Path(__file__).resolve().parents[1] / "app.py"


class StreamlitSmokeTests(unittest.TestCase):
    def test_all_navigation_views_render_without_exceptions(self) -> None:
        app = AppTest.from_file(str(APP_PATH), default_timeout=60).run()
        self.assertEqual(list(app.exception), [])

        for page in ["BPS Explorer", "Ontario Grid", "Data & Method"]:
            app.sidebar.radio[0].set_value(page).run(timeout=60)
            self.assertEqual(list(app.exception), [], page)


if __name__ == "__main__":
    unittest.main()
