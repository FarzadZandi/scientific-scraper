"""Offline checks for institution discovery."""
import sys
import tempfile
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Professors"))
from professor_finder import institutions


def run():
    org = {"id": "https://ror.org/example", "names": [{"types": ["ror_display"], "value": "=School"}],
           "links": [{"type": "website", "value": "https://www.uni.example"}]}
    with tempfile.TemporaryDirectory() as folder, patch.object(institutions, "Http") as client:
        http = client.return_value
        http.get_json.side_effect = [{"items": [org], "number_of_results": 22}, None]
        hit = {"link": "https://group.uni.example/studies", "title": "Research"}
        http.post_json.return_value = {"organic": [hit, hit, {"link": "https://baduni.example"}]}
        cfg = dict(cache_dir=folder, output_dir=folder, institution_search={"max_queries": 1})
        path = institutions.build(cfg, ["DE", "FR"], ["history"], "", "fake", lambda _: None)
        book = load_workbook(path)
        assert book["Coverage"]["H2"].value == "Page limit reached"
        assert book["Coverage"]["H3"].value == "Registry request failed"
        assert book["Coverage"]["G2"].value == 1
        assert book["Pages to review"].max_row == 2
        assert book["Institution searches"]["B2"].data_type == "s"
        assert "Professur" in book["Institution searches"]["D3"].value
        assert book["Institution searches"]["E3"].hyperlink.target.startswith("https://www.google.")
        book.close()


if __name__ == "__main__":
    run()
