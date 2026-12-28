import importlib.util
import pandas as pd
import unittest

spec = importlib.util.spec_from_file_location("appmod", "d:/Applinetoyage/app.py")
app = importlib.util.module_from_spec(spec)
spec.loader.exec_module(app)


class SiteInfoFormulaTests(unittest.TestCase):
    def test_build_site_info_formulas_uses_site_id_column(self):
        site_info_df = pd.DataFrame(
            {
                "Site ID*": ["SITE001", "SITE002"],
                "Site Name*": ["Alpha", "Beta"],
                "Region(Site)*": ["North", "South"],
            }
        )
        output_df = pd.DataFrame(
            {
                "Site ID": ["SITE001", "SITE002"],
                "Site Name": ["", ""],
                "Region": ["", ""],
            }
        )

        result = app.build_site_info_formulas(output_df, site_info_df, output_columns=["Site ID", "Site Name", "Region"])

        self.assertIn("VLOOKUP($A$2", result.loc[0, "Site Name"])
        self.assertIn("VLOOKUP($A$3", result.loc[1, "Site Name"])
        self.assertIn("VLOOKUP($A$2", result.loc[0, "Region"])
        self.assertIn("VLOOKUP($A$3", result.loc[1, "Region"])

    def test_strip_nce_suffix_tokens_removes_eband_and_ne(self):
        self.assertEqual(app.strip_nce_suffix_tokens("SITE001_NE1"), "SITE001")
        self.assertEqual(app.strip_nce_suffix_tokens("SITE001_EBAND2"), "SITE001")
        self.assertEqual(app.strip_nce_suffix_tokens("SITE001__NE2"), "SITE001")
        self.assertEqual(app.strip_nce_suffix_tokens("SITE001_EBAND"), "SITE001")
        self.assertEqual(app.strip_nce_suffix_tokens("SITE001_NE"), "SITE001")

    def test_site_id_is_normalized_to_uppercase(self):
        self.assertEqual(app.normalize_site_id("Ci02744"), "CI02744")
        self.assertEqual(app.normalize_site_id(" ci02744 "), "CI02744")

    
    def test_nce_output_keeps_original_alarm_source_value(self):
        rows = app.build_output_rows_for_nce(
            ["CI02744_NE1", "CI02744_EBAND2"],
            {"CI02744": "Site A"},
            {"CI02744": "North"},
            domain_category="Data",
        )
        
        self.assertEqual(rows[0]["EMS Device ID*"], "CI02744_NE1")
        self.assertEqual(rows[0]["Device Name*"], "CI02744_NE1")
        self.assertEqual(rows[0]["Device Name in EMS*"], "CI02744_NE1")
        self.assertEqual(rows[1]["EMS Device ID*"], "CI02744_EBAND2")
        self.assertEqual(rows[1]["Device Name*"], "CI02744_EBAND2")
        self.assertEqual(rows[1]["Device Name in EMS*"], "CI02744_EBAND2")


if __name__ == "__main__":
    unittest.main()
