import io
import sys
import unittest
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import app as data_app


class TransformationTests(unittest.TestCase):
    def test_parse_schema_and_reject_duplicates(self):
        self.assertEqual(["nom", "prenom", "telephone"], data_app._parse_schema("nom\nprenom, telephone"))
        with self.assertRaises(ValueError):
            data_app._parse_schema("nom\nnom")

    def test_csv_read_detects_columns_and_values(self):
        frame = data_app._read_uploaded_file("data.csv", "Nom;Age\nDupont;25\n".encode("utf-8"))
        self.assertEqual(["Nom", "Age"], list(frame.columns))
        self.assertEqual("Dupont", frame.iloc[0, 0])

    def test_transformations_preserve_non_text_values(self):
        source = pd.Series(["  jean dupont ", None])
        self.assertEqual("JEAN DUPONT", data_app._transform_column(source, "upper").iloc[0].strip())
        numeric = data_app._transform_column(pd.Series(["25", "x"]), "numeric")
        self.assertEqual(25, numeric.iloc[0])
        self.assertTrue(pd.isna(numeric.iloc[1]))

    def test_mapped_frame_keeps_unmapped_target_empty(self):
        dataset_id = "unit-test-session"
        data_app._datasets[dataset_id] = pd.DataFrame({"Nom": ["  Dupont "], "Age": ["25"]})
        data_app._target_schemas[dataset_id] = ["nom", "age", "email"]
        data_app._mappings[dataset_id] = {"Nom": "nom", "Age": "age"}
        data_app._transforms[dataset_id] = {"Nom": "trim", "Age": "numeric"}
        result, missing = data_app._transformed_frame(dataset_id)
        self.assertEqual(["nom", "age", "email"], list(result.columns))
        self.assertEqual("Dupont", result.loc[0, "nom"])
        self.assertEqual(25, result.loc[0, "age"])
        self.assertEqual(["email"], missing)
        self.assertTrue(pd.isna(result.loc[0, "email"]))
        for storage in (
            data_app._datasets, data_app._target_schemas,
            data_app._mappings, data_app._transforms,
        ):
            storage.pop(dataset_id, None)


class WebFlowTests(unittest.TestCase):
    def setUp(self):
        data_app.app.config.update(TESTING=True, SECRET_KEY="test-secret")
        self.client = data_app.app.test_client()

    def _csrf(self):
        self.client.get("/")
        with self.client.session_transaction() as browser_session:
            return browser_session["csrf_token"]

    def test_upload_schema_mapping_and_excel_export(self):
        csrf = self._csrf()
        response = self.client.post(
            "/",
            data={
                "csrf_token": csrf,
                "file": (io.BytesIO(b"Name,Age\nAlice,30\n"), "people.csv"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(302, response.status_code)
        self.client.get(response.location)
        with self.client.session_transaction() as browser_session:
            csrf = browser_session["csrf_token"]

        schema_response = self.client.post(
            "/mapping",
            data={"csrf_token": csrf, "target_schema": "nom\nage", "action": "save_schema"},
        )
        self.assertEqual(302, schema_response.status_code)
        with self.client.session_transaction() as browser_session:
            csrf = browser_session["csrf_token"]

        mapping_response = self.client.post(
            "/mapping",
            data={
                "csrf_token": csrf,
                "target_0": "nom",
                "transform_0": "upper",
                "target_1": "age",
                "transform_1": "numeric",
            },
        )
        self.assertEqual(302, mapping_response.status_code)
        download = self.client.get("/export/xlsx")
        self.assertEqual(200, download.status_code)
        result = pd.read_excel(io.BytesIO(download.data))
        self.assertEqual(["nom", "age"], list(result.columns))
        self.assertEqual("ALICE", result.loc[0, "nom"])
        self.assertEqual(30, result.loc[0, "age"])

    def test_csrf_rejects_missing_token(self):
        response = self.client.post("/", data={})
        self.assertEqual(400, response.status_code)


if __name__ == "__main__":
    unittest.main()
