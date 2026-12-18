"""Streamlit AppTest with SQLite and a simulated dashboard memory budget."""

from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile
import os

from streamlit.testing.v1 import AppTest
from bench_industrial import backend, seed


def test_streamlit_export():
    with TemporaryDirectory() as folder:
        path = str(Path(folder) / "data.sqlite")
        db = backend.initialize(path)
        seed(db, 1, 15)
        db.close()
        app = AppTest.from_file(
            str(Path(__file__).with_name("Reporte_NoK_Engicom.py")), default_timeout=120
        )
        app.session_state["engicom_db"] = path
        app.run()
        assert not app.exception, app.exception
        for enabled, budget, sheets, warning in [
            (True, "1024", 12, False),
            (True, "1", 8, True),
            (False, "1", 8, False),
        ]:
            with patch.dict(os.environ, ENGICOM_DASHBOARD_MIB=budget):
                next(x for x in app.checkbox if "dashboards" in x.label).set_value(
                    enabled
                )
                next(x for x in app.button if "Preparar Excel" in x.label).click().run()
            assert not app.exception, app.exception
            assert any("Memoria" in w.value for w in app.warning) == warning
            with ZipFile(BytesIO(app.session_state["engicom_exports"]["xlsx"])) as z:
                assert (
                    len(
                        [p for p in z.namelist() if p.startswith("xl/worksheets/sheet")]
                    )
                    == sheets
                )
                assert z.testzip() is None
            print("OK", enabled, budget, sheets, warning, flush=True)


if __name__ == "__main__":
    test_streamlit_export()
