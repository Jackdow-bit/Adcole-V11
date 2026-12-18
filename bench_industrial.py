"""Industrial Excel benchmark. One process per size, on-disk SQLite."""

import argparse
import json
import math
import resource
import tempfile
import time
from pathlib import Path

import engicom_backend as backend
import engicom_core as core

COUNTS = (38, 160, 160, 40)


def layout():
    for point in core.APOYO_IDS:
        for char in core.CHAR_APOYO:
            if (
                char
                in core.AS[
                    {
                        "Aux:G": "Aux:G",
                        "1:A L": "1",
                        "1:A R": "2",
                        "2:C": "3",
                        "3:D": "4",
                        "4:E": "5",
                        "5:B": "6",
                    }[point]
                ]
            ):
                yield 0, None, point, char, "Apoyos"
    for cam in range(1, 17):
        for char in core.CHAR_LEVA:
            yield 1, str(cam), None, char, "Levas"
        for area in ("Base Circle", "Lift Area"):
            for char in core.CHAR_CL:
                yield 2, str(cam), None, char, area
    for point in core.APOYO_IDS[1:6]:
        for char in core.CHAR_CA[:8]:
            yield 3, None, point, char, "Chatter apoyos"


POINTS = list(layout())
assert tuple(sum(p[0] == i for p in POINTS) for i in range(4)) == COUNTS


def measurements(i):
    file = f"ADCOLE_{i:06d}.pdf"
    line = backend.SCOPES[1 + (i - 1) % 2]
    for j, (f, cam, support, char, area) in enumerate(POINTS):
        lo, hi = core.spec(area, support, char)
        value = lo + (hi - lo) * (0.5 + 0.37 * math.sin(i * 1.37 + j * 0.72))
        # Deliberately include both directions of disagreement with the drawing.
        if j == 0:
            value = hi + (hi - lo) * 0.1
        marked = i % 3 == 1 and j in (1, 50, 200, 360)
        raw = f"{value:.8f}" + ("#" if marked else "")
        d = core.row(file, i, cam, support, char, raw, area)
        assert d["Resultado"] == ("Nok" if marked else "Ok")
        yield (
            i,
            file,
            line,
            backend.FAMILIES[f],
            cam,
            support,
            char,
            d["Medicion"],
            area,
            d["Resultado"],
            lo,
            hi,
        )


def seed(db, start, end):
    with db:
        for i in range(start, end + 1):
            batch = list(measurements(i))
            file, line = batch[0][1:3]
            db.execute(
                "INSERT INTO pieces VALUES(?,?,?,?,?,?,?)",
                (i, file, line, "8377" if i % 2 else "8375", file, len(batch), None),
            )
            db.executemany(
                "INSERT INTO measurements VALUES(?,?,?,?,?,?,?,?,?,?,?,?)", batch
            )


def run(n, folder, daily=True):
    folder.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as temp:
        db = backend.initialize(str(Path(temp) / "industrial.db"))
        seed(db, 1, n)
        t = time.perf_counter()
        errors = []
        # Actions publishes a synthetic workbook for review, never a dated daily cut.
        data = backend.export_excel(db, "Acumulado", on_warning=errors.append, daily_report=daily, daily_sample=daily)
        elapsed = time.perf_counter() - t
        rss = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024
        db.close()
        assert not errors, errors
        (folder / "Engicom_Acumulado.xlsx").write_bytes(data)
        print(
            json.dumps(
                dict(
                    pieces=n,
                    rows=n * 398,
                    seconds=round(elapsed, 2),
                    rss_mib=round(rss, 1),
                    bytes=len(data),
                )
            ),
            flush=True,
        )


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("size", type=int)
    parser.add_argument("folder", type=Path)
    parser.add_argument("--without-daily", action="store_true", help="Benchmark the 11-sheet export from INDUSTRIAL.md")
    args = parser.parse_args()
    run(args.size, args.folder, daily=not args.without_daily)
