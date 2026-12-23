"""Run each case in a fresh process: python bench_excel.py 15 base|native."""

import resource, sys, time
from pathlib import Path
import engicom_backend as backend
from engicom_core import row


def seed(n):
    db = backend.initialize(":memory:")
    for i in range(1, n + 1):
        line = backend.SCOPES[1 + i % 2]
        file = f"run{n}_{i}.pdf"
        db.execute(
            "INSERT INTO pieces VALUES(?,?,?,?,?,?,?)",
            (i, file, line, "", file, 8, None),
        )
        for f, family in enumerate(backend.FAMILIES[:4]):
            for k in range(2):
                value = "0.3#" if i % 5 == 1 and k == 0 else "9.1"
                point = str(k + 1)
                a = f in (0, 3)
                data = row(
                    file,
                    i,
                    None if a else point,
                    point if a else None,
                    "Test",
                    value,
                    family,
                )
                db.execute(
                    "INSERT INTO measurements VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
                    (
                        i,
                        file,
                        line,
                        family,
                        data["Leva"],
                        data["Apoyo"],
                        "Test",
                        data["Medicion"],
                        family,
                        data["Resultado"],
                        None if f >= 2 else 0,
                        1 + k,
                    ),
                )
    db.commit()
    return db


if __name__ == "__main__":
    n = int(sys.argv[1])
    mode = sys.argv[2]
    db = seed(n)
    start = time.perf_counter()
    result = backend.export_excel(
        db, "Acumulado", **({"dashboards": False} if mode == "base" else {})
    )
    print(
        n,
        mode,
        round(time.perf_counter() - start, 2),
        round(resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024, 1),
        len(result),
    )
    Path(f"/tmp/{mode}{n}.xlsx").write_bytes(result)
