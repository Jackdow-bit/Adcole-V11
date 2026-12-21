"""Local checkpoint storage; no provider calls or remote persistence."""
import json
import sqlite3

class Checkpoints:
    def __init__(self, path):
        self.path = path
        with sqlite3.connect(path) as db:
            db.execute("CREATE TABLE IF NOT EXISTS checkpoints (task_id TEXT NOT NULL, revision INTEGER NOT NULL, payload TEXT NOT NULL, PRIMARY KEY(task_id, revision))")

    def save(self, state, expected_revision=None):
        task_id = state["task_id"]
        if not isinstance(task_id, str) or not task_id.strip():
            raise ValueError("Invalid task ID")
        with sqlite3.connect(self.path) as db:
            db.execute("BEGIN IMMEDIATE")
            latest = db.execute("SELECT MAX(revision) FROM checkpoints WHERE task_id=?", (task_id,)).fetchone()[0]
            if latest != expected_revision:
                raise ValueError("Revision conflict")
            revision = 0 if latest is None else latest + 1
            record = dict(state, revision=revision)
            db.execute("INSERT INTO checkpoints VALUES (?,?,?)", (task_id, revision, json.dumps(record, allow_nan=False)))
        return record

    def load(self, task_id):
        with sqlite3.connect(self.path) as db:
            row = db.execute("SELECT payload FROM checkpoints WHERE task_id=? ORDER BY revision DESC LIMIT 1", (task_id,)).fetchone()
        return json.loads(row[0]) if row else None

def self_test():
    import tempfile
    from pathlib import Path
    with tempfile.TemporaryDirectory() as folder:
        path = str(Path(folder) / "pilot.db")
        first = Checkpoints(path).save({"task_id":"DEMO-001","provider":"ChatGPT","completed":["requirements"],"next_action":"calculate"})
        resumed = Checkpoints(path).load("DEMO-001")
        assert resumed == first
        second = Checkpoints(path).save(dict(resumed, provider="Gemini", completed=["requirements","calculate"], next_action="review"), expected_revision=0)
        assert Checkpoints(path).load("DEMO-001") == second
        try:
            Checkpoints(path).save(first, expected_revision=0)
        except ValueError:
            pass
        else:
            raise AssertionError("Stale write accepted")
        assert Checkpoints(path).load("DEMO-001") == second
        assert Checkpoints(path).load("missing") is None
        print("PASS: reopen, resume, revision conflict, isolation by task ID")

if __name__ == "__main__":
    self_test()
