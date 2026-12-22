import copy
import unittest
from pathlib import Path
from nexus_runner import audit, evaluate, run_task, validate, SafetyStop

def task():
    return dict(schema_version=1,task_id="TEST-001",project_id="Nexus",classification="synthetic",
        budget_mxn=0,max_attempts=3,target_branch="feature/multi-ai-pilot",kind="expression",
        operation="ratio",provider="python",status="queued",revision=0,attempts=0,evidence=[],
        source_commit="0"*40)

class RunnerTests(unittest.TestCase):
    def test_independent_gate(self):
        self.assertEqual(audit("a/b","ratio"),6)
        with self.assertRaises(ValueError): audit("a+b","ratio")
    def test_security(self):
        for expr in ["__import__('os')","a.__class__","open('x')","a**b","[a][0]"]:
            with self.subTest(expr=expr),self.assertRaises(SafetyStop):
                evaluate(expr,{"a":1,"b":2,"c":3})
    def test_policy(self):
        for k,v in [("target_branch","main"),("budget_mxn",1),("classification","private"),("max_attempts",4)]:
            t=task();t[k]=v
            with self.assertRaises(SafetyStop): validate(t,Path("TEST-001.json"))
        validate(task(),Path("TEST-001.json"))
    def test_recovery(self):
        seq=iter(["a+b","a/b"]); checkpoints=[]
        result=run_task(task(),lambda x:checkpoints.append(copy.deepcopy(x)),lambda *_:(next(seq),"fixture",0))
        self.assertEqual((result["status"],result["attempts"]),("passed",2))
        self.assertEqual([x["status"] for x in checkpoints],["running","queued","running","passed"])
    def test_three(self):
        calls=[]
        def bad(*args):
            calls.append(args);return "a+b","fixture",0
        r=run_task(task(),lambda _:None,bad)
        self.assertEqual((r["status"],r["attempts"],len(calls)),("failed",3,3))
    def test_duplicate(self):
        t=task();t["status"]="passed"
        self.assertIs(run_task(t,lambda _:self.fail("duplicate write"),lambda *_:self.fail("duplicate execution")),t)
    def test_interrupted(self):
        t=task();t.update(status="running",attempts=1)
        r=run_task(t,lambda _:None)
        self.assertEqual((r["status"],r["attempts"]),("passed",2))
        self.assertEqual(r["evidence"][0]["outcome"],"interrupted_or_unconfirmed")
    def test_security_stops_now(self):
        r=run_task(task(),lambda _:None,lambda *_:("__import__('os')","fixture",0))
        self.assertEqual((r["status"],r["attempts"]),("blocked",1))

if __name__=="__main__": unittest.main()

class ExcelTests(unittest.TestCase):
    def test_selective_edit(self):
        import tempfile,zipfile
        from excel_editor import replace_parts
        with tempfile.TemporaryDirectory() as d:
            src=Path(d)/"base.xlsx"; out=Path(d)/"new.xlsx"
            with zipfile.ZipFile(src,"w") as z:
                for n in ("xl/worksheets/sheet1.xml","xl/slicerCaches/slicerCache1.xml","xl/pivotTables/pivotTable1.xml"):
                    z.writestr(n,b"<x/>")
            r=replace_parts(src,out,{"xl/worksheets/sheet1.xml":b"<x><y/></x>"},["xl/worksheets/sheet1.xml"])
            self.assertTrue(r["pass"]);self.assertFalse(r["native_excel_certified"])
            self.assertEqual(r["changed"],["xl/worksheets/sheet1.xml"])
            with self.assertRaises(ValueError):
                replace_parts(src,Path(d)/"bad.xlsx",{"xl/slicerCaches/slicerCache1.xml":b"<y/>"},["xl/slicerCaches/slicerCache1.xml"])

class CodeTests(unittest.TestCase):
    def test_code_review(self):
        from nexus_code import review,CodePolicyError
        self.assertIn("def solve",review("def solve(value):\n return sorted(value)"))
        for src in ("import os\ndef solve(value): return value",
                    "def solve(value): return open('x').read()",
                    "def solve(value): return value.__class__",
                    "print('x')\ndef solve(value): return value"):
            with self.assertRaises(CodePolicyError):
                review(src)
    def test_code_contract(self):
        t=task();t.update(kind="python_function",operation="solve",provider="openrouter",
            description="Return sorted unique inputs",cases=[{"input":[2,1,2],"expected":[1,2]},
                {"input":[],"expected":[]},{"input":[4,3],"expected":[3,4]}])
        validate(t,Path("TEST-001.json"))
