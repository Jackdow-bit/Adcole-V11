"""Excel Expert V1: deterministic package audit, no generated-code execution."""
import argparse, hashlib, json, zipfile, pathlib, xml.etree.ElementTree as ET
from checkpoints import Checkpoints

def manifest(path):
    with zipfile.ZipFile(path) as z:
        names=z.namelist()
        if len(names)!=len(set(names)) or z.testzip() is not None:
            raise ValueError("Invalid package")
        if sum(i.file_size for i in z.infolist())>200_000_000:
            raise ValueError("Package too large")
        for n in names:
            if n.endswith((".xml",".rels")):
                ET.fromstring(z.read(n))
        return {n:hashlib.sha256(z.read(n)).hexdigest() for n in names}

def compare(before,after,allowed):
    a,b=manifest(before),manifest(after)
    changed=sorted(n for n in a.keys()|b.keys() if a.get(n)!=b.get(n))
    return {"parts_before":len(a),"parts_after":len(b),"changed":changed,"unauthorized":sorted(set(changed)-set(allowed)),"pass":a.keys()==b.keys() and set(changed)<=set(allowed)}

def validate_task(t):
    required=("project_id","task_id","description","input_ref","sheet","allowed_parts","protected_parts","acceptance","visual_refs","budget_mxn","max_attempts","output_format","classification")
    if any(k not in t for k in required): raise ValueError("Missing fields")
    if t["budget_mxn"]!=0 or type(t["max_attempts"]) is not int or not 1<=t["max_attempts"]<=3: raise ValueError("Budget or attempts")
    if t["classification"]!="synthetic" or t["output_format"]!="xlsx": raise ValueError("Public CI accepts synthetic XLSX only")
    if set(t["allowed_parts"]) & set(t["protected_parts"]): raise ValueError("Conflicting scope")
    return t

def main():
    p=argparse.ArgumentParser()
    p.add_argument("task")
    p.add_argument("before")
    p.add_argument("after")
    p.add_argument("--report",default="integrity.json")
    p.add_argument("--db",default="checkpoint.db")
    a=p.parse_args()
    t=validate_task(json.loads(pathlib.Path(a.task).read_text()))
    db=Checkpoints(a.db)
    old=db.load(t["task_id"])
    result=compare(a.before,a.after,t["allowed_parts"])
    db.save({"task_id":t["task_id"],"result":result,"next_action":"visual_validation" if result["pass"] else "blocked"},expected_revision=old["revision"] if old else None)
    pathlib.Path(a.report).write_text(json.dumps(result,indent=2))
    print(json.dumps(result))
    if not result["pass"]: raise SystemExit(1)

if __name__=="__main__": main()
