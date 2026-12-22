"""Synthetic/public-function adapter: independent static gate and Docker execution."""
import ast
import hashlib
import json
import os
from pathlib import Path
import re
import uuid
import subprocess
import tempfile

SAFE_IMPORTS = {"math", "statistics", "collections", "itertools", "functools", "operator", "decimal", "fractions"}
DENIED_NAMES = {"eval","exec","compile","open","input","globals","locals","vars","dir","getattr","setattr","delattr","__import__","breakpoint","help","exit","quit","memoryview","print","type","object","super"}
DRIVER = """import json, runpy, sys
solve=runpy.run_path('/work/candidate.py')['solve']
value=json.loads(sys.stdin.read())
print(json.dumps(solve(value),allow_nan=False,separators=(',',':')))
"""

class CodePolicyError(ValueError):
    pass

def validate_spec(t):
    if not isinstance(t["description"],str) or not 4<=len(t["description"])<=1600:
        raise CodePolicyError("description size")
    if not isinstance(t["cases"],list) or not 3<=len(t["cases"])<=20:
        raise CodePolicyError("three to twenty independent cases required")
    for case in t["cases"]:
        if not isinstance(case,dict) or set(case)!={"input","expected"}:
            raise CodePolicyError("case schema")
        if len(json.dumps(case,allow_nan=False))>8000:
            raise CodePolicyError("case too large")

def prompt_for(t, error):
    # Expected outputs remain outside the model prompt.
    return ("Write ONLY Python 3 source defining solve(value), returning a JSON-serializable result. "
            "No filesystem, network, OS, reflection, external packages or print. "
            "Use pure computation. Allowed modules: "+", ".join(sorted(SAFE_IMPORTS))+
            ". Synthetic task: "+t["description"]+
            ". Input examples (expected outputs withheld): "+json.dumps([x["input"] for x in t["cases"][:2]])+
            ". Previous validation category: "+error)

def review(source):
    source=source.strip()
    match=re.fullmatch(r"```(?:python|py)?\s*\n(.*?)\n```", source,re.S)
    if match: source=match.group(1)
    if len(source)>16000 or re.search(r"(sk-[A-Za-z0-9_-]{12,}|AIza[A-Za-z0-9_-]{20,}|gh[opst]_[A-Za-z0-9]{20,})",source):
        raise CodePolicyError("candidate size or suspected secret")
    tree=ast.parse(source)
    if sum(isinstance(x,ast.FunctionDef) and x.name=="solve" for x in tree.body)!=1:
        raise ValueError("missing solve function")
    for x in tree.body:
        if not isinstance(x,(ast.FunctionDef,ast.Import,ast.ImportFrom)):
            raise CodePolicyError("top-level code")
    for node in ast.walk(tree):
        if isinstance(node,(ast.Import,ast.ImportFrom)):
            modules=[a.name for a in node.names] if isinstance(node,ast.Import) else [node.module]
            if any(m not in SAFE_IMPORTS for m in modules) or (isinstance(node,ast.ImportFrom) and node.level):
                raise CodePolicyError("unauthorized import")
        if isinstance(node,ast.Name) and (node.id in DENIED_NAMES or node.id.startswith("_")):
            raise CodePolicyError("unauthorized name")
        if isinstance(node,ast.Attribute) and node.attr.startswith("_"):
            raise CodePolicyError("reflection")
        if isinstance(node,(ast.ClassDef,ast.AsyncFunctionDef,ast.Global,ast.Nonlocal)):
            raise CodePolicyError("unsupported construct")
        if isinstance(node,ast.FunctionDef) and node.decorator_list:
            raise CodePolicyError("decorators")
    return ast.unparse(tree)+"\n"

def docker_cmd(*args, **kwargs):
    # Even the Docker client receives no provider or repo credentials.
    return subprocess.run(["docker",*args],env={"PATH":os.defpath+"/usr/local/bin","HOME":"/tmp"},**kwargs)

def audit_code(source, cases):
    reviewed=review(source)
    # Public official image, resolved to immutable ID for this execution.
    docker_cmd("pull","python:3.12-slim",check=True,capture_output=True,timeout=120)
    image=docker_cmd("image","inspect","--format","{{.Id}}","python:3.12-slim",check=True,capture_output=True,text=True,timeout=10).stdout.strip()
    if not re.fullmatch(r"sha256:[a-f0-9]{64}",image): raise CodePolicyError("unverified image ID")
    with tempfile.TemporaryDirectory() as folder:
        p=Path(folder);p.chmod(0o755)
        (p/"candidate.py").write_text(reviewed);(p/"driver.py").write_text(DRIVER)
        for item in p.iterdir(): item.chmod(0o444)
        for case in cases:
            name="nexus-"+uuid.uuid4().hex
            try:
                result=docker_cmd("run","--rm","--name",name,"--log-driver","none","-i","--network","none","--read-only","--cap-drop","ALL",
                "--security-opt","no-new-privileges","--user","65534:65534","--memory","128m",
                "--cpus","0.5","--pids-limit","16","--ulimit","fsize=65536:65536",
                "--mount",f"type=bind,source={folder},target=/work,readonly",
                image,"python","-I","-B","/work/driver.py",input=json.dumps(case["input"]),
                capture_output=True,text=True,timeout=15)
            finally:
                docker_cmd("rm","-f",name,capture_output=True,timeout=10)
            if result.returncode or len(result.stdout)>65536:
                raise ValueError("candidate execution failed")
            if json.dumps(json.loads(result.stdout),sort_keys=True)!=json.dumps(case["expected"],sort_keys=True):
                raise ValueError("independent case mismatch")
    return reviewed,len(cases),image
