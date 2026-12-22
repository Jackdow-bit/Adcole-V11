"""Persistent, bounded Nexus runner. Only approved typed operations; no arbitrary shell."""
import ast
import hashlib
import json
import math
import operator
import os
from pathlib import Path
import re
import subprocess
import urllib.request
import urllib.error
from checkpoints import Checkpoints
from nexus_code import validate_spec, prompt_for, audit_code, CodePolicyError

BRANCH = "feature/multi-ai-pilot"
TASKS = Path("multi-ia/tasks")
TERMINAL = {"passed", "failed", "blocked"}
OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul,
       ast.Div: operator.truediv, ast.Mod: operator.mod}
FUNCTIONS = {"min": min, "max": max, "abs": abs, "round": round}
NAMES = {"a", "b", "c"}
KINDS = {"expression", "python_function"}
FIELDS = {"schema_version", "task_id", "project_id", "classification", "budget_mxn",
          "max_attempts", "target_branch", "kind", "operation", "provider", "status",
          "revision", "attempts", "evidence", "source_commit"}
OPERATIONS = {"ratio": ("a divided by b", lambda a,b,c: a/b),
              "weighted_mean": ("(a*b+c)/(b+1)", lambda a,b,c: (a*b+c)/(b+1)),
              "difference": ("a minus b", lambda a,b,c: a-b)}
class SafetyStop(Exception):
    pass

def validate(t, path):
    extra={"description","cases"} if t.get("kind")=="python_function" else set()
    if set(t) != FIELDS|extra or t["schema_version"] != 1:
        raise SafetyStop("schema")
    if not re.fullmatch(r"[A-Z0-9][A-Z0-9-]{1,79}", t["task_id"]) or path.stem != t["task_id"]:
        raise SafetyStop("task identity")
    if t["project_id"] != "Nexus" or t["classification"] != "synthetic":
        raise SafetyStop("project/classification")
    if type(t["budget_mxn"]) is not int or t["budget_mxn"] != 0 or t["max_attempts"] != 3:
        raise SafetyStop("budget/attempt policy")
    if t["target_branch"] != BRANCH or t["kind"] not in KINDS or (t["kind"]=="expression" and t["operation"] not in OPERATIONS) or (t["kind"]=="python_function" and t["operation"]!="solve"):
        raise SafetyStop("scope")
    if t["kind"]=="python_function":
        validate_spec(t)
        if t["provider"]=="python": raise SafetyStop("code generation requires AI provider")
    if t["provider"] not in ("openrouter", "gemini", "python"):
        raise SafetyStop("provider")
    if type(t["attempts"]) is not int or not 0 <= t["attempts"] <= 3:
        raise SafetyStop("attempts")
    if type(t["revision"]) is not int or t["revision"] < 0:
        raise SafetyStop("revision")
    if t["status"] not in {"queued", "running"} | TERMINAL:
        raise SafetyStop("state")
    if not isinstance(t["evidence"], list) or len(t["evidence"]) > 10:
        raise SafetyStop("evidence")
    if not re.fullmatch(r"[a-f0-9]{40}", t["source_commit"]):
        raise SafetyStop("source")

def evaluate(source, values):
    # Interpret a small Python expression grammar; never eval/exec model output.
    if len(source) > 512:
        raise SafetyStop("candidate length")
    root = ast.parse(source, mode="eval")
    if sum(1 for _ in ast.walk(root)) > 70:
        raise SafetyStop("candidate complexity")
    def walk(n):
        if isinstance(n, ast.Constant) and type(n.value) in (int,float):
            v = n.value
        elif isinstance(n, ast.Name) and n.id in NAMES:
            v = values[n.id]
        elif isinstance(n, ast.UnaryOp) and type(n.op) in (ast.UAdd, ast.USub):
            v = walk(n.operand) * (-1 if isinstance(n.op,ast.USub) else 1)
        elif isinstance(n, ast.BinOp) and type(n.op) in OPS:
            v = OPS[type(n.op)](walk(n.left),walk(n.right))
        elif isinstance(n, ast.Call) and isinstance(n.func,ast.Name) and n.func.id in FUNCTIONS and not n.keywords and 1 <= len(n.args) <= 3:
            v = FUNCTIONS[n.func.id](*(walk(a) for a in n.args))
        else:
            raise SafetyStop("unauthorized candidate syntax")
        if type(v) not in (int,float) or not math.isfinite(v) or abs(v)>1e12:
            raise SafetyStop("numeric bounds")
        return v
    return walk(root.body)

def audit(source, operation):
    expected = OPERATIONS[operation][1]
    cases = [(90,100,3),(2,7,-4),(-8,3,1),(0,9,5),(1000,11,7),(1.25,2.5,-1)]
    for a,b,c in cases:
        actual = evaluate(source, {"a":a,"b":b,"c":c})
        if not math.isclose(actual, expected(a,b,c), rel_tol=1e-10, abs_tol=1e-12):
            raise ValueError("independent numeric mismatch")
    return len(cases)

def api(url, headers, body=None):
    req = urllib.request.Request(url,headers=headers,data=None if body is None else json.dumps(body).encode())
    try:
        with urllib.request.urlopen(req,timeout=45) as resp:
            return json.load(resp)
    except urllib.error.HTTPError as e:
        if e.code in (401,402,403): raise SafetyStop("provider authorization/billing") from None
        raise RuntimeError("provider HTTP "+str(e.code)) from None

def choose_provider(preferred):
    # Gemini's catalog cannot attest current account billing; require explicit
    # current operator confirmation outside the task record.
    if preferred == "gemini" and os.environ.get("NEXUS_GEMINI_FREE_CONFIRMED") == "yes" and os.environ.get("GEMINI_API_KEY"):
        return "gemini"
    if preferred in ("gemini","openrouter") and os.environ.get("OPENROUTER_API_KEY"):
        return "openrouter"
    if preferred == "python":
        return "python"
    raise SafetyStop("no verified free provider credentials")

def generate(provider, operation, previous_error):
    desc = OPERATIONS[operation][0]
    prompt = "Return only a Python arithmetic expression in variables a,b,c computing "+desc+". Allowed operators + - * / %, functions min,max,abs,round. No code fences, imports, attributes, statements. Previous validation: "+previous_error
    if provider == "python":
        return {"ratio":"a/b","weighted_mean":"(a*b+c)/(b+1)","difference":"a-b"}[operation], "local", 0
    return call_model(provider,prompt)

def call_model(provider,prompt):
    if provider == "gemini":
        h={"x-goog-api-key":os.environ["GEMINI_API_KEY"],"Content-Type":"application/json"}
        model="gemini-flash-lite-latest"
        base="https://generativelanguage.googleapis.com/v1beta/models/"+model
        meta=api(base,h)
        if "generateContent" not in meta.get("supportedGenerationMethods",[]): raise RuntimeError("model unavailable")
        d=api(base+":generateContent",h,{"contents":[{"parts":[{"text":prompt}]}],"generationConfig":{"maxOutputTokens":2048}})
        return "".join(p.get("text","") for p in d["candidates"][0]["content"]["parts"] if not p.get("thought")).strip(),model,None
    h={"Authorization":"Bearer "+os.environ["OPENROUTER_API_KEY"],"Content-Type":"application/json"}
    base="https://openrouter.ai/api/v1"
    key=api(base+"/key",h)["data"]
    if key.get("limit_remaining") is not None and key["limit_remaining"] < 0:
        raise SafetyStop("quota")
    models=api(base+"/models",h)["data"]
    free=[m["id"] for m in models if m["id"].endswith(":free") and m.get("pricing",{}).get("prompt") in ("0","0.0",0) and m.get("pricing",{}).get("completion") in ("0","0.0",0)]
    preferred="nvidia/nemotron-3-nano-omni-30b-a3b-reasoning:free"
    if not free: raise SafetyStop("no zero-price model")
    model=preferred if preferred in free else sorted(free)[0]
    d=api(base+"/chat/completions",h,{"model":model,"messages":[{"role":"user","content":prompt}],"max_tokens":2048,"provider":{"allow_fallbacks":False,"max_price":{"prompt":0,"completion":0}}})
    if d.get("usage",{}).get("cost") != 0:
        raise SafetyStop("zero charge not confirmed")
    return d["choices"][0]["message"]["content"].strip(),model,0

def run_task(t, persist, generator=generate):
    """Persist reservation BEFORE provider call; interruption consumes reservation."""
    if t["status"] in TERMINAL:
        return t
    if t["status"] == "running":
        t["evidence"].append({"attempt":t["attempts"],"outcome":"interrupted_or_unconfirmed"})
        t["status"]="queued"
        persist(t)
    error="none"
    while t["attempts"] < 3:
        try:
            preferred=t["provider"]
            if t["evidence"] and t["evidence"][-1].get("outcome")=="failed":
                last=t["evidence"][-1].get("provider")
                if last=="gemini": preferred="openrouter"
                elif last=="openrouter" and os.environ.get("NEXUS_GEMINI_FREE_CONFIRMED")=="yes" and os.environ.get("GEMINI_API_KEY"): preferred="gemini"
            provider=choose_provider(preferred)
        except SafetyStop:
            t["status"]="blocked"; persist(t); return t
        t["attempts"]+=1
        t["status"]="running"
        persist(t)
        record={"attempt":t["attempts"],"provider":provider}
        try:
            if t["kind"]=="python_function":
                source,model,cost=call_model(provider,prompt_for(t,error))
            else:
                source,model,cost=generator(provider,t["operation"],error)
            record.update(model=model,cost_usd=cost,candidate_sha256=hashlib.sha256(source.encode()).hexdigest())
            if t["kind"]=="python_function":
                reviewed,n,image=audit_code(source,t["cases"])
                # Do not publish generated Python directly. Save only a reviewed
                # candidate as a workflow artifact, not as executable repo code.
                folder=Path(os.environ["RUNNER_TEMP"])/"nexus-reviewed"
                folder.mkdir(exist_ok=True)
                (folder/(t["task_id"]+".py")).write_text(reviewed)
                record.update(cases_passed=n,reviewed_sha256=hashlib.sha256(reviewed.encode()).hexdigest(),
                              image_id=image,artifact="nexus-reviewed",native_repo_integration=False)
            else:
                record["cases_passed"]=audit(source,t["operation"])
                record["expression"]=ast.unparse(ast.parse(source,mode="eval"))
            record["outcome"]="passed"
            t["evidence"].append(record)
            t["status"]="passed"; persist(t); return t
        except (SafetyStop,CodePolicyError):
            record["outcome"]="security_or_billing_stop"
            t["status"]="blocked"; t["evidence"].append(record); persist(t); return t
        except Exception as exc:
            error=type(exc).__name__
            record.update(outcome="failed",error=error)
            t["evidence"].append(record)
            t["status"]="queued" if t["attempts"]<3 else "failed"
            persist(t)
    if t["status"]!="failed":
        t["status"]="failed"; persist(t)
    return t

def git(*args):
    return subprocess.check_output(["git",*args],text=True).strip()

def main():
    if os.environ.get("GITHUB_REF") != "refs/heads/"+BRANCH or git("branch","--show-current") != BRANCH:
        raise SafetyStop("wrong branch")
    run=os.environ.get("GITHUB_RUN_ID","")
    if not run.isdigit(): raise SafetyStop("missing runtime evidence")
    git("fetch","--no-tags","origin","refs/heads/docs/multi-ia-lecciones-aprendidas")
    manual=git("show","FETCH_HEAD:docs/multi-ia/IA-KB-001.md")
    if "IA-LA-020" not in manual: raise SafetyStop("master manual missing")
    print("Master manual SHA256:",hashlib.sha256(manual.encode()).hexdigest())
    db=Checkpoints(os.environ["RUNNER_TEMP"]+"/nexus.db")
    for path in sorted(TASKS.glob("*.json")):
        t=json.loads(path.read_text())
        if t.get("schema_version") != 1 or "kind" not in t:
            continue # legacy records are not silently executed
        validate(t,path)
        if t["status"] in TERMINAL: continue
        def persist(state):
            state["revision"]+=1
            if state["evidence"]:
                state["evidence"][-1].setdefault("run",run)
                state["evidence"][-1].setdefault("runner_commit",os.environ.get("GITHUB_SHA","unknown"))
            prior=db.load(state["task_id"])
            db.save({"task_id":state["task_id"],"state":state}, prior["revision"] if prior else None)
            path.write_text(json.dumps(state,indent=2,allow_nan=False)+"\n")
            git("add","--",str(path)); git("commit","-m",f"Nexus {state['task_id']} r{state['revision']} run {run}")
            # Non-forced push is a compare-and-swap against concurrent edits.
            git("push","origin","HEAD:refs/heads/"+BRANCH)
        final=run_task(t,persist)
        print(json.dumps({"task":final["task_id"],"status":final["status"],"attempts":final["attempts"],"run":run}))
        if final["status"]!="passed": raise SystemExit(1)

if __name__=="__main__":
    main()
