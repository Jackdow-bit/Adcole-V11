# Nexus Task Runner — restricted executable release

This is an actual GitHub push consumer for typed arithmetic tasks, **not a general-purpose agent**.
Any authorized chat with repository write access can submit a unique task JSON to multi-ia/tasks
on feature/multi-ai-pilot using the VERIFY record as a schema example (new unique ID, queued,
revision and attempts zero). Read the same record to retrieve state, validated expression and
evidence. Do not edit or reset a running or terminal record. Never submit confidential prompts or
measurements. Existing legacy records are skipped, including Engicom R3.

Operations: ratio, weighted_mean, difference. Python is deterministic; OpenRouter selects a
catalog-listed :free model and sets max prices to zero; Gemini is disabled unless current
free-tier-only billing is explicitly attested by the repository operator through
NEXUS_GEMINI_FREE_CONFIRMED. Free request balance is not guaranteed by catalog/key metadata;
HTTP failures are bounded. No paid fallback. Provider output is parsed as a restricted
arithmetic AST and interpreted rather than executed as unrestricted code. Independent numeric
oracle; invalid syntax/value causes retry, forbidden syntax or billing uncertainty stops.
Only a validated canonical expression and diagnostic categories are stored, not model responses.
Git push reservations precede provider calls; interruption conservatively consumes the attempt.
A new push or authorized workflow rerun can recover a running record. Global workflow concurrency
and non-forced Git updates prevent lost state; no autonomous scheduling. GitHub concurrency can
replace pending runs, so a run scans pending records. A failed task can delay later tasks until
another push; no production branch writes. Repository write access is the authorization boundary;
no per-chat authentication.

Excel editor supports explicit replacement of existing chart or worksheet XML parts and
audits all other parts against original hashes via Excel Expert V1. It does not validate
relationships, recalculate formulas, prove native Excel behavior, or recover the Engicom
generator. Use only on authorized local workbooks. No private workbook enters public CI.
Full coding agents, isolated external execution, private artifacts, automatic project adapters,
Engicom integration and Excel desktop certification remain pending.

Commands: Nexus / MultiIA (read master and project manuals); Nexus Ejecuta (submit supported
task); Nexus Estado (read task and workflow run); Nexus Recupera (inspect checkpoint and trigger
authorized rerun, no reset); Nexus Audita (compare evidence and independent test results);
Nexus LA (append verified evidence to manual); Nexus Diagnóstico (review jobs); Nexus Proveedores
(check free model catalog, account restrictions and run evidence). Command conventions are not
installed global tools. See IA-KB-001, IA-LA-020.

## Python function adapter
Use NEXUS-CODE-VERIFY-001.json as an example of the typed python_function contract.
The coordinator specifies a public synthetic description and 3–20 independently authored
JSON acceptance cases. Expected outputs are withheld from the provider. Generated solve(value)
source undergoes a static restriction gate and execution inside a per-case Docker container
with no network, read-only filesystem/mount, no repository files, no provider secrets, nonroot,
and bounded resources. The host checks exact JSON output; validated candidate is an Actions
artifact for 7 days, not executable source on the branch. Artifact delivery is confirmed
separately from the persisted test status. This supports standalone synthetic function
generation, not arbitrary repository patches, Engicom integration or unrestricted agents.
Never supply proprietary data in a task description or test cases.
