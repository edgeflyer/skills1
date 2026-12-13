"""Project verified artifacts onto the supplied contract. No renderer imports."""

import sys

sys.dont_write_bytecode = True
from common import *


def schema(c):
    if isinstance(c, list):
        fields = {}
        for v in c:
            if isinstance(v, str):
                fields[v] = {}
            elif isinstance(v, dict):
                key = v.get("key") or v.get("name") or v.get("field")
                if key:
                    fields[key] = v
                else:
                    fields.update(v)
        c = fields
    if not isinstance(c, dict):
        return {}, False
    if "properties" in c or c.get("type") == "object" or "$schema" in c:
        return c, True
    if set(c) == {"required"} and isinstance(c["required"], list):
        return schema(c["required"])
    return {
        "type": "object",
        "properties": {
            k: (
                x
                if isinstance(x, dict)
                else {"type": x}
                if x in ("string", "array", "integer", "object", "boolean", "number")
                else {}
            )
            for k, x in c.items()
        },
        "required": list(c),
    }, False


def errors(s, v, loc=""):
    types = {
        "string": str,
        "array": list,
        "integer": int,
        "number": (int, float),
        "object": dict,
        "boolean": bool,
        "null": type(None),
    }
    t = s.get("type", [])
    if isinstance(t, str):
        t = [t]
    if v is None and s.get("nullable"):
        return []
    if t and not any(
        isinstance(v, types.get(x, object)) and not (x in ("integer", "number") and isinstance(v, bool))
        for x in t
    ):
        return [(loc, "expected " + str(t))]
    if "enum" in s and v not in s["enum"]:
        return [(loc, "choose from " + packed(s["enum"]))]
    if "const" in s and v != s["const"]:
        return [(loc, "must equal " + packed(s["const"]))]
    out = []
    if isinstance(v, dict):
        props = s.get("properties", {})
        out.extend((loc + "." + k, "required") for k in s.get("required", []) if k not in v)
        for k, val in v.items():
            if k in props:
                out += errors(props[k], val, loc + "." + k)
            elif s.get("additionalProperties") == False:
                out.append((loc + "." + k, "undeclared key"))
    elif isinstance(v, list):
        if len(v) < s.get("minItems", 0):
            out.append((loc, "too few items"))
        for j, item in enumerate(v):
            out += errors(s.get("items", {}), item, f"{loc}[{j}]")
    elif isinstance(v, str) and len(v) < s.get("minLength", 0):
        out.append((loc, "too short"))
    return out


def project(db, meta, cv, status):
    s, strict = schema(db.get("contract"))
    verified = status == "complete"
    paths = meta.get("paths", {})
    base = {
        "case_id": db["case_id"],
        "status": status,
        "sources": meta.get("sources", db.get("files", [])),
        "uncertainty": meta.get("uncertainty", db.get("uncertainty", [])),
        "change_records": meta.get("changes", []),
        "artifacts": paths,
        "version": VERSION,
    }
    if not verified and not base["uncertainty"]:
        base["uncertainty"] = [issue("undeterminable", "result", "pending verification")]
    known = {
        **paths,
        **base,
        "editable_svg": paths.get("svg"),
        "source_file": paths.get("svg"),
        "editable_source": paths.get("svg"),
        "validation_report": paths.get("validation"),
        "main_result": paths.get("svg"),
        "exports": {k: v for k, v in paths.items() if k in ("pdf", "png")},
        "input_id": db["case_id"],
    }
    missing = object()

    def field(k, rule, given, depth=0):
        if not isinstance(rule, dict):
            rule = {}
        if k == "status":
            choices = rule.get("enum", [rule["const"]] if "const" in rule else [])
            options = (
                ["complete", "success", "completed", "ok", "done"]
                if verified
                else [status, "incomplete", "partial", "blocked", "failed", "error", "pending"]
            )
            return next((x for x in options if not choices or x in choices), None)
        if k == "case_id":
            return db["case_id"]
        val = given if given is not missing else known.get(k, missing)
        if val is missing:
            for ext in ("svg", "png", "pdf"):
                if re.search(r"(^|_)" + ext + r"($|_)", k.lower()) and ext in paths:
                    val = paths[ext]
        if "properties" in rule and not (
            given is None and ("null" in rule.get("type", []) or rule.get("nullable"))
        ):
            obj = val if isinstance(val, dict) else {}
            result = {}
            for key, sub in rule["properties"].items():
                value = field(key, sub, obj.get(key, missing), depth + 1)
                if value is not missing and (
                    key in rule.get("required", []) or value is not None or key in obj
                ):
                    result[key] = value
            if rule.get("additionalProperties", True) != False:
                for key, item in obj.items():
                    result.setdefault(key, item)
            return result
        if val is missing:
            if "const" in rule:
                return rule["const"]
            if "default" in rule:
                return rule["default"]
            if rule.get("type") == "array":
                return []
            if "null" in rule.get("type", []) or rule.get("nullable"):
                return None
        if isinstance(val, list) and "items" in rule:
            return [field(str(i), rule["items"], x, depth + 1) for i, x in enumerate(val)]
        return val

    result = field("", s, cv)
    if not strict:
        for k, v in base.items():
            result.setdefault(k, v)
        for k in ("status", "case_id"):
            if k not in s.get("properties", {}):
                result[k] = base[k]
    elif s.get("additionalProperties", True) != False:
        for k in ("case_id", "uncertainty", "sources", "change_records"):
            result.setdefault(k, base[k])
    problems = errors(s, result)
    if (
        strict
        and verified
        and not problems
        and '"nullable"' not in packed(s)
        and '"$ref"' not in packed(s)
    ):
        try:
            import jsonschema

            jsonschema.validate(result, s)
        except ImportError:
            pass
        except Exception as ex:
            problems.append((".".join(map(str, getattr(ex, "path", []))), str(ex).splitlines()[0][:220]))
    return result, problems


def skeleton(db):
    if (OUT / "run_state.json").exists():
        return
    result, _ = project(db, {}, {}, "incomplete")
    write(OUT / "result.json", result)
    write(
        OUT / "progress.json",
        dict(case_id=db["case_id"], status="incomplete", reason="awaiting verified drawing"),
    )


def aliases(folder, result, meta):
    paths = meta["paths"]

    def visit(v, k=""):
        if k in (
            "uncertainty",
            "sources",
            "where",
            "quote",
            "source_file",
            "change_records",
            "before",
            "after",
            "inputs",
        ):
            return
        if isinstance(v, dict):
            for key, item in v.items():
                visit(item, key)
        elif isinstance(v, list):
            for x in v:
                visit(x, k)
        elif (
            isinstance(v, str)
            and re.search(r"\.(svg|pdf|png|csv|json)$", v, re.I)
            and not re.search(r"source_file|quote|detail|text|label|input|^before$|^after$", k)
        ):
            ext = v.rsplit(".", 1)[1].lower()
            if ext in ("json", "csv") and not re.search(
                r"path|file|map|report|validation|record|diff", k
            ):
                return
            name = safe(v)
            original = paths.get(ext)
            if ext in ("json", "csv"):
                original = next(
                    (
                        p
                        for key, p in paths.items()
                        if p.endswith("." + ext) and (key in k or Path(name).name == p)
                    ),
                    None,
                )
                if not original and "map" in k:
                    original = "element_map." + ext
            if original and name != original:
                if name.startswith("source/") or name in (
                    "result.json",
                    "run_state.json",
                    "validation.json",
                ):
                    fail("contract", k, "Choose a separate export subdirectory.")
                if not (folder / original).is_file():
                    fail("artifact", original, "Rerun build after restoring the missing artifact.")
                dest = folder / name
                if dest.exists() and digest(dest) != digest(folder / original):
                    fail("contract", k, "Avoid collisions with existing output files.")
                if not dest.exists():
                    write(dest, (folder / original).read_bytes())

    visit(result)


def seal(folder, db, meta, cv):
    result, problems = project(db, meta, cv, "complete")
    fails = [
        dict(category="contract", where="result" + k, hint="Set contract_values" + k + " (" + why + ")")
        for k, why in problems[:10]
    ]
    if not fails:
        try:
            aliases(folder, result, meta)
        except Problem as ex:
            fails.append(ex.item)
    if fails and folder == OUT and meta.get("status") == "complete":
        return fails
    if fails:
        result, _ = project(db, meta, cv, "partial")
    meta.update(status="partial" if fails else "complete", hard_fails=fails)
    write(folder / "run_state.json", meta)
    write(folder / "result.json", result)
    return fails


def publish(stage):
    """Swap populated directories on Linux/macOS; commit result last for bind mounts."""
    import ctypes

    if not OUT.exists():
        os.replace(stage, OUT)
        return
    if stage.stat().st_dev == OUT.stat().st_dev:
        libc = ctypes.CDLL(None, use_errno=True)
        args = (os.fsencode(stage), os.fsencode(OUT))
        if hasattr(libc, "renameat2") and libc.renameat2(-100, args[0], -100, args[1], 2) == 0:
            return
        if hasattr(libc, "renamex_np") and libc.renamex_np(*args, 2) == 0:
            return
        if not os.path.ismount(OUT):
            backup = WORK / "last-output"
            if backup.exists():
                shutil.rmtree(backup)
            try:
                os.rename(OUT, backup)
            except OSError:
                pass
            else:
                try:
                    os.rename(stage, OUT)
                except Exception:
                    os.rename(backup, OUT)
                    raise
                return
    # Non-renamable mountpoint. Stage all replacements before committing any.
    with tempfile.TemporaryDirectory(dir=OUT) as td:
        cache = Path(td)
        shutil.copytree(stage, cache / "incoming")
        old = cache / "old"
        old.mkdir()
        moved = []
        try:
            for p in sorted((cache / "incoming").iterdir(), key=lambda x: x.name == "result.json"):
                dest = OUT / p.name
                if dest.exists():
                    os.replace(dest, old / p.name)
                moved.append(dest)
                os.replace(p, dest)
        except Exception:
            for d in reversed(moved):
                if d.exists():
                    os.replace(d, cache / "incoming" / d.name)
                if (old / d.name).exists():
                    os.replace(old / d.name, d)
            raise


def stop(db, errors, action="repair_spec", status="incomplete"):
    write(WORK / "last_failure.json", dict(status=status, hard_fails=errors))
    if not (OUT / "run_state.json").exists():
        result, _ = project(
            db,
            {
                "uncertainty": [
                    issue(
                        "runtime_failure"
                        if e["category"] in ("export", "artifact")
                        else "undeterminable",
                        e["where"],
                        e["hint"],
                    )
                    for e in errors
                ]
            },
            {},
            status,
        )
        write(OUT / "result.json", result)
        write(OUT / "progress.json", dict(case_id=db["case_id"], status=status, hard_fails=errors))
    emit(status, errors, action)


def finish():
    db = read(INDEX, {"case_id": "unknown", "contract": {}})
    pending = WORK / "pending"
    folder = pending if (pending / "run_state.json").exists() else OUT
    meta = read(folder / "run_state.json")
    if not meta:
        previous = read(WORK / "last_failure.json", {})
        stop(
            db,
            previous.get("hard_fails")
            or [
                dict(
                    category="artifact",
                    where="drawing",
                    hint="Run prepare then build with cited materials.",
                )
            ],
            "final",
            previous.get("status", "incomplete"),
        )
        return
    spec = read(SPEC, {})
    if meta["case_id"] != db["case_id"] or any(
        not (folder / p).is_file() or digest(folder / p) != h for p, h in meta["hashes"].items()
    ):
        stop(
            db,
            [
                dict(
                    category="artifact",
                    where="verified files",
                    hint="Restore the matching files or rebuild.",
                )
            ],
            "final",
            "blocked",
        )
        return
    cv = spec.get("contract_values", {})
    if (
        sha(packed({k: v for k, v in spec.items() if k != "contract_values"}).encode())
        != meta["spec_sha256"]
    ):
        emit(meta["status"], meta["hard_fails"], "final")
        return
    failures = seal(folder, db, meta, cv)
    if folder == pending and not failures:
        publish(pending)
        if pending.exists():
            shutil.rmtree(pending)
    emit("partial" if failures else meta["status"], failures, "repair_contract" if failures else "done")


if __name__ == "__main__":
    try:
        finish()
    except Exception as e:
        emit(
            "incomplete",
            [dict(category="contract", where="schematic_spec.json", hint=str(e)[:220])],
            "final",
        )
