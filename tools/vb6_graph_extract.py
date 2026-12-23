"""
VB6 / SQL Server / Crystal Reports structural extractor for graphify.

graphify has no VB6 parser (.bas/.frm/.ctl are not detected, and .cls is
misread as Salesforce Apex), so this script produces graphify-schema
extraction JSON for the legacy LIS code base and "connects the dots" across
projects:

  vbp project  --contains-->        module (.bas/.cls/.frm/.ctl)
  module       --defines-->         procedure (Sub/Function/Property)
  procedure    --calls-->           procedure  (same module / public in project)
  procedure    --creates_object-->  class module of another project (CreateObject("Proj.Class"))
  procedure    --loads_plugin-->    MessageDef plugin contract (dynamic CreateObject(x & ".MessageDef"))
  procedure    --calls_sp-->        SQL stored procedure (string literal "sp_...")
  procedure    --uses_api-->        Win32 / native DLL (Declare ... Lib "x")
  project      --references-->      typelib / OCX
  module       --uses_control-->    ActiveX control class (frm designer "Begin Lib.Class")
  module       --identical_copy-->  module with byte-identical content elsewhere
  sql proc     --reads/writes-->    sql table / view
  crystal rpt  --calls_sp-->        SQL stored procedure
  vbg group    --groups-->          project

Usage (from repo root):
  python tools/vb6_graph_extract.py . graphify-out/.graphify_vb6.json

Pure stdlib; safe to re-run. Node ids are [a-z0-9_] only.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import sys
from collections import defaultdict
from pathlib import Path

# ---------------------------------------------------------------- config
# Path fragments (case-insensitive) that mark developer-machine copies, backups,
# build output, vendored libs and runtime data. These would otherwise duplicate
# every node and flood the graph.
SKIP_PARTS = (
    "-luis-pc", "-l-wrfabroa", " - copy", "copy of ", "\\backup", "/backup",
    "new folder", "\\obj\\", "/obj/", "\\bin\\", "/bin/", "graphify-out",
    "hostspooler", "reqspooler", "msglog", "comtranslog", "errorlog",
    "\\log\\", "/log/", "\\logs\\", "/logs/", "\\resources\\", "/resources/",
)
SRC_EXT = {".bas", ".cls", ".frm", ".ctl", ".dsr"}
TYPELIB_SKIP = {"stdole2.tlb", "ole automation"}
MAX_CALL_EDGES_PER_PROC = 60


def skipped(p: Path) -> bool:
    s = str(p).lower()
    return any(x in s for x in SKIP_PARTS)


def slug(*parts: str) -> str:
    s = "_".join(parts).lower()
    s = re.sub(r"[^a-z0-9]+", "_", s).strip("_")
    return s


def read_text(p: Path) -> str:
    raw = p.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16", errors="ignore")
    return raw.decode("cp1252", errors="ignore")


class G:
    def __init__(self, root: Path):
        self.root = root
        self.nodes: dict[str, dict] = {}
        self.edges: list[dict] = []
        self._edge_keys: set = set()

    def rel(self, p: Path) -> str:
        try:
            return str(p.resolve().relative_to(self.root.resolve())).replace("\\", "/")
        except ValueError:
            return str(p).replace("\\", "/")

    def node(self, nid, label, source_file, file_type="code", loc=None, **extra):
        if nid not in self.nodes:
            n = {"id": nid, "label": label, "file_type": file_type,
                 "source_file": source_file}
            if loc:
                n["source_location"] = loc
            n.update(extra)
            self.nodes[nid] = n
        return nid

    def edge(self, s, t, rel, source_file, conf="EXTRACTED", loc=None, weight=1.0):
        if s == t:
            return
        k = (s, t, rel)
        if k in self._edge_keys:
            return
        self._edge_keys.add(k)
        e = {"source": s, "target": t, "relation": rel, "confidence": conf,
             "source_file": source_file, "weight": weight}
        if loc:
            e["source_location"] = loc
        self.edges.append(e)


# ---------------------------------------------------------------- VB parsing
PROC_RE = re.compile(
    r"^\s*(?:(Public|Private|Friend|Global)\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+Get|Property\s+Let|Property\s+Set)\s+([A-Za-z_][A-Za-z0-9_]*)",
    re.I)
END_RE = re.compile(r"^\s*End\s+(Sub|Function|Property)\b", re.I)
DECLARE_RE = re.compile(
    r"^\s*(?:Public|Private)?\s*Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)\s+([A-Za-z_]\w*)\s+Lib\s+\"([^\"]+)\"",
    re.I)
CREATEOBJ_LIT_RE = re.compile(r"CreateObject\s*\(\s*\"([A-Za-z_][\w]*)\.([A-Za-z_][\w]*)\"", re.I)
CREATEOBJ_DYN_RE = re.compile(r"CreateObject\s*\([^)\n]*\"\.MessageDef\"", re.I)
SP_RE = re.compile(r"\b((?:sp|usp)_[A-Za-z0-9_]+)\b")
NAME_RE = re.compile(r"Attribute\s+VB_Name\s*=\s*\"([^\"]+)\"", re.I)
CONTROL_RE = re.compile(r"^\s*Begin\s+([A-Za-z_]\w*)\.([A-Za-z_]\w*)\s+\w+", re.I | re.M)
IDENT_RE = re.compile(r"(?<![.\w])([A-Za-z_][A-Za-z0-9_]*)\b")


def strip_comment(line: str) -> str:
    # remove ' comments outside string literals
    out, inq = [], False
    for ch in line:
        if ch == '"':
            inq = not inq
        if ch == "'" and not inq:
            break
        out.append(ch)
    s = "".join(out)
    if re.match(r"^\s*Rem\b", s, re.I):
        return ""
    return s


class Module:
    def __init__(self, path: Path, text: str):
        self.path = path
        self.text = text
        m = NAME_RE.search(text)
        self.name = m.group(1) if m else path.stem
        self.kind = path.suffix.lower()[1:]
        # code section starts after the last Attribute VB_ line block
        lines = text.splitlines()
        start = 0
        for i, ln in enumerate(lines):
            if ln.startswith("Attribute VB_"):
                start = i + 1
        self.code_start = start
        self.lines = lines
        self.procs: list[dict] = []   # {name, scope, start, end, body}
        self.declares: list[tuple[str, str, int]] = []
        self._parse()

    def _parse(self):
        cur = None
        for i in range(self.code_start, len(self.lines)):
            raw = self.lines[i]
            ln = strip_comment(raw)
            d = DECLARE_RE.match(ln)
            if d:
                self.declares.append((d.group(1), d.group(2), i + 1))
                continue
            if cur is None:
                m = PROC_RE.match(ln)
                if m:
                    scope = (m.group(1) or "Public").lower()
                    cur = {"name": m.group(3), "scope": scope, "start": i + 1, "body": []}
            else:
                if END_RE.match(ln):
                    cur["end"] = i + 1
                    self.procs.append(cur)
                    cur = None
                else:
                    cur["body"].append((i + 1, ln))


def parse_vbp(p: Path) -> dict:
    info = {"files": [], "refs": [], "objects": [], "props": {}}
    for ln in read_text(p).splitlines():
        if "=" not in ln:
            continue
        k, v = ln.split("=", 1)
        k = k.strip()
        v = v.strip()
        if k in ("Form", "Module", "Class", "UserControl", "Designer", "PropertyPage"):
            f = v.split(";", 1)[1].strip() if ";" in v else v
            info["files"].append(f.strip('"'))
        elif k == "Reference":
            desc = v.split("#")[-1]
            path = v.split("#")[-2] if v.count("#") >= 2 else ""
            info["refs"].append((desc, path))
        elif k == "Object":
            info["objects"].append(v.split(";")[-1].strip())
        else:
            info["props"][k] = v.strip('"')
    return info


# ---------------------------------------------------------------- SQL parsing
SQL_OBJ_RE = re.compile(
    r"CREATE\s+(TABLE|PROCEDURE|PROC|VIEW|FUNCTION)\s+(?:\[?dbo\]?\.)?\[?([A-Za-z0-9_ ]+?)\]?(?=[\s(]|$)",
    re.I | re.M)
SQL_TBL_REF_RE = re.compile(
    r"\b(FROM|JOIN|INTO|UPDATE|DELETE\s+FROM)\s+(?:\[?dbo\]?\.)?\[?([A-Za-z_][A-Za-z0-9_]*)\]?", re.I)
SQL_EXEC_RE = re.compile(r"\bEXEC(?:UTE)?\s+(?:\[?dbo\]?\.)?\[?([A-Za-z_][A-Za-z0-9_]*)", re.I)


def extract_sql(g: G, p: Path, sql_names: dict):
    t = read_text(p)
    rel = g.rel(p)
    matches = list(SQL_OBJ_RE.finditer(t))
    for idx, m in enumerate(matches):
        kind = m.group(1).upper().replace("PROCEDURE", "PROC")
        name = m.group(2).strip()
        line = t.count("\n", 0, m.start()) + 1
        nid = slug("sql", name)
        g.node(nid, name, rel, loc=f"L{line}", sql_kind=kind.lower())
        sql_names[name.lower()] = nid
        if kind in ("PROC", "VIEW", "FUNCTION"):
            end = matches[idx + 1].start() if idx + 1 < len(matches) else len(t)
            body = t[m.end():end]
            for r in SQL_TBL_REF_RE.finditer(body):
                verb = r.group(1).upper()
                rname = r.group(2)
                relname = "reads" if verb in ("FROM", "JOIN") else "writes"
                g._pending_sql.append((nid, rname.lower(), relname, rel, f"L{line}"))
            for r in SQL_EXEC_RE.finditer(body):
                g._pending_sql.append((nid, r.group(1).lower(), "calls_sp", rel, f"L{line}"))


# ---------------------------------------------------------------- main
def main(root: Path, out: Path):
    g = G(root)
    g._pending_sql = []
    sql_names: dict[str, str] = {}

    all_files = []
    for dp, dns, fns in os.walk(root):
        dpp = Path(dp)
        dns[:] = [d for d in dns if not skipped(dpp / d / "")]
        for fn in fns:
            fp = dpp / fn
            if not skipped(fp):
                all_files.append(fp)

    # ---- SQL first (so VB/RPT can resolve sp names)
    for fp in all_files:
        if fp.suffix.lower() == ".sql":
            extract_sql(g, fp, sql_names)

    # ---- VB projects
    vbps = [f for f in all_files if f.suffix.lower() == ".vbp"]
    modules: dict[str, Module] = {}            # abs path(lower) -> Module
    mod_nid: dict[str, str] = {}
    proj_by_name: dict[str, list[str]] = defaultdict(list)   # ProgID lib name -> proj nids
    proj_mods: dict[str, list[str]] = defaultdict(list)      # proj nid -> module keys
    proj_info: dict[str, dict] = {}

    for vbp in sorted(vbps, key=lambda p: (len(str(p)), str(p))):
        info = parse_vbp(vbp)
        rel = g.rel(vbp)
        name = info["props"].get("Name", vbp.stem)
        ptype = info["props"].get("Type", "?")
        pid = slug("vb6_proj", rel.rsplit(".", 1)[0])
        g.node(pid, f"{name} ({Path(rel).name})", rel,
               vb_type=ptype, exe=info["props"].get("ExeName32", ""),
               title=info["props"].get("Title", ""),
               description=info["props"].get("VersionComments", ""))
        proj_by_name[name.lower()].append(pid)
        proj_info[pid] = info
        for desc, tpath in info["refs"]:
            base = os.path.basename(tpath.replace("\\", "/")) or desc
            if base.lower() in TYPELIB_SKIP or desc.lower() in TYPELIB_SKIP:
                continue
            # project-to-project reference via compiled dll / vbp
            lid = slug("lib", base)
            g.node(lid, f"{desc} [{base}]", rel)
            g.edge(pid, lid, "references", rel)
        for ocx in info["objects"]:
            oid = slug("lib", ocx)
            g.node(oid, ocx, rel)
            g.edge(pid, oid, "references", rel)
        cexe = info["props"].get("CompatibleEXE32")
        if cexe:
            g._pending_compat = getattr(g, "_pending_compat", [])
            g._pending_compat.append((pid, cexe, rel))
        for f in info["files"]:
            fp = (vbp.parent / f.replace("\\", os.sep))
            try:
                fp = fp.resolve()
            except OSError:
                continue
            if not fp.exists():
                continue
            key = str(fp).lower()
            if key not in modules:
                try:
                    modules[key] = Module(fp, read_text(fp))
                except OSError:
                    continue
                m = modules[key]
                mrel = g.rel(fp)
                mid = slug("vb6", m.kind, mrel.rsplit(".", 1)[0])
                g.node(mid, f"{m.name}.{m.kind}", mrel, vb_kind=m.kind)
                mod_nid[key] = mid
            g.edge(pid, mod_nid[key], "contains", rel)
            proj_mods[pid].append(key)

    # dll name -> projects (for Reference=...\Foo.dll and CompatibleEXE32)
    exe_to_proj = defaultdict(list)
    for pid, info in proj_info.items():
        exe = info["props"].get("ExeName32", "")
        if exe:
            exe_to_proj[exe.lower()].append(pid)
    for pid, info in proj_info.items():
        for desc, tpath in info["refs"]:
            base = os.path.basename(tpath.replace("\\", "/")).lower()
            for tgt in exe_to_proj.get(base, []):
                g.edge(pid, tgt, "references_project", g.nodes[pid]["source_file"])
    for pid, cexe, rel in getattr(g, "_pending_compat", []):
        for tgt in exe_to_proj.get(os.path.basename(cexe).lower(), []):
            g.edge(pid, tgt, "binary_compatible_with", rel, conf="EXTRACTED")

    # ---- procedures
    proc_nid: dict[tuple[str, str], str] = {}   # (module key, lname) -> nid
    for key, m in modules.items():
        mid = mod_nid[key]
        mrel = g.rel(m.path)
        for pr in m.procs:
            lname = pr["name"].lower()
            if (key, lname) in proc_nid:
                continue  # Property Get/Let pair -> one node
            nid = slug(mid, pr["name"])
            g.node(nid, f"{m.name}.{pr['name']}()", mrel, loc=f"L{pr['start']}",
                   scope=pr["scope"])
            proc_nid[(key, lname)] = nid
            g.edge(mid, nid, "defines", mrel, loc=f"L{pr['start']}")
        for fn, lib, line in m.declares:
            lid = slug("lib", lib if "." in lib else lib + ".dll")
            g.node(lid, lib if "." in lib else lib + ".dll", mrel)
            g.edge(mid, lid, "uses_api", mrel, loc=f"L{line}")
        if m.kind in ("frm", "ctl"):
            for c in CONTROL_RE.finditer("\n".join(m.lines[:m.code_start])):
                lib, cls = c.group(1), c.group(2)
                if lib.upper() == "VB":
                    continue
                cid = slug("ctl", lib, cls)
                g.node(cid, f"{lib}.{cls}", mrel)
                g.edge(mid, cid, "uses_control", mrel)

    # class lookup for CreateObject("Proj.Class")
    class_by_progid: dict[str, list[str]] = defaultdict(list)
    for pname, pids in proj_by_name.items():
        for pid in pids:
            for key in proj_mods[pid]:
                m = modules[key]
                if m.kind == "cls":
                    class_by_progid[f"{pname}.{m.name.lower()}"].append(mod_nid[key])
    plugin_contract = g.node("concept_messagedef_plugin_contract",
                             "MessageDef instrument plugin contract", "", file_type="concept")
    for progid, mids in class_by_progid.items():
        if progid.endswith(".messagedef"):
            for mid in mids:
                g.edge(mid, plugin_contract, "implements", g.nodes[mid]["source_file"],
                       conf="INFERRED", weight=0.8)

    # ---- calls / CreateObject / SP literals
    for pid, keys in proj_mods.items():
        # public procs visible across the project (bas modules)
        public: dict[str, list[str]] = defaultdict(list)
        for key in keys:
            m = modules[key]
            if m.kind == "bas":
                for pr in m.procs:
                    if pr["scope"] in ("public", "global", "friend"):
                        public[pr["name"].lower()].append(proc_nid[(key, pr["name"].lower())])
        for key in keys:
            m = modules[key]
            mrel = g.rel(m.path)
            local = {pr["name"].lower(): proc_nid[(key, pr["name"].lower())] for pr in m.procs}
            for pr in m.procs:
                src = proc_nid[(key, pr["name"].lower())]
                n_calls = 0
                for line_no, ln in pr["body"]:
                    code = re.sub(r"\"[^\"]*\"", '""', ln)
                    for idm in IDENT_RE.finditer(code):
                        ident = idm.group(1).lower()
                        if n_calls >= MAX_CALL_EDGES_PER_PROC:
                            break
                        if ident in local:
                            g.edge(src, local[ident], "calls", mrel, loc=f"L{line_no}")
                            n_calls += 1
                        elif ident in public:
                            tg = public[ident]
                            conf = "EXTRACTED" if len(tg) == 1 else "AMBIGUOUS"
                            for t in tg:
                                g.edge(src, t, "calls", mrel, conf=conf, loc=f"L{line_no}")
                            n_calls += 1
                    for c in CREATEOBJ_LIT_RE.finditer(ln):
                        lib, cls = c.group(1), c.group(2)
                        progid = f"{lib}.{cls}".lower()
                        tgts = class_by_progid.get(progid)
                        if tgts:
                            for t in tgts:
                                g.edge(src, t, "creates_object", mrel,
                                       conf="EXTRACTED" if len(tgts) == 1 else "AMBIGUOUS",
                                       loc=f"L{line_no}")
                        else:
                            cid = slug("com", lib, cls)
                            g.node(cid, f"{lib}.{cls} (COM)", mrel)
                            g.edge(src, cid, "creates_object", mrel, loc=f"L{line_no}")
                    if CREATEOBJ_DYN_RE.search(ln):
                        g.edge(src, plugin_contract, "loads_plugin", mrel, loc=f"L{line_no}")
                    for sp in SP_RE.findall(ln):
                        sid = sql_names.get(sp.lower())
                        if sid:
                            g.edge(src, sid, "calls_sp", mrel, loc=f"L{line_no}")
                        else:
                            sid = slug("sql", sp)
                            g.node(sid, sp, mrel, sql_kind="proc_unresolved")
                            g.edge(src, sid, "calls_sp", mrel, conf="INFERRED", loc=f"L{line_no}")

    # ---- identical copies of the same module across projects
    by_hash = defaultdict(list)
    for key, m in modules.items():
        body = "\n".join(m.lines[m.code_start:]).strip()
        if len(body) > 200:
            by_hash[hashlib.sha1(body.encode("utf-8", "ignore")).hexdigest()].append(key)
    for keys in by_hash.values():
        if len(keys) > 1:
            first = mod_nid[keys[0]]
            for k in keys[1:]:
                g.edge(mod_nid[k], first, "identical_copy", g.rel(modules[k].path))

    # ---- VB groups
    for fp in all_files:
        if fp.suffix.lower() != ".vbg":
            continue
        rel = g.rel(fp)
        gid = slug("vb6_group", rel.rsplit(".", 1)[0])
        g.node(gid, f"{fp.name} (project group)", rel)
        for ln in read_text(fp).splitlines():
            if "=" in ln and ln.split("=", 1)[0].strip() in ("StartupProject", "Project"):
                pp = (fp.parent / ln.split("=", 1)[1].strip().replace("\\", os.sep))
                prel = g.rel(pp)
                pid = slug("vb6_proj", prel.rsplit(".", 1)[0])
                if pid in g.nodes:
                    g.edge(gid, pid, "groups", rel)

    # ---- Crystal Reports -> stored procedures
    for fp in all_files:
        if fp.suffix.lower() != ".rpt":
            continue
        try:
            t = fp.read_bytes().decode("latin-1", errors="ignore")
        except OSError:
            continue
        sps = set(SP_RE.findall(t))
        if not sps:
            continue
        rel = g.rel(fp)
        rid = slug("rpt", rel.rsplit(".", 1)[0])
        g.node(rid, f"{fp.name} (Crystal report)", rel)
        for sp in sps:
            sid = sql_names.get(sp.lower())
            if not sid:
                sid = slug("sql", sp)
                g.node(sid, sp, rel, sql_kind="proc_unresolved")
            g.edge(rid, sid, "calls_sp", rel, conf="EXTRACTED" if sp.lower() in sql_names else "INFERRED")

    # ---- resolve SQL proc -> table refs (only to known objects)
    for src, name, relname, rel, loc in g._pending_sql:
        tgt = sql_names.get(name)
        if tgt:
            g.edge(src, tgt, relname, rel, loc=loc)

    # drop edges whose endpoints don't exist (defensive)
    edges = [e for e in g.edges if e["source"] in g.nodes and e["target"] in g.nodes]
    data = {"nodes": list(g.nodes.values()), "edges": edges, "hyperedges": [],
            "input_tokens": 0, "output_tokens": 0}
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, indent=1, ensure_ascii=False), encoding="utf-8")
    kinds = defaultdict(int)
    for e in edges:
        kinds[e["relation"]] += 1
    print(f"VB6/SQL/RPT: {len(g.nodes)} nodes, {len(edges)} edges, "
          f"{len(vbps)} projects, {len(modules)} modules")
    print(dict(sorted(kinds.items(), key=lambda x: -x[1])))


if __name__ == "__main__":
    root = Path(sys.argv[1] if len(sys.argv) > 1 else ".")
    out = Path(sys.argv[2] if len(sys.argv) > 2 else "graphify-out/.graphify_vb6.json")
    main(root, out)
