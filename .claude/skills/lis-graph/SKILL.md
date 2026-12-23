---
name: lis-graph
description: Rebuild or query the LIS knowledge graph (graphify + the custom VB6/SQL/Crystal extractor). Use when asked to refresh the graph after code changes, or to answer "what calls / where is / how does X connect to Y" questions about the LIS code base.
---

# LIS knowledge graph

graphify can't parse VB6, so this workspace builds its graph from three sources.

1. **VB6 + SQL + Crystal**, from the custom extractor:
   `python tools/vb6_graph_extract.py . graphify-out/.graphify_vb6.json`
2. **C# (TCPIPConnector)**, from graphify's AST pass, scoped by `.graphifyignore`.
3. **Docs** (the rebuild plan `.md`), from graphify semantic extraction with subagents.

## Query (graph already built)

Run these from the workspace root:

```powershell
graphify query "<question>"          # BFS, broad context
graphify query "<question>" --dfs    # trace one path
graphify path "<A>" "<B>"
graphify explain "<node label>"
```

Useful id prefixes are `vb6_proj_`, `vb6_bas_`, `vb6_cls_`, `vb6_frm_`, `sql_`, `rpt_`, `lib_`, `ctl_`,
`com_` and `concept_messagedef_plugin_contract`. Edge relations are:

- `contains`, `defines`, `calls`
- `creates_object`, `loads_plugin`, `implements`
- `calls_sp`, `reads`, `writes`
- `uses_api`, `uses_control`, `references`
- `binary_compatible_with`, `identical_copy`, `groups`

## Rebuild

1. Run the VB6 extractor (command above). It takes about 15 s.
2. Run the graphify skill Steps 1–3 on `.`. Detection honours `.graphifyignore` and should find only the
   C# files and the plan doc.
   - Semantic chunks: if the plan doc is unchanged, reuse the cached chunk. Otherwise dispatch one
     general-purpose subagent with the graphify extraction spec. Give it the cross-link ids listed in
     `CLAUDE.md` so doc concepts attach to legacy nodes.
3. **Before Part C**, fold the VB6 file into the semantic file so it gets merged:

   ```python
   import json; from pathlib import Path
   s = json.loads(Path('graphify-out/.graphify_semantic.json').read_text(encoding='utf-8'))
   v = json.loads(Path('graphify-out/.graphify_vb6.json').read_text(encoding='utf-8'))
   ids = {n['id'] for n in s['nodes']}
   s['nodes'] += [n for n in v['nodes'] if n['id'] not in ids]
   s['edges'] += v['edges']
   Path('graphify-out/.graphify_semantic.json').write_text(json.dumps(s, ensure_ascii=False), encoding='utf-8')
   ```

4. Continue with graphify Steps 4–9: build, label communities, `graphify export html`, then save the
   manifest. The graph has more than 5,000 nodes, so the HTML aggregates to a community view. That is
   expected.
5. If the shrink-guard refuses because files were deleted, re-run with `--force`.

## Don'ts

- Never remove the PHI exclusions from `.graphifyignore` or `SKIP_PARTS` in the extractor.
- Don't let graphify parse `.cls` as Apex. Keep `*.cls` in `.graphifyignore`.
