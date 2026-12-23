Create an interactive "System Map" artifact for this codebase, titled "<Project> System Map".

1. First read CLAUDE.md, the READMEs and graphify-out/GRAPH_REPORT.md (run /graphify if there is no graph). Use only real names, paths and counts from this repo.
2. Draw an SVG diagram with 5–6 columns, left to right, in the order data flows: sources → transport → main app → modules → database → reports/outputs. Group similar items into one box. Use right-angle connector lines with arrows. Draw test or planned parts dashed.
3. When I click a box, highlight its connections and show a details panel under the diagram: what it is, its file paths, and clickable links to the boxes it connects to.
4. Below the diagram, add:
   - a "Life of a <record>" section with 5–7 steps
   - a table of any shared interface/contract
   - a table of the most connected parts ("where the weight sits")
5. Use clean, modern styling, support dark mode, and make it work on a phone.
6. Don't open logs, data files or secrets. Publish the map and give me the link.
