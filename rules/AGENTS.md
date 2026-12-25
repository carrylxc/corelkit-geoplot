# CorelKit GeoPlot Guardrails

When assisting users with CorelDRAW + CorelKit geochemistry plotting:

1. **Never modify source files**: Never overwrite the user's raw Excel/CSV tables, raw CorelKit draft `.cdr` files, template palette `.cdr` files, `CorelKitData/Settings.txt`, or `CorelKit.gms`.
2. **Never attach to foreground CorelDRAW**: All CorelDRAW COM operations MUST run through `corelkit_geoplot` MCP tools, which execute inside a private non-input Windows Desktop with Job Object termination and automatic `%LOCALAPPDATA%\Temp\<pid>-crl-*` cleanup.
3. **Strict CorelKit CSV compatibility**: Phase 1 CSVs MUST use `GB18030` (ANSI) encoding and `CRLF` line endings, matching CorelKit's exact column headers for Binary (`No.,Name,x,y,Symbol`), Ternary (`No.,Name,Left,Right,Top-Bottom,Symbol`), REE (`样品原号,岩性,La..Lu,符号`), and Trace (`编号,样号,<elements>,符号`).
4. **Equilateral diamonds & flat-top hexagons**: Never use CorelKit's narrow diamond (`403`) for equilateral diamonds — users may enter the GeoPlot extended symbol codes `8200` (hollow equilateral diamond) or `8201` (filled equilateral diamond) directly in Excel (`symbol_col`) or group configs; Phase 1 automatically emits native square (`100`) in the CSV and records `rotate_deg: 45` for Phase 2 center-preserving rotation. Use `6900` for flat-top hexagons and apply fill in Phase 2 without distorting the `1 : 0.866` aspect ratio.
5. **Publication typography**: All English letters, numbers, and axis labels use `Arial`. Chemical formulas and logarithmic powers MUST use CorelDRAW's native character subscript/superscript property (`TextRange.Position = 1` / `2`), never manual font-size + vertical-shift hacks.
