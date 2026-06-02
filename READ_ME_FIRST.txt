H105 DETAILED PRECEDENCE OR-TOOLS BALANCER V45

Key fix from V44:
- The solver no longer accepts tiny loaded stations like 6 sec / 8 sec as normal.
- Open normal station-sides have a minimum loading target, default 85%, relaxed only if needed.
- Long non-EOL tasks longer than takt are split into sequential parts so the solver does not fall back to overutilised stations.
- Exact scaled manpower is still tried first.
- Empty station-sides are not counted as manpower.
- If strict family closeness blocks a feasible packing, the solver tries a relaxed closeness pass before falling back.

How to run:
1. Extract ZIP.
2. Double-click RUN_THIS_APP.bat.
3. Open http://localhost:8554.
4. Upload main-line Excel.
5. Optional: upload parent precedence Excel.
6. Set line setting, base manpower, target loading, and minimum open station loading.
7. Click Balance Line.
