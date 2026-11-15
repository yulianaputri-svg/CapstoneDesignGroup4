# Privacy demonstration protocol (NFR-04, TC-14, benchmark U-06 conditions 2–3)

Privacy is demonstrated with four checks. Each produces a record that goes into EV-08.

| ID | Check | How | Pass condition |
|----|-------|-----|----------------|
| P1 | Code review — no disk writes, no third-party calls | `grep -nE "open\(|to_csv\(['\"/]|to_excel\(|requests|urllib|socket|tempfile|cache_data|cache_resource|analytics" app.py swiftstat_core/*.py` and reviewer reading of every match | Only UI `st.write` matches; no file/network/shared-cache call touches dataset content |
| P2 | Network capture | Chrome DevTools → Network → *Preserve log*; upload `canary.csv` (contains the unique string `SWIFTSTAT-CANARY-7731`); run one analysis; export HAR; search HAR for the canary and list all request domains | Canary appears only in requests to the app host (`*.streamlit.app`); no other domains receive dataset content |
| P3 | Session clearing | (a) press **Clear my data now**; (b) close tab and reopen URL; (c) leave idle 31 min then interact | Privacy page shows no `raw`/`work` tables; user must upload again |
| P4 | Usage notice | Screenshot of the upload screen | Notice states session-only processing and asks users not to upload personal data |

Design facts verified in P1 (prototype 0.4.0):
* files are read from `bytes` (`io.BytesIO`), PDF and charts are built in memory;
* the per-session issue list is memoised in `st.session_state`, **not** `st.cache_data` (shared across users);
* `.streamlit/config.toml` sets `gatherUsageStats = false`.

Not controllable by the team (stated in the usage notice and the report): host-level request logs of Streamlit Community Cloud.
