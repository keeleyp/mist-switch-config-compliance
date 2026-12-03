# Changelog

## 1.0.0 - 2026-12-03
- First release: site-by-site switch config compliance (template vs site vs switch), plain-English findings,
  Campus Fabric aware, undefined variables / profiles, API calls-left check before and after the run.
- Undefined variables used only by unreferenced networks are Low (UNDEFINED_VAR_UNUSED), not High.
- Optic port speed (optic_port_config) set on a switch is Info, described in plain English.
- USER_GUIDE.pdf: running the script and reading the report (built by docs/make_user_guide.py).
