# Changelog

All notable changes to the rew-iqc factory tool and the bundled limit-builder GUI.

The two tools are versioned separately because they're typically updated together but can drift slightly between releases. Both follow [Semantic Versioning](https://semver.org/).

---

## rew_iqc.py — v1.5.0 (2026-07-16)

### Added
- Default limit mask: when `--limits` is not given, the tool now looks for `limits/iqc_spk.json` next to the script and uses it if present (logged at startup). This lets an offline production station run `python rew_iqc.py` with no arguments. The file is deliberately gitignored — production spec limits stay out of the public repo; drop your mask in place locally (build it with the limit-tool GUI or convert from a spec sheet).

## rew_iqc.py — v1.4.1 (2026-07-15)

### Fixed
- `--host` / `--port` were silently ignored in operator mode (the default mode): `REWClient`'s default base URL was bound at class-definition time, so `main()` updating the global had no effect on the no-arg `REWClient()` constructed by `operator_loop`. The default is now resolved at call time. Batch and single-measurement modes were unaffected (they passed the base explicitly).
- Masks exported from the limit-tool GUI with **floating** or **normalize-to-frequency** normalization are now evaluated the way the GUI documents (and the way its own Run Test button behaves): floating masks best-fit shift the measurement to the envelope midline within the evaluation range before comparison; normalize masks shift the measurement to read 0 dB at `metadata.fr.norm_ref_freq`. Previously the normalization metadata was ignored and such masks were compared as absolute dB SPL, so normal unit-to-unit sensitivity spread produced false failures. Absolute masks (the default) are unaffected. The applied shift is logged, stored on `IQCResult.mag_shift_db`, and shown in the plot legend; the raw FR CSV always keeps the unshifted data as pulled from REW.
- `open_plot` was macOS-only (`/usr/bin/open`); it now uses `os.startfile` on Windows and `xdg-open` on Linux.

## rew_iqc.py — v1.4.0 (2026-07-15)

### Added
- Raw data export: every evaluation now writes the data pulled from REW to CSV files in `iqc_raw/`, alongside the plot and using the same SN-stamped base name. Two files per unit, matching what an operator would export from REW by hand: `<base>_fr.csv` (`freq_hz, spl_db[, phase_deg]`) and `<base>_thd.csv` (`freq_hz, thd_pct`). This replaces the manual "export measurement as text from REW" step.
- `--no-raw` CLI flag to disable the raw export.
- Distortion data is now fetched even for magnitude-only masks when raw export is enabled, so the raw THD CSV is written regardless of which checks the mask configures.
- `IQCResult` carries new `raw_fr_path` and `raw_thd_path` fields.

### Fixed
- Duplicate rows in the daily CSV report: `IQCEngine.save_report()` used to append the engine's *entire* accumulated results list on every call, and operator mode calls it after each unit — so a session of N units wrote N·(N+1)/2 rows (unit 1 appeared N times). `save_report()` now tracks what has already been flushed and appends only new results. Existing reports written by earlier versions may contain duplicates; dedup them on `timestamp + serial_number` if you need clean historical yield numbers.
- Result plots now render on matplotlib older than 3.6: panel height ratios are passed via `gridspec_kw` instead of the `height_ratios` kwarg to `plt.subplots()`, which was only added in matplotlib 3.6 and crashed with `AttributeError: 'Figure' object has no property 'height_ratios'` on older installs (e.g. the Python 3.7 that ships with Qualcomm's ADK Toolkit).

## rew_iqc.py — v1.3.1 (2026-04-29)

### Fixed
- `load_limit_mask` now tolerates FR limit points that have only `upper_db` or only `lower_db` instead of crashing with `KeyError`. Missing bounds are treated as no-constraint at that frequency (mathematically: +∞ for missing upper, −∞ for missing lower). This matches what the limit-tool GUI emits when a sigma-computed envelope's upper or lower curve doesn't extend across the full frequency range.

## rew_iqc.py — v1.3.0 (2026-04-29)

### Added
- HOHD (Higher-Order Harmonic Distortion) limit support, parallel to the existing THD support. Masks may now include an optional `hohd_limits` JSON section with `freq_range_hz`, `ppo`, `harmonics`, and `limits` fields. HOHD is computed by sqrt-sum-of-squares aggregation of the user-selected harmonic columns from REW's distortion data (default H10–H15).
- Per-harmonic data access via `REWClient.get_distortion_full()`, returning a dict keyed by short column name (`Fundamental`, `THD`, `Noise`, `H2`, `H3`, …). The legacy `REWClient.get_distortion()` is retained as a thin wrapper for backward compatibility.
- New module-level helper `aggregate_harmonics_pct(harmonics, selected)` for sqrt-sum-of-squares aggregation with graceful handling of NaN values from REW's ragged data.
- `LimitMask.check_hohd()` method mirroring `check_thd()`.
- `IQCResult` carries new `hohd_passed`, `hohd_details`, `hohd_freq_hz`, and `hohd_pct` fields.
- 3-panel result plot (Magnitude / THD / HOHD), automatically reduced to 2 panels when HOHD limits aren't defined and 1 panel when no distortion limits are defined.
- New `hohd_result` column in the per-day CSV report.
- `thd_harmonics` and `hohd_harmonics` lists on `LimitMask` to record which harmonics each limit covers, included in the JSON for traceability.
- `create_example_limit_mask()` now generates an example with all three limit types (FR, THD, HOHD).

### Changed
- `IQCEngine.check_measurement` now performs a single distortion fetch per measurement and runs both THD and HOHD evaluation against it (previously THD-only).
- Operator console banner and FAIL output include HOHD verdict and harmonic list.
- Default example mask version bumped to 1.2 to reflect the new schema sections.

### Backward compatibility
- Masks without `hohd_limits` are loaded normally (HOHD check is skipped).
- Masks without `thd_limits` continue to work (THD check is skipped, magnitude only).
- The CSV report adds the new `hohd_result` column at position 9, before `violations_summary` and `plot_file`. Downstream parsers that read by column name are unaffected; parsers that read by index need updating.

---

## limit_tool (rew_limits_gui.py) — v1.1.1 (2026-07-15)

### Fixed
- Asymmetric offsets were impossible after ever selecting a Symmetric offset type: switching to Symmetric connected a fresh `valueChanged` handler that mirrored the upper spinner into the lower one and never disconnected it, so the lower spinner kept following the upper one in Asymmetric mode (and duplicate connections accumulated on every toggle). The mirror is now a single permanent connection that checks the current mode. The lower spinner also starts disabled, matching the default Symmetric selection.
- Offset limits on the THD and HOHD tabs used dB-domain math on %-domain data: a "%" offset was converted to dB via `20·log10(1 + x/100)` and *added* to the percent basis (so +50% on a 1.0% THD basis produced 4.5% instead of 1.5%), and a "dB" offset added its raw value as percentage points. Offsets on %-domain tabs are now multiplicative, treating distortion % as the amplitude ratio it is: a dB offset scales by `10^(x/20)` (+6 dB doubles the allowed distortion) and a % offset scales relative to the basis (+50% → 1.5×). The FR tab's dB-domain behavior is unchanged. Re-check any THD/HOHD masks built with the offset method in earlier versions.

## limit_tool (rew_limits_gui.py) — v1.1.0 (2026-04-29)

### Added
- Three tabs at the top of the window: **FR (Magnitude) / THD / HOHD**. Each tab is an independent workspace for building one limit type, with its own plot, anchors, table, and method state. The shared measurement list is loaded once at the window level and pushed to all three tabs.
- Top-of-window toolbar containing **Load REW File(s)…**, **Capture from REW**, **Clear All**, and the new **Export Combined JSON (rew-iqc)** button.
- The Export Combined JSON action assembles whatever limits are present on each tab into a single JSON file matching the rew-iqc schema. FR is required; THD and HOHD are optional (omitted from the JSON if not built).
- Per-tab **HARMONICS** group on THD and HOHD tabs with H2–H15 checkboxes plus quick-preset buttons. THD defaults to H2–H9 (REW's standard THD aggregation), HOHD defaults to H10–H15. The selected harmonics are recorded in the exported JSON for traceability.
- Status bar at the bottom of the window with active-tab prefix on messages.
- Tab styling matching the dark theme — active tab in cyan with accent border.

### Changed
- Y-axis ranges adapt per tab: FR centers a 50 dB span on the data (as before), THD floors at 0% with ~30% headroom, HOHD floors at 0% with ~10% headroom.
- Default frequency ranges per tab: FR 100–20000 Hz, THD 200–10000 Hz, HOHD 200–8000 Hz.
- Default limit shape per tab: FR uses Upper + Lower, THD/HOHD default to Upper Only (% values have no meaningful lower bound).
- Default smoothing per tab: FR 1/12-octave, THD/HOHD None (distortion data is rarely smoothed).
- Offset spinner units flip to `%` on THD/HOHD tabs.
- Normalization controls hidden on THD/HOHD tabs (% values aren't normalized).
- Column-picker dropdowns inside the Sigma and Offset method panels are hidden on THD/HOHD tabs (the tab kind already determines the column).

### Fixed
- `_extract_distortion` rewritten to handle REW V5.40+'s actual response format (`columnHeaders` + `data` row arrays). Prior versions silently dropped distortion data because they were looking for an unused legacy shape with top-level `thd`/`H2`/etc. keys. The legacy shape is retained as a fallback.
- Distortion API requests now include `unit=percent` so harmonic values are usable directly for THD/HOHD math.
- Distortion data is stored on its own frequency axis (`m['dist_freqs']`) separate from the FR axis, since REW's distortion analysis runs at a different (typically coarser, narrower) PPO and freq range than its FR analysis. Plotting, smoothing, normalization, sigma/offset compute, and DUT testing all thread the correct axis through based on the active tab's kind.
