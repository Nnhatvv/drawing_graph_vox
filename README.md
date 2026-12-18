---
title: Drawing Graph Vox
emoji: 👀
colorFrom: green
colorTo: blue
sdk: gradio
sdk_version: 6.2.0
app_file: app.py
pinned: false
license: apache-2.0
---

Check out the configuration reference at https://huggingface.co/docs/hub/spaces-config-reference

## Application version: 1.14.1

- Correct automatic DSC integration limits using baseline shoulders for Endo and Exo peaks.
- Warn when manually entered Enthalpy is used with automatic peak boundaries; prompt manual review when detection fails.
- Preserve manual bounds and raw time-ordered integration.

### 1.14.0

- In-app Vietnamese Help and downloadable synthetic examples.
- T-history naming and DSC segment selection with PNG-only export.

### 1.13.0

- Standalone SPEC tab for charging and discharging files.
- Independent cut previews, custom sensor labels, time units and 5-minute averaging by default.
- Optional visual break at the charging/discharging join; PNG and joined Excel export.
