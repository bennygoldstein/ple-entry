### Coordinated Model & Routing Summary

- **Deliverables**:
  - Script: [`output/solution.py`](file:///app/files/dc_model__hall_seed005_d100__mep_routing/output/solution.py)
  - Coordinated Model: [`output/model.ifc`](file:///app/files/dc_model__hall_seed005_d100__mep_routing/output/model.ifc)
  - Notes Log: [`output/reconciliation.json`](file:///app/files/dc_model__hall_seed005_d100__mep_routing/output/reconciliation.json)

- **Key Metrics & Gates**:
  - **Schema & Validation**: IFC4, `express_rules=True` verified (0 issues).
  - **Clashes**: 0 hard clashes across all 386 physical solid elements.
  - **Room & Equipment**: 27.0 × 24.0 m hall, 6 columns (7200 mm grid, 150 mm offset), 94 cabinets across 8 rows, 6 CRAHs, 4 PDUs, 104 sprinklers, 4 contained cold aisles.
  - **Connectivity & Coverage**: 100% of row lengths served by busway (3000 mm AFF), cable tray (3400 mm AFF), and CHW (3800 mm AFF). All CRAHs within 0 mm of CHW runs.
  - **Code Compliance**: Minimum headroom 2960 mm (> 2600 mm required); 400 mm tray-busway separation (> 300 mm required); zero piping in 1800 mm dedicated space above PDUs; 25.4 mm pipe insulation modeled.