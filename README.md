# Phadora-A v1.35

**Phadora-A** is a desktop scientific analysis tool for XRD mapping, property correlation, lattice analysis, coordinate refinement, and Excel coordinate/property matching.

This repository contains the **Phadora-A v1.35** source package.

## Main features

- XRD phase/cluster mapping from Excel or CSV mapping files.
- DAT XRD file loading and interactive XRD pattern preview.
- Property mapping and phase-property coordinate matching.
- Lattice analysis workflow with peak fitting and result export.
- Non-background boundary export for phase-map figure preparation.
- Custom phase-map X/Y display range control.
- Coordinate Refine Plugin for photo-assisted coordinate correction.
- Excel Match Plugin for coordinate/property matching between two coordinate blocks.
- Support for one-to-one nearest matching and one-to-many matching within tolerance.

## v1.35 changes

- Application name updated to **Phadora-A v1.35**.
- Removed the experimental TEM Gap Measurement Plugin from the active package.
- Added **Excel Match Plugin** without a version suffix in the plugin name.
- Excel Match Plugin supports same-workbook or different-workbook matching, custom X/Y columns, custom performance columns, one-to-one nearest matching, and one-to-many matching within tolerance.

## Repository structure

```text
PhadoraA_v1_35.py                      Main application
coordination_refine_plugin.py          Coordinate Refine Plugin
excel_coordinate_match_plugin.py       Excel coordinate/property matching plugin
core.py                                Geometry and coordinate-correction logic
rectification.py                       Image rectification utilities
requirements.txt                       Python dependencies
run_phadora_a.bat                      Run from source on Windows
build_exe.bat                          Build Phadora-A.exe on Windows
phadora_a_phd_logo.*                   Application logo and icon resources
```

## Run from source on Windows

Double-click:

```text
run_phadora_a.bat
```

The script creates a local `.venv`, installs dependencies, and launches Phadora-A.

Manual command-line method:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python PhadoraA_v1_35.py
```

## Build Windows EXE

Double-click:

```text
build_exe.bat
```

The generated executable will be created at:

```text
dist\Phadora-A.exe
```

## Dependencies

- numpy
- pandas
- matplotlib
- openpyxl
- scipy
- pillow
- opencv-python
- PySide6
- pyinstaller

## Notes

- The source files are kept in a flat layout so the main application can locate plugin modules and logo resources directly.
- Generated files, virtual environments, and build outputs are excluded by `.gitignore`.
- The experimental TEM crack/gap detection plugin is not included in this v1.35 GitHub-ready package.

## License

No open-source license has been applied by default. Unless a formal license is added later, all rights are reserved by the author.
