# Drawing automation prototype (v0.9)

This is the earlier prototype. The current project is described in the [main README](../README.md).

An independent engineering portfolio project by Yunus Emre Özden exploring modular CAD automation and future AI-assisted mechanical design using the native SOLIDWORKS API and VBA.

## Overview

The project aims to reduce repetitive engineering work by connecting model generation, geometry analysis, drawing preparation, and export workflows. The current prototype consists of 23 VBA modules. It does not use AI.

## Current capabilities

- Automated base plate and mounting hole generation
- Solid body bounding-box analysis
- Drawing view creation and placement
- Linear, diameter, thickness, and ordinate dimensioning prototypes
- Rule-based ANSI sheet size and scale selection
- Native SOLIDWORKS sheet format application
- PDF and STEP export demonstrations
- Experimental drawing DXF export

## Demonstrations

### Generated part

![Generated part](screenshots/02_generated_part.png)

### Automated drawing

![Automated drawing](screenshots/03_automatic_dimensioning.png)

### Modular VBA architecture

![VBA architecture](screenshots/01_core_interface.png)


## Repository structure

| Directory | Purpose |
| --- | --- |
| `modules/` | VBA source modules |
| `examples/` | Example part and drawing files |
| `exports/` | Sample PDF, STEP and DXF outputs |
| `screenshots/` | Prototype demonstrations |

## Getting started

1. Install SOLIDWORKS with VBA macro support.
2. Create a new macro with Tools > Macro > New and import the files in `modules/` with File > Import File.
3. Verify VBA references, local document templates and sheet format locations.
4. Compile the VBA project using Debug > Compile.
5. Run `modMain.main` for the core menu, or run individual development procedures in the VBA editor with the appropriate part or drawing active.
6. Use copies of the sample files for testing.

Development environment: SOLIDWORKS Design Professional 2026 SP2.1 on Windows. Compatibility with other installations and versions has not yet been verified.

## Known limitations

- Individual automation modules have been demonstrated; the complete end-to-end workflow is not yet integrated.
- Dynamic sheet selection and view placement have been tested on sample plate geometries, not arbitrary parts or assemblies.
- Drawing annotation placement, title block properties and collision detection require further development.
- DXF files have been generated and opened in AutoCAD, but export status reporting and full dimensional validation remain unresolved.
- Local template paths and installation-specific dependencies may require configuration.
- Outputs require engineering review before manufacturing use.

## Author

Yunus Emre Özden — Mechanical Design and Engineering Automation

Independent portfolio project. Not affiliated with or endorsed by SOLIDWORKS.
