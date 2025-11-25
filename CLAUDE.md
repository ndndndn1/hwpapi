# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**hwpapi** is a Python wrapper for Hancom Office Hwp (한글) automation using win32com. It provides a Pythonic interface to automate Korean word processing tasks, making it easier to work with HWP documents compared to raw win32com API calls.

**Important constraints:**
- Windows-only (requires Hancom Office installed)
- This is an **nbdev-based project** - all source code lives in Jupyter notebooks under `nbs/`
- Python code in `HwpApi/` is **auto-generated** - never edit these files directly

## Development Workflow

### nbdev Development

This project uses [nbdev](https://nbdev.fast.ai/), which means:

1. **Source of truth**: Jupyter notebooks in `nbs/` directory
2. **Generated code**: Python modules in `HwpApi/` package (auto-generated from notebooks)
3. **Documentation**: Also generated from notebooks using Quarto

**Key nbdev commands:**
```bash
# Export notebooks to Python modules
nbdev_export

# Build documentation
nbdev_docs

# Run tests from notebooks
nbdev_test

# Clean notebooks (remove outputs, metadata)
nbdev_clean

# Install package in development mode
pip install -e .
```

### Editing Code

**To modify code:**
1. Edit the Jupyter notebooks in `nbs/02_api/` or `nbs/01_tutorials/`
2. Run `nbdev_export` to regenerate the Python modules
3. Never directly edit files in `HwpApi/` - they are auto-generated

**Notebook structure:**
- `nbs/02_api/00_core.ipynb` → `HwpApi/core.py`
- `nbs/02_api/01_actions.ipynb` → `HwpApi/actions.py`
- `nbs/02_api/02_functions.ipynb` → `HwpApi/functions.py`
- `nbs/02_api/03_dataclasses.ipynb` → `HwpApi/dataclasses.py`
- `nbs/02_api/04_constants.ipynb` → `HwpApi/constants.py`

### Installation

```bash
# Install dependencies
pip install -r requirements.txt
# or from settings.ini dependencies: fastcore, pywin32

# Install in development mode
pip install -e .
```

## Architecture

### Core Components

**App/Engine (`core.py`):**
- `Engine`: Low-level wrapper around HWPFrame.HwpObject
- `App`: High-level interface with convenient methods
- `App.api`: Access to underlying win32com object for full HWP API
- `App.actions`: Access to action wrappers

**Actions (`actions.py`):**
- Wraps HWP actions (InsertText, CharShape, ParaShape, etc.)
- Each action has a ParameterSet (pset) for configuration
- Action pattern: create action → configure pset → execute

**Data Classes (`dataclasses.py`):**
- `CharShape`: Character formatting (font, size, color, effects)
- `ParaShape`: Paragraph formatting (alignment, spacing, margins)
- `PageShape`: Page layout configuration
- Provides type-safe interfaces to HWP formatting

**Functions (`functions.py`):**
- `dispatch()`: Handles win32com cache issues
- `get_hwp_objects()`: Gets running HWP instances
- Conversion utilities: `mili2unit()`, `point2unit()`, color converters
- ParameterSet helpers: `get_charshape_pset()`, `set_charshape_pset()`

**Constants (`constants.py`):**
- Font lists for different languages (Korean, English, Chinese, Japanese)
- Field name lists for character and paragraph properties

### Design Philosophy

The package follows xlwings-style design:
1. **High-level convenience methods** for common tasks (e.g., `app.insert_text()`, `app.set_charshape()`)
2. **Low-level access** via `App.api` for full win32com compatibility
3. **Pythonic interface** - use Python objects instead of COM ParameterSets where possible

## Testing

Tests are embedded in notebooks using nbdev's testing framework.

**Run tests:**
```bash
nbdev_test
```

Tests use `#|export` and `#|hide` directives in notebook cells.

## Building Documentation

Documentation is built with Quarto from the notebooks:

```bash
# Build docs
nbdev_docs

# Preview docs locally
nbdev_preview
```

Documentation is automatically deployed to GitHub Pages via `.github/workflows/deploy.yaml` when pushing to main/master.

## Project Structure

```
hwpapi/
├── nbs/                          # Jupyter notebooks (SOURCE OF TRUTH)
│   ├── 01_tutorials/            # Tutorial notebooks
│   ├── 02_api/                  # API implementation notebooks
│   │   ├── 00_core.ipynb       # Engine/App classes
│   │   ├── 01_actions.ipynb    # Action wrappers
│   │   ├── 02_functions.ipynb  # Utility functions
│   │   ├── 03_dataclasses.ipynb # Data structures
│   │   └── 04_constants.ipynb  # Constants
│   └── index.ipynb             # Documentation homepage
├── HwpApi/                      # Generated Python package (DO NOT EDIT)
│   ├── core.py
│   ├── actions.py
│   ├── functions.py
│   ├── dataclasses.py
│   └── constants.py
├── docs/                        # Generated documentation
├── settings.ini                 # nbdev configuration
└── setup.py                     # Package setup (generated)
```

## Common Patterns

### Creating an App instance
```python
from hwpapi.core import App
app = App()  # Creates new HWP instance
```

### Using high-level methods
```python
app.insert_text("Hello World")
app.set_charshape(bold=True, italic=True, size=12)
```

### Using actions directly
```python
action = app.actions.CharShape()
pset = action.pset
pset.Bold = 1
pset.Italic = 1
action.run()
```

### Accessing win32com directly
```python
hwp = app.api  # Raw win32com object
hwp.Run("BreakPage")  # Direct HWP API call
```

## Configuration Files

- `settings.ini`: nbdev project configuration (version, dependencies, metadata)
- `nbs/nbdev.yml`: Quarto website configuration
- `.github/workflows/deploy.yaml`: Auto-deploy docs to GitHub Pages

## Important Notes

1. **Windows-only**: This package requires Windows with Hancom Office installed
2. **Edit notebooks, not Python files**: All `.py` files in `HwpApi/` are auto-generated
3. **Run `nbdev_export`** after editing notebooks to update Python modules
4. **Version updates**: Update version in `settings.ini`, not in code
5. **DLL included**: Package includes `FilePathCheckerModuleExample.dll` for file path validation
