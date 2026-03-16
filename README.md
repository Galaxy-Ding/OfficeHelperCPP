# OfficeHelperCPlusPlus

This repo contains the C++ implementation of OfficeHelper.

## Main Project

- `OfficeHelperCpp/`: the C++ library (CMake + tests + vcpkg manifest).

## Repo Hygiene (Before First Push)

- Generated build outputs must stay out of git (`build*/`, `.vs/`, `vcpkg_installed/` are ignored).
- Large Office sample files should be stored with Git LFS or external download (default: ignored by `.gitignore`).

## Quick Start

See `OfficeHelperCpp/README.md`.
