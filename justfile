default:
    @just --list

run *args:
    PYTHONPATH=src python -m md2pptx.cli {{args}}

build:
    nix build

fmt:
    ruff format src
    ruff check --fix src
    nixfmt flake.nix

lint:
    ruff check src

check: lint build

update:
    nix flake update

web *args:
    PYTHONPATH=src python -m md2pptx.webapp {{args}}
