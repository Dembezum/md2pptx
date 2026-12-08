default:
    @just --list

# Set the project name and initialize dependencies
init name:
    #!/usr/bin/env bash
    set -euo pipefail
    name={{quote(name)}}
    if [[ ! "$name" =~ ^[a-zA-Z0-9]+([._-][a-zA-Z0-9]+)*$ || "$name" == my-project ]]; then
        echo "Provide a valid project name other than my-project" >&2
        exit 1
    fi
    if ! grep -Fxq 'name = "my-project"' pyproject.toml; then
        echo "Project has already been initialized" >&2
        exit 1
    fi
    sed -i "s|^name = \"my-project\"$|name = \"$name\"|" pyproject.toml
    uv sync
    echo "Project initialized: $name"

# Run the application
run *args:
    uv run app {{args}}

# Build the Python distribution
build:
    uv build

# Run all tests
test:
    uv run --locked pytest

# Run the linter
lint:
    ruff check .

# Format Python and Nix files
fmt:
    ruff check --fix .
    ruff format .
    treefmt

# Run the same validation as CI
check: test lint build
    ruff format --check .
    treefmt --fail-on-change

# Update pinned Nix dependencies and verify them
update:
    nix flake update
    nix develop --command just check
