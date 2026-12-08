# Python project

A Python project with a pinned toolchain, formatting, linting, tests and CI.

## Setup

```bash
git add . &&
nix develop --command just init my-app &&
git add . &&
nix develop --command just check &&
nix develop --command git commit -m "Initial project" &&
direnv allow
```

Without direnv, enter the environment with `nix develop`.

## Development

| Command | Description |
| --- | --- |
| `just` | List commands |
| `just run` | Run the application |
| `just build` | Build distributions in `dist/` |
| `just test` | Run tests |
| `just lint` | Run the linter |
| `just fmt` | Format Python and Nix files |
| `just check` | Run CI checks |
| `just update` | Update pinned Nix dependencies and validate |

## Dependencies

```bash
uv add requests
uv add --dev pytest-cov
uv run python --version
```

Commit `pyproject.toml` and `uv.lock`. uv creates and manages `.venv`; no manual activation is needed. Use `.venv/bin/python` in your editor if needed. Pyright is available for editor integration or optional type checks.

Use `uv lock --upgrade` to update Python dependencies and `just update` to update Nix inputs. Validate and commit the updated lock files.
