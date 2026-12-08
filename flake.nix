{
  description = "Managed Python development environment";

  inputs = {
    nixpkgs.url = "github:NixOS/nixpkgs/nixos-unstable";
    flake-parts.url = "github:hercules-ci/flake-parts";
    treefmt-nix.url = "github:numtide/treefmt-nix";
    pre-commit-hooks.url = "github:cachix/git-hooks.nix";
  };

  outputs =
    inputs@{ flake-parts, treefmt-nix, ... }:
    flake-parts.lib.mkFlake { inherit inputs; } {
      systems = [
        "x86_64-linux"
        "aarch64-linux"
      ];

      imports = [ treefmt-nix.flakeModule ];

      perSystem =
        {
          config,
          pkgs,
          system,
          ...
        }:
        let
          python = pkgs.python313;
          preCommitCheck = inputs.pre-commit-hooks.lib.${system}.run {
            src = ./.;
            hooks = {
              treefmt = {
                enable = true;
                entry = "${config.treefmt.build.wrapper}/bin/treefmt --fail-on-change";
                pass_filenames = false;
              };

              ruff-check = {
                enable = true;
                entry = "${pkgs.ruff}/bin/ruff check .";
                pass_filenames = false;
              };

              ruff-format = {
                enable = true;
                entry = "${pkgs.ruff}/bin/ruff format --check .";
                pass_filenames = false;
              };

              python-test = {
                enable = true;
                entry = "${pkgs.uv}/bin/uv run --python ${python}/bin/python3 --no-python-downloads --locked pytest";
                pass_filenames = false;
              };
            };
          };
        in
        {
          treefmt = {
            projectRootFile = "flake.nix";
            programs.nixfmt.enable = true;
          };

          devShells.default = pkgs.mkShell {
            name = "python-project";
            packages = [
              python
              pkgs.uv
              pkgs.ruff
              pkgs.pyright
              pkgs.git
              pkgs.just
              config.treefmt.build.wrapper
            ];
            UV_PYTHON = "${python}/bin/python3";
            UV_PYTHON_DOWNLOADS = "never";
            inherit (preCommitCheck) shellHook;
          };
        };
    };
}
