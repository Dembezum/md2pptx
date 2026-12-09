{
  description = "Markdown to editable PowerPoint";

  inputs = {
    nixpkgs.url = "github:NixOS/nixpkgs/nixos-unstable";
    flake-parts.url = "github:hercules-ci/flake-parts";
  };

  outputs =
    inputs@{ flake-parts, ... }:
    flake-parts.lib.mkFlake { inherit inputs; } {
      systems = [
        "x86_64-linux"
        "aarch64-linux"
      ];

      perSystem =
        { config, pkgs, ... }:
        let
          python = pkgs.python313;

          dependencies = with python.pkgs; [
            python-pptx
            pygments
            pillow
          ];

          runtime = with pkgs; [
            pandoc
            mermaid-cli
          ];
        in
        {
          packages.default = python.pkgs.buildPythonApplication {
            pname = "md2pptx";
            version = "0.4.0";
            src = ./.;
            pyproject = true;

            build-system = [ python.pkgs.hatchling ];
            inherit dependencies;

            nativeBuildInputs = [ pkgs.makeWrapper ];

            postFixup = ''
              wrapProgram "$out/bin/md2pptx" \
                --prefix PATH : ${pkgs.lib.makeBinPath runtime}
              wrapProgram "$out/bin/md2pptx-web" \
                --prefix PATH : ${pkgs.lib.makeBinPath runtime}
            '';
          };

          apps.default = {
            type = "app";
            program = "${config.packages.default}/bin/md2pptx";
          };

          apps.web = {
            type = "app";
            program = "${config.packages.default}/bin/md2pptx-web";
          };

          devShells.default = pkgs.mkShell {
            packages = runtime ++ [
              (python.withPackages (_: dependencies))
              pkgs.ruff
              pkgs.just
              pkgs.nixfmt
            ];
          };
        };
    };
}
