from dataclasses import dataclass


@dataclass(frozen=True)
class Theme:
    bg: str
    fg: str
    accent: str
    cover: str
    muted: str
    font: str = "Aptos"


THEMES = {
    "professional": Theme("F5F7FA", "102238", "267CA3", "102238", "526579"),
    "technical": Theme("131B24", "E2EDF5", "52D6BA", "10151C", "A7BACB"),
    "academic": Theme("F7F4EE", "333333", "79434F", "49303A", "746A65", "Georgia"),
    "minimal": Theme("FFFFFF", "161616", "555555", "161616", "666666"),
}
