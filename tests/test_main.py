from app.main import greet


def test_greet() -> None:
    assert greet() == "Hello, world!"
    assert greet("Template") == "Hello, Template!"
