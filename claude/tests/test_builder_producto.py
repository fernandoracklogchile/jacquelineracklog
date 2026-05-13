from claude.analista_costos.builder import normalize_producto


def test_canonical_codes_pass_through():
    assert normalize_producto("RS") == "RS"
    assert normalize_producto("AR") == "AR"
    assert normalize_producto("ACC") == "ACC"


def test_alt_prefix_stripped():
    assert normalize_producto("ALT RS") == "RS"
    assert normalize_producto("ALT AR") == "AR"


def test_compound_kept():
    assert normalize_producto("RS-AR") == "RS-AR"


def test_unknown_returns_otro():
    """Unknown values map to OTRO (and quality.py will flag them)."""
    assert normalize_producto("PORTABOBINAS") == "OTRO"
    assert normalize_producto("PILAR") == "OTRO"


def test_case_insensitive_and_trimmed():
    assert normalize_producto("  rs  ") == "RS"
    assert normalize_producto("Ar") == "AR"
