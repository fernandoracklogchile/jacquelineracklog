from datetime import date
from pathlib import Path
from claude.analista_costos.models import ProjectRecord, Anomaly


def test_project_record_minimal():
    """ProjectRecord can be built with only required folder fields."""
    rec = ProjectRecord(
        mes="ENERO 2026",
        nv_folder="1460",
        cliente="KAYA UNITE",
        producto_raw="ALT RS",
        archivo_origen=Path("foo.xlsx"),
    )
    assert rec.proyecto is None
    assert rec.costo_total is None
    assert rec.precio_venta_vendedor is None


def test_project_record_full():
    """ProjectRecord accepts all financial fields."""
    rec = ProjectRecord(
        mes="ENERO 2026",
        nv_folder="1460",
        cliente="KAYA UNITE",
        producto_raw="ALT RS",
        archivo_origen=Path("foo.xlsx"),
        proyecto="KAYA UNITE",
        nv_xlsx="1460",
        vendedor="MB",
        costo_total=34579424.65,
        precio_venta_vendedor=41556924.0,
        ganancia_xlsx=6977499.35,
    )
    assert rec.costo_total == 34579424.65
    assert rec.vendedor == "MB"


def test_anomaly_minimal():
    """Anomaly requires severity, type, nv, file, message."""
    a = Anomaly(
        severidad="WARN",
        tipo="NV_MISMATCH",
        nv="1469",
        archivo=Path("foo.xlsx"),
        mensaje="folder=1469 xlsx=1460",
    )
    assert a.severidad == "WARN"
    assert a.detalle is None
