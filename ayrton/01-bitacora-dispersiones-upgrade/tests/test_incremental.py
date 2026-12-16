"""Descarga incremental: qué lotes se vuelven a bajar (con descargas simuladas en una carpeta temporal)."""

import dataclasses
import json
from pathlib import Path

from bitacora import incremental as inc
from bitacora.config import Config, DIAS_MAX
from datetime import date

CFG = Config(asignados=(), bitacora_bere=Path("."), descargas=Path("."), llave_google=Path("."),
             cliente_oauth=Path("."), token_lectura=Path("."), correo_lectura="", salida=Path("."), sheet_id="",
             bere_sheet_id="", no_tocar=(), fecha_cinco_comisionistas=date(2024, 3, 10), factor_superficie=1.05,
             tolerancia_pesos=1.0)


def _ventana(raiz: Path, dia: str, lotes: list[str]):
    c = raiz / "crm" / "dispersion_detalle" / dia
    (c / "respuestas").mkdir(parents=True, exist_ok=True)
    (c / "ventana_saldos.xlsx").write_bytes(b"x")          # marca de terminada
    for i, l in enumerate(lotes):
        (c / "respuestas" / f"{l}_{i}.json").write_text("{}", encoding="utf-8")


def _montos(raiz: Path, dia: str, montos: dict[str, float]):
    c = raiz / "crm" / "reestructura_mensualidades" / dia
    c.mkdir(parents=True, exist_ok=True)
    (c / "filas.jsonl").write_text("\n".join(json.dumps({"LOTE": l, "MontoTotalPagado": m}) for l, m in montos.items()),
                                   encoding="utf-8")


def _panel(raiz: Path, dia: str, estatus: dict[str, int]):
    c = raiz / "crm" / "dispersion" / dia
    c.mkdir(parents=True, exist_ok=True)
    (c / "filas.jsonl").write_text("\n".join(json.dumps({"nombreLote": l, "idStatusContratacion": s})
                                             for l, s in estatus.items()), encoding="utf-8")


def _cfg(tmp_path, **kw):
    return dataclasses.replace(CFG, descargas=tmp_path / "d", salida=tmp_path / "s", **kw)


def test_solo_baja_lo_que_cambio(tmp_path):
    raiz = tmp_path / "d"
    lotes = ["A-AAAH-001", "A-AAAH-002", "A-AAAH-003", "A-AAAH-004"]
    _ventana(raiz, "2026-11-20", lotes[:3])                                      # 004 nunca se ha bajado
    _montos(raiz, "2026-11-20", {"A-AAAH-001": 100, "A-AAAH-002": 200, "A-AAAH-003": 300})
    _montos(raiz, "2026-11-21", {"A-AAAH-001": 150, "A-AAAH-002": 200, "A-AAAH-003": 300})   # 001: dinero nuevo
    _panel(raiz, "2026-11-20", {l: 11 for l in lotes})
    _panel(raiz, "2026-11-21", {"A-AAAH-001": 11, "A-AAAH-002": 11, "A-AAAH-003": 15, "A-AAAH-004": 11})  # 003: estatus
    s = inc.elegir("ventana", lotes, raiz, _cfg(tmp_path), hoy="2026-11-21")
    assert s.motivos == {"A-AAAH-001": "dinero nuevo (Verificar montos)", "A-AAAH-003": "cambió en el panel",
                         "A-AAAH-004": "nunca se ha bajado"}
    # Estados de cuenta solo mira el dinero; los historiales, el estatus.
    _ventana(raiz, "2026-11-20", lotes[:3])
    assert "A-AAAH-003" not in inc.elegir("ventana", lotes[:3], raiz, _cfg(tmp_path), hoy="2026-11-20").motivos


def test_lo_bajado_hoy_no_se_repite(tmp_path):
    raiz = tmp_path / "d"
    _ventana(raiz, "2026-11-21", ["A-AAAH-001"])
    _montos(raiz, "2026-11-21", {"A-AAAH-001": 100})
    assert inc.elegir("ventana", ["A-AAAH-001"], raiz, _cfg(tmp_path), hoy="2026-11-21").refrescar == []


def test_red_de_seguridad_escalonada(tmp_path):
    raiz = tmp_path / "d"
    lotes = [f"A-AAAH-{i:03d}" for i in range(70)]
    _ventana(raiz, "2026-11-01", lotes)
    _montos(raiz, "2026-11-01", {l: 1 for l in lotes})
    _montos(raiz, "2026-11-05", {l: 1 for l in lotes})
    cfg = _cfg(tmp_path)
    # Día 4 de 7: nadie venció, pero ya pasaron la mitad del plazo → solo una tajada diaria (70/7 = 10)
    s = inc.elegir("ventana", lotes, raiz, cfg, hoy="2026-11-05")
    assert len(s.refrescar) == 10 and set(s.motivos.values()) == {"red de seguridad (7 días)"}
    # Día 7: todos vencieron → entran todos (no se queda ninguno más viejo que el plazo)
    assert len(inc.elegir("ventana", lotes, raiz, cfg, hoy="2026-11-08").refrescar) == 70
    assert DIAS_MAX["ventana"] == 7


def test_no_reintenta_a_diario_lo_que_no_se_puede_bajar(tmp_path):
    raiz = tmp_path / "d"
    _ventana(raiz, "2026-11-20", ["A-AAAH-001"])
    cfg = _cfg(tmp_path)
    corrida = cfg.salida / "corridas" / "2026-11-20"
    corrida.mkdir(parents=True)
    (corrida / "lotes_ventana.txt").write_text("A-AAAH-009\n", encoding="utf-8")   # se pidió ayer y no salió
    s = inc.elegir("ventana", ["A-AAAH-009"], raiz, cfg, hoy="2026-11-21")
    assert s.refrescar == []
    assert inc.elegir("ventana", ["A-AAAH-009"], raiz, cfg, hoy="2026-11-24").refrescar == ["A-AAAH-009"]


def test_apagado_baja_todo(tmp_path):
    s = inc.elegir("ventana", ["A-AAAH-001", "A-AAAH-002"], tmp_path / "d", _cfg(tmp_path, incremental=False))
    assert s.refrescar == ["A-AAAH-001", "A-AAAH-002"]
