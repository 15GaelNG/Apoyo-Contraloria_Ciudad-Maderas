"""Interfaz de las reglas.

Una regla es una función pura: recibe el expediente y el contexto, y devuelve un
`Hallazgo`, una lista de hallazgos o None si no aplica. No lee archivos ni hace peticiones.
- Si el hallazgo trae `etiqueta`, la regla BLOQUEA: la primera que bloquea decide la etiqueta.
- `motivo` y `revisar` se acumulan de todas las reglas.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, Union

from ..config import Config
from ..fuentes.bitacora_bere import Puesto
from ..modelo import Expediente, Hallazgo


@dataclass(frozen=True)
class Contexto:
    config: Config
    directorio: list[Puesto]


Regla = Callable[[Expediente, Contexto], Union[Hallazgo, list[Hallazgo], None]]


def pesos(x: float) -> str:
    return f"${x:,.2f}"
