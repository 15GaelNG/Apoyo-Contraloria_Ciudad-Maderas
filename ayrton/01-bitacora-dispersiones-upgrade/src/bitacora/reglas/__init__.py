"""Cadena de reglas en el ORDEN DE NEGOCIO: la primera que bloquea decide la etiqueta.

Para agregar una regla: escribe una función `regla(expediente, contexto)` que devuelva
un Hallazgo, una lista de hallazgos o None, en su propio archivo, y agrégala a REGLAS
en el lugar que le toca.
"""

from .casas import casas
from .comisionistas import comisionistas
from .esquema import esquema
from .fuera_del_panel import fuera_del_panel
from .indicaciones import flex, indicaciones
from .listados import listados
from .mensualidad import mensualidad
from .primera_comision import primera_comision
from .saldo import saldo
from .tipo_dispersion import tipo_dispersion
from .vigencia import vigencia

REGLAS = [
    fuera_del_panel,
    casas,              # 0. CRM trae pagos o comisión de Casas -> CASAS    # 0. ya no está en el panel de Dispersión -> YA DISPERSADO (FINAL: no sigue)
    indicaciones,       # 0. indicaciones de arriba de la bitácora (solo avisa)
    flex,               # 0. Maderas Flex -> NO DISPERSAR
    listados,           # 0. listado del Control (sin beneficios / origen CPCQRO) -> no se dispersa hasta que haya esquema
    tipo_dispersion,    # 0. EEC (Upgrade) o VENTAS (primera venta) (solo avisa)
    primera_comision,   # 1. 1ª comisión sin liquidar -> PENDIENTE
    comisionistas,      # 2. gerente según directorio -> MODIFICACION CONTRALORIA
    esquema,            # 3. 5% de superficie -> MODIFICACION CONTRALORIA
    mensualidad,        # 4. leyenda 2ª/3ª -> 2DA / 3RA MENSUALIDAD
    vigencia,           # 4b. ventanita de hace más de N días (solo avisa: revisar)
    saldo,              # 5. sin dinero nuevo -> SIN SALDO UPGRADE (VENTAS: Neodata − total pagado)
]
