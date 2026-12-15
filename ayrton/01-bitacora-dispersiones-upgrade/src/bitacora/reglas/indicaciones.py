"""0. Indicaciones de arriba de la bitácora y Maderas Flex."""

from ..modelo import Etiqueta, Hallazgo


def indicaciones(e, ctx):
    """Si el lote está en el bloque de indicaciones de Bere, se avisa (no se decide por ella)."""
    if e.indicacion:
        return Hallazgo("indicaciones", revisar=f"INDICACIÓN en la bitácora: {e.indicacion}")


def flex(e, ctx):
    if e.en_flex:
        return Hallazgo("flex", Etiqueta.NO_DISPERSAR, "está en Maderas Flex: no se dispersa por ahora")
