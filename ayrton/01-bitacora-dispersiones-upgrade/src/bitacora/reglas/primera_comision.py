"""1. La comisión de la venta original se paga primero (solo Upgrade).

En una dispersión VENTAS lo que se paga ES la 1ª comisión, así que no bloquea. La etiqueta sale
del dinero (Ayrton, 23-nov): con saldo REVISADO SIN DISPERSAR, sin saldo SIN SALDO UPGRADE, con
la nota "1ER COMISION EN PROCESO DE PAGO / …" (ver saldo.saldo_ventas). Bere usaba PENDIENTE.
"""

from ..modelo import Etiqueta, Hallazgo


def primera_comision(e, ctx):
    if e.tipo_dispersion == "VENTAS":
        return None
    if e.primera_comision_liquidada is False:
        return Hallazgo("primera_comision", Etiqueta.PENDIENTE,
                        "1ER COMISIÓN EN PROCESO DE PAGO")  # antes citaba validaLiquidadas: jerga del sistema
    if e.primera_comision_liquidada is None:
        if e.en_espera:   # Ayrton, 23-nov: no es problema, todavía no toca
            return Hallazgo("primera_comision", motivo="UPGRADE RECIENTE (ESTATUS {st}) SIN SALDO: AÚN NO PASA A JURÍDICO NI APARECE EN EL REPORTE DE VENTAS. COMISIONISTAS Y 1ER COMISIÓN SE VALIDAN CUANDO AVANCE DE ESTATUS".format(st=e.estatus_contratacion))
        return Hallazgo("primera_comision", revisar="no está en el Reporte de ventas: no se pudo validar la 1ª comisión")
