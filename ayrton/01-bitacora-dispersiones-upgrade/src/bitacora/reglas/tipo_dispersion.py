"""0. Tipo de dispersión: Upgrade (EEC) o primera venta (VENTAS).

- EEC = Upgrade: entre los comisionistas figura el director de proyectos especiales.
- VENTAS = primera venta: no figura, son más comisionistas y los % suman 8 o más.
Se compara lo que dice la ventana del CRM con la columna DETALLES (W) de la bitácora de Bere.
El saldo de las VENTAS (Neodata − total pagado) lo calcula `saldo.saldo_ventas`.
"""

from ..modelo import Hallazgo


def tipo_dispersion(e, ctx):
    if e.tipo_ventana and e.tipo_bere and e.tipo_ventana != e.tipo_bere:
        return Hallazgo("tipo", revisar=f"la ventana del CRM parece dispersión {e.tipo_ventana} y DETALLES dice {e.tipo_bere}")
    if e.tipo_dispersion != "VENTAS":
        return None
    # «Liquidada» en el Reporte de ventas NO es dato (Bere, 25-nov 2:04–2:11). El único caso que importa (hay dinero
    # y la ventanita no trae comisión pendiente → TICKET, SACH-070) lo decide `saldo_ventas`; sin dinero no cambia nada.
    return [Hallazgo("tipo", motivo="DISPERSIÓN VENTAS (primera venta)")]
