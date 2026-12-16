"""Datos viejos o faltantes: el motor no decide a ciegas, pide revisar.

- La ventanita puede venir de un día anterior (la descarga diaria solo baja los lotes que cambiaron). Si es más
  vieja que `ventana_dias_max`, pasa por ejemplo con lotes que hoy el CRM no dejó descargar (sin botón).
- El estado de cuenta (Neodata o GPH) en reubicaciones con disponible: la regla de saldo compara el CRM contra el
  dinero nuevo real (Neodata − traspaso, `modelo.dinero_nuevo_reubicacion`) y para eso necesita los pagos. Si no hay
  estado de cuenta, o es más viejo que su plazo, esa comprobación no se hizo y hay que decirlo (24-nov).
"""

from datetime import date

from ..modelo import Etiqueta, Hallazgo


def _dias(fecha: str) -> int | None:
    try:
        return (date.today() - date.fromisoformat(fecha)).days
    except ValueError:
        return None


def vigencia(e, ctx):
    out = []
    v = e.ventana
    if v and e.ventana_fecha:
        dias = _dias(e.ventana_fecha)
        if dias is not None and dias > ctx.config.ventana_dias_max:
            out.append(Hallazgo("vigencia", revisar=f"la ventanita es del {e.ventana_fecha} ({dias} días): puede no estar "
                                                     "al día; volver a bajarla o revisarla en el CRM"))
    if v and e.tipo_dispersion == "EEC" and len(e.reubicada_de) == 1 and v.disponible > ctx.config.tolerancia_pesos:
        plazo = int(ctx.config.dias_max.get("estados_cuenta", 14))
        dias = _dias(e.pagos_fecha) if e.pagos_fecha else None
        if not e.pagos_fecha:
            # REVISAR y no solo aviso (10-dic, HORH-246): el CRM decía $7,739.58 para dispersar y era solo el traspaso.
            out.append(Hallazgo("vigencia", Etiqueta.REVISAR,
                                revisar="reubicación con disponible y SIN estado de cuenta: no se comprobó el dinero nuevo "
                                        "real (Neodata − traspaso); bajar su estado de cuenta o revisarlo en Neodata"))
        elif dias is not None and dias > plazo:
            out.append(Hallazgo("vigencia", revisar=f"el estado de cuenta es del {e.pagos_fecha} ({dias} días): el dinero "
                                                     "nuevo real puede no estar al día; volver a bajarlo"))
    return out or None
