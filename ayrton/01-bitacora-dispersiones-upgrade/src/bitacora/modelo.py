"""Modelo del dominio. No lee archivos ni hace peticiones: solo describe los datos.

- `Expediente`: todo lo que sabemos de un lote, ya juntado desde las fuentes.
- `Hallazgo`: lo que una regla concluye de un expediente.
- `Resultado`: la decisión final del motor para un lote.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from enum import StrEnum


class Etiqueta(StrEnum):
    """Catálogo de etiquetas de la columna COMENTARIO (AB) de la bitácora de Bere."""

    PENDIENTE = "PENDIENTE"
    MODIFICACION_CONTRALORIA = "MODIFICACION CONTRALORIA"
    VENTAS = "CONFIRMAR CON VENTAS"   # antes «VENTAS» (chocaba con «DISPERSIÓN VENTAS»); catálogo 26-nov
    SEGUNDA_MENSUALIDAD = "2DA MENSUALIDAD"
    TERCERA_MENSUALIDAD = "3RA MENSUALIDAD"   # como en el catálogo (lista desplegable) de Bere
    SIN_SALDO = "SIN SALDO UPGRADE"
    REVISADO_SIN_DISPERSAR = "REVISADO SIN DISPERSAR"
    OK = "OK"
    TICKET = "TICKET"
    INCIDENCIA_ADMINISTRACION = "INCIDENCIA ADMINISTRACION"
    NO_DISPERSAR = "NO DISPERSAR"
    CASAS = "CASAS"
    LOTE_SIN_BENEFICIOS = "LOTE SIN BENEFICIOS"
    VENTA_ESPECIAL = "VENTA ESPECIAL"
    BONO_DE_TIERRA = "BONO DE TIERRA"
    YA_DISPERSADO = "YA DISPERSADO"  # nuevo (Ayrton, 23-nov): salió del panel de Dispersión; no está en la lista de Bere
    REVISAR = "REVISAR"  # el motor no pudo decidir (desde el catálogo 26-nov se escribe en AB en vez de dejarla vacía)


# ---------- piezas de un expediente ----------

@dataclass(frozen=True)
class Deposito:
    """Un depósito de Neodata visto en la ventana del CRM."""
    folio: str
    cuenta_anterior: bool          # True = cuenta del traspaso
    folio_tambien_en_anterior: bool
    aplicado_cuenta: float         # total aplicado de esa cuenta (no del depósito)
    fecha_poliza: str


@dataclass(frozen=True)
class Pago:
    """Un pago del estado de cuenta GPH."""
    fecha: str
    folio: str
    plan: str
    capital: float

    @property
    def plan_nuevo(self) -> bool:
        return "UPG" in self.plan.upper()


@dataclass(frozen=True)
class Ventana:
    """Saldos de la ventana del lote en CRM › Comisiones › Dispersión."""
    disponible: float
    enganche: float
    cuenta_anterior_aplicado: float
    cuenta_nueva_aplicado: float
    mensaje: str
    # Lo que muestra CRM › Comisiones › Totales lote (vienen en la respuesta de la ventana):
    aportado: float = 0.0              # "Aportado (Neodata)": todo lo aplicado al lote, incluida la cuenta anterior
    pagado_primera_venta: float = 0.0  # "ABONADO PASADO": lo que pagaron los ejecutivos senior (pagadoOrigen)
    pagado_lote: float = 0.0           # "TOTAL PAGADO": lo dispersado en este lote (abonadoAnterior)
    con_totales: bool = False          # si la respuesta traía esos datos
    pagos_casas: float = 0.0           # fila_lista.pagosCasas
    registro_casas: bool = False       # fila_lista.registroComisionCasas
    esquema_casas: str = ""            # fila_lista.esquemaCreditoCasas ("2" = esquema de crédito de casas)
    plan_pct: float = 0.0              # % del plan de 1ª venta (bolsasDispersion.planPorcentajeTotal: 8, 9, 13…)
    origen: str = ""                   # lote(s) de origen (nombreLoteReub); igual al lote si se reestructuró en el mismo

    @property
    def atorado(self) -> float:
        """Pagos que cayeron en la cuenta del traspaso después del Upgrade."""
        return self.cuenta_anterior_aplicado - self.enganche

    @property
    def total_pagado(self) -> float:
        """Total pagado de la comisión, las dos partes del panel Totales lote (incluye empresa)."""
        return self.pagado_primera_venta + self.pagado_lote

    @property
    def disponible_real(self) -> float:
        """Dispersión VENTAS: Neodata − total pagado (Bere, 20-nov; el disponible del CRM viene inflado)."""
        return round(self.aportado - self.total_pagado, 2)


@dataclass(frozen=True)
class Comisionista:
    puesto: str
    nombre: str
    porcentaje: float
    total: float
    abonado: float
    pendiente: float


@dataclass
class Expediente:
    lote: str
    id_lote: str
    asignado: str
    # fila de la bitácora de Bere (columna -> valor) y del panel del CRM (campo -> valor)
    bere: dict = field(default_factory=dict)
    panel: dict | None = None
    # lo que el motor escribió ayer en COMENTARIO de este lote en el libro real ({etiqueta, motor, fijado}); None = no lo escribió
    escrito: dict | None = None
    # datos ya interpretados
    fecha_juridico: date | None = None
    juridico_usuario: str = ""
    fecha_juridico_bere: date | None = None   # columna Z de Bere (para cotejar con la del CRM)
    juridico_sin_reconocer: list = field(default_factory=list)   # movimientos de Jurídico que no son «contrato y
                                           # rescisión» (10-dic): si el CRM renombra el paso, se avisa en vez de «sin fecha»
    primera_comision_liquidada: bool | None = None
    superficie_destino: float | None = None
    superficie_origen: float | None = None
    tipo_proceso: str = ""
    estatus_contratacion: int | None = None   # 9–14 = etapa de anticipo; 15 = contratado
    # Tipo de dispersión: "EEC" = Upgrade (trae al director de proyectos especiales) o
    # "VENTAS" = primera venta (más comisionistas, % suman 8 o más). Según la ventana y según la
    # columna DETALLES (W) de la bitácora de Bere.
    tipo_ventana: str = ""
    tipo_bere: str = ""
    leyenda_mensualidad: int = 0           # 0, 2 o 3 (la mayor de CRM, comentarios de Bere y Control UPGRADE)
    leyenda_crm: int = 0                   # la del historial del CRM y los comentarios de Bere
    leyenda_control: int | None = None     # la del Control UPGRADE (None = no está o no la llenaron)
    ventana: Ventana | None = None
    depositos: list[Deposito] = field(default_factory=list)
    pagos: list[Pago] = field(default_factory=list)
    comisionistas: list[Comisionista] = field(default_factory=list)
    indicacion: str = ""                   # bloque de indicaciones arriba de la bitácora
    precio_origen: float = 0.0             # Reporte de ventas: totalNeto2Origen (precio del lote antes del Upgrade)
    control: dict | None = None            # Control UPGRADE: traspaso, corrida, ventanilla, tipo_origen, asignado
    primer_proceso: list = field(default_factory=list)   # 2.º proceso: procesos donde el lote de origen fue destino
    listado: str = ""                      # listado del Control con la comisión detenida (sin beneficios, origen CPCQRO)
    contratos_neodata: list = field(default_factory=list)   # catálogo de Neodata: contratos del lote (-C1, -C2…, cancelados)
    ventana_fecha: str = ""                # día de la ventanita usada (AAAA-MM-DD); puede ser de días anteriores
    pagos_fecha: str = ""                  # día del estado de cuenta usado ("" = no hay estado de cuenta del lote)
    pagos_origen: str = ""                 # sistema del estado de cuenta usado: "neo" | "gph"
    hoja_de_hoy: bool = False              # la pestaña leída es la de HOY (segunda corrida del día): su OK es de hoy

    @property
    def absorbido_traspaso(self) -> tuple[float, float, float] | None:
        """(dinero nuevo real, lo que reconoce el CRM, lo absorbido por el traspaso interno).
        Real = Neodata − traspaso (Bere, junta 20-nov: NINH-004 207,776 − 184,958 = 22,817; el CRM
        solo reconoce 3,442.65 porque Admon metió los pagos entre la corrida y ventanilla al traspaso)."""
        v = self.ventana
        if self.reubicada_de:
            # No aplica en reubicaciones: el traspaso es dinero del lote VIEJO y Neodata trae el NUEVO, así que
            # "Neodata − traspaso" no mide nada (con la ventanita daba 26 falsos, p. ej. MAGH-077 $1.06 M; con el
            # Control, montos mal capturados: CHAH-058, ABEH-119, ARBH-051). 23-nov.
            return None
        traspaso = (self.control or {}).get("traspaso") or (v.enganche if v else 0)
        if not v or not v.aportado or not traspaso:
            return None
        real = round(v.aportado - traspaso, 2)
        reconocido = v.cuenta_nueva_aplicado or v.disponible
        return real, reconocido, round(real - reconocido, 2)

    @property
    def en_flex(self) -> bool:
        return bool(self.panel and self.panel.get("enMaderasFlex"))

    @property
    def contratado(self) -> bool:
        return (self.estatus_contratacion or 0) >= 15

    @property
    def en_espera(self) -> bool:
        """Upgrade recién apartado (estatus 10 o menos) y sin dinero para dispersar: todavía no pasa por jurídico
        ni aparece en el Reporte de ventas, así que es normal que falten esos datos (89 lotes el 23-nov)."""
        return (self.estatus_contratacion or 99) <= 10 and self.por_dispersar <= 1

    @property
    def por_dispersar(self) -> float:
        """Monto a dispersar.
        - VENTAS: Neodata − total pagado.
        - Upgrade contratado (15): lo que haya, con tope en lo que falta de la comisión.
        - Upgrade sin contratar (9–14): solo partes COMPLETAS: toda la comisión pendiente si alcanza,
          si no, la parte que toca (anticipo o segunda mitad); si ni eso alcanza, $0."""
        if not self.ventana:
            return 0.0
        if self.tipo_dispersion == "VENTAS" and self.ventana.con_totales:
            return self.ventana.disponible_real   # también reubicadas: Bere no suma el traspaso (26-nov)
        disp, pend = self.ventana.disponible, self.comision_pendiente
        if pend is None:
            return disp
        if self.contratado:
            return round(min(disp, pend), 2)
        parte = self.parte_por_cubrir
        if disp >= pend - 1:  # $1 de tolerancia; nunca más de lo que hay
            return round(min(disp, pend), 2)
        if parte and disp >= parte[1] - 1:
            return round(min(disp, parte[1]), 2)
        return 0.0

    @property
    def reubicada_de(self) -> list[str]:
        """Lote(s) viejo(s) si el lote nuevo viene de otro (reubicación/fusión); vacío si se reestructuró en el mismo."""
        v = self.ventana
        return [o for o in v.origen.split(",") if o and o != self.lote] if v else []

    def cuenta_reubicada(self, tol: float = 5.0) -> tuple[float, float, bool] | None:
        """VENTAS reubicada: (traspaso, Neodata nuevo + traspaso − pagado, ¿cuadra con el CRM?).
        Regla de terrenos (Bere, 18-nov): cuenta todo el dinero en Neodata, también el que se trajo del lote viejo.
        "Cuadra" = la cuenta da lo mismo que el CRM (±tol), o los dos dicen que no hay dinero."""
        v = self.ventana
        t = (self.control or {}).get("traspaso") or 0.0
        if not v or not t:
            return None
        calc = round(v.aportado + t - v.total_pagado, 2)
        cuadra = abs(calc - v.disponible) <= tol or (calc <= 1 and v.disponible <= 1)
        return t, calc, cuadra

    @property
    def dinero_nuevo_reubicacion(self) -> float | None:
        """Upgrade reubicado: dinero nuevo real = Neodata − traspaso, SOLO cuando los datos son limpios:
        el enganche de la ventanita es el traspaso del Control, Neodata ya incluye el traspaso, y la resta da lo mismo
        que la suma de los pagos que no son ENGANCHE del estado de cuenta. Si no, None (en muchas reubicaciones el
        Neodata del lote nuevo NO trae el traspaso y la resta da falsos; ver absorbido_traspaso, 23-nov).
        Bere 24-nov (ALMH-029, HUAH-066, COAH-008): el CRM ponía como disponible la comisión completa."""
        v, tr = self.ventana, (self.control or {}).get("traspaso")
        # len != 1 y no es_fusion: el panel a veces trae el origen con coma al inicio (NOGH-083: ',CMNQRO-ALKH-016')
        if not v or len(self.reubicada_de) != 1 or not tr or not v.aportado or not self.pagos:
            return None
        if abs(tr - v.enganche) > 1:
            return None
        real = round(v.aportado - tr, 2)
        otros = round(sum(p.capital for p in self.pagos if "ENGANCHE" not in p.plan.upper()), 2)
        if real < -1 or abs(real - otros) > 1:
            return None
        return max(real, 0.0)

    @property
    def comision_pendiente(self) -> float | None:
        """Lo que falta de pagar de la comisión (total − abonado de los comisionistas)."""
        if not self.comisionistas:
            return None
        return sum(c.total for c in self.comisionistas) - sum(c.abonado for c in self.comisionistas)

    @property
    def tipo_dispersion(self) -> str:
        return self.tipo_ventana or self.tipo_bere

    @property
    def anticipo_pendiente(self) -> float | None:
        """Lo que falta del anticipo (50% de la comisión menos lo ya abonado).
        None si no hay comisionistas en la ventana."""
        if not self.comisionistas:
            return None
        total = sum(c.total for c in self.comisionistas)
        abonado = sum(c.abonado for c in self.comisionistas)
        return total * 0.5 - abonado

    @property
    def parte_por_cubrir(self) -> tuple[str, float] | None:
        """Lo que el disponible tiene que cubrir COMPLETO mientras no esté contratado (estatus 9–14):
        el anticipo (50% − abonado) o, si el anticipo ya se pagó, la segunda mitad (total − abonado)."""
        if not self.comisionistas:
            return None
        total = sum(c.total for c in self.comisionistas)
        abonado = sum(c.abonado for c in self.comisionistas)
        if abonado < total * 0.5 - 1:
            return "anticipo", total * 0.5 - abonado
        return "segunda mitad de la comisión", total - abonado

    @property
    def es_fusion(self) -> bool:
        return "," in str((self.panel or {}).get("nombreLoteReub", ""))


@dataclass(frozen=True)
class Hallazgo:
    """Lo que concluye una regla.

    - `etiqueta`: si no es None, la regla BLOQUEA y propone esa etiqueta.
    - `motivo`: texto con números que va a la columna MOTIVO.
    - `revisar`: texto que va a REVISAR A MANO (el motor no está seguro).
    """
    regla: str
    etiqueta: Etiqueta | None = None
    motivo: str = ""
    revisar: str = ""


# Decisiones manuales de Bere (indicaciones de DG/Admon, casas, donación…): el motor las respeta en AB
# y deja su propio cálculo en las notas (Ayrton, 23-nov).
MANUALES = {Etiqueta.NO_DISPERSAR, Etiqueta.CASAS, Etiqueta.VENTA_ESPECIAL, Etiqueta.LOTE_SIN_BENEFICIOS,
            Etiqueta.BONO_DE_TIERRA, Etiqueta.INCIDENCIA_ADMINISTRACION}


@dataclass
class Resultado:
    expediente: Expediente
    etiqueta: Etiqueta
    hallazgos: list[Hallazgo]
    calculo: "Resultado | None" = None   # si se respetó una decisión manual de Bere: lo que calculó el motor

    @property
    def motivo(self) -> str:
        return "; ".join(h.motivo for h in self.hallazgos if h.motivo)

    @property
    def revisar(self) -> str:
        return "; ".join(h.revisar for h in self.hallazgos if h.revisar)
