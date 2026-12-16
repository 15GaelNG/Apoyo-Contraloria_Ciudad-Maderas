# Dispersión de comisiones Upgrade: reglas de negocio y problemas de sistemas

Inventario al 24-nov-2026. Fuentes:
- las 3 sesiones con Bere (18-nov, 20-nov y el video de dudas);
- sus respuestas por escrito (`Respuestas Bere.md`);
- las bitácoras del proyecto (`bitacora/`);
- lo que ya aplica el motor (`motor/src/bitacora/reglas/`).

Junto a cada regla se marca qué tan segura es:

| Marca | Significado |
|---|---|
| ✅ | La confirmó Bere |
| 🔎 | La deducimos de los datos |
| ❓ | Sigue abierta |

---

# A. Reglas de negocio de la dispersión Upgrade

Están en el orden en que se revisa cada lote.

## 0. ¿Qué entra y quién lo dispersa?

1. ✅ Solo se trabajan los lotes que aparecen en el panel **CRM › Comisiones › Dispersión**. Si un lote ya no
   aparece, se dispersó (YA DISPERSADO).
2. ✅ Hay dos tipos de dispersión:
   - **EEC (Upgrade):** entre los comisionistas figura el director de proyectos especiales, Alejandro González Dávalos.
   - **VENTAS (comisión pendiente de la 1ª venta):** él no figura, hay más comisionistas y los porcentajes suman 8.
3. ✅ **Maderas Flex** no se dispersa.
4. 🔎 Los lotes de **Casas** los dispersa el área de Casas. Las pistas son pagos o comisión de Casas en el CRM. El
   «esquema de crédito de casas» solo no basta.
5. ✅ Las **decisiones manuales de Bere** (NO DISPERSAR, indicaciones de Dirección, bono de tierra) se respetan.
6. ✅ **Lote sin beneficios:** el lote origen está en la lista de CHNGTO sin beneficios del Control. No se dispersa
   hasta que Ventas mande el esquema de comisión.
7. ❓ La venta especial y el bono de tierra no tienen regla definida.

## 1. Primero se paga la 1ª comisión

8. ✅ La comisión Upgrade no se paga mientras falte comisión de la venta original.
9. 🔎 Cuando el Reporte de ventas dice «liquidada», en realidad significa que **el panel no tiene la comisión
   registrada**, no que ya se pagó (comprobado en 71 de 71 lotes VENTAS).

## 2. Comisionistas

10. ✅ Con fecha de jurídico **antes del 9-mar-2024 cobran 4 comisionistas; desde esa fecha, 5**.
11. ✅ El gerente y el subdirector correctos son los del **DIRECTORIO GERENTES a la fecha de jurídico**. Si el lote
    tuvo varios procesos, se toma la fecha más reciente.
12. ✅ El subdirector es el de la **región del gerente**: SLP-León, CDMX-QRO o Mérida-Cancún.
13. ✅ Si un comisionista está equivocado o falta, va a **MODIFICACIÓN CONTRALORÍA**, con los nombres correctos. Lo
    corrige la coordinadora en el panel de incidencias.
14. ✅ Si el puesto estaba **vacante** en esa fecha, va a **TICKET** a TI.
15. ❓ En lotes de Cancún vendidos desde otra oficina, no sabemos si el gerente correcto es el de Cancún o el de la
    oficina que vendió.

## 3. Esquema de la reubicación

16. ✅ **Regla del 5%:** si la superficie destino es como máximo 1.05 veces la origen, es costo de operación; si es
    mayor, es excedente. En un excedente, además, el lote destino cuesta más.
17. 🔎 Solo se acusa error del CRM cuando **superficie y precio coinciden** en contra de lo que tiene capturado. Si se
    contradicen entre sí, no se acusa (❓ falta saber cuál manda).
18. 🔎 Tasas del simulador:

    | Esquema | Tasa |
    |---|---|
    | Costo de operación | 1.2% total |
    | Excedente | 8% |
    | Adendum | 0.6% |

    Reparto de la comisión de ventas: asesor 37.5%; 12.5% a cada uno de los demás.

## 4. Retención por mensualidad

19. ✅ Si el asesor aceptó cobrar hasta la **2ª o 3ª mensualidad**, se espera. La leyenda viene en el historial del
    CRM (paso «Listo Contraloría 15») o en el Control.
20. ✅ Solo cuentan los pagos del plan nuevo (REFINANCIAMIENTO UPG), medidos por **capital**. La mensualidad n tiene
    que estar **completa**: no basta con contar pagos, y no se compensan excedentes de las anteriores.

## 5. Saldo: ¿hay dinero nuevo?

21. ✅ **Dinero nuevo** son los pagos con **folio distinto al del traspaso**.
    - Lo que el cliente pagó entre la corrida y el ingreso a ventanilla, Administración lo mete al traspaso interno
      con el mismo folio, y no cuenta.
    - En ese caso no se sube ticket, porque TI siempre responde lo mismo: se pone SIN SALDO con nota.
22. ✅ **No contratado (estatus 9 a 14):** el disponible tiene que cubrir **completa** la parte que toca (el anticipo
    del 50% o la segunda mitad). Si no alcanza, SIN SALDO.
23. ✅ **Contratado (estatus 15):** se dispersa lo que haya, aunque sea poco, con tope en lo que falta de la comisión.
24. ✅ **Reubicación:** dinero real = Neodata − traspaso.
    - Si el CRM reparte más que el dinero real → **TICKET** para que se ajuste a pagar lo disponible.
    - Si no está contratado y el dinero real no cubre el anticipo → SIN SALDO.
25. ✅ **VENTAS (1ª venta):**
    - Comisión = costo total anterior × 8%.
    - Disponible real = Neodata − total pagado, incluido el 20% de empresa.
    - No hay regla de estatus.
    - Si el CRM reparte otra cosa → TICKET.
26. ✅ **Empresa 20%:** regla de Dirección General, con unos 6 meses de vigencia, que retiene el 20%. **Empresa
    bonos** es el 1% que solo completa el 8%.
27. ✅ **Tolerancia:** menos de $1 está bien; con $2 a $3 de diferencia se pregunta a la coordinadora.

## 6. Etiquetas y seguimiento

28. ✅ Cuando aplican varias etiquetas, este es el orden: PENDIENTE → MODIFICACIÓN/VENTAS → MENSUALIDAD → SIN SALDO →
    «aparece en 0» → REVISADO SIN DISPERSAR. La nota explica el porqué con montos, folios y nombres.
29. ✅ Las incidencias para Administración se mandan por correo los martes y jueves. Todas las incidencias van a la
    coordinadora los jueves.
30. 🔎 Los lotes se buscan por **ID de lote o por el nombre anterior**, porque hubo cambios de nomenclatura
    (Sierra San Luis → Hacienda San Luis).

## Reglas que siguen abiertas (❓)

- La leyenda «No tiene vivienda, sí hay referencia».
- De dónde sale la fecha de jurídico cuando el CRM no la trae.
- Qué significa «apartado casas» en Flex.
- Si el «panel sin comisión» es TICKET o lo corrige la coordinadora.

---

# B. Problemas de sistemas encontrados

Los conteos son de la corrida del 24-nov-2026, sobre 442 lotes.

## CRM

1. **Disponible inflado (25 lotes).**
   - En reubicaciones pone como disponible la comisión completa, aunque el dinero real sea menor.
   - En SACH-070 vuelve a ofrecer un folio que ya se había dispersado como 1ª venta.
   - Es el error más caro: si se sigue el botón, se paga dinero que no existe.
2. **Comisión no registrada en el panel (20 lotes).** El Reporte de ventas la marca «liquidada» aunque falten pagos.
3. **Gerente o subdirector desactualizado en el panel (unos 27 lotes).** Ejemplo: Fernando Álvarez sigue apareciendo
   en SLP-León después de cambiarse a CDMX-QRO.
4. **Esquema de reubicación mal capturado:**
   - 192 de 6,794 reubicaciones (2.8%), y **6.1% en 2026**, la tasa más alta de todos los años.
   - 150 de esas 192 favorecen al cliente: se cobró costo de operación donde tocaba excedente.
5. **Lotes sin sede:** no aparece el botón de dispersión.
6. **El panel que alimenta la pestaña CANCELADOS del simulador no carga.** Se queda «cargando» y luego marca error.
7. **Datos sucios:**
   - El estatus del panel viene desfasado.
   - `fechaEstatus2` viene vacío.
   - El origen del lote trae una coma al principio, que parece fusión.
   - El historial dice «resicisión».
8. **Fallas que reportó Bere (18-nov):**
   - La comisión Upgrade nunca se activa cuando se termina de pagar la venta original.
   - La fusión 285→56 no se refleja.
   - Hay comisiones de 2024 sin pagar.

## Neodata / Administración

9. **Cuenta nueva sin abrir, o pagos con el mismo folio del traspaso** («aparece en 0»). TI respondió en el ticket
   159231 que es un ajuste de nomenclatura y que se irá corrigiendo.
10. **El traspaso absorbe pagos (unos 17 lotes).** Lo que el cliente pagó entre la corrida y el ingreso a ventanilla
    queda dentro del traspaso. TI dice que no es error, pero el cliente creía que estaba pagando el Upgrade.
11. **Neodata en $0 por otra nomenclatura** (por ejemplo, el sufijo -C2), y los cambios de nombre de desarrollos
    rompen las búsquedas.
12. **Empresa bonos:** según TI se borraron pagos, y eso cambió la base de la comisión ($95,617 contra $98,824.85).
13. **El token del GPH caduca.** Era la alternativa a Neodata para los estados de cuenta. Desde el 24-nov el motor
    usa Neodata y deja el GPH de respaldo.

## Controles y hojas de cálculo (proceso)

14. **Control UPGRADE:**
    - No tiene la fecha de ingreso a ventanilla en todas las pestañas.
    - Busca por nombre de lote.
    - Se contradice entre pestañas (MAPH-150: MENOS SUPERFICIE contra EXCEDENTE).
15. **Simulador:**
    - Fórmulas con rangos fijos y referencias equivocadas.
    - Sus 7 hojas de datos se actualizan a mano una o dos veces por semana.
    - La leyenda «actualizado al…» no es confiable.
16. **El directorio** solo registra subdirectores desde mar-2025.
17. **Dependencia de una persona:** todo el proceso depende de Bere, que se quedó sola con unas 400 dispersiones y con
    modificaciones que se piden por chat.

## En resumen

Los problemas 1 a 4 son los que más pesan en dinero y en trabajo. Del 1 y el 2 sale casi todo el TICKET, y del 3 y
el 4 casi toda la MODIFICACIÓN CONTRALORÍA.
