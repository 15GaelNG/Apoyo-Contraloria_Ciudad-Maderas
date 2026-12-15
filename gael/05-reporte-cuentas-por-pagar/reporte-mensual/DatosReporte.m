let
    // 1. Carpeta: la de CONFIGURACION!C12 (la que escribió el usuario en C10 o, si está vacía, su carpeta Descargas).
    Carpeta = try Text.Trim(Text.From(Excel.CurrentWorkbook(){[Name="CarpetaDatos"]}[Content]{0}[Column1] ?? "")) otherwise "",
    Carpetas = if Carpeta = "" or Text.StartsWith(Carpeta, "(")
        then error Error.Record("Falta la carpeta", "No sé cuál es tu carpeta de Descargas. Escríbela en la hoja CONFIGURACION, celda C10 (por ejemplo C:\Users\tu_usuario\Downloads) y vuelve a dar Actualizar todo.")
        else {Carpeta},
    Vacia = #table(type table [Content = binary, Name = text, #"Date modified" = datetime, #"Folder Path" = text], {}),
    Encontrados = Table.Combine(List.Transform(Carpetas, (c) =>
        try Table.SelectColumns(
                Table.SelectRows(Folder.Contents(c), each Text.StartsWith(Text.Upper([Name]), "DATOS_REPORTE_CPP") and Text.EndsWith(Text.Lower([Name]), ".csv")),
                {"Content", "Name", "Date modified", "Folder Path"})
        otherwise Vacia)),
    Ordenados = Table.Sort(Encontrados, {{"Date modified", Order.Descending}}),
    Archivo = if Table.RowCount(Ordenados) = 0
        then error Error.Record("Sin archivo de datos",
            "No encontré ningún archivo DATOS_REPORTE_CPP_….csv en " & Carpeta &
            ". Descárgalo desde el Drive: Cuentas por pagar → 5. Datos para el reporte mensual.")
        else Ordenados{0},

    // 2. Leer el CSV
    Csv = Csv.Document(Archivo[Content], [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    ConEncabezados = Table.PromoteHeaders(Csv, [PromoteAllScalars = true]),
    Limpio = Table.TransformColumns(ConEncabezados, {}, each if _ is text then Text.Trim(_) else _),
    Numeros = Table.TransformColumnTypes(Limpio, {{"CANTIDAD", type number}, {"AÑO", Int64.Type}}, "en-US"),
    AFecha = (t) => try #date(Number.From(Text.Split(t, "-"){2}), Number.From(Text.Split(t, "-"){1}), Number.From(Text.Split(t, "-"){0})) otherwise null,
    Fechas = Table.TransformColumns(Numeros, {
        {"FECHA DE SOLICITUD", AFecha, type nullable date}, {"FECHA DE PAGO", AFecha, type nullable date},
        {"FECHA DE DISPERSION", AFecha, type nullable date}}),

    // 3. Rubro del reporte (cada tarjeta del tablero es un rubro)
    Catalogo = try Table.Buffer(Excel.CurrentWorkbook(){[Name="tblRubros"]}[Content]) otherwise #table({"CONCEPTO / REGIMEN", "RUBRO"}, {}),
    Normalizar = (t) => Text.Upper(Text.Combine(List.Select(Text.Split(Text.Trim(Text.From(t ?? "")), " "), each _ <> ""), " ")),
    SinAcentos = (t) => List.Accumulate({{"Á","A"},{"É","E"},{"Í","I"},{"Ó","O"},{"Ú","U"}}, Normalizar(t), (s, p) => Text.Replace(s, p{0}, p{1})),
    CatalogoLimpio = Table.Distinct(
        Table.SelectRows(
            Table.TransformColumns(Table.SelectColumns(Catalogo, {"CONCEPTO / REGIMEN", "RUBRO"}), {{"CONCEPTO / REGIMEN", SinAcentos}, {"RUBRO", Normalizar}}),
            each [#"CONCEPTO / REGIMEN"] <> "" and [RUBRO] <> ""),
        {"CONCEPTO / REGIMEN"}),
    Mapa = Record.FromList(CatalogoLimpio[RUBRO], CatalogoLimpio[#"CONCEPTO / REGIMEN"]),
    Rubro = (r) =>
        let
            concepto = SinAcentos(r[#"CONCEPTO / REGIMEN"]),
            proveedor = Normalizar(r[PROVEEDOR]),
            moneda = Normalizar(r[MONEDA]),
            forma = Normalizar(r[#"FORMA DE PAGO"]),
            delCatalogo = Record.FieldOrDefault(Mapa, concepto, null)
        in
            if delCatalogo <> null and delCatalogo <> "" then delCatalogo
            else if Text.Contains(proveedor, "SINDICATO") then "SINDICATO"
            else if moneda = "USD" or concepto = "PAGO EN DOLARES" then "FACTURA EXTRANJERO"
            else if Text.StartsWith(concepto, "REMANENTE") then "REMANENTE"
            else if Text.StartsWith(concepto, "FACTURA") then "FACTURA"
            else if Text.Contains(concepto, "RIGEL") then "RECURSOS ARQ RIGEL"
            else if concepto = "BONO DE RECOMPENSA" or Text.Contains(concepto, "EFECTIVO") or forma = "EFEC" then "EFECTIVO"
            else if Text.StartsWith(concepto, "PENSION") then "TRANSFERENCIAS"
            else "POR CLASIFICAR",
    ConRubro = Table.AddColumn(Fechas, "RUBRO REPORTE", each Rubro(_), type text),
    ConArchivo = Table.AddColumn(ConRubro, "ARCHIVO DE DATOS", each Archivo[Name] & " (" & DateTime.ToText(Archivo[#"Date modified"], "dd-MM-yyyy HH:mm") & ")", type text)
in
    ConArchivo
