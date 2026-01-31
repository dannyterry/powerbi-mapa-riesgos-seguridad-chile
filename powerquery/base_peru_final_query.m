let
    

    // 1) Conexión a tu sitio personal (OneDrive/SharePoint)
    Site = SharePoint.Contents(
        "https://cibertecedu-my.sharepoint.com/personal/i201320499_cibertec_edu_pe",
        [ApiVersion = 15]
    ),

    // 2) Detectar la biblioteca de documentos sin depender del 'Kind'
    DocsCandidates = List.RemoveNulls({
        try Site{[Name = "Documents"]}[Content] otherwise null,
        try Site{[Name = "Documentos"]}[Content] otherwise null,
        try Site{[Name = "Shared Documents"]}[Content] otherwise null,
        try Site{[Name = "Documenti"]}[Content] otherwise null
    }),
    Docs = if List.Count(DocsCandidates) > 0
           then DocsCandidates{0}
           else error "No se encontró la biblioteca de documentos. Abre el paso 'Site' y dime qué nombres de bibliotecas ves en la columna 'Name' (por ej., 'Documents', 'Documentos', 'Shared Documents').",

    // 3) Entrar a la carpeta 'datafreelance' (por nombre)
    CarpetaRows = Table.SelectRows(Docs, each Text.Lower([Name]) = "datafreelance"),
    Carpeta = if Table.RowCount(CarpetaRows) > 0
              then CarpetaRows{0}[Content]
              else error "No se encontró la carpeta 'datafreelance' en la biblioteca. En el paso 'Docs' verifica la columna 'Name' y dime exactamente cómo aparece.",

    // 4) Solo archivos .xlsx y tomar el más reciente
    Exceles = Table.SelectRows(Carpeta, each Text.EndsWith(Text.Lower([Name]), ".xlsx")),
    Ultimo  = Table.Sort(Exceles, {{"Date modified", Order.Descending}}){0},

    // 5) Abrir el Excel y tomar la primera hoja visible
    Libro = Excel.Workbook(Ultimo[Content], null, true),
    Hoja  = Libro{[Kind = "Sheet", Hidden = false]}[Data],

    // 6) Origen para tus transformaciones
    Origen = Hoja,
    #"Encabezados promovidos1" = Table.PromoteHeaders(Origen, [PromoteAllScalars=true]),

    #"Filas filtradas4" = Table.SelectRows(#"Encabezados promovidos1", each true),
    #"Encabezados promovidos" = Table.PromoteHeaders(#"Filas filtradas4", [PromoteAllScalars=true]),
    #"Valor reemplazado" = Table.ReplaceValue(#"Encabezados promovidos","´","",Replacer.ReplaceText,{"south -latitud2"}),
    #"Valor reemplazado1" = Table.ReplaceValue(#"Valor reemplazado","´","",Replacer.ReplaceText,{"west-longitud2"}),
    #"Valor reemplazado2" = Table.ReplaceValue(#"Valor reemplazado1","´","",Replacer.ReplaceText,{"south -latitud3"}),
    #"Valor reemplazado3" = Table.ReplaceValue(#"Valor reemplazado2","´","",Replacer.ReplaceText,{"west-longitud3", "south -latitud4", "west-longitud4", "south -latitud5", "west-longitud5"}),
    #"Valor reemplazado4" = Table.ReplaceValue(#"Valor reemplazado3","´,","",Replacer.ReplaceValue,{"west-longitud1"}),
    #"Valor reemplazado5" = Table.ReplaceValue(#"Valor reemplazado4","´, ","",Replacer.ReplaceValue,{"west-longitud1"}),
    #"Columna de anulación de dinamización" = Table.UnpivotOtherColumns(#"Valor reemplazado5", {"Comuna", "Sector", "Vecindario", "Lunes a Jueves", "Viernes", "Sábados", "Domingos", "Mañana", "Mediodía", "Tarde", "Noche", "Madrugada", "Tipo de Lugar", "Mala iluminación ", "Lugares solitarios ", "Sitio eriazo", "Presencia de basura o escombros", "Puntos ciegos", "Poca presencia de seguridad municipal o policial", "south -latitud1", "west-longitud1", "south -latitud2", "west-longitud2", "south -latitud3", "west-longitud3", "south -latitud4", "west-longitud4", "south -latitud5", "west-longitud5", "Id"}, "Atributo", "Valor"),
    #"Columnas con nombre cambiado" = Table.RenameColumns(#"Columna de anulación de dinamización",{{"Atributo", "Situacion"}}),
    #"Columna de anulación de dinamización1" = Table.UnpivotOtherColumns(#"Columnas con nombre cambiado", {"Comuna", "Sector", "Vecindario", "Mañana", "Mediodía", "Tarde", "Noche", "Madrugada", "Tipo de Lugar", "Mala iluminación ", "Lugares solitarios ", "Sitio eriazo", "Presencia de basura o escombros", "Puntos ciegos", "Poca presencia de seguridad municipal o policial", "south -latitud1", "west-longitud1", "south -latitud2", "west-longitud2", "south -latitud3", "west-longitud3", "south -latitud4", "west-longitud4", "south -latitud5", "west-longitud5", "Id", "Situacion", "Valor"}, "Atributo", "Valor.1"),
    #"Columnas con nombre cambiado1" = Table.RenameColumns(#"Columna de anulación de dinamización1",{{"Atributo", "Dias"}}),
    #"Columna de anulación de dinamización2" = Table.UnpivotOtherColumns(#"Columnas con nombre cambiado1", {"Comuna", "Sector", "Vecindario", "Tipo de Lugar", "Mala iluminación ", "Lugares solitarios ", "Sitio eriazo", "Presencia de basura o escombros", "Puntos ciegos", "Poca presencia de seguridad municipal o policial", "south -latitud1", "west-longitud1", "south -latitud2", "west-longitud2", "south -latitud3", "west-longitud3", "south -latitud4", "west-longitud4", "south -latitud5", "west-longitud5", "Id", "Situacion", "Valor", "Dias", "Valor.1"}, "Atributo", "Valor.2"),
    #"Columnas con nombre cambiado5" = Table.RenameColumns(#"Columna de anulación de dinamización2",{{"Atributo", "Horario"}}),
    #"Filas filtradas1" = Table.SelectRows(#"Columnas con nombre cambiado5", each true),
    #"Columna de anulación de dinamización3" = Table.UnpivotOtherColumns(#"Filas filtradas1", {"Comuna", "Sector", "Vecindario", "Tipo de Lugar", "south -latitud1", "west-longitud1", "south -latitud2", "west-longitud2", "south -latitud3", "west-longitud3", "south -latitud4", "west-longitud4", "south -latitud5", "west-longitud5", "Id", "Situacion", "Valor", "Dias", "Valor.1", "Horario", "Valor.2"}, "Atributo", "Valor.3"),
    #"Columnas con nombre cambiado3" = Table.RenameColumns(#"Columna de anulación de dinamización3",{{"Atributo", "Factores de Riesgo"}}),
    #"Filas filtradas2" = Table.SelectRows(#"Columnas con nombre cambiado3", each ([Valor.3] = "Sí") and ([Valor.2] = "Sí") and ([Valor] = "Sí")),
    #"Columnas quitadas" = Table.RemoveColumns(#"Filas filtradas2",{"south -latitud1", "west-longitud1", "south -latitud2", "west-longitud2", "south -latitud3", "west-longitud3", "south -latitud4", "west-longitud4", "south -latitud5", "west-longitud5", "Valor", "Valor.1", "Valor.2", "Valor.3"}),
    #"Consultas combinadas" = Table.NestedJoin(#"Columnas quitadas", {"Id"}, coordenadas, {"Id"}, "coordenadas", JoinKind.LeftOuter),
    #"Se expandió coordenadas" = Table.ExpandTableColumn(#"Consultas combinadas", "coordenadas", {"Latitud", "Longitud"}, {"Latitud", "Longitud"}),
    #"Errores quitados" = Table.RemoveRowsWithErrors(#"Se expandió coordenadas", {"Latitud", "Longitud"}),
    #"Errores quitados1" = Table.RemoveRowsWithErrors(#"Errores quitados", {"Latitud", "Longitud"}),
    #"Filas filtradas3" = Table.SelectRows(#"Errores quitados1", each ([Latitud] <> null) and ([Longitud] <> null)),
    #"Duplicados quitados" = Table.Distinct(#"Filas filtradas3"),
    #"Errores quitados2" = Table.RemoveRowsWithErrors(#"Duplicados quitados", {"Comuna", "Latitud", "Longitud"}),
    #"Personalizada agregada" = Table.AddColumn(#"Errores quitados2", "Vecindario_fix", each if [Vecindario] = null then [Sector] else [Vecindario]),
    #"Columnas quitadas1" = Table.RemoveColumns(#"Personalizada agregada",{"Vecindario"}),
    #"Columnas con nombre cambiado4" = Table.RenameColumns(#"Columnas quitadas1",{{"Vecindario_fix", "Vecindario"}}),
    #"Columnas reordenadas" = Table.ReorderColumns(#"Columnas con nombre cambiado4",{"Comuna", "Sector", "Vecindario", "Tipo de Lugar", "Id", "Situacion", "Dias", "Horario", "Factores de Riesgo", "Latitud", "Longitud"})
in
    #"Columnas reordenadas"