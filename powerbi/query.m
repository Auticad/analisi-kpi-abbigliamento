# Query 1 · rinominala fnCaricaNegozio

(contenuto as binary) as table =>
let
    Mesi = {"Gennaio","Febbraio","Marzo","Aprile","Maggio","Giugno","Luglio","Agosto","Settembre","Ottobre","Novembre","Dicembre"},
    Cartella = Excel.Workbook(contenuto, false, true),
    Fogli = Table.SelectRows(Cartella, each [Kind] = "Sheet" and [Item] <> "INFO"),
    NomeFoglio = Fogli{0}[Item],
    Grezza = Fogli{0}[Data],
    SenzaTitolo = Table.Skip(Grezza, 1),
    ConIntestazioni = Table.PromoteHeaders(SenzaTitolo, [PromoteAllScalars = true]),
    SoloMesi = Table.SelectRows(ConIntestazioni, each List.Contains(Mesi, [Mese])),
    Scelte = Table.SelectColumns(SoloMesi, {"Mese","Fatturato (EUR)","Fatturato PY (EUR)","N. Scontrini","N. Ingressi","UPT","Sconto %","Margine Lordo %","Stock Fine Periodo","Ore Lavorate","Resi %","Note Anomalie"}),
    Rinominate = Table.RenameColumns(Scelte, {{"Fatturato (EUR)","Fatturato"},{"Fatturato PY (EUR)","Fatturato_PY"},{"N. Scontrini","Scontrini"},{"N. Ingressi","Ingressi"},{"Sconto %","Sconto_pct"},{"Margine Lordo %","Margine_pct"},{"Stock Fine Periodo","Stock"},{"Ore Lavorate","Ore"},{"Resi %","Resi_pct"},{"Note Anomalie","Note"}}),
    Tipi = Table.TransformColumnTypes(Rinominate, {{"Mese", type text},{"Fatturato", type number},{"Fatturato_PY", type number},{"Scontrini", Int64.Type},{"Ingressi", Int64.Type},{"UPT", type number},{"Sconto_pct", type number},{"Margine_pct", type number},{"Stock", type number},{"Ore", type number},{"Resi_pct", type number},{"Note", type text}}),
    ConNegozio = Table.AddColumn(Tipi, "Negozio", each Text.Middle(NomeFoglio, 8, 1), type text),
    ConNome = Table.AddColumn(ConNegozio, "Nome_negozio", each Text.AfterDelimiter(NomeFoglio, " - "), type text),
    ConMeseNum = Table.AddColumn(ConNome, "Mese_num", each List.PositionOf(Mesi, [Mese]) + 1, Int64.Type)
in
    ConMeseNum

# Query 2 · rinominala KPI_Tutti (carica nel modello)

let
    Origine = Folder.Files(pCartella),
    SoloNegozi = Table.SelectRows(Origine, each Text.StartsWith([Name], "Negozio_") and Text.EndsWith([Name], ".xlsx")),
    Caricati = Table.AddColumn(SoloNegozi, "Dati", each fnCaricaNegozio([Content])),
    Unite = Table.Combine(Caricati[Dati]),
    Ordinate = Table.Sort(Unite, {{"Negozio", Order.Ascending}, {"Mese_num", Order.Ascending}})
in
    Ordinate

# Query 3 · rinominala Dim_Negozio (carica nel modello)

let
    Origine = Table.SelectColumns(KPI_Tutti, {"Negozio","Nome_negozio"}),
    Univoci = Table.Distinct(Origine),
    ConColore = Table.AddColumn(Univoci, "Colore", each if [Negozio] = "A" then "#257DE0" else if [Negozio] = "B" then "#F47230" else "#00B894", type text)
in
    ConColore