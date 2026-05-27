using System.Data;
using Helper.Converters;
using IDatabase;
using Npgsql;
using SisterBot.CRUD.Models;
using SisterBot.CRUD.Repository.Abstract;
using SisterBot.CRUD.Repository.Interfaces;
using Syncfusion.XlsIO;

namespace CiroServices;

public class Worker(ILogger<Worker> logger, ISISTERBOTRepository repository, IInstance ciroDbInstance)
    : BackgroundService
{
    // private readonly ILogger<Worker> _logger;

    //public Worker(ILogger<Worker> logger, ISISTERBOTRepository repository)
    //{
    //    _logger = logger;
    //}

    #region Protected Methods

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        logger.LogInformation("CiroService avvio alle: {time}", DateTimeOffset.Now);

        while (!stoppingToken.IsCancellationRequested)
        {
            if (!logger.IsEnabled(LogLevel.Information)) continue;

            await Task.Delay(5000, stoppingToken);

            logger.LogInformation("Worker running at: {time}", DateTimeOffset.Now);

            var resPrimaRicerca = await repository.Commands.GetDataAsync<decimal>(SqlResource.getPrimaRicercaDaFare);

            if (resPrimaRicerca == 0) continue;

            var readItem = await repository.RICHIESTE.GetItemAsync(resPrimaRicerca);

            if (readItem?.Item == null) continue;

            //await UpdateStato(readItem, StatoRichiesta.InCorso);
            await UpdateRichiesta(readItem, true, StatoRichiesta.InCorso, DateTime.Now);

            if (readItem.Item.ID_SERVIZIO == 10)
                _ = ExecuteSearchAsync(readItem);
            else if (readItem.Item.ID_SERVIZIO == 11)
                _ = ExecuteCiroDeathsSearchAsync(readItem);
            else if (readItem.Item.ID_SERVIZIO == 15)
                _ = ExecuteCiroContiCorrentiSearchAsync(readItem);
            else if (readItem.Item.ID_SERVIZIO == 16)
                _ = ExecuteCiroCaricheSearchAsync(readItem);
            else if (readItem.Item.ID_SERVIZIO == 17)
                _ = ExecuteCiroLavoriSearchAsync(readItem);
            else if (readItem.Item.ID_SERVIZIO == 18)
                _ = ExecuteCiroPensioniSearchAsync(readItem);
        }
    }

    #endregion Protected Methods

    #region Private Enums

    private enum StatoRichiesta : byte
    {
        DaFare = 0,
        InCorso = 1,
        Fatto = 2,
        Errore = 3
    }

    #endregion Private Enums

    #region Private Fields

    private IStyle _stileCelle = null!;

    private IStyle _stileIntestazione = null!;

    #endregion Private Fields

    #region Private Methods

    private static string NumToCol(int num)
    {
        var column = string.Empty;

        while (num > 0)
        {
            var mod = (num - 1) % 26;
            column = (char)(65 + mod) + column;
            num = (num - mod) / 26;
        }

        return column;
    }

    private void CreaFoglioTelefonici(IWorkbook workbook, int numColonne)
    {
        var worksheet = workbook.Worksheets.Create("Recapiti telefonici");

        worksheet.Range["A1"].Text = "CODICE FISCALE";
        for (var i = 2; i <= (numColonne * 2) + 2; i = i + 2)
        {
            var nomeColonnaT = NumToCol(i);
            var nomeColonnaN = NumToCol(i + 1);
            worksheet.Range[$"{nomeColonnaT}1"].Text = "TELEFONO";
            worksheet.Range[$"{nomeColonnaN}1"].Text = "NOTE";
        }

        //  worksheet.Range[$"A1:{nomeColonna}1"].CellStyle = _stileIntestazione;
    }


    private void CreaFoglioPensioni(IWorkbook workbook)
    {
        var worksheet = workbook.Worksheets.Create("Cariche");
        List<String> nomiColonne = new List<string>()
        {
            "CODICE FISCALE",
            "IMPORTO MENSILE NETTO",
            "IMPORTO MENSILE LORDO",
            "DATA DECORRENZA",
            "TIPOLOGIA",
            "RAGIONE SOCIALE ENTE",
            "PARTITA IVA ENTE",
            "CODICE FISCALE ENTE",
            "INDIRIZZO ENTE TOPONIMO",
            "INDIRIZZO ENTE VIA",
            "INDIRIZZO ENTE CIVICO",
            "INDIRIZZO ENTE PRESSO",
            "INDIRIZZO ENTE COMUNE",
            "INDIRIZZO ENTE CAP",
            "INDIRIZZO ENTE PROVINCIA",
            "INDIRIZZO ENTE STATO",
            "INDIRIZZO OPERATIVA TOPONIMO",
            "INDIRIZZO OPERATIVA VIA",
            "INDIRIZZO OPERATIVA CIVICO",
            "INDIRIZZO OPERATIVA PRESSO",
            "INDIRIZZO OPERATIVA COMUNE",
            "INDIRIZZO OPERATIVA CAP",
            "INDIRIZZO OPERATIVA PROVINCIA",
            "INDIRIZZO OPERATIVA STATO",
            "ULTIMA DATA",
            "PENSIONATO",
            "REDDITO ANNUALE",
            "NOTE"
        };

        for (var i = 0; i < nomiColonne.Count; i++)
        {
            var nomeColonna = NumToCol(i + 1);
            worksheet.Range[$"{nomeColonna}1"].Text = nomiColonne[i];
        }
    }

    private void CreaFoglioLavori(IWorkbook workbook)
    {
        var worksheet = workbook.Worksheets.Create("Cariche");
        List<String> nomiColonne = new List<string>()
        {
            "CODICE FISCALE",
            "IMPORTO MENSILE NETTO",
            "IMPORTO MENSILE LORDO",
            "ULTIMA DATA NOTA",
            "DATA INIZIO",
            "TIPOLOGIA",
            "RAGIONE SOCIALE DATORE",
            "CODICE FISCALE DATORE",
            "PARTITA IVA DATORE",
            "INDIRIZZO LEGALE TOPONIMO",
            "INDIRIZZO LEGALE VIA",
            "INDIRIZZO LEGALE CIVICO",
            "INDIRIZZO LEGALE PRESSO",
            "INDIRIZZO LEGALE COMUNE",
            "INDIRIZZO LEGALE CAP",
            "INDIRIZZO LEGALE PROVINCIA",
            "INDIRIZZO LEGALE STATO",
            "TELEFONO SEDE LEGALE",
            "TELEFONO2 SEDE LEGALE",
            "FAX SEDE LEGALE",
            "INDIRIZZO OPERATIVA TOPONIMO",
            "INDIRIZZO OPERATIVA VIA",
            "INDIRIZZO OPERATIVA CIVICO",
            "INDIRIZZO OPERATIVA PRESSO",
            "INDIRIZZO OPERATIVA COMUNE",
            "INDIRIZZO OPERATIVA CAP",
            "INDIRIZZO OPERATIVA PROVINCIA",
            "INDIRIZZO OPERATIVA STATO",
            "TELEFONO SEDE OPERATIVA",
            "FAX SEDE OPERATIVA",
            "DIPENDENTE",
            "TIPOLOGIA CONTRATTO",
            "DATA SCADENZA CONTRATTO",
            "REDDITO ANNUALE",
            "DISOCCUPATO",
            "PROFESSIONISTA",
            "MANSIONE",
            "NOTE"
        };

        for (var i = 0; i < nomiColonne.Count; i++)
        {
            var nomeColonna = NumToCol(i + 1);
            worksheet.Range[$"{nomeColonna}1"].Text = nomiColonne[i];
        }
    }

    private void CreaFoglioCariche(IWorkbook workbook)
    {
        var worksheet = workbook.Worksheets.Create("Cariche");
        List<String> nomiColonne = new List<string>()
        {
            "CODICE FISCALE",
            "PARTITA IVA SOCIETA'",
            "RAGIONE SOCIALE",
            "STATO CARICHE",
            "SOCIO",
            "NATURA GIURIDICA",
            "DATA INIZIO ATTIVITA' SOCI",
            "STATO SOCIETA'",
            "INDIRIZZO SOCIETA'",
            "CODICE CARICA",
            "DATA NOMINA",
            "CESSATA",
            "NOTE"
        };

        for (var i = 0; i < nomiColonne.Count; i++)
        {
            var nomeColonna = NumToCol(i + 1);
            worksheet.Range[$"{nomeColonna}1"].Text = nomiColonne[i];
        }
    }
    private void CreaFoglioContiCorrenti(IWorkbook workbook)
    {
        var worksheet = workbook.Worksheets.Create("ContiCorrenti");
        List<String> nomiColonne = new List<string>()
        {
            "CODICE FISCALE",
            "RAGIONE SOCIALE BANCA",
            "PARTITA IVA BANCA",
            "TOPONIMO",
            "VIA",
            "CIVICO",
            "PRESSO",
            "COMUNE",
            "CAP",
            "PROVINCIA",
            "STATO",
            "ABI",
            "CAB",
            "ATTIVO",
            "PROTESTI",
            "NOTE"
        };

        for (var i = 0; i < nomiColonne.Count; i++)
        {
            var nomeColonna = NumToCol(i + 1);
            worksheet.Range[$"{nomeColonna}1"].Text = nomiColonne[i];
        }
    }
    
    private void CreaFoglioDecessi(IWorkbook workbook)
    {
        var worksheet = workbook.Worksheets.Create("Decessi");
        List<String> nomiColonne = new List<string>()
        {
            "CODICE FISCALE",
            "DECESSO CONFERMATO",
            "DATA DECESSO",
            "TOPONIMO",
            "VIA",
            "CIVICO",
            "PRESSO",
            "COMUNE DECESSO",
            "CAP DECESSO",
            "PROVINCIA DECESSO",
            "STATO DECESSO",
            "DATA VERIFICA DECESSO",
        };

        for (var i = 0; i < nomiColonne.Count; i++)
        {
            var nomeColonna = NumToCol(i + 1);
            worksheet.Range[$"{nomeColonna}1"].Text = nomiColonne[i];
        }
    }


    private async Task ExecuteCiroDeathsSearchAsync(ReadItemResult<RICHIESTE> readItem)
    {
        if (readItem.Item == null) return;

        logger.LogInformation("Inizio Ricerca per Id_Richiesta: {idRichiesta} alle {data}",
            readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);

        var param = new List<SerializedDbParameter>
        {
            new("@ID_RICHIESTA", SerializedDbParameter.SldDbType.Decimal) { Value = readItem.Item.ID_RICHIESTA }
        };

        var readRichieste = await repository.DATI_RICHIESTE.GetAsync("ID_RICHIESTA = @ID_RICHIESTA", param);

        if (readRichieste?.Items == null)
        {
            await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
            return;
        }

        NpgsqlConnection tmpConn = new NpgsqlConnection(Common.ConnectionDataToCiro.ConnectionString);
        await tmpConn.OpenAsync();

        try
        {
            string dropTable = "DROP TABLE IF EXISTS temp_codici";
            await using (var cmd = new NpgsqlCommand(dropTable, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            string createTempTableSql = "CREATE TABLE temp_codici (codice_fiscale TEXT)";
            await using (var cmd = new NpgsqlCommand(createTempTableSql, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            using (var writer = tmpConn.BeginTextImport("COPY temp_codici (codice_fiscale) FROM STDIN"))
            {
                foreach (var row in readRichieste.Items)
                {
                    await writer.WriteLineAsync(row.CF_PIVA);

                    await repository.DATI_RICHIESTE.UpsertAsync(new DATI_RICHIESTE
                    {
                        ID_DATI_RICHIESTE = row.ID_DATI_RICHIESTE,
                        ID_RICHIESTA = row.ID_RICHIESTA,
                        CF_PIVA = row.CF_PIVA,
                        STATO = (byte)StatoRichiesta.Fatto,
                        VERIFICATO = true,
                        CF_PIVA_VERIFICATA = row.CF_PIVA_VERIFICATA,
                        INIZIO = DateTime.Now,
                        FINE = DateTime.Now
                    });
                }
            }

            var strQuery = SqlResource.getDecessiCiro;
            Exception? err = null;

            var dt = ciroDbInstance.Methods.DataTable(strQuery, null, ref err);

            if (dt == null)
            {
                await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
                return;
            }

            using ExcelEngine excelEngine = new();
            var workbook = excelEngine.Excel.Workbooks.Create(0);
            workbook.Version = ExcelVersion.Xlsx;

            CreaFoglioDecessi(workbook);

            var wsDecessi = workbook.Worksheets[0];

            int nRiga = 1;
            int nColonna = 1;
            foreach (DataRow row in dt.Rows)
            {
                nColonna = 1;

                wsDecessi.Range[++nRiga, nColonna++].Text = row.GetValue<string>("codice_fiscale");

                wsDecessi.Range[nRiga, nColonna++].Text = row.GetValue<string>("decesso__conferma_decesso");

                DateTime dateTime = row.GetValue<DateTime>("decesso__date");
                wsDecessi.Range[nRiga, nColonna++].Text = dateTime.ToString("dd-MM-yyyy");

                wsDecessi.Range[nRiga, nColonna++].Text = row.GetValue<string>("decesso__indirizzo_toponimo");

                wsDecessi.Range[nRiga, nColonna++].Text = row.GetValue<string>("decesso__indirizzo_via");

                wsDecessi.Range[nRiga, nColonna++].Text = row.GetValue<string>("decesso__indirizzo_civico");

                wsDecessi.Range[nRiga, nColonna++].Text = row.GetValue<string>("decesso__indirizzo_presso");

                wsDecessi.Range[nRiga, nColonna++].Text = row.GetValue<string>("decesso__indirizzo_comune");

                wsDecessi.Range[nRiga, nColonna++].Text = row.GetValue<string>("decesso__indirizzo_cap");

                wsDecessi.Range[nRiga, nColonna++].Text = row.GetValue<string>("decesso__indirizzo_provincia");

                wsDecessi.Range[nRiga, nColonna++].Text = row.GetValue<string>("decesso__indirizzo_stato");

                dateTime = row.GetValue<DateTime>("decesso__collected_at");
                wsDecessi.Range[nRiga, nColonna++].Text = dateTime.ToString("dd-MM-yyyy");
            }

            wsDecessi.UsedRange.AutofitColumns();

            var ms = new MemoryStream();
            workbook.SaveAs(ms);

            await repository.FILE.UpsertAsync(new FILE
            {
                ID_RICHIESTE = readItem.Item.ID_RICHIESTA,
                NOME_FILE = "decessi_ciro_" + readItem.Item.ID_RICHIESTA + ".xlsx",
                FILE_STREAM = ms.ConvertStreamToByteArray()
            });

            await UpdateRichiesta(readItem, false, StatoRichiesta.Fatto, null, DateTime.Now);

            logger.LogInformation("Fine Ricerca per Id_Richiesta: {idRichiesta} alle {data}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);
        }
        catch (Exception ex)
        {
            string errorMessage = ex.Message;
            logger.LogError("Errore durante la ricerca per Id_Richiesta: {idRichiesta} alle {data}: {errorMessage}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now, errorMessage);
        }
    }

    private async Task ExecuteCiroContiCorrentiSearchAsync(ReadItemResult<RICHIESTE> readItem)
    {
        if (readItem.Item == null) 
            return;

        logger.LogInformation("Inizio Ricerca conti correnti per Id_Richiesta: {idRichiesta} alle {data}",
            readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);

        var param = new List<SerializedDbParameter>
        {
            new("@ID_RICHIESTA", SerializedDbParameter.SldDbType.Decimal) { Value = readItem.Item.ID_RICHIESTA }
        };

        var readRichieste = await repository.DATI_RICHIESTE.GetAsync("ID_RICHIESTA = @ID_RICHIESTA", param);

        if (readRichieste?.Items == null)
        {
            await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
            return;
        }

        NpgsqlConnection tmpConn = new NpgsqlConnection(Common.ConnectionDataToCiro.ConnectionString);
        await tmpConn.OpenAsync();

        try
        {
            string dropTable = "DROP TABLE IF EXISTS temp_codici_cc";
            await using (var cmd = new NpgsqlCommand(dropTable, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            string createTempTableSql = "CREATE TABLE temp_codici_cc (codice_fiscale TEXT)";
            await using (var cmd = new NpgsqlCommand(createTempTableSql, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            using (var writer = tmpConn.BeginTextImport("COPY temp_codici_cc (codice_fiscale) FROM STDIN"))
            {
                foreach (var row in readRichieste.Items)
                {
                    await writer.WriteLineAsync(row.CF_PIVA);

                    await repository.DATI_RICHIESTE.UpsertAsync(new DATI_RICHIESTE
                    {
                        ID_DATI_RICHIESTE = row.ID_DATI_RICHIESTE,
                        ID_RICHIESTA = row.ID_RICHIESTA,
                        CF_PIVA = row.CF_PIVA,
                        STATO = (byte)StatoRichiesta.Fatto,
                        VERIFICATO = true,
                        CF_PIVA_VERIFICATA = row.CF_PIVA_VERIFICATA,
                        INIZIO = DateTime.Now,
                        FINE = DateTime.Now
                    });
                }
            }

            var strQuery = """
                select distinct on (is2.codice_fiscale) is2.codice_fiscale, concat(is2.cognome, ' ', is2.nome), 
                cc.*
                from investigated_subjects is2 
                inner join temp_codici_cc tc on tc.codice_fiscale = is2.codice_fiscale
                inner join entrust_assignments ea on ea.investigated_subject_id = is2.id
                inner join conti_correnti cc on cc.investigation_record_id = ea.investigation_record_id
                """;

            Exception? err = null;

            var dt = ciroDbInstance.Methods.DataTable(strQuery, null, ref err);

            if (dt == null)
            {
                await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
                return;
            }

            using ExcelEngine excelEngine = new();
            var workbook = excelEngine.Excel.Workbooks.Create(0);
            workbook.Version = ExcelVersion.Xlsx;

            CreaFoglioContiCorrenti(workbook);

            var wsCC = workbook.Worksheets[0];

            int nRiga = 1;
            int nColonna = 1;
            foreach (DataRow row in dt.Rows)
            {
                nColonna = 1;

                wsCC.Range[++nRiga, nColonna++].Text = row.GetValue<string>("codice_fiscale");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("ragione_sociale_banca");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("partita_iva_banca");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_toponimo");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_via");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_civico");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_presso");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_comune");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_cap");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_provincia");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_stato");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("abi");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("cab");

                bool? bVal = row.GetValue<bool>("attivo");

                wsCC.Range[nRiga, nColonna++].Text = bVal != null && bVal == true ? "Sì" : "No";

                bVal = row.GetValue<bool>("protesti");

                wsCC.Range[nRiga, nColonna++].Text = bVal != null && bVal == true ? "Sì" : "No";

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("note");
            }

            wsCC.UsedRange.AutofitColumns();

            var ms = new MemoryStream();
            workbook.SaveAs(ms);

            await repository.FILE.UpsertAsync(new FILE
            {
                ID_RICHIESTE = readItem.Item.ID_RICHIESTA,
                NOME_FILE = "ContiCorrenti_ciro_" + readItem.Item.ID_RICHIESTA + ".xlsx",
                FILE_STREAM = ms.ConvertStreamToByteArray()
            });

            await UpdateRichiesta(readItem, false, StatoRichiesta.Fatto, null, DateTime.Now);

            logger.LogInformation("Fine Ricerca per Id_Richiesta: {idRichiesta} alle {data}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);
        }
        catch (Exception ex)
        {
            string errorMessage = ex.Message;
            logger.LogError("Errore durante la ricerca per Id_Richiesta: {idRichiesta} alle {data}: {errorMessage}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now, errorMessage);
        }
    }

    private async Task ExecuteCiroPensioniSearchAsync(ReadItemResult<RICHIESTE> readItem)
    {
        if (readItem.Item == null)
            return;

        logger.LogInformation("Inizio Ricerca Pensioni per Id_Richiesta: {idRichiesta} alle {data}",
            readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);

        var param = new List<SerializedDbParameter>
        {
            new("@ID_RICHIESTA", SerializedDbParameter.SldDbType.Decimal) { Value = readItem.Item.ID_RICHIESTA }
        };

        var readRichieste = await repository.DATI_RICHIESTE.GetAsync("ID_RICHIESTA = @ID_RICHIESTA", param);

        if (readRichieste?.Items == null)
        {
            await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
            return;
        }

        NpgsqlConnection tmpConn = new NpgsqlConnection(Common.ConnectionDataToCiro.ConnectionString);
        await tmpConn.OpenAsync();

        try
        {
            string dropTable = "DROP TABLE IF EXISTS temp_codici_pe";
            await using (var cmd = new NpgsqlCommand(dropTable, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            string createTempTableSql = "CREATE TABLE temp_codici_pe (codice_fiscale TEXT)";
            await using (var cmd = new NpgsqlCommand(createTempTableSql, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            using (var writer = tmpConn.BeginTextImport("COPY temp_codici_pe (codice_fiscale) FROM STDIN"))
            {
                foreach (var row in readRichieste.Items)
                {
                    await writer.WriteLineAsync(row.CF_PIVA);

                    await repository.DATI_RICHIESTE.UpsertAsync(new DATI_RICHIESTE
                    {
                        ID_DATI_RICHIESTE = row.ID_DATI_RICHIESTE,
                        ID_RICHIESTA = row.ID_RICHIESTA,
                        CF_PIVA = row.CF_PIVA,
                        STATO = (byte)StatoRichiesta.Fatto,
                        VERIFICATO = true,
                        CF_PIVA_VERIFICATA = row.CF_PIVA_VERIFICATA,
                        INIZIO = DateTime.Now,
                        FINE = DateTime.Now
                    });
                }
            }

            var strQuery = """
                select distinct on (is2.codice_fiscale) is2.codice_fiscale, concat(is2.cognome, ' ', is2.nome), 
                cc.*
                from investigated_subjects is2 
                inner join temp_codici_pe tc on tc.codice_fiscale = is2.codice_fiscale
                inner join entrust_assignments ea on ea.investigated_subject_id = is2.id
                inner join pensioni cc on cc.investigation_record_id = ea.investigation_record_id
                """;

            Exception? err = null;

            var dt = ciroDbInstance.Methods.DataTable(strQuery, null, ref err);

            if (dt == null)
            {
                await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
                return;
            }

            using ExcelEngine excelEngine = new();
            var workbook = excelEngine.Excel.Workbooks.Create(0);
            workbook.Version = ExcelVersion.Xlsx;

            CreaFoglioPensioni(workbook);

            var wsCC = workbook.Worksheets[0];

            int nRiga = 1;
            int nColonna = 1;
            foreach (DataRow row in dt.Rows)
            {
                nColonna = 1;

                wsCC.Range[++nRiga, nColonna++].Text = row.GetValue<string>("codice_fiscale");

                if (row["importo_mensile_netto"] != DBNull.Value)
                {
                    wsCC.Range[nRiga, nColonna++].Text = row["importo_mensile_netto"].ToString();
                }
                else
                    wsCC.Range[nRiga, nColonna++].Text = string.Empty;

                if (row["importo_mensile_lordo"] != DBNull.Value)
                {
                    wsCC.Range[nRiga, nColonna++].Text = row["importo_mensile_lordo"].ToString();
                }
                else
                    wsCC.Range[nRiga, nColonna++].Text = string.Empty;


                DateTime? data = row.GetValue<DateTime?>("data_decorrenza");
                wsCC.Range[nRiga, nColonna++].Text = data != null ? ((DateTime)data).ToString("dd-MM-yyyy") : string.Empty;

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("tipologia");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("ragione_sociale_ente");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("partita_iva_ente");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("codice_fiscale_ente");


                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_ente_toponimo");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_ente_via");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_ente_civico");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_ente_presso");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_ente_comune");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_ente_cap");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_ente_provincia");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_ente_stato");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_operativa_toponimo");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_sede_operativa_via");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_sede_operativa_civico");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_sede_operativa_presso");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_sede_operativa_comune");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_sede_operativa_cap");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_sede_operativa_provincia");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_sede_operativa_stato");

                data = row.GetValue<DateTime?>("ultima_data");
                wsCC.Range[nRiga, nColonna++].Text = data != null ? ((DateTime)data).ToString("dd-MM-yyyy") : string.Empty;

                bool? bVal = row.GetValue<bool>("pensionato");
                wsCC.Range[nRiga, nColonna++].Text = bVal != null && bVal == true ? "Sì" : "No";

                if (row["reddito_annuale"] != DBNull.Value)
                {
                    wsCC.Range[nRiga, nColonna++].Text = row["reddito_annuale"].ToString();
                }
                else
                    wsCC.Range[nRiga, nColonna++].Text = string.Empty;

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("note");
            }

            wsCC.UsedRange.AutofitColumns();

            var ms = new MemoryStream();
            workbook.SaveAs(ms);

            await repository.FILE.UpsertAsync(new FILE
            {
                ID_RICHIESTE = readItem.Item.ID_RICHIESTA,
                NOME_FILE = "Pensioni_ciro_" + readItem.Item.ID_RICHIESTA + ".xlsx",
                FILE_STREAM = ms.ConvertStreamToByteArray()
            });

            await UpdateRichiesta(readItem, false, StatoRichiesta.Fatto, null, DateTime.Now);

            logger.LogInformation("Fine Ricerca per Id_Richiesta: {idRichiesta} alle {data}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);
        }
        catch (Exception ex)
        {
            string errorMessage = ex.Message;
            logger.LogError("Errore durante la ricerca per Id_Richiesta: {idRichiesta} alle {data}: {errorMessage}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now, errorMessage);
        }
    }

    private async Task ExecuteCiroLavoriSearchAsync(ReadItemResult<RICHIESTE> readItem)
    {
        if (readItem.Item == null)
            return;

        logger.LogInformation("Inizio Ricerca conti correnti per Id_Richiesta: {idRichiesta} alle {data}",
            readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);

        var param = new List<SerializedDbParameter>
        {
            new("@ID_RICHIESTA", SerializedDbParameter.SldDbType.Decimal) { Value = readItem.Item.ID_RICHIESTA }
        };

        var readRichieste = await repository.DATI_RICHIESTE.GetAsync("ID_RICHIESTA = @ID_RICHIESTA", param);

        if (readRichieste?.Items == null)
        {
            await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
            return;
        }

        NpgsqlConnection tmpConn = new NpgsqlConnection(Common.ConnectionDataToCiro.ConnectionString);
        await tmpConn.OpenAsync();

        try
        {
            string dropTable = "DROP TABLE IF EXISTS temp_codici_la";
            await using (var cmd = new NpgsqlCommand(dropTable, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            string createTempTableSql = "CREATE TABLE temp_codici_la (codice_fiscale TEXT)";
            await using (var cmd = new NpgsqlCommand(createTempTableSql, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            using (var writer = tmpConn.BeginTextImport("COPY temp_codici_la (codice_fiscale) FROM STDIN"))
            {
                foreach (var row in readRichieste.Items)
                {
                    await writer.WriteLineAsync(row.CF_PIVA);

                    await repository.DATI_RICHIESTE.UpsertAsync(new DATI_RICHIESTE
                    {
                        ID_DATI_RICHIESTE = row.ID_DATI_RICHIESTE,
                        ID_RICHIESTA = row.ID_RICHIESTA,
                        CF_PIVA = row.CF_PIVA,
                        STATO = (byte)StatoRichiesta.Fatto,
                        VERIFICATO = true,
                        CF_PIVA_VERIFICATA = row.CF_PIVA_VERIFICATA,
                        INIZIO = DateTime.Now,
                        FINE = DateTime.Now
                    });
                }
            }

            var strQuery = """
                select distinct on (is2.codice_fiscale) is2.codice_fiscale, concat(is2.cognome, ' ', is2.nome), 
                cc.*
                from investigated_subjects is2 
                inner join temp_codici_la tc on tc.codice_fiscale = is2.codice_fiscale
                inner join entrust_assignments ea on ea.investigated_subject_id = is2.id
                inner join lavori cc on cc.investigation_record_id = ea.investigation_record_id
                """;

            Exception? err = null;

            var dt = ciroDbInstance.Methods.DataTable(strQuery, null, ref err);

            if (dt == null)
            {
                await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
                return;
            }

            using ExcelEngine excelEngine = new();
            var workbook = excelEngine.Excel.Workbooks.Create(0);
            workbook.Version = ExcelVersion.Xlsx;

            CreaFoglioLavori(workbook);

            var wsCC = workbook.Worksheets[0];

            int nRiga = 1;
            int nColonna = 1;
            foreach (DataRow row in dt.Rows)
            {
                nColonna = 1;

                wsCC.Range[++nRiga, nColonna++].Text = row.GetValue<string>("codice_fiscale");

                if (row["importo_mensile_netto"] != DBNull.Value)
                {
                    wsCC.Range[nRiga, nColonna++].Text = row["importo_mensile_netto"].ToString();
                }
                else
                    wsCC.Range[nRiga, nColonna++].Text = string.Empty;

                if (row["importo_mensile_lordo"] != DBNull.Value)
                {
                    wsCC.Range[nRiga, nColonna++].Text = row["importo_mensile_lordo"].ToString();
                }
                else
                    wsCC.Range[nRiga, nColonna++].Text = string.Empty;


                DateTime? data = row.GetValue<DateTime?>("ultima_data_nota");
                wsCC.Range[nRiga, nColonna++].Text = data != null ? ((DateTime)data).ToString("dd-MM-yyyy") : string.Empty;

                data = row.GetValue<DateTime?>("data_inizio");
                wsCC.Range[nRiga, nColonna++].Text = data != null ? ((DateTime)data).ToString("dd-MM-yyyy") : string.Empty;

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("tipologia");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("ragione_sociale_datore");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("codice_fiscale_datore");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("partita_iva_datore");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_legale_toponimo");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_legale_via");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_legale_civico");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_legale_presso");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_legale_comune");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_legale_cap");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_legale_provincia");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_legale_stato");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("telefono_sede_legale");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("telefono2_sede_legale");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("fax_sede_legale");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_operativa_toponimo");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_operativa_via");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_operativa_civico");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_operativa_presso");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_operativa_comune");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_operativa_cap");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_operativa_provincia");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_operativa_stato");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("telefono_sede_operativa");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("fax_sede_operativa");

                bool? bVal = row.GetValue<bool>("dipendente");
                wsCC.Range[nRiga, nColonna++].Text = bVal != null && bVal == true ? "Sì" : "No";

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("tipologia_contratto");

                data = row.GetValue<DateTime?>("data_scadenza_contratto");
                wsCC.Range[nRiga, nColonna++].Text = data != null ? ((DateTime)data).ToString("dd-MM-yyyy") : string.Empty;

                if (row["reddito_annuale"] != DBNull.Value)
                {
                    wsCC.Range[nRiga, nColonna++].Text = row["reddito_annuale"].ToString();
                }
                else
                    wsCC.Range[nRiga, nColonna++].Text = string.Empty;

                bVal = row.GetValue<bool>("disoccupato");
                wsCC.Range[nRiga, nColonna++].Text = bVal != null && bVal == true ? "Sì" : "No";

                bVal = row.GetValue<bool>("professionista");
                wsCC.Range[nRiga, nColonna++].Text = bVal != null && bVal == true ? "Sì" : "No";

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("mansione");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("note");
            }

            wsCC.UsedRange.AutofitColumns();

            var ms = new MemoryStream();
            workbook.SaveAs(ms);

            await repository.FILE.UpsertAsync(new FILE
            {
                ID_RICHIESTE = readItem.Item.ID_RICHIESTA,
                NOME_FILE = "Lavori_ciro_" + readItem.Item.ID_RICHIESTA + ".xlsx",
                FILE_STREAM = ms.ConvertStreamToByteArray()
            });

            await UpdateRichiesta(readItem, false, StatoRichiesta.Fatto, null, DateTime.Now);

            logger.LogInformation("Fine Ricerca per Id_Richiesta: {idRichiesta} alle {data}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);
        }
        catch (Exception ex)
        {
            string errorMessage = ex.Message;
            logger.LogError("Errore durante la ricerca per Id_Richiesta: {idRichiesta} alle {data}: {errorMessage}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now, errorMessage);
        }
    }
    
    private async Task ExecuteCiroCaricheSearchAsync(ReadItemResult<RICHIESTE> readItem)
    {
        if (readItem.Item == null)
            return;

        logger.LogInformation("Inizio Ricerca conti correnti per Id_Richiesta: {idRichiesta} alle {data}",
            readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);

        var param = new List<SerializedDbParameter>
        {
            new("@ID_RICHIESTA", SerializedDbParameter.SldDbType.Decimal) { Value = readItem.Item.ID_RICHIESTA }
        };

        var readRichieste = await repository.DATI_RICHIESTE.GetAsync("ID_RICHIESTA = @ID_RICHIESTA", param);

        if (readRichieste?.Items == null)
        {
            await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
            return;
        }

        NpgsqlConnection tmpConn = new NpgsqlConnection(Common.ConnectionDataToCiro.ConnectionString);
        await tmpConn.OpenAsync();

        try
        {
            string dropTable = "DROP TABLE IF EXISTS temp_codici_ca";
            await using (var cmd = new NpgsqlCommand(dropTable, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            string createTempTableSql = "CREATE TABLE temp_codici_ca (codice_fiscale TEXT)";
            await using (var cmd = new NpgsqlCommand(createTempTableSql, tmpConn))
            {
                await cmd.ExecuteNonQueryAsync();
            }

            using (var writer = tmpConn.BeginTextImport("COPY temp_codici_ca (codice_fiscale) FROM STDIN"))
            {
                foreach (var row in readRichieste.Items)
                {
                    await writer.WriteLineAsync(row.CF_PIVA);

                    await repository.DATI_RICHIESTE.UpsertAsync(new DATI_RICHIESTE
                    {
                        ID_DATI_RICHIESTE = row.ID_DATI_RICHIESTE,
                        ID_RICHIESTA = row.ID_RICHIESTA,
                        CF_PIVA = row.CF_PIVA,
                        STATO = (byte)StatoRichiesta.Fatto,
                        VERIFICATO = true,
                        CF_PIVA_VERIFICATA = row.CF_PIVA_VERIFICATA,
                        INIZIO = DateTime.Now,
                        FINE = DateTime.Now
                    });
                }
            }

            var strQuery = """
                select distinct on (is2.codice_fiscale) is2.codice_fiscale, concat(is2.cognome, ' ', is2.nome), 
                cc.*
                from investigated_subjects is2 
                inner join temp_codici_ca tc on tc.codice_fiscale = is2.codice_fiscale
                inner join entrust_assignments ea on ea.investigated_subject_id = is2.id
                inner join cariche cc on cc.investigation_record_id = ea.investigation_record_id
                """;

            Exception? err = null;

            var dt = ciroDbInstance.Methods.DataTable(strQuery, null, ref err);

            if (dt == null)
            {
                await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
                return;
            }

            using ExcelEngine excelEngine = new();
            var workbook = excelEngine.Excel.Workbooks.Create(0);
            workbook.Version = ExcelVersion.Xlsx;

            CreaFoglioCariche(workbook);

            var wsCC = workbook.Worksheets[0];

            int nRiga = 1;
            int nColonna = 1;
            foreach (DataRow row in dt.Rows)
            {
                nColonna = 1;

                wsCC.Range[++nRiga, nColonna++].Text = row.GetValue<string>("codice_fiscale");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("partita_iva_societa");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("ragione_sociale");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("stato_cariche");

                bool? bVal = row.GetValue<bool>("socio");

                wsCC.Range[nRiga, nColonna++].Text = bVal != null && bVal == true ? "Sì" : "No";

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("natura_giuridica");

                DateTime? dateTime = row.GetValue<DateTime?>("data_inizio_attivita_societa");

                if (dateTime != null)
                    wsCC.Range[nRiga, nColonna++].Text = ((DateTime)dateTime).ToString("dd-MM-yyyy");
                else
                    wsCC.Range[nRiga, nColonna++].Text = string.Empty;

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("stato_societa");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("indirizzo_societa");

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("cod_carica");

                dateTime = row.GetValue<DateTime?>("data_nomina");

                if (dateTime != null)
                    wsCC.Range[nRiga, nColonna++].Text = ((DateTime)dateTime).ToString("dd-MM-yyyy");
                else
                    wsCC.Range[nRiga, nColonna++].Text = string.Empty;

                bVal = row.GetValue<bool>("cessata");

                wsCC.Range[nRiga, nColonna++].Text = bVal != null && bVal == true ? "Sì" : "No";

                wsCC.Range[nRiga, nColonna++].Text = row.GetValue<string>("note");
            }

            wsCC.UsedRange.AutofitColumns();

            var ms = new MemoryStream();
            workbook.SaveAs(ms);

            await repository.FILE.UpsertAsync(new FILE
            {
                ID_RICHIESTE = readItem.Item.ID_RICHIESTA,
                NOME_FILE = "Cariche_ciro_" + readItem.Item.ID_RICHIESTA + ".xlsx",
                FILE_STREAM = ms.ConvertStreamToByteArray()
            });

            await UpdateRichiesta(readItem, false, StatoRichiesta.Fatto, null, DateTime.Now);

            logger.LogInformation("Fine Ricerca per Id_Richiesta: {idRichiesta} alle {data}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);
        }
        catch (Exception ex)
        {
            string errorMessage = ex.Message;
            logger.LogError("Errore durante la ricerca per Id_Richiesta: {idRichiesta} alle {data}: {errorMessage}",
                readItem.Item.ID_RICHIESTA, DateTimeOffset.Now, errorMessage);
        }
    }

    private async Task ExecuteSearchAsync(ReadItemResult<RICHIESTE> readItem)
    {
        if (readItem.Item == null) return;

        logger.LogInformation("Inizio Ricerca per Id_Richiesta: {idRichiesta} alle {data}",
            readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);

        var param = new List<SerializedDbParameter>
        {
            new("@ID_RICHIESTA", SerializedDbParameter.SldDbType.Decimal) { Value = readItem.Item.ID_RICHIESTA }
        };

        var readRichieste = await repository.DATI_RICHIESTE.GetAsync("ID_RICHIESTA = @ID_RICHIESTA", param);

        if (readRichieste?.Items == null)
        {
            await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
            return;
        }

        var strWhere = "";
        foreach (var row in readRichieste.Items)
        {
            strWhere += strWhere == "" ? $"'{row.CF_PIVA}'" : $",'{row.CF_PIVA}'";
            await repository.DATI_RICHIESTE.UpsertAsync(new DATI_RICHIESTE
            {
                ID_DATI_RICHIESTE = row.ID_DATI_RICHIESTE,
                ID_RICHIESTA = row.ID_RICHIESTA,
                CF_PIVA = row.CF_PIVA,
                STATO = (byte)StatoRichiesta.Fatto,
                VERIFICATO = true,
                CF_PIVA_VERIFICATA = row.CF_PIVA_VERIFICATA,
                INIZIO = DateTime.Now,
                FINE = DateTime.Now
            });
        }

        var strQuery = SqlResource.getTelefoniciCiro.Replace("@cf", strWhere);

        Exception? err = null;
        var dt = ciroDbInstance.Methods.DataTable(strQuery, null, ref err);


        if (dt == null)
        {
            await UpdateRichiesta(readItem, false, StatoRichiesta.Errore);
            return;
        }

        var maxTelefoniPerCf = 0;

        if (dt.Rows.Count > 0)
        {
            maxTelefoniPerCf = dt.AsEnumerable()
            .GroupBy(row => row.Field<string>("codice_fiscale"))
            .Select(group => new
            {
                codice_fiscale = group.Key,
                numero = group.Count()
            })
            .Max(x => x.numero);
        }


        using ExcelEngine excelEngine = new();
        var workbook = excelEngine.Excel.Workbooks.Create(0);
        workbook.Version = ExcelVersion.Xlsx;

        CreaFoglioTelefonici(workbook, maxTelefoniPerCf);

        var wsTelefonici = workbook.Worksheets[0];

        var nRigo = 1;
        var nColonna = 1;
        var oldCf = "";
        foreach (DataRow row in dt.Rows)
        {
            if (row.GetValue<string>("codice_fiscale") != oldCf)
            {
                oldCf = row.GetValue<string>("codice_fiscale");
                nRigo++;
                nColonna = 1;
            }

            nColonna++;
            wsTelefonici.Range[nRigo, 1].Text = oldCf;
            wsTelefonici.Range[nRigo, nColonna].Text = row.GetValue<string>("numero");
            nColonna++;
            wsTelefonici.Range[nRigo, nColonna].Text = row.GetValue<string?>("note");
        }

        wsTelefonici.UsedRange.AutofitColumns();

        var ms = new MemoryStream();
        workbook.SaveAs(ms);

        await repository.FILE.UpsertAsync(new FILE
        {
            ID_RICHIESTE = readItem.Item.ID_RICHIESTA,
            NOME_FILE = "ricorrenze_tel_ciro_" + readItem.Item.ID_RICHIESTA + ".xlsx",
            FILE_STREAM = ms.ConvertStreamToByteArray()
        });

        await UpdateRichiesta(readItem, false, StatoRichiesta.Fatto, null, DateTime.Now);

        logger.LogInformation("Fine Ricerca per Id_Richiesta: {idRichiesta} alle {data}",
            readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);

        /*
        try
        {
            //         var mailSender = new MailSender(Common.TenantId, Common.ClientId, Common.ClientSecret);
            //         await mailSender.SendMail(Common.FromEmail, readItem.Item.EMAIL?.Trim(), $@"Esito Ricerca per {readItem.Item.DESCRIZIONE}",
            //             readItem.Item.STATO == (byte)StatoRichiesta.Fatto
            //                 ? "La ricerca è stata completata con successo."
            //                 : "Si è verificato un errore durante la ricerca.");

            logger.LogInformation("Mail inviata a {destinatario} per Id_Richiesta: {idRichiesta} alle {data}",
                readItem.Item.EMAIL?.Trim(), readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);
        }
        catch (Exception ex)
        {
            logger.LogError("Errore nell'invio della mail: {messaggio} per Id_Richiesta: {idRichiesta} alle {data}",
                ex.Message, readItem.Item.ID_RICHIESTA, DateTimeOffset.Now);
        }
        */
    }


    private async Task UpdateRichiesta(ReadItemResult<RICHIESTE> readItem, bool addTentativo,
        StatoRichiesta? stato = null, DateTime? start = null, DateTime? end = null)
    {
        if (readItem.Item == null) return;
        if (stato != null) readItem.Item.STATO = (byte)stato;
        if (start != null) readItem.Item.INIZIO = start;
        if (end != null) readItem.Item.FINE = end;
        if (addTentativo) readItem.Item.NTENTATIVO += 1;

        await repository.RICHIESTE.UpsertAsync(readItem.Item);
    }

    #endregion Private Methods
}