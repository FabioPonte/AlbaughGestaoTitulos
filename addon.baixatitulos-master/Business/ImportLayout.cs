
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.IO;
using Sps.CommonTools.Connections;
using System.Text.RegularExpressions;
using SAPbouiCOM;
using Addon.AlbaughAgro.BaixaTitulos.Helpers;

namespace Addon.AlbaughAgro.BaixaTitulos.Business
{
    public class ImportLayout
    {

        public string ErrorMessage { get; set; }
        public string BplId { get; set; }
        public string DueDate { get; set; }
        public string RefDate { get; set; }
        public string TaxDate { get; set; }
        public string Memo { get; set; }

        private TipoLayout _layout;
        private List<ImportLayoutLine> _validLines;
        private string _fileName;
        private string _errorLogDir;
        private string _errorLogFileName;



        public enum TipoLayout
        {
            Titulo = 0
        }

        public ImportLayout(string fileName, string fileFullPath, TipoLayout layout = TipoLayout.Titulo)
        {
            try
            {
                if (string.IsNullOrEmpty(fileFullPath))
                {
                    throw new Exception("Arquivo inválido.");
                }
                if (!File.Exists(fileFullPath))
                {
                    throw new Exception("Arquivo não encontrado.");
                }
                _errorLogFileName = String.Format($@"{fileFullPath}_{ DateTime.Now:yyyyMMddHHmm}_log.TXT");
                ErrorMessage = String.Empty;
                _layout = layout;
                _fileName = fileFullPath;
                _errorLogDir = new FileInfo(_errorLogFileName).DirectoryName;              
            }
            catch (Exception)
            {
                throw;
            }
        }

        public void SetStatusBarText(string text, BoStatusBarMessageType Type)
        {
            DiApiConnection.uiApplication.StatusBar.SetText(text,
                    BoMessageTime.bmt_Short, Type);
        }

        public bool ReadFile()
        {
            ErrorMessage = String.Empty;
            _validLines = new List<ImportLayoutLine>();
            List<string> errors = new List<string>();

            try
            {
                int totalLines = File.ReadLines(_fileName).Count();
                Layouts layouts = new Layouts();

                using (StreamReader r = new StreamReader(_fileName, Encoding.GetEncoding("ISO-8859-1")))
                {
                    string line;
                    int lineCounter = 0;
                    while ((line = r.ReadLine()) != null)
                    {
                        if (lineCounter > 0)
                        {
                            line = String.Join(";", line.Split('\"'));                            

                            if (lineCounter == 1 || (lineCounter % 10) == 0)
                                SetStatusBarText($@"Lendo e validando linha {Convert.ToString(lineCounter).PadLeft(3, '0')} de {(totalLines - 1).ToString().PadLeft(3, '0')}, aguarde... Você será notificado a cada 10 linhas verificadas", BoStatusBarMessageType.smt_Warning);

                            List<string> textList = new List<string>();
                            textList = line.Split(';').ToList();

                            string firstValue = textList[0].Trim();

                            if (!string.IsNullOrEmpty(firstValue))
                            {
                                ImportLayoutLine oImportLayoutLine = new ImportLayoutLine(line, layouts[_layout]);

                                if (!oImportLayoutLine.Error.Equals(String.Empty))
                                    errors.Add($"Linha {Convert.ToString(lineCounter + 1)}: {oImportLayoutLine.Error}");
                                else
                                    _validLines.Add(oImportLayoutLine);
                            }

                        }
                        lineCounter++;
                    }
                }
            }
            catch (Exception)
            {
                throw;
            }

            if (_validLines.Count > 0)
            {
                if (errors.Count > 0)
                {
                    if (!DirIsWriteable(_errorLogDir))
                    {
                        ErrorMessage = ($"Houve títulos com erros e não foram importados. Não foi possível gravar o log pois usuário está sem permissão para gravá-lo em: \n{_errorLogFileName}\n. Regularizar esa permissão antes de realizar a importação.");
                        return false;
                    }
                    LogErrors(errors);

                    if (DiApiConnection.uiApplication.MessageBox($"Houve títulos com erros que não serão importados.\nDeseja continuar e importar os títulos válidos ?", 1, "Sim", "Não") != 1)
                    {
                        DiApiConnection.uiApplication.StatusBar.SetText($"[SPS] Verifique o log dos títulos não importados em: {_errorLogFileName}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        return false;
                    }
                    DiApiConnection.uiApplication.StatusBar.SetText($"[SPS] Verifique o log dos títulos não importados em: {_errorLogFileName}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                }
                return true;
            }
            else
            {
                if (!DirIsWriteable(_errorLogDir))
                {
                    ErrorMessage = ($"Não existem linhas válidas para importação. Não foi possível gravar o log pois usuário está sem permissão para gravá-lo em\n{_errorLogFileName}");
                    return false;
                }
                LogErrors(errors);
                ErrorMessage = ($"Não existem linhas válidas para importação, verifique o log em\n{_errorLogFileName}");
                return false;
            }
        }

        private bool DirIsWriteable(string dirName)
        {
            try
            {
                System.Security.AccessControl.DirectorySecurity ds = Directory.GetAccessControl(dirName);
                return true;
            }
            catch (UnauthorizedAccessException)
            {
                return false;
            }
        }

        private void LogErrors(List<string> errors)
        {
            try
            {
                StreamWriter file = new StreamWriter(_errorLogFileName, false);
                foreach (string line in errors)
                {
                    file.WriteLine(line);
                }
                file.Close();
            }
            catch (Exception)
            {
                throw;
            }
        }

        private class Item
        {
            public string ItemName { get; set; }
            public string DefaultWarehouse { get; set; }
        }

        public bool ImportData(Grid grdTitulos)
        {
            try
            {
                string queryInsert = "BEGIN ";
                string cardCode = "";
                int numDocSAP = 0;
                string numNF = "";
                string parcela = "";
                string dataVencimento = "";
                string valorBruto = "";
                string desconto = "";
                string valorLiquido = "";
                string dataVencReal = "";
                string prazo = "";
                string taxa = "";
                string dataOperacao = "";
                string status = "I";
                string banco = "";
                string ccBanco = "";
                string ccDesconto = "";
                string bplId = "";
                string bplName = "";
                int qtdParcelasNF = 0;
                string usuario = DiApiConnection.diCompany.UserName;                
                bool success = true;       
                List<string> errors = new List<string>();
                ErrorMessage = String.Empty;
                string today = DateTime.Today.ToString("yyyyMMdd");

                grdTitulos.DataTable.Clear();

                SetStatusBarText("[SPS] Gravando dados no SAP, aguarde... ", BoStatusBarMessageType.smt_Warning);

                string queryImportCode = $@" BEGIN
                                                DECLARE @ImportNum INT;
                                                SELECT 
                                                    @ImportNum = ISNULL(MAX(ISNULL(CAST(""U_ImportNum"" AS INTEGER), 0))  + 1, 1)                                          
                                                FROM ""@SPS_GESTAOTITULOS"";    
                                                INSERT INTO ""@SPS_GESTAOTITULOS""
                                                                        (""Name""                                                                                                                            
                                                                        , ""U_Status""                                                         
                                                                        , ""U_ImportNum"")
                                                                 VALUES (@ImportNum                                                                                                                                                                
                                                                        , 'Temp'
                                                                        , @ImportNum);
                                                SELECT @ImportNum; 
                                            END;";
                object resultImportCode = DiApiConnection.ExecuteSqlScalar(queryImportCode);
                int.TryParse(Convert.ToString(resultImportCode), out int importCode);


                try
                {
                    foreach (ImportLayoutLine line in _validLines)
                    {

                        cardCode = line.FieldVal("CARDCODE").Trim();
                        Int32.TryParse(line.FieldVal("NUM DOC SAP").Trim(), out numDocSAP);
                        numNF = line.FieldVal("NF").Trim();
                        parcela = line.FieldVal("PARCELA").Trim();
                        dataVencimento = DateTime.ParseExact(line.FieldVal("DATA VENC"), "dd/MM/yyyy", CultureInfo.InvariantCulture).ToString("yyyyMMdd");
                        valorBruto = ToStringDouble(line.FieldVal("VALOR NF"));
                        desconto = ToStringDouble(line.FieldVal("VALOR DESCONTO"));
                        valorLiquido = ToStringDouble(line.FieldVal("VALOR LIQUIDO"));
                        dataVencReal = DateTime.ParseExact(line.FieldVal("DATA VENC REAL"), "dd/MM/yyyy", CultureInfo.InvariantCulture).ToString("yyyyMMdd");
                        prazo = ToStringDouble(line.FieldVal("PRAZO").Trim());
                        taxa = ToStringDouble(line.FieldVal("TAXA").Trim().Replace("%", ""));
                        dataOperacao = DateTime.ParseExact(line.FieldVal("DATA OPERACAO"), "dd/MM/yyyy", CultureInfo.InvariantCulture).ToString("yyyyMMdd");
                        // banco = line.FieldVal("BANCO").Trim();                   
                        ccBanco = line.FieldVal("CONTA CONTABIL BANCO").Trim();
                        banco = BankNameAcct(ccBanco);
                        ccDesconto = line.FieldVal("CONTA DESCONTO").Trim();

                        DemaisDadosNF(numDocSAP, out bplId, out bplName, out qtdParcelasNF);

                        queryInsert += $@" INSERT INTO ""@SPS_GESTAOTITULOS""
                                                                        (""Name""
                                                                        , ""U_CardCode""
                                                                        , ""U_NumDocSAP""                                                                 
                                                                        , ""U_NumNF""
                                                                        , ""U_Parcela""
                                                                        , ""U_DataVencto""
                                                                        , ""U_ValorBruto""
                                                                        , ""U_Desconto""
                                                                        , ""U_ValorLiquido""
                                                                        , ""U_DataVenctoReal""
                                                                        , ""U_Prazo""
                                                                        , ""U_Taxa""
                                                                        , ""U_DataOperacao""
                                                                        , ""U_Status""
                                                                        , ""U_Banco""
                                                                        , ""U_CCBanco""
                                                                        , ""U_CCDesconto""
                                                                        , ""U_BPLId""
                                                                        , ""U_Usuario""
                                                                        , ""U_DataImportacao""
                                                                        , ""U_ImportNum"")
                                                                 VALUES ({importCode}                                                                       
                                                                        ,'{cardCode}'
                                                                        , {numDocSAP}
                                                                        , {numNF}
                                                                        , {parcela}
                                                                        , '{dataVencimento}'
                                                                        , {valorBruto}
                                                                        , {desconto}
                                                                        , {valorLiquido}
                                                                        , '{dataVencReal}'
                                                                        , {prazo}
                                                                        , {taxa}
                                                                        , '{dataOperacao}'
                                                                        , '{status}'
                                                                        , '{banco}'
                                                                        , '{ccBanco}'
                                                                        , '{ccDesconto}'
                                                                        , {bplId}
                                                                        ,'{usuario}'
                                                                        ,'{today}'
                                                                        ,{importCode}); ";
                    }


                    queryInsert += $@" DELETE FROM ""@SPS_GESTAOTITULOS"" WHERE ""U_Status"" = 'Temp' AND ""U_ImportNum"" = {importCode} END;";
                    DiApiConnection.ExecuteSqlScalar(queryInsert);

                    string queryGetData = $@"SELECT
                                  GT.""Code"" AS ""{Cons.COL_CODE}""
	                            , GT.""U_CardCode"" AS ""{Cons.COL_CARDCODE}""
	                            , OCRD.""CardName"" AS ""{Cons.COL_CARDNAME}""
	                            , GT.""U_NumDocSAP"" AS ""{Cons.COL_NUMDOCSAP}""
	                            , GT.""U_NumNF"" AS ""{Cons.COL_NUMNF}""
	                            , GT.""U_Parcela"" AS ""{Cons.COL_PARCELA}""
                                , GT.""U_DataVencto"" AS ""{Cons.COL_DTVENC}""
	                            , FORMAT(GT.""U_ValorBruto"", 'N', 'pt-BR') AS ""{Cons.COL_VALORBRUTO}""
	                            , FORMAT( GT.""U_Desconto"", 'N', 'pt-BR') AS ""{Cons.COL_DESCONTO}""
	                            , FORMAT(GT.""U_ValorLiquido"", 'N', 'pt-BR') AS ""{Cons.COL_VALORLIQ}""
	                            , GT.""U_DataVenctoReal"" AS ""{Cons.COL_DTVENCREAL}""
	                            , GT.""U_Prazo"" AS ""{Cons.COL_PRAZO}""
	                            , GT.""U_Taxa"" AS ""{Cons.COL_TAXA}""
	                            , GT.""U_DataOperacao"" AS ""{Cons.COL_DTLANC}""
                                , GT.""U_Status"" AS ""{Cons.COL_STATUS}""
	                            , GT.""U_Banco""  AS ""{Cons.COL_BANCO}""                               
	                            , GT.""U_CCBanco"" AS ""{Cons.COL_CCBANCO}""
                                , GT.""U_CCDesconto"" AS ""{Cons.COL_CCDESC}""
                                , GT.""U_BPLId"" AS  ""{Cons.COL_BPLID}""
	                            , OINV.""BPLName"" AS ""{Cons.COL_BPLNAME}""
	                            , GT.""U_Usuario"" AS ""{Cons.COL_USER}""
                                , GT.""U_DataImportacao"" AS ""{Cons.COL_DTIMP}""
                                , GT.""U_DataLiquidacao""  AS ""{Cons.COL_DTLIQ}""
                                , OJDT.""U_SPS_LCMDesconto"" AS ""{Cons.COL_LCMDESC}""
                                , ORCT.""DocNum"" AS ""{Cons.COL_CONTRECEB}""
                                    , CASE WHEN (ORCT.""DocNum"" IS NULL OR ORCT.""DocNum"" = '')
                                           THEN ''
                                           WHEN (ORCT.""Canceled"" = 'Y' AND (ORCT_DESC.""DocNum"" IS NULL OR ORCT_DESC.""DocNum"" = ''))
                                           THEN 'Sim'
                                           WHEN (ORCT.""Canceled"" = 'Y' AND ORCT_DESC.""Canceled"" = 'Y')
                                           THEN 'Sim'
                                        ELSE
                                            'Não'                                            
                                        END AS ""{Cons.COL_CONTRECEBSTAT}""
                                FROM ""@SPS_GESTAOTITULOS"" GT
                                INNER JOIN OINV
                                    ON OINV.""DocEntry"" =  GT.""U_NumDocSAP""                                    
                                INNER JOIN OCRD
                                    ON OCRD.""CardCode"" = GT.""U_CardCode""                              
                                LEFT JOIN ORCT                           
                                    ON ORCT.""DocEntry"" = GT.""U_ContasReceb""
                                 LEFT JOIN OJDT
        	                        ON OJDT.""TransId"" = ORCT.""TransId"" 
                                LEFT JOIN ORCT ORCT_DESC
                                    ON ORCT_DESC.""DocEntry"" = ORCT.""U_SPS_CRDesconto""
                                WHERE GT.""U_Status"" = 'I' AND GT.""U_ImportNum"" = {importCode}";

                    DataTable oDataTable = grdTitulos.DataTable;
                    oDataTable.ExecuteQuery(queryGetData);

                    pfrmGestaoTitulos.FormatGrid(grdTitulos);
                }
                catch (Exception)
                {
                    string queryDelete = $@" DELETE FROM ""@SPS_GESTAOTITULOS"" WHERE ""U_Status"" = 'Temp' AND ""U_ImportNum"" = {importCode} ;";
                    DiApiConnection.ExecuteSqlScalar(queryDelete);

                    throw;
                }

                return success;
            }
            catch (Exception e)
            {
                throw new Exception(e.Message);
            }
        }

        private string ToStringDouble(string val)
        {
            if (val.Trim().Equals(String.Empty))
                return String.Empty;

            return (GetDouble(val, 0)).ToString().Replace(",", ".");
        }

        private static string BankNameAcct(string acc)
        {
            string banckName = "";

            if (!string.IsNullOrEmpty(acc))
            {
                string query = $@"SELECT TOP 1 ""AcctName"" FROM OACT WHERE ""AcctCode"" = '{acc}'";
                object result = DiApiConnection.ExecuteSqlScalar(query);

                if (!(result is null))
                    banckName = result.ToString();
            }

            return banckName;
        }

        private static void DemaisDadosNF(int docEntryNF, out string BPLId, out string BPLName, out int QtdParcelasNF)
        {
            BPLId = "0";
            BPLName = "";
            QtdParcelasNF = 0;      

            string query = $@"	SELECT TOP 1
                                     OBPL.""BPLId""
                                    ,OBPL.""BPLName""
                                    ,OINV.""Installmnt""
                                    FROM OINV  
		                            INNER JOIN OBPL ON OBPL.""BPLId"" = OINV.""BPLId""
                                    INNER JOIN INV6 ON INV6.""DocEntry"" = OINV.""DocEntry""
		                            WHERE OINV.""DocEntry"" = {docEntryNF}";
            System.Data.DataTable dt = DiApiConnection.ExecuteSqlDataTable(query);

            if (dt.Rows.Count > 0)
            {
                BPLId = dt.Rows[0]["BPLId"].ToString();
                BPLName = dt.Rows[0]["BPLName"].ToString();
                int.TryParse(Convert.ToString(dt.Rows[0]["Installmnt"]), out QtdParcelasNF);
            }

        }

        public class FieldSpec
        {
            public string Name;
            public string Rule;
            public string Valid;
            public int Index;

            public FieldSpec(string name, string rule, string valid, int index)
            {
                Name = name;
                Rule = rule;
                Valid = valid;
                Index = index;
            }
        }

        public class LineSpec
        {
            public int Len;
            public List<FieldSpec> FieldSpecs;
            public Dictionary<string, int> FieldIndex;

            public LineSpec(List<FieldSpec> fields)
            {
                FieldSpecs = fields;
                FieldIndex = new Dictionary<string, int>();

                foreach (FieldSpec fs in FieldSpecs)
                {
                    if (!FieldIndex.ContainsKey(fs.Name))
                    {
                        FieldIndex.Add(fs.Name, fs.Index);
                    }
                }
            }
        }

        private class Layouts
        {
            private List<LineSpec> _lineSpecs;

            public LineSpec this[TipoLayout tipoLayout]
            {
                get { return this._lineSpecs[(int)tipoLayout]; }
            }

            public Layouts()
            {
                _lineSpecs = new List<LineSpec>();

                // Titulo
                /*
                 *  A ordem de adição das specs influencia pois caso alguma retorne erro, as seguintes não são processadas
                 *  Por isso elas não estão por ordem do Index, que é a ordem que os dados vêm na planilha importada.
                 * **/

                List<FieldSpec> fieldSpecs = new List<FieldSpec>();
                FieldSpec fs = new FieldSpec("TITULO", "Título já importado", "Query:@SPS_GESTAOTITULOS|''", 0);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("CARDCODE", "PN inexistente", "Query:OCRD|CardCode", 0);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("CARDNAME", "Nome do PN não pode estar em branco", "Rex:[^ ]", 1);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("PARCELA", "Caracteres válidos: 0-9", "GetDouble:", 4);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("DATA VENC", "Data válida (dd/mm/yyyy)", @"Rex:^(?:(?:31(\/|-|\.)(?:0?[13578]|1[02]))\1|(?:(?:29|30)(\/|-|\.)(?:0?[13-9]|1[0-2])\2))(?:(?:1[6-9]|[2-9]\d)?\d{2})$|^(?:29(\/|-|\.)0?2\3(?:(?:(?:1[6-9]|[2-9]\d)?(?:0[48]|[2468][048]|[13579][26])|(?:(?:16|[2468][048]|[3579][26])00))))$|^(?:0?[1-9]|1\d|2[0-8])(\/|-|\.)(?:(?:0?[1-9])|(?:1[0-2]))\4(?:(?:1[6-9]|[2-9]\d)?\d{2})$", 5);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("VALOR NF", "Caracteres válidos: 0-9 e ',' ou '.' e valor deve ser maior que zero", "GetDouble:", 6);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("VALOR DESCONTO", "Caracteres válidos: 0-9 e ',' ou '.'", "GetDouble:", 7);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("VALOR LIQUIDO", "Caracteres válidos: 0-9 e ',' ou '.' e valor deve ser maior que zero", "GetDouble:", 8);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("NF", "Erro em dados da NF: ", "Query:OINV|Serial", 3);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("NUM DOC SAP", String.Empty, String.Empty, 2);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("DATA VENC REAL", "Data válida (dd/mm/yyyy)", @"Rex:^(?:(?:31(\/|-|\.)(?:0?[13578]|1[02]))\1|(?:(?:29|30)(\/|-|\.)(?:0?[13-9]|1[0-2])\2))(?:(?:1[6-9]|[2-9]\d)?\d{2})$|^(?:29(\/|-|\.)0?2\3(?:(?:(?:1[6-9]|[2-9]\d)?(?:0[48]|[2468][048]|[13579][26])|(?:(?:16|[2468][048]|[3579][26])00))))$|^(?:0?[1-9]|1\d|2[0-8])(\/|-|\.)(?:(?:0?[1-9])|(?:1[0-2]))\4(?:(?:1[6-9]|[2-9]\d)?\d{2})$", 9);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("PRAZO", "Caracteres válidos: 0-9", "GetDouble:", 10);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("TAXA", "Caracteres válidos: 0-9 e ',' ou '.'", "GetDouble:", 11);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("DATA OPERACAO", "Data Inválida (dd/mm/yyyy)", @"Rex:^(?:(?:31(\/|-|\.)(?:0?[13578]|1[02]))\1|(?:(?:29|30)(\/|-|\.)(?:0?[13-9]|1[0-2])\2))(?:(?:1[6-9]|[2-9]\d)?\d{2})$|^(?:29(\/|-|\.)0?2\3(?:(?:(?:1[6-9]|[2-9]\d)?(?:0[48]|[2468][048]|[13579][26])|(?:(?:16|[2468][048]|[3579][26])00))))$|^(?:0?[1-9]|1\d|2[0-8])(\/|-|\.)(?:(?:0?[1-9])|(?:1[0-2]))\4(?:(?:1[6-9]|[2-9]\d)?\d{2})$", 12);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("CONTA CONTABIL BANCO", "Conta contábil inválida", "Query:OACT|AcctCode", 14);
                fieldSpecs.Add(fs);
                fs = new FieldSpec("CONTA DESCONTO", "Conta contábil inválida", "Query:OACT|AcctCode", 15);
                fieldSpecs.Add(fs);

                fieldSpecs.Add(fs);
                _lineSpecs.Add(new LineSpec(fieldSpecs));

            }
        }

        public class ImportLayoutLine
        {
            public string Error;
            public string Text;
            public string Account;
            private LineSpec _lineSpec;

            public string FieldVal(string fieldName)
            {
                List<string> textList = new List<string>();
                textList = Text.Split(';').ToList();

                string valueText = textList[_lineSpec.FieldIndex[fieldName]];

                return valueText;
            }

            public ImportLayoutLine(string fullLine, LineSpec lineSpec)
            {
                _lineSpec = lineSpec;
                Error = String.Empty;
                Text = fullLine;
                Error = CheckLine();
            }

            private string CheckLine()
            {
                foreach (FieldSpec fs in _lineSpec.FieldSpecs)
                {
                    if (!fs.Valid.Equals(String.Empty))
                    {
                        List<string> textList = new List<string>();
                        textList = Text.Split(';').ToList();

                        string strValue = textList[fs.Index].Trim();

                        if (fs.Valid.StartsWith("Rex:"))
                        {
                            string rex = fs.Valid.Replace("Rex:", "");
                            if (!Regex.Match(strValue, rex).Success)
                                return $"Campo '{fs.Name}' ({strValue}): {fs.Rule} \n";                            
                        }
                        else if (fs.Valid.StartsWith("Query:"))
                        {
                            string checks = fs.Valid.Replace("Query:", "");
                            bool ok = false;
                            bool error = false;
                            string query = "";
                            object result = null;

                            string[] check = checks.Split('|');
                            string table = check[0];
                            string field = check[1];
                            string cardCodeArquivo = textList[0].Trim();
                            string docEntryNFArquivo = textList[2].Trim();
                            string serialNFArquivo = textList[3].Trim();
                            string parcelaArquivo = textList[4].Trim();

                            switch (table)
                            {
                                case "@SPS_GESTAOTITULOS":

                                    query = $@"SELECT TOP 1 ""Code"" FROM ""{table}"" 
                                                            WHERE 
                                                            ""U_CardCode"" = '{cardCodeArquivo}' AND
                                                            ""U_NumDocSAP"" = {docEntryNFArquivo} AND
                                                            ""U_NumNF"" = {serialNFArquivo} AND
                                                            ""U_Parcela"" = {parcelaArquivo}";
                                    result = DiApiConnection.ExecuteSqlScalar(query);

                                    int.TryParse(Convert.ToString(result), out int codeUserTbl);

                                    if (codeUserTbl != 0)
                                    {
                                        strValue = $@"NF {serialNFArquivo}, Parcela {parcelaArquivo}, DocSAP {docEntryNFArquivo}";
                                        fs.Rule = " Título já importado; ";
                                        ok = false;
                                    }
                                    else
                                    {
                                        ok = true;
                                    }   

                                    break;

                                case "OINV":

                                    fs.Rule = "";

                                    string tmpValorNFArquivo = textList[6].Trim().Replace("%", "").Replace("R", "").Replace("$", "");
                                    string tmpValorLiquidoNFArquivo = textList[8].Trim().Replace("%", "").Replace("R", "").Replace("$", "");

                                    query = $@"SELECT TOP 1
                                                  OINV.""CardCode""
                                                , OINV.""CardName""
	                                            --, INV6.""InstlmntID"" AS ""Parcela""
	                                            , INV6.""DueDate"" AS ""DataVenc""
	                                            , INV6.""InsTotal"" AS ""ValorLiqParc""
                                                , OINV.""DocTotal"" AS ""ValorBrutoNF""	                                           
	                                            , OINV.""DiscSumSy"" AS ""TotalDescontoNF""
	                                            , OINV.""DocTotal"" AS ""ValorLiqNF""	   
                                                , OINV.""DocStatus"" AS ""Status""                                             
                                            FROM OINV
                                            INNER JOIN INV6
                                                ON INV6.""DocEntry"" = OINV.""DocEntry""
                                                --AND INV6.""InstlmntID"" = {parcelaArquivo}         
                                                WHERE OINV.""Serial"" = {strValue} AND OINV.""DocEntry"" = '{docEntryNFArquivo}' ";
                                    System.Data.DataTable dt = DiApiConnection.ExecuteSqlDataTable(query);

                                    if (dt.Rows.Count > 0)
                                    {
                                        string cardNameArquivo = textList[1].Trim();

                                        double dValorBrutoNFArquivo = Convert.ToDouble(tmpValorNFArquivo);
                                        string sValorBrutoNFArquivo = dValorBrutoNFArquivo.ToString(CultureInfo.InvariantCulture);

                                        string cardCodeDT = dt.Rows[0]["CardCode"].ToString();
                                        string cardNameDT = dt.Rows[0]["CardName"].ToString();
                                        string status = Convert.ToString(dt.Rows[0]["Status"]);

                                        double dValorBrutoNFDT = Convert.ToDouble(dt.Rows[0]["ValorBrutoNF"]);
                                        string sValorBrutoNFDT = dValorBrutoNFDT.ToString(CultureInfo.InvariantCulture);

                                        if (!cardCodeDT.Equals(cardCodeArquivo))
                                        {
                                            error = true;
                                            fs.Rule += $" Código do PN da NF incorreto ({cardCodeArquivo}) - Correto: {cardCodeDT};";
                                        }
                                        if (!cardNameDT.Equals(cardNameArquivo))
                                        {
                                            error = true;
                                            fs.Rule += $" Nome do PN da NF incorreto ({cardCodeArquivo}) - Correto: {cardNameDT};";
                                        }

                                        if (!sValorBrutoNFArquivo.Equals(sValorBrutoNFDT))
                                        {
                                            error = true;
                                            fs.Rule += $" Valor bruto da NF incorreto ({sValorBrutoNFArquivo}) - Correto: {sValorBrutoNFDT};";
                                        }

                                        if (status == "C")
                                        {
                                            error = true;
                                            fs.Rule += $" NF fechada;";
                                        }

                                        if (!error)
                                            ok = true;
                                    }
                                    else
                                    {
                                        fs.Rule += $@" NF ({strValue}) ou Doc SAP ({docEntryNFArquivo}) não encontrado; ";
                                    }
                                    break;

                                default:
                                    query = $@"SELECT TOP 1 COUNT (*) FROM ""{table}"" WHERE ""{field}"" = '{strValue}'";
                                    result = DiApiConnection.ExecuteSqlScalar(query);

                                    if (!(result is null))
                                        if (Convert.ToInt32(result.ToString()) > 0)
                                            ok = true;
                                    break;
                            }

                            if (!ok)
                                return $"Campo '{fs.Name}' ({strValue}): {fs.Rule} \r\n";
                        }
                        else if (fs.Valid.StartsWith("GetDouble:"))
                        {
                            string checks = fs.Valid.Replace("GetDouble:", "");
                            bool ok = false;
                            double result = 0;

                            strValue = strValue.Replace("%", "").Replace("R", "").Replace("$", "");
                            result = GetDouble(strValue, -1);

                            if (result >= 0)
                            {
                                switch (fs.Index)
                                {
                                    case 6:
                                        if (result > 0)
                                            ok = true;
                                        break;
                                    default:
                                        ok = true;
                                        break;
                                }
                            }
                            else
                            {
                                ok = false;
                            }

                            if (!ok)
                                return $"Campo '{fs.Name}' ({strValue}): {fs.Rule} \r\n";
                        }
                    }
                }
                return "";
            }
        }
        public static double GetDouble(string value, double defaultValue)
        {
            double result;

            // Try parsing in the current culture
            if (!double.TryParse(value, System.Globalization.NumberStyles.Any, CultureInfo.CurrentCulture, out result) &&
                // Then try in US english
                !double.TryParse(value, System.Globalization.NumberStyles.Any, CultureInfo.GetCultureInfo("en-US"), out result) &&
                // Then try in BR português
                !double.TryParse(value, System.Globalization.NumberStyles.Any, CultureInfo.GetCultureInfo("pt-BR"), out result) &&
                // Then in neutral language
                !double.TryParse(value, System.Globalization.NumberStyles.Any, CultureInfo.InvariantCulture, out result))
            {
                result = defaultValue;
            }
            return result;
        }
    }
}


