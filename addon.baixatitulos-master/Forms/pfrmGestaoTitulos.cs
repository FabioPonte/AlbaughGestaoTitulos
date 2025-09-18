using Addon.AlbaughAgro.BaixaTitulos.Business;
using Addon.AlbaughAgro.BaixaTitulos.Helpers;
using SAPbobsCOM;
using SAPbouiCOM;
using Sps.CommonTools.Connections;
using Sps.CommonTools.Functions;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace Addon.AlbaughAgro.BaixaTitulos
{
    class pfrmGestaoTitulos : Sps.CommonTools.Interfaces.IForm
    {
        private ItemEvent _eventoItem;
        private string _sapDateFormat = String.Empty;
        private string _logRetornoCR = String.Empty;

        public struct DadosContasReceber
        {
            public DateTime DataVencimentoDebito;
            public string sSerial, sCodeTblUser;
            public int iTransType, iParcela, iDocEntry;
            public string sNumDoc;
            public string sCardCode, sCardName;
            public string sAcctBanco, sAccTransfJuros;
            public int iBPLID;
            public string sMensagem;
            public double dValorPago, dValorDesconto, dTaxa;
        }

        public pfrmGestaoTitulos(ItemEvent eventoItem)
        {
            _eventoItem = eventoItem;
        }
        public bool AppEvent()
        {
            throw new NotImplementedException();
        }

        public bool FormDataEvent()
        {
            throw new NotImplementedException();
        }

        public bool ItemEvent()
        {
            try
            {
                switch (_eventoItem.EventType)
                {
                    case BoEventTypes.et_ALL_EVENTS:
                        break;
                    case BoEventTypes.et_ITEM_PRESSED:
                        if (!_eventoItem.BeforeAction)
                        {
                            Form oForm = DiApiConnection.uiApplication.Forms.Item(_eventoItem.FormUID);

                            switch (_eventoItem.ItemUID)
                            {
                                case "btnImp":
                                    string fileFullPath;
                                    fileFullPath = Support.GetFileNameViaOfd("Csv|*.csv", @"C:\", "Selecione o arquivo", true);

                                    if (fileFullPath != String.Empty)
                                        DoImportData(oForm, fileFullPath);
                                    else
                                        return false;
                                    break;
                                case "btnListar":
                                    LoadGridTitulos(oForm);
                                    break;
                                case "btnOk":
                                    oForm.Close();
                                    break;
                                case "btnBaixar":
                                    BaixarTitulos(oForm);
                                    break;
                                case "btnRemov":
                                    RemoverTitulos(oForm);
                                    break;
                                case "btnAtuSta":
                                    AtualizarStatusTitulosLiquidados(oForm);
                                    break;
                            }
                        }
                        break;
                    case BoEventTypes.et_KEY_DOWN:
                        break;
                    case BoEventTypes.et_GOT_FOCUS:
                        break;
                    case BoEventTypes.et_LOST_FOCUS:
                        if (!_eventoItem.BeforeAction)
                        {
                            Form oForm = DiApiConnection.uiApplication.Forms.Item(_eventoItem.FormUID);
                            oForm.Freeze(true);

                            try
                            {
                                if (_eventoItem.ItemUID == "CardCode")
                                {
                                    if (oForm.DataSources.UserDataSources.Item("CardCode").Value == "")
                                        oForm.DataSources.UserDataSources.Item("CardName").Value = "";
                                }
                                else if (_eventoItem.ItemUID == "edtBanco")
                                {
                                    if (oForm.DataSources.UserDataSources.Item("edtBanco").Value == "")
                                        oForm.DataSources.UserDataSources.Item("edtBancNam").Value = "";
                                }
                            }
                            catch (Exception e)
                            {
                                throw new Exception(e.Message);
                            }
                            finally
                            {
                                oForm.Freeze(false);
                            }
                        }
                        break;
                    case BoEventTypes.et_COMBO_SELECT:
                        break;
                    case BoEventTypes.et_CLICK:
                        if (!_eventoItem.BeforeAction && _eventoItem.ItemUID == "grdTitulos" && _eventoItem.ColUID == "RowsHeader")
                        {
                            Form oForm = DiApiConnection.uiApplication.Forms.Item(_eventoItem.FormUID);
                            Grid grdTitulos = (Grid)oForm.Items.Item("grdTitulos").Specific;

                            oForm.Freeze(true);
                            try
                            {
                                if (_eventoItem.Row == -1)
                                {
                                    grdTitulos.Rows.SelectedRows.AddRange(0, grdTitulos.Rows.Count);
                                }

                                if (grdTitulos.Rows.SelectedRows.Count > 0)
                                {
                                    double vlBrutoSelecionado = 0;
                                    double vlLiquidoSelecionado = 0;
                                    double vlDescontoSelecionado = 0;

                                    for (int i = 0; i < grdTitulos.Rows.SelectedRows.Count; i++)
                                    {
                                        int linha = grdTitulos.Rows.SelectedRows.Item(i, SAPbouiCOM.BoOrderType.ot_SelectionOrder);
                                        int j = grdTitulos.GetDataTableRowIndex(linha);

                                        vlBrutoSelecionado += GetDouble(Convert.ToString(grdTitulos.DataTable.GetValue($@"{Cons.COL_VALORBRUTO}", j)), 0);
                                        vlLiquidoSelecionado += GetDouble(Convert.ToString(grdTitulos.DataTable.GetValue($@"{Cons.COL_VALORLIQ}", j)), 0);
                                        vlDescontoSelecionado += GetDouble(Convert.ToString(grdTitulos.DataTable.GetValue($@"{Cons.COL_DESCONTO}", j)), 0);//Convert.ToDouble(grdTitulos.DataTable.GetValue($@"{Cons.COL_VALORLIQ}", j), CultureInfo.InvariantCulture);
                                    }

                                    oForm.DataSources.UserDataSources.Item("edtQtdParc").Value = Convert.ToString(grdTitulos.Rows.SelectedRows.Count);
                                    oForm.DataSources.UserDataSources.Item("edtVlTotPa").Value = vlBrutoSelecionado.ToString();
                                    oForm.DataSources.UserDataSources.Item("edtVlTotLi").Value = vlLiquidoSelecionado.ToString();
                                    oForm.DataSources.UserDataSources.Item("edtVlTotDe").Value = vlDescontoSelecionado.ToString();
                                }
                            }
                            catch (Exception)
                            {
                                throw;
                            }
                            finally
                            {
                                oForm.Freeze(false);
                            }
                        }
                        break;
                    case BoEventTypes.et_DOUBLE_CLICK:
                        break;
                    case BoEventTypes.et_MATRIX_LINK_PRESSED:
                        if (_eventoItem.BeforeAction && _eventoItem.ItemUID == "grdTitulos" && _eventoItem.ColUID == $@"{Cons.COL_NUMNF}")
                        {
                            Form oForm = DiApiConnection.uiApplication.Forms.Item(_eventoItem.FormUID);

                            Grid grdTitulos = (Grid)oForm.Items.Item("grdTitulos").Specific;
                            int DTRowIndex = grdTitulos.GetDataTableRowIndex(_eventoItem.Row);
                            int DocEntry = (grdTitulos.DataTable.GetValue($@"{Cons.COL_NUMDOCSAP}", DTRowIndex) is null) ? 0 : grdTitulos.DataTable.GetValue($@"{Cons.COL_NUMDOCSAP}", DTRowIndex);

                            if (DocEntry > 0)
                                DiApiConnection.uiApplication.OpenForm(BoFormObjectEnum.fo_Invoice, "13", DocEntry.ToString());

                            return false;

                        }
                        break;
                    case BoEventTypes.et_MATRIX_COLLAPSE_PRESSED:
                        break;
                    case BoEventTypes.et_VALIDATE:
                        break;
                    case BoEventTypes.et_MATRIX_LOAD:
                        break;
                    case BoEventTypes.et_DATASOURCE_LOAD:
                        break;
                    case BoEventTypes.et_FORM_LOAD:
                        break;
                    case BoEventTypes.et_FORM_UNLOAD:
                        break;
                    case BoEventTypes.et_FORM_ACTIVATE:
                        break;
                    case BoEventTypes.et_FORM_DEACTIVATE:
                        break;
                    case BoEventTypes.et_FORM_CLOSE:
                        break;
                    case BoEventTypes.et_FORM_RESIZE:
                        break;
                    case BoEventTypes.et_FORM_KEY_DOWN:
                        break;
                    case BoEventTypes.et_FORM_MENU_HILIGHT:
                        break;
                    case BoEventTypes.et_PRINT:
                        break;
                    case BoEventTypes.et_PRINT_DATA:
                        break;
                    case BoEventTypes.et_EDIT_REPORT:
                        break;
                    case BoEventTypes.et_CHOOSE_FROM_LIST:
                        if (!_eventoItem.BeforeAction)
                        {
                            Form oForm = DiApiConnection.uiApplication.Forms.Item(_eventoItem.FormUID);
                            oForm.Freeze(true);

                            try
                            {
                                string code = "";
                                string name = "";

                                switch (_eventoItem.ItemUID)
                                {
                                    case "CardCode":

                                        code = "";
                                        name = "";

                                        Support.ChooseFromListValores(_eventoItem, out code, out name);

                                        oForm.DataSources.UserDataSources.Item("CardCode").Value = code;
                                        oForm.DataSources.UserDataSources.Item("CardName").Value = name;

                                        break;
                                    case "UserCode":
                                        code = "";
                                        name = "";

                                        Support.ChooseFromListValores(_eventoItem, out code, out name);

                                        if (!string.IsNullOrEmpty(code))
                                        {
                                            System.Data.DataTable dtUser = DiApiConnection.ExecuteSqlDataTable($@"SELECT TOP 1 USER_CODE, U_NAME FROM OUSR WHERE USERID = {code}");
                                            oForm.DataSources.UserDataSources.Item("UserCode").Value = Convert.ToString(dtUser.Rows[0]["USER_CODE"]);

                                        }
                                        else
                                        {
                                            oForm.DataSources.UserDataSources.Item("UserCode").Value = "";
                                        }

                                        break;

                                    case "edtBanco":
                                        code = "";
                                        name = "";

                                        Support.ChooseFromListValores(_eventoItem, out code, out name);
                                        oForm.DataSources.UserDataSources.Item("edtBanco").Value = code;
                                        oForm.DataSources.UserDataSources.Item("edtBancNam").Value = name;

                                        break;
                                    default:
                                        break;
                                }
                            }
                            catch (Exception e)
                            {
                                throw;
                            }
                            finally
                            {
                                oForm.Freeze(false);
                            }
                        }
                        break;
                    case BoEventTypes.et_RIGHT_CLICK:
                        break;
                    case BoEventTypes.et_MENU_CLICK:
                        break;
                    case BoEventTypes.et_FORM_DATA_ADD:
                        break;
                    case BoEventTypes.et_FORM_DATA_UPDATE:
                        break;
                    case BoEventTypes.et_FORM_DATA_DELETE:
                        break;
                    case BoEventTypes.et_FORM_DATA_LOAD:
                        break;
                    case BoEventTypes.et_PICKER_CLICKED:
                        break;
                    case BoEventTypes.et_GRID_SORT:
                        break;
                    case BoEventTypes.et_Drag:
                        break;
                    case BoEventTypes.et_FORM_DRAW:
                        break;
                    case BoEventTypes.et_UDO_FORM_BUILD:
                        break;
                    case BoEventTypes.et_UDO_FORM_OPEN:
                        break;
                    case BoEventTypes.et_B1I_SERVICE_COMPLETE:
                        break;
                    case BoEventTypes.et_FORMAT_SEARCH_COMPLETED:
                        break;
                    case BoEventTypes.et_PRINT_LAYOUT_KEY:
                        break;
                    case BoEventTypes.et_FORM_VISIBLE:
                        break;
                    default:
                        break;
                }

                return true;
            }
            catch (Exception Ex)
            {
                DiApiConnection.uiApplication.StatusBar.SetText("[SPS] " + Ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning); throw;
            }
        }

        public bool MenuEvent()
        {
            throw new NotImplementedException();
        }

        public bool PrintEvent()
        {
            throw new NotImplementedException();
        }

        public bool ProgressBarEvent()
        {
            throw new NotImplementedException();
        }

        public bool ReportDataEvent()
        {
            throw new NotImplementedException();
        }

        public bool RightClickEvent()
        {
            throw new NotImplementedException();
        }

        public bool StatusBarEvent()
        {
            throw new NotImplementedException();
        }
        public bool LayoutKeyInfo()
        {
            throw new NotImplementedException();
        }

        private void DoImportData(Form oForm, string fileFullPath)
        {
            try
            {
                oForm.Freeze(true);
                ImportLayout importLayout;
                if (LeValidaArquivo(oForm, out importLayout, fileFullPath))
                {
                    Grid grdTitulos = (Grid)oForm.Items.Item("grdTitulos").Specific;

                    if (importLayout.ImportData(grdTitulos))
                    {
                        StatusButtons(oForm, true);

                        ComboBox cboStatus = oForm.Items.Item("cboStatus").Specific;
                        cboStatus.Select("I", BoSearchKey.psk_ByValue);

                        DiApiConnection.uiApplication.MessageBox($"Arquivo importado com sucesso.");
                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Arquivo importado com sucesso",
                            BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                    }
                    else
                    {
                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Erro na importação do arquivo",
                            BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                        if (!importLayout.ErrorMessage.Equals(String.Empty))
                            DiApiConnection.uiApplication.MessageBox(importLayout.ErrorMessage);
                    }
                }
            }
            catch (Exception)
            {
                throw;
            }
            finally
            {
                oForm.Freeze(false);
            }
        }

        private bool LeValidaArquivo(Form oForm, out ImportLayout importLayout, string fileFullPath)
        {
            string fileName = Path.GetFileName(fileFullPath);
            ImportLayout.TipoLayout tipoLayout = ImportLayout.TipoLayout.Titulo;
            bool success = false;
            importLayout = new ImportLayout(fileName, fileFullPath, tipoLayout);

            try
            {
                success = importLayout.ReadFile();
            }
            catch (Exception e)
            {
                DiApiConnection.uiApplication.StatusBar.SetText("[SPS] " + e.Message, BoMessageTime.bmt_Medium, BoStatusBarMessageType.smt_Error);
                return false;
            }
            if (!success)
            {
                DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Arquivo não importado",
                    BoMessageTime.bmt_Medium, BoStatusBarMessageType.smt_Error);

                if (!importLayout.ErrorMessage.Equals(String.Empty))
                    DiApiConnection.uiApplication.MessageBox(importLayout.ErrorMessage);
                return false;
            }
            return true;
        }

        private void LoadGridTitulos(Form oForm)
        {
            oForm.Freeze(true);
            try
            {
                DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Carregando dados, aguarde ...", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);

                Grid grdTitulos = (Grid)oForm.Items.Item("grdTitulos").Specific;
                grdTitulos.DataTable = oForm.DataSources.DataTables.Item("DTTitulos");

                string query = "";
                string filtroTbl1 = "";
                string filtroTbl2 = "";
                FiltrosQuery(oForm, ref filtroTbl1, ref filtroTbl2);

                string dataVencimentoRealDe = oForm.DataSources.UserDataSources.Item("edtDTVeRD").Value;
                string dataVencimentoRealAte = oForm.DataSources.UserDataSources.Item("edtDTVeRA").Value;
                string dataLiquidacaoDe = oForm.DataSources.UserDataSources.Item("edtDtLiqD").Value;
                string dataLiquidacaoAte = oForm.DataSources.UserDataSources.Item("edtDtLiqA").Value;
                string dataImportacaoDe = oForm.DataSources.UserDataSources.Item("edtDtImpD").Value;
                string dataImportacaoAte = oForm.DataSources.UserDataSources.Item("edtDtImpA").Value;
                string cboStatus = oForm.DataSources.UserDataSources.Item("cboStatus").Value;


                if ((string.IsNullOrEmpty(dataVencimentoRealDe) || string.IsNullOrEmpty(dataVencimentoRealAte)) &&
                    string.IsNullOrEmpty(dataLiquidacaoDe) && string.IsNullOrEmpty(dataLiquidacaoAte) &&
                     string.IsNullOrEmpty(dataImportacaoDe) && string.IsNullOrEmpty(dataImportacaoAte))
                {
                    if (!cboStatus.Equals("I") && !cboStatus.Equals("Liq") && !cboStatus.Equals("O"))
                    {
                        query = $@"      SELECT 
                                      '' AS ""{Cons.COL_CODE}""      
	                                , OINV.""CardCode"" AS ""{Cons.COL_CARDCODE}""
	                                , OINV.""CardName"" AS ""{Cons.COL_CARDNAME}""
	                                , OINV.""DocEntry"" AS ""{Cons.COL_NUMDOCSAP}""
	                                , OINV.""Serial"" AS ""{Cons.COL_NUMNF}""
	                                , INV6.""InstlmntID"" AS ""{Cons.COL_PARCELA}""                      
                                    , CASE WHEN OBOE.""DueDate"" IS NULL THEN INV6.""DueDate"" ELSE OBOE.""DueDate"" END AS ""{Cons.COL_DTVENC}""                  
	                                , FORMAT(OINV.""DocTotal"", 'N', 'pt-BR') AS ""{Cons.COL_VALORBRUTO}""
	                                , FORMAT(OINV.""DiscSum"", 'N', 'pt-BR') AS ""{Cons.COL_DESCONTO}""
                                    , CASE WHEN OINV.""DocStatus"" = 'O'
                                        THEN FORMAT((OINV.""DocTotal"" - OINV.""PaidToDate""), 'N', 'pt-BR')
                                        ELSE FORMAT(OINV.""DocTotal"", 'N', 'pt-BR')
                                       END  AS ""{Cons.COL_VALORLIQ}""	                               
	                                , NULL AS ""{Cons.COL_DTVENCREAL}""
	                                , NULL AS ""{Cons.COL_PRAZO}""
	                                , NULL AS ""{Cons.COL_TAXA}""
	                                , OINV.""DocDate"" AS ""{Cons.COL_DTLANC}""
                                    , CASE WHEN ORCT.""BoeAbs"" IS NULL
                                        THEN OINV.""DocStatus""
                                        ELSE ORCT.""BoeStatus"" 
                                        END AS ""{Cons.COL_STATUS}""
                                    --, CASE WHEN ORCT.""BoeStatus"" = 'C'
                                     --   THEN ''
                                     --   ELSE DSC1.""AcctName"" 
                                     --   END AS  ""{Cons.COL_BANCO}""
                                    , DSC1.""AcctName""  AS  ""{Cons.COL_BANCO}""
                                    --, CASE WHEN ORCT.""BoeStatus"" = 'C'
                                    --    THEN ''
                                    --    ELSE DSC1.""GLAccount""
                                    --    END AS ""{Cons.COL_CCBANCO}"" 
                                    , DSC1.""GLAccount"" AS ""{Cons.COL_CCBANCO}"" 
                                    , '' AS ""{Cons.COL_CCDESC}""
                                    , OINV.""BPLId"" AS ""{Cons.COL_BPLID}""
	                                , OINV.""BPLName"" AS ""{Cons.COL_BPLNAME}""
	                                , OUSR.""USER_CODE"" AS ""{Cons.COL_USER}""
                                    , NULL  AS ""{Cons.COL_DTIMP}""
                                    , NULL  AS ""{Cons.COL_DTLIQ}""
                                    , ORCT_DESC.""TransId"" AS ""{Cons.COL_LCMDESC}""
                                    , ORCT.""DocEntry"" AS ""{Cons.COL_CONTRECEB}""
                                    , CASE WHEN (ORCT.""DocNum"" IS NULL OR ORCT.""DocNum"" = '')
                                           THEN ''
                                           WHEN (ORCT.""Canceled"" = 'Y' AND (ORCT_DESC.""DocNum"" IS NULL OR ORCT_DESC.""DocNum"" = ''))
                                           THEN 'Sim'
                                           WHEN (ORCT.""Canceled"" = 'Y' AND ORCT_DESC.""Canceled"" = 'Y')
                                           THEN 'Sim'
                                        ELSE
                                            'Não'                                            
                                        END AS ""{Cons.COL_CONTRECEBSTAT}""
	                                FROM OINV 
		                                INNER JOIN INV6
		                                ON INV6.""DocEntry"" = OINV.""DocEntry"" 
		                                LEFT JOIN (SELECT MAX(RCT2_2.""DocNum"") AS ""DocEntryCR"", RCT2_2.""InstId"", RCT2_2.""DocEntry"" AS ""DocEntryNF""
                                                            FROM ORCT ORCT_2
                                                            INNER JOIN RCT2 RCT2_2
                                                                ON RCT2_2.""DocNum"" = ORCT_2.""DocNum""
                                                            GROUP BY RCT2_2.""InstId"", RCT2_2.""DocEntry"") DOC
                                            ON DOC.""DocEntryNF"" = OINV.""DocEntry""
                                            AND DOC.""InstId"" = INV6.""InstlmntID""
                                        LEFT JOIN ORCT
                                            ON ORCT.""DocEntry"" = DOC.""DocEntryCR""
                                        LEFT JOIN ORCT ORCT_DESC
                                            ON ORCT_DESC.""DocEntry"" = ORCT.""U_SPS_CRDesconto""
                                        LEFT JOIN OJDT
        	                                ON OJDT.TransId = ORCT.TransId 
                                        LEFT JOIN OBOE
                                            ON OBOE.""BoeKey"" = ORCT.""BoeAbs""
                                        LEFT JOIN OUSR
                                            ON OUSR.""USERID"" = OINV.""UserSign""
                                        LEFT JOIN DSC1
                                            ON DSC1.""BankCode"" = OBOE.""BPBankCod""
                                            AND DSC1.""Branch"" = OBOE.""BPBankBrnc""
                                            AND DSC1.""Account"" = OBOE.""BPBankAct""
                                    WHERE OINV.""DocStatus"" = 'O' AND OINV.""CANCELED"" = 'N'
                                  " + filtroTbl1;
                    }
                    else if (cboStatus.Equals("O"))
                    {
                        query = $@"      SELECT 
                                      '' AS ""{Cons.COL_CODE}""      
	                                , OINV.""CardCode"" AS ""{Cons.COL_CARDCODE}""
	                                , OINV.""CardName"" AS ""{Cons.COL_CARDNAME}""
	                                , OINV.""DocEntry"" AS ""{Cons.COL_NUMDOCSAP}""
	                                , OINV.""Serial"" AS ""{Cons.COL_NUMNF}""
	                                , INV6.""InstlmntID"" AS ""{Cons.COL_PARCELA}""                      
                                    , CASE WHEN OBOE.""DueDate"" IS NULL THEN INV6.""DueDate"" ELSE OBOE.""DueDate"" END AS ""{Cons.COL_DTVENC}""                  
	                                , FORMAT(OINV.""DocTotal"", 'N', 'pt-BR') AS ""{Cons.COL_VALORBRUTO}""
	                                , FORMAT(OINV.""DiscSum"", 'N', 'pt-BR') AS ""{Cons.COL_DESCONTO}""
                                    , CASE WHEN OINV.""DocStatus"" = 'O'
                                        THEN FORMAT((OINV.""DocTotal"" - OINV.""PaidToDate""), 'N', 'pt-BR')
                                        ELSE FORMAT(OINV.""DocTotal"", 'N', 'pt-BR')
                                       END  AS ""{Cons.COL_VALORLIQ}""	 
	                                , NULL AS ""{Cons.COL_DTVENCREAL}""
	                                , NULL AS ""{Cons.COL_PRAZO}""
	                                , NULL AS ""{Cons.COL_TAXA}""
	                                , OINV.""DocDate"" AS ""{Cons.COL_DTLANC}""
                                    , OINV.""DocStatus"" AS ""{Cons.COL_STATUS}""
                                    , CASE WHEN ORCT.""BoeStatus"" = 'C'
                                        THEN ''
                                        ELSE DSC1.""AcctName"" 
                                        END AS  ""{Cons.COL_BANCO}""	                              	                                
                                    , CASE WHEN ORCT.""BoeStatus"" = 'C'
                                        THEN ''
                                        ELSE DSC1.""GLAccount""
                                        END AS ""{Cons.COL_CCBANCO}""                                 
                                    , '' AS ""{Cons.COL_CCDESC}""
                                    , OINV.""BPLId"" AS ""{Cons.COL_BPLID}""
	                                , OINV.""BPLName"" AS ""{Cons.COL_BPLNAME}""
	                                , OUSR.""USER_CODE"" AS ""{Cons.COL_USER}""
                                    , NULL  AS ""{Cons.COL_DTIMP}""
                                    , NULL  AS ""{Cons.COL_DTLIQ}""
                                    , OJDT.""U_SPS_LCMDesconto"" AS ""{Cons.COL_LCMDESC}""
                                    , ORCT.""DocEntry"" AS ""{Cons.COL_CONTRECEB}""
                                    , CASE WHEN (ORCT.""DocNum"" IS NULL OR ORCT.""DocNum"" = '')
                                           THEN ''
                                           WHEN (ORCT.""Canceled"" = 'Y' AND (ORCT_DESC.""DocNum"" IS NULL OR ORCT_DESC.""DocNum"" = ''))
                                           THEN 'Sim'
                                           WHEN (ORCT.""Canceled"" = 'Y' AND ORCT_DESC.""Canceled"" = 'Y')
                                           THEN 'Sim'
                                        ELSE
                                            'Não'                                            
                                        END AS ""{Cons.COL_CONTRECEBSTAT}""
	                                FROM OINV 
		                                INNER JOIN INV6
		                                ON INV6.""DocEntry"" = OINV.""DocEntry"" 
		                                LEFT JOIN (SELECT MAX(RCT2_2.""DocNum"") AS ""DocEntryCR"", RCT2_2.""InstId"", RCT2_2.""DocEntry"" AS ""DocEntryNF""
                                                            FROM ORCT ORCT_2
                                                            INNER JOIN RCT2 RCT2_2
                                                                ON RCT2_2.""DocNum"" = ORCT_2.""DocNum""
                                                            GROUP BY RCT2_2.""InstId"", RCT2_2.""DocEntry"") DOC
                                            ON DOC.""DocEntryNF"" = OINV.""DocEntry""
                                            AND DOC.""InstId"" = INV6.""InstlmntID""
                                        LEFT JOIN ORCT
                                            ON ORCT.""DocEntry"" = DOC.""DocEntryCR""
                                        LEFT JOIN ORCT ORCT_DESC
                                            ON ORCT_DESC.""DocEntry"" = ORCT.""U_SPS_CRDesconto""
                                        LEFT JOIN OJDT
        	                                ON OJDT.TransId = ORCT.TransId 
                                        LEFT JOIN OBOE
                                            ON OBOE.""BoeKey"" = ORCT.""BoeAbs""
                                        LEFT JOIN OUSR
                                            ON OUSR.""USERID"" = OINV.""UserSign""
                                        LEFT JOIN DSC1
                                            ON DSC1.""BankCode"" = OBOE.""BPBankCod""
                                            AND DSC1.""Branch"" = OBOE.""BPBankBrnc""
                                            AND DSC1.""Account"" = OBOE.""BPBankAct""
                                    WHERE OINV.""DocStatus"" = 'O' AND OINV.""CANCELED"" = 'N'
                                  " + filtroTbl1;

                    }

                    if (cboStatus.Equals(""))
                    {
                        query += " UNION ";
                    }
                }



                if (cboStatus.Equals("") || cboStatus.Equals("I") || cboStatus.Equals("Liq"))
                {
                    query += $@" SELECT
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
                                WHERE 1 = 1 " + filtroTbl2;
                }


                DataTable oDataTable = grdTitulos.DataTable;
                oDataTable.ExecuteQuery(query);

                FormatGrid(grdTitulos);

                string codCliente = Convert.ToString(grdTitulos.DataTable.GetValue($@"{Cons.COL_CARDCODE}", 0));

                if (oDataTable.Rows.Count == 1 && string.IsNullOrEmpty(codCliente))
                    grdTitulos.DataTable.Rows.Remove(0);

                ClearTitulosSelecionados(oForm);

                DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Dados carregados com sucesso", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
            }
            catch (Exception)
            {
                throw;
            }
            finally
            {
                oForm.Freeze(false);
            }
        }

        private static void FiltrosQuery(Form oForm, ref string filtroTbl1, ref string filtroTbl2)
        {
            string cardCode = oForm.DataSources.UserDataSources.Item("CardCode").Value;
            string userCode = oForm.DataSources.UserDataSources.Item("UserCode").Value;
            string numDocSAP = oForm.DataSources.UserDataSources.Item("edtNDocSAP").Value;
            string numNF = oForm.DataSources.UserDataSources.Item("edtNumNF").Value;
            string banco = oForm.DataSources.UserDataSources.Item("edtBanco").Value;
            string status = oForm.DataSources.UserDataSources.Item("cboStatus").Value;
            string dataLancamentoDe = oForm.DataSources.UserDataSources.Item("edtDtLancD").Value;
            string dataVencimentoDe = oForm.DataSources.UserDataSources.Item("edtDtVencD").Value;
            string dataVencimentoRealDe = oForm.DataSources.UserDataSources.Item("edtDTVeRD").Value;
            string dataLiquidacaoDe = oForm.DataSources.UserDataSources.Item("edtDtLiqD").Value;
            string dataImportacaoDe = oForm.DataSources.UserDataSources.Item("edtDtImpD").Value;
            string dataLancamentoAte = oForm.DataSources.UserDataSources.Item("edtDtLancA").Value;
            string dataVencimentoAte = oForm.DataSources.UserDataSources.Item("edtDtVencA").Value;
            string dataVencimentoRealAte = oForm.DataSources.UserDataSources.Item("edtDTVeRA").Value;
            string dataLiquidacaoAte = oForm.DataSources.UserDataSources.Item("edtDtLiqA").Value;
            string dataImportacaoAte = oForm.DataSources.UserDataSources.Item("edtDtImpA").Value;

            if (!string.IsNullOrEmpty(status))
            {
                if (status == "O")
                {
                    filtroTbl1 += $@" AND OINV.""DocStatus"" = '{status}' ";
                }
                else if (status == "G")
                {
                    filtroTbl1 += $@" AND ORCT.""BoeStatus"" = '{status}' ";
                }
                else
                {
                    filtroTbl1 += $@" AND ORCT.""BoeStatus"" = '{status}' ";
                    filtroTbl2 += $@" AND GT.""U_Status"" = '{status}' ";

                    if (status == "C")
                    {
                        filtroTbl1 += $@" AND DOC.""InstId"" = 1 ";
                        filtroTbl2 += $@" AND GT.""U_Parcela"" = 1 ";
                    }
                }
            }
            else
            {
                filtroTbl2 += $@" AND (GT.""U_Status"" = 'I' OR GT.""U_Status"" = 'Liq') ";
            }

            if (!string.IsNullOrEmpty(cardCode))
            {
                filtroTbl1 += $@" AND OINV.""CardCode"" = '{cardCode}' ";
                filtroTbl2 += $@" AND GT.""U_CardCode"" = '{cardCode}' ";
            }

            if (!string.IsNullOrEmpty(numDocSAP))
            {
                filtroTbl1 += $@" AND OINV.""DocEntry"" = '{numDocSAP}' ";
                filtroTbl2 += $@" AND GT.""U_NumDocSAP"" = '{numDocSAP}' ";
            }

            if (!string.IsNullOrEmpty(numNF))
            {
                filtroTbl1 += $@" AND OINV.""Serial"" = '{numNF}' ";
                filtroTbl2 += $@" AND GT.""U_NumNF"" = '{numNF}' ";
            }

            if (!string.IsNullOrEmpty(banco))
            {
                filtroTbl1 += $@" AND DSC1.""GLAccount"" = '{banco}' ";
                filtroTbl2 += $@" AND GT.""U_CCBanco"" = '{banco}' ";
            }

            if (!string.IsNullOrEmpty(userCode))
            {
                filtroTbl1 += $@" AND OUSR.""USER_CODE"" = '{userCode}' ";
                filtroTbl2 += $@" AND GT.""U_Usuario"" = '{userCode}' ";
            }

            FiltroDatas(ref filtroTbl1, ref filtroTbl2, ref dataVencimentoDe, ref dataVencimentoAte, $@"OBOE.""DueDate""", $@"GT.""U_DataVencto""");
            FiltroDatas(ref filtroTbl1, ref filtroTbl2, ref dataLancamentoDe, ref dataLancamentoAte, $@"OINV.""DocDate""", $@"GT.""U_DataOperacao""");
            FiltroDatas(ref filtroTbl1, ref filtroTbl2, ref dataVencimentoRealDe, ref dataVencimentoRealAte, "", $@"GT.""U_DataVenctoReal""");
            FiltroDatas(ref filtroTbl1, ref filtroTbl2, ref dataLiquidacaoDe, ref dataLiquidacaoAte, "", $@"GT.""U_DataLiquidacao""");
            FiltroDatas(ref filtroTbl1, ref filtroTbl2, ref dataImportacaoDe, ref dataImportacaoAte, "", $@"GT.""U_DataImportacao""");

            if (status == "Liq")
            {
                Item btnRemov = oForm.Items.Item("btnRemov");
                btnRemov.Enabled = false;
            }
            else
                StatusButtons(oForm, true);
        }

        private static void FiltroDatas(ref string filtroTbl1, ref string filtroTbl2, ref string dataDe, ref string dataAte, string campoTbl1, string campoTbl2)
        {
            if (dataDe != "")
                dataDe = DateTime.ParseExact(dataDe, "dd/MM/yyyy", CultureInfo.InvariantCulture).ToString("yyyyMMdd");

            if (dataAte != "")
                dataAte = DateTime.ParseExact(dataAte, "dd/MM/yyyy", CultureInfo.InvariantCulture).ToString("yyyyMMdd");

            if (dataDe != "" && dataAte == "")
            {
                if (!string.IsNullOrEmpty(campoTbl1))
                    filtroTbl1 += string.Format($@" AND  {campoTbl1} >= '{dataDe}'");

                filtroTbl2 += string.Format($@" AND {campoTbl2} >= '{dataAte}'");
            }

            else if (dataDe == "" && dataAte != "")
            {
                if (!string.IsNullOrEmpty(campoTbl1))
                    filtroTbl1 += string.Format($@" AND {campoTbl1} <= '{dataDe}'");

                filtroTbl2 += string.Format($@" AND {campoTbl2} <= '{dataAte}'");
            }
            else if (dataDe != "" && dataAte != "")
            {
                if (!string.IsNullOrEmpty(campoTbl1))
                    filtroTbl1 += string.Format($@" AND {campoTbl1} >= '{dataDe}' AND {campoTbl1} <= '{dataAte}'");

                filtroTbl2 += string.Format($@" AND {campoTbl2} >= '{dataDe}' AND {campoTbl2} <= '{dataAte}'");
            }
        }

        public static void FormatGrid(Grid grdTitulos)
        {
            grdTitulos.Columns.Item($@"{Cons.COL_CARDCODE}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_CARDNAME}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_NUMDOCSAP}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_NUMNF}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_PARCELA}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_DTVENC}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_VALORBRUTO}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_DESCONTO}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_VALORLIQ}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_DTVENCREAL}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_PRAZO}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_TAXA}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_DTLANC}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_STATUS}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_BANCO}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_CCBANCO}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_CCDESC}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_BPLNAME}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_USER}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_LCMDESC}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_CONTRECEB}").TitleObject.Sortable = true;
            grdTitulos.Columns.Item($@"{Cons.COL_CONTRECEBSTAT}").TitleObject.Sortable = true;

            grdTitulos.Columns.Item($@"{Cons.COL_NUMDOCSAP}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_NUMNF}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_PARCELA}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_DTVENC}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_VALORBRUTO}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_DESCONTO}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_VALORLIQ}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_DTVENCREAL}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_PRAZO}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_TAXA}").RightJustified = true;
            grdTitulos.Columns.Item($@"{Cons.COL_DTLANC}").RightJustified = true;

            grdTitulos.Columns.Item($@"{Cons.COL_CODE}").Visible = false;
            grdTitulos.Columns.Item($@"{Cons.COL_BPLID}").Visible = false;

            (((EditTextColumn)(grdTitulos.Columns.Item($@"{Cons.COL_CARDCODE}")))).LinkedObjectType = "2";
            (((EditTextColumn)(grdTitulos.Columns.Item($@"{Cons.COL_NUMDOCSAP}")))).LinkedObjectType = "13";
            (((EditTextColumn)(grdTitulos.Columns.Item($@"{Cons.COL_CCBANCO}")))).LinkedObjectType = "1";
            (((EditTextColumn)(grdTitulos.Columns.Item($@"{Cons.COL_CCDESC}")))).LinkedObjectType = "1";
            (((EditTextColumn)(grdTitulos.Columns.Item($@"{Cons.COL_NUMNF}")))).LinkedObjectType = "13";
            (((EditTextColumn)(grdTitulos.Columns.Item($@"{Cons.COL_LCMDESC}")))).LinkedObjectType = "30";
            (((EditTextColumn)(grdTitulos.Columns.Item($@"{Cons.COL_CONTRECEB}")))).LinkedObjectType = "24";

            grdTitulos.Columns.Item($@"{Cons.COL_STATUS}").Type = BoGridColumnType.gct_ComboBox;
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).DisplayType = BoComboDisplayType.cdt_Description;
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("", "");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("C", "Cancelado");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("D", "Depositado");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("F", "Falhou");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("G", "Gerado");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("L", "Encerrado");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("Liq", "Liquidado");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("P", "Pago");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("S", "Enviado");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("I", "Importado");
            ((ComboBoxColumn)grdTitulos.Columns.Item($@"{Cons.COL_STATUS}")).ValidValues.Add("O", "Aberto");

            grdTitulos.AutoResizeColumns();
        }

        private void BaixarTitulos(Form oForm)
        {
            try
            {
                Grid grdTitulos = (Grid)oForm.Items.Item("grdTitulos").Specific;

                if (grdTitulos.Rows.SelectedRows.Count > 0)
                {
                    string msgAviso = "";
                    string msgConfirmacao = "";
                    bool baixados = false;
                    string edtDtBaixa = oForm.DataSources.UserDataSources.Item("edtDtBaixa").Value;

                    if (string.IsNullOrEmpty(edtDtBaixa))
                    {
                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Obrigatório informar a Data baixa para baixar o título"
                                                , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);
                        DiApiConnection.uiApplication.MessageBox("[SPS] Obrigatório informar a Data baixa para baixar o título");
                        return;
                    }

                    if (grdTitulos.Rows.SelectedRows.Count == 1)
                    {
                        msgAviso = "Deseja baixar o título selecionado ? Apenas títulos com status Importado podem ser baixados.";
                        msgConfirmacao = "Título baixado com sucesso";
                    }
                    else
                    {
                        msgAviso = "Deseja baixar os títulos selecionados ? Apenas títulos com status Importado serão baixados.";
                        msgConfirmacao = "Títulos baixados com sucesso";
                    }

                    if (DiApiConnection.uiApplication.MessageBox(msgAviso, 1, "Sim", "Não") != 1)
                        return;

                    oForm.Freeze(true);

                    DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Processando dados, aguarde...",
                      BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);

                    for (int i = 0; i < grdTitulos.Rows.SelectedRows.Count; i++)
                    {
                        int linhaGrid = grdTitulos.Rows.SelectedRows.Item(i, BoOrderType.ot_SelectionOrder);
                        int linhaDT = grdTitulos.GetDataTableRowIndex(linhaGrid);

                        string status = grdTitulos.DataTable.GetValue($@"{Cons.COL_STATUS}", linhaDT).ToString();

                        if (status == "I")
                        {
                            string codeUserTbl = grdTitulos.DataTable.GetValue($@"{Cons.COL_CODE}", linhaDT).ToString();
                            string dataVencimento = grdTitulos.DataTable.GetValue($@"{Cons.COL_DTVENC}", linhaDT).ToString();
                            string bplId = grdTitulos.DataTable.GetValue($@"{Cons.COL_BPLID}", linhaDT).ToString();
                            string numDoc = grdTitulos.DataTable.GetValue($@"{Cons.COL_NUMDOCSAP}", linhaDT).ToString();
                            string parcela = grdTitulos.DataTable.GetValue($@"{Cons.COL_PARCELA}", linhaDT).ToString();
                            string cardCode = grdTitulos.DataTable.GetValue($@"{Cons.COL_CARDCODE}", linhaDT).ToString();
                            string cardName = grdTitulos.DataTable.GetValue($@"{Cons.COL_CARDNAME}", linhaDT).ToString();
                            string numNF = grdTitulos.DataTable.GetValue($@"{Cons.COL_NUMNF}", linhaDT).ToString();
                            string valorPago = grdTitulos.DataTable.GetValue($@"{Cons.COL_VALORLIQ}", linhaDT).ToString();
                            string contaBanco = grdTitulos.DataTable.GetValue($@"{Cons.COL_CCBANCO}", linhaDT).ToString();
                            string contaJuros = grdTitulos.DataTable.GetValue($@"{Cons.COL_CCDESC}", linhaDT).ToString();
                            string valorJuros = grdTitulos.DataTable.GetValue($@"{Cons.COL_DESCONTO}", linhaDT).ToString();
                            string taxaJuros = grdTitulos.DataTable.GetValue($@"{Cons.COL_TAXA}", linhaDT).ToString();

                            DadosContasReceber dadosCR = new DadosContasReceber();
                            dadosCR.DataVencimentoDebito = Convert.ToDateTime(dataVencimento);
                            dadosCR.iBPLID = Convert.ToInt32(bplId);
                            dadosCR.iDocEntry = Convert.ToInt32(numDoc);
                            dadosCR.iParcela = Convert.ToInt32(parcela.Substring(0, 1));
                            dadosCR.iTransType = 13;
                            dadosCR.sAcctBanco = contaBanco;
                            dadosCR.sAccTransfJuros = contaJuros;
                            dadosCR.sCardCode = cardCode;
                            dadosCR.sCardName = cardName;
                            dadosCR.sSerial = numNF;
                            dadosCR.sNumDoc = numDoc;
                            dadosCR.dValorPago = GetDouble(valorPago, 0);
                            dadosCR.dValorDesconto = GetDouble(valorJuros, 0);
                            dadosCR.dTaxa = Convert.ToDouble(taxaJuros.Replace(",", "."), CultureInfo.InvariantCulture);
                            dadosCR.sCodeTblUser = codeUserTbl;

                            if (ContasReceber(oForm, dadosCR))
                                baixados = true;
                            else
                            {
                                DiApiConnection.uiApplication.StatusBar.SetText("[SPS] " + _logRetornoCR + ". Aguarde o processamento dos títulos."
                                        , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);
                            }

                        }
                    }

                    if (baixados)
                    {
                        LoadGridTitulos(oForm);
                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] " + msgConfirmacao
                                    , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                    }
                    else
                    {
                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Falha ao baixar os títulos."
                                 , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                    }
                }
                else
                {
                    DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Selecione pelo menos um título para baixar"
                            , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }
            catch (Exception e)
            {
                throw new Exception(e.Message);
            }
            finally
            {
                oForm.Freeze(false);
            }
        }

        private void RemoverTitulos(Form oForm)
        {
            try
            {
                Grid grdTitulos = (Grid)oForm.Items.Item("grdTitulos").Specific;

                if (grdTitulos.Rows.SelectedRows.Count > 0)
                {
                    string msgAviso = "";
                    string msgConfirmacao = "";
                    bool removidos = false;
                    string query = "BEGIN ";

                    if (grdTitulos.Rows.SelectedRows.Count == 1)
                    {
                        msgAviso = "Deseja remover o título selecionado ? Apenas títulos com status Importado podem ser removidos.";
                        msgConfirmacao = "Título removido com sucesso";
                    }
                    else
                    {
                        msgAviso = "Deseja remover os títulos selecionados ? Apenas títulos com status Importado serão removidos.";
                        msgConfirmacao = "Títulos removidos com sucesso";
                    }

                    if (DiApiConnection.uiApplication.MessageBox(msgAviso, 1, "Sim", "Não") != 1)
                        return;

                    oForm.Freeze(true);

                    for (int i = 0; i < grdTitulos.Rows.SelectedRows.Count; i++)
                    {
                        int linhaGrid = grdTitulos.Rows.SelectedRows.Item(i, BoOrderType.ot_SelectionOrder);
                        int linhaDT = grdTitulos.GetDataTableRowIndex(linhaGrid);

                        string status = grdTitulos.DataTable.GetValue($@"{Cons.COL_STATUS}", linhaDT).ToString();

                        if (status == "I")
                        {
                            string code = grdTitulos.DataTable.GetValue($@"{Cons.COL_CODE}", linhaDT).ToString();
                            query += $@" DELETE FROM ""@SPS_GESTAOTITULOS"" WHERE ""Code"" = '{code}'; ";

                            removidos = true;
                        }
                    }

                    if (removidos)
                    {
                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Gravando dados, aguarde...",
                             BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);

                        query += " END;";
                        DiApiConnection.ExecuteSqlScalar(query);

                        LoadGridTitulos(oForm);

                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] " + msgConfirmacao
                                    , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                    }
                    else
                    {
                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Não é possível remover títulos com status diferente de Importado"
                                , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                        return;
                    }
                }
                else
                {
                    DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Selecione pelo menos um título para remover"
                            , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }
            catch (Exception e)
            {
                throw new Exception(e.Message);
            }
            finally
            {
                oForm.Freeze(false);
            }
        }

        public static void StatusButtons(Form oForm, bool status = true)
        {
            Item btnRemov = oForm.Items.Item("btnRemov");
            Item btnBaixar = oForm.Items.Item("btnBaixar");
            Item btnAtuSta = oForm.Items.Item("btnAtuSta");

            btnRemov.Enabled = status;
            btnBaixar.Enabled = status;
            btnAtuSta.Enabled = status;
        }

        private bool ContasReceber(Form oForm, DadosContasReceber oDadosCR)
        {
            try
            {
                string sQuery = "";
                string lcmDesconto = "0";
                string crPrincipal = "0";
                string crDesconto = "0";
                bool hasCRDesconto = false;
                int ret = 0;
                string edtDtBaixa = oForm.DataSources.UserDataSources.Item("edtDtBaixa").Value;
                DateTime today = DateTime.Today;
                DateTime.TryParse(edtDtBaixa, out DateTime dataBaixa);//DateTime.Today;

                sQuery = string.Format($@"SELECT TOP 1 T0.""DocEntry"", T0.""DocStatus"" FROM OINV T0 WHERE T0.""DocEntry"" = {oDadosCR.iDocEntry}");


                System.Data.DataTable oDataInstallments = DiApiConnection.ExecuteSqlDataTable(sQuery);

                if (oDataInstallments.Rows.Count == 0)
                {
                    _logRetornoCR = string.Format($@"Não foram encontrados pagamentos para o titulo. Nº doc sap: {oDadosCR.iDocEntry}, Nº NF: {oDadosCR.sSerial}");
                    return false;
                }

                if (oDataInstallments.Rows.Count > 0)
                {
                    if (Convert.ToString(oDataInstallments.Rows[0]["DocStatus"]) == "C")
                    {
                        _logRetornoCR += string.Format($@"Contas a Receber já está encerrado. Nº doc sap: {oDadosCR.iDocEntry}, Nº NF: {oDadosCR.sSerial}");
                        return false;
                    }

                }

                string queryDadosBoleto = $@"SELECT TOP 1 	 OBOE.""BoeNum"" 
	                                        ,OBOE.""PmntDate""
	                                        ,OBOE.""DueDate""
	                                        ,OBOE.""BPBankCtr""
	                                        ,OBOE.""BPBankCod""
	                                        ,OBOE.""BPBankAct""
	                                        ,OBOE.""BPBankBrnc""
                                            ,OBOE.""BoeStatus""
                                            ,ORCT.""TransId""
                                            FROM ORCT
                                                INNER JOIN RCT2
                                                    ON RCT2.""DocNum"" = ORCT.""DocNum""
                                                INNER JOIN OBOE
                                                    ON OBOE.""BoeKey"" = ORCT.""BoeAbs""
                                                INNER JOIN OINV
                                                    ON OINV.""DocEntry"" = RCT2.""DocEntry""
                                                INNER JOIN INV6
                                                    ON INV6.""DocEntry"" = OINV.""DocEntry""
                                                    AND INV6.""InstlmntID"" = RCT2.""InstId""
                                            WHERE 
                                                OINV.""DocEntry"" = {oDadosCR.iDocEntry} AND 
                                                OINV.""Serial"" = {oDadosCR.sSerial} AND
                                                INV6.""InstlmntID"" = {oDadosCR.iParcela} AND
                                                (OBOE.""BoeStatus"" = 'G' OR OBOE.""BoeStatus"" = 'D') ";
                System.Data.DataTable dtDadosBoleto = DiApiConnection.ExecuteSqlDataTable(queryDadosBoleto);

                if (dtDadosBoleto.Rows.Count > 0)
                {
                    #region QUITAÇÃO DE BOLETO
                    string lcm = Convert.ToString(dtDadosBoleto.Rows[0]["TransId"]);

                    int.TryParse(lcm, out int iLcm);

                    if (iLcm > 0)
                    {
                        _logRetornoCR = string.Format($@"O titulo já foi quitado. Nº doc sap: {oDadosCR.iDocEntry}, Nº NF: {oDadosCR.sSerial}, Parcela: {oDadosCR.iParcela}, LCM Trans. No.: {lcm}");
                        return false;
                    }

                    DiApiConnection.diCompany.StartTransaction();

                    try
                    {
                        string boeNum = Convert.ToString(dtDadosBoleto.Rows[0]["BoeNum"]);
                        string boeStatus = Convert.ToString(dtDadosBoleto.Rows[0]["BoeStatus"]);
                        string strPostingDate = Convert.ToString(dtDadosBoleto.Rows[0]["PmntDate"]);
                        string strDuegDate = Convert.ToString(dtDadosBoleto.Rows[0]["DueDate"]);
                        string bankCountry = Convert.ToString(dtDadosBoleto.Rows[0]["BPBankCtr"]);
                        string bankCode = Convert.ToString(dtDadosBoleto.Rows[0]["BPBankCod"]);
                        string bankConta = Convert.ToString(dtDadosBoleto.Rows[0]["BPBankAct"]);
                        string bankAgencia = Convert.ToString(dtDadosBoleto.Rows[0]["BPBankBrnc"]);

                        DateTime postingDate = DateTime.ParseExact(strPostingDate, "dd/MM/yyyy hh:mm:ss", CultureInfo.InstalledUICulture);
                        DateTime dueDate = DateTime.ParseExact(strDuegDate, "dd/MM/yyyy hh:mm:ss", CultureInfo.InstalledUICulture);

                        if (boeStatus.Equals("G"))
                        {
                            BillOfExchangeTransaction oBilofExchange = (BillOfExchangeTransaction)DiApiConnection.diCompany.GetBusinessObject(BoObjectTypes.oBillOfExchangeTransactions);

                            oBilofExchange.StatusFrom = BoBOTFromStatus.btfs_Generated;
                            oBilofExchange.StatusTo = BoBOTToStatus.btts_Deposit;
                            oBilofExchange.PostingDate = postingDate;
                            oBilofExchange.TaxDate = postingDate;

                            oBilofExchange.Deposits.BankAccount = bankCode;
                            oBilofExchange.Deposits.BankBranch = bankAgencia;
                            oBilofExchange.Deposits.BankCountry = bankCountry;
                            oBilofExchange.Deposits.BankDepositAccount = bankConta;
                            oBilofExchange.Deposits.PostingType = BoDepositPostingTypes.dpt_Collection;

                            oBilofExchange.Lines.Add();
                            oBilofExchange.Lines.SetCurrentLine(0);
                            oBilofExchange.Lines.BillOfExchangeNo = Convert.ToInt32(boeNum);
                            oBilofExchange.Lines.BillOfExchangeType = BoBOETypes.bobt_Incoming;

                            ret = oBilofExchange.Add();
                        }

                        if (ret != 0)
                        {
                            if (DiApiConnection.diCompany.InTransaction)
                                DiApiConnection.diCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);

                            _logRetornoCR = (string.Format($@"Falha ao gerar o recebimentoda da parcela {oDadosCR.iParcela} da NF {oDadosCR.sSerial}, Nº doc SAP {oDadosCR.iDocEntry}. Erro: {DiApiConnection.diCompany.GetLastErrorDescription()}"));
                            return false;

                        }
                        else
                        {
                            BillOfExchangeTransaction oBilofExchange2 = (BillOfExchangeTransaction)DiApiConnection.diCompany.GetBusinessObject(BoObjectTypes.oBillOfExchangeTransactions);

                            oBilofExchange2.StatusFrom = BoBOTFromStatus.btfs_Deposited;
                            oBilofExchange2.StatusTo = BoBOTToStatus.btts_Paid;
                            oBilofExchange2.PostingDate = postingDate;
                            oBilofExchange2.TaxDate = postingDate;

                            oBilofExchange2.Lines.Add();
                            oBilofExchange2.Lines.SetCurrentLine(0);
                            oBilofExchange2.Lines.BillOfExchangeNo = Convert.ToInt32(boeNum);
                            oBilofExchange2.Lines.BillOfExchangeType = BoBOETypes.bobt_Incoming;

                            ret = oBilofExchange2.Add();

                            if (ret != 0)
                            {

                                if (DiApiConnection.diCompany.InTransaction)
                                    DiApiConnection.diCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);

                                _logRetornoCR = (string.Format($@"Falha ao gerar o recebimentoda da parcela {oDadosCR.iParcela} da NF {oDadosCR.sSerial}, Nº doc SAP {oDadosCR.iDocEntry}. Erro: {DiApiConnection.diCompany.GetLastErrorDescription()}"));
                                return false;
                            }
                            else
                            {
                                string boePrincipalDocEntry = DiApiConnection.diCompany.GetNewObjectKey();

                                object docnumCR = DiApiConnection.ExecuteSqlScalar($@"SELECT TOP 1 OJDT.""BaseRef"" 
                                                                                        FROM OBOT
                                                                                        INNER JOIN OJDT
                                                                                        ON OJDT.""TransId"" = OBOT.""TransId""
                                                                                        WHERE OBOT.""AbsEntry"" = {boePrincipalDocEntry}");
                                if (!(docnumCR is null))
                                    crPrincipal = docnumCR.ToString();

                                if (oDadosCR.dValorDesconto > 0)
                                {
                                    JournalEntries oJournalEntries = (JournalEntries)DiApiConnection.diCompany.GetBusinessObject(BoObjectTypes.oJournalEntries);

                                    string sJournalRemarks = string.Format($@"Pg NF {oDadosCR.sSerial}-{oDadosCR.iParcela} PN {oDadosCR.sCardCode}");
                                    if (sJournalRemarks.Length > 50)
                                        sJournalRemarks = sJournalRemarks.Substring(0, 50);

                                    oJournalEntries.DueDate = dueDate;
                                    oJournalEntries.TaxDate = dataBaixa;
                                    oJournalEntries.ReferenceDate = dataBaixa;
                                    oJournalEntries.Memo = sJournalRemarks;

                                    oJournalEntries.Lines.Add();
                                    oJournalEntries.Lines.SetCurrentLine(0);

                                    oJournalEntries.Lines.ShortName = oDadosCR.sAccTransfJuros;
                                    oJournalEntries.Lines.AccountCode = oDadosCR.sAccTransfJuros;
                                    oJournalEntries.Lines.Credit = 0;
                                    oJournalEntries.Lines.Debit = oDadosCR.dValorDesconto;
                                    oJournalEntries.Lines.TaxDate = dataBaixa;
                                    oJournalEntries.Lines.BPLID = oDadosCR.iBPLID;
                                    oJournalEntries.Lines.LineMemo = sJournalRemarks;

                                    oJournalEntries.Lines.Add();
                                    oJournalEntries.Lines.SetCurrentLine(1);

                                    oJournalEntries.Lines.ShortName = oDadosCR.sAcctBanco;
                                    oJournalEntries.Lines.AccountCode = oDadosCR.sAcctBanco;
                                    oJournalEntries.Lines.Credit = oDadosCR.dValorDesconto;
                                    oJournalEntries.Lines.Debit = 0;
                                    oJournalEntries.Lines.TaxDate = dataBaixa;
                                    oJournalEntries.Lines.BPLID = oDadosCR.iBPLID;
                                    oJournalEntries.Lines.LineMemo = sJournalRemarks;

                                    ret = oJournalEntries.Add();

                                    if (ret != 0)
                                    {
                                        if (DiApiConnection.diCompany.InTransaction)
                                            DiApiConnection.diCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);

                                        _logRetornoCR = (string.Format($@"Falha ao gerar o recebimentoda da parcela {oDadosCR.iParcela} da NF {oDadosCR.sSerial}, Nº doc SAP {oDadosCR.iDocEntry}. Erro: {DiApiConnection.diCompany.GetLastErrorDescription()}"));
                                        return false;
                                    }
                                    else
                                    {
                                        lcmDesconto = DiApiConnection.diCompany.GetNewObjectKey();

                                        string query = $@"UPDATE OJDT SET ""U_SPS_LCMDesconto"" = {lcmDesconto} WHERE ""TransId"" = (SELECT TOP 1 ""TransId"" FROM OBOT WHERE ""AbsEntry"" = {boePrincipalDocEntry})";
                                        DiApiConnection.ExecuteSqlScalar(query);
                                    }
                                }
                            }
                        }
                    }
                    catch (Exception e)
                    {
                        if (DiApiConnection.diCompany.InTransaction)
                            DiApiConnection.diCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                        throw new Exception(e.Message);
                    }
                    #endregion QUITAÇÃO POR BOLETO
                }
                else
                {
                    #region QUITAÇÃO POR TRASNFERÊNCIA BANCÁRIA

                    try
                    {
                        DiApiConnection.diCompany.StartTransaction();

                        ret = 0;

                        if (oDadosCR.dValorDesconto > 0)
                        {
                            hasCRDesconto = true;

                            string sJournalRemarksDesconto = string.Format($@"Pg Desconto NF {oDadosCR.sSerial}-{oDadosCR.iParcela} PN {oDadosCR.sCardCode}");
                            if (sJournalRemarksDesconto.Length > 50)
                                sJournalRemarksDesconto = sJournalRemarksDesconto.Substring(0, 50);

                            Payments oPagamentoDesconto = (Payments)DiApiConnection.diCompany.GetBusinessObject(BoObjectTypes.oIncomingPayments);

                            oPagamentoDesconto.CardCode = oDadosCR.sCardCode;
                            oPagamentoDesconto.JournalRemarks = sJournalRemarksDesconto;
                            oPagamentoDesconto.Invoices.SetCurrentLine(0);
                            oPagamentoDesconto.DocDate = dataBaixa;
                            oPagamentoDesconto.TransferDate = dataBaixa;//oDadosCR.DataVencimentoDebito;
                            oPagamentoDesconto.DueDate = oDadosCR.DataVencimentoDebito;

                            oPagamentoDesconto.Invoices.InvoiceType = (BoRcptInvTypes)oDadosCR.iTransType;
                            oPagamentoDesconto.Invoices.DocEntry = oDadosCR.iDocEntry;
                            oPagamentoDesconto.Invoices.SumApplied = oDadosCR.dValorDesconto;
                            oPagamentoDesconto.TransferSum = oDadosCR.dValorDesconto;
                            oPagamentoDesconto.Invoices.SumApplied = oDadosCR.dValorDesconto;
                            oPagamentoDesconto.BankChargeAmount = 0;
                            oPagamentoDesconto.TransferAccount = oDadosCR.sAccTransfJuros;
                            oPagamentoDesconto.BPLID = oDadosCR.iBPLID;

                            ret = oPagamentoDesconto.Add();
                        }



                        if (ret != 0)
                        {
                            if (DiApiConnection.diCompany.InTransaction)
                                DiApiConnection.diCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);

                            _logRetornoCR = (string.Format($@"Falha ao gerar o recebimentoda da parcela {oDadosCR.iParcela} da NF {oDadosCR.sSerial}, Nº doc SAP {oDadosCR.iDocEntry}. Erro: {DiApiConnection.diCompany.GetLastErrorDescription()}"));
                            return false;
                        }
                        else
                        {
                            if (hasCRDesconto)
                                crDesconto = DiApiConnection.diCompany.GetNewObjectKey();

                            Payments oPagamento = (Payments)DiApiConnection.diCompany.GetBusinessObject(BoObjectTypes.oIncomingPayments);

                            string sJournalRemarks = string.Format($@"Pg NF {oDadosCR.sSerial}-{oDadosCR.iParcela} PN {oDadosCR.sCardCode}");
                            if (sJournalRemarks.Length > 50)
                                sJournalRemarks = sJournalRemarks.Substring(0, 50);

                            oPagamento.CardCode = oDadosCR.sCardCode;
                            oPagamento.JournalRemarks = sJournalRemarks;
                            oPagamento.Invoices.SetCurrentLine(0);
                            oPagamento.DocDate = dataBaixa;
                            oPagamento.TransferDate = dataBaixa;//oDadosCR.DataVencimentoDebito;
                            oPagamento.DueDate = oDadosCR.DataVencimentoDebito;

                            oPagamento.Invoices.InvoiceType = (BoRcptInvTypes)oDadosCR.iTransType;
                            oPagamento.Invoices.DocEntry = oDadosCR.iDocEntry;
                            oPagamento.Invoices.SumApplied = oDadosCR.dValorPago;
                            oPagamento.TransferSum = oDadosCR.dValorPago;
                            oPagamento.Invoices.SumApplied = oDadosCR.dValorPago;
                            oPagamento.BankChargeAmount = 0;
                            oPagamento.TransferAccount = oDadosCR.sAcctBanco;
                            oPagamento.BPLID = oDadosCR.iBPLID;

                            ret = oPagamento.Add();

                            if (ret != 0)
                            {
                                if (DiApiConnection.diCompany.InTransaction)
                                    DiApiConnection.diCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);

                                _logRetornoCR = (string.Format($@"Falha ao gerar o recebimentoda da parcela {oDadosCR.iParcela} da NF {oDadosCR.sSerial}, Nº doc SAP {oDadosCR.iDocEntry}. Erro: {DiApiConnection.diCompany.GetLastErrorDescription()}"));
                                return false;
                            }
                            else
                            {
                                crPrincipal = DiApiConnection.diCompany.GetNewObjectKey();

                                if (hasCRDesconto)
                                {
                                    string queryLCM = $@" BEGIN
                                                    UPDATE ORCT SET ""U_SPS_CRDesconto"" = {crDesconto} WHERE ""DocNum"" = {crPrincipal};
                                                    UPDATE OJDT SET ""U_SPS_LCMDesconto"" = (SELECT TOP 1 ""TransId"" FROM ORCT WHERE ""DocNum"" = {crDesconto}) WHERE ""TransId"" = (SELECT TOP 1 ""TransId"" FROM ORCT WHERE ""DocNum"" = {crPrincipal});
                                                    END;";
                                    DiApiConnection.ExecuteSqlScalar(queryLCM);

                                }
                            }
                        }
                    }
                    catch (Exception e)
                    {
                        if (DiApiConnection.diCompany.InTransaction)
                            DiApiConnection.diCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                        throw new Exception(e.Message);
                    }

                    #endregion QUITAÇÃO POR TRASNFERÊNCIA BANCÁRIA   
                }

                int.TryParse(lcmDesconto, out int n);
                if (n > 0)
                {
                    DiApiConnection.ExecuteSqlScalar($@"UPDATE ""@SPS_GESTAOTITULOS"" SET ""U_Status"" = 'Liq', ""U_LcmDesconto"" = {lcmDesconto}, ""U_DataLiquidacao"" = '{today.ToString("yyyyMMdd")}', ""U_ContasReceb"" = {crPrincipal} WHERE ""Code"" = '{oDadosCR.sCodeTblUser}'");
                }
                else
                {
                    DiApiConnection.ExecuteSqlScalar($@"UPDATE ""@SPS_GESTAOTITULOS"" SET ""U_Status"" = 'Liq',  ""U_DataLiquidacao"" = '{today.ToString("yyyyMMdd")}', ""U_ContasReceb"" = {crPrincipal} WHERE ""Code"" = '{oDadosCR.sCodeTblUser}'");
                }

                if (DiApiConnection.diCompany.InTransaction)
                    DiApiConnection.diCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);

                return true;
            }
            catch (Exception e)
            {
                if (DiApiConnection.diCompany.InTransaction)
                    DiApiConnection.diCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                throw new Exception(e.Message);
            }
        }

        private void ClearTitulosSelecionados(Form oForm)
        {
            oForm.DataSources.UserDataSources.Item("edtQtdParc").Value = "";
            oForm.DataSources.UserDataSources.Item("edtVlTotPa").Value = "";
            oForm.DataSources.UserDataSources.Item("edtVlTotLi").Value = "";
            oForm.DataSources.UserDataSources.Item("edtVlTotDe").Value = "";
        }

        private void AtualizarStatusTitulosLiquidados(Form oForm)
        {
            Grid grdTitulos = (Grid)oForm.Items.Item("grdTitulos").Specific;

            try
            {
                if (grdTitulos.Rows.SelectedRows.Count > 0)
                {
                    string msgAviso = "";
                    string msgConfirmacao = "";
                    string query = "BEGIN ";

                    if (grdTitulos.Rows.SelectedRows.Count == 1)
                    {
                        msgAviso = "Deseja atualizar o status do título selecionado ? Apenas títulos com status Liquidado e Contas a receber Cancelado podem ser atualizados.";
                        msgConfirmacao = "Título atualizado com sucesso";
                    }
                    else
                    {
                        msgAviso = "Deseja atualizar o status dos títulos selecionados ? Apenas títulos com status Liquidado e Contas a receber Cancelado podem ser atualizados.";
                        msgConfirmacao = "Títulos atualizados com sucesso";
                    }

                    if (DiApiConnection.uiApplication.MessageBox(msgAviso, 1, "Sim", "Não") != 1)
                        return;

                    oForm.Freeze(true);

                    for (int i = 0; i < grdTitulos.Rows.SelectedRows.Count; i++)
                    {
                        int linhaGrid = grdTitulos.Rows.SelectedRows.Item(i, BoOrderType.ot_SelectionOrder);
                        int linhaDT = grdTitulos.GetDataTableRowIndex(linhaGrid);

                        string statusTitulo = grdTitulos.DataTable.GetValue($@"{Cons.COL_STATUS}", linhaDT).ToString();
                        string contasReceberCancelado = grdTitulos.DataTable.GetValue($@"{Cons.COL_CONTRECEBSTAT}", linhaDT).ToString();

                        if (statusTitulo == "Liq" && contasReceberCancelado == "Sim")
                        {
                            string codeUserTbl = grdTitulos.DataTable.GetValue($@"{Cons.COL_CODE}", linhaDT).ToString();
                            query += $@" UPDATE ""@SPS_GESTAOTITULOS"" SET ""U_Status"" = 'I', ""U_DataLiquidacao"" = NULL, ""U_ContasReceb"" = NULL WHERE ""Code"" = {codeUserTbl}; ";
                        }
                    }

                    if (!query.Equals("BEGIN "))
                    {
                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Gravando dados, aguarde...",
                            BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);
                        query += " END;";
                        DiApiConnection.ExecuteSqlScalar(query);

                        LoadGridTitulos(oForm);

                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] " + msgConfirmacao,
                            BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);

                    }
                    else
                    {
                        DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Títulos com status diferente de Liquidado e Contas a receber não Cancelado não podem ter seu status atualizado."
                                , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                    }
                }
                else
                {
                    DiApiConnection.uiApplication.StatusBar.SetText("[SPS] Selecione pelo menos um título para atualizar"
                            , BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }
            catch (Exception e)
            {
                throw new Exception(e.Message);
            }
            finally
            {
                oForm.Freeze(false);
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
