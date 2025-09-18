
using SAPbobsCOM;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Sps.CommonTools.Connections;
using Addon.AlbaughAgro.BaixaTitulos.Helpers;

namespace Addon.AlbaughAgro.BaixaTitulos
{
    public class CriarTabelas
    {
        public CriarTabelas()
        {
        }


        public void CriaMetaDados()
        {
            try
            {
                List<string> AutorizacoesMenu = new List<string>();
                AutorizacoesMenu.Add("CriarTabelas");

                if (!Autorizacoes.CheckAutorizacao(AutorizacoesMenu))
                {
                    DiApiConnection.uiApplication.SetStatusBarMessage("Você não possui autorizção para esta funcionalidade!");
                    return;
                }


                if (DiApiConnection.uiApplication.MessageBox("Está função irá atualizar as tabelas e campos do add-on Gestão de títulos, com isso as janelas abertas serão fechadas. Podemos continuar?", 1, "Sim", "Não") != 1)
                    return;

                DiApiConnection.uiApplication.StatusBar.SetText(string.Format(@"[SPS] Atualização em progresso, aguarde..."), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);

                if (!ExistTable("SPS_GESTAOTITULOS"))
                {
                    AddUserTable("SPS_GESTAOTITULOS", "SPS-Gestao de titulos", SAPbobsCOM.BoUTBTableType.bott_NoObjectAutoIncrement);
                }
                AddUserField("@SPS_GESTAOTITULOS", "CardCode", "Cód. cliente", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 15, null, null, null);
                //AddUserField("@SPS_GESTAOTITULOS", "CardName", "Nome cliente", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "NumDocSAP", "Nº doc SAP", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                //AddUserField("@SPS_GESTAOTITULOS", "NumDoc", "Nº documento", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "NumNF", "Nº NF", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "Parcela", "Parcela", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "DataVencto", "Data vencimento", SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "ValorBruto", "Valor bruto", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Price, 21, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "Desconto", "Desconto", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Price, 21, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "ValorLiquido", "Valor líquido", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Price, 21, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "DataVenctoReal", "Data de vencimento real", SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "Prazo", "Prazo", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "Taxa", "Taxa", SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Percentage, 21, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "DataOperacao", "Data operação", SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "Status", "Status", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 100, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "Banco", "Banco", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 250, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "CCBanco", "CC banco", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 15, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "CCDesconto", "CC desconto", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 15, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "BPLId", "Filial", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "Usuario", "Usuário", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 25, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "DataImportacao", "Data de importacao", SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "DataLiquidacao", "Data liquidação", SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "LcmDesconto", "LCM Desconto", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "ContasReceb", "Contas a receber", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "ImportNum", "Número importação", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("@SPS_GESTAOTITULOS", "TpQuitacao", "Tipo de quitação", SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, 50, null, null, null);

                AddUserField("OJDT", "SPS_LCMDesconto", "LCM Desconto", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                AddUserField("ORCT", "SPS_CRDesconto", "Contas Receb. Desconto", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);
                //AddUserField("ORCT", "SPS_LCMDesconto", "LCM Desconto", SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, 10, null, null, null);

                DiApiConnection.uiApplication.StatusBar.SetText(string.Format(@"[SPS] Tabelas Atualizadas."), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

            }
            catch (Exception e)
            {
                string erroMsg = DiApiConnection.diCompany.GetLastErrorDescription();
                throw new Exception(erroMsg == "" ? e.Message : erroMsg);
            }
        }

        #region CRIAÇÃO DE TABELAS E UDO
        private bool FieldExists(string nomeTabela, string nomeCampo)
        {

            bool hana = (DiApiConnection.diCompany.DbServerType == SAPbobsCOM.BoDataServerTypes.dst_HANADB);
            string query = "";
            if (hana)
            {
                string schema = DiApiConnection.diCompany.CompanyDB;
                query = $"SELECT COUNT(*) FROM \"{schema}\".\"CUFD\" WHERE \"TableID\" = '{"@" + nomeTabela}' AND \"AliasID\" = '{nomeCampo}';";
                object result = DiApiConnection.ExecuteSqlScalar(query);
                if (result.ToString() == "1")
                {
                    return true;
                }
                else
                {
                    query = $"SELECT COUNT(*) FROM \"{schema}\".\"CUFD\" WHERE \"TableID\" = '{nomeTabela}' AND \"AliasID\" = '{nomeCampo}';";
                    result = DiApiConnection.ExecuteSqlScalar(query);
                    if (result.ToString() == "1")
                    {
                        return true;
                    }
                    else
                    {
                        return false;
                    }
                }

            }
            else
            {
                query = "SELECT [name] FROM syscolumns WHERE [name] = 'U_" + nomeCampo + " ' and id = (SELECT id FROM sysobjects WHERE type = 'U' AND [NAME] = '" + nomeTabela.Replace("[", "").Replace("]", "") + "')";
                object result = DiApiConnection.ExecuteSqlScalar(query);
                return (result != null);
            }


        }


        public void AddUserField(string NomeTabela, string NomeCampo, string DescCampo, SAPbobsCOM.BoFieldTypes Tipo,
            SAPbobsCOM.BoFldSubTypes SubTipo, Int16 Tamanho, string[,] valoresValidos, string valorDefault,
            string linkedTable = null, string linkedUDO = null,
            bool hasLinkedSystemObject = false, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum linkedSystemObject = SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulBusinessPartners)
        {
            int lErrCode;
            string sErrMsg = "";

            try
            {

                if (FieldExists(NomeTabela, NomeCampo)) return;

                SAPbobsCOM.UserFieldsMD oUserField;
                oUserField = (SAPbobsCOM.UserFieldsMD)DiApiConnection.diCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields);
                oUserField.TableName = NomeTabela.Replace("@", "").Replace("[", "").Replace("]", "").Trim();
                oUserField.Name = NomeCampo;
                oUserField.Description = DescCampo;
                oUserField.Type = Tipo;
                oUserField.SubType = SubTipo;
                oUserField.DefaultValue = valorDefault;
                if (!string.IsNullOrEmpty(linkedTable))
                    oUserField.LinkedTable = linkedTable;
                else if (!string.IsNullOrEmpty(linkedUDO))
                    oUserField.LinkedUDO = linkedUDO;
                else if (hasLinkedSystemObject)
                    oUserField.LinkedSystemObject = linkedSystemObject;

                //adicionar valores válidos
                if (valoresValidos != null)
                {
                    Int32 qtd = valoresValidos.GetLength(0);
                    if (qtd > 0)
                    {
                        for (int i = 0; i < qtd; i++)
                        {
                            oUserField.ValidValues.Value = valoresValidos[i, 0];
                            oUserField.ValidValues.Description = valoresValidos[i, 1];
                            oUserField.ValidValues.Add();
                        }
                    }
                }

                if (Tamanho != 0)
                    oUserField.EditSize = Tamanho;

                try
                {
                    oUserField.Add();
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserField);
                    DiApiConnection.diCompany.GetLastError(out lErrCode, out sErrMsg);
                    if (lErrCode != 0)
                    {
                        throw new Exception(sErrMsg);
                    }
                    oUserField = null;
                }
                catch (Exception)
                {
                    throw;
                }
                oUserField = null;
            }
            catch (Exception e)
            {
                throw e;
            }
        }


        private int GetFieldId(string nomeTabela, string nomeCampo)
        {
            bool hana = (DiApiConnection.diCompany.DbServerType == SAPbobsCOM.BoDataServerTypes.dst_HANADB);
            string query = "";
            if (hana)
            {
                string schema = DiApiConnection.diCompany.CompanyDB;
                query = $"select \"FieldID\" from \"{schema}\".\"CUFD\" where \"TableID\" = '{nomeTabela}' and \"AliasID\" = '{nomeCampo}'";
            }
            else
            {
                query = $"select FieldID from CUFD where TableID = '{nomeTabela}' and AliasID = '{nomeCampo}'";
            }
            return Convert.ToInt32(DiApiConnection.ExecuteSqlScalar(query));
        }

        public void RemoveUserField(string NomeTabela, string NomeCampo, string DescCampo, SAPbobsCOM.BoFieldTypes Tipo, SAPbobsCOM.BoFldSubTypes SubTipo, Int16 Tamanho, string[,] valoresValidos, string valorDefault, string linkedTable)
        {
            int lErrCode;
            string sErrMsg = "";

            try
            {
                if (!FieldExists(NomeTabela, NomeCampo)) return;

                int FieldID = GetFieldId(NomeTabela, NomeCampo);

                SAPbobsCOM.UserFieldsMD oUserField;
                oUserField = (SAPbobsCOM.UserFieldsMD)DiApiConnection.diCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields);

                oUserField.GetByKey(NomeTabela, FieldID);

                try
                {
                    oUserField.Remove();
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserField);
                    DiApiConnection.diCompany.GetLastError(out lErrCode, out sErrMsg);
                    if (lErrCode != 0)
                    {
                        throw new Exception(sErrMsg);
                    }
                    oUserField = null;
                }
                catch (Exception)
                {
                    throw;
                }
                oUserField = null;
            }
            catch (Exception e)
            {
                throw e;
            }
        }

        public bool ExistTable(string TBName)
        {
            SAPbobsCOM.UserTablesMD oUserTable;
            oUserTable = (SAPbobsCOM.UserTablesMD)DiApiConnection.diCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables);
            bool ret = oUserTable.GetByKey(TBName);
            int errCode; string errMsg;
            DiApiConnection.diCompany.GetLastError(out errCode, out errMsg);

            TBName = null;
            errMsg = null;
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserTable);
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();

            return (ret);
        }

        public void AddUserTable(string NomeTB, string Desc, SAPbobsCOM.BoUTBTableType oTableType)
        {
            int lErrCode;
            string sErrMsg = "";


            SAPbobsCOM.UserTablesMD oUserTable;

            oUserTable = (SAPbobsCOM.UserTablesMD)DiApiConnection.diCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables);

            try
            {
                oUserTable.TableName = NomeTB.Replace("@", "").Replace("[", "").Replace("]", "").Trim();
                oUserTable.TableDescription = Desc;
                oUserTable.TableType = oTableType;
                try
                {
                    oUserTable.Add();
                    DiApiConnection.diCompany.GetLastError(out lErrCode, out sErrMsg);
                    if (lErrCode != 0)
                    {
                        throw new Exception(sErrMsg);
                    }

                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserTable);
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
                catch (Exception ex)
                {
                    throw new Exception(ex.Message);
                }

            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message);
            }
        }
        public void AddUDO(string sUDO, string sTable, string sDescricaoUDO, SAPbobsCOM.BoUDOObjType oBoUDOObjType,
            string[] childTableName, string[] childObjectName,
            bool bPermiteExcluir, bool bPermiteLog, bool bPermiteCancelar, bool bPermiteFechar = false,
            bool bPermiteDefaultForm = false, string tableLog = "")
        {
            int lRetCode = 0;
            int iTabelasFilhas = 0;
            string sErrMsg = "";
            string sQuery = "";
            bool bUpdate = false;
            bool bExisteColuna = false;
            bool bExisteTabelaFilha = false;

            SAPbobsCOM.UserObjectsMD oUserObjectMD = null;

            oUserObjectMD = (SAPbobsCOM.UserObjectsMD)DiApiConnection.diCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserObjectsMD);

            System.Data.DataTable tb = new System.Data.DataTable();

            try
            {
                if (oUserObjectMD.GetByKey(sUDO))
                {
                    return;
                }
                if (bPermiteCancelar)
                    oUserObjectMD.CanCancel = SAPbobsCOM.BoYesNoEnum.tYES;
                else
                    oUserObjectMD.CanCancel = SAPbobsCOM.BoYesNoEnum.tNO;
                if (bPermiteFechar)
                    oUserObjectMD.CanClose = SAPbobsCOM.BoYesNoEnum.tYES;
                else
                    oUserObjectMD.CanClose = SAPbobsCOM.BoYesNoEnum.tNO;
                if (bPermiteExcluir)
                    oUserObjectMD.CanDelete = SAPbobsCOM.BoYesNoEnum.tYES;
                else
                    oUserObjectMD.CanDelete = SAPbobsCOM.BoYesNoEnum.tNO;

                if (bPermiteLog)
                {
                    oUserObjectMD.CanLog = SAPbobsCOM.BoYesNoEnum.tYES;
                    if (!string.IsNullOrEmpty(tableLog))
                    {
                        oUserObjectMD.LogTableName = tableLog;
                    }
                }

                if (bPermiteDefaultForm)
                {
                    oUserObjectMD.CanCreateDefaultForm = SAPbobsCOM.BoYesNoEnum.tYES;
                    oUserObjectMD.FormColumns.FormColumnAlias = oBoUDOObjType == SAPbobsCOM.BoUDOObjType.boud_MasterData ? "Code" : "DocEntry";
                    oUserObjectMD.FormColumns.FormColumnDescription = oBoUDOObjType == SAPbobsCOM.BoUDOObjType.boud_MasterData ? "Code" : "DocEntry";
                    oUserObjectMD.FormColumns.Add();
                }
                else
                    oUserObjectMD.CanCreateDefaultForm = SAPbobsCOM.BoYesNoEnum.tNO;

                oUserObjectMD.CanFind = SAPbobsCOM.BoYesNoEnum.tYES;
                oUserObjectMD.CanYearTransfer = SAPbobsCOM.BoYesNoEnum.tNO;
                oUserObjectMD.ManageSeries = SAPbobsCOM.BoYesNoEnum.tNO;
                oUserObjectMD.Code = sUDO;
                oUserObjectMD.Name = sDescricaoUDO;
                oUserObjectMD.ObjectType = oBoUDOObjType;
                oUserObjectMD.TableName = sTable;

                bool hana = (DiApiConnection.diCompany.DbServerType == SAPbobsCOM.BoDataServerTypes.dst_HANADB);
                if (hana)
                {
                    string schema = DiApiConnection.diCompany.CompanyDB;
                    sQuery = $@"select 'U_' || ""AliasID"" as ""COLUNA"" from ""{schema}"".""CUFD"" where ""TableID"" ='" + "@" + sTable + "'";
                }
                else
                {
                    sQuery = string.Format("SELECT  COLUNAS.NAME AS COLUNA " + Environment.NewLine +
                                           " FROM SYSOBJECTS AS TABELAS," + Environment.NewLine +
                                           "      SYSCOLUMNS AS COLUNAS" + Environment.NewLine +
                                           " WHERE " + Environment.NewLine +
                                           "     TABELAS.ID = COLUNAS.ID" + Environment.NewLine +
                                           "     AND TABELAS.NAME = '@{0}' and (left(COLUNAS.NAME,2)='U_' or COLUNAS.NAME IN ('DocEntry'))", sTable);
                }
                tb = DiApiConnection.ExecuteSqlDataTable(sQuery);

                int count = 0;
                foreach (System.Data.DataRow oRow in tb.Rows)
                {
                    bExisteColuna = false;
                    //verificar se existe coluna
                    for (int g = 0; g < oUserObjectMD.FindColumns.Count; g++)
                    {
                        oUserObjectMD.FindColumns.SetCurrentLine(g);
                        if (oUserObjectMD.FindColumns.ColumnAlias == oRow["COLUNA"].ToString())
                        {
                            bExisteColuna = true;
                            break;
                        }
                    }

                    if (bExisteColuna == true)
                    {
                        oUserObjectMD.FindColumns.ColumnDescription = oRow["COLUNA"].ToString();
                    }
                    else
                    {
                        if (count > 0) oUserObjectMD.FindColumns.Add();
                        oUserObjectMD.FindColumns.ColumnAlias = oRow["COLUNA"].ToString();
                        oUserObjectMD.FindColumns.ColumnDescription = oRow["COLUNA"].ToString();
                    }

                    count++;
                }

                //Adicionar tabelas filhas
                if (childObjectName != null)
                {
                    for (int x = 0; x < childObjectName.Length; x++)
                    {

                        iTabelasFilhas = oUserObjectMD.ChildTables.Count;
                        bExisteTabelaFilha = false;
                        for (int y = 0; y < iTabelasFilhas; y++)
                        {
                            oUserObjectMD.ChildTables.SetCurrentLine(y);
                            if (oUserObjectMD.ChildTables.TableName == childTableName[x])
                            {
                                bExisteTabelaFilha = true;
                                break;
                            }
                        }

                        if (bExisteTabelaFilha == false)
                        {
                            if (x > 0) oUserObjectMD.ChildTables.Add();
                            if (childObjectName[x] != "" && childTableName[x] != "")
                            {
                                oUserObjectMD.ChildTables.TableName = childTableName[x];
                                oUserObjectMD.ChildTables.ObjectName = childObjectName[x];
                            }
                        }

                    }
                }

                if (bUpdate)
                    lRetCode = oUserObjectMD.Update();
                else
                    lRetCode = oUserObjectMD.Add();

                // check for errors in the process
                if (lRetCode != 0)
                {
                    DiApiConnection.diCompany.GetLastError(out lRetCode, out sErrMsg);
                    throw new Exception(sErrMsg);
                }

            }
            catch (Exception e)
            { System.Windows.Forms.MessageBox.Show(e.ToString()); }

            tb.Dispose();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserObjectMD);
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        private void AddIndex(string tableName, string indexName, string[] fieldNames, bool unique) // fieldNames sem o U_, tableName com @
        {
            try
            {
                string query = $@"SELECT TOP 1 TABLE_NAME FROM INDEXES WHERE TABLE_NAME = '{tableName}' AND INDEX_NAME = '{tableName}{indexName}'";
                System.Data.DataTable dt = DiApiConnection.ExecuteSqlDataTable(query);
                if (dt.Rows.Count > 0)
                    return;

                SAPbobsCOM.UserKeysMD uk = (SAPbobsCOM.UserKeysMD)DiApiConnection.diCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserKeys);
                uk.TableName = tableName;
                uk.KeyName = indexName;
                uk.Unique = unique ? SAPbobsCOM.BoYesNoEnum.tYES : SAPbobsCOM.BoYesNoEnum.tNO;
                for (int i = 0; i < fieldNames.Length; i++)
                {
                    if (i > 0)
                    {
                        uk.Elements.Add();
                    }
                    uk.Elements.ColumnAlias = fieldNames[i];
                }
                int res = uk.Add();
                if (res != 0)
                {
                    string sErrMsg;
                    DiApiConnection.diCompany.GetLastError(out res, out sErrMsg);
                    throw new Exception(sErrMsg);
                }
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message);
            }
        }
        #endregion
    }
}
