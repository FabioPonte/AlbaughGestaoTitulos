using SAPbobsCOM;
using SAPbouiCOM;
using Sps.CommonTools.Connections;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbouiCOM;
using Sps.CommonTools.Connections;
using Sps.CommonTools.Functions;

namespace Addon.AlbaughAgro.BaixaTitulos
{
    class p141 : Sps.CommonTools.Interfaces.IForm
    {
        #region Propriedades
        private ItemEvent _eventoItem;

        public class ItensUIDS
        {
            public const string EdCardCode = "4";
            public const string BtInserir = "1";
            public const string MatrixItens = "38";
            public const string EdTaxDate = "46";
            public const string EdDocDueDate = "12";
            public const string EdSerial = "2036";
            public const string EdSerie = "2037";
        }
        #endregion

        #region Eventos
        public bool AppEvent()
        {
            throw new NotImplementedException();
        }

        public bool FormDataEvent()
        {
            throw new NotImplementedException();
        }

        public p141(ItemEvent eventoItem)
        {
            _eventoItem = eventoItem;
        }

        public bool ItemEvent()
        {
            try
            {
                switch (_eventoItem.EventType)
                {
                    case BoEventTypes.et_ITEM_PRESSED:
                        if (_eventoItem.BeforeAction)
                            if (_eventoItem.ItemUID == ItensUIDS.BtInserir)
                                VerificaDocumentoReferencia(_eventoItem.FormUID);
                        break;
                    case BoEventTypes.et_LOST_FOCUS:
                        if (!_eventoItem.BeforeAction)
                            if (_eventoItem.ItemUID == ItensUIDS.EdCardCode)
                                VerificaDocumentoReferencia(_eventoItem.FormUID);
                        break;
                }

                return true;
            }
            catch (Exception Ex)
            {
                DiApiConnection.uiApplication.StatusBar.SetText("[SPS] " + Ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning); throw;
            }
        }



        public bool LayoutKeyInfo()
        {
            throw new NotImplementedException();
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
        #endregion

        #region Métodos
        private void VerificaDocumentoReferencia(string _formUID)
        {
            Form oForm = DiApiConnection.uiApplication.Forms.Item(_formUID);
            EditText EdSerial = oForm.Items.Item(ItensUIDS.EdSerial).Specific;

            if (oForm.Mode != BoFormMode.fm_ADD_MODE)
                return;

            if (!string.IsNullOrEmpty(EdSerial.Value))
                return;

            try
            {
                Matrix MtItens = oForm.Items.Item(ItensUIDS.MatrixItens).Specific;

                Int32 BaseType = 0;
                Int32 BaseEntry = 0;

                for (int iRow = 1; iRow <= MtItens.RowCount; iRow++)
                {
                    if (!string.IsNullOrEmpty(MtItens.Columns.Item("45").Cells.Item(iRow).Specific.Value))
                    {
                        BaseEntry = Convert.ToInt32(MtItens.Columns.Item("45").Cells.Item(iRow).Specific.Value);
                        BaseType = Convert.ToInt32(MtItens.Columns.Item("43").Cells.Item(iRow).Specific.Value);
                    }

                    if (BaseEntry > 0)
                        break;
                }

                if (BaseType == 20)
                {
                    SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)DiApiConnection.diCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                    oRecordSet.DoQuery($@"SELECT T0.""TaxDate"", T0.""DocDueDate"", T0.""Serial"", T0.""SeriesStr"" FROM OPDN T0 WHERE T0.""DocEntry"" = {BaseEntry.ToString()}");

                    if (!oRecordSet.EoF)
                    {
                        oForm.Freeze(true);

                        EditText EdTaxDate = oForm.Items.Item(ItensUIDS.EdTaxDate).Specific;
                        EditText EdDocDueDate = oForm.Items.Item(ItensUIDS.EdDocDueDate).Specific;
                        EditText EdSerie = oForm.Items.Item(ItensUIDS.EdSerie).Specific;

                        EdTaxDate.Value = Convert.ToDateTime(oRecordSet.Fields.Item("TaxDate").Value).ToString("yyyyMMdd");

                        if (EdDocDueDate.Item.Enabled)
                            EdDocDueDate.Value = Convert.ToDateTime(oRecordSet.Fields.Item("DocDueDate").Value).ToString("yyyyMMdd");

                        if (oForm.PaneLevel != 8)
                        {
                            oForm.Items.Item("2013").Click();
                            oForm.PaneLevel = 8;
                        }

                        EdSerial.Value = oRecordSet.Fields.Item("Serial").Value.ToString();
                        EdSerie.Value = oRecordSet.Fields.Item("SeriesStr").Value.ToString();
                        oForm.Items.Item("112").Click();
                        oForm.PaneLevel = 1;
                    }
                }
            }
            catch (Exception Ex)
            {
                throw Ex;
            }
            finally
            {
                oForm.Freeze(false);
            }
        }
        #endregion

    }
}

