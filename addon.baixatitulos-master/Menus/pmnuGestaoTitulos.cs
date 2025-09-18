using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Addon.AlbaughAgro.BaixaTitulos.Helpers;
using SAPbouiCOM;
using Sps.CommonTools.Connections;
using Sps.CommonTools.Extensions;


namespace Addon.AlbaughAgro.BaixaTitulos
{
    class pmnuGestaoTitulos : Sps.CommonTools.Interfaces.IForm
    {
        private MenuEvent _eventoMenu;

        public pmnuGestaoTitulos(MenuEvent evento)
        {
            _eventoMenu = evento;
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
            throw new NotImplementedException();
        }

        public bool MenuEvent()
        {
            try
            {
                List<string> AutorizacoesMenu = new List<string>();
                AutorizacoesMenu.Add("mnuGestaoTitulos");

                if (!Autorizacoes.CheckAutorizacao(AutorizacoesMenu))
                {
                    DiApiConnection.uiApplication.SetStatusBarMessage("Você não possui autorizção para esta funcionalidade!");
                    return false;
                }


                if (_eventoMenu.BeforeAction)
                    OpenForm();

                return true;
            }
            catch (Exception ex)
            {
                if (ex.Message.Equals("Form - already exists  [66000-11]"))
                    DiApiConnection.uiApplication.MessageBox("A tela  de Controle de cessão já está aberta");
                else
                    DiApiConnection.uiApplication.MessageBox("Falha ao abrir a tela de Controle de cessão.");

                throw new Exception("[SPS] A tela de Controle de cessão não pôde ser aberta.");

                //if (ex.Message.IndexOf("(-10)  [131-183] -(-10)  [131-183] -") != -1)
                //    throw ex;
                //else
                //return true;
            }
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

        private static SAPbouiCOM.Form OpenForm()
        {
            Form oForm = DiApiExtension.LoadForm("frmGestaoTitulos");

            try
            {
                oForm.EnableMenu("1281", false);
                oForm.EnableMenu("1282", false);

                ComboBox cboStatus = oForm.Items.Item("cboStatus").Specific;
                cboStatus.ExpandType = BoExpandType.et_DescriptionOnly;

                Item stcDataBaixa = oForm.Items.Item("Item_10");
                stcDataBaixa.TextStyle = 1;

                oForm.Visible = true;
            }
            catch (Exception e)
            {
                throw new Exception(e.Message);
            }

            return oForm;
        }

        public bool LayoutKeyInfo()
        {
            throw new NotImplementedException();
        }

    }
}

