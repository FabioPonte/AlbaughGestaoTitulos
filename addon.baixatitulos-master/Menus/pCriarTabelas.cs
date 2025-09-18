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
    class pCriarTabelas : Sps.CommonTools.Interfaces.IForm
    {
        private MenuEvent _eventoMenu;

        public pCriarTabelas(MenuEvent evento)
        {
            this._eventoMenu = evento;
        }

        public bool ItemEvent()
        {
            throw new NotImplementedException();
        }

        public bool MenuEvent()
        {
            try
            {
                if (_eventoMenu.BeforeAction)
                {
                    CriarTabelas CriaTable = new CriarTabelas();
                    CriaTable.CriaMetaDados();
                    Autorizacoes.CriarPermissoes();
                }
                return true;
            }
            catch (Exception)
            {
                throw;
            }
        }

        public bool FormDataEvent()
        {
            throw new NotImplementedException();
        }

        public bool AppEvent()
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
    }
}
