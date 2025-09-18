
using Addon.AlbaughAgro.BaixaTitulos.Helpers;
using SAPbouiCOM;
using Sps.CommonTools.Functions;
using Sps.CommonTools.Models;
using System;
using System.Collections.Generic;

namespace Addon.AlbaughAgro.BaixaTitulos
{
    class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            try
            {
                bool debug = false;
                MainProgram.Initialize(args, RetornarMenu(), "[SPS] Addon Gestão de títulos iniciado.", debug);
            }
            catch (Exception e)
            {
                System.Windows.Forms.MessageBox.Show(e.Message);
            }
        }

        static public List<Sps.CommonTools.Models.UserMenu> RetornarMenu()
        {
            try
            {
                List<Sps.CommonTools.Models.UserMenu> listaMenu = new List<Sps.CommonTools.Models.UserMenu>();

                listaMenu.Add(new Sps.CommonTools.Models.UserMenu("Gestão de títulos", "43520", "GestTit", BoMenuType.mt_POPUP, 18, @"img\import.png"));

                listaMenu.Add(new Sps.CommonTools.Models.UserMenu("Gestão de títulos", "GestTit", "mnuGestaoTitulos", SAPbouiCOM.BoMenuType.mt_STRING, 1, ""));
                listaMenu.Add(new Sps.CommonTools.Models.UserMenu("Atualizar tabelas", "GestTit", "CriarTabelas", SAPbouiCOM.BoMenuType.mt_STRING, 2, ""));
                return listaMenu;
            }
            catch
            {
                throw;
            }
        }

       

    }
}

