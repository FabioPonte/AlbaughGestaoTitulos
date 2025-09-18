using Sps.CommonTools.Connections;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbobsCOM;
using SAPbouiCOM;
using Sps.CommonTools.Connections;
using Sps.CommonTools.Models;

namespace Addon.AlbaughAgro.BaixaTitulos.Helpers
{
    public class Autorizacoes
    {

        public static bool CheckAutorizacao(List<string> Autorizacoes)
        {
            //SAPbobsCOM.Users mUser = Conexao.diCompany.GetBusinessObject(BoObjectTypes.oUsers);

            int userID = ((SAPbobsCOM.ICompany)DiApiConnection.diCompany).UserSignature;

            string sQuerySU = ($@"SELECT TOP 1 ""SUPERUSER"" FROM OUSR WHERE ""USERID"" = {userID}");
            object resultSU = DiApiConnection.ExecuteSqlScalar(sQuerySU);

            if (!(resultSU is null))
                if (resultSU.ToString() == "Y")
                    return true;

            string sQuery = ($@"SELECT DISTINCT ""PermId"" 
                                        FROM USR3
                                        WHERE ""UserLink"" = {userID}
                                            AND ""Permission"" IN ('F', 'V')
                                    UNION
                                    SELECT DISTINCT ""PermId""
                                        FROM UGR1
                                        WHERE ""GroupLink"" IN(SELECT ""GroupId"" FROM USR7 WHERE ""UserId"" = {userID})
                                            AND ""Permission"" IN ('F', 'V') ");
            System.Data.DataTable oDTPermissions = DiApiConnection.ExecuteSqlDataTable(sQuery);

            foreach (string autorizacao in Autorizacoes)
            {
                bool contains = oDTPermissions.AsEnumerable().Any(row => (autorizacao) == row.Field<String>("PermId"));

                if (contains)
                    return true;
                else if (!contains && Autorizacoes.Last<string>() == autorizacao)
                    return false;
            }

            return true;
        }

        public static void CriarPermissoes()
        {
            UserPermissionTree userPermissionTree = NewUserPermission("Gestão de Títulos", "GestTit", "", "43520");
            AddUserPermissionToSAP(userPermissionTree);

            userPermissionTree = NewUserPermission("Gestão de Títulos", "mnuGestaoTitulos", "frmGestaoTitulos", "GestTit");
            AddUserPermissionToSAP(userPermissionTree);

            userPermissionTree = NewUserPermission("Atualizar tabelas", "mnuGestaoTitulos", "CriarTabelas", "GestTit");
            AddUserPermissionToSAP(userPermissionTree);


        }

        public static UserPermissionTree NewUserPermission(string PermissionName, String PermissionID, string FormType, string ParentID)
        {
            UserPermissionTree oPermission = DiApiConnection.diCompany.GetBusinessObject(BoObjectTypes.oUserPermissionTree);
            oPermission.Name = PermissionName;
            oPermission.PermissionID = PermissionID;
            oPermission.Options = BoUPTOptions.bou_FullReadNone;
            oPermission.UserPermissionForms.FormType = FormType;
            oPermission.ParentID = ParentID != "43520" ? ParentID : "";
            return oPermission;
        }

        public static void AddUserPermissionToSAP(UserPermissionTree UserPermission)
        {
            try
            {
                UserPermissionTree oValidarPermissao = DiApiConnection.diCompany.GetBusinessObject((BoObjectTypes.oUserPermissionTree));

                if (!oValidarPermissao.GetByKey(UserPermission.PermissionID))
                {
                    DiApiConnection.uiApplication.SetStatusBarMessage($@"Criando a permissão {UserPermission.PermissionID} ...", BoMessageTime.bmt_Medium, false);

                    if (UserPermission.Add() != 0)
                        DiApiConnection.uiApplication.SetStatusBarMessage($@"Erro ao criar a permissão {UserPermission.PermissionID}: {DiApiConnection.diCompany.GetLastErrorDescription()}");
                }
                else
                {
                    /*Para caso o menu tenha sofrido alteração de "local"
                     * Iremos remover o menu e adicionar novamente para o novo local
                    */
                    if (oValidarPermissao.ParentID != UserPermission.ParentID)
                    {
                        oValidarPermissao.Remove();
                        AddUserPermissionToSAP(UserPermission);

                        return;
                    }

                    oValidarPermissao.Name = UserPermission.Name;
                    oValidarPermissao.UserPermissionForms.FormType = UserPermission.UserPermissionForms.FormType;
                    oValidarPermissao.Update();
                }
            }
            catch (Exception Ex)
            {
                DiApiConnection.uiApplication.SetStatusBarMessage($@"Erro ao criar a permissão {UserPermission.PermissionID}: {Ex.Message} {Ex.StackTrace}");
            }
        }

        private static void AssignPermissionToUsers(UserPermissionTree UserPermission)
        {
            bool bPermissaoExiste = false;

            Users oUser = (Users)DiApiConnection.diCompany.GetBusinessObject(BoObjectTypes.oUsers);
            Recordset oRecordSet = (Recordset)DiApiConnection.diCompany.GetBusinessObject(BoObjectTypes.BoRecordset);
            oRecordSet.DoQuery(@"SELECT USERID FROM OUSR");
            oUser.Browser.Recordset = oRecordSet;
            oUser.Browser.Refresh();
            oUser.Browser.MoveFirst();
            for (int i = 0; i < oUser.Browser.RecordCount; i++)
            {
                DiApiConnection.uiApplication.SetStatusBarMessage($@"Adicionando a permissão {UserPermission.PermissionID} ao usuário {oUser.UserCode} ...", BoMessageTime.bmt_Medium, false);
                bPermissaoExiste = false;

                for (int iPermissao = 0; iPermissao < oUser.UserPermission.Count; iPermissao++)
                {
                    oUser.UserPermission.SetCurrentLine(iPermissao);
                    if (oUser.UserPermission.PermissionID == UserPermission.PermissionID)
                    {
                        bPermissaoExiste = true;
                        break;
                    }
                    
                }

                if (!bPermissaoExiste)
                {
                    oUser.UserPermission.Add();
                    oUser.UserPermission.SetCurrentLine(oUser.UserPermission.Count-1);
                    oUser.UserPermission.PermissionID = UserPermission.PermissionID;
                    oUser.UserPermission.Permission = BoPermission.boper_Full;
                    int retorno = oUser.Update();
                    string errorMsg;
                    DiApiConnection.diCompany.GetLastError(out retorno, out errorMsg);
                    if (retorno != 0)
                    {
                        DiApiConnection.uiApplication.SetStatusBarMessage($@"Erro ao atribuir a permissão {UserPermission.PermissionID} ao usuário {oUser.UserName}: {errorMsg}");
                    }
                }
                oUser.Browser.MoveNext();
            }

        }

    }
}
