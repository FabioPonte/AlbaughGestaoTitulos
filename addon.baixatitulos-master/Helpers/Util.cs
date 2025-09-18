using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbobsCOM;
using Sps.CommonTools.Connections;

namespace Addon.AlbaughAgro.BaixaTitulos.Helpers
{
    public class Util
    {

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
    }
}
