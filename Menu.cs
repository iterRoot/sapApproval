using SAPbouiCOM;
using SAPbouiCOM.Framework;

namespace SO_Approval
{
    class Menu
    {
        public void AddMenuItems()
        {
            var app = SAPbouiCOM.Framework.Application.SBO_Application;

            // Parent: Modules (43520)
            var parent = app.Menus.Item("43520");
            var menus = parent.SubMenus;

            var p = (MenuCreationParams)app.CreateObject(BoCreatableObjectType.cot_MenuCreationParams);
            p.Type = BoMenuType.mt_POPUP;
            p.UniqueID = "SO_Approval";
            p.String = "SO Approval";
            p.Enabled = true;
            p.Position = -1;

            try { menus.AddEx(p); } catch { /* already exists */ }

            // child item under our popup
            var popup = app.Menus.Item("SO_Approval");
            menus = popup.SubMenus;

            p = (MenuCreationParams)app.CreateObject(BoCreatableObjectType.cot_MenuCreationParams);
            p.Type = BoMenuType.mt_STRING;
            p.UniqueID = "SO_Approval.Action";
            p.String = "Show Status";
            try { menus.AddEx(p); } catch { /* already exists */ }
        }

        public void SBO_Application_MenuEvent(ref MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            if (pVal.BeforeAction && pVal.MenuUID == "SO_Approval.Action")
            {
                SAPbouiCOM.Framework.Application.SBO_Application.StatusBar.SetText(
                    "SO Approval add-on is running.",
                    BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);

                // Optional: open Marketing Document Drafts form here if you want
                // SAPbouiCOM.Framework.Application.SBO_Application.ActivateMenuItem("<menuId>");
            }
        }
    }
}
