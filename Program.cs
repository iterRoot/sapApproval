using System;
using SAPbouiCOM.Framework;
using SO_Approval.Buttons;

namespace SO_Approval
{
    internal static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            try
            {
                // 1) Connect to B1 UI
                Application oApp = (args.Length < 1)
                    ? new Application()
                    : new Application(args[0]);

                // 2) Menus
                var myMenu = new Menu();
                myMenu.AddMenuItems();
                oApp.RegisterMenuEventHandler(myMenu.SBO_Application_MenuEvent);

                // 3) Wire your drafts button logic (separate file/class)
                ApprovedButton.Wire();
                ApprovedAll.Wire();
                ApprovedStatusReport.Wire();
                //RefreshButton.Wire();
                //Make_Approved.Wire();
                //Approved_Sections.Wire();


                // 4) App lifecycle events
                Application.SBO_Application.AppEvent += SBO_Application_AppEvent;

                // 5) Run
                oApp.Run();
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(ex.Message, "Add-on start error");
            }
        }

        static void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
        {
            switch (EventType)
            {
                case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                    System.Windows.Forms.Application.Exit();
                    break;
                case SAPbouiCOM.BoAppEventTypes.aet_CompanyChanged:
                case SAPbouiCOM.BoAppEventTypes.aet_FontChanged:
                case SAPbouiCOM.BoAppEventTypes.aet_LanguageChanged:
                case SAPbouiCOM.BoAppEventTypes.aet_ServerTerminition:
                default:
                    break;
            }
        }
    }
}
