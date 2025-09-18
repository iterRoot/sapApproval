using System;
using SAPbouiCOM;
using Application = SAPbouiCOM.Framework.Application;

namespace SO_Approval.Buttons
{
    /// <summary>
    /// Adds a "Refresh" button on Drafts form (3002) and reloads ODRF/DRF1
    /// for the current DocEntry from the database.
    /// </summary>
    public static class RefreshButton
    {
        private const string TARGET_FORM = "3002";        // Marketing Document Drafts
        private const string BTN_REFRESH_ID = "btnRfsh";  // Unique ID on the form
        private const string BTN_CAPTION = "Refresh";

        public static void Wire()
        {
            Application.SBO_Application.ItemEvent += OnItemEvent;
        }

        private static void OnItemEvent(string formUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            if (pVal.FormTypeEx != TARGET_FORM) return;

            // Create the button after Cancel
            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && !pVal.Before_Action)
            {
                try
                {
                    var f = Application.SBO_Application.Forms.Item(formUID);

                    bool exists = true;
                    try { var _ = f.Items.Item(BTN_REFRESH_ID); } catch { exists = false; }
                    if (!exists)
                    {
                        Item cancel;
                        try { cancel = f.Items.Item("2"); } // Cancel on most system forms
                        catch { cancel = f.Items.Item("3"); } // rare fallback

                        var btn = f.Items.Add(BTN_REFRESH_ID, BoFormItemTypes.it_BUTTON);
                        btn.AffectsFormMode = false;
                        btn.Top = cancel.Top;
                        btn.Height = cancel.Height;
                        btn.Width = cancel.Width;
                        btn.FromPane = cancel.FromPane;
                        btn.ToPane = cancel.ToPane;

                        const int GAP = 6;
                        int desiredLeft = cancel.Left + cancel.Width + GAP; // place AFTER Cancel
                        if (desiredLeft + btn.Width > f.Left + f.Width - 10)
                            desiredLeft = cancel.Left - (btn.Width + GAP);  // fallback left if no space
                        btn.Left = desiredLeft;

                        ((Button)btn.Specific).Caption = BTN_CAPTION;
                    }
                }
                catch (Exception ex)
                {
                    Application.SBO_Application.StatusBar.SetText(
                        $"Refresh button add failed: {ex.Message}",
                        BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }

            // Click: re-query ODRF/DRF1 and reload UI
            if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED &&
                pVal.ItemUID == BTN_REFRESH_ID && !pVal.Before_Action)
            {
                try
                {
                    var f = Application.SBO_Application.Forms.Item(formUID);
                    f.Freeze(true);

                    // 1) Read current DocEntry from bound datasource (ODRF)
                    var dsHdr = f.DataSources.DBDataSources.Item("ODRF");
                    string docEntry = dsHdr.GetValue("DocEntry", 0).Trim();

                    if (string.IsNullOrEmpty(docEntry))
                        throw new Exception("Cannot determine current DocEntry for ODRF.");

                    // 2) Build conditions: DocEntry = current
                    Conditions hdrCond = (Conditions)Application.SBO_Application
                        .CreateObject(BoCreatableObjectType.cot_Conditions);
                    var c1 = hdrCond.Add();
                    c1.Alias = "DocEntry";
                    c1.Operation = BoConditionOperation.co_EQUAL;
                    c1.CondVal = docEntry;

                    // 3) Query ODRF (header) fresh
                    dsHdr.Query(hdrCond);

                    // 4) Query DRF1 (lines) fresh
                    var dsLin = f.DataSources.DBDataSources.Item("DRF1");
                    Conditions linCond = (Conditions)Application.SBO_Application
                        .CreateObject(BoCreatableObjectType.cot_Conditions);
                    var c2 = linCond.Add();
                    c2.Alias = "DocEntry";
                    c2.Operation = BoConditionOperation.co_EQUAL;
                    c2.CondVal = docEntry;
                    dsLin.Query(linCond);

                    // 5) Push fresh data into matrices and let header fields rebind
                    for (int i = 1; i <= f.Items.Count; i++) // UI API is 1-based
                    {
                        var it = f.Items.Item(i);
                        if (it.Type == BoFormItemTypes.it_MATRIX)
                        {
                            var m = (Matrix)it.Specific;
                            m.LoadFromDataSource();
                            m.AutoResizeColumns();
                        }
                    }

                    f.Freeze(false);

                    Application.SBO_Application.StatusBar.SetText(
                        "Draft reloaded from ODRF/DRF1.", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                }
                catch (Exception ex)
                {
                    try { Application.SBO_Application.Forms.Item(formUID).Freeze(false); } catch { }
                    Application.SBO_Application.StatusBar.SetText(
                        $"Refresh failed: {ex.Message}",
                        BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }
        }
    }
}
