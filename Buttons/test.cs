using System;
using SAPbouiCOM;
using SAPbobsCOM;
using Application = SAPbouiCOM.Framework.Application;

namespace SO_Approval.Buttons
{
    class test
    {

            private const string TARGET_FORM = "50105";     // system/custom form type
            private const string BTN_Approved_ID = "btnApp"; // must be unique on the form
            private const string BTN_CAPTION = "Approved";

            // Optional: limit to certain object types (e.g., Sales Orders = 17). Leave null for all.
            private static readonly int[] ObjTypesFilter = null; // e.g., new[] { 17 };

            // Keep DI company reference explicit (avoid SAPbouiCOM.Company ambiguity)
            private static SAPbobsCOM.Company _cmp;

            /// <summary>Call once at startup if you establish the DI connection yourself.</summary>
            public static void SetCompany(SAPbobsCOM.Company cmp) => _cmp = cmp;

            /// <summary>Hook once at AddOn startup.</summary>
            public static void Wire()
            {
                Application.SBO_Application.ItemEvent += OnItemEvent;
            }

            private static void OnItemEvent(string formUID, ref ItemEvent pVal, out bool BubbleEvent)
            {
                BubbleEvent = true;

                // NOTE: For system forms, UI items must be added DURING et_FORM_LOAD with Before_Action = true.
                if (pVal.EventType == BoEventTypes.et_FORM_LOAD &&
                    pVal.Before_Action &&                  // << crucial
                    pVal.FormTypeEx == TARGET_FORM)
                {
                    try
                    {
                        var frm = Application.SBO_Application.Forms.Item(formUID);
                        EnsureButton(frm);
                    }
                    catch (Exception ex)
                    {
                        // Why: FORM_LOAD is sensitive; fail fast but keep BubbleEvent = true to not block SAP.
                        StatusErr($"Failed to add button on load: {ex.Message}");
                    }
                }

                // Handle click AFTER action completes so we don't interfere with default behavior.
                if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED &&
                    !pVal.Before_Action &&
                    pVal.FormTypeEx == TARGET_FORM &&
                    pVal.ItemUID == BTN_Approved_ID)
                {
                    try
                    {
                        var frm = Application.SBO_Application.Forms.Item(formUID);
                        OnApprovedClicked(frm);
                    }
                    catch (Exception ex)
                    {
                        StatusErr($"Approved button run failed: {ex.Message}");
                    }
                }
            }

            private static void EnsureButton(Form frm)
            {
                // Skip if already added
                try { var _ = frm.Items.Item(BTN_Approved_ID); return; } catch { /* not found -> add */ }

                // Try to place to the RIGHT of Cancel ("2") else OK ("1")
                Item anchor = null;
                try { anchor = frm.Items.Item("2"); } catch { }
                if (anchor == null) { try { anchor = frm.Items.Item("1"); } catch { } }

                var btn = frm.Items.Add(BTN_Approved_ID, BoFormItemTypes.it_BUTTON);
                btn.Enabled = true;
                btn.AffectsFormMode = false; // why: avoid switching modes on click

                if (anchor != null)
                {
                    btn.Top = anchor.Top;
                    btn.Left = anchor.Left + anchor.Width + 5;
                    btn.Height = anchor.Height;
                    btn.Width = anchor.Width;
                }
                else
                {
                    // Fallback placement
                    btn.Top = Math.Max(10, frm.Height - 60);
                    btn.Left = 10;
                    btn.Height = 19;
                    btn.Width = 160;
                }

                ((Button)btn.Specific).Caption = BTN_CAPTION;
            }

            private static void OnApprovedClicked(Form frm)
            {
                // TODO: plug your real logic here (e.g., query approvals, DI updates, open layout).
                // Keep a visible proof it works for now.
                StatusMsg("Approved action executed.");
            }

            // Status bar helpers
            private static void StatusMsg(string s) =>
                Application.SBO_Application.StatusBar.SetText(s, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);

            private static void StatusErr(string s) =>
                Application.SBO_Application.StatusBar.SetText(s, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
        
    }
}
