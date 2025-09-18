using System.Collections.Generic;
using System.Text;
using SAPbouiCOM;
using SAPbobsCOM;
using Application = SAPbouiCOM.Framework.Application;

namespace SO_Approval
{
    public static class ApprovedButton
    {
        private const string TARGET_FORM = "3002"; // Marketing Document Drafts
        private const string BTN_APPROVE_ID = "btnApprv";
        private const string MSG_SUBJECT = "Document generation approved"; // exact subject from Messages/Alerts
        private static SAPbobsCOM.Company _cmp;

        public static void Wire()
        {
            Application.SBO_Application.ItemEvent += OnItemEvent;
        }

        private static void OnItemEvent(string formUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            // Add button when the form loads
            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && !pVal.Before_Action && pVal.FormTypeEx == TARGET_FORM)
            {
                var f = Application.SBO_Application.Forms.Item(formUID);

                bool hasButton = true;
                try { var _ = f.Items.Item(BTN_APPROVE_ID); } catch { hasButton = false; }

                if (!hasButton)
                {
                    // try set position for Approved Button 
                    Item anchor;
                    try { anchor = f.Items.Item("2"); } catch { anchor = f.Items.Item("1"); }
                    // Button size
                    var btn = f.Items.Add(BTN_APPROVE_ID, BoFormItemTypes.it_BUTTON);
                    btn.Top = anchor.Top;
                    btn.Left = anchor.Left + anchor.Width + 5;
                    btn.Height = anchor.Height;
                    btn.Width = anchor.Width;
                    ((Button)btn.Specific).Caption = "Approved";
                }
            }

            // Click handler
            if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED && !pVal.Before_Action && pVal.ItemUID == BTN_APPROVE_ID)
            {
                try
                {
                    EnsureDI();
                    ConvertSelectedIfApprovedAndMessaged(formUID);
                }
                catch (System.Exception ex)
                {
                    // ⬇️ Route exceptions to System status bar (Form 0 / Item 1 / Var 5)
                    Sys(ex.Message, BoStatusBarMessageType.smt_Error);
                }
            }

            // Keep button aligned on resize (optional)
            if (pVal.EventType == BoEventTypes.et_FORM_RESIZE && !pVal.Before_Action && pVal.FormTypeEx == TARGET_FORM)
            {
                try
                {
                    var f = Application.SBO_Application.Forms.Item(formUID);

                    // If Approve All is present, let ApprovedAll handle both buttons as a cluster
                    bool hasApproveAll = true;
                    try { var _ = f.Items.Item("btnApAll"); } catch { hasApproveAll = false; }

                    if (hasApproveAll) return;

                    // Otherwise, keep single button right-aligned
                    var btn = f.Items.Item(BTN_APPROVE_ID);
                    int w; try { w = f.ClientWidth; } catch { w = f.Width; }
                    btn.Left = w - 10 - btn.Width;
                }
                catch { }
            }

        }


        // === MULTI-SELECT AWARE ===
        private static void ConvertSelectedIfApprovedAndMessaged(string formUID)
        {
            var f = Application.SBO_Application.Forms.Item(formUID);

            int okCount = 0, skippedCount = 0, failCount = 0;
            var lines = new List<string>();
            bool anySelection = false;

            // Freeze for smoother UX during batch work
            try { f.Freeze(true); } catch { }

            // 1) Prefer Matrix "Mtx1" if it exists and has selection(s)
            try
            {
                var m = (Matrix)f.Items.Item("Mtx1").Specific;
                var rows = GetSelectedMatrixRows(m);
                if (rows.Count > 0)
                {
                    anySelection = true;
                    foreach (var row in rows)
                    {
                        TryConvertFromMatrixRow(m, row, ref okCount, ref skippedCount, ref failCount, lines);
                    }
                    ShowBatchSummary(okCount, skippedCount, failCount, lines);
                    return;
                }
            }
            catch { /* not present or not a Matrix */ }

            // 2) Any Matrix on the form (collect all selected rows from all matrices)
            for (int i = 0; i < f.Items.Count; i++)
            {
                try
                {
                    var it = f.Items.Item(i);
                    if (it.Specific is Matrix mx)
                    {
                        var rows = GetSelectedMatrixRows(mx);
                        if (rows.Count == 0) continue;

                        anySelection = true;
                        foreach (var row in rows)
                        {
                            TryConvertFromMatrixRow(mx, row, ref okCount, ref skippedCount, ref failCount, lines);
                        }
                    }
                }
                catch { }
            }
            if (anySelection)
            {
                ShowBatchSummary(okCount, skippedCount, failCount, lines);
                return;
            }

            // 3) Any Grid on the form (iterate all selected rows)
            for (int i = 0; i < f.Items.Count; i++)
            {
                try
                {
                    var it = f.Items.Item(i);
                    if (it.Specific is Grid g)
                    {
                        var dtRows = GetSelectedGridDataRows(g);
                        if (dtRows.Count == 0) continue;

                        anySelection = true;
                        foreach (var dtRow in dtRows)
                        {
                            TryConvertFromGridRow(g, dtRow, ref okCount, ref skippedCount, ref failCount, lines);
                        }
                    }
                }
                catch { }
            }
            if (anySelection)
            {
                ShowBatchSummary(okCount, skippedCount, failCount, lines);
                return;
            }

            // No selection found anywhere
            throw new System.Exception("Select one or more draft rows (Matrix or Grid) first.");
        }

        // Helpers to read & convert from a single MATRIX row
        private static void TryConvertFromMatrixRow(Matrix mtx, int row,
            ref int okCount, ref int skippedCount, ref int failCount, List<string> lines)
        {
            try
            {
                int draftEntry = TryGetIntByTitle(mtx, row, "Draft No.");
                int docNum = draftEntry == 0 ? TryGetIntByTitle(mtx, row, "Document No.") : 0;

                var res = ConvertIfFlowSatisfied(draftEntry, docNum);
                if (res > 0)
                {
                    okCount++;
                    lines.Add($"Draft {(draftEntry > 0 ? draftEntry : docNum)} → SO {res}");
                }
                else
                {
                    skippedCount++;
                }
            }
            catch (System.Exception ex)
            {
                failCount++;
                lines.Add($"Row {row}: {ex.Message}");
            }
        }

        // Helpers to read & convert from a single GRID data row index
        private static void TryConvertFromGridRow(Grid g, int dtRow,
            ref int okCount, ref int skippedCount, ref int failCount, List<string> lines)
        {
            try
            {
                int draftEntry = TryGetIntFromGrid(g, dtRow, new[] { "Draft No.", "DocEntry" });
                int docNum = draftEntry == 0 ? TryGetIntFromGrid(g, dtRow, new[] { "Document No.", "DocNum" }) : 0;

                var res = ConvertIfFlowSatisfied(draftEntry, docNum);
                if (res > 0)
                {
                    okCount++;
                    lines.Add($"Draft {(draftEntry > 0 ? draftEntry : docNum)} → SO {res}");
                }
                else
                {
                    skippedCount++;
                }
            }
            catch (System.Exception ex)
            {
                failCount++;
                lines.Add($"Grid row {dtRow}: {ex.Message}");
            }
        }

        private static List<int> GetSelectedMatrixRows(Matrix m)
        {
            var rows = new List<int>();
            int r = m.GetNextSelectedRow(0, BoOrderType.ot_RowOrder);
            while (r > 0)
            {
                rows.Add(r);
                r = m.GetNextSelectedRow(r, BoOrderType.ot_RowOrder);
            }
            return rows;
        }

        private static List<int> GetSelectedGridDataRows(Grid g)
        {
            var list = new List<int>();
            var sel = g.Rows.SelectedRows;
            if (sel == null || sel.Count == 0) return list;

            for (int k = 0; k < sel.Count; k++)
            {
                int uiRow = sel.Item(k, BoOrderType.ot_RowOrder);
                int dtRow = g.GetDataTableRowIndex(uiRow);
                if (dtRow >= 0) list.Add(dtRow);
            }
            return list;
        }

        private static void ShowBatchSummary(int okCount, int skippedCount, int failCount, List<string> lines)
        {
            // Thaw form if we froze it
            try
            {
                var f = Application.SBO_Application.Forms.ActiveForm;
                f?.Freeze(false);
            }
            catch { }

            // Send summary to System Status Bar (Form 0 / Item 1 / Var 5)
            var head = $"Done. OK: {okCount}, Skipped: {skippedCount}, Failed: {failCount}";
            var headType = okCount > 0 ? BoStatusBarMessageType.smt_Success
                                      : failCount > 0 ? BoStatusBarMessageType.smt_Error
                                      : BoStatusBarMessageType.smt_Warning;
            Sys(head, headType);

            // Stream a few detail lines to the status bar
            int max = System.Math.Min(5, lines.Count);
            for (int i = 0; i < max; i++)
                Sys(lines[i], BoStatusBarMessageType.smt_Warning);


            if (lines.Count > max)
                Sys($"...and {lines.Count - max} more.", BoStatusBarMessageType.smt_Warning);

            if (okCount == 0 && skippedCount > 0)
                Sys("The Documents not approved yet.", BoStatusBarMessageType.smt_Warning);
        }

        // === Core conversion (unchanged logic except using Sys/Info/Ok) ===
        private static int ConvertIfFlowSatisfied(int draftEntry, int docNum)
        {
            if (draftEntry == 0 && docNum == 0) throw new System.Exception("Cannot read draft key.");

            var rs = (Recordset)_cmp.GetBusinessObject(BoObjectTypes.BoRecordset);
            string where = draftEntry > 0 ? $"DocEntry = {draftEntry}" : $"DocNum = {docNum}";
            rs.DoQuery($@"
                SELECT TOP 1 DocEntry, ObjType, ISNULL(WddStatus,'') AS WddStatus
                FROM ODRF 
                WHERE ObjType = '17' AND {where}");

            if (rs.EoF) { Info("Not a Sales Order draft."); return 0; }

            int de = System.Convert.ToInt32(rs.Fields.Item("DocEntry").Value);
            string w = System.Convert.ToString(rs.Fields.Item("WddStatus").Value) ?? ""; // '-', 'W', 'Y'

            if (!string.Equals(w, "Y", System.StringComparison.OrdinalIgnoreCase))
            {
                Info($"Draft {de} not approved yet.");
                return 0;
            }

            if (!InboxHasApprovalForDraft(de))
            {
                Info($"No inbox message '{MSG_SUBJECT}' found for draft {de}. Open Messages/Alerts and check.");
                return 0;
            }

            // Convert draft → Sales Order
            var d = (Documents)_cmp.GetBusinessObject(BoObjectTypes.oDrafts);
            if (!d.GetByKey(de)) throw new System.Exception($"Load draft {de} failed.");
            if (d.DocObjectCode != BoObjectTypes.oOrders) { Info("Draft is not a Sales Order."); return 0; }

            int ret = d.SaveDraftToDocument();
            if (ret != 0) ThrowLastDI();

            // DI returns new object key (DocEntry of created SO)
            int newDocEntry = int.Parse(_cmp.GetNewObjectKey());

            // Load the created Sales Order and read its DocNum
            var so = (Documents)_cmp.GetBusinessObject(BoObjectTypes.oOrders);
            if (!so.GetByKey(newDocEntry)) throw new System.Exception($"Created Sales Order (Entry {newDocEntry}) not found.");

            int newDocNum = so.DocNum;
            Ok($"Draft {de} → Sales Order {newDocNum}");
            return newDocNum;
        }

        // Inbox message check
        private static bool InboxHasApprovalForDraft(int draftEntry)
        {
            var cs = _cmp.GetCompanyService();
            var ms = (SAPbobsCOM.MessagesService)cs.GetBusinessService(SAPbobsCOM.ServiceTypes.MessagesService);
            var inbox = ms.GetInbox();
            for (int i = 0; i < inbox.Count; i++)
            {
                var header = inbox.Item(i);
                var msg = ms.GetMessage(header);
                string subj = msg.Subject ?? "";
                if (!subj.Equals(MSG_SUBJECT, System.StringComparison.OrdinalIgnoreCase)) continue;

                var cols = msg.MessageDataColumns;
                for (int c = 0; c < cols.Count; c++)
                {
                    var col = cols.Item(c);
                    var lines = col.MessageDataLines;

                    // 1) Strong match: linked Business Object (Drafts) + ObjectKey == draftEntry
                    for (int r = 0; r < lines.Count; r++)
                    {
                        var line = lines.Item(r);
                        try
                        {
                            if ((line.Object ?? "").Trim() == ((int)BoObjectTypes.oDrafts).ToString()
                                && (line.ObjectKey ?? "").Trim() == draftEntry.ToString())
                                return true;
                        }
                        catch { /* text-only line */ }
                    }

                    // 2) Fallback: plain text equals the draft entry
                    try
                    {
                        for (int r = 0; r < lines.Count; r++)
                        {
                            var line = lines.Item(r);
                            if ((line.Value ?? "").Trim() == draftEntry.ToString()) return true;
                        }
                    }
                    catch { }
                }
            }
            return false;
        }

        // --- utilities ---
        private static void EnsureDI()
        {
            if (_cmp != null && _cmp.Connected) return;
            _cmp = new SAPbobsCOM.Company();
            string cookie = _cmp.GetContextCookie();
            string ctx = Application.SBO_Application.Company.GetConnectionContext(cookie);
            if (_cmp.SetSboLoginContext(ctx) != 0 || _cmp.Connect() != 0) ThrowLastDI();
        }

        private static int TryGetIntByTitle(Matrix m, int row, string title)
        {
            for (int i = 1; i <= m.Columns.Count; i++)
            {
                var c = m.Columns.Item(i);
                if (string.Equals(c.Title, title, System.StringComparison.OrdinalIgnoreCase))
                {
                    string v = ((EditText)c.Cells.Item(row).Specific).Value;
                    return int.TryParse(v, out var n) ? n : 0;
                }
            }
            return 0;
        }

        private static int TryGetIntFromGrid(Grid g, int dtRow, string[] candidates)
        {
            for (int c = 0; c < g.Columns.Count; c++)
            {
                GridColumn col = g.Columns.Item(c);
                string caption = "";
                try { caption = col.TitleObject?.Caption ?? ""; } catch { }
                foreach (var name in candidates)
                {
                    if (string.Equals(caption, name, System.StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(col.UniqueID, name, System.StringComparison.OrdinalIgnoreCase))
                    {
                        object val = g.DataTable.GetValue(col.UniqueID, dtRow);
                        return int.TryParse(val?.ToString(), out var n) ? n : 0;
                    }
                }
            }
            return 0;
        }

        private static void ThrowLastDI()
        {
            _cmp.GetLastError(out int code, out string msg);
            throw new System.Exception($"DI error {code}: {msg}");
        }

        // === unified System status-bar messaging (compatible overloads) ===
        private static void Sys(string text, BoStatusBarMessageType type = BoStatusBarMessageType.smt_Warning)
        {
            try
            {
                // Preferred: lets you choose Success/Warning/Error icon
                Application.SBO_Application.StatusBar.SetText(text, BoMessageTime.bmt_Short, type);
            }
            catch
            {
                // Fallback for older UI API: only error/non-error
                try
                {
                    bool isError = (type == BoStatusBarMessageType.smt_Error);
                    Application.SBO_Application.SetStatusBarMessage(text, BoMessageTime.bmt_Short, isError);
                }
                catch { /* ignore */ }
            }
        }

        private static void Info(string msg) => Sys(msg, BoStatusBarMessageType.smt_Warning);
        private static void Ok(string msg) => Sys(msg, BoStatusBarMessageType.smt_Success);
    }
}
