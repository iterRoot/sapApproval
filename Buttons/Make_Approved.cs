// Buttons/Make_Approved.cs
using System;
using System.Collections.Generic;
using System.Text;
using SAPbobsCOM;
using SAPbouiCOM;
using Application = SAPbouiCOM.Framework.Application;

namespace SO_Approval.Buttons
{
    public static class Make_Approved
    {
        private const string TARGET_FORM = "3002";                 // Marketing Document Drafts
        private const string BTN_MAKE_APPROVE = "btnMakeApp";      // Button ID
        private const string MSG_SUBJECT = "Document generation Approved"; // Inbox subject text to confirm approval
        private static SAPbobsCOM.Company _cmp;

        public static void Wire()
        {
            Application.SBO_Application.ItemEvent += OnItemEvent;
        }

        private static void OnItemEvent(string formUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                if (pVal.FormTypeEx != TARGET_FORM) return;

                // Add & position button on form load
                if (pVal.EventType == BoEventTypes.et_FORM_LOAD && !pVal.Before_Action)
                {
                    var f = Application.SBO_Application.Forms.Item(formUID);

                    bool hasButton = true;
                    try { var _ = f.Items.Item(BTN_MAKE_APPROVE); } catch { hasButton = false; }

                    if (!hasButton)
                    {
                        var anchor = TryGetItem(f, "2") ?? TryGetItem(f, "1"); // Prefer Cancel ("2"), else OK ("1")
                        if (anchor != null)
                        {
                            var btn = f.Items.Add(BTN_MAKE_APPROVE, BoFormItemTypes.it_BUTTON);
                            ((Button)btn.Specific).Caption = "Make Approved";

                            // Mirror behavior/size to system buttons
                            btn.Top = anchor.Top;
                            btn.Left = anchor.Left + anchor.Width + 6;
                            btn.Height = anchor.Height;
                            btn.Width = Math.Max(anchor.Width, 80);
                            try { btn.FromPane = anchor.FromPane; btn.ToPane = anchor.ToPane; } catch { }
                            try { btn.RightJustified = anchor.RightJustified; } catch { }
                        }
                    }

                    PositionAfterCancel(f);
                }

                // Keep glued to Cancel on resize
                if (pVal.EventType == BoEventTypes.et_FORM_RESIZE && !pVal.Before_Action)
                {
                    var f = Application.SBO_Application.Forms.Item(formUID);
                    PositionAfterCancel(f);
                }

                // Click handler
                if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED && !pVal.Before_Action && pVal.ItemUID == BTN_MAKE_APPROVE)
                {
                    EnsureDI();
                    ConvertSelectedIfApprovedAndMessaged(formUID);
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.StatusBar.SetText(
                    ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
        }

        // === Layout helpers ===
        private static Item TryGetItem(Form f, string id)
        {
            try { return f.Items.Item(id); } catch { return null; }
        }

        private static void PositionAfterCancel(Form f)
        {
            Item btn = TryGetItem(f, BTN_MAKE_APPROVE);
            if (btn == null) return;

            Item cancel = TryGetItem(f, "2") ?? TryGetItem(f, "5");
            if (cancel == null) return;

            btn.Top = cancel.Top;
            btn.Left = cancel.Left + cancel.Width + 6;
            btn.Height = cancel.Height;
            btn.Width = Math.Max(cancel.Width, 80);
            try { btn.FromPane = cancel.FromPane; btn.ToPane = cancel.ToPane; } catch { }
            try { btn.RightJustified = cancel.RightJustified; } catch { }
        }

        // === MULTI-SELECT AWARE ===
        private static void ConvertSelectedIfApprovedAndMessaged(string formUID)
        {
            var f = Application.SBO_Application.Forms.Item(formUID);

            int okCount = 0, skippedCount = 0, failCount = 0;
            var lines = new List<string>();
            bool anySelection = false;

            try { f.Freeze(true); } catch { }

            try
            {
                // 1) Prefer Matrix "Mtx1"
                try
                {
                    var m = (Matrix)f.Items.Item("Mtx1").Specific;
                    var rows = GetSelectedMatrixRows(m);
                    if (rows.Count > 0)
                    {
                        anySelection = true;
                        foreach (var row in rows)
                            TryConvertFromMatrixRow(m, row, ref okCount, ref skippedCount, ref failCount, lines);
                    }
                }
                catch { /* ignore */ }

                // 2) Any Matrix
                if (!anySelection)
                {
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
                                    TryConvertFromMatrixRow(mx, row, ref okCount, ref skippedCount, ref failCount, lines);
                            }
                        }
                        catch { }
                    }
                }

                // 3) Any Grid
                if (!anySelection)
                {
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
                                    TryConvertFromGridRow(g, dtRow, ref okCount, ref skippedCount, ref failCount, lines);
                            }
                        }
                        catch { }
                    }
                }

                if (!anySelection)
                    throw new Exception("Select one or more draft rows (Matrix or Grid) first.");
            }
            finally
            {
                try { f.Freeze(false); } catch { }
            }

            ShowBatchSummary(okCount, skippedCount, failCount, lines);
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
                if (res > 0) { okCount++; lines.Add($"Draft {(draftEntry > 0 ? draftEntry : docNum)} → SO {res}"); }
                else { skippedCount++; }
            }
            catch (Exception ex)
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
                if (res > 0) { okCount++; lines.Add($"Draft {(draftEntry > 0 ? draftEntry : docNum)} → SO {res}"); }
                else { skippedCount++; }
            }
            catch (Exception ex)
            {
                failCount++;
                lines.Add($"Grid row {dtRow}: {ex.Message}");
            }
        }

        private static List<int> GetSelectedMatrixRows(Matrix m)
        {
            var rows = new List<int>();
            int r = m.GetNextSelectedRow(0, BoOrderType.ot_RowOrder);
            while (r > 0) { rows.Add(r); r = m.GetNextSelectedRow(r, BoOrderType.ot_RowOrder); }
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
            var sb = new StringBuilder();
            sb.AppendLine($"Done. OK: {okCount}, Skipped: {skippedCount}, Failed: {failCount}");
            int shown = 0;
            foreach (var line in lines)
            {
                if (shown++ >= 20) { sb.AppendLine("..."); break; }
                sb.AppendLine("- " + line);
            }
            Application.SBO_Application.MessageBox(sb.ToString());

            if (okCount > 0) Ok($"Converted {okCount} draft(s).");
            else if (skippedCount > 0) Info($"No conversions; {skippedCount} draft(s) skipped (not approved or no inbox message).");
        }

        // === Core conversion with W -> Y flip when inbox message confirms ===
        private static int ConvertIfFlowSatisfied(int draftEntry, int docNum)
        {
            if (draftEntry == 0 && docNum == 0) throw new Exception("Cannot read draft key.");

            var rs = (SAPbobsCOM.Recordset)_cmp.GetBusinessObject(BoObjectTypes.BoRecordset);
            string where = draftEntry > 0 ? $"DocEntry = {draftEntry}" : $"DocNum = {docNum}";
            rs.DoQuery($@"
                SELECT TOP 1 DocEntry, ObjType, ISNULL(WddStatus,'') AS WddStatus
                FROM ODRF 
                WHERE ObjType = '17' AND {where}");

            if (rs.EoF) { Info("Not a Sales Order draft."); return 0; }

            int de = Convert.ToInt32(rs.Fields.Item("DocEntry").Value);
            string w = Convert.ToString(rs.Fields.Item("WddStatus").Value) ?? ""; // '-', 'W', 'Y'

            // If waiting (W) but you have the inbox message, flip to Y and continue
            if (string.Equals(w, "W", StringComparison.OrdinalIgnoreCase))
            {
                if (!InboxHasApprovalForDraft(de))
                {
                    Info($"Draft {de} is pending approval (status W). No inbox message '{MSG_SUBJECT}'.");
                    return 0;
                }

                // Force W -> Y via SQL on ODRF
                ForceApproveDraft(de);

                // Re-check
                rs.DoQuery($@"SELECT ISNULL(WddStatus,'') AS W FROM ODRF WHERE DocEntry = {de}");
                w = Convert.ToString(rs.Fields.Item("W").Value) ?? "";
                if (!string.Equals(w, "Y", StringComparison.OrdinalIgnoreCase))
                    throw new Exception($"Could not switch draft {de} to approved (status still '{w}').");
            }

            // Must be Y by now
            if (!string.Equals(w, "Y", StringComparison.OrdinalIgnoreCase))
            {
                Info($"Draft {de} not approved yet (status '{w}').");
                return 0;
            }

            // Convert draft → Sales Order
            var d = (Documents)_cmp.GetBusinessObject(BoObjectTypes.oDrafts);
            if (!d.GetByKey(de)) throw new Exception($"Load draft {de} failed.");
            if (d.DocObjectCode != BoObjectTypes.oOrders) { Info("Draft is not a Sales Order."); return 0; }

            int ret = d.SaveDraftToDocument();
            if (ret != 0) ThrowLastDI();

            int newDocEntry = int.Parse(_cmp.GetNewObjectKey());

            var so = (Documents)_cmp.GetBusinessObject(BoObjectTypes.oOrders);
            if (!so.GetByKey(newDocEntry)) throw new Exception($"Created Sales Order (Entry {newDocEntry}) not found.");

            int newDocNum = so.DocNum;
            Ok($"Draft {de} → Sales Order {newDocNum}");
            return newDocNum;
        }

        // Flip WddStatus from W -> Y (SQL Server). If you prefer SAP-supported route, replace with ApprovalRequestsService.
        private static void ForceApproveDraft(int draftEntry)
        {
            var rs = (SAPbobsCOM.Recordset)_cmp.GetBusinessObject(BoObjectTypes.BoRecordset);
            rs.DoQuery($@"UPDATE ODRF SET WddStatus = 'Y' 
                          WHERE DocEntry = {draftEntry} AND WddStatus = 'W'");
        }

        // Check inbox for the approval message referencing this draft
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
                if (!subj.Equals(MSG_SUBJECT, StringComparison.OrdinalIgnoreCase)) continue;

                var cols = msg.MessageDataColumns;
                for (int c = 0; c < cols.Count; c++)
                {
                    var col = cols.Item(c);
                    var lines = col.MessageDataLines;

                    // 1) Strong match: business object + key
                    for (int r = 0; r < lines.Count; r++)
                    {
                        var line = lines.Item(r);
                        try
                        {
                            if ((line.Object ?? "").Trim() == ((int)BoObjectTypes.oDrafts).ToString()
                                && (line.ObjectKey ?? "").Trim() == draftEntry.ToString())
                                return true;
                        }
                        catch { }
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
                if (string.Equals(c.Title, title, StringComparison.OrdinalIgnoreCase))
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
                var col = g.Columns.Item(c);
                string caption = "";
                try { caption = col.TitleObject?.Caption ?? ""; } catch { }

                foreach (var name in candidates)
                {
                    if (string.Equals(caption, name, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(col.UniqueID, name, StringComparison.OrdinalIgnoreCase))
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
            throw new Exception($"DI error {code}: {msg}");
        }

        private static void Info(string msg) =>
            Application.SBO_Application.StatusBar.SetText(msg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);

        private static void Ok(string msg) =>
            Application.SBO_Application.StatusBar.SetText(msg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
    }
}
