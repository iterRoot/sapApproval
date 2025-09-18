using System;
using System.Collections.Generic;
using System.Text;
using SAPbouiCOM;
using SAPbobsCOM;
using Application = SAPbouiCOM.Framework.Application;

namespace SO_Approval
{
    public static class ApprovedAll
    {
        private const string TARGET_FORM = "3002"; // Marketing Document Drafts
        private const string BTN_APPROVE_ID = "btnApAll"; // <= under 10 chars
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
                    // place Approve All to the RIGHT of the "Approved" button if present
                    Item anchor;
                    try { anchor = f.Items.Item("2"); } catch { anchor = f.Items.Item("1"); }

                    var btn = f.Items.Add(BTN_APPROVE_ID, BoFormItemTypes.it_BUTTON);

                    Item btnApproved = null;
                    try { btnApproved = f.Items.Item("btnApprv"); } catch { /* not there yet */ }

                    const int spacing = 5;

                    btn.Top = (btnApproved ?? anchor).Top;
                    btn.Height = (btnApproved ?? anchor).Height;
                    btn.Width = (btnApproved ?? anchor).Width;
                    btn.Left = (btnApproved != null)
                        ? btnApproved.Left + btnApproved.Width + spacing
                        : anchor.Left + anchor.Width + spacing;

                    ((Button)btn.Specific).Caption = "Approve All";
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
                    Application.SBO_Application.StatusBar.SetText(
                        ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                }
            }

            // Keep both buttons aligned on resize
            if (pVal.EventType == BoEventTypes.et_FORM_RESIZE && !pVal.Before_Action && pVal.FormTypeEx == TARGET_FORM)
            {
                try
                {
                    var f = Application.SBO_Application.Forms.Item(formUID);
                    var btnAll = f.Items.Item(BTN_APPROVE_ID);   // Approve All
                    Item btnOne = null;                          // Approved
                    try { btnOne = f.Items.Item("btnApprv"); } catch { }

                    int w; try { w = f.ClientWidth; } catch { w = f.Width; }
                    const int margin = 10;
                    const int spacing = 5;

                    if (btnOne != null)
                    {
                        // Right-align the pair as a cluster: [Approved][Approve All]
                        int clusterWidth = btnOne.Width + spacing + btnAll.Width;
                        int leftStart = w - margin - clusterWidth;

                        btnOne.Left = leftStart;
                        btnAll.Left = leftStart + btnOne.Width + spacing;

                        // keep heights/tops equal
                        btnAll.Top = btnOne.Top;
                        btnAll.Height = btnOne.Height;
                    }
                    else
                    {
                        // Only Approve All exists → just right-align it
                        btnAll.Left = w - margin - btnAll.Width;
                    }
                }
                catch { }
            }
        }

        // === MULTI-SELECT + SELECT-ALL CONFIRM ===
        private static void ConvertSelectedIfApprovedAndMessaged(string formUID)
        {
            var f = Application.SBO_Application.Forms.Item(formUID);

            int okCount = 0, skippedCount = 0, failCount = 0;
            var lines = new List<string>();
            bool anySelection = false;

            try { f.Freeze(true); } catch { }

            // 1) Prefer Matrix "Mtx1" selections
            try
            {
                var m = (Matrix)f.Items.Item("Mtx1").Specific;
                var rows = GetSelectedMatrixRows(m);
                if (rows.Count > 0)
                {
                    anySelection = true;
                    foreach (var row in rows)
                        TryConvertFromMatrixRow(m, row, ref okCount, ref skippedCount, ref failCount, lines);

                    ShowBatchSummary(okCount, skippedCount, failCount, lines);
                    return;
                }
            }
            catch { }

            // 2) Selections on any Matrix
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
            if (anySelection)
            {
                ShowBatchSummary(okCount, skippedCount, failCount, lines);
                return;
            }

            // 3) Selections on any Grid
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
            if (anySelection)
            {
                ShowBatchSummary(okCount, skippedCount, failCount, lines);
                return;
            }

            // === No selection anywhere → SELECT ALL + CONFIRM ===
            var all = CollectAllCandidatesFromForm(f);
            if (all.Count == 0)
            {
                try { f.Freeze(false); } catch { }
                throw new System.Exception("No drafts found in the list.");
            }

            // Pre-check approval status for all (WddStatus = 'Y')
            int approvedCount = 0;
            var approvedIndex = new HashSet<int>();
            for (int i = 0; i < all.Count; i++)
            {
                var c = all[i];
                var status = GetDraftStatus(c.DraftEntry, c.DocNum);
                if (string.Equals(status, "Y", StringComparison.OrdinalIgnoreCase))
                {
                    approvedCount++;
                    approvedIndex.Add(i);
                }
            }

            int total = all.Count;
            int notApproved = total - approvedCount;

            // Build details list (DocEntry, DocNum) for all approved (Y) drafts from ODRF
            var approvedDetails = new List<(int de, int dn)>();
            for (int i = 0; i < all.Count; i++)
            {
                if (!approvedIndex.Contains(i)) continue;
                var info = GetDraftInfo(all[i].DraftEntry, all[i].DocNum); // read from ODRF
                if (info.de != 0 || info.dn != 0) approvedDetails.Add(info);
            }

            // Compose confirmation text
            var sb = new StringBuilder();
            //sb.AppendLine($"Total drafts: {total}");
            sb.AppendLine($"Approval Status (Approved): {approvedDetails.Count}");
            //sb.AppendLine($"Not approved/other: {notApproved}");
            sb.AppendLine();

            int maxLines = 20; // prevent overly long message text
            for (int i = 0; i < approvedDetails.Count && i < maxLines; i++)
            {
                var t = approvedDetails[i];
                sb.AppendLine($"- DocEntry: {t.de}, DocNum: {t.dn}");
            }
            if (approvedDetails.Count > maxLines)
                sb.AppendLine($"... (+{approvedDetails.Count - maxLines} more)");

            sb.AppendLine();
            //sb.AppendLine($"Only approved drafts (Y) with inbox message \"{MSG_SUBJECT}\" will be converted.");
            sb.AppendLine("Continue?");

            int ans = Application.SBO_Application.MessageBox(sb.ToString(), 1, "Yes", "No");
            if (ans != 1)
            {
                try { f.Freeze(false); } catch { }
                Info("Canceled.");
                return;
            }

            // Convert only approved
            for (int i = 0; i < all.Count; i++)
            {
                if (!approvedIndex.Contains(i)) { skippedCount++; continue; }

                var c = all[i];
                try
                {
                    var res = ConvertIfFlowSatisfied(c.DraftEntry, c.DocNum);
                    if (res > 0)
                    {
                        okCount++;
                        lines.Add($"Draft {(c.DraftEntry > 0 ? c.DraftEntry : c.DocNum)} → SO {res}");
                    }
                    else
                    {
                        skippedCount++;
                    }
                }
                catch (System.Exception ex)
                {
                    failCount++;
                    lines.Add($"Row {i + 1}: {ex.Message}");
                }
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
            try
            {
                var f = Application.SBO_Application.Forms.ActiveForm;
                f?.Freeze(false);
            }
            catch { }

            var sb = new StringBuilder();
            sb.AppendLine($"Done. OK: {okCount}, Skipped: {skippedCount}, Failed: {failCount}");
            int shown = 0;
            foreach (var line in lines)
            {
                if (shown++ >= 20) { sb.AppendLine("..."); break; }
                sb.AppendLine("- " + line);
            }
            Application.SBO_Application.MessageBox(sb.ToString());

            if (okCount > 0)
                Ok($"Converted {okCount} draft(s).");
            else if (skippedCount > 0)
                Info($"No conversions; {skippedCount} draft(s) skipped (likely not approved or no inbox message).");
        }

        // === Core conversion ===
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

            if (!string.Equals(w, "Y", StringComparison.OrdinalIgnoreCase))
            {
                Info($"Draft {de} not approved yet.");
                return 0;
            }

            if (!InboxHasApprovalForDraft(de))
            {
                Info($"No inbox message '{MSG_SUBJECT}' found for draft {de}. Open Messages/Alerts and check.");
                return 0;
            }

            var d = (Documents)_cmp.GetBusinessObject(BoObjectTypes.oDrafts);
            if (!d.GetByKey(de)) throw new System.Exception($"Load draft {de} failed.");
            if (d.DocObjectCode != BoObjectTypes.oOrders) { Info("Draft is not a Sales Order."); return 0; }

            int ret = d.SaveDraftToDocument();
            if (ret != 0) ThrowLastDI();

            int newDocEntry = int.Parse(_cmp.GetNewObjectKey());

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
                if (!subj.Equals(MSG_SUBJECT, StringComparison.OrdinalIgnoreCase)) continue;

                var cols = msg.MessageDataColumns;
                for (int c = 0; c < cols.Count; c++)
                {
                    var col = cols.Item(c);
                    var lines = col.MessageDataLines;

                    // 1) Linked business object (Drafts) + ObjectKey == draftEntry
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

        // --- SELECT-ALL helpers ---
        private class Candidate
        {
            public int DraftEntry;
            public int DocNum;
        }

        private static List<Candidate> CollectAllCandidatesFromForm(Form f)
        {
            try
            {
                var m = (Matrix)f.Items.Item("Mtx1").Specific;
                var list = CollectAllFromMatrix(m);
                if (list.Count > 0) return list;
            }
            catch { }

            for (int i = 0; i < f.Items.Count; i++)
            {
                try
                {
                    var it = f.Items.Item(i);
                    if (it.Specific is Matrix mx)
                    {
                        var list = CollectAllFromMatrix(mx);
                        if (list.Count > 0) return list;
                    }
                }
                catch { }
            }

            for (int i = 0; i < f.Items.Count; i++)
            {
                try
                {
                    var it = f.Items.Item(i);
                    if (it.Specific is Grid g)
                    {
                        var list = CollectAllFromGrid(g);
                        if (list.Count > 0) return list;
                    }
                }
                catch { }
            }

            return new List<Candidate>();
        }

        private static List<Candidate> CollectAllFromMatrix(Matrix m)
        {
            var list = new List<Candidate>();
            int n = 0;
            try { n = m.RowCount; } catch { n = 0; }
            for (int row = 1; row <= n; row++)
            {
                int draftEntry = TryGetIntByTitle(m, row, "Draft No.");
                int docNum = draftEntry == 0 ? TryGetIntByTitle(m, row, "Document No.") : 0;
                if (draftEntry == 0 && docNum == 0) continue;
                list.Add(new Candidate { DraftEntry = draftEntry, DocNum = docNum });
            }
            return list;
        }

        private static List<Candidate> CollectAllFromGrid(Grid g)
        {
            var list = new List<Candidate>();
            int n = 0;
            try { n = g.DataTable.Rows.Count; } catch { n = 0; }
            for (int dtRow = 0; dtRow < n; dtRow++)
            {
                int draftEntry = TryGetIntFromGrid(g, dtRow, new[] { "Draft No.", "DocEntry" });
                int docNum = draftEntry == 0 ? TryGetIntFromGrid(g, dtRow, new[] { "Document No.", "DocNum" }) : 0;
                if (draftEntry == 0 && docNum == 0) continue;
                list.Add(new Candidate { DraftEntry = draftEntry, DocNum = docNum });
            }
            return list;
        }

        // Read ODRF.WddStatus for a draft (returns "", "W", "Y", etc.)
        private static string GetDraftStatus(int draftEntry, int docNum)
        {
            var rs = (Recordset)_cmp.GetBusinessObject(BoObjectTypes.BoRecordset);
            string where = draftEntry > 0 ? $"DocEntry = {draftEntry}" : $"DocNum = {docNum}";
            rs.DoQuery($@"
                SELECT TOP 1 ISNULL(WddStatus,'') AS WddStatus
                FROM ODRF 
                WHERE ObjType = '17' AND {where}");
            if (rs.EoF) return "";
            return System.Convert.ToString(rs.Fields.Item("WddStatus").Value) ?? "";
        }

        // Read DocEntry & DocNum from ODRF for the given key (DocEntry or DocNum)
        private static (int de, int dn) GetDraftInfo(int draftEntry, int docNum)
        {
            var rs = (Recordset)_cmp.GetBusinessObject(BoObjectTypes.BoRecordset);
            string where = draftEntry > 0 ? $"DocEntry = {draftEntry}" : $"DocNum = {docNum}";
            rs.DoQuery($@"
                SELECT TOP 1 DocEntry, DocNum
                FROM ODRF
                WHERE ObjType = '17' AND {where}");

            if (rs.EoF) return (0, 0);
            int de = Convert.ToInt32(rs.Fields.Item("DocEntry").Value);
            int dn = Convert.ToInt32(rs.Fields.Item("DocNum").Value);
            return (de, dn);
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
                GridColumn col = g.Columns.Item(c);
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
            throw new System.Exception($"DI error {code}: {msg}");
        }

        private static void Info(string msg) =>
            Application.SBO_Application.StatusBar.SetText(msg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);

        private static void Ok(string msg) =>
            Application.SBO_Application.StatusBar.SetText(msg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
    }
}
