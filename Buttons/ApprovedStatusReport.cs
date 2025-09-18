// File: src/SO_Approval/ApprovedStatusReport.cs
using System;
using System.Collections.Generic;
using SAPbouiCOM;
using SAPbobsCOM;
using Application = SAPbouiCOM.Framework.Application;

namespace SO_Approval
{
    public static class ApprovedStatusReport
    {
        private const string TARGET_FORM = "50105";                 // Approval Status Report
        private const string BTN_Approved_ID = "btnApp";            // unique ItemUID
        private const string BTN_CAPTION = "Approved";
        private const string OBJTYPE_ORDERS = "17";                 // Sales Order
        private const string MSG_SUBJECT = "Document generation approved"; // Messages/Alerts subject
        private const bool REQUIRE_INBOX_SUBJECT = false;           // set true if you want inbox guard

        private static SAPbobsCOM.Company _cmp;                     // DI company

        /// <summary>Optional: call once at startup if you already established DI connection.</summary>
        public static void SetCompany(SAPbobsCOM.Company cmp) => _cmp = cmp;

        public static void Wire()
        {
            Application.SBO_Application.ItemEvent += OnItemEvent;
        }

        // ======================= UI EVENTS ===================================

        private static void OnItemEvent(string formUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            // Add the button AFTER the form loads to avoid UI timing issues
            if (pVal.EventType == BoEventTypes.et_FORM_LOAD && !pVal.Before_Action && pVal.FormTypeEx == TARGET_FORM)
            {
                try
                {
                    var f = Application.SBO_Application.Forms.Item(formUID);

                    bool hasButton = true;
                    try { var _ = f.Items.Item(BTN_Approved_ID); } catch { hasButton = false; }

                    if (!hasButton)
                    {
                        Item anchor;
                        try { anchor = f.Items.Item("2"); } catch { anchor = f.Items.Item("1"); }

                        var btn = f.Items.Add(BTN_Approved_ID, BoFormItemTypes.it_BUTTON);
                        btn.Top = anchor.Top;
                        btn.Left = anchor.Left + anchor.Width + 5;
                        btn.Height = anchor.Height;
                        btn.Width = Math.Max(anchor.Width, 90);
                        ((Button)btn.Specific).Caption = BTN_CAPTION;
                    }
                }
                catch (Exception ex)
                {
                    Sys($"Failed to add '{BTN_CAPTION}' button: {ex.Message}", BoStatusBarMessageType.smt_Error);
                }
            }

            // Handle button click
            if (pVal.EventType == BoEventTypes.et_ITEM_PRESSED && !pVal.Before_Action &&
                pVal.FormTypeEx == TARGET_FORM && pVal.ItemUID == BTN_Approved_ID)
            {
                try
                {
                    var f = Application.SBO_Application.Forms.Item(formUID);
                    HandleApprovedClick(f);
                }
                catch (Exception ex)
                {
                    Sys($"Approved action failed: {ex.Message}", BoStatusBarMessageType.smt_Error);
                }
            }
        }

        private static void HandleApprovedClick(Form f)
        {
            EnsureDI();

            int okCount = 0, skippedCount = 0, failCount = 0;
            var lines = new List<string>();

            try
            {
                f.Freeze(true);

                // Prefer Grid; fallback to Matrix if needed
                Grid grid = FindFirstGrid(f);
                if (grid != null)
                {
                    var rows = GetSelectedGridDataRows(grid);
                    if (rows.Count == 0) { Info("Select at least one row in the grid."); return; }

                    foreach (var dtRow in rows)
                        TryConvertFromGridRow(grid, dtRow, ref okCount, ref skippedCount, ref failCount, lines);

                    ShowBatchSummary(okCount, skippedCount, failCount, lines);
                    return;
                }

                Matrix mtx = FindFirstMatrix(f);
                if (mtx != null)
                {
                    var rows = GetSelectedMatrixRows(mtx);
                    if (rows.Count == 0) { Info("Select at least one row in the matrix."); return; }

                    foreach (var row in rows)
                        TryConvertFromMatrixRow(mtx, row, ref okCount, ref skippedCount, ref failCount, lines);

                    ShowBatchSummary(okCount, skippedCount, failCount, lines);
                    return;
                }

                Info("No Grid/Matrix found on this report.");
            }
            finally
            {
                try { f.Freeze(false); } catch { /* ignore */ }
            }
        }

        // ======================= ROW CONVERSION ==============================

        private static void TryConvertFromGridRow(Grid g, int dtRow,
            ref int okCount, ref int skippedCount, ref int failCount, List<string> lines)
        {
            try
            {
                // 1) Try "Draft Key" (ODRF.DocEntry) from the screenshot
                int draftEntry = TryGetIntFromGrid(g, dtRow, new[] { "Draft Key" });

                // 2) Else fallback to "Document Draft No." (ODRF.DocNum) -> resolve to ODRF.DocEntry
                if (draftEntry == 0)
                {
                    int draftDocNum = TryGetIntFromGrid(g, dtRow, new[] { "Document Draft No." });
                    if (draftDocNum > 0)
                        draftEntry = ResolveDraftEntryFromDraftDocNum(draftDocNum);
                }

                // 3) If you happen to show WddCode, we can resolve via OWDD
                if (draftEntry == 0)
                {
                    int wddCode = TryGetIntFromGrid(g, dtRow, new[] { "WddCode", "WDD Code", "Approval Request" });
                    if (wddCode > 0) draftEntry = ResolveDraftEntryFromWddCode(wddCode);
                }

                if (draftEntry == 0) throw new Exception("Cannot read Draft Key / Draft Doc No.");

                int newDocNum = ConvertIfFlowSatisfied(draftEntry);
                if (newDocNum > 0)
                {
                    okCount++;
                    lines.Add($"Draft {draftEntry} → SO {newDocNum}");
                }
                else
                {
                    skippedCount++;
                }
            }
            catch (Exception ex)
            {
                failCount++;
                lines.Add($"Grid row {dtRow}: {ex.Message}");
            }
        }

        private static void TryConvertFromMatrixRow(Matrix mtx, int row,
            ref int okCount, ref int skippedCount, ref int failCount, List<string> lines)
        {
            try
            {
                int draftEntry = TryGetIntByTitle(mtx, row, "Draft Key");
                if (draftEntry == 0)
                {
                    int draftDocNum = TryGetIntByTitle(mtx, row, "Document Draft No.");
                    if (draftDocNum > 0)
                        draftEntry = ResolveDraftEntryFromDraftDocNum(draftDocNum);
                }
                if (draftEntry == 0)
                {
                    int wddCode = TryGetIntByTitle(mtx, row, "WddCode");
                    if (wddCode > 0) draftEntry = ResolveDraftEntryFromWddCode(wddCode);
                }

                if (draftEntry == 0) throw new Exception("Cannot read Draft Key / Draft Doc No.");

                int newDocNum = ConvertIfFlowSatisfied(draftEntry);
                if (newDocNum > 0)
                {
                    okCount++;
                    lines.Add($"Draft {draftEntry} → SO {newDocNum}");
                }
                else
                {
                    skippedCount++;
                }
            }
            catch (Exception ex)
            {
                failCount++;
                lines.Add($"Row {row}: {ex.Message}");
            }
        }

        // ======================= CORE CONVERSION LOGIC =======================

        /// <summary>
        /// Convert DraftEntry -> Sales Order if OWDD says fully approved:
        /// requires Status='Y' AND ProcesStat='Y' for ObjType=17.
        /// </summary>
        private static int ConvertIfFlowSatisfied(int draftEntry)
        {
            EnsureDI();

            var rs = (Recordset)_cmp.GetBusinessObject(BoObjectTypes.BoRecordset);
            rs.DoQuery($@"
                SELECT TOP 1 WddCode, DraftEntry, ObjType, Status, ProcesStat
                FROM OWDD
                WHERE ObjType = '{OBJTYPE_ORDERS}' AND DraftEntry = {draftEntry}
                ORDER BY StpUpdated DESC, CreateDate DESC, CreateTime DESC");

            if (rs.EoF)
            {
                Info("Not a Sales Order draft (OWDD row not found).");
                return 0;
            }

            string status = Convert.ToString(rs.Fields.Item("Status").Value ?? "");
            string proces = Convert.ToString(rs.Fields.Item("ProcesStat").Value ?? "");

            if (!status.Equals("Y", StringComparison.OrdinalIgnoreCase) ||
                !proces.Equals("Y", StringComparison.OrdinalIgnoreCase))
            {
                Info($"Draft {draftEntry} not fully approved (Status='{status}', ProcesStat='{proces}').");
                return 0;
            }

            if (REQUIRE_INBOX_SUBJECT && !InboxHasApprovalForDraft(draftEntry))
            {
                Info($"No inbox message '{MSG_SUBJECT}' for draft {draftEntry}.");
                return 0;
            }

            // Load the draft and convert to Sales Order
            var d = (Documents)_cmp.GetBusinessObject(BoObjectTypes.oDrafts);
            if (!d.GetByKey(draftEntry)) throw new Exception($"Load draft {draftEntry} failed.");
            if (d.DocObjectCode != BoObjectTypes.oOrders) { Info("Draft is not a Sales Order."); return 0; }

            int ret = d.SaveDraftToDocument();
            if (ret != 0) ThrowLastDI();

            int newDocEntry = int.Parse(_cmp.GetNewObjectKey());
            var so = (Documents)_cmp.GetBusinessObject(BoObjectTypes.oOrders);
            if (!so.GetByKey(newDocEntry)) throw new Exception($"Created Sales Order (Entry {newDocEntry}) not found.");
            int newDocNum = so.DocNum;

            Ok($"Draft {draftEntry} → Sales Order {newDocNum}");
            return newDocNum;
        }

        // ======================= RESOLVERS ===================================

        /// <summary>Map UI "Document Draft No." (ODRF.DocNum) -> ODRF.DocEntry.</summary>
        private static int ResolveDraftEntryFromDraftDocNum(int draftDocNum)
        {
            EnsureDI();
            var rs = (Recordset)_cmp.GetBusinessObject(BoObjectTypes.BoRecordset);
            rs.DoQuery($@"
                SELECT TOP 1 DocEntry
                FROM ODRF
                WHERE ObjType = '{OBJTYPE_ORDERS}' AND DocNum = {draftDocNum}");
            return rs.EoF ? 0 : Convert.ToInt32(rs.Fields.Item("DocEntry").Value);
        }

        /// <summary>Map OWDD.WddCode (approval request id) -> OWDD.DraftEntry.</summary>
        private static int ResolveDraftEntryFromWddCode(int wddCode)
        {
            EnsureDI();
            var rs = (Recordset)_cmp.GetBusinessObject(BoObjectTypes.BoRecordset);
            rs.DoQuery($@"
                SELECT TOP 1 DraftEntry
                FROM OWDD
                WHERE ObjType = '{OBJTYPE_ORDERS}' AND WddCode = {wddCode}
                ORDER BY StpUpdated DESC, CreateDate DESC, CreateTime DESC");
            return rs.EoF ? 0 : Convert.ToInt32(rs.Fields.Item("DraftEntry").Value);
        }

        private static bool InboxHasApprovalForDraft(int draftEntry)
        {
            EnsureDI();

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

                    // Match via Object/ObjectKey
                    for (int r = 0; r < lines.Count; r++)
                    {
                        var line = lines.Item(r);
                        try
                        {
                            if ((line.Object ?? "").Trim() == ((int)BoObjectTypes.oDrafts).ToString()
                                && (line.ObjectKey ?? "").Trim() == draftEntry.ToString())
                                return true;
                        }
                        catch { /* ignore */ }
                    }

                    // Fallback: any line value equals the draftEntry
                    for (int r = 0; r < lines.Count; r++)
                    {
                        var line = lines.Item(r);
                        if ((line.Value ?? "").Trim() == draftEntry.ToString())
                            return true;
                    }
                }
            }
            return false;
        }

        // ======================= UI HELPERS ==================================

        private static Grid FindFirstGrid(Form f)
        {
            for (int i = 1; i <= f.Items.Count; i++)
            {
                try
                {
                    var it = f.Items.Item(i);
                    if (!it.Visible) continue;
                    if (it.Specific is Grid g) return g;
                }
                catch { /* ignore */ }
            }
            return null;
        }

        private static Matrix FindFirstMatrix(Form f)
        {
            for (int i = 1; i <= f.Items.Count; i++)
            {
                try
                {
                    var it = f.Items.Item(i);
                    if (!it.Visible) continue;
                    if (it.Specific is Matrix m) return m;
                }
                catch { /* ignore */ }
            }
            return null;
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

        private static int TryGetIntFromGrid(Grid g, int dtRow, string[] candidates)
        {
            for (int c = 0; c < g.Columns.Count; c++)
            {
                GridColumn col = g.Columns.Item(c);
                string caption = "";
                try { caption = col.TitleObject?.Caption ?? ""; } catch { /* ignore */ }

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

        private static string TryGetTextFromGrid(Grid g, int dtRow, string[] candidates)
        {
            for (int c = 0; c < g.Columns.Count; c++)
            {
                GridColumn col = g.Columns.Item(c);
                string caption = "";
                try { caption = col.TitleObject?.Caption ?? ""; } catch { /* ignore */ }

                foreach (var name in candidates)
                {
                    if (string.Equals(caption, name, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(col.UniqueID, name, StringComparison.OrdinalIgnoreCase))
                    {
                        object val = g.DataTable.GetValue(col.UniqueID, dtRow);
                        return val?.ToString()?.Trim() ?? "";
                    }
                }
            }
            return "";
        }

        private static int TryGetIntByTitle(Matrix m, int row, string title)
        {
            for (int i = 1; i <= m.Columns.Count; i++)
            {
                var c = m.Columns.Item(i);
                try
                {
                    if (string.Equals(c.Title, title, StringComparison.OrdinalIgnoreCase))
                    {
                        string v = "";
                        try { v = ((EditText)c.Cells.Item(row).Specific).Value; }
                        catch { v = c.Cells.Item(row).Specific is StaticText st ? st.Caption : ""; }
                        return int.TryParse(v, out var n) ? n : 0;
                    }
                }
                catch { /* ignore */ }
            }
            return 0;
        }

        private static void ShowBatchSummary(int okCount, int skippedCount, int failCount, List<string> lines)
        {
            var head = $"Done. OK: {okCount}, Skipped: {skippedCount}, Failed: {failCount}";
            var headType = okCount > 0 ? BoStatusBarMessageType.smt_Success
                                       : failCount > 0 ? BoStatusBarMessageType.smt_Error
                                                       : BoStatusBarMessageType.smt_Warning;
            Sys(head, headType);

            int max = Math.Min(5, lines.Count);
            for (int i = 0; i < max; i++)
                Sys(lines[i], BoStatusBarMessageType.smt_Warning);

            if (lines.Count > max)
                Sys($"...and {lines.Count - max} more.", BoStatusBarMessageType.smt_Warning);

            if (okCount == 0 && skippedCount > 0)
                Sys("The documents are not approved yet.", BoStatusBarMessageType.smt_Warning);
        }

        // ======================= DI & STATUS BAR =============================

        private static void EnsureDI()
        {
            if (_cmp != null && _cmp.Connected) return;
            _cmp = new SAPbobsCOM.Company();
            string cookie = _cmp.GetContextCookie();
            string ctx = Application.SBO_Application.Company.GetConnectionContext(cookie);
            if (_cmp.SetSboLoginContext(ctx) != 0 || _cmp.Connect() != 0) ThrowLastDI();
        }

        private static void ThrowLastDI()
        {
            _cmp.GetLastError(out int code, out string msg);
            throw new Exception($"DI error {code}: {msg}");
        }

        private static void Sys(string text, BoStatusBarMessageType type = BoStatusBarMessageType.smt_Warning)
        {
            try
            {
                Application.SBO_Application.StatusBar.SetText(text, BoMessageTime.bmt_Short, type);
            }
            catch
            {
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
