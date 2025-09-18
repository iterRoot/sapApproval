// File: Approved_Sections.cs
using System;
using System.Collections.Generic;
using SAPbouiCOM;
using Application = SAPbouiCOM.Framework.Application;

namespace SO_Approval
{
    internal static class Approved_Sections
    {
        private const string TARGET_FORM = "3002";   // Marketing Document Drafts
        public const string SEL_COL_UID = "Sel";    // Y/N checkbox column in Grid

        public static void Wire()
        {
            Application.SBO_Application.ItemEvent += OnItemEvent;
        }

        private static void OnItemEvent(string formUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            if (pVal.FormTypeEx != TARGET_FORM) return;

            // Create/repair the checkbox column whenever the list appears or rebinds
            if (!pVal.Before_Action &&
                (pVal.EventType == BoEventTypes.et_FORM_LOAD
              || pVal.EventType == BoEventTypes.et_FORM_RESIZE
              || (pVal.EventType == BoEventTypes.et_CLICK && pVal.ItemChanged)
              || (pVal.EventType == BoEventTypes.et_COMBO_SELECT && pVal.ItemChanged)))
            {
                TryEnsureRowSelector(formUID);
            }
        }

        private static void TryEnsureRowSelector(string formUID)
        {
            try { EnsureRowSelector(formUID); }
            catch { /* UI may not be fully bound yet; ignore */ }
        }

        /// <summary>
        /// Ensures a per-row checkbox column exists on the first Grid (preferred) or Matrix.
        /// In Grid: stores "Y"/"N" in a DataTable column named "Sel" (1-char).
        /// In Matrix: adds a CheckBox column; defaults unchecked.
        /// </summary>
        public static void EnsureRowSelector(string formUID)
        {
            var f = Application.SBO_Application.Forms.Item(formUID);
            try
            {
                f.Freeze(true);

                // Prefer GRID
                var g = FindFirstGrid(f);
                if (g != null)
                {
                    var dt = g.DataTable;

                    // Add a 1-char alpha column for Y/N if missing
                    if (!DataTableHasColumn(dt, SEL_COL_UID))
                    {
                        dt.Columns.Add(SEL_COL_UID, BoFieldsType.ft_AlphaNumeric, 1);
                        for (int r = 0; r < dt.Rows.Count; r++)
                            dt.SetValue(SEL_COL_UID, r, "N"); // default unchecked
                    }

                    // Render as checkbox (SDK maps to Y/N automatically)
                    var col = g.Columns.Item(SEL_COL_UID);
                    col.TitleObject.Caption = "✓";
                    col.Editable = true;
                    col.Type = BoGridColumnType.gct_CheckBox;

                    try { g.AutoResizeColumns(); } catch { }
                    return;
                }

                // Fallback: MATRIX
                var m = FindFirstMatrix(f);
                if (m != null)
                {
                    if (!MatrixHasColumn(m, SEL_COL_UID))
                    {
                        var col = m.Columns.Add(SEL_COL_UID, BoFormItemTypes.it_CHECK_BOX);
                        col.TitleObject.Caption = "✓";
                        col.Editable = true;
                    }

                    // default unchecked
                    for (int r = 1; r <= m.RowCount; r++)
                    {
                        try
                        {
                            var cb = (CheckBox)m.Columns.Item(SEL_COL_UID).Cells.Item(r).Specific;
                            cb.Checked = false;
                        }
                        catch { }
                    }
                }
            }
            finally
            {
                try { f.Freeze(false); } catch { }
            }
        }

        // ---------- Helpers ----------
        public static Grid FindFirstGrid(Form f)
        {
            for (int i = 0; i < f.Items.Count; i++)
            {
                try
                {
                    var it = f.Items.Item(i);
                    if (it.Specific is Grid g) return g;
                }
                catch { }
            }
            return null;
        }

        public static Matrix FindFirstMatrix(Form f)
        {
            for (int i = 0; i < f.Items.Count; i++)
            {
                try
                {
                    var it = f.Items.Item(i);
                    if (it.Specific is Matrix m) return m;
                }
                catch { }
            }
            return null;
        }

        public static bool DataTableHasColumn(DataTable dt, string uid)
        {
            try { var _ = dt.Columns.Item(uid); return true; } catch { return false; }
        }

        public static bool MatrixHasColumn(Matrix m, string uid)
        {
            try { var _ = m.Columns.Item(uid); return true; } catch { return false; }
        }

        /// <summary>
        /// Return DataTable row indexes (dtRow) that are checked (Sel == "Y") in the Grid.
        /// </summary>
        public static List<int> GetCheckedRows(Grid g)
        {
            var rows = new List<int>();
            var dt = g?.DataTable;
            if (g == null || dt == null || !DataTableHasColumn(dt, SEL_COL_UID)) return rows;

            for (int r = 0; r < dt.Rows.Count; r++)
            {
                var v = dt.GetValue(SEL_COL_UID, r)?.ToString()?.Trim();
                if (string.Equals(v, "Y", StringComparison.OrdinalIgnoreCase))
                    rows.Add(r);
            }
            return rows;
        }
    }
}
