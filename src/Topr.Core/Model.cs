using System;
using System.Collections.Generic;
using System.Text;
using System.Xml.Linq;

namespace Topr.Core
{
    public enum TableRole
    {
        /// <summary>Title / attachment header. Never edited, never summed.</summary>
        Service = 0,
        /// <summary>Numeric table: the only place where counts are read.</summary>
        Numeric = 1,
        /// <summary>Section 3.2 list of themes with '+' marks. Never auto-summed.</summary>
        Themes = 2
    }

    public sealed class ColumnModel
    {
        public string Key;
        public string Display;
        public int GridStart;

        /// <summary>
        /// Last grid position of the column. A physical heading cell spanning several grid positions is ONE column
        /// covering GridStart..GridEnd; the grid positions inside it are not separate columns.
        /// </summary>
        public int GridEnd;
    }

    /// <summary>
    /// One read/write position of the canonical form. A physically merged data cell becomes
    /// one row of the model with several covered columns and StructuralNa = true.
    /// </summary>
    public sealed class CellModel
    {
        public string TableKey;
        public RowModel Row;
        public int GridStart;
        public int GridSpan = 1;
        public readonly List<ColumnModel> Columns = new List<ColumnModel>();
        public bool StructuralNa;
        public string NaReason = string.Empty;
        public XElement Node;

        public string ColumnKey
        {
            get
            {
                StringBuilder sb = new StringBuilder();
                for (int i = 0; i < Columns.Count; i++)
                {
                    if (i > 0) sb.Append(" + ");
                    sb.Append(Columns[i].Key);
                }
                return sb.ToString();
            }
        }

        public string ColumnDisplay
        {
            get
            {
                StringBuilder sb = new StringBuilder();
                for (int i = 0; i < Columns.Count; i++)
                {
                    if (i > 0) sb.Append(" + ");
                    sb.Append(Columns[i].Display);
                }
                return sb.ToString();
            }
        }

        public string FieldKey
        {
            get { return TableKey + "|" + (Row == null ? "?" : Row.Key) + "|" + ColumnKey; }
        }
    }

    public sealed class RowModel
    {
        public string Key;
        public string DisplayPath;
        public string Block;
        public string ParentKey = string.Empty;
        public int GridRowIndex;
        public XElement Node;
        public readonly List<CellModel> Cells = new List<CellModel>();

        public int NumericCellCount
        {
            get
            {
                int n = 0;
                for (int i = 0; i < Cells.Count; i++) if (!Cells[i].StructuralNa) n++;
                return n;
            }
        }
    }

    public sealed class TableModel
    {
        public int BodyIndex;
        public TableRole Role = TableRole.Service;
        public string TableKey = "T?";
        public int GridColumns;
        public int DataStart;
        public int HeaderRowCount;
        public readonly List<ColumnModel> Columns = new List<ColumnModel>();
        public readonly List<RowModel> Rows = new List<RowModel>();
        public readonly List<string> HeaderKeys = new List<string>();
        public readonly List<string> HeaderDisplays = new List<string>();
        public readonly List<string> BlockOrder = new List<string>();
        public bool Ambiguous;
        public string AmbiguityReason = string.Empty;
        public string Signature = string.Empty;

        public RowModel FindRow(string key)
        {
            for (int i = 0; i < Rows.Count; i++)
            {
                if (string.Equals(Rows[i].Key, key, StringComparison.Ordinal)) return Rows[i];
            }
            return null;
        }

        public ColumnModel FindColumn(string key)
        {
            for (int i = 0; i < Columns.Count; i++)
            {
                if (string.Equals(Columns[i].Key, key, StringComparison.Ordinal)) return Columns[i];
            }
            return null;
        }

        public int StructuralNaCellCount
        {
            get
            {
                int n = 0;
                for (int i = 0; i < Rows.Count; i++)
                    for (int j = 0; j < Rows[i].Cells.Count; j++)
                        if (Rows[i].Cells[j].StructuralNa) n++;
                return n;
            }
        }

        /// <summary>Logical positions covered by merged cells are counted separately and never summed.</summary>
        public int SummablePositionCount
        {
            get
            {
                int n = 0;
                for (int i = 0; i < Rows.Count; i++)
                    for (int j = 0; j < Rows[i].Cells.Count; j++)
                        if (!Rows[i].Cells[j].StructuralNa) n += Rows[i].Cells[j].Columns.Count;
                return n;
            }
        }

        public int LogicalPositionCount
        {
            get
            {
                int n = 0;
                for (int i = 0; i < Rows.Count; i++)
                    for (int j = 0; j < Rows[i].Cells.Count; j++)
                        n += Rows[i].Cells[j].Columns.Count;
                return n;
            }
        }
    }

    /// <summary>Canonical structure read from the approved template. Every report is compared to it.</summary>
    public sealed class TemplateModel
    {
        public string Path = string.Empty;
        public string Sha256 = string.Empty;
        public string Signature = string.Empty;
        public readonly List<TableModel> Tables = new List<TableModel>();
        public readonly IssueList Issues = new IssueList();

        public TableModel ThemesTable
        {
            get
            {
                for (int i = 0; i < Tables.Count; i++) if (Tables[i].Role == TableRole.Themes) return Tables[i];
                return null;
            }
        }

        public TableModel ServiceTable
        {
            get
            {
                for (int i = 0; i < Tables.Count; i++) if (Tables[i].Role == TableRole.Service) return Tables[i];
                return null;
            }
        }

        public List<TableModel> NumericTables
        {
            get
            {
                List<TableModel> list = new List<TableModel>();
                for (int i = 0; i < Tables.Count; i++) if (Tables[i].Role == TableRole.Numeric) list.Add(Tables[i]);
                return list;
            }
        }

        public bool IsValid
        {
            get
            {
                if (Tables.Count != 6) return false;
                if (NumericTables.Count != 4) return false;
                if (ThemesTable == null || ServiceTable == null) return false;
                for (int i = 0; i < Tables.Count; i++)
                {
                    if (Tables[i].Ambiguous && Tables[i].Role != TableRole.Service) return false;
                }
                return true;
            }
        }

        /// <summary>
        /// Logical positions of the NUMERIC part of the form. Section 3.2 is deliberately
        /// excluded: it is read as a list of themes and never summed, so counting it as a
        /// "summable position" would mislead the operator.
        /// </summary>
        public int LogicalPositionCount
        {
            get
            {
                int n = 0;
                for (int i = 0; i < Tables.Count; i++)
                {
                    if (Tables[i].Role != TableRole.Numeric) continue;
                    n += Tables[i].LogicalPositionCount;
                }
                return n;
            }
        }

        /// <summary>Numeric positions that carry one number each (never inside a merge).</summary>
        public int SummablePositionCount
        {
            get
            {
                int n = 0;
                for (int i = 0; i < Tables.Count; i++)
                {
                    if (Tables[i].Role != TableRole.Numeric) continue;
                    n += Tables[i].SummablePositionCount;
                }
                return n;
            }
        }

        public TableModel FindTable(string tableKey)
        {
            for (int i = 0; i < Tables.Count; i++)
            {
                if (string.Equals(Tables[i].TableKey, tableKey, StringComparison.Ordinal)) return Tables[i];
            }
            return null;
        }

        /// <summary>Short human summary shown in the UI after the template is loaded.</summary>
        public string Describe()
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("Таблиц в body: ").Append(Tables.Count);
            sb.Append(" (числовых: ").Append(NumericTables.Count).Append(")");
            sb.Append("; позиций: ").Append(LogicalPositionCount);
            sb.Append(", счётных: ").Append(SummablePositionCount);
            sb.Append(", структурно объединённых: ").Append(LogicalPositionCount - SummablePositionCount);
            sb.AppendLine();
            for (int i = 0; i < Tables.Count; i++)
            {
                TableModel t = Tables[i];
                sb.Append("  ").Append(t.TableKey).Append(" [").Append(RoleText(t.Role)).Append("] ");
                sb.Append("колонок: ").Append(t.Columns.Count);
                sb.Append(", строк данных: ").Append(t.Rows.Count);
                sb.Append(", блоков: ").Append(t.BlockOrder.Count);
                if (t.Ambiguous) sb.Append("  !! ").Append(t.AmbiguityReason);
                sb.AppendLine();
            }
            return sb.ToString();
        }

        public static string RoleText(TableRole role)
        {
            switch (role)
            {
                case TableRole.Numeric: return "числовая";
                case TableRole.Themes: return "3.2 темы, «+» (не сводится)";
                default: return "служебная шапка";
            }
        }
    }
}
