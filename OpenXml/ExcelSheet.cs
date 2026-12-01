using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Linq;
using System.Text.RegularExpressions;

namespace MSOfficeManager.OpenXml
{
    public class ExcelSheet : IDisposable
    {
        private SpreadsheetDocument _spreadSheet;
        private WorksheetPart _worksheetPart;
        private WorkbookPart _workbookPart;
        private Workbook _workbook;
        private Worksheet _worksheet;
        private Sheet _sheet;

        public string Name => _sheet.Name;

        public SheetCells Cells { get; private set; }

     
        internal ExcelSheet(SpreadsheetDocument spreadSheet, string name)
        {
            _spreadSheet = spreadSheet;
            _workbookPart = _spreadSheet.WorkbookPart ?? throw new ArgumentNullException();
            _workbook = _workbookPart.Workbook ?? throw new ArgumentNullException();

            _worksheetPart = _workbookPart.AddNewPart<WorksheetPart>();
            _worksheet = _worksheetPart.Worksheet = new Worksheet();
            _worksheet.AppendChild(new SheetData());

            Sheets sheets = _workbook.Descendants<Sheets>()?.Count() == 0 ? _workbook.AppendChild(new Sheets()) : _workbook.GetFirstChild<Sheets>();
            string relationshipId = _workbookPart.GetIdOfPart(_worksheetPart);

            uint sheetId = 1;
            if (sheets?.Elements<Sheet>()?.Any() == true)
            {
                sheetId = sheets.Elements<Sheet>().Select(s => s.SheetId?.Value ?? 0).Max() + 1;
            }

            if (string.IsNullOrEmpty(name))
            {
                name = "Sheet";
            }

            if (sheets?.Elements<Sheet>().FirstOrDefault(x => x.Name == name) != null)
            {
                int nc = 1;
                string tname = name + nc;
                while (sheets.Elements<Sheet>().FirstOrDefault(x => x.Name == tname) != null)
                {
                    tname = name + nc;
                    nc++;
                }
                name = tname;
            }

            _sheet = new Sheet() { Id = relationshipId, SheetId = sheetId, Name = name };
            sheets?.Append(_sheet);

            SetPageSetup();
            SetPageMargins();

            Cells = new SheetCells(this);
        }

        internal ExcelSheet(SpreadsheetDocument spreadSheet, WorksheetPart worksheetPart)
        {
            _spreadSheet = spreadSheet;
            _workbookPart = _spreadSheet.WorkbookPart ?? throw new ArgumentNullException();
            _workbook = _workbookPart.Workbook ?? throw new ArgumentNullException();

            _worksheetPart = worksheetPart;
            string IdOfPart = _workbookPart.GetIdOfPart(_worksheetPart);
            _sheet = _workbook.GetFirstChild<Sheets>()?.Descendants<Sheet>().FirstOrDefault(x => x.Id.Value == IdOfPart);

            Cells = new SheetCells(this);
        }

        public void Dispose()
        {
            _spreadSheet = null;
            _worksheetPart = null;
            _workbookPart = null;
            _workbook = null;
            _worksheet = null;
            _sheet = null;
            Cells.Dispose();
        }


        public void CreateColumns(double[] columnsSize)
        {
            Columns columns;
            if (_worksheet.Elements<Columns>()?.Count() > 0)
            {
                columns = _worksheet.Elements<Columns>().First();
            }
            else
            {
                columns = new Columns();
                if (_worksheet.Elements<SheetData>()?.Count() > 0)
                {
                    _worksheet.InsertBefore(columns, _worksheet.Elements<SheetData>().First());
                }
                else
                {
                    _worksheet.AppendChild(columns);
                }
            }

            columns.RemoveAllChildren();
            for (int c = 0; c < columnsSize.Length; c++)
            {
                columns.Append(new Column() { Min = (UInt32)(c + 1), Max = (UInt32)(c + 1), Width = columnsSize[c] > 0 ? columnsSize[c] + 0.7109375 : columnsSize[c], CustomWidth = true });
            }
        }

        public void SetHiddenColumn(bool[] values)
        {
            if (values != null && values.Any() && _worksheet.Elements<Columns>().First() is Columns columns)
            {
                int i = 0;
                foreach (Column c in columns)
                {
                    if (i < values.Length)
                    {
                        c.Hidden = values[i];
                        i++;
                    }
                    else
                    {
                        break;
                    }
                }
            }    
        }

        public void CreateRow(uint index, double rowSize)
        {
            SheetData sheetData = _worksheet.GetFirstChild<SheetData>();
            Row row = new Row() { RowIndex = index + 1 };
            row.Height = rowSize;
            row.CustomHeight = true;
            sheetData.Append(row);
        }

        public void SetCellStringValue(string cell1, string cell2, string value, ValueTypes vtype = ValueTypes.String, CellStyles style = CellStyles.NormalNoborderLeft)
        {
            SetCellStringValue(GetRowIndex(cell1), GetColumnIndex(cell1), GetRowIndex(cell2), GetColumnIndex(cell2), value, vtype, style);
        }

        public void SetCellStringValue(int row1, int column1, int row2, int column2, string value, ValueTypes vtype = ValueTypes.String, CellStyles style = CellStyles.NormalNoborderLeft)
        {
            int frow = Math.Min(row1, row2);
            int lrow = Math.Max(row1, row2);
            int fcolumn = Math.Min(column1, column2);
            int lcolumn = Math.Max(column1, column2);
            for (int r = frow; r <= lrow; r++)
            {
                for (int c = fcolumn; c <= lcolumn; c++)
                {
                    SetCellStringValue(r, c, value, vtype, style);
                }
            }
        }

        public void SetCellStringValue(string cell, string value, ValueTypes vtype = ValueTypes.String, CellStyles style = CellStyles.NormalNoborderLeft)
        {
            SetCellStringValue(GetRowIndex(cell), GetColumnIndex(cell), value, vtype, style);
        }

        public void SetCellStringValue(int row, int column, string value, ValueTypes vtype = ValueTypes.String, CellStyles style = CellStyles.NormalNoborderLeft)
        {
            Cell cell = InsertCellInWorksheet(row + 1, column + 1, _worksheetPart);
            cell.CellValue = new CellValue(value);
            cell.DataType = new EnumValue<CellValues>(ToCellValues(vtype));
            cell.StyleIndex = (uint)style;
        }

        public void SetCellFormulaValue(string cell1, string cell2, string value, bool isArray, ValueTypes vtype = ValueTypes.String, CellStyles style = CellStyles.NormalNoborderLeft)
        {
            SetCellFormulaValue(GetRowIndex(cell1), GetColumnIndex(cell1), GetRowIndex(cell2), GetColumnIndex(cell2), value, isArray, vtype, style);
        }

        public void SetCellFormulaValue(int row1, int column1, int row2, int column2, string value, bool isArray, ValueTypes vtype = ValueTypes.String, CellStyles style = CellStyles.NormalNoborderLeft)
        {
            int frow = Math.Min(row1, row2);
            int lrow = Math.Max(row1, row2);
            int fcolumn = Math.Min(column1, column2);
            int lcolumn = Math.Max(column1, column2);
            for (int r = frow; r <= lrow; r++)
            {
                for (int c = fcolumn; c <= lcolumn; c++)
                {
                    SetCellFormulaValue(r, c, value, isArray, vtype, style);
                }
            }
        }

        public void SetCellFormulaValue(string cell, string value, bool isArray, ValueTypes vtype = ValueTypes.String, CellStyles style = CellStyles.NormalNoborderLeft)
        {
            SetCellFormulaValue(GetRowIndex(cell), GetColumnIndex(cell), value, isArray, vtype, style);
        }

        public void SetCellFormulaValue(int row, int column, string value, bool isArray, ValueTypes vtype = ValueTypes.String, CellStyles style = CellStyles.NormalNoborderLeft)
        {
            Cell cell = InsertCellInWorksheet(row + 1, column + 1, _worksheetPart);
            cell.CellFormula = new CellFormula(value);
            if (isArray)
            {
                cell.CellFormula.FormulaType = CellFormulaValues.Array;
                cell.CellFormula.Reference = cell.CellReference;
            }
            cell.DataType = new EnumValue<CellValues>(ToCellValues(vtype));
            cell.StyleIndex = (uint)style;
        }

        public void AddConditionalFormatting(string f, string d, string c)
        {
            WorkbookStylesPart stylesPart = _workbookPart.GetPartsOfType<WorkbookStylesPart>().FirstOrDefault();
            if (stylesPart == null)
            {
                stylesPart = _workbookPart.AddNewPart<WorkbookStylesPart>();
                stylesPart.Stylesheet = new Stylesheet();
            }

            PatternFill patternFill = new PatternFill();
            patternFill.Append(new BackgroundColor() { Rgb = new HexBinaryValue() { Value = c } });
            Fill fill = new Fill();
            fill.Append(patternFill);
            DifferentialFormat differentialFormat = new DifferentialFormat();
            differentialFormat.Append(fill);
            DifferentialFormats differentialFormats = stylesPart.Stylesheet.GetFirstChild<DifferentialFormats>() ?? new DifferentialFormats() { Count = 0U };
            differentialFormats.Append(differentialFormat);

            ConditionalFormattingRule conditionalFormattingRule = new ConditionalFormattingRule()
            {
                Type = ConditionalFormatValues.Expression,
                FormatId = (uint)(differentialFormats.Count() - 1),
                Priority = 1,
                StopIfTrue = true,
            };
            conditionalFormattingRule.Append(new Formula() { Text = f });

            ConditionalFormatting conditionalFormatting = new ConditionalFormatting() { SequenceOfReferences = new ListValue<StringValue>() { InnerText = d } };
            conditionalFormatting.Append(conditionalFormattingRule);

            PageMargins margins = _worksheet.GetFirstChild<PageMargins>();
            if (margins != null)
            {
                _worksheet.InsertBefore(conditionalFormatting, margins);
            }
            else
            {
                _worksheet.Append(conditionalFormatting);
            }

            stylesPart.Stylesheet.AddChild(differentialFormats);
        }

        public void AddAutoFilter(string range)
        {
            AutoFilter autoFilter = new AutoFilter() { Reference = range };
            if (_worksheet.GetFirstChild<SheetData>() is SheetData d)
            {
                _worksheet.InsertAfter(autoFilter, d);
            }
            else
            {
                _worksheet.Append(autoFilter);
            }
        }

        public void MergeCell(string cell1, string cell2)
        {
            MergeCells mergeCells;
            if (_worksheet.Elements<MergeCells>()?.Count() > 0)
            {
                mergeCells = _worksheet.Elements<MergeCells>().First();
            }
            else
            {
                mergeCells = new MergeCells();
                if (_worksheet.Elements<CustomSheetView>()?.Count() > 0)
                {
                    _worksheet.InsertAfter(mergeCells, _worksheet.Elements<CustomSheetView>().First());
                }
                else
                {
                    _worksheet.InsertAfter(mergeCells, _worksheet.Elements<SheetData>().First());
                }
            }

            MergeCell mergeCell = new MergeCell();
            mergeCell.Reference = new StringValue(cell1 + ":" + cell2);
            mergeCells.Append(mergeCell);
        }

        public void MergeCell(int row1, int column1, int row2, int column2)
        {
            MergeCell(GetCellReference(row1 + 1, column1 + 1), GetCellReference(row2 + 1, column2 + 1));
        }

        public void InsertHorizontalPageBreak(int rowIndex)
        {
            rowIndex++;
            RowBreaks rb = _worksheet.GetFirstChild<RowBreaks>();
            if (rb == null)
            {
                rb = new RowBreaks();
                rb.ManualBreakCount = (UInt32Value)0;
                rb.Count = (UInt32Value)0;
                _worksheet.Append(rb);
            }
            Break rowBreak = new Break() { Id = (UInt32Value)(uint)rowIndex, Max = (UInt32Value)16383U, ManualPageBreak = true };
            rb.Append(rowBreak);
            rb.ManualBreakCount++;
            rb.Count++;
        }

        public void InsertVerticalPageBreak(int columnIndex)
        {
            columnIndex++;
            ColumnBreaks cb = _worksheet.GetFirstChild<ColumnBreaks>();
            if (cb == null)
            {
                cb = new ColumnBreaks();
                cb.ManualBreakCount = (UInt32Value)0;
                cb.Count = (UInt32Value)0;
                _worksheet.Append(cb);
            }
            Break br = new Break() { Id = (UInt32Value)(uint)columnIndex, Max = (UInt32Value)1048575U, ManualPageBreak = true };
            cb.Append(br);
            cb.ManualBreakCount++;
            cb.Count++;
        }

        public void SetPageSetup(int paperSize = 9, bool isHorizontal = false, int fitToWidth = 0, int fitToHeight = 0,  int scale = 100)
        {
            PageSetup pageSetup;
            if (_worksheet.Elements<PageSetup>()?.Count() > 0)
            {
                pageSetup = _worksheet.Elements<PageSetup>().First();
            }
            else
            {
                pageSetup = new PageSetup();
                if (_worksheet.Elements<PageMargins>()?.Count() > 0)
                {
                    _worksheet.InsertAfter(pageSetup, _worksheet.Elements<PageMargins>().First());
                }
                else if (_worksheet.Elements<CustomSheetView>()?.Count() > 0)
                {
                    _worksheet.InsertAfter(pageSetup, _worksheet.Elements<CustomSheetView>().First());
                }
                else
                {
                    _worksheet.InsertAfter(pageSetup, _worksheet.Elements<SheetData>().First());
                }
            }
            pageSetup.PaperSize = (uint)paperSize;
            pageSetup.Orientation = isHorizontal ? OrientationValues.Landscape : OrientationValues.Portrait;
            pageSetup.FitToWidth = (uint)fitToWidth;
            pageSetup.FitToHeight = (uint)fitToHeight;
            pageSetup.Scale = (uint)scale;
        }

        public void SetPageMargins(double left = 0.25, double right = 0.25, double top = 0.75, double bottom = 0.75, double header = 0.3, double footer = 0.3)
        {
            PageMargins margins;
            if (_worksheet.Elements<PageMargins>()?.Count() > 0)
            {
                margins = _worksheet.Elements<PageMargins>().First();
            }
            else
            {
                margins = new PageMargins();
                if (_worksheet.Elements<CustomSheetView>()?.Count() > 0)
                {
                    _worksheet.InsertAfter(margins, _worksheet.Elements<CustomSheetView>().First());
                }
                else
                {
                    _worksheet.InsertAfter(margins, _worksheet.Elements<SheetData>().First());
                }
            }
            margins.Left = left;
            margins.Right = right;
            margins.Top = top;
            margins.Bottom = bottom;
            margins.Header = header;
            margins.Footer = footer;
        }



        private Cell GetCell(int indexRow, int indexColumn)
        {
            return InsertCellInWorksheet(indexRow + 1, indexColumn + 1, _worksheetPart);
        }

        private static Cell InsertCellInWorksheet(int indexRow, int indexColumn, WorksheetPart worksheetPart)
        {
            Worksheet worksheet = worksheetPart.Worksheet;
            SheetData sheetData = worksheet.GetFirstChild<SheetData>();
            string cellReference = GetCellReference(indexRow, indexColumn);

            Row row;
            if (sheetData.Elements<Row>().Where(r => r.RowIndex == indexRow)?.Count() != 0)
            {
                row = sheetData.Elements<Row>().Where(r => r.RowIndex == indexRow)?.First();
            }
            else
            {
                row = new Row() { RowIndex = (uint)indexRow };
                sheetData.Append(row);
            }

            if (row.Elements<Cell>().Where(c => c.CellReference.Value == cellReference)?.Count() > 0)
            {
                return row.Elements<Cell>().Where(c => c.CellReference.Value == cellReference)?.First();
            }
            else
            {
                Cell refCell = null;
                foreach (Cell cell in row.Elements<Cell>())
                {
                    if (GetColumnIndex(cell.CellReference.Value) > GetColumnIndex(cellReference))
                    {
                        refCell = cell;
                        break;
                    }
                }

                Cell newCell = new Cell() { CellReference = cellReference };
                row.InsertBefore(newCell, refCell);

                return newCell;
            }
        }

        private static int GetColumnIndex(string cellReference)
        {
            string columnReference = Regex.Replace(cellReference.ToUpper(), @"[\d]", string.Empty);

            int columnNumber = -1;
            int mulitplier = 1;

            foreach (char c in columnReference.ToCharArray().Reverse())
            {
                columnNumber += mulitplier * ((int)c - 64);
                mulitplier = mulitplier * 26;
            }

            return columnNumber;
        }

        private static int GetRowIndex(string cellReference)
        {
            string s = Regex.Replace(cellReference, @"[^0-9]", string.Empty);
            return Convert.ToInt32(s) - 1;
        }

        private static string GetCellReference(int row, int column)
        {
            if (row < 1 || column < 1)
            {
                throw new Exception("Не корректная ссылка");
            }

            string str = string.Empty;
            while (column > 0)
            {
                int c = column % 26;
                column /= 26;
                if (c == 0)
                {
                    column--;
                }

                str = (char)((c == 0 ? 26 : c) + 64) + str;
            }
            return str + row;
        }

        private static CellValues ToCellValues(ValueTypes t)
        {
            switch (t)
            {
                case ValueTypes.String: return CellValues.String;
                case ValueTypes.Number: return CellValues.Number;
                case ValueTypes.Date: return CellValues.Date;
            }
            return CellValues.String;
        }


        public class SheetCells
        {
            private ExcelSheet Parent;

            public SheetCell this[int row, int column] => new SheetCell(Parent.GetCell(row, column));

            public SheetCell this[string cell] => new SheetCell(Parent.GetCell(GetRowIndex(cell), GetColumnIndex(cell)));

            internal SheetCells(ExcelSheet parent)
            {
                Parent = parent;
            }

            internal void Dispose()
            {
                Parent = null;
            }
        }

        public class SheetCell
        {
            private Cell Cell;

            public string Value { get => Cell.CellValue.InnerText; set => Cell.CellValue = new CellValue(value); }

            public string Formula { get => Cell.CellFormula.InnerText; set => Cell.CellFormula = new CellFormula(value); }

            public string FormulaArray
            {
                get
                {
                    return Cell.CellFormula.InnerText;
                }
                set
                {
                    Cell.CellFormula = new CellFormula(value);
                    Cell.CellFormula.FormulaType = CellFormulaValues.Array;
                    Cell.CellFormula.Reference = Cell.CellReference;
                }
            }

            public ValueTypes ValueType { set => Cell.DataType = new EnumValue<CellValues>(ToCellValues(value)); }

            public CellStyles Style { set => Cell.StyleIndex = (uint)value; }


            internal SheetCell(Cell cell)
            {
                Cell = cell;
            }
        }
    }
}