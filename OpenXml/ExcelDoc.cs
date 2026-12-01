using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace MSOfficeManager.OpenXml
{
    /// <summary>
    /// Документ Excel
    /// </summary>
    public class ExcelDoc : IDisposable
    {
        private SpreadsheetDocument _spreadSheet;
        private WorkbookPart _workbookPart;
        private readonly List<ExcelSheet> _sheets = new List<ExcelSheet>();

        public double DefaultFontSize
        {
            get => _workbookPart.WorkbookStylesPart?.Stylesheet?.Fonts?.Descendants<Font>().FirstOrDefault()?.FontSize?.Val ?? 0;
            set
            {
                if (_workbookPart.WorkbookStylesPart?.Stylesheet?.Fonts?.Descendants<Font>().FirstOrDefault()?.FontSize is FontSize size)
                {
                    size.Val = value;
                }
            }
        }

        
        public ExcelDoc(string path, bool overwrite)
        {
            if (Path.GetExtension(path) is not string ext ||
                (!string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase) &&
                 !string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase)))
            {
                throw new Exception("Only .xlsx and .xlsm formats are supported");
            }

            bool ex = File.Exists(path);
            if (ex && overwrite)
            {
                File.Delete(path);
                ex = false;
            }
            if (ex)
            {
                _spreadSheet = SpreadsheetDocument.Open(path, true);
                RefreshStyles();
                if (_spreadSheet.WorkbookPart != null)
                {
                    foreach (WorksheetPart sheet in _spreadSheet.WorkbookPart.WorksheetParts)
                    {
                        _sheets.Add(new ExcelSheet(_spreadSheet, sheet));
                    }
                }
            }
            else
            {
                _spreadSheet = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
                WorkbookPart wbpart = _spreadSheet.AddWorkbookPart();
                wbpart.Workbook = new Workbook();
                RefreshStyles();
            }
        }

        public ExcelDoc(Stream stream)
        {
            if (stream.Length > 0)
            {
                _spreadSheet = SpreadsheetDocument.Open(stream, true);
                RefreshStyles();
                if (_spreadSheet.WorkbookPart != null)
                {
                    foreach (WorksheetPart sheet in _spreadSheet.WorkbookPart.WorksheetParts)
                    {
                        _sheets.Add(new ExcelSheet(_spreadSheet, sheet));
                    }
                }
            }
            else
            {
                _spreadSheet = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
                WorkbookPart wbpart = _spreadSheet.AddWorkbookPart();
                wbpart.Workbook = new Workbook();
                RefreshStyles();
            }
        }

        public ExcelSheet AddSheet(string name)
        {
            ExcelSheet r = new ExcelSheet(_spreadSheet, name);
            _sheets.Add(r);
            return r;
        }

        public void SetAllFontSize(double value)
        {
            if (_spreadSheet.WorkbookPart?.WorkbookStylesPart?.Stylesheet?.Fonts?.Descendants<Font>().ToArray() is Font[] f)
            {
                for (int i = 1; i < f.Length; i++)
                {
                    if (f[i].FontSize is FontSize size)
                    {
                        size.Val = value;
                    }
                }
            }
        }

        public void AddDefine(string n, string v)
        {
            if (_spreadSheet.WorkbookPart?.Workbook is Workbook wb)
            {
                if (wb.DefinedNames == null)
                {
                    wb.Append(new DefinedNames());
                }

                wb.DefinedNames?.Append(new DefinedName() { Name = n, Text = v });
            }
        }

        public void SetPrecision(bool isFull)
        {
            if (_spreadSheet.WorkbookPart?.Workbook is Workbook wb)
            {
                if (wb.CalculationProperties == null)
                {
                    wb.CalculationProperties = new CalculationProperties();
                }

                wb.CalculationProperties.FullPrecision = isFull;
            }
        }

        public void Save()
        {
            _spreadSheet.Save();
            _spreadSheet.Dispose();
        }

        public void Close()
        {
            _spreadSheet = null;
            _workbookPart = null;
            for (int i = 0; i < _sheets.Count; i++)
            {
                _sheets[i].Dispose();
            }

            _sheets.Clear();
        }

        public void Dispose()
        {
            Close();
        }


        private void RefreshStyles()
        {
            if (_spreadSheet.WorkbookPart is WorkbookPart wbpart)
            {
                WorkbookStylesPart stylesPart = wbpart.WorkbookStylesPart ?? wbpart.AddNewPart<WorkbookStylesPart>();
                if (stylesPart.Stylesheet == null || stylesPart.Stylesheet.CellFormats == null || stylesPart.Stylesheet.CellFormats.Count() < 10)
                {
                    stylesPart.Stylesheet = GenerateStyleSheet();
                }
            }
        }

        private static Stylesheet GenerateStyleSheet()
        {
            return new Stylesheet(
                new Fonts(
                    // Index 0 - The default font.
                    new Font(
                        new FontSize() { Val = 11 },
                        new Color() { Rgb = new HexBinaryValue() { Value = "000000" } },
                        new FontName() { Val = "Calibri" }),
                    // Index 1 - The default font.
                    new Font(
                        new FontSize() { Val = 11 },
                        new Color() { Rgb = new HexBinaryValue() { Value = "000000" } },
                        new FontName() { Val = "Calibri" }),
                    // Index 2 - The bold font.
                    new Font(
                        new Bold(),
                        new FontSize() { Val = 11 },
                        new Color() { Rgb = new HexBinaryValue() { Value = "000000" } },
                        new FontName() { Val = "Calibri" })
            ),

            new Fills(
                // Index 0 - The default fill.
                new Fill(
                    new PatternFill() { PatternType = PatternValues.None }),
                // Index 1 - The default fill of gray 125 (required)
                new Fill(
                    new PatternFill() { PatternType = PatternValues.Gray125 }),
                // Index 2 - The yellow fill.
                new Fill(
                    new PatternFill(new ForegroundColor() { Rgb = new HexBinaryValue() { Value = "FFFFFF00" } }) { PatternType = PatternValues.Solid })
            ),

            new Borders(
                    // Index 0 - The default border.
                    new Border(
                    new LeftBorder(),
                    new RightBorder(),
                    new TopBorder(),
                    new BottomBorder(),
                    new DiagonalBorder()),
                // Index 1 - Applies a Left, Right, Top, Bottom border to a cell
                new Border(
                    new LeftBorder(new Color() { Auto = true }) { Style = BorderStyleValues.Thin },
                    new RightBorder(new Color() { Auto = true }) { Style = BorderStyleValues.Thin },
                    new TopBorder(new Color() { Auto = true }) { Style = BorderStyleValues.Thin },
                    new BottomBorder(new Color() { Auto = true }) { Style = BorderStyleValues.Thin },
                    new DiagonalBorder())
            ),

            new CellFormats(
                // Index 0 - normal noborder left
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 0, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 1 - normal noborder center
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 0, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 2 - bold noborder left
                new CellFormat() { FontId = 2, FillId = 0, BorderId = 0, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 3 - bold noborder center
                new CellFormat() { FontId = 2, FillId = 0, BorderId = 0, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 4 - bold border left
                new CellFormat() { FontId = 2, FillId = 0, BorderId = 1, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 5 - bold border center
                new CellFormat() { FontId = 2, FillId = 0, BorderId = 1, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 6 - normal border left
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 1, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 7 - normal border center
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 1, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 8 - numbering # ##0,00 normal noborder center
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 0, NumberFormatId = 4, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 9 - numbering # ##0,00 normal border center
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 1, NumberFormatId = 4, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 10 - normal noborder right
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 0, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Right, Vertical = VerticalAlignmentValues.Center, WrapText = true } },
                // Index 11 - normal border left nowrap
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 1, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Center, WrapText = false } },
                // Index 12 - normal noborder left nowrap
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 0, NumberFormatId = 0, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Center, WrapText = false } },
                // Index 13 - date dd.MM.yyyy normal noborder right nowrap
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 0, NumberFormatId = 14, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Right, Vertical = VerticalAlignmentValues.Center, WrapText = false } },
                // Index 14 - date dd.MM.yyyy normal border center nowrap
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 1, NumberFormatId = 14, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center, WrapText = false } },
                // Index 15 - date dd.MMM.yy normal border center nowrap
                new CellFormat() { FontId = 1, FillId = 0, BorderId = 1, NumberFormatId = 15, ApplyFont = true, ApplyNumberFormat = true, Alignment = new Alignment() { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center, WrapText = false } })
            );
        }
    }
}
