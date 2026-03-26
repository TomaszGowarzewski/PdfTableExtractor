// PdfTableExtractor — All source files combined
// Generated 2026-03-26
// ── PdfWordReader.cs ──

using ClosedXML.Excel;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Graphics;

namespace PdfTableExtractor;

public sealed record PdfWord(
    int Page,
    double X0,
    double X1,
    double Top,
    double Bottom,
    string Text
)
{
    public double CenterX => (X0 + X1) / 2.0;
    public double Width => X1 - X0;
}

public static class PdfWordReader
{
    public static List<PdfWord> ExtractWords(
        string pdfPath,
        IReadOnlyList<int>? pageIndices = null,
        double? yTop = null,
        double? yBottom = null)
    {
        var result = new List<PdfWord>();

        using var document = PdfDocument.Open(pdfPath);

        var pagesToProcess = pageIndices
            ?? Enumerable.Range(0, document.NumberOfPages).ToList();

        foreach (var pageIdx in pagesToProcess)
        {
            if (pageIdx < 0 || pageIdx >= document.NumberOfPages)
                continue;

            // PdfPig: strony 1-based
            var page = document.GetPage(pageIdx + 1);
            var pageHeight = page.Height;

            foreach (var word in page.GetWords())
            {
                var bb = word.BoundingBox;

                // Normalizacja Y: PdfPig ma 0 na dole, my chcemy 0 na górze
                var top = pageHeight - bb.Top;
                var bottom = pageHeight - bb.Bottom;

                // Upewnij się że top < bottom (po odwróceniu)
                if (top > bottom)
                    (top, bottom) = (bottom, top);

                // Filtruj do obszaru tabeli
                if (yTop.HasValue && top < yTop.Value)
                    continue;
                if (yBottom.HasValue && bottom > yBottom.Value)
                    continue;

                result.Add(new PdfWord(
                    Page: pageIdx,
                    X0: Math.Round(bb.Left, 2),
                    X1: Math.Round(bb.Right, 2),
                    Top: Math.Round(top, 2),
                    Bottom: Math.Round(bottom, 2),
                    Text: word.Text
                ));
            }
        }

        return result;
    }
}


// ============================================================================
//  Typy danych
// ============================================================================

public enum LineOrientation { Horizontal, Vertical, Other }

public sealed record PdfLine(
    int Page,
    double X0, double Y0,
    double X1, double Y1,
    LineOrientation Orientation
)
{
    public double Length => Orientation switch
    {
        LineOrientation.Horizontal => Math.Abs(X1 - X0),
        LineOrientation.Vertical => Math.Abs(Y1 - Y0),
        _ => Math.Sqrt(Math.Pow(X1 - X0, 2) + Math.Pow(Y1 - Y0, 2))
    };

    public double MidY => (Y0 + Y1) / 2.0;

    public double MidX => (X0 + X1) / 2.0;
}

// ============================================================================
//  Ekstraktor linii graficznych z PDF
// ============================================================================

public static class PdfLineReader
{
    const double AngleTolerance = 2.0;  // pt — tolerancja na "prostą" linię
    const double MinLineLength = 10.0;  // pt — minimalna długość linii

    public static List<PdfLine> ExtractLines(
        string pdfPath, IReadOnlyList<int>? pageIndices = null)
    {
        var result = new List<PdfLine>();

        using var document = PdfDocument.Open(pdfPath);
        var pagesToProcess = pageIndices
            ?? Enumerable.Range(0, document.NumberOfPages).ToList();

        foreach (var pageIdx in pagesToProcess)
        {
            if (pageIdx < 0 || pageIdx >= document.NumberOfPages) continue;

            var page = document.GetPage(pageIdx + 1);
            var pageHeight = page.Height;

            try
            {
                foreach (var path in page.Paths)
                {
                    ExtractLinesFromPath(path, pageIdx, pageHeight, result);
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(
                    $"Ostrzeżenie: Nie udało się odczytać ścieżek ze strony {pageIdx}: {ex.Message}");
            }
        }

        return result;
    }

    // ========================================================================
    //  Parsowanie ścieżek PDF
    // ========================================================================

    static void ExtractLinesFromPath(
        PdfPath path, int page, double pageHeight, List<PdfLine> result)
    {
        // PdfPath : IReadOnlyList<PdfSubpath>
        foreach (var subpath in path)
        {
            PdfPoint? firstPoint = null;
            PdfPoint? currentPoint = null;

            foreach (var cmd in subpath.Commands)
            {
                switch (cmd)
                {
                    case PdfSubpath.Move m:
                        firstPoint = m.Location;
                        currentPoint = m.Location;
                        break;

                    case PdfSubpath.Line l:
                        TryAddLine(l.From, l.To, page, pageHeight, result);
                        currentPoint = l.To;
                        if (firstPoint is null) firstPoint = l.From;
                        break;

                    case PdfSubpath.Close:
                        if (currentPoint.HasValue && firstPoint.HasValue)
                            TryAddLine(currentPoint.Value, firstPoint.Value,
                                page, pageHeight, result);
                        currentPoint = firstPoint;
                        break;
                }
            }
        }
    }

    static void TryAddLine(
        PdfPoint from, PdfPoint to,
        int page, double pageHeight, List<PdfLine> result)
    {
        // Normalizacja Y: PdfPig 0=dół → my chcemy 0=góra
        var x0 = from.X;
        var y0 = pageHeight - from.Y;
        var x1 = to.X;
        var y1 = pageHeight - to.Y;

        var dx = Math.Abs(x1 - x0);
        var dy = Math.Abs(y1 - y0);

        LineOrientation orientation;
        if (dy < AngleTolerance && dx >= MinLineLength)
            orientation = LineOrientation.Horizontal;
        else if (dx < AngleTolerance && dy >= MinLineLength)
            orientation = LineOrientation.Vertical;
        else if (dx >= MinLineLength || dy >= MinLineLength)
            orientation = LineOrientation.Other;
        else
            return; // Za krótka

        // Normalizuj kierunek: x0 ≤ x1, y0 ≤ y1
        if (orientation == LineOrientation.Horizontal && x0 > x1)
            (x0, x1, y0, y1) = (x1, x0, y1, y0);
        if (orientation == LineOrientation.Vertical && y0 > y1)
            (x0, x1, y0, y1) = (x1, x0, y1, y0);

        result.Add(new PdfLine(
            page,
            Math.Round(x0, 2), Math.Round(y0, 2),
            Math.Round(x1, 2), Math.Round(y1, 2),
            orientation));
    }
}

// ── TableConfig.cs ──


public sealed class ColumnDef
{
    [JsonPropertyName("name")]
    public string Name { get; set; } = "";

    [JsonPropertyName("x_min")]
    public double XMin { get; set; }

    [JsonPropertyName("x_max")]
    public double XMax { get; set; }

    [JsonPropertyName("merge_group")]
    public string? MergeGroup { get; set; }
}

public sealed class TableConfig
{
    [JsonPropertyName("columns")]
    public List<ColumnDef> Columns { get; set; } = [];
    [

    ];

    [JsonPropertyName("row_gap_threshold")]
    public double RowGapThreshold { get; set; } = 14.0;

    [JsonPropertyName("table_y_start")]
    public double? TableYStart { get; set; }

    [JsonPropertyName("table_y_end")]
    public double? TableYEnd { get; set; }

    [JsonPropertyName("pages")]
    public List<int>? Pages { get; set; }

    [JsonPropertyName("skip_header_rows")]
    public int SkipHeaderRows { get; set; } = 0;

    [JsonPropertyName("require_lp_column")]
    public string? RequireLpColumn { get; set; }

    [JsonPropertyName("min_filled_columns")]
    public int MinFilledColumns { get; set; } = 1;

    [JsonPropertyName("x_tolerance")]
    public double XTolerance { get; set; } = 5.0;

    [JsonPropertyName("y_line_tolerance")]
    public double YLineTolerance { get; set; } = 3.0;

    [JsonPropertyName("fill_down")]
    public bool FillDown { get; set; } = false;

    public static TableConfig LoadFromJson(string path)
    {
        var json = File.ReadAllText(path);
        return JsonSerializer.Deserialize<TableConfig>(json)
            ?? throw new InvalidOperationException($"Nie udało się sparsować configa: {path}");
    }

    public void SaveToJson(string path)
    {
        var json = JsonSerializer.Serialize(this, new JsonSerializerOptions
        {
            WriteIndented = true,
            DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        });
        File.WriteAllText(path, json);
    }
}

// ── TableModel.cs ──

using System.Text.Json.Serialization;

namespace PdfTableExtractor;

// ============================================================================
//  Model danych wyekstrahowanej tabeli
// ============================================================================

public sealed class ExtractedTable
{
    [JsonPropertyName("metadata")]
    public TableMetadata Metadata { get; set; } = new();

    [JsonPropertyName("columns")]
    public List<string> ColumnNames { get; set; } = [];

    [JsonPropertyName("rows")]
    public List<TableDataRow> Rows { get; set; } = [];

    // ========================================================================
    //  Fabryka z ExtractedRow
    // ========================================================================

    public static ExtractedTable FromExtractedRows(
        List<TableExtractor.ExtractedRow> rows,
        List<ColumnDef> columns,
        string sourceFile,
        AutoDetector.DetectedTable? autoInfo = null)
    {
        var table = new ExtractedTable
        {
            ColumnNames = columns.Select(c => c.Name).ToList(),
            Metadata = new TableMetadata
            {
                SourceFile = Path.GetFileName(sourceFile),
                ExtractedAt = DateTime.UtcNow,
                TotalRows = rows.Count,
                TotalColumns = columns.Count,
            },
        };

        if (autoInfo is not null)
        {
            table.Metadata.AutoDetection = new AutoDetectionInfo
            {
                TableTop = autoInfo.TableTop,
                TableBottom = autoInfo.TableBottom,
                HeaderBottom = autoInfo.HeaderBottom,
                RowGapThreshold = autoInfo.RowGapThreshold,
                DetectedColumns = columns.Select(c => new DetectedColumnInfo
                {
                    Name = c.Name,
                    XMin = c.XMin,
                    XMax = c.XMax,
                }).ToList(),
            };
        }

        for (int i = 0; i < rows.Count; i++)
        {
            var row = rows[i];
            var dataRow = new TableDataRow
            {
                RowIndex = i,
                Page = row.Page,
            };

            foreach (var col in columns)
                dataRow.Cells[col.Name] = row.Values.GetValueOrDefault(col.Name, "");

            table.Rows.Add(dataRow);
        }

        return table;
    }
}

public sealed class TableDataRow
{
    [JsonPropertyName("row_index")]
    public int RowIndex { get; set; }

    [JsonPropertyName("page")]
    public int Page { get; set; }

    [JsonPropertyName("cells")]
    public Dictionary<string, string> Cells { get; set; } = new();
}

public sealed class TableMetadata
{
    [JsonPropertyName("source_file")]
    public string SourceFile { get; set; } = "";

    [JsonPropertyName("extracted_at")]
    public DateTime ExtractedAt { get; set; }

    [JsonPropertyName("total_rows")]
    public int TotalRows { get; set; }

    [JsonPropertyName("total_columns")]
    public int TotalColumns { get; set; }

    [JsonPropertyName("auto_detection")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public AutoDetectionInfo? AutoDetection { get; set; }
}

public sealed class AutoDetectionInfo
{
    [JsonPropertyName("table_top")]
    public double TableTop { get; set; }

    [JsonPropertyName("table_bottom")]
    public double TableBottom { get; set; }

    [JsonPropertyName("header_bottom")]
    public double HeaderBottom { get; set; }

    [JsonPropertyName("row_gap_threshold")]
    public double RowGapThreshold { get; set; }

    [JsonPropertyName("detected_columns")]
    public List<DetectedColumnInfo> DetectedColumns { get; set; } = [];
}

public sealed class DetectedColumnInfo
{
    [JsonPropertyName("name")]
    public string Name { get; set; } = "";

    [JsonPropertyName("x_min")]
    public double XMin { get; set; }

    [JsonPropertyName("x_max")]
    public double XMax { get; set; }
}

// ── Diagnostics.cs ──

using System.Text;

namespace PdfTableExtractor;

public static class Diagnostics
{
    public record XCluster(double XPos, int Count);
    public record YGap(int Page, double YPrev, double YNext, double Gap);

    public static List<XCluster> AnalyzeXClusters(IReadOnlyList<PdfWord> words)
    {
        // Zaokrąglamy x0 do najbliższej 5-tki
        var counts = words
            .GroupBy(w => Math.Round(w.X0 / 5.0) * 5.0)
            .Select(g => new XCluster(g.Key, g.Count()))
            .OrderBy(c => c.XPos)
            .ToList();

        return counts;
    }

    public static List<YGap> AnalyzeYGaps(IReadOnlyList<PdfWord> words)
    {
        var gaps = new List<YGap>();

        var byPage = words.GroupBy(w => w.Page);

        foreach (var pageGroup in byPage)
        {
            var yPositions = pageGroup
                .Select(w => Math.Round(w.Top, 1))
                .Distinct()
                .OrderBy(y => y)
                .ToList();

            for (int i = 1; i < yPositions.Count; i++)
            {
                var gap = Math.Round(yPositions[i] - yPositions[i - 1], 2);
                gaps.Add(new YGap(pageGroup.Key, yPositions[i - 1], yPositions[i], gap));
            }
        }

        return gaps;
    }

    public static string GenerateReport(
        IReadOnlyList<PdfWord> words,
        List<XCluster> xClusters,
        List<YGap> gaps)
    {
        var sb = new StringBuilder();

        sb.AppendLine(new string('=', 70));
        sb.AppendLine("  RAPORT DIAGNOSTYCZNY PDF");
        sb.AppendLine(new string('=', 70));
        sb.AppendLine();

        var pages = words.Select(w => w.Page).Distinct().Count();
        sb.AppendLine($"Stron z tekstem: {pages}");
        sb.AppendLine($"Łącznie słów:    {words.Count}");
        sb.AppendLine();

        // --- Klastry X ---
        sb.AppendLine(new string('-', 70));
        sb.AppendLine("KLASTRY X (potencjalne granice kolumn)");
        sb.AppendLine(new string('-', 70));
        sb.AppendLine($"{"X pos",8}  {"Ile słów",10}  Histogram");
        sb.AppendLine();

        var maxCount = xClusters.Count > 0 ? xClusters.Max(c => c.Count) : 1;
        foreach (var cluster in xClusters)
        {
            var barLen = (int)(40.0 * cluster.Count / maxCount);
            var bar = new string('#', barLen);
            sb.AppendLine($"{cluster.XPos,8:F0}  {cluster.Count,10}  {bar}");
        }

        sb.AppendLine();
        sb.AppendLine("  → Szukaj dużych skupisk — to potencjalne lewe krawędzie kolumn.");
        sb.AppendLine("  → Prawa krawędź kolumny = lewa krawędź następnej (minus margines).");
        sb.AppendLine();

        // --- Gapy Y ---
        sb.AppendLine(new string('-', 70));
        sb.AppendLine("GAPY Y (odległości między liniami tekstu)");
        sb.AppendLine(new string('-', 70));

        if (gaps.Count > 0)
        {
            var gapValues = gaps.Select(g => g.Gap).OrderBy(g => g).ToList();

            var gapHistogram = gapValues
                .GroupBy(g => Math.Round(g))
                .OrderBy(g => g.Key)
                .ToList();

            var maxGapCount = gapHistogram.Max(g => g.Count());

            sb.AppendLine($"{"Gap (pt)",10}  {"Ile",6}  Histogram");
            sb.AppendLine();

            foreach (var bin in gapHistogram)
            {
                var barLen = (int)(40.0 * bin.Count() / maxGapCount);
                var bar = new string('#', barLen);
                sb.AppendLine($"{bin.Key,10:F1}  {bin.Count(),6}  {bar}");
            }

            sb.AppendLine();
            sb.AppendLine("  → Powinieneś zobaczyć 2 wyraźne grupy gapów:");
            sb.AppendLine("     1) MAŁY gap (~line height) = zawijanie tekstu w komórce");
            sb.AppendLine("     2) DUŻY gap (2-3x line height) = nowy wiersz tabeli");
            sb.AppendLine();

            var min = gapValues[0];
            var q1 = gapValues[gapValues.Count / 4];
            var median = gapValues[gapValues.Count / 2];
            var q3 = gapValues[3 * gapValues.Count / 4];
            var max = gapValues[^1];
            var suggested = Math.Round((q1 + median) / 2.0, 1);

            sb.AppendLine($"  Statystyki gapów:");
            sb.AppendLine($"    Min:     {min:F1} pt");
            sb.AppendLine($"    Q1:      {q1:F1} pt");
            sb.AppendLine($"    Mediana: {median:F1} pt");
            sb.AppendLine($"    Q3:      {q3:F1} pt");
            sb.AppendLine($"    Max:     {max:F1} pt");
            sb.AppendLine();
            sb.AppendLine($"  ★ SUGEROWANY row_gap_threshold: {suggested:F1} pt");
            sb.AppendLine($"    (gapy > ten threshold = nowy wiersz tabeli)");
            sb.AppendLine($"    Sprawdź na histogramie czy to ma sens!");
        }
        else
        {
            sb.AppendLine("  Brak danych o gapach (za mało linii tekstu).");
        }

        sb.AppendLine();
        sb.AppendLine(new string('-', 70));
        sb.AppendLine("CO DALEJ");
        sb.AppendLine(new string('-', 70));
        sb.AppendLine();
        sb.AppendLine("  1. Obejrzyj diagnose_words.csv — sprawdź pozycje X nagłówków kolumn");
        sb.AppendLine("  2. Wypełnij config.json na podstawie odczytów");
        sb.AppendLine("  3. Ustaw row_gap_threshold na podstawie histogramu gapów Y");
        sb.AppendLine("  4. Uruchom: dotnet run -- extract plik.pdf --config config.json");
        sb.AppendLine();

        return sb.ToString();
    }

    public static void SaveWordsCsv(IReadOnlyList<PdfWord> words, string path)
    {
        using var writer = new StreamWriter(path, false, Encoding.UTF8);
        writer.WriteLine("page,x0,x1,top,bottom,text");

        foreach (var w in words)
        {
            var text = w.Text.Contains(',') || w.Text.Contains('"') || w.Text.Contains('\n')
                ? $"\"{w.Text.Replace("\"", "\"\"")}\""
                : w.Text;

            writer.WriteLine($"{w.Page},{w.X0},{w.X1},{w.Top},{w.Bottom},{text}");
        }
    }

    public static void SaveLinesCsv(IReadOnlyList<PdfLine> lines, string path)
    {
        using var writer = new StreamWriter(path, false, Encoding.UTF8);
        writer.WriteLine("page,x0,y0,x1,y1,orientation,length");

        foreach (var l in lines)
        {
            writer.WriteLine($"{l.Page},{l.X0},{l.Y0},{l.X1},{l.Y1},{l.Orientation},{l.Length:F1}");
        }
    }
}

// ── TableExtractor.cs ──

namespace PdfTableExtractor;

public static class TableExtractor
{
    public sealed class TextLine
    {
        public List<PdfWord> Words { get; } = [];
        public double Top => Words.Min(w => w.Top);
        public double Bottom => Words.Max(w => w.Bottom);
    }

    public sealed class TableRow
    {
        public List<TextLine> Lines { get; } = [];
        public int Page { get; init; }
    }

    public sealed class ExtractedRow
    {
        public Dictionary<string, string> Values { get; } = new();
        public int Page { get; init; }
    }

    // =========================================================================
    //  Główna metoda
    // =========================================================================

    public static List<ExtractedRow> Extract(string pdfPath, TableConfig config)
    {
        var allRows = new List<ExtractedRow>();

        var words = PdfWordReader.ExtractWords(
            pdfPath,
            config.Pages,
            config.TableYStart,
            config.TableYEnd);

        if (words.Count == 0)
            return allRows;

        // Przetwarzamy per strona
        var byPage = words.GroupBy(w => w.Page).OrderBy(g => g.Key);

        foreach (var pageGroup in byPage)
        {
            var pageWords = pageGroup.ToList();

            // 1. Grupuj słowa w linie tekstu
            var textLines = GroupWordsIntoTextLines(pageWords, config.YLineTolerance);

            // 2. Grupuj linie w logiczne wiersze tabeli
            var tableRows = GroupLinesIntoRows(textLines, config, pageGroup.Key);
            tableRows = SplitCompositeRows(tableRows, config);

            // 3. Konwertuj na ExtractedRow
            foreach (var row in tableRows)
            {
                var extracted = RowToExtracted(row, config);

                // Filtracja: min kolumn
                var filledCount = config.Columns.Count(c =>
                    extracted.Values.TryGetValue(c.Name, out var v) && !string.IsNullOrWhiteSpace(v));

                if (filledCount < config.MinFilledColumns)
                    continue;

                // Filtracja: wymagany LP
                if (!string.IsNullOrEmpty(config.RequireLpColumn))
                {
                    if (!extracted.Values.TryGetValue(config.RequireLpColumn, out var lp)
                        || string.IsNullOrWhiteSpace(lp))
                        continue;
                }

                allRows.Add(extracted);
            }
        }

        // Pomiń nagłówek
        if (config.SkipHeaderRows > 0 && allRows.Count > config.SkipHeaderRows)
            allRows = allRows.Skip(config.SkipHeaderRows).ToList();

        // Scal fragmenty — wiersze rozbite na dwa przez różnicę Y
        allRows = MergeFragmentedRows(allRows, config.Columns);

        // Fill dwukierunkowy: propaguj wartości z anchora (Lp) w górę i w dół
        if (config.FillDown)
            BidirectionalFill(allRows, config.Columns);

        return allRows;
    }

    // =========================================================================
    //  Fill dwukierunkowy: propagacja wartości z anchora (wiersz z Lp)
    //  W GÓRĘ i W DÓŁ do sub-wierszy (bez Lp).
    //
    //  W dokumentach urzędowych Lp/Nr/Nazwa mogą być na Y pozycji
    //  OSTATNIEGO sub-wiersza (wycentrowane pionowo), nie pierwszego.
    //  Dlatego fill musi działać w obu kierunkach od anchora.
    // =========================================================================

    public static void BidirectionalFill(List<ExtractedRow> rows, List<ColumnDef> columns)
    {
        if (rows.Count < 2 || columns.Count == 0) return;

        var firstColName = columns[0].Name;

        // Znajdź indeksy anchorów (wiersze z niepustą pierwszą kolumną)
        var anchorIndices = new List<int>();
        for (int i = 0; i < rows.Count; i++)
        {
            var val = rows[i].Values.GetValueOrDefault(firstColName, "");
            if (!string.IsNullOrWhiteSpace(val))
                anchorIndices.Add(i);
        }

        if (anchorIndices.Count == 0) return;

        foreach (var anchorIdx in anchorIndices)
        {
            // Zbierz wartości anchora
            var anchorValues = new Dictionary<string, string>();
            foreach (var col in columns)
            {
                var val = rows[anchorIdx].Values.GetValueOrDefault(col.Name, "");
                if (!string.IsNullOrWhiteSpace(val))
                    anchorValues[col.Name] = val;
            }

            // Fill W GÓRĘ — od anchora do poprzedniego anchora
            for (int i = anchorIdx - 1; i >= 0; i--)
            {
                var val = rows[i].Values.GetValueOrDefault(firstColName, "");
                if (!string.IsNullOrWhiteSpace(val)) break; // Inny anchor — stop
                if (!IsInheritedRowCandidate(rows[i], columns)) break;

                FillEmptyCells(rows[i], anchorValues, columns);
            }

            // Fill W DÓŁ — od anchora do następnego anchora
            for (int i = anchorIdx + 1; i < rows.Count; i++)
            {
                var val = rows[i].Values.GetValueOrDefault(firstColName, "");
                if (!string.IsNullOrWhiteSpace(val)) break; // Inny anchor — stop
                if (!IsInheritedRowCandidate(rows[i], columns)) break;

                FillEmptyCells(rows[i], anchorValues, columns);
            }
        }

        RepairNumericKeySequence(rows, columns);
    }

    static void FillEmptyCells(
        ExtractedRow row,
        Dictionary<string, string> sourceValues,
        List<ColumnDef> columns)
    {
        foreach (var col in columns)
        {
            var val = row.Values.GetValueOrDefault(col.Name, "");
            if (string.IsNullOrWhiteSpace(val)
                && sourceValues.TryGetValue(col.Name, out var inherited))
            {
                row.Values[col.Name] = inherited;
            }
        }
    }

    static bool IsInheritedRowCandidate(
        ExtractedRow row,
        IReadOnlyList<ColumnDef> columns)
    {
        var columnNames = GetOrderedUniqueColumnNames(columns);
        if (columnNames.Count == 0) return false;

        int leadingEmpty = 0;
        foreach (var colName in columnNames)
        {
            if (HasValue(row, colName)) break;
            leadingEmpty++;
        }

        if (leadingEmpty == 0) return false;

        var identityColumns = columnNames.Take(Math.Min(3, columnNames.Count)).ToList();
        var emptyIdentityCount = identityColumns.Count(colName => !HasValue(row, colName));
        var filledCount = columnNames.Count(colName => HasValue(row, colName));
        var sparseThreshold = (int)Math.Ceiling(columnNames.Count * 0.6);

        return leadingEmpty >= 2
            || (emptyIdentityCount >= 2 && filledCount <= sparseThreshold);
    }

    static List<string> GetOrderedUniqueColumnNames(IReadOnlyList<ColumnDef> columns)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var result = new List<string>();

        foreach (var col in columns)
        {
            if (seen.Add(col.Name))
                result.Add(col.Name);
        }

        return result;
    }

    static bool HasValue(ExtractedRow row, string columnName)
    {
        return !string.IsNullOrWhiteSpace(row.Values.GetValueOrDefault(columnName, ""));
    }

    static void RepairNumericKeySequence(
        List<ExtractedRow> rows,
        IReadOnlyList<ColumnDef> columns)
    {
        if (rows.Count == 0 || columns.Count == 0) return;

        var keyColumn = columns[0].Name;
        var numericAnchors = new List<(int Index, int Value)>();

        for (int i = 0; i < rows.Count; i++)
        {
            var keyValue = rows[i].Values.GetValueOrDefault(keyColumn, "");
            if (int.TryParse(keyValue, out var numericValue))
                numericAnchors.Add((i, numericValue));
        }

        if (numericAnchors.Count == 0) return;

        RepairNumericKeySequenceSegment(
            rows, columns, keyColumn,
            0, numericAnchors[0].Index,
            null, numericAnchors[0].Value);

        for (int i = 0; i < numericAnchors.Count - 1; i++)
        {
            RepairNumericKeySequenceSegment(
                rows, columns, keyColumn,
                numericAnchors[i].Index + 1, numericAnchors[i + 1].Index,
                numericAnchors[i].Value, numericAnchors[i + 1].Value);
        }
    }

    static void RepairNumericKeySequenceSegment(
        List<ExtractedRow> rows,
        IReadOnlyList<ColumnDef> columns,
        string keyColumn,
        int startIndex,
        int endIndexExclusive,
        int? startValue,
        int? endValue)
    {
        if (!endValue.HasValue || startIndex >= endIndexExclusive) return;

        var missingIndices = new List<int>();
        for (int i = startIndex; i < endIndexExclusive; i++)
        {
            if (HasValue(rows[i], keyColumn))
                return;

            if (IsInheritedRowCandidate(rows[i], columns))
                return;

            missingIndices.Add(i);
        }

        if (missingIndices.Count == 0) return;

        int firstValue;
        if (startValue.HasValue)
        {
            var expectedMissing = endValue.Value - startValue.Value - 1;
            if (expectedMissing != missingIndices.Count || expectedMissing <= 0)
                return;

            firstValue = startValue.Value + 1;
        }
        else
        {
            var expectedMissing = endValue.Value - 1;
            if (expectedMissing != missingIndices.Count || expectedMissing <= 0)
                return;

            firstValue = 1;
        }

        for (int offset = 0; offset < missingIndices.Count; offset++)
        {
            rows[missingIndices[offset]].Values[keyColumn] = (firstValue + offset).ToString();
        }
    }

    // =========================================================================
    //  Scalanie fragmentów wierszy
    //  Gdy PDF ma tekst lewych kolumn (Lp, Nr, Nazwa) na nieco innym Y
    //  niż resztę wiersza — silnik tworzy dwa wiersze zamiast jednego.
    //  Ten krok scala je z powrotem.
    // =========================================================================

    static List<ExtractedRow> MergeFragmentedRows(
        List<ExtractedRow> rows, List<ColumnDef> columns)
    {
        if (rows.Count < 2) return rows;

        var result = new List<ExtractedRow>();
        int i = 0;

        while (i < rows.Count)
        {
            var current = rows[i];

            if (i + 1 < rows.Count)
            {
                var next = rows[i + 1];

                if (current.Page == next.Page && IsFragment(current, next, columns))
                {
                    // Scal current → next (wypełnij puste kolumny w next)
                    foreach (var col in columns)
                    {
                        var curVal = current.Values.GetValueOrDefault(col.Name, "");
                        var nextVal = next.Values.GetValueOrDefault(col.Name, "");

                        if (!string.IsNullOrWhiteSpace(curVal) && string.IsNullOrWhiteSpace(nextVal))
                            next.Values[col.Name] = curVal;
                    }

                    i++; // Pomiń current (scalony z next)
                    continue;
                }
            }

            result.Add(current);
            i++;
        }

        return result;
    }

    static bool IsFragment(ExtractedRow current, ExtractedRow next, List<ColumnDef> columns)
    {
        int curFilledCount = 0;
        int complementary = 0;  // wypełnione w current, puste w next
        int conflicting = 0;    // wypełnione w obu

        for (int c = 0; c < columns.Count; c++)
        {
            var name = columns[c].Name;
            var curHas = !string.IsNullOrWhiteSpace(
                current.Values.GetValueOrDefault(name, ""));
            var nextHas = !string.IsNullOrWhiteSpace(
                next.Values.GetValueOrDefault(name, ""));

            if (curHas) curFilledCount++;
            if (curHas && !nextHas) complementary++;
            if (curHas && nextHas) conflicting++;
        }

        if (curFilledCount == 0) return false;

        // Fragment jeśli:
        // 1. Ma mało wypełnionych kolumn (< połowy)
        // 2. Większość jego kolumn uzupełnia braki w next (nie koliduje)
        // 3. Co najwyżej 1 kolumna koliduje
        return curFilledCount < columns.Count / 2
            && complementary >= curFilledCount - 1
            && conflicting <= 1;
    }

    // =========================================================================
    //  Fill-down: dziedziczenie wartości z wiersza nadrzędnego
    //  Gdy pierwsza kolumna (Lp) jest pusta → pod-wiersz →
    //  wypełnij puste komórki z ostatniego wiersza z wypełnionym Lp.
    // =========================================================================

    public static void FillDown(List<ExtractedRow> rows, List<ColumnDef> columns)
    {
        if (rows.Count < 2 || columns.Count == 0) return;

        var keyColumn = columns[0].Name;
        ExtractedRow? parentRow = null;

        foreach (var row in rows)
        {
            var keyValue = row.Values.GetValueOrDefault(keyColumn, "");

            if (!string.IsNullOrWhiteSpace(keyValue))
            {
                parentRow = row;
            }
            else if (parentRow != null)
            {
                if (!IsInheritedRowCandidate(row, columns))
                {
                    parentRow = null;
                    continue;
                }

                // Pod-wiersz → wypełnij puste komórki z rodzica
                foreach (var col in columns)
                {
                    var curVal = row.Values.GetValueOrDefault(col.Name, "");
                    if (string.IsNullOrWhiteSpace(curVal))
                    {
                        var parentVal = parentRow.Values.GetValueOrDefault(col.Name, "");
                        if (!string.IsNullOrWhiteSpace(parentVal))
                            row.Values[col.Name] = parentVal;
                    }
                }
            }
        }

        RepairNumericKeySequence(rows, columns);
    }

    // =========================================================================
    //  Grupowanie słów → linie tekstu
    // =========================================================================

    static List<TextLine> GroupWordsIntoTextLines(
        List<PdfWord> words, double yTolerance)
    {
        if (words.Count == 0) return [];

        var sorted = words.OrderBy(w => w.Top).ThenBy(w => w.X0).ToList();

        var lines = new List<TextLine>();
        var currentLine = new TextLine();
        currentLine.Words.Add(sorted[0]);
        var currentY = sorted[0].Top;

        for (int i = 1; i < sorted.Count; i++)
        {
            if (Math.Abs(sorted[i].Top - currentY) <= yTolerance) // <= zamiast <
            {
                currentLine.Words.Add(sorted[i]);
            }
            else
            {
                currentLine.Words.Sort((a, b) => a.X0.CompareTo(b.X0));
                lines.Add(currentLine);
                currentLine = new TextLine();
                currentLine.Words.Add(sorted[i]);
                currentY = sorted[i].Top;
            }
        }

        currentLine.Words.Sort((a, b) => a.X0.CompareTo(b.X0));
        lines.Add(currentLine);
        return lines;
    }

    // =========================================================================
    //  Grupowanie linii → logiczne wiersze tabeli
    // =========================================================================

    static List<TableRow> SplitCompositeRows(
        List<TableRow> rows, TableConfig config)
    {
        if (rows.Count == 0 || config.Columns.Count < 4)
            return rows;

        var uniqueColumns = GetOrderedUniqueColumnNames(config.Columns);
        if (uniqueColumns.Count < 4)
            return rows;

        var splitAnchorColumn = uniqueColumns[3];
        var result = new List<TableRow>();

        foreach (var row in rows)
            result.AddRange(SplitCompositeRow(row, config, splitAnchorColumn));

        return result;
    }

    static List<TableRow> SplitCompositeRow(
        TableRow row,
        TableConfig config,
        string splitAnchorColumn)
    {
        if (row.Lines.Count <= 1)
            return [row];

        var anchorLineCount = row.Lines.Count(line =>
            line.Words.Any(word => AssignWordToColumn(word, config) == splitAnchorColumn));

        if (anchorLineCount <= 1)
            return [row];

        var result = new List<TableRow>();
        var current = new TableRow { Page = row.Page };

        foreach (var line in row.Lines)
        {
            var startsNewSubRow = line.Words.Any(word =>
                AssignWordToColumn(word, config) == splitAnchorColumn);

            if (startsNewSubRow && current.Lines.Count > 0)
            {
                result.Add(current);
                current = new TableRow { Page = row.Page };
            }

            current.Lines.Add(line);
        }

        if (current.Lines.Count > 0)
            result.Add(current);

        return result.Count > 0 ? result : [row];
    }

    static List<TableRow> GroupLinesIntoRows(
        List<TextLine> textLines, TableConfig config, int page)
    {
        if (textLines.Count == 0) return [];

        var rows = new List<TableRow>();
        var currentRow = new TableRow { Page = page };
        currentRow.Lines.Add(textLines[0]);

        for (int i = 1; i < textLines.Count; i++)
        {
            var prevBottom = currentRow.Lines[^1].Bottom;
            var currTop = textLines[i].Top;
            var gap = currTop - prevBottom;

            if (gap > config.RowGapThreshold)
            {
                // Nowy wiersz tabeli
                rows.Add(currentRow);
                currentRow = new TableRow { Page = page };
            }
            // else: zawijanie tekstu — dodaj do bieżącego wiersza

            currentRow.Lines.Add(textLines[i]);
        }

        rows.Add(currentRow);
        return rows;
    }

    // =========================================================================
    //  Konwersja wiersza tabeli → dict kolumn
    // =========================================================================

    static string? AssignWordToColumn(PdfWord word, TableConfig config)
    {
        var center = word.CenterX;
        var tol = config.XTolerance;

        // Dokładne trafienie: centrum słowa w zakresie kolumny
        foreach (var col in config.Columns)
        {
            if (center >= col.XMin - tol && center <= col.XMax + tol)
                return col.Name;
        }

        // Fallback: overlap > 30%
        foreach (var col in config.Columns)
        {
            var overlapStart = Math.Max(word.X0, col.XMin - tol);
            var overlapEnd = Math.Min(word.X1, col.XMax + tol);

            if (overlapEnd > overlapStart && word.Width > 0)
            {
                var overlapRatio = (overlapEnd - overlapStart) / word.Width;
                if (overlapRatio > 0.3)
                    return col.Name;
            }
        }

        return null; // Poza kolumnami
    }

    static ExtractedRow RowToExtracted(TableRow row, TableConfig config)
    {
        var extracted = new ExtractedRow { Page = row.Page };

        // Inicjalizuj puste kolumny
        foreach (var col in config.Columns)
            extracted.Values[col.Name] = "";

        // Zbieraj tekst per kolumna, per linia Y (dla zachowania zawijania)
        var perColPerLine = new Dictionary<(string col, double y), List<string>>();

        foreach (var line in row.Lines)
        {
            var lineY = line.Top;
            foreach (var word in line.Words)
            {
                var colName = AssignWordToColumn(word, config);
                if (colName is null) continue;

                var key = (colName, lineY);
                if (!perColPerLine.TryGetValue(key, out var list))
                {
                    list = [];
                    perColPerLine[key] = list;
                }
                list.Add(word.Text);
            }
        }

        // Złóż tekst: słowa w linii → spacja, linie → newline
        foreach (var col in config.Columns)
        {
            var lineGroups = perColPerLine
                .Where(kvp => kvp.Key.col == col.Name)
                .OrderBy(kvp => kvp.Key.y)
                .Select(kvp => string.Join(" ", kvp.Value))
                .ToList();

            extracted.Values[col.Name] = string.Join("\n", lineGroups).Trim();
        }

        return extracted;
    }
}

// ── Exporters.cs ──

using System.Text;
using System.Text.Json;
using ClosedXML.Excel;

namespace PdfTableExtractor;

public static class Exporters
{
    // ========================================================================
    //  CSV
    // ========================================================================

    public static void ToCsv(
        IReadOnlyList<TableExtractor.ExtractedRow> rows,
        IReadOnlyList<ColumnDef> columns,
        string path,
        bool flattenNewlines = true)
    {
        using var writer = new StreamWriter(path, false, Encoding.UTF8);

        var headers = columns.Select(c => c.Name).Append("_page");
        writer.WriteLine(string.Join(",", headers));

        foreach (var row in rows)
        {
            var fields = new List<string>();
            foreach (var col in columns)
            {
                var val = row.Values.GetValueOrDefault(col.Name, "");
                if (flattenNewlines)
                    val = val.Replace("\n", " | ");
                fields.Add(CsvEscape(val));
            }
            fields.Add(row.Page.ToString());
            writer.WriteLine(string.Join(",", fields));
        }
    }

    // ========================================================================
    //  TSV
    // ========================================================================

    public static void ToTsv(
        IReadOnlyList<TableExtractor.ExtractedRow> rows,
        IReadOnlyList<ColumnDef> columns,
        string path)
    {
        using var writer = new StreamWriter(path, false, Encoding.UTF8);

        var headers = columns.Select(c => c.Name).Append("_page");
        writer.WriteLine(string.Join("\t", headers));

        foreach (var row in rows)
        {
            var fields = new List<string>();
            foreach (var col in columns)
            {
                var val = row.Values.GetValueOrDefault(col.Name, "");
                val = val.Replace("\n", " | ").Replace("\t", " ");
                fields.Add(val);
            }
            fields.Add(row.Page.ToString());
            writer.WriteLine(string.Join("\t", fields));
        }
    }

    // ========================================================================
    //  JSON (surowe ExtractedRow)
    // ========================================================================

    public static void ToJson(
        IReadOnlyList<TableExtractor.ExtractedRow> rows,
        string path)
    {
        var data = rows.Select(r =>
        {
            var dict = new Dictionary<string, object>();
            foreach (var kvp in r.Values)
                dict[kvp.Key] = kvp.Value;
            dict["_page"] = r.Page;
            return dict;
        }).ToList();

        var json = JsonSerializer.Serialize(data, new JsonSerializerOptions
        {
            WriteIndented = true,
            Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        });

        File.WriteAllText(path, json, Encoding.UTF8);
    }

    // ========================================================================
    //  JSON (pełny model ExtractedTable)
    // ========================================================================

    public static void ToJsonModel(ExtractedTable table, string path)
    {
        var json = JsonSerializer.Serialize(table, new JsonSerializerOptions
        {
            WriteIndented = true,
            Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
            DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
        });

        File.WriteAllText(path, json, Encoding.UTF8);
    }

    // ========================================================================
    //  XLSX (ClosedXML)
    // ========================================================================

    public static void ToXlsx(
        IReadOnlyList<TableExtractor.ExtractedRow> rows,
        IReadOnlyList<ColumnDef> columns,
        string path)
    {
        using var workbook = new XLWorkbook();
        var ws = workbook.Worksheets.Add("Extracted");

        // Nagłówki
        for (int c = 0; c < columns.Count; c++)
        {
            var cell = ws.Cell(1, c + 1);
            cell.Value = columns[c].Name;
            StyleHeaderCell(cell);
        }
        ws.Cell(1, columns.Count + 1).Value = "_page";
        StyleHeaderCell(ws.Cell(1, columns.Count + 1));

        // Dane
        for (int r = 0; r < rows.Count; r++)
        {
            for (int c = 0; c < columns.Count; c++)
            {
                var val = rows[r].Values.GetValueOrDefault(columns[c].Name, "");
                ws.Cell(r + 2, c + 1).Value = val;
            }
            ws.Cell(r + 2, columns.Count + 1).Value = rows[r].Page;
        }

        // Auto-dopasowanie szerokości kolumn
        FinalizeWorksheetLayout(ws, columns.Select(c => c.Name).Append("_page").ToList(), rows.Count);

        // Filtr na nagłówkach
        workbook.SaveAs(path);
    }

    // ========================================================================
    //  XLSX z modelu ExtractedTable
    // ========================================================================

    public static void ToXlsx(ExtractedTable table, string path)
    {
        using var workbook = new XLWorkbook();
        var ws = workbook.Worksheets.Add("Extracted");

        // Nagłówki
        for (int c = 0; c < table.ColumnNames.Count; c++)
        {
            var cell = ws.Cell(1, c + 1);
            cell.Value = table.ColumnNames[c];
            StyleHeaderCell(cell);
        }
        ws.Cell(1, table.ColumnNames.Count + 1).Value = "_page";
        StyleHeaderCell(ws.Cell(1, table.ColumnNames.Count + 1));

        // Dane
        for (int r = 0; r < table.Rows.Count; r++)
        {
            var row = table.Rows[r];
            for (int c = 0; c < table.ColumnNames.Count; c++)
            {
                var val = row.Cells.GetValueOrDefault(table.ColumnNames[c], "");
                ws.Cell(r + 2, c + 1).Value = val;
            }
            ws.Cell(r + 2, table.ColumnNames.Count + 1).Value = row.Page;
        }

        FinalizeWorksheetLayout(ws, table.ColumnNames.Append("_page").ToList(), table.Rows.Count);

        workbook.SaveAs(path);
    }

    // ========================================================================
    //  Helper
    // ========================================================================

    static string CsvEscape(string value)
    {
        if (value.Contains(',') || value.Contains('"') || value.Contains('\n') || value.Contains('\r'))
            return $"\"{value.Replace("\"", "\"\"")}\"";
        return value;
    }

    static void StyleHeaderCell(IXLCell cell)
    {
        cell.Style.Font.Bold = true;
        cell.Style.Fill.BackgroundColor = XLColor.LightGray;
        cell.Style.Alignment.WrapText = true;
        cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }

    static void FinalizeWorksheetLayout(IXLWorksheet ws, IReadOnlyList<string> headers, int rowCount)
    {
        ws.Columns().AdjustToContents(1, Math.Min(rowCount + 1, 100));

        for (int c = 0; c < headers.Count; c++)
        {
            var column = ws.Column(c + 1);
            var minHeaderWidth = GetPreferredHeaderWidth(headers[c]);
            if (column.Width < minHeaderWidth)
                column.Width = minHeaderWidth;
        }

        ws.Row(1).AdjustToContents();
        ws.SheetView.FreezeRows(1);
        ws.RangeUsed()?.SetAutoFilter();
    }

    static double GetPreferredHeaderWidth(string header)
    {
        if (string.IsNullOrWhiteSpace(header))
            return 12;

        var compactLength = header.Replace("\n", " ").Length;
        return Math.Clamp(compactLength + 3, 12, 28);
    }
}

// ── AutoDetector.cs ──

using UglyToad.PdfPig;

namespace PdfTableExtractor;

// ============================================================================
//  Auto-detekcja struktury tabeli z linii graficznych PDF
// ============================================================================

public static class AutoDetector
{
    public sealed class DetectedTable
    {
        public double TableTop { get; init; }
        public double TableBottom { get; init; }
        public double HeaderBottom { get; init; }
        public List<ColumnDef> Columns { get; init; } = [];
        public double RowGapThreshold { get; init; }
        public int HorizontalLineCount { get; init; }
        public int VerticalLineCount { get; init; }
    }

    public sealed class PageBounds
    {
        public int Page { get; init; }
        public double ContentTop { get; init; }
        public double ContentBottom { get; init; }
        public bool HasTable { get; init; }
    }

    sealed record HeaderTextGroup(double Y, string Text);

    sealed class TableLines
    {
        public List<PdfLine> HLines { get; init; } = [];
        public List<PdfLine> VLines { get; init; } = [];
        public List<double> HLineYs { get; init; } = [];
        public List<double> VLineXs { get; init; } = [];
        public double TableTop { get; init; }
        public double TableBottom { get; init; }
    }

    // ========================================================================
    //  Główna metoda detekcji
    // ========================================================================

    public static DetectedTable Detect(string pdfPath, int detectPage = 0)
    {
        Console.WriteLine($"[Auto] Analizuję stronę {detectPage}...");

        var allLines = PdfLineReader.ExtractLines(pdfPath, [detectPage]);
        var pageLines = allLines.Where(l => l.Page == detectPage).ToList();

        var tl = FilterTableLines(pageLines);

        Console.WriteLine($"[Auto] Linie tabeli: {tl.HLines.Count} H, {tl.VLines.Count} V");
        Console.WriteLine($"[Auto] Tabela: Y {tl.TableTop:F1} — {tl.TableBottom:F1}");

        // Kolumny z linii pionowych
        var columns = BuildColumns(tl.VLineXs);
        Console.WriteLine($"[Auto] Wykryto {columns.Count} kolumn");

        // ---- Koniec nagłówka ----
        // Priorytet 1: znajdź wiersz numerów kolumn (1, 2, 3, ...)
        // Priorytet 2: analiza klastrów linii poziomych
        var headerBottom = FindHeaderFromColumnNumbers(
            pdfPath, detectPage, tl.TableTop, tl.TableBottom, columns.Count);

        if (headerBottom.HasValue)
        {
            Console.WriteLine($"[Auto] Nagłówek (z numerów kolumn): do Y {headerBottom.Value:F1}");
        }
        else
        {
            headerBottom = FindHeaderFromLineClusters(tl.HLineYs);
            Console.WriteLine($"[Auto] Nagłówek (z klastrów linii): do Y {headerBottom.Value:F1}");
        }

        // Nazwij kolumny z tekstu nagłówka (bez wiersza numerów)
        var headerWords = PdfWordReader.ExtractWords(
            pdfPath, [detectPage], tl.TableTop, headerBottom.Value);
        NameColumnsFromHeaders(columns, headerWords, columns.Count);

        foreach (var col in columns)
            Console.WriteLine($"       {col.Name,-25} X=[{col.XMin:F1}, {col.XMax:F1}]");

        // Auto row_gap_threshold z treści
        var contentWords = PdfWordReader.ExtractWords(
            pdfPath, [detectPage], headerBottom.Value, tl.TableBottom);
        var threshold = CalculateRowGapThreshold(contentWords);
        Console.WriteLine($"[Auto] Row gap threshold: {threshold:F1} pt");

        return new DetectedTable
        {
            TableTop = tl.TableTop,
            TableBottom = tl.TableBottom,
            HeaderBottom = headerBottom.Value,
            Columns = columns,
            RowGapThreshold = threshold,
            HorizontalLineCount = tl.HLines.Count,
            VerticalLineCount = tl.VLines.Count,
        };
    }

    // ========================================================================
    //  Filtrowanie linii — PIONOWE wyznaczają zakres tabeli
    // ========================================================================

    static TableLines FilterTableLines(List<PdfLine> pageLines)
    {
        var allHLines = pageLines.Where(l => l.Orientation == LineOrientation.Horizontal).ToList();
        var allVLines = pageLines.Where(l => l.Orientation == LineOrientation.Vertical).ToList();

        if (allVLines.Count < 2)
            throw new InvalidOperationException(
                "Nie znaleziono wystarczającej liczby linii pionowych.");

        var longVLines = allVLines.Where(l => l.Length > 15).ToList();
        if (longVLines.Count < 2) longVLines = allVLines;

        // Zakres Y i X tabeli z linii pionowych
        var tableTopFromV = longVLines.Min(l => l.Y0);
        var tableBottomFromV = longVLines.Max(l => l.Y1);

        var vLineXs = ClusterValues(
            longVLines.Select(l => l.MidX).OrderBy(x => x).ToList(), 3.0);
        var tableLeft = vLineXs.First();
        var tableRight = vLineXs.Last();

        // Filtruj H-linie: w zakresie Y tabeli + pokrywają się z X tabeli
        var tableHLines = allHLines
            .Where(l => l.MidY >= tableTopFromV - 5 && l.MidY <= tableBottomFromV + 5)
            .Where(l => l.X1 > tableLeft + 10 && l.X0 < tableRight - 10)
            .ToList();

        if (tableHLines.Count < 2)
            throw new InvalidOperationException(
                "Nie znaleziono wystarczającej liczby linii poziomych w tabeli.");

        var hLineYs = ClusterValues(
            tableHLines.Select(l => l.MidY).OrderBy(y => y).ToList(), 3.0);

        return new TableLines
        {
            HLines = tableHLines,
            VLines = longVLines,
            HLineYs = hLineYs,
            VLineXs = vLineXs,
            TableTop = hLineYs.First(),
            TableBottom = hLineYs.Last(),
        };
    }

    // ========================================================================
    //  Detekcja nagłówka — priorytet 1: wiersz numerów kolumn
    //  Szuka wiersza tekstu złożonego z samych cyfr (1, 2, 3, ..., 10)
    //  w górnej części tabeli. To najpewniejszy sposób na znalezienie
    //  końca nagłówka w dokumentach urzędowych.
    // ========================================================================

    static double? FindHeaderFromColumnNumbers(
        string pdfPath, int page, double tableTop, double tableBottom, int columnCount)
    {
        // Szukaj tylko w górnych 40% tabeli
        var searchBottom = tableTop + (tableBottom - tableTop) * 0.4;

        var words = PdfWordReader.ExtractWords(pdfPath, [page], tableTop, searchBottom);
        if (words.Count == 0) return null;

        // Grupuj słowa w linie po Y (z tolerancją 3pt)
        var lines = words
            .GroupBy(w => Math.Round(w.Top / 3.0) * 3.0)
            .OrderByDescending(g => g.Key) // Od dołu szukamy — chcemy OSTATNI wiersz cyfr
            .ToList();

        foreach (var line in lines)
        {
            var lineWords = line.ToList();
            var texts = lineWords.Select(w => w.Text.Trim()).ToList();
            var digitCount = texts.Count(t => int.TryParse(t, out _));
            var totalCount = texts.Count;

            // Wiersz numerów: większość to cyfry, zbliżona ilość do kolumn
            if (digitCount >= Math.Min(columnCount, 3)
                && digitCount >= totalCount * 0.7
                && totalCount >= 3)
            {
                var rowBottom = lineWords.Max(w => w.Bottom);
                Console.WriteLine(
                    $"[Auto] Znaleziono wiersz numerów kolumn: Y≈{line.Key:F0}, " +
                    $"{digitCount} cyfr, bottom={rowBottom:F1}");
                return rowBottom + 2.0;
            }
        }

        return null;
    }

    // ========================================================================
    //  Detekcja nagłówka — priorytet 2: klastry linii poziomych
    //  Nagłówek = gęsty klaster linii na górze tabeli.
    //  Kończy się gdy gap do następnej linii jest >> średniego gapu nagłówka.
    // ========================================================================

    static double FindHeaderFromLineClusters(List<double> hLineYs)
    {
        if (hLineYs.Count <= 2)
            return hLineYs.Count > 1 ? hLineYs[1] : hLineYs[0];

        // Oblicz gapy
        var gaps = new List<double>();
        for (int i = 1; i < hLineYs.Count; i++)
            gaps.Add(hLineYs[i] - hLineYs[i - 1]);

        // Idź od góry, dodawaj linie dopóki gap jest mały.
        // Gdy gap >> średni dotychczasowy gap → koniec nagłówka.
        double sumGaps = gaps[0];
        double headerBottom = hLineYs[1];

        for (int i = 1; i < gaps.Count; i++)
        {
            var avgSoFar = sumGaps / i;
            var currentGap = gaps[i];

            if (currentGap > avgSoFar * 3.0 && currentGap > 25)
                break;

            sumGaps += currentGap;
            headerBottom = hLineYs[i + 1];
        }

        return headerBottom;
    }

    // ========================================================================
    //  Detekcja granic per strona
    // ========================================================================

    public static List<PageBounds> DetectAllPageBounds(
        string pdfPath, List<int>? pageIndices = null)
    {
        int pageCount;
        using (var doc = PdfDocument.Open(pdfPath))
            pageCount = doc.NumberOfPages;

        var pagesToProcess = pageIndices
            ?? Enumerable.Range(0, pageCount).ToList();

        var result = new List<PageBounds>();
        var allLines = PdfLineReader.ExtractLines(pdfPath, pagesToProcess);

        foreach (var pageIdx in pagesToProcess)
        {
            var pageLines = allLines.Where(l => l.Page == pageIdx).ToList();

            try
            {
                var tl = FilterTableLines(pageLines);

                // Per strona: szukaj nagłówka tą samą logiką
                var headerBottom = FindHeaderFromColumnNumbers(
                    pdfPath, pageIdx, tl.TableTop, tl.TableBottom, tl.VLineXs.Count - 1);

                headerBottom ??= FindHeaderFromLineClusters(tl.HLineYs);

                result.Add(new PageBounds
                {
                    Page = pageIdx,
                    ContentTop = headerBottom.Value,
                    ContentBottom = tl.TableBottom,
                    HasTable = true,
                });

                Console.WriteLine(
                    $"[Auto] Strona {pageIdx}: treść Y {headerBottom.Value:F1} — {tl.TableBottom:F1}");
            }
            catch
            {
                result.Add(new PageBounds { Page = pageIdx, HasTable = false });
                Console.WriteLine($"[Auto] Strona {pageIdx}: brak tabeli");
            }
        }

        return result;
    }

    // ========================================================================
    //  Ekstrakcja z per-page bounds
    // ========================================================================

    public static List<TableExtractor.ExtractedRow> ExtractWithPageBounds(
        string pdfPath,
        DetectedTable detected,
        List<PageBounds> pageBounds)
    {
        var allRows = new List<TableExtractor.ExtractedRow>();

        foreach (var pb in pageBounds.Where(p => p.HasTable))
        {
            var pageConfig = new TableConfig
            {
                Columns = detected.Columns,
                RowGapThreshold = detected.RowGapThreshold,
                TableYStart = pb.ContentTop,
                TableYEnd = pb.ContentBottom,
                Pages = [pb.Page],
                SkipHeaderRows = 0,
                MinFilledColumns = 1,
                XTolerance = 5.0,
                YLineTolerance = 3.0,
                FillDown = false, // fill globalny po złączeniu stron
            };

            var pageRows = TableExtractor.Extract(pdfPath, pageConfig);
            allRows.AddRange(pageRows);
        }

        // Fill dwukierunkowy globalnie (cross-page) —
        // sub-wiersze mogą przechodzić na nową stronę,
        // a Lp/Nr/Nazwa mogą być na Y ostatniego sub-wiersza
        TableExtractor.BidirectionalFill(allRows, detected.Columns);

        return allRows;
    }

    // ========================================================================
    //  Konwersja do TableConfig (referencyjny zapis)
    // ========================================================================

    public static TableConfig ToConfig(DetectedTable detected, List<int>? pages = null)
    {
        return new TableConfig
        {
            Columns = detected.Columns,
            RowGapThreshold = detected.RowGapThreshold,
            TableYStart = detected.HeaderBottom,
            TableYEnd = detected.TableBottom,
            Pages = pages,
            SkipHeaderRows = 0,
            MinFilledColumns = 1,
            XTolerance = 5.0,
            YLineTolerance = 3.0,
            FillDown = true,
        };
    }

    // ========================================================================
    //  Budowanie kolumn
    // ========================================================================

    static List<ColumnDef> BuildColumns(List<double> vLineXs)
    {
        var columns = new List<ColumnDef>();
        for (int i = 0; i < vLineXs.Count - 1; i++)
        {
            columns.Add(new ColumnDef
            {
                XMin = vLineXs[i],
                XMax = vLineXs[i + 1],
                Name = $"col_{i + 1}"
            });
        }
        return columns;
    }

    // ========================================================================
    //  Nazwy kolumn z nagłówka
    // ========================================================================

    static void NameColumnsFromHeaders(
        List<ColumnDef> columns, List<PdfWord> headerWords, int expectedColumnCount)
    {
        if (headerWords.Count == 0) return;

        // 1. Odfiltruj wiersz numerów kolumn (jeśli jest w headerWords)
        var wordsByY = headerWords
            .GroupBy(w => Math.Round(w.Top / 3.0) * 3.0)
            .OrderBy(g => g.Key)
            .ToList();

        var filteredWords = headerWords.ToList();

        if (wordsByY.Count > 1)
        {
            // Sprawdź OSTATNI wiersz — to zwykle numery kolumn
            var lastRow = wordsByY[^1];
            var lastTexts = lastRow.Select(w => w.Text.Trim()).ToList();
            var digitCount = lastTexts.Count(t => int.TryParse(t, out _));

            if (digitCount >= lastTexts.Count * 0.7 && digitCount >= 3)
            {
                var lastRowY = lastRow.Key;
                filteredWords = headerWords
                    .Where(w => Math.Round(w.Top / 3.0) * 3.0 != lastRowY)
                    .ToList();
            }
        }

        // 2. Przypisz słowa do kolumn
        var columnTexts = new Dictionary<string, List<PdfWord>>();
        foreach (var col in columns)
            columnTexts[col.Name] = [];

        foreach (var word in filteredWords)
        {
            var center = word.CenterX;
            foreach (var col in columns)
            {
                if (center >= col.XMin - 5 && center <= col.XMax + 5)
                {
                    columnTexts[col.Name].Add(word);
                    break;
                }
            }
        }

        // 3. Zbuduj komplet wierszy nagłówka per kolumna.
        //    Następnie wybierz "liściowy" blok (ostatni gęsty segment),
        //    czyli szczegółową nazwę kolumny bez nadrzędnych merged headers.
        var headerRowsPerColumn = new Dictionary<ColumnDef, List<HeaderTextGroup>>();
        foreach (var col in columns)
        {
            var words = columnTexts[col.Name];
            if (words.Count == 0) continue;

            var colWordsByY = words
                .GroupBy(w => Math.Round(w.Top / 3.0) * 3.0)
                .OrderBy(g => g.Key)
                .ToList();

            var rowTexts = colWordsByY
                .Select(g => new HeaderTextGroup(
                    g.Key,
                    string.Join(" ", g.OrderBy(w => w.X0).Select(w => w.Text)).Trim()))
                .Where(group => !string.IsNullOrWhiteSpace(group.Text))
                .ToList();

            if (rowTexts.Count > 0)
                headerRowsPerColumn[col] = rowTexts;
        }

        var candidateNames = new Dictionary<ColumnDef, string>();
        foreach (var col in columns)
        {
            if (!headerRowsPerColumn.TryGetValue(col, out var rowTexts) || rowTexts.Count == 0)
                continue;

            var leafGroups = SelectLeafHeaderGroups(rowTexts);
            var name = CombineHeaderTexts(leafGroups.Select(g => g.Text));

            if (string.IsNullOrWhiteSpace(name))
                name = CombineHeaderTexts(rowTexts.Select(g => g.Text));

            candidateNames[col] = name;
        }

        ExpandDuplicateHeaderNames(candidateNames, headerRowsPerColumn);

        var duplicateCounters = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var col in columns)
        {
            if (!candidateNames.TryGetValue(col, out var name) || string.IsNullOrWhiteSpace(name))
                continue;

            if (!duplicateCounters.TryAdd(name, 1))
            {
                duplicateCounters[name]++;
                name = $"{name}_{duplicateCounters[name]}";
            }

            col.Name = name;
        }
    }

    static List<HeaderTextGroup> SelectLeafHeaderGroups(List<HeaderTextGroup> groups)
    {
        if (groups.Count <= 1)
            return groups;

        var gaps = new List<double>();
        for (int i = 1; i < groups.Count; i++)
            gaps.Add(groups[i].Y - groups[i - 1].Y);

        if (gaps.Count == 0)
            return groups;

        var sortedGaps = gaps.OrderBy(g => g).ToList();
        var smallGapSampleCount = Math.Max(1, (sortedGaps.Count + 1) / 2);
        var typicalSmallGap = sortedGaps.Take(smallGapSampleCount).Average();
        var splitThreshold = Math.Max(8.0, typicalSmallGap * 1.7);

        int lastBreakIndex = -1;
        for (int i = 0; i < gaps.Count; i++)
        {
            if (gaps[i] > splitThreshold)
                lastBreakIndex = i;
        }

        return lastBreakIndex >= 0
            ? groups.Skip(lastBreakIndex + 1).ToList()
            : groups;
    }

    static string CombineHeaderTexts(IEnumerable<string> parts)
    {
        var normalizedParts = parts
            .Select(NormalizeHeaderPart)
            .Where(part => !string.IsNullOrWhiteSpace(part))
            .ToList();

        if (normalizedParts.Count == 0)
            return "";

        var sb = new System.Text.StringBuilder();
        foreach (var part in normalizedParts)
        {
            if (sb.Length == 0)
            {
                sb.Append(part);
                continue;
            }

            if (sb[^1] == '-')
            {
                sb.Length--;
                sb.Append(part);
                continue;
            }

            if (sb.ToString().EndsWith(part, StringComparison.OrdinalIgnoreCase))
                continue;

            sb.Append(' ');
            sb.Append(part);
        }

        return sb.ToString().Trim();
    }

    static string NormalizeHeaderPart(string text)
    {
        return string.Join(" ", text
            .Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
    }

    static void ExpandDuplicateHeaderNames(
        Dictionary<ColumnDef, string> candidateNames,
        Dictionary<ColumnDef, List<HeaderTextGroup>> headerRowsPerColumn)
    {
        bool changed;
        do
        {
            changed = false;

            var duplicateGroups = candidateNames
                .GroupBy(kvp => kvp.Value, StringComparer.OrdinalIgnoreCase)
                .Where(g => !string.IsNullOrWhiteSpace(g.Key) && g.Count() > 1)
                .ToList();

            foreach (var group in duplicateGroups)
            {
                foreach (var kvp in group)
                {
                    var col = kvp.Key;
                    if (!headerRowsPerColumn.TryGetValue(col, out var allGroups) || allGroups.Count == 0)
                        continue;

                    var currentName = candidateNames[col];
                    int currentPartCount = CountCombinedParts(currentName);
                    if (currentPartCount >= allGroups.Count)
                        continue;

                    var expandedParts = allGroups
                        .Skip(Math.Max(0, allGroups.Count - (currentPartCount + 1)))
                        .Select(g => g.Text);

                    candidateNames[col] = CombineHeaderTexts(expandedParts);
                    changed = true;
                }
            }
        }
        while (changed);
    }

    static int CountCombinedParts(string combinedName)
    {
        if (string.IsNullOrWhiteSpace(combinedName))
            return 0;

        return combinedName.Split(' ', StringSplitOptions.RemoveEmptyEntries).Length;
    }

    // ========================================================================
    //  Auto row_gap_threshold
    // ========================================================================

    static double CalculateRowGapThreshold(List<PdfWord> words)
    {
        if (words.Count < 3) return 14.0;

        var gaps = Diagnostics.AnalyzeYGaps(words);
        var gapValues = gaps
            .Select(g => g.Gap)
            .Where(g => g > 0.5)
            .OrderBy(g => g)
            .ToList();

        if (gapValues.Count < 3) return 14.0;

        double maxJump = 0;
        int maxJumpIdx = 1;

        for (int i = 1; i < gapValues.Count; i++)
        {
            var jump = gapValues[i] - gapValues[i - 1];
            if (jump > maxJump)
            {
                maxJump = jump;
                maxJumpIdx = i;
            }
        }

        var median = gapValues[gapValues.Count / 2];

        if (maxJump < median * 0.3)
            return Math.Round(gapValues[0] * 0.8, 1);

        var threshold = (gapValues[maxJumpIdx - 1] + gapValues[maxJumpIdx]) / 2.0;
        return Math.Round(threshold, 1);
    }

    // ========================================================================
    //  Klasteryzacja
    // ========================================================================

    public static List<double> ClusterValues(List<double> sorted, double tolerance)
    {
        if (sorted.Count == 0) return [];

        var clusters = new List<List<double>> { new() { sorted[0] } };

        for (int i = 1; i < sorted.Count; i++)
        {
            if (sorted[i] - clusters[^1].Average() < tolerance)
                clusters[^1].Add(sorted[i]);
            else
                clusters.Add(new() { sorted[i] });
        }

        return clusters.Select(c => Math.Round(c.Average(), 2)).ToList();
    }
}

// ── Program.cs ──


// =============================================================================
//  CLI: auto / diagnose / extract / dump-config
//  Dwa tryby pracy:
//    auto    — pełna automatyka (wykryj strukturę → wyciągnij dane → eksportuj)
//    extract — ręczny z plikiem config.json
// =============================================================================

if (args.Length == 0)
{
    PrintHelp();
    return 0;
}

var command = args[0].ToLower();

return command switch
{
    "auto" => RunAuto(args[1..]),
    "diagnose" => RunDiagnose(args[1..]),
    "extract" => RunExtract(args[1..]),
    "dump-config" => RunDumpConfig(args[1..]),
    "--help" or "-h" => PrintHelp(),
    _ => PrintError($"Nieznana komenda: {command}"),
};

// =============================================================================
//  AUTO — pełny tryb automatyczny
// =============================================================================

static int RunAuto(string[] args)
{
    string? pdfPath = null;
    string outputDir = ".";
    int detectPage = 0;
    string? pagesArg = null;

    for (int i = 0; i < args.Length; i++)
    {
        switch (args[i])
        {
            case "--output-dir" or "-o" when i + 1 < args.Length:
                outputDir = args[++i];
                break;
            case "--detect-page" when i + 1 < args.Length:
                detectPage = int.Parse(args[++i]);
                break;
            case "--pages" when i + 1 < args.Length:
                pagesArg = args[++i];
                break;
            case "--help" or "-h":
                Console.WriteLine("""
                Użycie: auto <plik.pdf> [opcje]

                Pełny tryb automatyczny: wykrywa strukturę tabeli z linii PDF,
                automatycznie wyciąga dane i eksportuje do JSON + XLSX.

                Opcje:
                  --output-dir, -o DIR   Katalog na wyniki (domyślnie: .)
                  --detect-page N        Strona do detekcji struktury (0-based, domyślnie: 0)
                  --pages 0,1,2          Strony do ekstrakcji (domyślnie: wszystkie)
                """);
                return 0;
            default:
                if (!args[i].StartsWith('-') && pdfPath is null)
                    pdfPath = args[i];
                else
                {
                    Console.Error.WriteLine($"Nieznany argument: {args[i]}");
                    return 1;
                }
                break;
        }
    }

    if (pdfPath is null)
    {
        Console.Error.WriteLine("Brak ścieżki do PDF. Użycie: auto <plik.pdf>");
        return 1;
    }

    if (!File.Exists(pdfPath))
    {
        Console.Error.WriteLine($"Plik nie istnieje: {pdfPath}");
        return 1;
    }

    Directory.CreateDirectory(outputDir);
    var pageList = pagesArg?.Split(',').Select(p => int.Parse(p.Trim())).ToList();

    Console.WriteLine(new string('=', 70));
    Console.WriteLine("  TRYB AUTOMATYCZNY");
    Console.WriteLine(new string('=', 70));
    Console.WriteLine($"Plik: {pdfPath}");
    Console.WriteLine();

    // ---- Krok 1: Auto-detekcja struktury ----
    Console.WriteLine("── Krok 1: Detekcja struktury tabeli ──");
    AutoDetector.DetectedTable detected;
    try
    {
        detected = AutoDetector.Detect(pdfPath, detectPage);
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"BŁĄD detekcji: {ex.Message}");
        Console.Error.WriteLine("Spróbuj trybu ręcznego: diagnose → dump-config → extract");
        return 1;
    }

    // Zapisz wykryty config do pliku (dla inspekcji / ręcznej korekty)
    var config = AutoDetector.ToConfig(detected, pageList);
    var configPath = Path.Combine(outputDir, "auto_config.json");
    config.SaveToJson(configPath);
    Console.WriteLine($"[Auto] Config zapisany: {configPath}");
    Console.WriteLine();

    // ---- Krok 2: Detekcja granic per strona + ekstrakcja ----
    Console.WriteLine("── Krok 2: Detekcja granic per strona + ekstrakcja ──");
    var pageBounds = AutoDetector.DetectAllPageBounds(pdfPath, pageList);
    var pagesWithTable = pageBounds.Count(p => p.HasTable);
    Console.WriteLine($"[Auto] Strony z tabelą: {pagesWithTable}/{pageBounds.Count}");
    Console.WriteLine();

    var rows = AutoDetector.ExtractWithPageBounds(pdfPath, detected, pageBounds);
    Console.WriteLine($"Wyekstrahowano {rows.Count} wierszy");

    if (rows.Count == 0)
    {
        Console.Error.WriteLine("UWAGA: Brak wyników. Sprawdź auto_config.json i popraw ręcznie.");
        return 1;
    }

    // Fill-down: pod-wiersze dziedziczą Lp/Nr/Nazwa/KW z wiersza nadrzędnego
    TableExtractor.FillDown(rows, config.Columns);
    Console.WriteLine("[Auto] Fill-down: uzupełniono odziedziczone wartości");

    // Podgląd
    Console.WriteLine();
    Console.WriteLine("Podgląd (pierwsze 3 wiersze):");
    Console.WriteLine(new string('-', 70));
    foreach (var row in rows.Take(3))
    {
        foreach (var col in config.Columns)
        {
            var val = row.Values.GetValueOrDefault(col.Name, "");
            val = val.Replace("\n", " | ");
            if (val.Length > 60) val = val[..60] + "...";
            Console.WriteLine($"  {col.Name,20}: {val}");
        }
        Console.WriteLine($"  {"_page",20}: {row.Page}");
        Console.WriteLine();
    }

    // ---- Krok 3: Eksport ----
    Console.WriteLine("── Krok 3: Eksport ──");

    var table = ExtractedTable.FromExtractedRows(rows, config.Columns, pdfPath, detected);

    var jsonPath = Path.Combine(outputDir, "extracted_table.json");
    Exporters.ToJsonModel(table, jsonPath);
    Console.WriteLine($"  → JSON: {jsonPath}");

    var xlsxPath = Path.Combine(outputDir, "extracted_table.xlsx");
    Exporters.ToXlsx(table, xlsxPath);
    Console.WriteLine($"  → XLSX: {xlsxPath}");

    Console.WriteLine();
    Console.WriteLine(new string('=', 70));
    Console.WriteLine($"  Gotowe! {rows.Count} wierszy × {config.Columns.Count} kolumn");
    Console.WriteLine(new string('=', 70));

    return 0;
}

// =============================================================================
//  Diagnose (tryb ręczny — krok 1)
// =============================================================================

static int RunDiagnose(string[] args)
{
    string? pdfPath = null;
    string? pages = null;
    double? tableTop = null;
    double? tableBottom = null;
    string outputDir = ".";

    for (int i = 0; i < args.Length; i++)
    {
        switch (args[i])
        {
            case "--pages" when i + 1 < args.Length:
                pages = args[++i];
                break;
            case "--table-top" when i + 1 < args.Length:
                tableTop = double.Parse(args[++i]);
                break;
            case "--table-bottom" when i + 1 < args.Length:
                tableBottom = double.Parse(args[++i]);
                break;
            case "--output-dir" when i + 1 < args.Length:
                outputDir = args[++i];
                break;
            case "--help" or "-h":
                Console.WriteLine("Użycie: diagnose <plik.pdf> [--pages 0,1,2] [--table-top Y] [--table-bottom Y] [--output-dir .]");
                return 0;
            default:
                if (!args[i].StartsWith('-') && pdfPath is null)
                    pdfPath = args[i];
                else
                {
                    Console.Error.WriteLine($"Nieznany argument: {args[i]}");
                    return 1;
                }
                break;
        }
    }

    if (pdfPath is null)
    {
        Console.Error.WriteLine("Brak ścieżki do PDF. Użycie: diagnose <plik.pdf>");
        return 1;
    }

    if (!File.Exists(pdfPath))
    {
        Console.Error.WriteLine($"Plik nie istnieje: {pdfPath}");
        return 1;
    }

    var pageList = pages?.Split(',').Select(p => int.Parse(p.Trim())).ToList();
    Directory.CreateDirectory(outputDir);

    Console.WriteLine($"Analizuję: {pdfPath}");
    Console.WriteLine();

    var words = PdfWordReader.ExtractWords(pdfPath, pageList, tableTop, tableBottom);

    if (words.Count == 0)
    {
        Console.Error.WriteLine("BŁĄD: Nie znaleziono żadnych słów. Sprawdź ścieżkę i parametry.");
        return 1;
    }

    var pageCount = words.Select(w => w.Page).Distinct().Count();
    Console.WriteLine($"  Znaleziono {words.Count} słów na {pageCount} stronach");

    // Diagnostyka linii graficznych
    var lines = PdfLineReader.ExtractLines(pdfPath, pageList);
    var hLineCount = lines.Count(l => l.Orientation == LineOrientation.Horizontal);
    var vLineCount = lines.Count(l => l.Orientation == LineOrientation.Vertical);
    Console.WriteLine($"  Linie graficzne: {hLineCount} poziomych, {vLineCount} pionowych");

    var xClusters = Diagnostics.AnalyzeXClusters(words);
    var gaps = Diagnostics.AnalyzeYGaps(words);

    var csvPath = Path.Combine(outputDir, "diagnose_words.csv");
    Diagnostics.SaveWordsCsv(words, csvPath);
    Console.WriteLine($"  → Słowa z koordynatami: {csvPath}");

    // Zapisz linie do CSV
    var linesCsvPath = Path.Combine(outputDir, "diagnose_lines.csv");
    Diagnostics.SaveLinesCsv(lines, linesCsvPath);
    Console.WriteLine($"  → Linie graficzne: {linesCsvPath}");

    var report = Diagnostics.GenerateReport(words, xClusters, gaps);
    var reportPath = Path.Combine(outputDir, "diagnose_report.txt");
    File.WriteAllText(reportPath, report);
    Console.WriteLine($"  → Raport: {reportPath}");
    Console.WriteLine();
    Console.WriteLine(report);

    return 0;
}

// =============================================================================
//  Extract (tryb ręczny — krok 2)
// =============================================================================

static int RunExtract(string[] args)
{
    string? pdfPath = null;
    string? configPath = null;
    string output = "extracted_table.csv";
    string format = "csv";

    for (int i = 0; i < args.Length; i++)
    {
        switch (args[i])
        {
            case "--config" when i + 1 < args.Length:
                configPath = args[++i];
                break;
            case "--output" or "-o" when i + 1 < args.Length:
                output = args[++i];
                break;
            case "--format" or "-f" when i + 1 < args.Length:
                format = args[++i];
                break;
            case "--help" or "-h":
                Console.WriteLine("Użycie: extract <plik.pdf> --config config.json [-o wynik.csv] [-f csv|json|tsv|xlsx]");
                return 0;
            default:
                if (!args[i].StartsWith('-') && pdfPath is null)
                    pdfPath = args[i];
                else
                {
                    Console.Error.WriteLine($"Nieznany argument: {args[i]}");
                    return 1;
                }
                break;
        }
    }

    if (pdfPath is null)
    {
        Console.Error.WriteLine("Brak ścieżki do PDF. Użycie: extract <plik.pdf> --config config.json");
        return 1;
    }

    if (!File.Exists(pdfPath))
    {
        Console.Error.WriteLine($"Plik nie istnieje: {pdfPath}");
        return 1;
    }

    TableConfig config;
    if (configPath is not null)
    {
        if (!File.Exists(configPath))
        {
            Console.Error.WriteLine($"Config nie istnieje: {configPath}");
            return 1;
        }
        config = TableConfig.LoadFromJson(configPath);
        Console.WriteLine($"Config załadowany z: {configPath}");
    }
    else
    {
        config = new TableConfig();
        Console.WriteLine("Używam domyślnego configu (podaj --config config.json)");
    }

    Console.WriteLine($"Kolumny: [{string.Join(", ", config.Columns.Select(c => c.Name))}]");
    Console.WriteLine($"Row gap threshold: {config.RowGapThreshold} pt");
    Console.WriteLine($"Przetwarzam: {pdfPath}");
    Console.WriteLine();

    var rows = TableExtractor.Extract(pdfPath, config);
    Console.WriteLine($"Wyekstrahowano {rows.Count} wierszy tabeli");

    if (rows.Count == 0)
    {
        Console.Error.WriteLine("UWAGA: Brak wyników. Sprawdź config (kolumny, threshold, obszar tabeli).");
        return 1;
    }

    // Podgląd
    Console.WriteLine();
    Console.WriteLine("Podgląd (pierwsze 3 wiersze):");
    Console.WriteLine(new string('-', 70));

    foreach (var row in rows.Take(3))
    {
        foreach (var col in config.Columns)
        {
            var val = row.Values.GetValueOrDefault(col.Name, "");
            val = val.Replace("\n", " | ");
            if (val.Length > 60) val = val[..60] + "...";
            Console.WriteLine($"  {col.Name,15}: {val}");
        }
        Console.WriteLine($"  {"_page",15}: {row.Page}");
        Console.WriteLine();
    }

    // Eksport
    switch (format.ToLower())
    {
        case "csv":
            Exporters.ToCsv(rows, config.Columns, output);
            break;
        case "json":
            Exporters.ToJson(rows, output);
            break;
        case "tsv":
            Exporters.ToTsv(rows, config.Columns, output);
            break;
        case "xlsx":
            Exporters.ToXlsx(rows, config.Columns, output);
            break;
        default:
            Console.Error.WriteLine($"Nieznany format: {format}");
            return 1;
    }

    Console.WriteLine($"Zapisano: {output} ({format})");
    return 0;
}

// =============================================================================
//  Dump Config
// =============================================================================

static int RunDumpConfig(string[] args)
{
    string output = "config.json";

    for (int i = 0; i < args.Length; i++)
    {
        switch (args[i])
        {
            case "--output" or "-o" when i + 1 < args.Length:
                output = args[++i];
                break;
            case "--help" or "-h":
                Console.WriteLine("Użycie: dump-config [-o config.json]");
                return 0;
            default:
                Console.Error.WriteLine($"Nieznany argument: {args[i]}");
                return 1;
        }
    }

    var config = new TableConfig();
    config.SaveToJson(output);
    Console.WriteLine($"Przykładowy config zapisany do: {output}");
    Console.WriteLine("Edytuj kolumny i parametry, potem uruchom:");
    Console.WriteLine($"  dotnet run -- extract PLIK.pdf --config {output}");
    return 0;
}

// =============================================================================
//  Help
// =============================================================================

static int PrintHelp()
{
    Console.WriteLine("""
    PdfTableExtractor — ekstraktor tabel z PDF-ów

    ═══════════════════════════════════════════════════════════════════
    TRYB PEŁNY (automatyczny):
    ═══════════════════════════════════════════════════════════════════

      auto <plik.pdf>           Wykryj strukturę → wyciągnij dane → eksportuj
        --output-dir, -o DIR      Katalog na wyniki
        --detect-page N           Strona do detekcji (0-based, domyślnie: 0)
        --pages 0,1,2             Strony do ekstrakcji (domyślnie: wszystkie)

      Generuje: extracted_table.json, extracted_table.xlsx, auto_config.json

    ═══════════════════════════════════════════════════════════════════
    TRYB RĘCZNY (krok po kroku):
    ═══════════════════════════════════════════════════════════════════

      diagnose <plik.pdf>       Krok 1: Analiza PDF
        --pages 0,1,2             Indeksy stron (0-based)
        --table-top Y             Y start tabeli (pt od góry)
        --table-bottom Y          Y koniec tabeli (pt od góry)
        --output-dir .            Katalog na wyniki

      extract <plik.pdf>        Krok 2: Ekstrakcja tabeli
        --config config.json      Plik konfiguracyjny
        -o wynik.csv              Plik wyjściowy
        -f csv|json|tsv|xlsx      Format wyjściowy

      dump-config               Wygeneruj przykładowy config.json
        -o config.json            Ścieżka do pliku

    ═══════════════════════════════════════════════════════════════════
    PRZYKŁADY:
    ═══════════════════════════════════════════════════════════════════

      Pełny auto:
        dotnet run -- auto plik.pdf -o wyniki/

      Ręczny:
        dotnet run -- diagnose faktura.pdf
        dotnet run -- dump-config
        dotnet run -- extract faktura.pdf --config config.json -f xlsx -o wynik.xlsx
    """);
    return 0;
}

static int PrintError(string msg)
{
    Console.Error.WriteLine(msg);
    Console.Error.WriteLine("Użyj --help aby zobaczyć dostępne komendy.");
    return 1;
}
