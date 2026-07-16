using PdfToWordConverter.Models;
using System;
using System.Collections.Generic;
using System.Linq;

namespace PdfToWordConverter.Services
{
    public class NativeTableDetectionService
    {
        private const double MinimumConfidence = 0.85;

        public NativeTableDetectionResult DetectAndApply(PageModel page)
        {
            var result = new NativeTableDetectionResult();
            if (page == null)
                return result;

            var tables = DetectTables(page);
            page.NativeTables = tables;
            result.DetectedTables = tables.Count;

            if (tables.Count == 0)
                return result;

            var assigned = AssignTextRuns(page, tables);
            result.AssignedRuns = assigned.Count;
            RemoveAssignedRuns(page, assigned);
            return result;
        }

        public IList<NativeTableModel> DetectTables(PageModel page)
        {
            var result = new List<NativeTableModel>();
            if (page == null || page.VectorPaths == null || page.VectorPaths.Count == 0)
                return result;

            double tolerance = GetTolerance(page);
            var segments = ExtractSegments(page, tolerance).ToList();
            var horizontal = MergeSegments(segments.Where(s => s.Orientation == SegmentOrientation.Horizontal), tolerance);
            var vertical = MergeSegments(segments.Where(s => s.Orientation == SegmentOrientation.Vertical), tolerance);
            if (horizontal.Count < 3 || vertical.Count < 3)
                return result;

            var components = BuildConnectedComponents(horizontal, vertical, tolerance);
            foreach (var component in components)
            {
                var table = BuildTable(component.Horizontal, component.Vertical, page, tolerance);
                if (table != null && table.Confidence >= MinimumConfidence)
                    result.Add(table);
            }

            result = result
                .OrderByDescending(t => t.Y + t.Height)
                .ThenBy(t => t.X)
                .ThenBy(t => t.SourceOrder)
                .ToList();

            for (int i = 0; i < result.Count; i++)
                result[i].TableNumber = i + 1;

            ApplyHeaderFill(page, result);
            return result;
        }

        private static IList<TextRunModel> AssignTextRuns(PageModel page, IList<NativeTableModel> tables)
        {
            var assigned = new HashSet<TextRunModel>();
            if (page == null || page.Blocks == null || tables == null || tables.Count == 0)
                return assigned.ToList();

            var cells = tables
                .SelectMany(t => t.Rows ?? new List<NativeTableRowModel>())
                .SelectMany(r => r.Cells ?? new List<NativeTableCellModel>())
                .ToList();
            if (cells.Count == 0)
                return assigned.ToList();

            foreach (var run in page.Blocks
                .SelectMany(b => b == null || b.Lines == null ? new List<TextLineModel>() : b.Lines)
                .SelectMany(l => l == null || l.Runs == null ? new List<TextRunModel>() : l.Runs)
                .Where(r => r != null && !string.IsNullOrWhiteSpace(r.Text)))
            {
                NativeTableCellModel bestCell = null;
                double bestScore = 0;
                foreach (var cell in cells)
                {
                    double score = GetRunCellScore(run, cell);
                    if (score > bestScore)
                    {
                        bestScore = score;
                        bestCell = cell;
                    }
                }

                if (bestCell != null && bestScore >= 0.40)
                {
                    bestCell.Runs.Add(run);
                    assigned.Add(run);
                }
            }

            foreach (var cell in cells)
                cell.Lines = BuildCellLines(cell.Runs).ToList();

            return assigned.ToList();
        }

        private static IList<TextLineModel> BuildCellLines(IList<TextRunModel> runs)
        {
            var result = new List<TextLineModel>();
            var source = (runs ?? new List<TextRunModel>())
                .Where(r => r != null && !string.IsNullOrWhiteSpace(r.Text))
                .OrderByDescending(r => r.Y + r.Height / 2.0)
                .ThenBy(r => r.X)
                .ToList();
            if (source.Count == 0)
                return result;

            var groups = new List<List<TextRunModel>>();
            foreach (var run in source)
            {
                double center = run.Y + run.Height / 2.0;
                List<TextRunModel> match = null;
                foreach (var group in groups)
                {
                    double groupCenter = group.Average(r => r.Y + r.Height / 2.0);
                    double tolerance = Math.Max(2.0, Math.Max(group.Average(r => r.Height), run.Height) * 0.70);
                    if (Math.Abs(center - groupCenter) <= tolerance)
                    {
                        match = group;
                        break;
                    }
                }

                if (match == null)
                {
                    match = new List<TextRunModel>();
                    groups.Add(match);
                }
                match.Add(run);
            }

            int number = 1;
            foreach (var group in groups.OrderByDescending(g => g.Average(r => r.Y + r.Height / 2.0)))
            {
                bool rtl = RtlTextService.IsDominantRtl(string.Join(" ", group.Select(r => r.Text))) ||
                           group.Any(r => r.IsRightToLeft || RtlTextService.ContainsRtl(r.Text));
                var ordered = rtl
                    ? group.OrderByDescending(r => r.X).ToList()
                    : group.OrderBy(r => r.X).ToList();
                result.Add(new TextLineModel
                {
                    LineNumber = number++,
                    IsRightToLeft = rtl,
                    Runs = ordered,
                    X = ordered.Min(r => r.X),
                    Y = ordered.Min(r => r.Y),
                    Width = ordered.Max(r => r.X + Math.Max(0, r.Width)) - ordered.Min(r => r.X),
                    Height = ordered.Max(r => r.Y + Math.Max(0, r.Height)) - ordered.Min(r => r.Y)
                });
            }

            return result;
        }

        private static void RemoveAssignedRuns(PageModel page, IList<TextRunModel> assigned)
        {
            if (page == null || page.Blocks == null || assigned == null || assigned.Count == 0)
                return;

            var assignedSet = new HashSet<TextRunModel>(assigned);
            foreach (var block in page.Blocks)
            {
                if (block == null || block.Lines == null)
                    continue;

                foreach (var line in block.Lines)
                {
                    if (line == null || line.Runs == null)
                        continue;
                    line.Runs = line.Runs.Where(r => r != null && !assignedSet.Contains(r)).ToList();
                }
                block.Lines = block.Lines.Where(l => l != null && l.Runs != null && l.Runs.Any(r => r != null && !string.IsNullOrWhiteSpace(r.Text))).ToList();
            }

            page.Blocks = page.Blocks.Where(b => b != null && b.Lines != null && b.Lines.Count > 0).ToList();
        }

        private static double GetRunCellScore(TextRunModel run, NativeTableCellModel cell)
        {
            if (run == null || cell == null)
                return 0;

            double centerX = run.X + Math.Max(0, run.Width) / 2.0;
            double centerY = run.Y + Math.Max(0, run.Height) / 2.0;
            bool centerInside = centerX >= cell.X && centerX <= cell.X + cell.Width &&
                                centerY >= cell.Y && centerY <= cell.Y + cell.Height;
            double overlap = GetOverlapArea(run.X, run.Y, run.Width, run.Height, cell.X, cell.Y, cell.Width, cell.Height);
            double runArea = Math.Max(1.0, Math.Max(0, run.Width) * Math.Max(0, run.Height));
            double ratio = overlap / runArea;
            return centerInside ? Math.Max(0.75, ratio) : ratio;
        }

        private static NativeTableModel BuildTable(IList<LineSegment> horizontal, IList<LineSegment> vertical, PageModel page, double tolerance)
        {
            var xs = ClusterValues(vertical.Select(v => v.Fixed), tolerance).OrderBy(x => x).ToList();
            var ys = ClusterValues(horizontal.Select(h => h.Fixed), tolerance).OrderByDescending(y => y).ToList();
            int columns = xs.Count - 1;
            int rows = ys.Count - 1;
            if (columns < 2 || rows < 2)
                return null;

            int required = ys.Count * columns + xs.Count * rows;
            int present = 0;
            bool outerClosed = true;

            for (int yIndex = 0; yIndex < ys.Count; yIndex++)
            {
                for (int column = 0; column < columns; column++)
                {
                    bool has = HasHorizontalEdge(horizontal, ys[yIndex], xs[column], xs[column + 1], tolerance);
                    if (has) present++;
                    if ((yIndex == 0 || yIndex == ys.Count - 1) && !has)
                        outerClosed = false;
                }
            }

            for (int xIndex = 0; xIndex < xs.Count; xIndex++)
            {
                for (int row = 0; row < rows; row++)
                {
                    bool has = HasVerticalEdge(vertical, xs[xIndex], ys[row + 1], ys[row], tolerance);
                    if (has) present++;
                    if ((xIndex == 0 || xIndex == xs.Count - 1) && !has)
                        outerClosed = false;
                }
            }

            if (!outerClosed || required == 0)
                return null;

            double confidence = present / (double)required;
            if (confidence < MinimumConfidence)
                return null;

            double left = xs.First();
            double right = xs.Last();
            double bottom = ys.Last();
            double top = ys.First();
            var table = new NativeTableModel
            {
                SourceOrder = horizontal.Concat(vertical).Select(s => s.SourceOrder).DefaultIfEmpty(0).Min(),
                X = left,
                Y = bottom,
                Width = Math.Max(0, right - left),
                Height = Math.Max(0, top - bottom),
                Confidence = confidence
            };

            int sourceOrder = table.SourceOrder;
            for (int row = 0; row < rows; row++)
            {
                double rowTop = ys[row];
                double rowBottom = ys[row + 1];
                var rowModel = new NativeTableRowModel
                {
                    RowNumber = row + 1,
                    SourceOrder = sourceOrder++,
                    X = left,
                    Y = rowBottom,
                    Width = Math.Max(0, right - left),
                    Height = Math.Max(0, rowTop - rowBottom),
                    Confidence = confidence
                };

                for (int column = 0; column < columns; column++)
                {
                    rowModel.Cells.Add(new NativeTableCellModel
                    {
                        RowNumber = row + 1,
                        ColumnNumber = column + 1,
                        SourceOrder = sourceOrder++,
                        X = xs[column],
                        Y = rowBottom,
                        Width = Math.Max(0, xs[column + 1] - xs[column]),
                        Height = Math.Max(0, rowTop - rowBottom),
                        Confidence = confidence
                    });
                }

                table.Rows.Add(rowModel);
            }

            return table;
        }

        private static bool HasHorizontalEdge(IList<LineSegment> lines, double y, double x1, double x2, double tolerance)
        {
            return lines.Any(l => Math.Abs(l.Fixed - y) <= tolerance &&
                                  l.Start <= x1 + tolerance &&
                                  l.End >= x2 - tolerance);
        }

        private static bool HasVerticalEdge(IList<LineSegment> lines, double x, double y1, double y2, double tolerance)
        {
            return lines.Any(l => Math.Abs(l.Fixed - x) <= tolerance &&
                                  l.Start <= y1 + tolerance &&
                                  l.End >= y2 - tolerance);
        }

        private static IList<LineComponent> BuildConnectedComponents(IList<LineSegment> horizontal, IList<LineSegment> vertical, double tolerance)
        {
            var all = horizontal.Concat(vertical).ToList();
            var union = new UnionFind(all.Count);
            for (int h = 0; h < horizontal.Count; h++)
            {
                for (int v = 0; v < vertical.Count; v++)
                {
                    if (Intersects(horizontal[h], vertical[v], tolerance))
                        union.Union(all.IndexOf(horizontal[h]), all.IndexOf(vertical[v]));
                }
            }

            return all
                .Select((segment, index) => new { Root = union.Find(index), Segment = segment })
                .GroupBy(x => x.Root)
                .Select(g => new LineComponent
                {
                    Horizontal = g.Select(x => x.Segment).Where(s => s.Orientation == SegmentOrientation.Horizontal).ToList(),
                    Vertical = g.Select(x => x.Segment).Where(s => s.Orientation == SegmentOrientation.Vertical).ToList()
                })
                .Where(c => c.Horizontal.Count >= 3 && c.Vertical.Count >= 3)
                .ToList();
        }

        private static bool Intersects(LineSegment horizontal, LineSegment vertical, double tolerance)
        {
            return horizontal.Orientation == SegmentOrientation.Horizontal &&
                   vertical.Orientation == SegmentOrientation.Vertical &&
                   vertical.Fixed >= horizontal.Start - tolerance &&
                   vertical.Fixed <= horizontal.End + tolerance &&
                   horizontal.Fixed >= vertical.Start - tolerance &&
                   horizontal.Fixed <= vertical.End + tolerance;
        }

        private static IList<LineSegment> MergeSegments(IEnumerable<LineSegment> source, double tolerance)
        {
            var result = new List<LineSegment>();
            var pending = (source ?? Enumerable.Empty<LineSegment>())
                .Where(s => s != null && s.Length > Math.Max(2.0, tolerance))
                .OrderBy(s => s.Fixed)
                .ThenBy(s => s.Start)
                .ToList();
            if (pending.Count == 0)
                return result;

            var fixedClusters = new List<List<LineSegment>>();
            foreach (var segment in pending)
            {
                var cluster = fixedClusters.FirstOrDefault(c => Math.Abs(c.Average(s => s.Fixed) - segment.Fixed) <= tolerance);
                if (cluster == null)
                {
                    cluster = new List<LineSegment>();
                    fixedClusters.Add(cluster);
                }
                cluster.Add(segment);
            }

            foreach (var fixedCluster in fixedClusters)
            {
                double fixedValue = fixedCluster.Average(s => s.Fixed);
                var ordered = fixedCluster.OrderBy(s => s.Start).ToList();
                LineSegment current = null;
                foreach (var segment in ordered)
                {
                    if (current == null)
                    {
                        current = segment.CloneWithFixed(fixedValue);
                        continue;
                    }

                    if (segment.Start <= current.End + tolerance * 2.0)
                    {
                        current.End = Math.Max(current.End, segment.End);
                        current.SourceOrder = Math.Min(current.SourceOrder, segment.SourceOrder);
                    }
                    else
                    {
                        result.Add(current);
                        current = segment.CloneWithFixed(fixedValue);
                    }
                }

                if (current != null)
                    result.Add(current);
            }

            return result;
        }

        private static IEnumerable<LineSegment> ExtractSegments(PageModel page, double tolerance)
        {
            foreach (var path in page.VectorPaths ?? new List<VectorPathModel>())
            {
                if (path == null)
                    continue;

                foreach (var subPath in path.SubPaths ?? new List<VectorSubPathModel>())
                {
                    if (subPath == null)
                        continue;

                    if (subPath.IsDrawnAsRectangle && subPath.Width > tolerance && subPath.Height > tolerance)
                    {
                        foreach (var edge in BuildRectangleEdges(subPath.X, subPath.Y, subPath.Width, subPath.Height, path.SourceOrder))
                            yield return edge;
                    }

                    var points = (subPath.Points ?? new List<VectorPointModel>()).Where(p => p != null).ToList();
                    for (int i = 1; i < points.Count; i++)
                    {
                        var segment = BuildSegment(points[i - 1].X, points[i - 1].Y, points[i].X, points[i].Y, path.SourceOrder, tolerance);
                        if (segment != null)
                            yield return segment;
                    }

                    if (points.Count == 0)
                    {
                        var segment = BuildSegmentFromBounds(subPath.X, subPath.Y, subPath.Width, subPath.Height, path.SourceOrder, tolerance);
                        if (segment != null)
                            yield return segment;
                    }
                }
            }
        }

        private static IEnumerable<LineSegment> BuildRectangleEdges(double x, double y, double width, double height, int sourceOrder)
        {
            yield return new LineSegment { Orientation = SegmentOrientation.Horizontal, Fixed = y, Start = x, End = x + width, SourceOrder = sourceOrder };
            yield return new LineSegment { Orientation = SegmentOrientation.Horizontal, Fixed = y + height, Start = x, End = x + width, SourceOrder = sourceOrder };
            yield return new LineSegment { Orientation = SegmentOrientation.Vertical, Fixed = x, Start = y, End = y + height, SourceOrder = sourceOrder };
            yield return new LineSegment { Orientation = SegmentOrientation.Vertical, Fixed = x + width, Start = y, End = y + height, SourceOrder = sourceOrder };
        }

        private static LineSegment BuildSegmentFromBounds(double x, double y, double width, double height, int sourceOrder, double tolerance)
        {
            if (width > tolerance && height <= tolerance)
                return new LineSegment { Orientation = SegmentOrientation.Horizontal, Fixed = y + height / 2.0, Start = x, End = x + width, SourceOrder = sourceOrder };
            if (height > tolerance && width <= tolerance)
                return new LineSegment { Orientation = SegmentOrientation.Vertical, Fixed = x + width / 2.0, Start = y, End = y + height, SourceOrder = sourceOrder };
            return null;
        }

        private static LineSegment BuildSegment(double x1, double y1, double x2, double y2, int sourceOrder, double tolerance)
        {
            double dx = Math.Abs(x2 - x1);
            double dy = Math.Abs(y2 - y1);
            if (dx <= tolerance && dy <= tolerance)
                return null;
            if (dy <= tolerance && dx > tolerance)
                return new LineSegment
                {
                    Orientation = SegmentOrientation.Horizontal,
                    Fixed = (y1 + y2) / 2.0,
                    Start = Math.Min(x1, x2),
                    End = Math.Max(x1, x2),
                    SourceOrder = sourceOrder
                };
            if (dx <= tolerance && dy > tolerance)
                return new LineSegment
                {
                    Orientation = SegmentOrientation.Vertical,
                    Fixed = (x1 + x2) / 2.0,
                    Start = Math.Min(y1, y2),
                    End = Math.Max(y1, y2),
                    SourceOrder = sourceOrder
                };
            return null;
        }

        private static IList<double> ClusterValues(IEnumerable<double> values, double tolerance)
        {
            var result = new List<double>();
            foreach (double value in (values ?? Enumerable.Empty<double>()).OrderBy(v => v))
            {
                int index = result.FindIndex(v => Math.Abs(v - value) <= tolerance);
                if (index < 0)
                    result.Add(value);
                else
                    result[index] = (result[index] + value) / 2.0;
            }
            return result;
        }

        private static void ApplyHeaderFill(PageModel page, IList<NativeTableModel> tables)
        {
            if (page == null || page.VectorPaths == null || tables == null)
                return;

            var fills = page.VectorPaths
                .Where(p => p != null && p.IsFilled && p.Width > 0 && p.Height > 0 && !string.IsNullOrWhiteSpace(p.FillColor))
                .ToList();
            if (fills.Count == 0)
                return;

            foreach (var cell in tables
                .SelectMany(t => t.Rows ?? new List<NativeTableRowModel>())
                .SelectMany(r => r.Cells ?? new List<NativeTableCellModel>()))
            {
                var fill = fills.FirstOrDefault(f =>
                {
                    double overlap = GetOverlapArea(cell.X, cell.Y, cell.Width, cell.Height, f.X, f.Y, f.Width, f.Height);
                    double area = Math.Max(1.0, cell.Width * cell.Height);
                    return overlap / area >= 0.50;
                });
                if (fill != null)
                    cell.FillColor = fill.FillColor;
            }
        }

        private static double GetOverlapArea(double ax, double ay, double aw, double ah, double bx, double by, double bw, double bh)
        {
            double left = Math.Max(ax, bx);
            double right = Math.Min(ax + Math.Max(0, aw), bx + Math.Max(0, bw));
            double bottom = Math.Max(ay, by);
            double top = Math.Min(ay + Math.Max(0, ah), by + Math.Max(0, bh));
            if (right <= left || top <= bottom)
                return 0;
            return (right - left) * (top - bottom);
        }

        private static double GetTolerance(PageModel page)
        {
            double width = page == null || page.Width <= 0 ? 612 : page.Width;
            double height = page == null || page.Height <= 0 ? 792 : page.Height;
            double basis = Math.Max(1, Math.Min(width, height));
            return Math.Max(1.5, Math.Min(6.0, basis * 0.004));
        }

        private enum SegmentOrientation
        {
            Horizontal,
            Vertical
        }

        private sealed class LineSegment
        {
            public SegmentOrientation Orientation { get; set; }
            public double Fixed { get; set; }
            public double Start { get; set; }
            public double End { get; set; }
            public int SourceOrder { get; set; }
            public double Length { get { return Math.Max(0, End - Start); } }

            public LineSegment CloneWithFixed(double fixedValue)
            {
                return new LineSegment
                {
                    Orientation = Orientation,
                    Fixed = fixedValue,
                    Start = Start,
                    End = End,
                    SourceOrder = SourceOrder
                };
            }
        }

        private sealed class LineComponent
        {
            public IList<LineSegment> Horizontal { get; set; } = new List<LineSegment>();
            public IList<LineSegment> Vertical { get; set; } = new List<LineSegment>();
        }

        private sealed class UnionFind
        {
            private readonly int[] _parent;

            public UnionFind(int count)
            {
                _parent = new int[Math.Max(0, count)];
                for (int i = 0; i < _parent.Length; i++)
                    _parent[i] = i;
            }

            public int Find(int index)
            {
                if (_parent[index] == index)
                    return index;
                _parent[index] = Find(_parent[index]);
                return _parent[index];
            }

            public void Union(int a, int b)
            {
                int rootA = Find(a);
                int rootB = Find(b);
                if (rootA != rootB)
                    _parent[rootB] = rootA;
            }
        }
    }

    public class NativeTableDetectionResult
    {
        public int DetectedTables { get; set; }
        public int AssignedRuns { get; set; }
    }
}
