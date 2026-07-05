using System;
using System.Collections.Generic;
using System.Linq;
using PdfToWordConverter.Models;
using UglyToad.PdfPig;

namespace PdfToWordConverter.Services
{
    public class PdfInspectionService
    {
        public PdfInspectionResult Inspect(string path)
        {
            var result = new PdfInspectionResult();
            if (string.IsNullOrWhiteSpace(path) || !System.IO.File.Exists(path))
            {
                result.SummaryForUser = "No readable PDF was provided.";
                return result;
            }

            try
            {
                using (var document = PdfDocument.Open(path))
                {
                    var pages = document.GetPages().ToList();
                    result.PageCount = pages.Count;
                    int pagesWithRealText = 0;
                    int pagesWithoutRealText = 0;
                    int pagesWithImages = 0;
                    bool hasTablesLikely = false;
                    bool isRightToLeftLikely = false;

                    foreach (var page in pages)
                    {
                        string text = page.Text ?? "";
                        string cleaned = CleanText(text);
                        bool hasText = ContainsStrongNativeText(cleaned);
                        bool hasOnlyNumbersOrHeaders = LooksLikeHeaderFooterOnly(cleaned);
                        bool pageHasImages = page.NumberOfImages > 0;
                        bool hasRealText = hasText && !hasOnlyNumbersOrHeaders;

                        if (hasRealText)
                        {
                            pagesWithRealText++;
                        }
                        else
                        {
                            pagesWithoutRealText++;
                        }

                        if (pageHasImages)
                            pagesWithImages++;

                        if (hasRealText && ContainsRtl(cleaned))
                            isRightToLeftLikely = true;

                        if (hasRealText && ContainsTableLikeStructure(cleaned))
                            hasTablesLikely = true;
                    }

                    bool hasNativeText = pagesWithRealText > 0;
                    bool hasImages = pagesWithImages > 0;
                    bool hasMixedTextAndImages = hasNativeText && hasImages;
                    bool mostPagesHaveNoRealText = pages.Count > 0 && pagesWithoutRealText > pages.Count / 2;
                    bool mostPagesContainImages = pages.Count > 0 && pagesWithImages > pages.Count / 2;
                    bool isLikelyScanned = !hasNativeText && mostPagesHaveNoRealText && mostPagesContainImages;

                    result.PagesWithRealText = pagesWithRealText;
                    result.HasNativeText = hasNativeText;
                    result.IsLikelyScanned = isLikelyScanned;
                    result.HasMixedTextAndImages = hasMixedTextAndImages;
                    result.HasImages = hasImages;
                    result.HasTablesLikely = hasTablesLikely;
                    result.IsRightToLeftLikely = isRightToLeftLikely;
                    result.SummaryForUser = BuildSummary(result);
                    return result;
                }
            }
            catch (Exception ex)
            {
                result.SummaryForUser = "PDF inspection could not complete: " + ex.Message;
                return result;
            }
        }

        private static string CleanText(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;
            return new string(text.Where(ch => !char.IsControl(ch)).ToArray());
        }

        private static bool ContainsStrongNativeText(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            string normalized = string.Concat(text.Where(ch => !char.IsWhiteSpace(ch) && ch != '\u0000'));
            int letters = normalized.Count(char.IsLetter);
            int lettersOrDigits = normalized.Count(char.IsLetterOrDigit);
            return letters >= 8 || lettersOrDigits >= 12;
        }

        private static bool LooksLikeHeaderFooterOnly(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return true;
            string cleaned = new string(text.Where(ch => !char.IsWhiteSpace(ch)).ToArray());
            if (cleaned.Length < 4) return true;
            return cleaned.All(ch => char.IsDigit(ch) || ch == '-' || ch == '/' || ch == '.' || ch == ':' || ch == '|' || ch == '(' || ch == ')');
        }

        private static bool ContainsRtl(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            return text.Any(ch => (ch >= '\u0600' && ch <= '\u06FF') || (ch >= '\u0750' && ch <= '\u077F'));
        }

        private static bool ContainsTableLikeStructure(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            return text.Contains("\t") || text.Contains("|") || text.Contains("\n") && text.Split('\n').Length > 4;
        }

        private static string BuildSummary(PdfInspectionResult result)
        {
            if (result == null) return "No PDF inspection available.";
            var parts = new List<string>();
            parts.Add(result.PageCount + " page(s)");
            parts.Add(result.PagesWithRealText + " page(s) with real text");
            parts.Add(result.IsLikelyScanned ? "likely scanned" : "likely searchable");
            if (result.HasImages) parts.Add("contains images");
            if (result.HasTablesLikely) parts.Add("may contain tables");
            if (result.IsRightToLeftLikely) parts.Add("RTL text detected");
            return string.Join(", ", parts);
        }
    }
}
