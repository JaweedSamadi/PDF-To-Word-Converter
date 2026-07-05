using System;
using System.Collections.Generic;
using PdfToWordConverter.Models;

namespace PdfToWordConverter.Services
{
    public class ConversionPlanResolver
    {
        public ResolvedConversionPlan Resolve(ConversionRequest request, PdfInspectionResult inspection)
        {
            var plan = new ResolvedConversionPlan();
            var mode = request != null ? request.ConversionMode : ConversionMode.AutoSmart;
            var language = NormalizeLanguage(request != null ? request.DocumentLanguage : null);
            var selectableTextHint = request != null && request.SourceHasSelectableTextHint;
            var hasNativeText = (inspection != null && inspection.HasNativeText) || selectableTextHint;
            var scanned = inspection != null && inspection.IsLikelyScanned && !selectableTextHint && !hasNativeText;
            bool isRightToLeft = DetermineIsRightToLeft(language, inspection);

            if (mode == ConversionMode.PreserveLayout)
            {
                plan.UseNativeText = hasNativeText;
                plan.UseOcr = false;
                plan.TesseractLanguage = "";
                plan.PaddleLanguage = "";
                plan.IsRightToLeft = isRightToLeft;
                plan.RtlLanguage = DetermineRtlLanguage(language, inspection);
                plan.ExportPath = plan.UseNativeText ? "NativePdfLayout" : "None";
                plan.Warnings.Add("Editable Word - No OCR keeps OCR disabled even for scanned PDFs.");
                plan.ExplanationForUser = "Editable Word - No OCR was selected, so no OCR path was used.";
                return plan;
            }

            if (mode == ConversionMode.OcrScannedPdf)
            {
                plan.UseNativeText = false;
                plan.UseOcr = true;
                plan.TesseractLanguage = ResolveTesseractLanguage(language, inspection);
                plan.PaddleLanguage = ResolvePaddleLanguage(language);
                plan.IsRightToLeft = isRightToLeft;
                plan.RtlLanguage = DetermineRtlLanguage(language, inspection);
                plan.ExportPath = "OCR";
                plan.Warnings.Add("OCR Scanned PDF selected. OCR will be used for the full workflow.");
                plan.ExplanationForUser = "OCR Scanned PDF was selected, so the resolver used OCR with the requested document language.";
                return plan;
            }

            if (mode == ConversionMode.AutoSmart)
            {
                if (hasNativeText && !scanned)
                {
                    plan.UseNativeText = true;
                    plan.UseOcr = false;
                    plan.TesseractLanguage = "";
                    plan.PaddleLanguage = "";
                    plan.IsRightToLeft = isRightToLeft;
                    plan.RtlLanguage = DetermineRtlLanguage(language, inspection);
                    plan.ExportPath = "NativePdfLayout";
                    plan.ExplanationForUser = "The PDF appears searchable, so native text extraction was selected.";
                    return plan;
                }

                plan.UseNativeText = false;
                plan.UseOcr = true;
                plan.TesseractLanguage = ResolveTesseractLanguage(language, inspection);
                plan.PaddleLanguage = ResolvePaddleLanguage(language);
                plan.IsRightToLeft = isRightToLeft;
                plan.RtlLanguage = DetermineRtlLanguage(language, inspection);
                plan.ExportPath = "OCR";
                plan.ExplanationForUser = "The PDF appears scanned, so OCR was selected.";
                return plan;
            }

            plan.UseNativeText = hasNativeText && !scanned;
            plan.UseOcr = !plan.UseNativeText;
            plan.TesseractLanguage = ResolveTesseractLanguage(language, inspection);
            plan.PaddleLanguage = ResolvePaddleLanguage(language);
            plan.IsRightToLeft = isRightToLeft;
            plan.RtlLanguage = DetermineRtlLanguage(language, inspection);
            plan.ExportPath = plan.UseNativeText ? "NativePdfLayout" : "OCR";
            plan.ExplanationForUser = "The resolver used the selected conversion mode and inspection signals to choose the conversion path.";
            return plan;
        }

        private static string NormalizeLanguage(string language)
        {
            if (string.IsNullOrWhiteSpace(language)) return OcrLanguageMapper.PersianDariPashtoEnglish;
            string normalized = OcrLanguageMapper.NormalizeDisplayLanguage(language);
            if (normalized == OcrLanguageMapper.Arabic || normalized == OcrLanguageMapper.ArabicEnglish)
                return OcrLanguageMapper.PersianDariPashtoEnglish;
            return normalized;
        }

        private static string ResolveTesseractLanguage(string language, PdfInspectionResult inspection)
        {
            if (language == OcrLanguageMapper.AutoDetect)
                return inspection != null && inspection.IsRightToLeftLikely ? "fas+pus+eng" : "eng";
            if (language == OcrLanguageMapper.English) return "eng";
            if (language == OcrLanguageMapper.PersianDari) return "fas+eng";
            if (language == OcrLanguageMapper.Pashto) return "pus+fas+eng";
            if (language == OcrLanguageMapper.PersianDariPashto) return "fas+pus";
            if (language == OcrLanguageMapper.PersianDariPashtoEnglish) return "fas+pus+eng";
            if (language == OcrLanguageMapper.Arabic) return "ara";
            if (language == OcrLanguageMapper.ArabicEnglish) return "ara+eng";
            return "fas+pus+eng";
        }

        private static string ResolvePaddleLanguage(string language)
        {
            if (language == OcrLanguageMapper.English) return "en";
            return "arabic";
        }

        private static bool DetermineIsRightToLeft(string language, PdfInspectionResult inspection)
        {
            if (language == OcrLanguageMapper.English) return false;
            if (language == OcrLanguageMapper.AutoDetect)
                return inspection != null && inspection.IsRightToLeftLikely;
            return true;
        }

        private static RtlLanguage DetermineRtlLanguage(string language, PdfInspectionResult inspection)
        {
            if (language == OcrLanguageMapper.English) return RtlLanguage.English;
            if (language == OcrLanguageMapper.AutoDetect)
                return inspection != null && inspection.IsRightToLeftLikely ? RtlLanguage.MixedRtl : RtlLanguage.English;
            if (language == OcrLanguageMapper.PersianDari) return RtlLanguage.PersianDari;
            if (language == OcrLanguageMapper.Pashto) return RtlLanguage.Pashto;
            if (language == OcrLanguageMapper.Arabic || language == OcrLanguageMapper.ArabicEnglish) return RtlLanguage.Arabic;
            return RtlLanguage.MixedRtl;
        }
    }
}
