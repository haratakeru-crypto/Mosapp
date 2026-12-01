using System;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Libraries;
using Microsoft.Office.Core;
using Microsoft.Office.Interop.PowerPoint;
using PptShape = Microsoft.Office.Interop.PowerPoint.Shape;
using PptShapes = Microsoft.Office.Interop.PowerPoint.Shapes;

namespace Libraries.Group1
{
    /// <summary>プロジェクト8（P8-1〜P8-5）。Phase B でタスク単位に Legacy 移植。</summary>
    public class PowerPointChecker1_8
    {
        private const string ExpectedSlideTitleP8_1 = "見せる！スライドの基本ルール";

        private static bool Miss(string reason)
        {
            PowerPointScoreExplanation.Note(reason);
            return false;
        }

        /// <summary>P8-1: 表スタイル「中間スタイル4-アクセント4」・行交互なし（旧9-2、対象スライド・スタイル名差分）。</summary>
        public bool CheckTask_1_8_01()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByTitlePlaceholderExact(pres, ExpectedSlideTitleP8_1);
                    if (slide == null)
                        return Miss("スライド「見せる！スライドの基本ルール」が見つかりません。");

                    PptShapes shapes = null;
                    try
                    {
                        shapes = slide.Shapes;
                        if (shapes == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                        bool foundTable = false;
                        bool foundCorrectStyle = false;
                        bool bandingOn = false;
                        string firstWrongStyleName = null;

                        for (int i = 1; i <= shapes.Count; i++)
                        {
                            PptShape sh = null;
                            try
                            {
                                sh = shapes[i];
                                if (sh.HasTable != MsoTriState.msoTrue) continue;
                                Table table = null;
                                try
                                {
                                    table = sh.Table;
                                    if (table == null) continue;
                                    foundTable = true;

                                    bool styleOk = false;
                                    TableStyle ts = null;
                                    try
                                    {
                                        ts = table.Style;
                                        string styleName = "";
                                        try { styleName = ts != null ? (ts.Name ?? "") : ""; } catch { }
                                        styleOk = IsP8_1TargetTableStyle(styleName);
                                        if (styleOk)
                                        {
                                            foundCorrectStyle = true;
                                        }
                                        else if (firstWrongStyleName == null)
                                        {
                                            firstWrongStyleName = (styleName ?? "").Trim();
                                        }
                                    }
                                    finally
                                    {
                                        if (ts != null) { try { Marshal.ReleaseComObject(ts); } catch { } }
                                    }

                                    bool horizBanding = false;
                                    try { horizBanding = table.HorizBanding; } catch { }
                                    if (horizBanding)
                                        bandingOn = true;

                                    // 正解スタイルかつ交互オフなら合格。
                                    if (styleOk && !horizBanding)
                                        return true;
                                }
                                finally
                                {
                                    if (table != null) { try { Marshal.ReleaseComObject(table); } catch { } }
                                }
                            }
                            finally
                            {
                                if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                            }
                        }

                        if (!foundTable)
                            return Miss("スライド「見せる！スライドの基本ルール」に表が見つかりません。");

                        if (!foundCorrectStyle)
                        {
                            if (IsP8_1NoStyleName(firstWrongStyleName))
                                PowerPointScoreExplanation.Note("表のスタイルが「中間スタイル4-アクセント4」になっていません。");
                            else
                                PowerPointScoreExplanation.Note("表のスタイルが「" + firstWrongStyleName + "」となっています。");
                        }
                        if (bandingOn)
                            PowerPointScoreExplanation.Note("行が1行おきに変更されています。");
                        return false;
                    }
                    finally
                    {
                        if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
                    }
                }
                finally
                {
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally
            {
                if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } }
            }
        }

        private static bool IsP8_1TargetTableStyle(string styleName)
        {
            if (string.IsNullOrWhiteSpace(styleName)) return false;
            string s = styleName
                .Replace("　", "")
                .Replace(" ", "")
                .Replace("-", "")
                .Replace("－", "")
                .Replace("４", "4")
                .ToLowerInvariant();
            bool isMedium4 = s.Contains("中間スタイル4") || s.Contains("mediumstyle4");
            bool isAccent4 = s.Contains("アクセント4") || s.Contains("accent4");
            return isMedium4 && isAccent4;
        }

        /// <summary>初期の「スタイルなし」相当。名前が空、またはスタイルなし表記。</summary>
        private static bool IsP8_1NoStyleName(string styleName)
        {
            if (string.IsNullOrWhiteSpace(styleName))
                return true;
            string s = styleName.Replace("　", "").Replace(" ", "").Trim();
            return s.Equals("スタイルなし", StringComparison.OrdinalIgnoreCase)
                || s.Equals("NoStyle", StringComparison.OrdinalIgnoreCase)
                || s.IndexOf("スタイルなし", StringComparison.OrdinalIgnoreCase) >= 0
                || s.IndexOf("No Style", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private const float P8_2TintTarget = 0.8f;
        private const float P8_2TintTolerance = 0.12f;

        /// <summary>P8-2: スライド1背景「濃い緑、テキスト2、白+基本色80%」（旧6-2、スライド番号・色指定差分）。</summary>
        public bool CheckTask_1_8_02()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 1);
                    if (slide == null) return Miss("スライド1が見つかりません。");
                    Microsoft.Office.Interop.PowerPoint.ShapeRange bg = null;
                    try
                    {
                        bg = slide.Background;
                        if (bg == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                        Microsoft.Office.Interop.PowerPoint.FillFormat fill = null;
                        try
                        {
                            fill = bg.Fill;
                            if (fill == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                            if (fill.Visible != MsoTriState.msoTrue)
                                return Miss("スライド1の背景が「濃い緑、テキスト2、白+基本色80%」になっていません。");

                            Microsoft.Office.Interop.PowerPoint.ColorFormat cf = null;
                            try
                            {
                                cf = fill.ForeColor;
                                if (cf == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                                bool themeOk = cf.ObjectThemeColor == MsoThemeColorIndex.msoThemeColorText2;
                                bool tintOk = false;
                                float adjustment = 0f;
                                bool hasAdjustment = TryGetThemeColorAdjustment(cf, out adjustment);
                                if (hasAdjustment)
                                    tintOk = Math.Abs(adjustment - P8_2TintTarget) <= P8_2TintTolerance;

                                if (themeOk && tintOk)
                                    return true;

                                return Miss("スライド1の背景が「濃い緑、テキスト2、白+基本色80%」になっていません。");
                            }
                            finally
                            {
                                if (cf != null) { try { Marshal.ReleaseComObject(cf); } catch { } }
                            }
                        }
                        finally
                        {
                            if (fill != null) { try { Marshal.ReleaseComObject(fill); } catch { } }
                        }
                    }
                    finally
                    {
                        if (bg != null) { try { Marshal.ReleaseComObject(bg); } catch { } }
                    }
                }
                finally
                {
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally
            {
                if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } }
            }
        }

        private static bool TryGetThemeColorAdjustment(Microsoft.Office.Interop.PowerPoint.ColorFormat cf, out float adjustment)
        {
            adjustment = 0f;
            if (cf == null) return false;
            try
            {
                adjustment = (float)cf.Brightness;
                return true;
            }
            catch { }

            try
            {
                dynamic dynamicCf = cf;
                adjustment = (float)dynamicCf.TintAndShade;
                return true;
            }
            catch
            {
                return false;
            }
        }

        private const float P8_3CmToPt = 72f / 2.54f;
        private const float P8_3ExpectedWidthCm = 25.4f;
        private const float P8_3ExpectedHeightCm = 14.288f;
        private const float P8_3DimensionTolerancePt = 1.5f;
        private const float P8_3AspectRatioTarget = 16f / 9f;
        private const float P8_3AspectRatioTolerance = 0.02f;

        /// <summary>P8-3: 「画面に合わせる16:9」（25.4×14.288cm）。VSTO 証跡優先＋COM（寸法+比率）フォールバック。</summary>
        public bool CheckTask_1_8_03()
        {
            if (PPLogReader.HasTask8_3SlideSize16x9Executed())
                return true;

            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                PageSetup pageSetup = null;
                try
                {
                    pageSetup = pres.PageSetup;
                    if (pageSetup == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                    if (IsPageSetupFitToScreen16x9(pageSetup))
                        return true;

                    return Miss("スライドのサイズが「画面に合わせる16：9」になっていません。");
                }
                catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                finally
                {
                    if (pageSetup != null) { try { Marshal.ReleaseComObject(pageSetup); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally
            {
                if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } }
            }
        }

        /// <summary>「画面に合わせる(16:9)」相当: 25.4×14.288cm かつ比率16:9（ワイド画面のみの初期状態と区別）。</summary>
        private static bool IsPageSetupFitToScreen16x9(PageSetup pageSetup)
        {
            if (pageSetup == null) return false;
            float w = (float)pageSetup.SlideWidth;
            float h = (float)pageSetup.SlideHeight;
            if (h <= 0f) return false;

            float expectedW = P8_3ExpectedWidthCm * P8_3CmToPt;
            float expectedH = P8_3ExpectedHeightCm * P8_3CmToPt;
            bool sizeOk = Math.Abs(w - expectedW) <= P8_3DimensionTolerancePt
                && Math.Abs(h - expectedH) <= P8_3DimensionTolerancePt;

            float ratio = w / h;
            bool ratioOk = Math.Abs(ratio - P8_3AspectRatioTarget) <= P8_3AspectRatioTolerance;

            return sizeOk && ratioOk;
        }

        private const float P8_4CmToPt = 72f / 2.54f;
        private const float P8_4ExpectedWidthCm = 27.54f;
        private const float P8_4ExpectedHeightCm = 17.46f;
        private const float P8_4DimensionTolerancePt = 1.0f;

        /// <summary>P8-4: スライド寸法 幅27.54cm×高さ17.46cm（旧9-7、寸法差分）。</summary>
        public bool CheckTask_1_8_04()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                PageSetup pageSetup = null;
                try
                {
                    pageSetup = pres.PageSetup;
                    if (pageSetup == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                    float w = (float)pageSetup.SlideWidth;
                    float h = (float)pageSetup.SlideHeight;
                    float expectedWidthPt = P8_4ExpectedWidthCm * P8_4CmToPt;
                    float expectedHeightPt = P8_4ExpectedHeightCm * P8_4CmToPt;
                    bool widthOk = Math.Abs(w - expectedWidthPt) < P8_4DimensionTolerancePt;
                    bool heightOk = Math.Abs(h - expectedHeightPt) < P8_4DimensionTolerancePt;
                    if (widthOk && heightOk)
                        return true;

                    float wCm = PtToCm(w);
                    float hCm = PtToCm(h);
                    return Miss(
                        "スライドの大きさが幅「" + FormatCm(wCm) + "」cm、高さ「" + FormatCm(hCm) + "」cmとなっています。");
                }
                catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                finally
                {
                    if (pageSetup != null) { try { Marshal.ReleaseComObject(pageSetup); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally
            {
                if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } }
            }
        }

        private static float PtToCm(float pt)
        {
            return pt * 2.54f / 72f;
        }

        private static string FormatCm(float cm)
        {
            return cm.ToString("0.##", CultureInfo.InvariantCulture);
        }

        /// <summary>P8-5: 表示グレースケール証跡＋スライド2イラスト「明るいグレースケール」（旧10-4、スライド・モード差分）。</summary>
        public bool CheckTask_1_8_05()
        {
            bool grayscaleOk = PPLogReader.HasTask8_5GrayscaleExecuted();
            bool illustrationOk = Slide2HasLightGrayscaleIllustration();
            if (grayscaleOk && illustrationOk)
                return true;

            if (!grayscaleOk)
                PowerPointScoreExplanation.Note("スライドがグレースケールで表示されていません。");
            if (!illustrationOk)
                PowerPointScoreExplanation.Note("スライド2のイラストが「明るいグレースケール」になっていません。");
            return false;
        }

        private static bool Slide2HasLightGrayscaleIllustration()
        {
            if (TrySlide2LightGrayscaleViaCom())
                return true;
            return TrySlide2LightGrayscaleViaOpenXml();
        }

        private static bool IsSlide2IllustrationShape(PptShape shape)
        {
            if (shape == null)
                return false;

            if (PowerPointCheckerCommon.IsPictureShape(shape))
                return true;

            try
            {
                int shapeType = (int)shape.Type;
                if (shapeType == 24) // msoGraphic（イラスト・アイコン）
                    return true;

                if (shapeType != (int)MsoShapeType.msoPlaceholder)
                    return false;

                PlaceholderFormat placeholder = null;
                try
                {
                    placeholder = shape.PlaceholderFormat;
                    if (placeholder != null
                        && placeholder.Type == PpPlaceholderType.ppPlaceholderPicture)
                    {
                        return true;
                    }
                }
                finally
                {
                    if (placeholder != null)
                    {
                        try { Marshal.ReleaseComObject(placeholder); } catch { }
                    }
                }

                string name = null;
                try { name = shape.Name ?? ""; } catch { name = ""; }
                return name.IndexOf("Picture", StringComparison.OrdinalIgnoreCase) >= 0
                    || name.IndexOf("Graphic", StringComparison.OrdinalIgnoreCase) >= 0
                    || name.IndexOf("イラスト", StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch
            {
                return false;
            }
        }

        private static bool TrySlide2LightGrayscaleViaCom()
        {
            Presentation pres = null;
            Slide slide = null;
            const int expectedLightMode = (int)MsoBlackWhiteMode.msoBlackWhiteLightGrayScale;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null)
                    return false;

                slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 2);
                if (slide == null)
                    return false;

                PptShapes shapes = null;
                try
                {
                    shapes = slide.Shapes;
                    if (shapes == null)
                        return false;

                    for (int i = 1; i <= shapes.Count; i++)
                    {
                        PptShape sh = null;
                        try
                        {
                            sh = shapes[i];
                            if (!IsSlide2IllustrationShape(sh))
                                continue;

                            if ((int)sh.BlackWhiteMode == expectedLightMode)
                                return true;
                        }
                        catch { }
                        finally
                        {
                            if (sh != null)
                            {
                                try { Marshal.ReleaseComObject(sh); } catch { }
                            }
                        }
                    }

                    return false;
                }
                finally
                {
                    if (shapes != null)
                    {
                        try { Marshal.ReleaseComObject(shapes); } catch { }
                    }
                }
            }
            catch
            {
                return false;
            }
            finally
            {
                if (slide != null)
                {
                    try { Marshal.ReleaseComObject(slide); } catch { }
                }
                if (pres != null)
                {
                    try { Marshal.ReleaseComObject(pres); } catch { }
                }
            }
        }

        private static readonly Regex Slide2LightBwModeRegex = new Regex(
            @"\bbwMode\s*=\s*""(?:ltGray|lightGray)""",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static bool TrySlide2LightGrayscaleViaOpenXml()
        {
            Presentation pres = null;
            string tempPath = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null)
                    return false;

                tempPath = Path.Combine(Path.GetTempPath(), "mos_8_5_check_" + Guid.NewGuid().ToString("N") + ".pptx");
                pres.SaveCopyAs(tempPath, PpSaveAsFileType.ppSaveAsOpenXMLPresentation, MsoTriState.msoFalse);
                if (!File.Exists(tempPath))
                    return false;

                using (var package = Package.Open(tempPath, FileMode.Open, FileAccess.Read))
                {
                    var slide2Part = package.GetParts()
                        .FirstOrDefault(p => p.Uri.OriginalString.EndsWith("/slides/slide2.xml", StringComparison.OrdinalIgnoreCase));
                    if (slide2Part == null)
                        return false;

                    string slideXml;
                    using (var reader = new StreamReader(slide2Part.GetStream()))
                    {
                        slideXml = reader.ReadToEnd();
                    }

                    if (string.IsNullOrEmpty(slideXml))
                        return false;

                    return Slide2LightBwModeRegex.IsMatch(slideXml);
                }
            }
            catch
            {
                return false;
            }
            finally
            {
                if (pres != null)
                {
                    try { Marshal.ReleaseComObject(pres); } catch { }
                }
                if (tempPath != null && File.Exists(tempPath))
                {
                    try { File.Delete(tempPath); } catch { }
                }
            }
        }
    }
}
