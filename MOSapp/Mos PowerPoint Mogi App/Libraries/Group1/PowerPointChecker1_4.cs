using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Core;
using Libraries;
using PptShape = Microsoft.Office.Interop.PowerPoint.Shape;
using PptShapes = Microsoft.Office.Interop.PowerPoint.Shapes;

namespace Libraries.Group1
{
    public class PowerPointChecker1_4
    {
        private const double PositionTolerance = 2.0;

        private static bool Miss(string reason)
        {
            PowerPointScoreExplanation.Note(reason);
            return false;
        }

        /// <summary>P4-1: スライド1の青い図形に「教育者必見」。</summary>
        public bool CheckTask_1_4_01()
        {
            const string expectedText = "教育者必見";
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                PptShape shape = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 1);
                    if (slide == null)
                        return Miss("スライド1が見つかりません。");
                    shape = PowerPointCheckerCommon.FindShapeWithText(slide, expectedText);
                    if (shape != null)
                        return true;

                    if (TryGetBlueShapeTextOnSlide(slide, out string actualText))
                    {
                        string display = NormalizeShapeTextForStudent(actualText);
                        if (!string.IsNullOrWhiteSpace(display) &&
                            display.IndexOf(expectedText, StringComparison.OrdinalIgnoreCase) < 0)
                        {
                            return Miss("青い図形の文字が「" + display + "」になっています。");
                        }
                    }

                    return Miss("スライド1の青い図形に「教育者必見」が入力されていません。");
                }
                finally
                {
                    if (shape != null) { try { Marshal.ReleaseComObject(shape); } catch { } }
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>詳細理由用に、PowerPoint の改行制御文字を整えて短くする。</summary>
        private static string NormalizeShapeTextForStudent(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
                return "";
            string text = raw
                .Replace("\r\n", " ")
                .Replace('\r', ' ')
                .Replace('\n', ' ')
                .Replace('\v', ' ')
                .Replace('\u000B', ' ')
                .Trim();
            while (text.IndexOf("  ", StringComparison.Ordinal) >= 0)
                text = text.Replace("  ", " ");
            const int maxLen = 40;
            if (text.Length > maxLen)
                text = text.Substring(0, maxLen) + "…";
            return text;
        }

        /// <summary>
        /// スライド1の青い図形（Accent1 塗り等）から文字を取得する。
        /// 爆発図形を優先し、なければ Accent1 塗りのテキスト図形を使う。
        /// </summary>
        private static bool TryGetBlueShapeTextOnSlide(Slide slide, out string actualText)
        {
            actualText = null;
            if (slide == null) return false;

            PptShapes shapes = null;
            PptShape best = null;
            int bestScore = -1;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null) return false;

                for (int i = 1; i <= shapes.Count; i++)
                {
                    PptShape sh = null;
                    try
                    {
                        sh = shapes[i];
                        if (sh == null || sh.HasTextFrame != MsoTriState.msoTrue)
                            continue;
                        if (IsTitleOrBodyPlaceholder(sh))
                            continue;

                        bool isBlue = IsLikelyBlueFilledShape(sh);
                        bool isExplosion = false;
                        try
                        {
                            string name = sh.Name ?? "";
                            // 教材の青い図形は「爆発: …」命名。AutoShapeType 名は Interop 版差があるため名称で判定。
                            if (name.IndexOf("爆発", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                name.IndexOf("Explosion", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                name.IndexOf("Seal", StringComparison.OrdinalIgnoreCase) >= 0)
                                isExplosion = true;
                        }
                        catch { }

                        // 青い塗り、または問題の爆発図形（スタイル塗りで Accent1 が読めない環境向け）
                        if (!isBlue && !isExplosion)
                            continue;

                        int score = 0;
                        if (isExplosion) score += 2;
                        if (isBlue) score += 1;
                        if (score > bestScore)
                        {
                            if (best != null && !ReferenceEquals(best, sh))
                            {
                                try { Marshal.ReleaseComObject(best); } catch { }
                            }
                            best = sh;
                            sh = null;
                            bestScore = score;
                        }
                    }
                    finally
                    {
                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                    }
                }

                if (best == null)
                    return false;

                try
                {
                    var tf = best.TextFrame;
                    if (tf == null) return false;
                    actualText = tf.TextRange?.Text ?? "";
                    return true;
                }
                catch
                {
                    return false;
                }
            }
            catch
            {
                return false;
            }
            finally
            {
                if (best != null) { try { Marshal.ReleaseComObject(best); } catch { } }
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static bool IsTitleOrBodyPlaceholder(PptShape sh)
        {
            if (sh == null || sh.Type != MsoShapeType.msoPlaceholder)
                return false;
            PlaceholderFormat pf = null;
            try
            {
                pf = sh.PlaceholderFormat;
                if (pf == null) return false;
                var pt = (PpPlaceholderType)pf.Type;
                return pt == PpPlaceholderType.ppPlaceholderTitle
                    || pt == PpPlaceholderType.ppPlaceholderCenterTitle
                    || pt == PpPlaceholderType.ppPlaceholderVerticalTitle
                    || pt == PpPlaceholderType.ppPlaceholderSubtitle
                    || pt == PpPlaceholderType.ppPlaceholderBody
                    || pt == PpPlaceholderType.ppPlaceholderVerticalBody;
            }
            catch { return false; }
            finally
            {
                if (pf != null) { try { Marshal.ReleaseComObject(pf); } catch { } }
            }
        }

        private static bool IsLikelyBlueFilledShape(PptShape sh)
        {
            if (sh == null) return false;
            Microsoft.Office.Interop.PowerPoint.FillFormat fill = null;
            try
            {
                fill = sh.Fill;
                if (fill == null || fill.Visible != MsoTriState.msoTrue)
                    return false;

                Microsoft.Office.Interop.PowerPoint.ColorFormat cf = null;
                try
                {
                    cf = fill.ForeColor;
                    if (cf == null) return false;
                    try
                    {
                        if (cf.ObjectThemeColor == MsoThemeColorIndex.msoThemeColorAccent1)
                            return true;
                    }
                    catch { }

                    try
                    {
                        if (cf.Type == MsoColorType.msoColorTypeRGB)
                        {
                            int rgb = (int)cf.RGB;
                            int r = rgb & 0xFF;
                            int g = (rgb >> 8) & 0xFF;
                            int b = (rgb >> 16) & 0xFF;
                            // 青系（アクセント1 相当）
                            if (b > r + 20 && b > g + 10 && b >= 120)
                                return true;
                        }
                    }
                    catch { }

                    return false;
                }
                finally
                {
                    if (cf != null) { try { Marshal.ReleaseComObject(cf); } catch { } }
                }
            }
            catch { return false; }
            finally
            {
                if (fill != null) { try { Marshal.ReleaseComObject(fill); } catch { } }
            }
        }

        /// <summary>P4-2: スライド4の「いつでも体験可能です!」の塗りつぶしを「青、アクセント1」。</summary>
        public bool CheckTask_1_4_02()
        {
            const string targetText = "いつでも体験可能です!";
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 4);
                    if (slide == null)
                        return Miss("スライド4が見つかりません。");

                    PptShape shDeep = null;
                    PptShape shShallow = null;
                    try
                    {
                        shDeep = PowerPointCheckerCommon.FindShapeWithTextDeep(slide, targetText);
                        shShallow = PowerPointCheckerCommon.FindShapeWithText(slide, targetText);
                        PptShape sh = shDeep ?? shShallow;
                        if (sh == null)
                            return Miss("スライド4に「いつでも体験可能です!」が見つかりません。");

                        if (PowerPointCheckerCommon.IsShapeSubstringFontThemeColor(
                                sh, pres, targetText, MsoThemeColorIndex.msoThemeColorAccent1))
                            return true;

                        return Miss("「いつでも体験可能です!」の文字の塗りつぶしが「青、アクセント1」になっていません。");
                    }
                    finally
                    {
                        if (shShallow != null && !ReferenceEquals(shShallow, shDeep))
                        {
                            try { Marshal.ReleaseComObject(shShallow); } catch { }
                        }
                        if (shDeep != null) { try { Marshal.ReleaseComObject(shDeep); } catch { } }
                    }
                }
                finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>P4-3: スライド1の子供の画像に光彩 18pt・緑アクセントカラー6。</summary>
        public bool CheckTask_1_4_03()
        {
            if (PPLogReader.HasTask4_3GlowExecuted())
                return true;

            Presentation pres = null;
            string tempPath = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 1);
                    if (slide == null)
                        return Miss("スライド1が見つかりません。");

                    bool sampled = TrySampleBestGlowOnSlide(
                        slide, out float radius, out bool radiusOk, out bool colorOk, out bool hasGlow);
                    if (sampled && radiusOk && colorOk)
                        return true;

                    tempPath = Path.Combine(Path.GetTempPath(), "mos_4_3_check_" + Guid.NewGuid().ToString("N") + ".pptx");
                    pres.SaveCopyAs(tempPath);
                    if (PptxGlowOpenXmlReader.ContainsGlow18ptAccent6OnSlide(tempPath, 1))
                        return true;

                    // COM で光彩を拾えたときだけ個別理由。両方NG／未設定は従来の固定文言。
                    if (hasGlow)
                    {
                        if (colorOk && !radiusOk)
                            return Miss("光彩のサイズが「" + FormatPt(radius) + "」ptになっています。");
                        if (radiusOk && !colorOk)
                            return Miss("光彩の色が「緑、アクセントカラー6」になっていません。");
                    }

                    return Miss("スライド1の子供の画像に光彩（18pt・緑、アクセント6）が設定されていません。");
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
                if (tempPath != null && File.Exists(tempPath))
                    try { File.Delete(tempPath); } catch { }
            }
        }

        private static string FormatPt(float pt)
        {
            if (Math.Abs(pt - Math.Round(pt)) < 0.05f)
                return ((int)Math.Round(pt)).ToString();
            if (Math.Abs(pt - Math.Round(pt, 1)) < 0.05f)
                return pt.ToString("0.#");
            return pt.ToString("0.##");
        }

        /// <summary>
        /// スライド上の画像から光彩をサンプリングする。
        /// 合格に近い候補（半径OK+色OK ＞ 片方OK ＞ 光彩あり）を優先する。
        /// </summary>
        private static bool TrySampleBestGlowOnSlide(
            Slide slide, out float radius, out bool radiusOk, out bool colorOk, out bool hasGlow)
        {
            radius = 0f;
            radiusOk = false;
            colorOk = false;
            hasGlow = false;
            if (slide == null) return false;

            PptShapes shapes = null;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null) return false;
                return TrySampleBestGlowInShapeCollection(
                    shapes, searchGroups: true, out radius, out radiusOk, out colorOk, out hasGlow);
            }
            catch { return false; }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static bool TrySampleBestGlowInShapeCollection(
            PptShapes shapes,
            bool searchGroups,
            out float radius,
            out bool radiusOk,
            out bool colorOk,
            out bool hasGlow)
        {
            radius = 0f;
            radiusOk = false;
            colorOk = false;
            hasGlow = false;
            if (shapes == null) return false;

            int bestScore = -1;
            float bestRadius = 0f;
            bool bestRadiusOk = false;
            bool bestColorOk = false;
            bool found = false;

            int count = shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                PptShape sh = null;
                try
                {
                    sh = shapes[i];
                    if (TrySampleGlowOnPictureShape(sh, out float r, out bool rOk, out bool cOk, out bool glowOn))
                    {
                        int score = (rOk ? 2 : 0) + (cOk ? 2 : 0) + (glowOn ? 1 : 0);
                        if (!found || score > bestScore)
                        {
                            found = true;
                            bestScore = score;
                            bestRadius = r;
                            bestRadiusOk = rOk;
                            bestColorOk = cOk;
                        }
                    }

                    if (searchGroups && sh != null && sh.Type == MsoShapeType.msoGroup)
                    {
                        Microsoft.Office.Interop.PowerPoint.GroupShapes group = null;
                        try
                        {
                            group = sh.GroupItems;
                            if (group != null &&
                                TrySampleBestGlowInGroupShapes(
                                    group, out float gr, out bool grOk, out bool gcOk, out bool gHas) &&
                                gHas)
                            {
                                int score = (grOk ? 2 : 0) + (gcOk ? 2 : 0) + 1;
                                if (!found || score > bestScore)
                                {
                                    found = true;
                                    bestScore = score;
                                    bestRadius = gr;
                                    bestRadiusOk = grOk;
                                    bestColorOk = gcOk;
                                }
                            }
                        }
                        finally
                        {
                            if (group != null) { try { Marshal.ReleaseComObject(group); } catch { } }
                        }
                    }
                }
                finally
                {
                    if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                }
            }

            if (!found)
                return false;

            radius = bestRadius;
            radiusOk = bestRadiusOk;
            colorOk = bestColorOk;
            hasGlow = true;
            return true;
        }

        private static bool TrySampleBestGlowInGroupShapes(
            Microsoft.Office.Interop.PowerPoint.GroupShapes group,
            out float radius,
            out bool radiusOk,
            out bool colorOk,
            out bool hasGlow)
        {
            radius = 0f;
            radiusOk = false;
            colorOk = false;
            hasGlow = false;
            if (group == null) return false;

            int bestScore = -1;
            float bestRadius = 0f;
            bool bestRadiusOk = false;
            bool bestColorOk = false;
            bool found = false;

            int count = group.Count;
            for (int i = 1; i <= count; i++)
            {
                PptShape sh = null;
                try
                {
                    sh = group[i];
                    if (TrySampleGlowOnPictureShape(sh, out float r, out bool rOk, out bool cOk, out bool glowOn))
                    {
                        int score = (rOk ? 2 : 0) + (cOk ? 2 : 0) + (glowOn ? 1 : 0);
                        if (!found || score > bestScore)
                        {
                            found = true;
                            bestScore = score;
                            bestRadius = r;
                            bestRadiusOk = rOk;
                            bestColorOk = cOk;
                        }
                    }

                    if (sh != null && sh.Type == MsoShapeType.msoGroup)
                    {
                        Microsoft.Office.Interop.PowerPoint.GroupShapes nested = null;
                        try
                        {
                            nested = sh.GroupItems;
                            if (nested != null &&
                                TrySampleBestGlowInGroupShapes(
                                    nested, out float nr, out bool nrOk, out bool ncOk, out bool nHas) &&
                                nHas)
                            {
                                int score = (nrOk ? 2 : 0) + (ncOk ? 2 : 0) + 1;
                                if (!found || score > bestScore)
                                {
                                    found = true;
                                    bestScore = score;
                                    bestRadius = nr;
                                    bestRadiusOk = nrOk;
                                    bestColorOk = ncOk;
                                }
                            }
                        }
                        finally
                        {
                            if (nested != null) { try { Marshal.ReleaseComObject(nested); } catch { } }
                        }
                    }
                }
                finally
                {
                    if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                }
            }

            if (!found)
                return false;

            radius = bestRadius;
            radiusOk = bestRadiusOk;
            colorOk = bestColorOk;
            hasGlow = true;
            return true;
        }

        /// <summary>画像に光彩があれば半径・色をサンプリングする（半径0は光彩なし扱い）。</summary>
        private static bool TrySampleGlowOnPictureShape(
            PptShape sh, out float radius, out bool radiusOk, out bool colorOk, out bool hasGlow)
        {
            radius = 0f;
            radiusOk = false;
            colorOk = false;
            hasGlow = false;
            if (sh == null || !IsPictureCandidate(sh))
                return false;

            dynamic glow = null;
            try
            {
                glow = sh.Glow;
                if (glow == null) return false;

                try { radius = (float)glow.Radius; } catch { radius = 0f; }
                if (radius <= 0f)
                    return false;

                hasGlow = true;
                radiusOk = IsGlowRadius18pt(radius);

                // Glow.Color は PowerPoint.ColorFormat へ QI できないことがある → dynamic。
                dynamic cf = null;
                try
                {
                    cf = glow.Color;
                    colorOk = IsGlowAccent6ColorDynamic(cf);
                }
                finally
                {
                    if (cf != null) { try { Marshal.ReleaseComObject(cf); } catch { } }
                }
                return true;
            }
            catch { return false; }
            finally
            {
                if (glow != null) { try { Marshal.ReleaseComObject(glow); } catch { } }
            }
        }

        private static bool IsPictureCandidate(PptShape sh)
        {
            if (sh == null) return false;
            if (PowerPointCheckerCommon.IsPictureShape(sh))
                return true;
            if (sh.Type != MsoShapeType.msoPlaceholder)
                return false;

            try
            {
                var pf = sh.PlaceholderFormat;
                if (pf != null)
                {
                    try
                    {
                        if (pf.ContainedType == MsoShapeType.msoPicture)
                            return true;
                    }
                    finally { try { Marshal.ReleaseComObject(pf); } catch { } }
                }
            }
            catch { }

            try
            {
                string name = sh.Name ?? "";
                name = name.ToLowerInvariant();
                return name.Contains("picture") || name.Contains("画像") || name.Contains("図");
            }
            catch { return false; }
        }

        // 正答実測（2026-11-19）: radiusPt=18, theme=10(Accent6), RGB(104,211,33)
        private const float GlowRadiusTargetPt = 18f;
        private const float GlowRadiusTolerancePt = 1.5f;
        private const float GlowRadiusMinPt = GlowRadiusTargetPt - GlowRadiusTolerancePt; // 16.5
        private const float GlowRadiusMaxPt = GlowRadiusTargetPt + GlowRadiusTolerancePt; // 19.5
        private const int GlowAccent6ThemeValue = (int)MsoThemeColorIndex.msoThemeColorAccent6; // 10
        private const int GlowAccent6RefR = 104;
        private const int GlowAccent6RefG = 211;
        private const int GlowAccent6RefB = 33;
        private const int GlowAccent6RgbTolerance = 28;

        private static bool IsGlowRadius18pt(float radius)
        {
            if (radius <= 0f) return false;
            // 正答実測 18pt ±1.5（旧 14..22 は広すぎて片方NGが潰れた）
            return radius >= GlowRadiusMinPt && radius <= GlowRadiusMaxPt;
        }

        /// <summary>Glow.Color は PowerPoint.ColorFormat にキャストできない場合があるため dynamic で判定。</summary>
        private static bool IsGlowAccent6ColorDynamic(dynamic cf)
        {
            if (cf == null) return false;
            try
            {
                object themeObj = cf.ObjectThemeColor;
                if (themeObj != null)
                {
                    int themeVal = Convert.ToInt32(themeObj);
                    if (themeVal == GlowAccent6ThemeValue)
                        return true;
                }
            }
            catch { }

            try
            {
                int rgb = (int)cf.RGB;
                int r = rgb & 0xFF;
                int g = (rgb >> 8) & 0xFF;
                int b = (rgb >> 16) & 0xFF;
                // 正答実測 RGB(104,211,33) 近傍のみ（広い緑箱は使わない）
                if (Math.Abs(r - GlowAccent6RefR) <= GlowAccent6RgbTolerance
                    && Math.Abs(g - GlowAccent6RefG) <= GlowAccent6RgbTolerance
                    && Math.Abs(b - GlowAccent6RefB) <= GlowAccent6RgbTolerance)
                    return true;
            }
            catch { }

            return false;
        }

        /// <summary>
        /// P4-4: スライド1の画像に「楕円 ぼかし」スタイル＋「テクスチャライザー」アート効果。
        /// SoftEdge は楕円/四角形ぼかしで同一のため、楕円は AutoShapeType（OpenXML prst=ellipse フォールバック）で判定。
        /// </summary>
        public bool CheckTask_1_4_04()
        {
            Presentation pres = null;
            string tempPath = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                bool softEdgeOk = false;
                bool ovalOk = false;
                bool pictureFound = false;
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 1);
                    if (slide == null)
                        return Miss("スライド1が見つかりません。");

                    PptShape picture = GetFirstPictureOnSlide(slide);
                    if (picture != null)
                    {
                        pictureFound = true;
                        try
                        {
                            try
                            {
                                if (picture.AutoShapeType == MsoAutoShapeType.msoShapeOval)
                                    ovalOk = true;
                            }
                            catch { }

                            dynamic dSh = picture;
                            try
                            {
                                dynamic se = dSh.SoftEdge;
                                if (se != null)
                                {
                                    // 実測: Type=0 のまま Radius≈8.858 が入る（楕円/四角形とも同じ）
                                    if ((float)se.Radius > 0)
                                        softEdgeOk = true;
                                    Marshal.ReleaseComObject(se);
                                }
                            }
                            catch { }
                        }
                        finally { Marshal.ReleaseComObject(picture); }
                    }
                }
                finally { if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { } }

                if (!pictureFound)
                    return Miss("スライド1に子供の画像が見つかりません。");

                bool effectOk = false;
                bool ovalFromXml = false;
                try
                {
                    tempPath = Path.Combine(Path.GetTempPath(), "mos_4_4_check_" + Guid.NewGuid().ToString("N") + ".pptx");
                    pres.SaveCopyAs(tempPath);
                    using (var package = Package.Open(tempPath, FileMode.Open, FileAccess.Read))
                    {
                        foreach (var part in package.GetParts())
                        {
                            string uri = part.Uri.OriginalString;
                            if (!uri.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;
                            string xml;
                            try
                            {
                                using (var reader = new StreamReader(part.GetStream()))
                                    xml = reader.ReadToEnd();
                            }
                            catch { continue; }

                            if (Regex.IsMatch(xml, @"artisticTexturizer|Texturizer", RegexOptions.IgnoreCase))
                                effectOk = true;

                            // スライド1の画像ジオメトリ（COM が取れない場合のフォールバック）
                            if (uri.IndexOf("/ppt/slides/slide1.xml", StringComparison.OrdinalIgnoreCase) >= 0
                                && Regex.IsMatch(xml, @"<a:prstGeom\b[^>]*\bprst=""ellipse""", RegexOptions.IgnoreCase))
                            {
                                ovalFromXml = true;
                            }
                        }
                    }
                }
                catch { }

                if (!ovalOk && ovalFromXml)
                    ovalOk = true;

                bool styleOk = softEdgeOk && ovalOk;
                if (styleOk && effectOk)
                    return true;

                if (!styleOk)
                    PowerPointScoreExplanation.Note("画像のスタイルが「楕円 ぼかし」になっていません。");
                if (!effectOk)
                    PowerPointScoreExplanation.Note("画像のアート効果が「テクスチャライザー」になっていません。");
                return false;
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally
            {
                if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { }
                if (tempPath != null && File.Exists(tempPath))
                    try { File.Delete(tempPath); } catch { }
            }
        }

        /// <summary>P4-5: スライド5の右の画像を左の画像の上端に合わせる（水平位置は不変）。</summary>
        public bool CheckTask_1_4_05()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 5);
                    if (slide == null)
                        return Miss("スライド5が見つかりません。");
                    if (!TryGetLeftAndRightPictures(slide, out PptShape leftPic, out PptShape rightPic))
                        return Miss("スライド5の左右の画像が見つかりません。");
                    try
                    {
                        float leftTop = (float)leftPic.Top;
                        float rightTop = (float)rightPic.Top;
                        if (Math.Abs(rightTop - leftTop) <= PositionTolerance)
                            return true;
                        return Miss("スライド5の右の画像の上端が左の画像に揃っていません。");
                    }
                    finally
                    {
                        if (leftPic != null) { try { Marshal.ReleaseComObject(leftPic); } catch { } }
                        if (rightPic != null) { try { Marshal.ReleaseComObject(rightPic); } catch { } }
                    }
                }
                finally { if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
        }

        private static bool TryGetLeftAndRightPictures(Slide slide, out PptShape leftPic, out PptShape rightPic)
        {
            leftPic = null;
            rightPic = null;
            if (slide == null) return false;

            var pictures = new List<PptShape>();
            PptShapes shapes = null;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null) return false;
                CollectPictureCandidates(shapes, pictures, searchGroups: true);
                if (pictures.Count < 2) return false;

                int leftIdx = 0;
                int rightIdx = 0;
                float minLeft = (float)pictures[0].Left;
                float maxLeft = minLeft;
                for (int i = 1; i < pictures.Count; i++)
                {
                    float left = (float)pictures[i].Left;
                    if (left < minLeft)
                    {
                        minLeft = left;
                        leftIdx = i;
                    }
                    if (left > maxLeft)
                    {
                        maxLeft = left;
                        rightIdx = i;
                    }
                }

                if (leftIdx == rightIdx || Math.Abs(maxLeft - minLeft) < 0.5f)
                    return false;

                leftPic = pictures[leftIdx];
                rightPic = pictures[rightIdx];
                for (int i = 0; i < pictures.Count; i++)
                {
                    if (i == leftIdx || i == rightIdx) continue;
                    try { Marshal.ReleaseComObject(pictures[i]); } catch { }
                }
                return true;
            }
            catch
            {
                foreach (var sh in pictures)
                {
                    if (sh == null || ReferenceEquals(sh, leftPic) || ReferenceEquals(sh, rightPic)) continue;
                    try { Marshal.ReleaseComObject(sh); } catch { }
                }
                if (leftPic != null) { try { Marshal.ReleaseComObject(leftPic); } catch { } leftPic = null; }
                if (rightPic != null) { try { Marshal.ReleaseComObject(rightPic); } catch { } rightPic = null; }
                return false;
            }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static void CollectPictureCandidates(PptShapes shapes, List<PptShape> list, bool searchGroups)
        {
            if (shapes == null || list == null) return;
            int count = shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                PptShape sh = null;
                try
                {
                    sh = shapes[i];
                    CollectPictureCandidatesFromShape(sh, list, searchGroups);
                    sh = null;
                }
                finally
                {
                    if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                }
            }
        }

        private static void CollectPictureCandidatesFromGroup(Microsoft.Office.Interop.PowerPoint.GroupShapes group, List<PptShape> list, bool searchGroups)
        {
            if (group == null || list == null) return;
            int count = group.Count;
            for (int i = 1; i <= count; i++)
            {
                PptShape sh = null;
                try
                {
                    sh = group[i];
                    CollectPictureCandidatesFromShape(sh, list, searchGroups);
                    sh = null;
                }
                finally
                {
                    if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                }
            }
        }

        private static void CollectPictureCandidatesFromShape(PptShape sh, List<PptShape> list, bool searchGroups)
        {
            if (sh == null || list == null) return;

            if (searchGroups && sh.Type == MsoShapeType.msoGroup)
            {
                Microsoft.Office.Interop.PowerPoint.GroupShapes group = null;
                try
                {
                    group = sh.GroupItems;
                    if (group != null)
                        CollectPictureCandidatesFromGroup(group, list, searchGroups);
                }
                finally
                {
                    if (group != null) { try { Marshal.ReleaseComObject(group); } catch { } }
                }
                return;
            }

            if (!IsPictureCandidate(sh))
                return;

            list.Add(sh);
        }

        private const float Task4_6CropEpsilon = 0.1f;

        /// <summary>
        /// P4-6: スライド5の右側画像の右端をスライド右端に揃えてトリミング。
        /// CropBottom は初期状態で入っているため見ない。余分切りは Left/Top のみ検出。
        /// </summary>
        public bool CheckTask_1_4_06()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                float slideWidth;
                PageSetup ps = null;
                try
                {
                    ps = pres.PageSetup;
                    if (ps == null)
                        return Miss(PowerPointScoreExplanation.UnavailableText);
                    slideWidth = (float)ps.SlideWidth;
                }
                finally { if (ps != null) try { Marshal.ReleaseComObject(ps); } catch { } }

                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 5);
                    if (slide == null)
                        return Miss("スライド5が見つかりません。");
                    PptShapes shapes = null;
                    try
                    {
                        shapes = slide.Shapes;
                        if (shapes == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);
                        PptShape rightmostPicture = null;
                        float maxLeft = float.MinValue;
                        int count = shapes.Count;
                        for (int i = 1; i <= count; i++)
                        {
                            PptShape sh = null;
                            try
                            {
                                sh = shapes[i];
                                if (!PowerPointCheckerCommon.IsPictureShape(sh)) continue;
                                float left = (float)sh.Left;
                                if (left > maxLeft)
                                {
                                    maxLeft = left;
                                    if (rightmostPicture != null) Marshal.ReleaseComObject(rightmostPicture);
                                    rightmostPicture = sh;
                                    sh = null;
                                }
                            }
                            finally { if (sh != null) Marshal.ReleaseComObject(sh); }
                        }
                        if (rightmostPicture == null)
                            return Miss("スライド5の右側の画像が見つかりません。");
                        try
                        {
                            float picRight = (float)rightmostPicture.Left + (float)rightmostPicture.Width;
                            bool alignedToSlideRight =
                                Math.Abs(picRight - slideWidth) <= PositionTolerance;

                            dynamic pf = rightmostPicture.PictureFormat;
                            float cr = (float)pf.CropRight;
                            float cl = (float)pf.CropLeft;
                            float ct = (float)pf.CropTop;
                            Marshal.ReleaseComObject(pf);

                            bool cropRightOk = cr > Task4_6CropEpsilon;
                            // Bottom は初期クロップがあるため検査しない
                            bool noExtraSideCrop =
                                cl <= Task4_6CropEpsilon
                                && ct <= Task4_6CropEpsilon;

                            if (cropRightOk && noExtraSideCrop && alignedToSlideRight)
                                return true;

                            if (!cropRightOk)
                                PowerPointScoreExplanation.Note("スライド5の右側の画像が右端でトリミングされていません。");
                            if (!alignedToSlideRight)
                                PowerPointScoreExplanation.Note("画像の右端がスライドの右端に揃っていません。");
                            if (!noExtraSideCrop)
                                PowerPointScoreExplanation.Note("右端以外に不必要なトリミングを加えています。");
                            return false;
                        }
                        finally { if (rightmostPicture != null) Marshal.ReleaseComObject(rightmostPicture); }
                    }
                    finally { if (shapes != null) Marshal.ReleaseComObject(shapes); }
                }
                finally { if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
        }

        private const float Task4_7FillBrightnessTarget = 0.6f;
        private const float Task4_7FillBrightnessTolerance = 0.09f;
        private const float Task4_7FillRgbLuminanceMin = 0.70f;
        private const float Task4_7FillRgbLuminanceMax = 0.82f;
        private const float Task4_7LineWeightTarget = 0.75f;
        private const float Task4_7LineWeightTolerance = 0.2f;

        /// <summary>P4-7: スライド2のテキストボックスに塗りつぶし（アクセント1・白+基本色60％）・枠線（濃い青）0.75pt。</summary>
        public bool CheckTask_1_4_07()
        {
            Presentation pres = null;
            string tempPath = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 2);
                    if (slide == null)
                        return Miss("スライド2が見つかりません。");

                    if (TryValidateTask4_7OnSlideCom(slide))
                        return true;

                    tempPath = Path.Combine(Path.GetTempPath(), "mos_4_7_check_" + Guid.NewGuid().ToString("N") + ".pptx");
                    pres.SaveCopyAs(tempPath);
                    if (PptxTask4_7StyleOpenXmlReader.TryValidateOnSlide(tempPath, 2))
                        return true;

                    // 塗り／枠線／太さを分けて詳細理由を出す（見つかったテキスト図形のうち最も条件に近いもの）
                    if (TryNoteTask4_7PartialFailures(slide))
                        return false;

                    return Miss("スライド2のテキストボックスに、塗りつぶし（青、アクセント1、白+基本色60％）と枠線（濃い青・0.75pt）が設定されていません。");
                }
                finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally
            {
                if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } }
                if (tempPath != null && File.Exists(tempPath))
                {
                    try { File.Delete(tempPath); } catch { }
                }
            }
        }

        /// <summary>
        /// P4-7 不合格時、条件に最も近いテキスト図形について塗り／枠色／太さの NG を個別 Note する。
        /// Note したら true（呼び出し側は固定文言を出さない）。
        /// </summary>
        private static bool TryNoteTask4_7PartialFailures(Slide slide)
        {
            if (slide == null) return false;
            PptShapes shapes = null;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null) return false;

                int bestScore = -1;
                bool bestFillOk = false;
                bool bestLineColorOk = false;
                bool bestWeightOk = false;
                bool bestLineVisible = false;
                bool foundCandidate = false;

                for (int i = 1; i <= shapes.Count; i++)
                {
                    PptShape sh = null;
                    try
                    {
                        sh = shapes[i];
                        if (sh == null || sh.HasTextFrame != MsoTriState.msoTrue)
                            continue;

                        string text = "";
                        try
                        {
                            var tf = sh.TextFrame;
                            if (tf != null) text = tf.TextRange?.Text ?? "";
                        }
                        catch { }
                        if (string.IsNullOrWhiteSpace(text))
                            continue;

                        Microsoft.Office.Interop.PowerPoint.FillFormat fill = null;
                        Microsoft.Office.Interop.PowerPoint.LineFormat line = null;
                        try
                        {
                            fill = sh.Fill;
                            line = sh.Line;
                            bool fillVisible = fill != null && fill.Visible == MsoTriState.msoTrue;
                            bool lineVisible = line != null && line.Visible == MsoTriState.msoTrue;
                            if (!fillVisible && !lineVisible)
                                continue;

                            bool fillOk = false;
                            bool lineColorOk = false;
                            bool weightOk = false;

                            if (fillVisible)
                            {
                                Microsoft.Office.Interop.PowerPoint.ColorFormat fillColor = null;
                                try
                                {
                                    fillColor = fill.ForeColor;
                                    fillOk = IsTask4_7FillColor(fillColor, out _);
                                }
                                finally
                                {
                                    if (fillColor != null) { try { Marshal.ReleaseComObject(fillColor); } catch { } }
                                }
                            }

                            if (lineVisible)
                            {
                                float weight = 0f;
                                try { weight = (float)line.Weight; } catch { }
                                weightOk = Math.Abs(weight - Task4_7LineWeightTarget) <= Task4_7LineWeightTolerance;

                                Microsoft.Office.Interop.PowerPoint.ColorFormat lineColor = null;
                                try
                                {
                                    lineColor = line.ForeColor;
                                    lineColorOk = IsTask4_7LineColor(lineColor, out _);
                                }
                                finally
                                {
                                    if (lineColor != null) { try { Marshal.ReleaseComObject(lineColor); } catch { } }
                                }
                            }

                            int score = (fillOk ? 1 : 0) + (lineColorOk ? 1 : 0) + (weightOk ? 1 : 0);
                            if (!foundCandidate || score > bestScore)
                            {
                                foundCandidate = true;
                                bestScore = score;
                                bestFillOk = fillOk;
                                bestLineColorOk = lineColorOk;
                                bestWeightOk = weightOk;
                                bestLineVisible = lineVisible;
                            }
                        }
                        finally
                        {
                            if (line != null) { try { Marshal.ReleaseComObject(line); } catch { } }
                            if (fill != null) { try { Marshal.ReleaseComObject(fill); } catch { } }
                        }
                    }
                    finally
                    {
                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                    }
                }

                if (!foundCandidate)
                    return false;

                if (bestFillOk && bestLineColorOk && bestWeightOk)
                    return false;

                if (!bestFillOk)
                    PowerPointScoreExplanation.Note("テキストボックスの塗りつぶしが「青、アクセント1、白+基本色60％」になっていません。");
                if (!bestLineColorOk)
                    PowerPointScoreExplanation.Note("テキストボックスの枠線の色が「濃い青」になっていません。");
                if (bestLineVisible && !bestWeightOk)
                    PowerPointScoreExplanation.Note("テキストボックスの枠線の太さが「0.75pt」になっていません。");
                return true;
            }
            catch { return false; }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static bool TryValidateTask4_7OnSlideCom(Slide slide)
        {
            if (slide == null) return false;
            PptShapes shapes = null;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null) return false;
                for (int i = 1; i <= shapes.Count; i++)
                {
                    PptShape sh = null;
                    try
                    {
                        sh = shapes[i];
                        if (TryValidateTask4_7OnTextShapeCom(sh))
                            return true;
                    }
                    finally
                    {
                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                    }
                }
                return false;
            }
            catch { return false; }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static bool TryValidateTask4_7OnTextShapeCom(PptShape sh)
        {
            if (sh == null || sh.HasTextFrame != MsoTriState.msoTrue)
                return false;

            string text = "";
            try
            {
                var tf = sh.TextFrame;
                if (tf != null) text = tf.TextRange?.Text ?? "";
            }
            catch { }
            if (string.IsNullOrWhiteSpace(text))
                return false;

            Microsoft.Office.Interop.PowerPoint.FillFormat fill = null;
            Microsoft.Office.Interop.PowerPoint.LineFormat line = null;
            try
            {
                fill = sh.Fill;
                if (fill == null || fill.Visible != MsoTriState.msoTrue)
                    return false;

                line = sh.Line;
                if (line == null || line.Visible != MsoTriState.msoTrue)
                    return false;

                float weight = 0f;
                try { weight = (float)line.Weight; } catch { }
                if (Math.Abs(weight - Task4_7LineWeightTarget) > Task4_7LineWeightTolerance)
                    return false;

                Microsoft.Office.Interop.PowerPoint.ColorFormat fillColor = null;
                Microsoft.Office.Interop.PowerPoint.ColorFormat lineColor = null;
                try
                {
                    fillColor = fill.ForeColor;
                    lineColor = line.ForeColor;
                    if (fillColor == null || lineColor == null)
                        return false;

                    return IsTask4_7FillColor(fillColor, out _)
                        && IsTask4_7LineColor(lineColor, out _);
                }
                finally
                {
                    if (lineColor != null) { try { Marshal.ReleaseComObject(lineColor); } catch { } }
                    if (fillColor != null) { try { Marshal.ReleaseComObject(fillColor); } catch { } }
                }
            }
            catch { return false; }
            finally
            {
                if (line != null) { try { Marshal.ReleaseComObject(line); } catch { } }
                if (fill != null) { try { Marshal.ReleaseComObject(fill); } catch { } }
            }
        }

        private static bool IsTask4_7FillColor(
            Microsoft.Office.Interop.PowerPoint.ColorFormat cf, out string failReason)
        {
            failReason = null;
            if (cf == null)
            {
                failReason = "null";
                return false;
            }

            try
            {
                if (cf.ObjectThemeColor != MsoThemeColorIndex.msoThemeColorAccent1)
                {
                    failReason = "theme is not Accent1";
                    return false;
                }
            }
            catch
            {
                failReason = "cannot read theme";
                return false;
            }

            if (TryGetThemeColorAdjustment(cf, out float adjustment))
            {
                if (Math.Abs(adjustment - Task4_7FillBrightnessTarget) <= Task4_7FillBrightnessTolerance)
                    return true;

                // COM が Brightness=0 のまま返す環境のみ: 60% 相当の淡い RGB で補完
                if (adjustment <= 0.15f && TryIsTask4_7FillRgb60Percent(cf))
                    return true;

                failReason = $"brightness={adjustment:F4} (expected ~{Task4_7FillBrightnessTarget} ±{Task4_7FillBrightnessTolerance})";
                return false;
            }

            if (TryIsTask4_7FillRgb60Percent(cf))
                return true;

            failReason = "no brightness and RGB not light accent blue";
            return false;
        }

        private static bool IsTask4_7LineColor(
            Microsoft.Office.Interop.PowerPoint.ColorFormat cf, out string failReason)
        {
            failReason = null;
            if (cf == null)
            {
                failReason = "null";
                return false;
            }

            if (TryIsTask4_7LineDarkBlueRgb(cf))
                return true;

            failReason = "not 濃い青 (#002060 付近)";
            return false;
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

        /// <summary>アクセント1・白+基本色60％相当の RGB（正答例 #B4C7E7 付近）。</summary>
        private static bool TryIsTask4_7FillRgb60Percent(Microsoft.Office.Interop.PowerPoint.ColorFormat cf)
        {
            if (!TryGetRgbComponents(cf, out int r, out int g, out int b))
                return false;

            double lum = GetRelativeLuminance(r, g, b);
            if (lum < Task4_7FillRgbLuminanceMin || lum > Task4_7FillRgbLuminanceMax)
                return false;
            return b >= 150 && g >= 130 && r >= 160 && r <= 200;
        }

        private static bool TryIsTask4_7LineDarkBlueRgb(Microsoft.Office.Interop.PowerPoint.ColorFormat cf)
        {
            if (!TryGetRgbComponents(cf, out int r, out int g, out int b))
                return false;
            return Task4_7LineColorRules.IsDarkBlueRgb(r, g, b);
        }

        private static bool TryGetRgbComponents(Microsoft.Office.Interop.PowerPoint.ColorFormat cf, out int r, out int g, out int b)
        {
            r = g = b = 0;
            if (cf == null) return false;
            try
            {
                int rgb = (int)cf.RGB;
                r = rgb & 0xFF;
                g = (rgb >> 8) & 0xFF;
                b = (rgb >> 16) & 0xFF;
                return true;
            }
            catch { return false; }
        }

        private static double GetRelativeLuminance(int r, int g, int b)
        {
            return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0;
        }

        private const float Task4_8CenterTolerance = 5.0f;

        /// <summary>
        /// P4-8: スライド3のコンテンツ領域テキストボックスを垂直方向中央に配置。
        /// 左右中央揃えまでしている場合は不可（初期位置は左寄り）。
        /// </summary>
        public bool CheckTask_1_4_08()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                PageSetup ps = null;
                Slide slide = null;
                var candidates = new List<PptShape>();
                try
                {
                    ps = pres.PageSetup;
                    float slideHeight = ps.SlideHeight;
                    float slideWidth = ps.SlideWidth;
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 3);
                    if (slide == null)
                        return Miss("スライド3が見つかりません。");
                    PptShapes shapes = null;
                    try
                    {
                        shapes = slide.Shapes;
                        if (shapes == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);
                        CollectTask4_8TextShapeCandidates(shapes, candidates, searchGroups: true);
                        if (candidates.Count == 0)
                            return Miss("スライド3のコンテンツ領域のテキストボックスが見つかりません。");

                        bool sawVerticalOnlyOk = false;
                        bool sawAlsoHorizontallyCentered = false;
                        foreach (PptShape candidate in candidates)
                        {
                            bool verticalOk = IsShapeVerticallyCenteredOnSlide(candidate, slideHeight);
                            if (!verticalOk)
                                continue;

                            if (IsShapeHorizontallyCenteredOnSlide(candidate, slideWidth))
                            {
                                sawAlsoHorizontallyCentered = true;
                                continue;
                            }

                            sawVerticalOnlyOk = true;
                            break;
                        }

                        if (sawVerticalOnlyOk)
                            return true;

                        if (sawAlsoHorizontallyCentered)
                        {
                            PowerPointScoreExplanation.Note("左右方向にも中央揃えされています。");
                            return false;
                        }

                        return Miss("スライド3のコンテンツ領域のテキストボックスが垂直方向の中央に配置されていません。");
                    }
                    finally { if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } } }
                }
                finally
                {
                    foreach (PptShape candidate in candidates)
                    {
                        if (candidate != null) { try { Marshal.ReleaseComObject(candidate); } catch { } }
                    }
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                    if (ps != null) { try { Marshal.ReleaseComObject(ps); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        private static void CollectTask4_8TextShapeCandidates(PptShapes shapes, List<PptShape> list, bool searchGroups)
        {
            if (shapes == null || list == null) return;
            int count = shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                PptShape sh = null;
                try
                {
                    sh = shapes[i];
                    CollectTask4_8TextShapeFromShape(sh, list, searchGroups);
                    sh = null;
                }
                finally
                {
                    if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                }
            }
        }

        private static void CollectTask4_8TextShapeFromGroup(Microsoft.Office.Interop.PowerPoint.GroupShapes group, List<PptShape> list, bool searchGroups)
        {
            if (group == null || list == null) return;
            int count = group.Count;
            for (int i = 1; i <= count; i++)
            {
                PptShape sh = null;
                try
                {
                    sh = group[i];
                    CollectTask4_8TextShapeFromShape(sh, list, searchGroups);
                    sh = null;
                }
                finally
                {
                    if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                }
            }
        }

        private static void CollectTask4_8TextShapeFromShape(PptShape sh, List<PptShape> list, bool searchGroups)
        {
            if (sh == null || list == null) return;

            if (searchGroups && sh.Type == MsoShapeType.msoGroup)
            {
                Microsoft.Office.Interop.PowerPoint.GroupShapes group = null;
                try
                {
                    group = sh.GroupItems;
                    if (group != null)
                        CollectTask4_8TextShapeFromGroup(group, list, searchGroups);
                }
                finally
                {
                    if (group != null) { try { Marshal.ReleaseComObject(group); } catch { } }
                }
                return;
            }

            if (sh.HasTextFrame != MsoTriState.msoTrue)
                return;

            string text = "";
            try
            {
                var tf = sh.TextFrame;
                if (tf != null) text = tf.TextRange?.Text ?? "";
            }
            catch { }

            if (!IsTask4_8TargetTextShape(sh, text))
                return;

            list.Add(sh);
        }

        private static bool IsTask4_8TargetTextShape(PptShape sh, string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return false;
            if (IsTask4_8ExcludedTextShape(sh, text))
                return false;
            return IsTask4_8BulletBodyText(text);
        }

        private static bool IsTask4_8BulletBodyText(string text)
        {
            return text.IndexOf('•') >= 0
                || text.IndexOf('・') >= 0
                || text.IndexOf('\r') >= 0
                || text.IndexOf('\n') >= 0;
        }

        private static bool IsTask4_8ExcludedTextShape(PptShape sh, string text)
        {
            string trimmed = text.Trim();
            if (trimmed.Equals("教育理念", StringComparison.Ordinal))
                return true;
            if (IsTask4_8TitlePlaceholder(sh))
                return true;
            return false;
        }

        private static bool IsTask4_8TitlePlaceholder(PptShape sh)
        {
            if (sh == null || sh.Type != MsoShapeType.msoPlaceholder)
                return false;

            PlaceholderFormat pf = null;
            try
            {
                pf = sh.PlaceholderFormat;
                if (pf == null) return false;
                var pt = (PpPlaceholderType)pf.Type;
                return pt == PpPlaceholderType.ppPlaceholderTitle
                    || pt == PpPlaceholderType.ppPlaceholderCenterTitle
                    || pt == PpPlaceholderType.ppPlaceholderVerticalTitle
                    || pt == PpPlaceholderType.ppPlaceholderSubtitle;
            }
            catch
            {
                return false;
            }
            finally
            {
                if (pf != null) { try { Marshal.ReleaseComObject(pf); } catch { } }
            }
        }

        private static bool IsShapeVerticallyCenteredOnSlide(PptShape sh, float slideHeight)
        {
            if (sh == null)
                return false;
            float shapeCenter = (float)sh.Top + ((float)sh.Height / 2.0f);
            float slideCenter = slideHeight / 2.0f;
            return Math.Abs(shapeCenter - slideCenter) <= Task4_8CenterTolerance;
        }

        private static bool IsShapeHorizontallyCenteredOnSlide(PptShape sh, float slideWidth)
        {
            if (sh == null)
                return false;
            float shapeCenter = (float)sh.Left + ((float)sh.Width / 2.0f);
            float slideCenter = slideWidth / 2.0f;
            return Math.Abs(shapeCenter - slideCenter) <= Task4_8CenterTolerance;
        }

        private static PptShape GetFirstPictureOnSlide(Slide slide)
        {
            if (slide == null) return null;
            PptShapes shapes = null;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null) return null;
                int count = shapes.Count;
                for (int i = 1; i <= count; i++)
                {
                    PptShape sh = null;
                    try
                    {
                        sh = shapes[i];
                        bool isPic = IsPictureCandidate(sh);
                        if (isPic)
                        {
                            PptShape result = sh;
                            sh = null;
                            return result;
                        }
                    }
                    finally { if (sh != null) Marshal.ReleaseComObject(sh); }
                }
                return null;
            }
            finally { if (shapes != null) Marshal.ReleaseComObject(shapes); }
        }
    }
}
