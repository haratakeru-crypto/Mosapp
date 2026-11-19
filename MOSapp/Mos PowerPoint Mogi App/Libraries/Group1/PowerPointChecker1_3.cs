using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Libraries;
using Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Core;
using PptShape = Microsoft.Office.Interop.PowerPoint.Shape;
using PptShapes = Microsoft.Office.Interop.PowerPoint.Shapes;
namespace Libraries.Group1
{
    public class PowerPointChecker1_3
    {
        private const int MsoSlideZoom = 36;
        private const int MsoSectionZoom = 37;
        private const float BelowTextTolerance = 5f;

        private static bool Miss(string reason)
        {
            PowerPointScoreExplanation.Note(reason);
            return false;
        }

        private static string FormatCm(float cm)
        {
            if (Math.Abs(cm - Math.Round(cm, 1)) < 0.05f)
                return cm.ToString("0.#");
            return cm.ToString("0.##");
        }

        /// <summary>P3-1: スライド7にSmartArt「タイムライン」で「コンテンツ」「デザイン」を入力。</summary>
        public bool CheckTask_1_3_01()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                PptShape saShape = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 7);
                    if (slide == null)
                        return Miss("スライド7が見つかりません。");
                    saShape = PowerPointCheckerCommon.FindSmartArtShape(slide);
                    if (saShape == null)
                        return Miss("スライド7にSmartArtが挿入されていません。");

                    SmartArt smartArt = null;
                    try
                    {
                        smartArt = saShape.SmartArt;
                        if (smartArt == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);

                        bool layoutOk = false;
                        string layoutName = "";
                        SmartArtLayout layout = null;
                        try
                        {
                            layout = smartArt.Layout;
                            if (layout == null)
                                return Miss(PowerPointScoreExplanation.UnavailableText);
                            string layoutId = layout.Id ?? "";
                            try { layoutName = layout.Name ?? ""; } catch { }
                            layoutOk = IsTimelineSmartArtLayout(layoutId, layoutName);
                        }
                        finally
                        {
                            if (layout != null) { try { Marshal.ReleaseComObject(layout); } catch { } }
                        }

                        string allText = CollectSmartArtText(smartArt);
                        bool hasContent = allText.IndexOf("コンテンツ", StringComparison.OrdinalIgnoreCase) >= 0;
                        bool hasDesign = allText.IndexOf("デザイン", StringComparison.OrdinalIgnoreCase) >= 0;
                        // プレースホルダー「[テキスト]」は Text が空のため、トップレベル Nodes.Count で項目数を見る
                        int topLevelNodeCount = CountSmartArtTopLevelNodes(smartArt);
                        bool nodeCountOk = topLevelNodeCount == 2;

                        if (layoutOk && hasContent && hasDesign && nodeCountOk)
                            return true;

                        if (!layoutOk)
                        {
                            if (!string.IsNullOrWhiteSpace(layoutName))
                                PowerPointScoreExplanation.Note($"SmartArtのレイアウトが「{layoutName}」になっています。");
                            else
                                PowerPointScoreExplanation.Note("SmartArtのレイアウトが「タイムライン」になっていません。");
                        }
                        if (!hasContent)
                            PowerPointScoreExplanation.Note("SmartArtに「コンテンツ」が入力されていません。");
                        if (!hasDesign)
                            PowerPointScoreExplanation.Note("SmartArtに「デザイン」が入力されていません。");
                        if (!nodeCountOk)
                        {
                            if (topLevelNodeCount > 2)
                                PowerPointScoreExplanation.Note($"SmartArtの項目が「{topLevelNodeCount}」個残っています。");
                            else
                                PowerPointScoreExplanation.Note("SmartArtの項目が「コンテンツ」「デザイン」の2つになっていません。");
                        }
                        return false;
                    }
                    finally
                    {
                        if (smartArt != null) { try { Marshal.ReleaseComObject(smartArt); } catch { } }
                    }
                }
                finally
                {
                    if (saShape != null) { try { Marshal.ReleaseComObject(saShape); } catch { } }
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>
        /// 「タイムライン」系 SmartArt レイアウトか。基本タイムラインは Id が hProcess11 で Timeline 文字列を含まない。
        /// </summary>
        private static bool IsTimelineSmartArtLayout(string layoutId, string layoutName)
        {
            if (!string.IsNullOrEmpty(layoutId))
            {
                if (layoutId.IndexOf("Timeline", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                if (layoutId.IndexOf("hProcess11", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            if (!string.IsNullOrEmpty(layoutName))
            {
                if (layoutName.IndexOf("タイムライン", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                if (layoutName.IndexOf("Timeline", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            return false;
        }

        private static string CollectSmartArtText(SmartArt smartArt)
        {
            var sb = new StringBuilder();
            SmartArtNodes nodes = null;
            try
            {
                nodes = smartArt.AllNodes;
                if (nodes == null) return "";
                int nCount = nodes.Count;
                for (int j = 1; j <= nCount; j++)
                {
                    SmartArtNode node = null;
                    try
                    {
                        node = nodes[j];
                        if (node == null) continue;
                        AppendSmartArtNodeText(node, sb);
                    }
                    finally
                    {
                        if (node != null) { try { Marshal.ReleaseComObject(node); } catch { } }
                    }
                }
            }
            finally
            {
                if (nodes != null) { try { Marshal.ReleaseComObject(nodes); } catch { } }
            }
            return sb.ToString();
        }

        /// <summary>トップレベル Nodes の個数。3行目（プレースホルダー含む）未削除の検出用。</summary>
        private static int CountSmartArtTopLevelNodes(SmartArt smartArt)
        {
            if (smartArt == null) return 0;
            SmartArtNodes nodes = null;
            try
            {
                nodes = smartArt.Nodes;
                if (nodes == null) return 0;
                return nodes.Count;
            }
            catch
            {
                return 0;
            }
            finally
            {
                if (nodes != null) { try { Marshal.ReleaseComObject(nodes); } catch { } }
            }
        }

        private static void AppendSmartArtNodeText(SmartArtNode node, StringBuilder sb)
        {
            try
            {
                var tf2 = node.TextFrame2;
                if (tf2 != null && tf2.TextRange != null)
                    sb.Append(tf2.TextRange.Text ?? "");
            }
            catch { }
        }

        /// <summary>P3-2: スライド7のSmartArtの色を「グラデーション循環-アクセント6」に変更。</summary>
        public bool CheckTask_1_3_02()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                dynamic app = null;
                try
                {
                    app = pres.Application;
                    if (app == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                }
                catch { return Miss(PowerPointScoreExplanation.UnavailableText); }

                Slide slide = null;
                PptShape saShape = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 7);
                    if (slide == null)
                        return Miss("スライド7が見つかりません。");
                    saShape = PowerPointCheckerCommon.FindSmartArtShape(slide);
                    if (saShape == null)
                        return Miss("スライド7にSmartArtが見つかりません。");
                    SmartArt smartArt = null;
                    try
                    {
                        smartArt = saShape.SmartArt;
                        if (smartArt == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);
                        SmartArtColor appliedColor = null;
                        try
                        {
                            appliedColor = smartArt.Color;
                            if (appliedColor == null)
                                return Miss(PowerPointScoreExplanation.UnavailableText);
                            string appliedId = appliedColor.Id ?? "";
                            string appliedName = appliedColor.Name ?? "";

                            if (IsP3_2GradientCycleAccent6(appliedId, appliedName))
                                return true;

                            for (int idx = 1; idx <= 20; idx++)
                            {
                                try
                                {
                                    var style = app.SmartArtColors[idx];
                                    if (style == null) continue;
                                    string styleId = style.Id ?? "";
                                    string styleName = style.Name ?? "";
                                    if (IsP3_2GradientCycleAccent6(styleId, styleName) && styleId == appliedId)
                                    {
                                        try { Marshal.ReleaseComObject(style); } catch { }
                                        return true;
                                    }
                                    try { Marshal.ReleaseComObject(style); } catch { }
                                }
                                catch { break; }
                            }

                            // 色スタイル名は公式UI名のため実値表示可（図形DisplayNameではない）
                            if (!string.IsNullOrWhiteSpace(appliedName))
                                return Miss($"SmartArtの色が「{appliedName}」になっています。");
                            return Miss("SmartArtの色が「グラデーション循環-アクセント6」になっていません。");
                        }
                        finally
                        {
                            if (appliedColor != null) { try { Marshal.ReleaseComObject(appliedColor); } catch { } }
                        }
                    }
                    finally
                    {
                        if (smartArt != null) { try { Marshal.ReleaseComObject(smartArt); } catch { } }
                    }
                }
                finally
                {
                    if (saShape != null) { try { Marshal.ReleaseComObject(saShape); } catch { } }
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>
        /// P3-2 正答色「グラデーション 循環 アクセント6」のみ許容。
        /// 「グラデーション アクセント6」「グラデーション 透過 アクセント6」は除外する。
        /// </summary>
        private static bool IsP3_2GradientCycleAccent6(string id, string name)
        {
            string combined = ((id ?? "") + " " + (name ?? "")).ToLowerInvariant();
            bool accent6 = combined.IndexOf("accent6", StringComparison.Ordinal) >= 0
                || combined.IndexOf("accent 6", StringComparison.Ordinal) >= 0
                || combined.IndexOf("アクセント6", StringComparison.OrdinalIgnoreCase) >= 0
                || combined.IndexOf("アクセント 6", StringComparison.OrdinalIgnoreCase) >= 0
                || combined.IndexOf("アクセント６", StringComparison.OrdinalIgnoreCase) >= 0;
            bool gradient = combined.IndexOf("gradient", StringComparison.Ordinal) >= 0
                || combined.IndexOf("グラデーション", StringComparison.OrdinalIgnoreCase) >= 0;
            bool cycle = combined.IndexOf("cycle", StringComparison.Ordinal) >= 0
                || combined.IndexOf("循環", StringComparison.OrdinalIgnoreCase) >= 0;
            bool transparent = combined.IndexOf("transparent", StringComparison.Ordinal) >= 0
                || combined.IndexOf("透過", StringComparison.OrdinalIgnoreCase) >= 0;
            return accent6 && gradient && cycle && !transparent;
        }

        /// <summary>P3-3: スライド6の箇条書きを「ターゲットリスト」のSmartArtに変更。</summary>
        public bool CheckTask_1_3_03()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                PptShape saShape = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 6);
                    if (slide == null)
                        return Miss("スライド6が見つかりません。");
                    saShape = PowerPointCheckerCommon.FindSmartArtShape(slide);
                    if (saShape == null)
                        return Miss("スライド6の箇条書きがSmartArt（ターゲットリスト）になっていません。");
                    SmartArt smartArt = null;
                    try
                    {
                        smartArt = saShape.SmartArt;
                        if (smartArt == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);
                        SmartArtLayout layout = null;
                        try
                        {
                            layout = smartArt.Layout;
                            if (layout == null)
                                return Miss(PowerPointScoreExplanation.UnavailableText);
                            string layoutId = layout.Id ?? "";
                            string layoutName = "";
                            try { layoutName = layout.Name ?? ""; } catch { }
                            if (IsTargetListSmartArtLayout(layoutId, layoutName))
                                return true;
                            if (!string.IsNullOrWhiteSpace(layoutName))
                                return Miss($"SmartArtのレイアウトが「{layoutName}」になっています。");
                            return Miss("SmartArtのレイアウトが「ターゲットリスト」になっていません。");
                        }
                        finally
                        {
                            if (layout != null) { try { Marshal.ReleaseComObject(layout); } catch { } }
                        }
                    }
                    finally
                    {
                        if (smartArt != null) { try { Marshal.ReleaseComObject(smartArt); } catch { } }
                    }
                }
                finally
                {
                    if (saShape != null) { try { Marshal.ReleaseComObject(saShape); } catch { } }
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>
        /// 「ターゲットリスト」系 SmartArt レイアウトか。Id は target3 で TargetList 文字列を含まない。
        /// </summary>
        private static bool IsTargetListSmartArtLayout(string layoutId, string layoutName)
        {
            if (!string.IsNullOrEmpty(layoutId))
            {
                if (layoutId.IndexOf("TargetList", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                if (layoutId.IndexOf("/target3", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            if (!string.IsNullOrEmpty(layoutName))
            {
                if (layoutName.IndexOf("ターゲットリスト", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                if (layoutName.IndexOf("Target List", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            return false;
        }

        /// <summary>
        /// P3-4: スライド1に3Dモデル「虫眼鏡」を挿入し、幅2.5cmに変更して中央の楕円内に配置。
        /// 正確な位置は問わないが、モデル中心が楕円（外接矩形に内接する楕円）内にあること。
        /// </summary>
        public bool CheckTask_1_3_04()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                PptShape modelShape = null;
                PptShape ovalShape = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 1);
                    if (slide == null)
                        return Miss("スライド1が見つかりません。");

                    modelShape = PowerPointCheckerCommon.Find3DModelShapeByName(slide, "虫眼鏡");
                    if (modelShape == null)
                        modelShape = PowerPointCheckerCommon.Find3DModelShapeByName(slide, "Magnifying");
                    if (modelShape == null)
                        modelShape = PowerPointCheckerCommon.Find3DModelShape(slide);
                    if (modelShape == null)
                        return Miss("スライド1に3Dモデル（虫眼鏡）が挿入されていません。");

                    ovalShape = FindCentralOvalShape(pres, slide);
                    if (ovalShape == null)
                        return Miss("スライド1の楕円の図形が見つかりません。");

                    float widthCm = (float)modelShape.Width * 2.54f / 72f;
                    bool widthOk = Math.Abs(widthCm - 2.5f) <= 0.1f;
                    bool placedInOval = IsShapeCenterInsideEllipse(modelShape, ovalShape);

                    if (widthOk && placedInOval)
                        return true;

                    if (!widthOk)
                        PowerPointScoreExplanation.Note($"3Dモデルの幅が「{FormatCm(widthCm)}」cmになっています。");
                    if (!placedInOval)
                        PowerPointScoreExplanation.Note("3Dモデルが中央の楕円の中に配置されていません。");
                    return false;
                }
                finally
                {
                    if (ovalShape != null) { try { Marshal.ReleaseComObject(ovalShape); } catch { } }
                    if (modelShape != null) { try { Marshal.ReleaseComObject(modelShape); } catch { } }
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>スライド中央に最も近い楕円（Oval）を返す。呼び出し元で Release。</summary>
        private static PptShape FindCentralOvalShape(Presentation pres, Slide slide)
        {
            if (slide == null) return null;
            float slideWidth = 720f;
            float slideHeight = 540f;
            try
            {
                if (pres != null && pres.PageSetup != null)
                {
                    slideWidth = (float)pres.PageSetup.SlideWidth;
                    slideHeight = (float)pres.PageSetup.SlideHeight;
                }
            }
            catch { }
            float slideCx = slideWidth * 0.5f;
            float slideCy = slideHeight * 0.5f;

            PptShapes shapes = null;
            PptShape best = null;
            float bestDist = float.MaxValue;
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
                        if (!IsOvalAutoShape(sh)) continue;
                        float cx = (float)sh.Left + (float)sh.Width * 0.5f;
                        float cy = (float)sh.Top + (float)sh.Height * 0.5f;
                        float dx = cx - slideCx;
                        float dy = cy - slideCy;
                        float dist = dx * dx + dy * dy;
                        if (dist < bestDist)
                        {
                            bestDist = dist;
                            if (best != null) { try { Marshal.ReleaseComObject(best); } catch { } }
                            best = sh;
                            sh = null;
                        }
                    }
                    finally
                    {
                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                    }
                }
                return best;
            }
            catch
            {
                if (best != null) { try { Marshal.ReleaseComObject(best); } catch { } }
                return null;
            }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static bool IsOvalAutoShape(PptShape sh)
        {
            if (sh == null) return false;
            try
            {
                if (sh.Type != MsoShapeType.msoAutoShape) return false;
                const int msoShapeOval = 9;
                return (int)sh.AutoShapeType == msoShapeOval;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>inner の中心が outer の外接矩形に内接する楕円の内側（わずかに外側も許容）か。</summary>
        private static bool IsShapeCenterInsideEllipse(PptShape inner, PptShape outer)
        {
            if (inner == null || outer == null) return false;
            try
            {
                float ox = (float)outer.Left;
                float oy = (float)outer.Top;
                float ow = (float)outer.Width;
                float oh = (float)outer.Height;
                if (ow <= 1f || oh <= 1f) return false;

                float rx = ow * 0.5f;
                float ry = oh * 0.5f;
                float ocx = ox + rx;
                float ocy = oy + ry;

                float icx = (float)inner.Left + (float)inner.Width * 0.5f;
                float icy = (float)inner.Top + (float)inner.Height * 0.5f;

                float nx = (icx - ocx) / rx;
                float ny = (icy - ocy) / ry;
                // 正確な位置は問わないため、わずかなはみ出しを許容
                return (nx * nx + ny * ny) <= 1.05f;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>P3-5: スライド10の3Dモデルのビューを上前面にし、高さ6.5cmに変更。</summary>
        public bool CheckTask_1_3_05()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                PptShape modelShape = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 10);
                    if (slide == null)
                        return Miss("スライド10が見つかりません。");
                    modelShape = PowerPointCheckerCommon.Find3DModelShape(slide);
                    if (modelShape == null)
                        return Miss("スライド10に3Dモデルが見つかりません。");

                    Ppt3DModelRotationProbe.TrySampleModel3DRotation(modelShape, out var rotSample);
                    bool viewOk = Ppt3DModelRotationRules.IsP3_5TopFrontViewPass(rotSample);
                    float heightCm = (float)modelShape.Height * 2.54f / 72f;
                    bool heightOk = Math.Abs(heightCm - 6.5f) <= 0.15f;

                    if (viewOk && heightOk)
                        return true;

                    if (!viewOk)
                        PowerPointScoreExplanation.Note("3Dモデルのビューが「上前面」になっていません。");
                    if (!heightOk)
                        PowerPointScoreExplanation.Note($"3Dモデルの高さが「{FormatCm(heightCm)}」cmになっています。");
                    return false;
                }
                finally
                {
                    if (modelShape != null) { try { Marshal.ReleaseComObject(modelShape); } catch { } }
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>P3-6: 「機能の概要」スライドに3件のスライドズームを挿入。</summary>
        public bool CheckTask_1_3_06()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByTitlePlaceholderExact(pres, "機能の概要");
                    if (slide == null)
                        return Miss("「機能の概要」のスライドが見つかりません。");

                    int slideNumber = slide.SlideIndex;
                    var requiredTitles = new[]
                    {
                        "画面録画で説明",
                        "ズーム機能で訴求力アップ",
                        "デザインアイデアで魅力的に！"
                    };

                    string placeFail;
                    bool placementOk = TryValidateZoomPlacementOnSlide(
                        pres, slide, MsoSlideZoom, requiredTitles.Length,
                        titlePlaceholderOnlyForTextBaseline: true,
                        out placeFail, out _);
                    if (!placementOk)
                    {
                        if (!string.IsNullOrEmpty(placeFail) && placeFail.IndexOf("overlap", StringComparison.OrdinalIgnoreCase) >= 0)
                            PowerPointScoreExplanation.Note("「機能の概要」のスライドズームの配置が正しくありません。");
                        else
                            PowerPointScoreExplanation.Note("「機能の概要」にスライドズームが3件挿入されていません。");
                    }

                    // 配置 NG でもリンク先は続けて検査し、詳細理由を同時に出す（P1-8 と同様）
                    List<string> actualLinkTitles;
                    bool linksOk = ValidateSlideZoomOpenXml(
                        pres, slideNumber, requiredTitles, out _, out actualLinkTitles);
                    if (!linksOk)
                        NoteSlideZoomLinkFail(actualLinkTitles);

                    return placementOk && linksOk;
                }
                finally
                {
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

        private static void NoteSlideZoomLinkFail(IList<string> actualLinkTitles)
        {
            if (actualLinkTitles != null && actualLinkTitles.Count > 0)
            {
                var parts = new List<string>();
                foreach (string t in actualLinkTitles)
                {
                    string display = NormalizeShapeTextForStudent(t);
                    if (!string.IsNullOrWhiteSpace(display))
                        parts.Add("「" + display + "」");
                }
                if (parts.Count > 0)
                {
                    PowerPointScoreExplanation.Note(
                        "スライドズームのリンク先が" + string.Join("、", parts) + "になっています。");
                    return;
                }
            }

            PowerPointScoreExplanation.Note("スライドズームのリンク先が正しくありません。");
        }

        /// <summary>P3-7: スライド2にセクションズームを2件挿入。</summary>
        public bool CheckTask_1_3_07()
        {
            Presentation pres = null;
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

                    const string expectedSection1 = "1.機能の概要";
                    const string expectedSection2 = "2.伝わるスライドの要素";

                    List<string> actualSectionNames;
                    if (ValidateSectionZoomPlacedUnderLabels(
                        pres, 2,
                        expectedSection1, expectedSection1,
                        expectedSection2, expectedSection2,
                        out _, out actualSectionNames))
                    {
                        return true;
                    }

                    if (actualSectionNames == null || actualSectionNames.Count == 0)
                    {
                        return Miss("スライド2にセクションズームが2件挿入されていません。");
                    }

                    if (!SectionNamesMatchExpectedPair(actualSectionNames, expectedSection1, expectedSection2))
                    {
                        NoteSectionZoomLinkFail(actualSectionNames);
                        return false;
                    }

                    return Miss("スライド2にセクションズーム（機能の概要／伝わるスライドの要素）が正しく配置されていません。");
                }
                finally
                {
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        private static bool SectionNamesMatchExpectedPair(
            IList<string> actualSectionNames,
            string expectedSection1,
            string expectedSection2)
        {
            if (actualSectionNames == null || actualSectionNames.Count != 2)
                return false;

            string a0 = NormalizeShapeTextForStudent(actualSectionNames[0]);
            string a1 = NormalizeShapeTextForStudent(actualSectionNames[1]);
            string e0 = NormalizeShapeTextForStudent(expectedSection1);
            string e1 = NormalizeShapeTextForStudent(expectedSection2);
            if (string.IsNullOrEmpty(a0) || string.IsNullOrEmpty(a1))
                return false;

            bool direct =
                string.Equals(a0, e0, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(a1, e1, StringComparison.OrdinalIgnoreCase);
            bool swapped =
                string.Equals(a0, e1, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(a1, e0, StringComparison.OrdinalIgnoreCase);
            return direct || swapped;
        }

        private static void NoteSectionZoomLinkFail(IList<string> actualSectionNames)
        {
            if (actualSectionNames != null && actualSectionNames.Count > 0)
            {
                var parts = new List<string>();
                foreach (string t in actualSectionNames)
                {
                    string display = NormalizeShapeTextForStudent(t);
                    if (!string.IsNullOrWhiteSpace(display))
                        parts.Add("「" + display + "」");
                }
                if (parts.Count > 0)
                {
                    PowerPointScoreExplanation.Note(
                        "セクションズームのリンク先が" + string.Join("、", parts) + "になっています。");
                    return;
                }
            }

            PowerPointScoreExplanation.Note("セクションズームのリンク先が正しくありません。");
        }

        private static bool TryValidateZoomPlacementOnSlide(
            Presentation pres,
            Slide slide,
            int zoomShapeType,
            int requiredCount,
            bool titlePlaceholderOnlyForTextBaseline,
            out string failReason,
            out List<Tuple<PptShape, float, float, float, float>> zoomsBelowText)
        {
            failReason = null;
            zoomsBelowText = null;
            PptShapes shapes = null;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null)
                {
                    failReason = "Shapes is null";
                    return false;
                }

                float slideHeight = 0f;
                try
                {
                    var pageSetup = pres.PageSetup;
                    if (pageSetup != null) slideHeight = (float)pageSetup.SlideHeight;
                }
                catch { }
                if (slideHeight <= 0) slideHeight = 540f;

                double textBottom = 0;
                var candidateZooms = new List<Tuple<PptShape, float, float, float, float>>();
                int count = shapes.Count;
                for (int i = 1; i <= count; i++)
                {
                    PptShape sh = null;
                    try
                    {
                        sh = shapes[i];
                        float left = (float)sh.Left;
                        float top = (float)sh.Top;
                        float width = (float)sh.Width;
                        float height = (float)sh.Height;
                        int st = (int)sh.Type;

                        if (st != zoomShapeType && sh.HasTextFrame == MsoTriState.msoTrue)
                        {
                            try
                            {
                                var tf = sh.TextFrame;
                                if (tf.HasText == MsoTriState.msoTrue && tf.TextRange != null && !string.IsNullOrWhiteSpace(tf.TextRange.Text))
                                {
                                    bool isSecondaryArea = top >= slideHeight * 0.9f;
                                    bool isValidTextContainer = st == 14 || st == 17 || st == 1;
                                    if (!isSecondaryArea && isValidTextContainer)
                                    {
                                        bool isFooter = false;
                                        bool isBodyPlaceholder = false;
                                        if (st == (int)MsoShapeType.msoPlaceholder)
                                        {
                                            try
                                            {
                                                var pf = sh.PlaceholderFormat;
                                                if (pf != null)
                                                {
                                                    PpPlaceholderType ppt = (PpPlaceholderType)pf.Type;
                                                    if (ppt == PpPlaceholderType.ppPlaceholderFooter
                                                        || ppt == PpPlaceholderType.ppPlaceholderDate
                                                        || ppt == PpPlaceholderType.ppPlaceholderSlideNumber)
                                                        isFooter = true;
                                                    if (titlePlaceholderOnlyForTextBaseline
                                                        && !IsTitleLikePlaceholder(ppt))
                                                        isBodyPlaceholder = true;
                                                    try { Marshal.ReleaseComObject(pf); } catch { }
                                                }
                                            }
                                            catch { }
                                        }
                                        if (!isFooter && !isBodyPlaceholder)
                                        {
                                            double bottom = top + height;
                                            if (bottom > textBottom)
                                                textBottom = bottom;
                                        }
                                    }
                                }
                            }
                            catch { }
                        }

                        bool isZoomCandidate = st == zoomShapeType;
                        if (!isZoomCandidate)
                        {
                            try
                            {
                                string name = sh.Name ?? "";
                                string alt = sh.AlternativeText ?? "";
                                if (name.IndexOf("Zoom", StringComparison.OrdinalIgnoreCase) >= 0
                                    || name.IndexOf("ズーム", StringComparison.OrdinalIgnoreCase) >= 0
                                    || alt.IndexOf("Zoom", StringComparison.OrdinalIgnoreCase) >= 0
                                    || alt.IndexOf("ズーム", StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    isZoomCandidate = true;
                                }
                            }
                            catch { }
                        }

                        if (isZoomCandidate)
                        {
                            candidateZooms.Add(Tuple.Create(sh, left, top, width, height));
                            sh = null;
                        }
                    }
                    finally
                    {
                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                    }
                }

                float belowTolerance = titlePlaceholderOnlyForTextBaseline ? 0f : BelowTextTolerance;
                float minTopForZoom = (float)textBottom + belowTolerance;
                zoomsBelowText = new List<Tuple<PptShape, float, float, float, float>>();
                foreach (var t in candidateZooms)
                {
                    if (t.Item3 >= minTopForZoom)
                        zoomsBelowText.Add(t);
                    else
                    {
                        try { Marshal.ReleaseComObject(t.Item1); } catch { }
                    }
                }

                if (zoomsBelowText.Count != requiredCount)
                {
                    failReason = $"zoom count below title baseline expected={requiredCount} candidates={candidateZooms.Count} belowBaseline={zoomsBelowText.Count} textBottom={textBottom:F1} minTop={minTopForZoom:F1} belowTolerance={belowTolerance:F1} titleOnlyBaseline={titlePlaceholderOnlyForTextBaseline}";
                    ReleaseZoomShapes(zoomsBelowText);
                    zoomsBelowText = null;
                    return false;
                }

                for (int a = 0; a < zoomsBelowText.Count; a++)
                {
                    for (int b = a + 1; b < zoomsBelowText.Count; b++)
                    {
                        var ta = zoomsBelowText[a];
                        var tb = zoomsBelowText[b];
                        float la = ta.Item2, ra = ta.Item2 + ta.Item4, taTop = ta.Item3, ba = ta.Item3 + ta.Item5;
                        float lb = tb.Item2, rb = tb.Item2 + tb.Item4, tbTop = tb.Item3, bb = tb.Item3 + tb.Item5;
                        bool overlaps = !(ra <= lb || la >= rb || ba <= tbTop || taTop >= bb);
                        if (overlaps)
                        {
                            failReason = "zoom shapes overlap";
                            ReleaseZoomShapes(zoomsBelowText);
                            zoomsBelowText = null;
                            return false;
                        }
                    }
                }

                ReleaseZoomShapes(zoomsBelowText);
                zoomsBelowText = null;
                return true;
            }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static bool IsTitleLikePlaceholder(PpPlaceholderType placeholderType)
        {
            return placeholderType == PpPlaceholderType.ppPlaceholderTitle
                || placeholderType == PpPlaceholderType.ppPlaceholderCenterTitle
                || placeholderType == PpPlaceholderType.ppPlaceholderVerticalTitle
                || placeholderType == PpPlaceholderType.ppPlaceholderSubtitle;
        }

        private static void ReleaseZoomShapes(List<Tuple<PptShape, float, float, float, float>> zooms)
        {
            if (zooms == null) return;
            foreach (var t in zooms)
            {
                try { Marshal.ReleaseComObject(t.Item1); } catch { }
            }
        }

        private static bool ValidateSlideZoomOpenXml(Presentation pres, int slideNumber, IReadOnlyList<string> requiredTitles)
        {
            return ValidateSlideZoomOpenXml(pres, slideNumber, requiredTitles, out _, out _);
        }

        private static bool ValidateSlideZoomOpenXml(
            Presentation pres,
            int slideNumber,
            IReadOnlyList<string> requiredTitles,
            out string errorMessage)
        {
            return ValidateSlideZoomOpenXml(pres, slideNumber, requiredTitles, out errorMessage, out _);
        }

        private static bool ValidateSlideZoomOpenXml(
            Presentation pres,
            int slideNumber,
            IReadOnlyList<string> requiredTitles,
            out string errorMessage,
            out List<string> actualLinkTitles)
        {
            errorMessage = null;
            actualLinkTitles = null;
            string tempPptxPath = null;
            try
            {
                string validationPptxPath = ResolveValidationPptxPath(pres, "Mosapp_3_6_", out tempPptxPath);
                if (string.IsNullOrWhiteSpace(validationPptxPath))
                {
                    errorMessage = "validation pptx path unavailable";
                    return false;
                }

                return PptxSlideZoomLinkReader.TryValidateSlideSlideZoomTargetTitles(
                    validationPptxPath,
                    slideNumber,
                    requiredTitles,
                    out errorMessage,
                    out actualLinkTitles);
            }
            finally
            {
                DeleteTempPptx(tempPptxPath);
            }
        }

        private static bool ValidateSectionZoomPlacedUnderLabels(
            Presentation pres,
            int slideNumber,
            string labelText1,
            string expectedSectionName1,
            string labelText2,
            string expectedSectionName2,
            out string errorMessage)
        {
            return ValidateSectionZoomPlacedUnderLabels(
                pres, slideNumber,
                labelText1, expectedSectionName1,
                labelText2, expectedSectionName2,
                out errorMessage, out _);
        }

        private static bool ValidateSectionZoomPlacedUnderLabels(
            Presentation pres,
            int slideNumber,
            string labelText1,
            string expectedSectionName1,
            string labelText2,
            string expectedSectionName2,
            out string errorMessage,
            out List<string> actualSectionNames)
        {
            errorMessage = null;
            actualSectionNames = null;
            string tempPptxPath = null;
            try
            {
                string validationPptxPath = ResolveValidationPptxPath(pres, "Mosapp_3_7_", out tempPptxPath);
                if (string.IsNullOrWhiteSpace(validationPptxPath))
                {
                    errorMessage = "validation pptx path unavailable";
                    return false;
                }

                return PptxSlideZoomLinkReader.TryValidateSectionZoomPlacedUnderLabels(
                    validationPptxPath,
                    slideNumber,
                    labelText1,
                    expectedSectionName1,
                    labelText2,
                    expectedSectionName2,
                    out errorMessage,
                    out actualSectionNames);
            }
            finally
            {
                DeleteTempPptx(tempPptxPath);
            }
        }

        private static string ResolveValidationPptxPath(Presentation pres, string tempPrefix, out string tempPptxPath)
        {
            tempPptxPath = null;
            string originalPptxPath = null;
            try { originalPptxPath = pres.FullName; } catch { }

            tempPptxPath = Path.Combine(Path.GetTempPath(), tempPrefix + Guid.NewGuid().ToString("N") + ".pptx");
            try
            {
                pres.SaveCopyAs(
                    tempPptxPath,
                    PpSaveAsFileType.ppSaveAsOpenXMLPresentation,
                    MsoTriState.msoFalse);
                if (File.Exists(tempPptxPath))
                    return tempPptxPath;
            }
            catch { }

            if (string.IsNullOrWhiteSpace(originalPptxPath) || !File.Exists(originalPptxPath))
                return null;
            if (!originalPptxPath.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase))
                return null;
            tempPptxPath = null;
            return originalPptxPath;
        }

        private static void DeleteTempPptx(string tempPptxPath)
        {
            if (string.IsNullOrWhiteSpace(tempPptxPath)) return;
            try { if (File.Exists(tempPptxPath)) File.Delete(tempPptxPath); } catch { }
        }
    }
}
