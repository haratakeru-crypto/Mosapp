using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Xml;
using Libraries;
using Microsoft.Office.Core;
using Microsoft.Office.Interop.PowerPoint;
using PptShape = Microsoft.Office.Interop.PowerPoint.Shape;
using PptShapes = Microsoft.Office.Interop.PowerPoint.Shapes;

namespace Libraries.Group1
{
    /// <summary>プロジェクト9（P9-1〜P9-5）。Phase B でタスク単位に Legacy 移植。</summary>
    public class PowerPointChecker1_9
    {
        private const string ExpectedSlideTitleP9_1 = "スクールの様子";
        private const int P9_2TargetSlideNumber = 5;
        private const float P9_2ExpectedStartMs = 4000f;
        private const float P9_2ExpectedEndMs = 9000f;
        private const float P9_2TrimToleranceMs = 500f;
        private const int P9_3TargetSlideNumber = 1;
        private const string P9_3PlayAcrossMarker = "[Task9-3] PlayAcrossSlides";
        private const string P9_3FadeOutMarker = "[Task9-3] FadeOut3000";
        private const int P9_4TargetSlideNumber = 2;
        /// <summary>Excel XlChartType.xlColumnClustered（集合縦棒）。</summary>
        private const int XlColumnClustered = 51;
        private const string P9_4ExpectedSeriesName = "人数";
        private static readonly string[] P9_4ExpectedCategories =
        {
            "気にしている",
            "たまに気にする",
            "あまり気にしない",
            "気にしない"
        };
        private static readonly double[] P9_4ExpectedValues = { 148d, 98d, 30d, 12d };
        private const double P9_4ValueTolerance = 0.01d;
        private const int P9_5TargetSlideNumber = 2;

        private static bool Miss(string reason)
        {
            PowerPointScoreExplanation.Note(reason);
            return false;
        }

        /// <summary>P9-1: スライド「スクールの様子」に動画挿入（旧8-1）。アイコン表示は COM では区別せず動画存在で判定。</summary>
        public bool CheckTask_1_9_01()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByTitle(pres, ExpectedSlideTitleP9_1);
                    if (slide == null)
                        return Miss("スライド「スクールの様子」が見つかりません。");
                    PptShape videoShape = null;
                    try
                    {
                        if (!TryFindVideoForScoring(slide, out videoShape) || videoShape == null)
                            return Miss("スライド「スクールの様子」に動画が挿入されていません。");
                        return true;
                    }
                    finally
                    {
                        if (videoShape != null) { try { Marshal.ReleaseComObject(videoShape); } catch { } }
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

        /// <summary>P9-2: スライド5のビデオを開始4秒・終了9秒にトリム（旧8-3、5秒/10秒→4秒/9秒）。</summary>
        public bool CheckTask_1_9_02()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, P9_2TargetSlideNumber);
                    if (slide == null) return Miss("スライド5が見つかりません。");
                    PptShape videoShape = null;
                    try
                    {
                        if (!TryFindVideoForScoring(slide, out videoShape) || videoShape == null)
                            return Miss("スライド5にビデオが見つかりません。");

                        MediaFormat mf = null;
                        try
                        {
                            mf = videoShape.MediaFormat;
                            if (mf == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                            float startPt = (float)mf.StartPoint;
                            float endPt = (float)mf.EndPoint;
                            bool startOk = Math.Abs(startPt - P9_2ExpectedStartMs) < P9_2TrimToleranceMs;
                            bool endOk = Math.Abs(endPt - P9_2ExpectedEndMs) < P9_2TrimToleranceMs;
                            if (startOk && endOk)
                                return true;

                            return Miss(
                                "開始が「" + FormatSecondsFromMs(startPt) + "」秒、終了が「"
                                + FormatSecondsFromMs(endPt) + "」秒となっています。");
                        }
                        catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                        finally
                        {
                            if (mf != null) { try { Marshal.ReleaseComObject(mf); } catch { } }
                        }
                    }
                    finally
                    {
                        if (videoShape != null) { try { Marshal.ReleaseComObject(videoShape); } catch { } }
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

        /// <summary>P9-3: スライド1オーディオ・スライド切替後も再生＋フェードアウト3秒（旧8-4）。両条件 AND。</summary>
        public bool CheckTask_1_9_03()
        {
            if (TrySlide1AudioP9_3ViaCom())
                return true;

            bool markerPlay = PPLogReader.HasMarkerWithinTask(9, 3, P9_3PlayAcrossMarker);
            bool markerFade = PPLogReader.HasMarkerWithinTask(9, 3, P9_3FadeOutMarker);
            if (markerPlay && markerFade)
                return true;

            bool foundAudio;
            bool comPlay;
            bool comFade;
            float? fadeOutRaw;
            DiagnoseSlide1AudioP9_3(out foundAudio, out comPlay, out comFade, out fadeOutRaw);

            bool playOk = markerPlay || comPlay;
            bool fadeOk = markerFade || comFade;

            if (!foundAudio && !markerPlay && !markerFade)
                return Miss("スライド1にオーディオが見つかりません。");

            if (!playOk)
                PowerPointScoreExplanation.Note("スライドを切り替えても再生する設定になっていません。");
            if (!fadeOk)
            {
                if (fadeOutRaw.HasValue)
                {
                    PowerPointScoreExplanation.Note(
                        "フェードアウトが「" + FormatFadeOutSeconds(fadeOutRaw.Value) + "」秒となっています。");
                }
                else
                {
                    PowerPointScoreExplanation.Note("フェードアウトが「3」秒になっていません。");
                }
            }
            return false;
        }

        private static bool TrySlide1AudioP9_3ViaCom()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return false;
                bool batch = PPLogReader.IsBatchScoring();
                int maxAttempts = batch ? 2 : 5;
                for (int attempt = 1; attempt <= maxAttempts; attempt++)
                {
                    Slide slide = null;
                    try
                    {
                        slide = PowerPointCheckerCommon.GetSlideByNumber(pres, P9_3TargetSlideNumber);
                        if (slide == null)
                        {
                            if (batch) return false;
                            continue;
                        }

                        PowerPointCheckerCommon.MediaScanStatus status = ScanSlideAudioP9_3(slide, pres);
                        if (status == PowerPointCheckerCommon.MediaScanStatus.Found)
                            return true;
                        if (batch && status == PowerPointCheckerCommon.MediaScanStatus.NotFound)
                            return false;
                    }
                    finally
                    {
                        if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                    }
                    if (attempt < maxAttempts)
                        Thread.Sleep(batch ? 100 : 400);
                }
                return false;
            }
            catch { return false; }
            finally
            {
                if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } }
            }
        }

        /// <summary>不合格理由用。合格判定は変えない（最初に見つかった音声の状態を返す）。</summary>
        private static void DiagnoseSlide1AudioP9_3(
            out bool foundAudio,
            out bool playAcrossOk,
            out bool fadeOutOk,
            out float? fadeOutRaw)
        {
            foundAudio = false;
            playAcrossOk = false;
            fadeOutOk = false;
            fadeOutRaw = null;

            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return;
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, P9_3TargetSlideNumber);
                    if (slide == null) return;
                    PptShapes shapes = null;
                    try
                    {
                        shapes = slide.Shapes;
                        if (shapes == null) return;
                        int shapeCount;
                        try { shapeCount = shapes.Count; }
                        catch { return; }

                        for (int i = 1; i <= shapeCount; i++)
                        {
                            PptShape sh = null;
                            try
                            {
                                try { sh = shapes[i]; }
                                catch { continue; }
                                if (!PptAudioMediaHelper.TryIsSoundShape(sh))
                                    continue;

                                foundAudio = true;
                                playAcrossOk = PptAudioMediaHelper.IsAudioPlayAcrossSlides(sh, pres);
                                fadeOutOk = PptAudioMediaHelper.IsAudioFadeOutAbout3Seconds(sh);

                                MediaFormat mf = null;
                                try
                                {
                                    mf = sh.MediaFormat;
                                    if (mf != null)
                                    {
                                        try { fadeOutRaw = (float)mf.FadeOutDuration; }
                                        catch { fadeOutRaw = null; }
                                    }
                                }
                                finally
                                {
                                    if (mf != null) { try { Marshal.ReleaseComObject(mf); } catch { } }
                                }
                                return;
                            }
                            finally
                            {
                                if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                            }
                        }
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
            catch { }
            finally
            {
                if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } }
            }
        }

        private static bool TryFindVideoForScoring(Slide slide, out PptShape videoShape)
        {
            videoShape = null;
            bool batch = PPLogReader.IsBatchScoring();
            int maxAttempts = batch ? 2 : 5;
            for (int attempt = 1; attempt <= maxAttempts; attempt++)
            {
                PowerPointCheckerCommon.MediaScanStatus status =
                    PowerPointCheckerCommon.TryFindFirstVideoShape(slide, out videoShape);
                if (status == PowerPointCheckerCommon.MediaScanStatus.Found)
                    return videoShape != null;
                if (videoShape != null)
                {
                    try { Marshal.ReleaseComObject(videoShape); } catch { }
                    videoShape = null;
                }
                if (batch && status == PowerPointCheckerCommon.MediaScanStatus.NotFound)
                    return false;
                if (attempt < maxAttempts)
                    Thread.Sleep(batch ? 100 : 400);
            }
            return videoShape != null;
        }

        private static PowerPointCheckerCommon.MediaScanStatus ScanSlideAudioP9_3(Slide slide, Presentation pres)
        {
            if (slide == null) return PowerPointCheckerCommon.MediaScanStatus.TransientComFailure;
            PptShapes shapes = null;
            bool sawIndexFailure = false;
            try
            {
                try { shapes = slide.Shapes; }
                catch { return PowerPointCheckerCommon.MediaScanStatus.TransientComFailure; }
                if (shapes == null) return PowerPointCheckerCommon.MediaScanStatus.TransientComFailure;
                int shapeCount;
                try { shapeCount = shapes.Count; }
                catch { return PowerPointCheckerCommon.MediaScanStatus.TransientComFailure; }

                for (int i = 1; i <= shapeCount; i++)
                {
                    PptShape sh = null;
                    try
                    {
                        try { sh = shapes[i]; }
                        catch
                        {
                            sawIndexFailure = true;
                            continue;
                        }

                        if (PptAudioMediaHelper.ShapeMatchesP9_3AudioSettings(sh, pres))
                            return PowerPointCheckerCommon.MediaScanStatus.Found;
                    }
                    finally
                    {
                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                    }
                }
                return sawIndexFailure
                    ? PowerPointCheckerCommon.MediaScanStatus.TransientComFailure
                    : PowerPointCheckerCommon.MediaScanStatus.NotFound;
            }
            catch { return PowerPointCheckerCommon.MediaScanStatus.TransientComFailure; }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        /// <summary>
        /// P9-4: スライド2に集合縦棒＋表データ（結果＝項目・人数＝系列）。
        /// 種類は COM、データは OpenXML（chart キャッシュ）で判定。OLE 起動を避ける。
        /// </summary>
        public bool CheckTask_1_9_04()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, P9_4TargetSlideNumber);
                    if (slide == null) return Miss("スライド2が見つかりません。");

                    bool foundAnyChart;
                    bool foundClusteredColumn;
                    string firstWrongTypeName;
                    InspectSlide2ChartsViaCom(slide, out foundAnyChart, out foundClusteredColumn, out firstWrongTypeName);

                    List<P9_4ChartSnapshot> openXmlCharts;
                    bool openXmlReadable = TryReadSlide2ChartsViaOpenXml(pres, out openXmlCharts);

                    if (openXmlReadable && openXmlCharts != null)
                    {
                        foreach (var snap in openXmlCharts)
                        {
                            if (IsP9_4MatchingChart(snap))
                                return true;
                        }
                    }
                    else if (!openXmlReadable)
                    {
                        // データ判定必須のため、OpenXML 失敗時は種類だけの合格にしない。
                        if (!foundAnyChart)
                            return Miss("「集合縦棒」グラフが作成されていません。");
                        return Miss(PowerPointScoreExplanation.UnavailableText);
                    }

                    if (!foundAnyChart && openXmlCharts.Count == 0)
                        return Miss("「集合縦棒」グラフが作成されていません。");

                    P9_4ChartSnapshot best = PickBestP9_4ChartForMissReason(openXmlCharts, foundClusteredColumn, firstWrongTypeName);
                    NoteP9_4MissReasons(best, foundAnyChart || openXmlCharts.Count > 0, firstWrongTypeName);
                    return false;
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

        private sealed class P9_4ChartSnapshot
        {
            public string TypeLabel;
            public bool IsClusteredColumn;
            public int SeriesCount;
            public string SeriesName;
            public List<string> Categories = new List<string>();
            public List<double> Values = new List<double>();
        }

        private static void InspectSlide2ChartsViaCom(
            Slide slide,
            out bool foundAnyChart,
            out bool foundClusteredColumn,
            out string firstWrongTypeName)
        {
            foundAnyChart = false;
            foundClusteredColumn = false;
            firstWrongTypeName = null;
            if (slide == null) return;

            PptShapes shapes = null;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null) return;
                int count;
                try { count = shapes.Count; }
                catch { return; }

                for (int i = 1; i <= count; i++)
                {
                    PptShape sh = null;
                    try
                    {
                        sh = shapes[i];
                        if (sh.HasChart != MsoTriState.msoTrue) continue;
                        foundAnyChart = true;
                        Chart chart = null;
                        try
                        {
                            chart = sh.Chart;
                            if (chart == null) continue;
                            int ct;
                            try { ct = (int)chart.ChartType; }
                            catch { continue; }
                            if (ct == XlColumnClustered)
                            {
                                foundClusteredColumn = true;
                            }
                            else if (firstWrongTypeName == null)
                            {
                                firstWrongTypeName = MapXlChartTypeToJapanese(ct);
                            }
                        }
                        catch { }
                        finally
                        {
                            if (chart != null) { try { Marshal.ReleaseComObject(chart); } catch { } }
                        }
                    }
                    finally
                    {
                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                    }
                }
            }
            catch { }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        /// <summary>呼び出し側の Presentation は Release しない。</summary>
        private static bool TryReadSlide2ChartsViaOpenXml(Presentation pres, out List<P9_4ChartSnapshot> charts)
        {
            charts = new List<P9_4ChartSnapshot>();
            string tempPath = null;
            try
            {
                if (pres == null) return false;

                tempPath = Path.Combine(Path.GetTempPath(), "mos_9_4_check_" + Guid.NewGuid().ToString("N") + ".pptx");
                try
                {
                    pres.SaveCopyAs(tempPath, PpSaveAsFileType.ppSaveAsOpenXMLPresentation, MsoTriState.msoFalse);
                }
                catch
                {
                    try { ((dynamic)pres).SaveCopyAs(tempPath); }
                    catch { return false; }
                }
                if (!File.Exists(tempPath)) return false;

                using (var package = Package.Open(tempPath, FileMode.Open, FileAccess.Read))
                {
                    var slide2Part = package.GetParts()
                        .FirstOrDefault(p => p.Uri.OriginalString.EndsWith("/slides/slide2.xml", StringComparison.OrdinalIgnoreCase));
                    if (slide2Part == null) return true;

                    PackagePart relsPart = package.GetParts().FirstOrDefault(p =>
                        p.Uri.OriginalString.EndsWith("/slides/_rels/slide2.xml.rels", StringComparison.OrdinalIgnoreCase));
                    if (relsPart == null) return true;

                    var chartTargets = new List<string>();
                    using (var relsStream = relsPart.GetStream())
                    {
                        var relsDoc = new XmlDocument();
                        relsDoc.Load(relsStream);
                        var nsm = new XmlNamespaceManager(relsDoc.NameTable);
                        nsm.AddNamespace("pr", "http://schemas.openxmlformats.org/package/2006/relationships");
                        foreach (XmlNode node in relsDoc.SelectNodes("//pr:Relationship", nsm))
                        {
                            var type = node.Attributes?["Type"]?.Value ?? "";
                            if (type.IndexOf("/chart", StringComparison.OrdinalIgnoreCase) < 0)
                                continue;
                            var target = node.Attributes?["Target"]?.Value;
                            if (!string.IsNullOrWhiteSpace(target))
                                chartTargets.Add(target.Replace('\\', '/'));
                        }
                    }

                    foreach (var target in chartTargets)
                    {
                        Uri chartUri;
                        try
                        {
                            chartUri = PackUriHelper.ResolvePartUri(slide2Part.Uri, new Uri(target, UriKind.Relative));
                        }
                        catch { continue; }
                        if (!package.PartExists(chartUri)) continue;

                        PackagePart chartPart = package.GetPart(chartUri);
                        using (var chartStream = chartPart.GetStream())
                        {
                            var snap = ParseP9_4ChartXml(chartStream);
                            if (snap != null)
                                charts.Add(snap);
                        }
                    }
                }
                return true;
            }
            catch
            {
                charts = null;
                return false;
            }
            finally
            {
                if (tempPath != null && File.Exists(tempPath))
                {
                    try { File.Delete(tempPath); } catch { }
                }
            }
        }

        private static P9_4ChartSnapshot ParseP9_4ChartXml(Stream chartStream)
        {
            if (chartStream == null) return null;
            try
            {
                var doc = new XmlDocument();
                doc.Load(chartStream);
                var nsm = new XmlNamespaceManager(doc.NameTable);
                nsm.AddNamespace("c", "http://schemas.openxmlformats.org/drawingml/2006/chart");

                var snap = new P9_4ChartSnapshot();
                snap.TypeLabel = DetectChartTypeLabelFromXml(doc, nsm, out bool isClusteredColumn);
                snap.IsClusteredColumn = isClusteredColumn;

                // 全系列数を数える（列C〜D＝系列2・3の削除漏れを不合格にするため）
                XmlNodeList allSeries = doc.SelectNodes("//c:ser", nsm);
                snap.SeriesCount = allSeries != null ? allSeries.Count : 0;

                // 先頭系列の名前・項目・値（問題は「人数」1系列）
                XmlNode ser = allSeries != null && allSeries.Count > 0 ? allSeries[0] : null;
                if (ser != null)
                {
                    XmlNode seriesNameNode = ser.SelectSingleNode(".//c:tx//c:v", nsm)
                        ?? ser.SelectSingleNode(".//c:tx//c:pt/c:v", nsm);
                    snap.SeriesName = seriesNameNode?.InnerText?.Trim() ?? "";

                    foreach (XmlNode pt in ser.SelectNodes("./c:cat//c:pt", nsm))
                    {
                        XmlNode v = pt.SelectSingleNode("./c:v", nsm);
                        snap.Categories.Add((v?.InnerText ?? "").Trim());
                    }

                    foreach (XmlNode pt in ser.SelectNodes("./c:val//c:pt", nsm))
                    {
                        XmlNode v = pt.SelectSingleNode("./c:v", nsm);
                        double num;
                        if (double.TryParse(v?.InnerText, NumberStyles.Float, CultureInfo.InvariantCulture, out num))
                            snap.Values.Add(num);
                        else
                            snap.Values.Add(double.NaN);
                    }
                }

                return snap;
            }
            catch
            {
                return null;
            }
        }

        private static string DetectChartTypeLabelFromXml(XmlDocument doc, XmlNamespaceManager nsm, out bool isClusteredColumn)
        {
            isClusteredColumn = false;
            if (doc.SelectSingleNode("//c:barChart", nsm) != null)
            {
                string barDir = doc.SelectSingleNode("//c:barChart/c:barDir/@val", nsm)?.Value ?? "col";
                string grouping = doc.SelectSingleNode("//c:barChart/c:grouping/@val", nsm)?.Value ?? "clustered";
                bool isCol = string.Equals(barDir, "col", StringComparison.OrdinalIgnoreCase);
                bool isClustered = string.Equals(grouping, "clustered", StringComparison.OrdinalIgnoreCase);
                bool isStacked = string.Equals(grouping, "stacked", StringComparison.OrdinalIgnoreCase);
                bool isPercent = string.Equals(grouping, "percentStacked", StringComparison.OrdinalIgnoreCase);

                if (isCol && isClustered)
                {
                    isClusteredColumn = true;
                    return "集合縦棒";
                }
                if (!isCol && isClustered) return "集合横棒";
                if (isCol && isStacked) return "積み上げ縦棒";
                if (!isCol && isStacked) return "積み上げ横棒";
                if (isCol && isPercent) return "100%積み上げ縦棒";
                if (!isCol && isPercent) return "100%積み上げ横棒";
                return isCol ? "縦棒" : "横棒";
            }
            if (doc.SelectSingleNode("//c:lineChart", nsm) != null) return "折れ線";
            if (doc.SelectSingleNode("//c:pieChart", nsm) != null) return "円";
            if (doc.SelectSingleNode("//c:areaChart", nsm) != null) return "面";
            if (doc.SelectSingleNode("//c:scatterChart", nsm) != null) return "散布図";
            if (doc.SelectSingleNode("//c:radarChart", nsm) != null) return "レーダー";
            if (doc.SelectSingleNode("//c:doughnutChart", nsm) != null) return "ドーナツ";
            return null;
        }

        private static bool IsP9_4MatchingChart(P9_4ChartSnapshot snap)
        {
            if (snap == null || !snap.IsClusteredColumn) return false;
            // サンプルの系列2・3（列C〜D）が残っていては不合格
            if (snap.SeriesCount != 1) return false;
            if (!string.Equals((snap.SeriesName ?? "").Trim(), P9_4ExpectedSeriesName, StringComparison.Ordinal))
                return false;
            if (snap.Categories == null || snap.Categories.Count != P9_4ExpectedCategories.Length)
                return false;
            if (snap.Values == null || snap.Values.Count != P9_4ExpectedValues.Length)
                return false;

            for (int i = 0; i < P9_4ExpectedCategories.Length; i++)
            {
                if (!string.Equals((snap.Categories[i] ?? "").Trim(), P9_4ExpectedCategories[i], StringComparison.Ordinal))
                    return false;
            }
            for (int i = 0; i < P9_4ExpectedValues.Length; i++)
            {
                if (double.IsNaN(snap.Values[i])
                    || Math.Abs(snap.Values[i] - P9_4ExpectedValues[i]) > P9_4ValueTolerance)
                    return false;
            }
            return true;
        }

        private static P9_4ChartSnapshot PickBestP9_4ChartForMissReason(
            List<P9_4ChartSnapshot> charts,
            bool foundClusteredColumnViaCom,
            string firstWrongTypeName)
        {
            if (charts == null || charts.Count == 0)
            {
                if (foundClusteredColumnViaCom)
                {
                    return new P9_4ChartSnapshot
                    {
                        TypeLabel = "集合縦棒",
                        IsClusteredColumn = true
                    };
                }
                return new P9_4ChartSnapshot
                {
                    TypeLabel = firstWrongTypeName,
                    IsClusteredColumn = false
                };
            }

            // 集合縦棒があればそれを優先してデータ理由を出す
            var clustered = charts.FirstOrDefault(c => c != null && c.IsClusteredColumn);
            if (clustered != null) return clustered;
            return charts.FirstOrDefault(c => c != null) ?? new P9_4ChartSnapshot();
        }

        private static void NoteP9_4MissReasons(
            P9_4ChartSnapshot snap,
            bool hasAnyChart,
            string comWrongTypeName)
        {
            if (!hasAnyChart)
            {
                PowerPointScoreExplanation.Note("「集合縦棒」グラフが作成されていません。");
                return;
            }

            bool typeOk = snap != null && snap.IsClusteredColumn;
            if (!typeOk)
            {
                string label = !string.IsNullOrWhiteSpace(snap?.TypeLabel)
                    ? snap.TypeLabel
                    : comWrongTypeName;
                if (!string.IsNullOrWhiteSpace(label))
                    PowerPointScoreExplanation.Note("グラフの種類が「" + label + "」となっています。");
                else
                    PowerPointScoreExplanation.Note("「集合縦棒」グラフが作成されていません。");
                return;
            }

            // 種類OK → データ理由
            bool seriesCountOk = snap.SeriesCount == 1;
            string series = (snap.SeriesName ?? "").Trim();
            bool seriesOk = string.Equals(series, P9_4ExpectedSeriesName, StringComparison.Ordinal);
            bool catsOk = CategoriesMatchP9_4(snap.Categories);
            bool valsOk = ValuesMatchP9_4(snap.Values);

            if (!seriesCountOk)
                PowerPointScoreExplanation.Note("不要なデータ系列が残っています。");
            if (!seriesOk)
            {
                if (string.IsNullOrWhiteSpace(series))
                    PowerPointScoreExplanation.Note("データ系列が「人数」になっていません。");
                else
                    PowerPointScoreExplanation.Note("データ系列が「" + series + "」となっています。");
            }
            if (!catsOk)
                PowerPointScoreExplanation.Note("項目が「結果」の内容になっていません。");
            if (!valsOk)
                PowerPointScoreExplanation.Note("グラフのデータが表の内容と一致していません。");

            // 何も理由が付かない場合の保険
            if (seriesCountOk && seriesOk && catsOk && valsOk)
                PowerPointScoreExplanation.Note("「集合縦棒」グラフが表の内容で作成されていません。");
        }

        private static bool CategoriesMatchP9_4(List<string> categories)
        {
            if (categories == null || categories.Count != P9_4ExpectedCategories.Length)
                return false;
            for (int i = 0; i < P9_4ExpectedCategories.Length; i++)
            {
                if (!string.Equals((categories[i] ?? "").Trim(), P9_4ExpectedCategories[i], StringComparison.Ordinal))
                    return false;
            }
            return true;
        }

        private static bool ValuesMatchP9_4(List<double> values)
        {
            if (values == null || values.Count != P9_4ExpectedValues.Length)
                return false;
            for (int i = 0; i < P9_4ExpectedValues.Length; i++)
            {
                if (double.IsNaN(values[i])
                    || Math.Abs(values[i] - P9_4ExpectedValues[i]) > P9_4ValueTolerance)
                    return false;
            }
            return true;
        }

        private static string MapXlChartTypeToJapanese(int chartType)
        {
            switch (chartType)
            {
                case 51: return "集合縦棒";
                case 52: return "積み上げ縦棒";
                case 53: return "100%積み上げ縦棒";
                case 57: return "集合横棒";
                case 58: return "積み上げ横棒";
                case 59: return "100%積み上げ横棒";
                case 4: return "折れ線";
                case 5: return "円";
                case 1: return "面";
                case -4169: return "散布図";
                case -4151: return "レーダー";
                case -4120: return "ドーナツ";
                default: return null;
            }
        }

        /// <summary>P9-5: スライド2グラフにデータテーブル（凡例マーカーなし）・タイトル/凡例削除（旧9-3）。</summary>
        public bool CheckTask_1_9_05()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, P9_5TargetSlideNumber);
                    if (slide == null) return Miss("スライド2が見つかりません。");
                    return EvaluateSlideChartsP9_5(slide);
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

        /// <summary>いずれかのグラフが条件一致なら合格。不一致時は最初のグラフで理由を出す。</summary>
        private static bool EvaluateSlideChartsP9_5(Slide slide)
        {
            if (slide == null) return Miss(PowerPointScoreExplanation.UnavailableText);
            PptShapes shapes = null;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                int count;
                try { count = shapes.Count; }
                catch { return Miss(PowerPointScoreExplanation.UnavailableText); }

                Chart firstChart = null;
                try
                {
                    for (int i = 1; i <= count; i++)
                    {
                        PptShape sh = null;
                        try
                        {
                            sh = shapes[i];
                            if (sh.HasChart != MsoTriState.msoTrue) continue;
                            Chart chart = null;
                            try
                            {
                                chart = sh.Chart;
                                if (chart == null) continue;
                                if (IsChartMatchingP9_5(chart))
                                    return true;
                                if (firstChart == null)
                                {
                                    firstChart = chart;
                                    chart = null; // firstChart が所有
                                }
                            }
                            catch { }
                            finally
                            {
                                if (chart != null) { try { Marshal.ReleaseComObject(chart); } catch { } }
                            }
                        }
                        finally
                        {
                            if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                        }
                    }

                    if (firstChart == null)
                        return Miss("スライド2にグラフが見つかりません。");
                    NoteP9_5MissReasons(firstChart);
                    return false;
                }
                finally
                {
                    if (firstChart != null) { try { Marshal.ReleaseComObject(firstChart); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static void NoteP9_5MissReasons(Chart chart)
        {
            if (chart == null)
            {
                PowerPointScoreExplanation.Note(PowerPointScoreExplanation.UnavailableText);
                return;
            }

            bool hasDataTable = false;
            bool showLegendKey = false;
            bool hasTitle = false;
            bool hasLegend = false;
            try { hasDataTable = chart.HasDataTable; } catch { }
            try { hasTitle = chart.HasTitle; } catch { }
            try { hasLegend = chart.HasLegend; } catch { }

            if (hasDataTable)
            {
                object dataTable = null;
                try
                {
                    dataTable = chart.DataTable;
                    if (dataTable != null)
                    {
                        dynamic dt = dataTable;
                        try { showLegendKey = (bool)dt.ShowLegendKey; } catch { }
                    }
                }
                catch { }
                finally
                {
                    if (dataTable != null) { try { Marshal.ReleaseComObject(dataTable); } catch { } }
                }
            }

            if (!hasDataTable)
                PowerPointScoreExplanation.Note("データテーブルが表示されていません。");
            else if (showLegendKey)
                PowerPointScoreExplanation.Note("データテーブルが［凡例マーカーなし］になっていません。");
            if (hasTitle)
                PowerPointScoreExplanation.Note("グラフのタイトルが削除されていません。");
            if (hasLegend)
                PowerPointScoreExplanation.Note("凡例が削除されていません。");
        }

        private static bool IsChartMatchingP9_5(Chart chart)
        {
            if (chart == null) return false;
            try
            {
                if (!chart.HasDataTable) return false;
                if (chart.HasTitle) return false;
                if (chart.HasLegend) return false;

                object dataTable = null;
                try
                {
                    dataTable = chart.DataTable;
                    if (dataTable == null) return false;
                    dynamic dt = dataTable;
                    return !(bool)dt.ShowLegendKey;
                }
                catch { return false; }
                finally
                {
                    if (dataTable != null) { try { Marshal.ReleaseComObject(dataTable); } catch { } }
                }
            }
            catch { return false; }
        }

        private static string FormatSecondsFromMs(float ms)
        {
            float sec = ms / 1000f;
            return sec.ToString("0.##", CultureInfo.InvariantCulture);
        }

        /// <summary>FadeOutDuration は ms または秒で返ることがある（判定側と同じ扱い）。</summary>
        private static string FormatFadeOutSeconds(float fadeOutRaw)
        {
            float sec = fadeOutRaw;
            if (fadeOutRaw >= 100f)
                sec = fadeOutRaw / 1000f;
            return sec.ToString("0.##", CultureInfo.InvariantCulture);
        }
    }
}
