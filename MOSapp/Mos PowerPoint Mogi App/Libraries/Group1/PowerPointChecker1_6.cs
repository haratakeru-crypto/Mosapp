using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Core;
using Microsoft.Office.Interop.PowerPoint;
using Libraries;

namespace Libraries.Group1
{
    /// <summary>プロジェクト6（P6-1〜P6-7）。Phase B でタスク単位に Legacy 移植。</summary>
    public class PowerPointChecker1_6
    {
        private static bool Miss(string reason)
        {
            PowerPointScoreExplanation.Note(reason);
            return false;
        }

        /// <summary>
        /// P6-1: ドキュメント検査 — プロパティ・個人情報が空（旧10-1）。
        /// コメント等の他情報は問題文どおり削除しないため見ない。
        /// </summary>
        public bool CheckTask_1_6_01()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                try
                {
                    dynamic props = pres.BuiltInDocumentProperties;
                    if (props == null) return true;
                    string[] personalPropNames =
                    {
                        "Author", "Manager", "Company", "Last Author",
                        "Title", "Subject", "Keywords", "Comments"
                    };
                    foreach (string name in personalPropNames)
                    {
                        try
                        {
                            object val = props[name].Value;
                            string s = (val == null) ? "" : (val.ToString() ?? "").Trim();
                            if (!string.IsNullOrEmpty(s))
                                return Miss("ドキュメントのプロパティまたは個人情報が残っています。");
                        }
                        catch { /* プロパティが存在しない場合は無視 */ }
                    }
                    return true;
                }
                catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>P6-2: 常に読み取り専用 — pptx 内 readOnlyRecommended または ReadOnly（旧8-5）。</summary>
        public bool CheckTask_1_6_02()
        {
            Presentation pres = null;
            string tempPath = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                tempPath = Path.Combine(Path.GetTempPath(), "mos_6_2_check_" + Guid.NewGuid().ToString("N") + ".pptx");
                try
                {
                    pres.SaveCopyAs(tempPath);
                }
                catch { return Miss(PowerPointScoreExplanation.UnavailableText); }

                try
                {
                    using (var package = Package.Open(tempPath, FileMode.Open, FileAccess.Read))
                    {
                        foreach (var part in package.GetParts())
                        {
                            if (part.Uri.OriginalString.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                            {
                                string xml;
                                using (var reader = new StreamReader(part.GetStream()))
                                    xml = reader.ReadToEnd();

                                if (Regex.IsMatch(xml, @"readOnlyRecommended[^>]*val\s*=\s*""(?:1|true)""", RegexOptions.IgnoreCase))
                                    return true;
                            }
                        }
                    }
                }
                catch { }

                try
                {
                    if (pres.ReadOnly == MsoTriState.msoTrue) return true;
                }
                catch { }

                return Miss("プレゼンテーションが常に読み取り専用になっていません。");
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

        /// <summary>P6-3: スライドショー自動プレゼンテーション（Kiosk）。VSTO 証跡または COM（旧7-4）。</summary>
        public bool CheckTask_1_6_03()
        {
            if (PPLogReader.HasTask6_3KioskExecuted())
                return true;
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                SlideShowSettings ssSettings = null;
                try
                {
                    ssSettings = pres.SlideShowSettings;
                    if (ssSettings == null)
                        return Miss(PowerPointScoreExplanation.UnavailableText);
                    try
                    {
                        if (ssSettings.ShowType == PpSlideShowType.ppShowTypeKiosk)
                            return true;
                        return Miss("スライドショーが自動プレゼンテーションに設定されていません。");
                    }
                    catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                }
                finally
                {
                    if (ssSettings != null) { try { Marshal.ReleaseComObject(ssSettings); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>
        /// P6-4: 目的別スライドショー「書式のポイント」にスライド4・5・6がこの順で含まれる（旧10-2、名称差分）。
        /// 名前違いとスライド選択違いは併記可。集合違いと順番違いを区別する。
        /// </summary>
        public bool CheckTask_1_6_04()
        {
            const string expectedShowName = "書式のポイント";
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                Dictionary<int, int> slideIdToNumber;
                if (!TryBuildSlideIdToNumberMap(pres, out slideIdToNumber))
                    return Miss(PowerPointScoreExplanation.UnavailableText);

                int[] expectedSlideIds = new int[3];
                for (int k = 0; k < 3; k++)
                {
                    int slideNumber = 4 + k;
                    Slide slide = null;
                    try
                    {
                        slide = PowerPointCheckerCommon.GetSlideByNumber(pres, slideNumber);
                        if (slide == null)
                            return Miss("スライド" + slideNumber + "が見つかりません。");
                        expectedSlideIds[k] = slide.SlideID;
                    }
                    finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
                }

                SlideShowSettings ssSettings = null;
                try
                {
                    ssSettings = pres.SlideShowSettings;
                    if (ssSettings == null)
                        return Miss(PowerPointScoreExplanation.UnavailableText);
                    NamedSlideShows namedShows = null;
                    try
                    {
                        namedShows = ssSettings.NamedSlideShows;
                        if (namedShows == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);

                        int[] matchedShowIds = null;
                        int[] fallbackShowIds = null;
                        var otherNames = new List<string>();
                        int count = namedShows.Count;
                        for (int i = 1; i <= count; i++)
                        {
                            NamedSlideShow ns = null;
                            try
                            {
                                ns = namedShows[i];
                                if (ns == null) continue;
                                string name = null;
                                try { name = ns.Name ?? ""; } catch { continue; }
                                string trimmed = (name ?? "").Trim();
                                int[] showIds = TryGetNamedSlideShowSlideIds(ns) ?? new int[0];

                                if (string.Equals(trimmed, expectedShowName, StringComparison.Ordinal))
                                {
                                    matchedShowIds = showIds;
                                }
                                else if (!string.IsNullOrEmpty(trimmed))
                                {
                                    otherNames.Add(trimmed);
                                    if (fallbackShowIds == null)
                                        fallbackShowIds = showIds;
                                }
                            }
                            finally
                            {
                                if (ns != null) { try { Marshal.ReleaseComObject(ns); } catch { } }
                            }
                        }

                        bool nameOk = matchedShowIds != null;
                        int[] targetIds = nameOk ? matchedShowIds : fallbackShowIds;

                        if (!nameOk && otherNames.Count == 0)
                            return Miss("目的別スライドショー「書式のポイント」が作成されていません。");

                        if (nameOk
                            && targetIds != null
                            && targetIds.Length == 3
                            && targetIds[0] == expectedSlideIds[0]
                            && targetIds[1] == expectedSlideIds[1]
                            && targetIds[2] == expectedSlideIds[2])
                            return true;

                        if (!nameOk)
                        {
                            if (otherNames.Count == 1)
                                PowerPointScoreExplanation.Note(
                                    "目的別スライドショーの名前が「" + otherNames[0] + "」となっています。");
                            else
                                PowerPointScoreExplanation.Note(
                                    "目的別スライドショーの名前が「" + string.Join("」「", otherNames) + "」となっています。");
                        }

                        NoteTask6_4SlideSelectionIssues(expectedSlideIds, targetIds, slideIdToNumber);
                        return false;
                    }
                    finally
                    {
                        if (namedShows != null) { try { Marshal.ReleaseComObject(namedShows); } catch { } }
                    }
                }
                finally
                {
                    if (ssSettings != null) { try { Marshal.ReleaseComObject(ssSettings); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        private static bool TryBuildSlideIdToNumberMap(Presentation pres, out Dictionary<int, int> map)
        {
            map = new Dictionary<int, int>();
            if (pres == null) return false;
            Slides slides = null;
            try
            {
                slides = pres.Slides;
                if (slides == null) return false;
                int count = slides.Count;
                for (int i = 1; i <= count; i++)
                {
                    Slide slide = null;
                    try
                    {
                        slide = slides[i];
                        if (slide == null) continue;
                        map[slide.SlideID] = slide.SlideNumber;
                    }
                    finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
                }
                return true;
            }
            catch
            {
                return false;
            }
            finally { if (slides != null) { try { Marshal.ReleaseComObject(slides); } catch { } } }
        }

        /// <summary>
        /// 期待集合 {4,5,6} と一致すれば順番理由、異なれば選択理由（実際の番号を「となっています」で表示）。
        /// </summary>
        private static void NoteTask6_4SlideSelectionIssues(
            int[] expectedSlideIds, int[] actualSlideIds, Dictionary<int, int> slideIdToNumber)
        {
            if (actualSlideIds == null || actualSlideIds.Length == 0)
            {
                PowerPointScoreExplanation.Note("目的別スライドショーにスライドが選択されていません。");
                return;
            }

            string actualLabel = FormatSlideNumbersLabel(actualSlideIds, slideIdToNumber);

            bool sameSet = IsSameSlideIdSet(expectedSlideIds, actualSlideIds);
            if (sameSet)
            {
                // 4・5・6 はあるが順だけ違う
                PowerPointScoreExplanation.Note(
                    "目的別スライドショーのスライドの順番が" + actualLabel + "となっています。");
                return;
            }

            PowerPointScoreExplanation.Note(
                "目的別スライドショーで選択されているスライドが" + actualLabel + "となっています。");
        }

        private static bool IsSameSlideIdSet(int[] expected, int[] actual)
        {
            if (expected == null || actual == null || expected.Length != actual.Length)
                return false;
            var a = new List<int>(expected);
            var b = new List<int>(actual);
            a.Sort();
            b.Sort();
            for (int i = 0; i < a.Count; i++)
            {
                if (a[i] != b[i]) return false;
            }
            return true;
        }

        private static string FormatSlideNumbersLabel(int[] slideIds, Dictionary<int, int> slideIdToNumber)
        {
            if (slideIds == null || slideIds.Length == 0)
                return "（なし）";
            var parts = new List<string>(slideIds.Length);
            foreach (int id in slideIds)
            {
                int num;
                if (slideIdToNumber != null && slideIdToNumber.TryGetValue(id, out num))
                    parts.Add("スライド" + num);
                else
                    parts.Add("不明なスライド");
            }
            return "「" + string.Join("・", parts) + "」";
        }

        private static int[] NormalizeSlideIdsFromComArray(Array arr)
        {
            var list = new List<int>();
            for (int i = 0; i < arr.Length; i++)
            {
                object o = arr.GetValue(i);
                if (o == null || Equals(o, Missing.Value))
                    continue;
                try
                {
                    int id = Convert.ToInt32(o);
                    if (id == 0)
                        continue;
                    list.Add(id);
                }
                catch { }
            }
            return list.ToArray();
        }

        private static int[] TryGetNamedSlideShowSlideIds(NamedSlideShow namedShow)
        {
            if (namedShow == null) return null;
            object raw = null;
            try
            {
                try { raw = namedShow.SlideIDs; }
                catch { return null; }
                if (raw == null) return null;
                if (raw is Array arr)
                {
                    if (arr.Length == 0) return new int[0];
                    return NormalizeSlideIdsFromComArray(arr);
                }
                return new[] { Convert.ToInt32(raw) };
            }
            catch
            {
                return null;
            }
            finally
            {
                if (raw != null && Marshal.IsComObject(raw))
                {
                    try { Marshal.ReleaseComObject(raw); } catch { }
                }
            }
        }

        /// <summary>P6-5: アウトライン・部単位6部印刷。COM の PrintOptions または VSTO ログの印刷記録で判定（旧5-1、条件差分）。</summary>
        public bool CheckTask_1_6_05()
        {
            if (PPLogReader.HasTask6_5PrintExecuted())
                return true;
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                PrintOptions po = null;
                try
                {
                    po = pres.PrintOptions;
                    if (po == null)
                        return Miss(PowerPointScoreExplanation.UnavailableText);
                    try
                    {
                        bool outlineOk = po.OutputType == PpPrintOutputType.ppPrintOutputOutline;
                        bool copiesOk = po.NumberOfCopies == 6;
                        bool collateOk = po.Collate == MsoTriState.msoTrue;
                        if (outlineOk && copiesOk && collateOk)
                            return true;

                        if (!outlineOk)
                            PowerPointScoreExplanation.Note("印刷の種類がアウトラインになっていません。");
                        if (!copiesOk)
                            PowerPointScoreExplanation.Note("印刷部数が6部になっていません。");
                        if (!collateOk)
                            PowerPointScoreExplanation.Note("部単位で印刷する設定になっていません。");
                        return false;
                    }
                    catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                }
                finally { if (po != null) { try { Marshal.ReleaseComObject(po); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>P6-6: ノート3部・ページ単位印刷（Collate OFF）。COM または VSTO 証跡で判定（旧11-7、Collate 条件は異なる）。</summary>
        public bool CheckTask_1_6_06()
        {
            if (PPLogReader.HasTask6_6PrintExecuted())
                return true;
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                PrintOptions po = null;
                try
                {
                    po = pres.PrintOptions;
                    if (po == null)
                        return Miss(PowerPointScoreExplanation.UnavailableText);
                    try
                    {
                        bool notesOk = po.OutputType == PpPrintOutputType.ppPrintOutputNotesPages;
                        bool copiesOk = po.NumberOfCopies == 3;
                        bool collateOffOk = po.Collate == MsoTriState.msoFalse;
                        if (notesOk && copiesOk && collateOffOk)
                            return true;

                        if (!notesOk)
                            PowerPointScoreExplanation.Note("印刷の種類がノートになっていません。");
                        if (!copiesOk)
                            PowerPointScoreExplanation.Note("印刷部数が3部になっていません。");
                        if (!collateOffOk)
                            PowerPointScoreExplanation.Note("1ページ目をすべて印刷してから次のページを印刷する設定になっていません。");
                        return false;
                    }
                    catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                }
                finally { if (po != null) { try { Marshal.ReleaseComObject(po); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>P6-7: グレースケール配布資料3スライド/頁・4部。COM（PrintColorType=ppPrintBlackAndWhite）または VSTO 証跡で判定。</summary>
        public bool CheckTask_1_6_07()
        {
            if (PPLogReader.HasTask6_7PrintExecuted())
                return true;
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                PrintOptions po = null;
                try
                {
                    po = pres.PrintOptions;
                    if (po == null)
                        return Miss(PowerPointScoreExplanation.UnavailableText);
                    try
                    {
                        bool handoutOk = po.OutputType == PpPrintOutputType.ppPrintOutputThreeSlideHandouts;
                        bool copiesOk = po.NumberOfCopies == 4;
                        bool grayOk = po.PrintColorType == PpPrintColorType.ppPrintBlackAndWhite;
                        if (handoutOk && copiesOk && grayOk)
                            return true;

                        if (!handoutOk)
                            PowerPointScoreExplanation.Note("印刷の種類が1ページに3スライドの配布資料になっていません。");
                        if (!copiesOk)
                            PowerPointScoreExplanation.Note("印刷部数が4部になっていません。");
                        if (!grayOk)
                            PowerPointScoreExplanation.Note("印刷の色がグレースケールになっていません。");
                        return false;
                    }
                    catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                }
                finally { if (po != null) { try { Marshal.ReleaseComObject(po); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }
    }
}
