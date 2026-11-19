using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Core;
using Libraries;
using PptShape = Microsoft.Office.Interop.PowerPoint.Shape;
using PptShapes = Microsoft.Office.Interop.PowerPoint.Shapes;

namespace Libraries.Group1
{
    public class PowerPointChecker1_1
    {
        // UiTestAppBarWindow から呼び出されるスライド削除監視のダミー定義
        private static List<int> _previousSlideIds = new List<int>();
        private static string _previousPresentationKey = null;
        public static bool Task4PassedByThirdSlideDeletion { get; private set; }
        public static void CheckSlideDeletion(List<int> currentSlideIds) { }
        public static void CheckSlideDeletion(List<int> currentSlideIds, string presentationKey = null) { }
        public static void ResetTask4SlideDeletionState()
        {
            _previousSlideIds.Clear();
            Task4PassedByThirdSlideDeletion = false;
            _previousPresentationKey = null;
        }

        // 対象スライド特定用キー（タイトル枠）。1-8 証跡による番号補正は使わない。
        private const string TitleKeyTask1_3 = "取得する資格";
        private const string TitleKeyTask1_4 = "募集要項";
        private const string TitleKeyTask1_5_6 = "教育理念のまとめ";
        private const string TitleKeySummaryZoom = "ご提案のポイント";
        private const int Task1_1InsertAt = 4;

        private static bool Miss(string reason)
        {
            PowerPointScoreExplanation.Note(reason);
            return false;
        }

        // =========================================================
        // 1-1: スライド4に、レイアウト「テーブルスライド」のスライドを挿入します。
        //      位置はベースライン隣接点で判定（サマリーズームの有無に依存しない）。
        // =========================================================
        public bool CheckTask_1_1_01()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null)
                {
                    Debug.WriteLine("[Task1-1] COM: ActivePresentation is null");
                    return Miss(PowerPointScoreExplanation.UnavailableText);
                }

                string baselineSource;
                if (!TryGetTask1_1Baseline(pres, out List<int> baselineSlideIds, out List<string> baselineSlideNames, out baselineSource))
                {
                    Debug.WriteLine("[Task1-1] COM: FAIL baseline not available (Initial/snapshot)");
                    return Miss(PowerPointScoreExplanation.UnavailableText);
                }

                int baselineCount = baselineSlideIds != null ? baselineSlideIds.Count : baselineSlideNames.Count;
                Debug.WriteLine($"[Task1-1] COM: baselineSource={baselineSource} baselineCount={baselineCount}");
                if (baselineSlideIds != null)
                    Debug.WriteLine($"[Task1-1] COM: baselineIds=[{string.Join(",", baselineSlideIds)}]");

                Slides slides = null;
                try
                {
                    slides = pres.Slides;
                    int actualCount = slides?.Count ?? -1;
                    Debug.WriteLine($"[Task1-1] COM: actualSlideCount={actualCount}");
                    if (slides == null || actualCount < baselineCount + 1)
                    {
                        Debug.WriteLine($"[Task1-1] COM: FAIL slide count too small baseline+1={baselineCount + 1} actual={actualCount}");
                        return Miss("スライド4の位置に「テーブルスライド」が挿入されていません。");
                    }

                    HashSet<int> baselineIdSet = baselineSlideIds != null
                        ? new HashSet<int>(baselineSlideIds)
                        : null;
                    int tableIndex;
                    string layoutName;
                    if (!TryFindInsertedTableSlideIndex(slides, baselineIdSet, out tableIndex, out layoutName))
                    {
                        Debug.WriteLine("[Task1-1] COM: FAIL inserted table layout slide not found");
                        return Miss("スライド4の位置に新しい「テーブルスライド」が挿入されていません。");
                    }
                    Debug.WriteLine($"[Task1-1] COM: tableSlide[{tableIndex}] layout=\"{layoutName ?? ""}\"");

                    if (!IsTableLayoutName(layoutName))
                    {
                        if (!string.IsNullOrWhiteSpace(layoutName))
                            return Miss($"スライド4のレイアウトが「{layoutName}」になっています。");
                        return Miss("スライド4のレイアウトが「テーブルスライド」になっていません。");
                    }

                    int beforeBaselinePos = Task1_1InsertAt - 1; // 元スライド3
                    int afterBaselinePos = Task1_1InsertAt;      // 元スライド4
                    int beforeIndex = -1;
                    int afterIndex = -1;
                    bool neighborsOk = baselineSlideIds != null
                        ? TryFindBaselineSlideIndexById(slides, baselineSlideIds[beforeBaselinePos - 1], out beforeIndex)
                          && TryFindBaselineSlideIndexById(slides, baselineSlideIds[afterBaselinePos - 1], out afterIndex)
                        : TryFindBaselineSlideIndexByName(slides, baselineSlideNames[beforeBaselinePos - 1], out beforeIndex)
                          && TryFindBaselineSlideIndexByName(slides, baselineSlideNames[afterBaselinePos - 1], out afterIndex);

                    if (!neighborsOk)
                    {
                        Debug.WriteLine("[Task1-1] COM: FAIL baseline neighbor slides not found");
                        return Miss("スライド4の位置に「テーブルスライド」が正しく挿入されていません。");
                    }

                    bool positionOk = tableIndex == beforeIndex + 1 && afterIndex == tableIndex + 1;
                    Debug.WriteLine($"[Task1-1] COM: neighbors before={beforeIndex} table={tableIndex} after={afterIndex} result={(positionOk ? "PASS" : "FAIL")}");
                    if (!positionOk)
                        return Miss("スライド4の位置に「テーブルスライド」が正しく挿入されていません。");

                    Debug.WriteLine("[Task1-1] CheckTask_1_1_01: result=PASS");
                    return true;
                }
                finally
                {
                    if (slides != null) { try { Marshal.ReleaseComObject(slides); } catch { } }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[Task1-1] COM: exception " + ex.Message);
                return Miss(PowerPointScoreExplanation.UnavailableText);
            }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        private static bool TryGetTask1_1Baseline(
            Presentation pres,
            out List<int> baselineSlideIds,
            out List<string> baselineSlideNames,
            out string baselineSource)
        {
            baselineSlideIds = null;
            baselineSlideNames = null;
            baselineSource = null;

            string activePath = null;
            try { activePath = pres.FullName; } catch { }
            Debug.WriteLine($"[Task1-1] COM: activePath=\"{activePath ?? ""}\"");

            string initialPath;
            if (PowerPointCheckerCommon.TryResolveInitialPptxPath(activePath, out initialPath)
                && PptxSlideBaselineReader.TryReadOrderedSlideIds(initialPath, out baselineSlideIds))
            {
                baselineSource = "Initial:" + initialPath;
                return true;
            }

            Debug.WriteLine($"[Task1-1] COM: Initial baseline unavailable (resolved=\"{initialPath ?? ""}\")");

            PPLogReader.PPTaskSnapshotData snapshot;
            if (PPLogReader.TryLoadTaskSnapshot(1, 1, out snapshot)
                && snapshot.SlideNames != null
                && snapshot.SlideNames.Count == snapshot.SlidesCount
                && snapshot.SlidesCount >= 3)
            {
                baselineSlideNames = snapshot.SlideNames;
                baselineSource = $"Snapshot:SlidesCount={snapshot.SlidesCount}";
                return true;
            }

            Debug.WriteLine("[Task1-1] COM: snapshot baseline unavailable (missing, ID mismatch, or invalid)");
            return false;
        }

        private static bool IsTableLayoutName(string layoutName)
        {
            if (string.IsNullOrWhiteSpace(layoutName)) return false;
            return layoutName.IndexOf("テーブルスライド", StringComparison.OrdinalIgnoreCase) >= 0
                || layoutName.IndexOf("表スライド", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool TryGetSlideLayoutName(Slide slide, out string layoutName)
        {
            layoutName = null;
            if (slide == null) return false;
            CustomLayout layout = null;
            try
            {
                layout = slide.CustomLayout;
                if (layout == null) return false;
                layoutName = layout.Name ?? "";
                return true;
            }
            catch
            {
                return false;
            }
            finally
            {
                if (layout != null) { try { Marshal.ReleaseComObject(layout); } catch { } }
            }
        }

        /// <summary>
        /// ベースラインにない「テーブルスライド」レイアウトを探す。見つからなければ最初のテーブルレイアウト。
        /// </summary>
        private static bool TryFindInsertedTableSlideIndex(
            Slides slides,
            HashSet<int> baselineIdSet,
            out int tableIndex,
            out string layoutName)
        {
            tableIndex = -1;
            layoutName = null;
            if (slides == null) return false;

            int fallbackIndex = -1;
            string fallbackLayout = null;
            int count = slides.Count;
            for (int i = 1; i <= count; i++)
            {
                Slide slide = null;
                try
                {
                    slide = slides[i];
                    string name;
                    if (!TryGetSlideLayoutName(slide, out name) || !IsTableLayoutName(name))
                        continue;

                    int slideId;
                    bool isNew = baselineIdSet == null
                        || (TryGetSlideId(slide, out slideId) && !baselineIdSet.Contains(slideId));
                    if (isNew)
                    {
                        tableIndex = i;
                        layoutName = name;
                        return true;
                    }

                    if (fallbackIndex < 0)
                    {
                        fallbackIndex = i;
                        fallbackLayout = name;
                    }
                }
                finally
                {
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }

            if (fallbackIndex > 0)
            {
                tableIndex = fallbackIndex;
                layoutName = fallbackLayout;
                return true;
            }
            return false;
        }

        private static bool TryFindBaselineSlideIndexById(Slides slides, int expectedId, out int index)
        {
            index = -1;
            if (slides == null) return false;
            for (int i = 1; i <= slides.Count; i++)
            {
                Slide slide = null;
                try
                {
                    slide = slides[i];
                    int slideId;
                    if (TryGetSlideId(slide, out slideId) && slideId == expectedId)
                    {
                        index = i;
                        return true;
                    }
                }
                finally
                {
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            return false;
        }

        private static bool TryFindBaselineSlideIndexByName(Slides slides, string expectedName, out int index)
        {
            index = -1;
            if (slides == null || expectedName == null) return false;
            for (int i = 1; i <= slides.Count; i++)
            {
                Slide slide = null;
                try
                {
                    slide = slides[i];
                    string slideName;
                    if (TryGetSlideName(slide, out slideName)
                        && string.Equals(slideName, expectedName, StringComparison.Ordinal))
                    {
                        index = i;
                        return true;
                    }
                }
                finally
                {
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            return false;
        }

        /// <summary>1-2用: 挿入されたテーブルスライドを取得（呼び出し元で Release）。</summary>
        private static Slide TryGetInsertedTableSlide(Presentation pres)
        {
            if (pres == null) return null;
            List<int> baselineSlideIds;
            List<string> baselineSlideNames;
            string baselineSource;
            HashSet<int> baselineIdSet = null;
            if (TryGetTask1_1Baseline(pres, out baselineSlideIds, out baselineSlideNames, out baselineSource)
                && baselineSlideIds != null)
            {
                baselineIdSet = new HashSet<int>(baselineSlideIds);
            }

            Slides slides = null;
            try
            {
                slides = pres.Slides;
                int tableIndex;
                string layoutName;
                if (!TryFindInsertedTableSlideIndex(slides, baselineIdSet, out tableIndex, out layoutName))
                    return null;
                return slides[tableIndex];
            }
            catch
            {
                return null;
            }
            finally
            {
                if (slides != null) { try { Marshal.ReleaseComObject(slides); } catch { } }
            }
        }

        private static bool TryGetSlideId(Slide slide, out int slideId)
        {
            slideId = 0;
            try
            {
                slideId = slide.SlideID;
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static bool TryGetSlideName(Slide slide, out string slideName)
        {
            slideName = null;
            try
            {
                slideName = slide.Name ?? "";
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>1-3: テキスト１スライド上で文字入力対象となりうるプレースホルダーか（タイトル・フッター等は除外）。</summary>
        private static bool IsTask1_3TextPlaceholderCandidate(PptShape sh)
        {
            if (sh == null) return false;
            if (sh.HasTextFrame != MsoTriState.msoTrue) return false;
            if (sh.Type != MsoShapeType.msoPlaceholder) return false;

            PlaceholderFormat pf = null;
            try
            {
                pf = sh.PlaceholderFormat;
                if (pf == null) return false;
                var pt = (PpPlaceholderType)pf.Type;
                if (IsTask1_3ExcludedPlaceholder(pt) || IsTask1_3TitlePlaceholder(pt))
                    return false;
                return IsTask1_3ContentPlaceholderType(pt);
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

        private static bool IsTask1_3ExcludedPlaceholder(PpPlaceholderType pt)
        {
            return pt == PpPlaceholderType.ppPlaceholderFooter
                || pt == PpPlaceholderType.ppPlaceholderDate
                || pt == PpPlaceholderType.ppPlaceholderSlideNumber
                || pt == PpPlaceholderType.ppPlaceholderHeader;
        }

        private static bool IsTask1_3TitlePlaceholder(PpPlaceholderType pt)
        {
            return pt == PpPlaceholderType.ppPlaceholderTitle
                || pt == PpPlaceholderType.ppPlaceholderCenterTitle
                || pt == PpPlaceholderType.ppPlaceholderVerticalTitle;
        }

        private static bool IsTask1_3ContentPlaceholderType(PpPlaceholderType pt)
        {
            return pt == PpPlaceholderType.ppPlaceholderBody
                || pt == PpPlaceholderType.ppPlaceholderVerticalBody
                || pt == PpPlaceholderType.ppPlaceholderSubtitle;
        }

        private static bool ShapeContainsText(PptShape sh, string searchText)
        {
            if (sh == null || string.IsNullOrEmpty(searchText)) return false;
            try
            {
                string text = TryGetShapePlainText(sh) ?? "";
                return text.IndexOf(searchText, StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch
            {
                return false;
            }
        }

        private static string TryGetShapePlainText(PptShape sh)
        {
            if (sh == null) return null;
            try
            {
                if (sh.HasTextFrame != MsoTriState.msoTrue) return null;
                var tf = (Microsoft.Office.Interop.PowerPoint.TextFrame)sh.TextFrame;
                return tf?.TextRange?.Text;
            }
            catch
            {
                return null;
            }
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

        // =========================================================
        // 1-2: スライド4（挿入したテーブルスライド）を非表示にします。
        // =========================================================
        public bool CheckTask_1_1_02()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = TryGetInsertedTableSlide(pres);
                    if (slide == null)
                        return Miss("スライド4（テーブルスライド）が見つかりません。");
                    try
                    {
                        if (slide.SlideShowTransition.Hidden == MsoTriState.msoTrue)
                            return true;
                        return Miss("スライド4が非表示になっていません。");
                    }
                    catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                }
                finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        // =========================================================
        // 1-3: スライド5のレイアウトを「テキスト１スライド」に変更します。
        //       上側プレースホルダーに「英語教育を始めたばかりのケース」と入力。
        // =========================================================
        public bool CheckTask_1_1_03()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                CustomLayout layout = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByTitlePlaceholderContains(pres, TitleKeyTask1_3);
                    if (slide == null)
                        return Miss("「取得する資格」のスライドが見つかりません。");

                    // レイアウト名チェック
                    bool layoutOk = false;
                    string layoutName = "";
                    try
                    {
                        layout = slide.CustomLayout;
                        if (layout != null)
                        {
                            layoutName = layout.Name ?? "";
                            layoutOk = layoutName.IndexOf("テキスト１スライド", StringComparison.OrdinalIgnoreCase) >= 0
                                    || layoutName.IndexOf("テキスト1スライド", StringComparison.OrdinalIgnoreCase) >= 0
                                    || layoutName.IndexOf("テキスト スライド", StringComparison.OrdinalIgnoreCase) >= 0;
                        }
                    }
                    catch { }
                    finally { if (layout != null) { try { Marshal.ReleaseComObject(layout); } catch { } layout = null; } }

                    // 上側プレースホルダー（本文系・Top 最小）に指定文字列があること
                    const string requiredText = "英語教育を始めたばかりのケース";
                    bool textOk = false;
                    string actualUpperText = null;
                    bool foundUpperPlaceholder = false;
                    PptShapes shapes = null;
                    PptShape upperPlaceholder = null;
                    try
                    {
                        shapes = slide.Shapes;
                        if (shapes != null)
                        {
                            float minTop = float.MaxValue;
                            for (int i = 1; i <= shapes.Count; i++)
                            {
                                PptShape sh = null;
                                try
                                {
                                    sh = shapes[i];
                                    if (!IsTask1_3TextPlaceholderCandidate(sh)) continue;
                                    float top = (float)sh.Top;
                                    if (top < minTop)
                                    {
                                        if (upperPlaceholder != null)
                                        {
                                            try { Marshal.ReleaseComObject(upperPlaceholder); } catch { }
                                        }
                                        upperPlaceholder = sh;
                                        sh = null;
                                        minTop = top;
                                    }
                                }
                                catch { }
                                finally
                                {
                                    if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                                }
                            }
                            if (upperPlaceholder != null)
                            {
                                foundUpperPlaceholder = true;
                                actualUpperText = TryGetShapePlainText(upperPlaceholder);
                                textOk = ShapeContainsText(upperPlaceholder, requiredText);
                            }
                        }
                    }
                    finally
                    {
                        if (upperPlaceholder != null) { try { Marshal.ReleaseComObject(upperPlaceholder); } catch { } }
                        if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
                    }

                    if (layoutOk && textOk)
                        return true;

                    if (!layoutOk)
                    {
                        if (!string.IsNullOrWhiteSpace(layoutName))
                            PowerPointScoreExplanation.Note($"「取得する資格」のレイアウトが「{layoutName}」になっています。");
                        else
                            PowerPointScoreExplanation.Note("「取得する資格」のレイアウトが「テキスト１スライド」になっていません。");
                    }
                    if (!textOk)
                    {
                        string display = NormalizeShapeTextForStudent(actualUpperText);
                        if (foundUpperPlaceholder && !string.IsNullOrWhiteSpace(display))
                            PowerPointScoreExplanation.Note($"上側のプレースホルダーが「{display}」になっています。");
                        else
                            PowerPointScoreExplanation.Note("上側のプレースホルダーに「英語教育を始めたばかりのケース」が入力されていません。");
                    }
                    return false;
                }
                finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        // =========================================================
        // 1-4: スライド6の箇条書きを2段組みに変更します。
        // =========================================================
        public bool CheckTask_1_1_04()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByTitlePlaceholderContains(pres, TitleKeyTask1_4);
                    if (slide == null)
                        return Miss("「募集要項」のスライドが見つかりません。");
                    PptShapes shapes = null;
                    try
                    {
                        shapes = slide.Shapes;
                        if (shapes == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);

                        // Project1 の1-4対象は Body プレースホルダーではなくテキストボックス。
                        // 「募集人員」を含む枠を最優先し、次に箇条書き付きの非タイトル枠。
                        // 段数はカテゴリ内最大（タイトル等の1段で本命を潰さない）。
                        const string listMarker = "募集人員";
                        int? markerColumns = null;
                        int? bulletColumns = null;
                        int? otherColumns = null;
                        int count = shapes.Count;
                        for (int i = 1; i <= count; i++)
                        {
                            PptShape sh = null;
                            try
                            {
                                sh = shapes[i];
                                if (sh.HasTextFrame != MsoTriState.msoTrue) continue;
                                if (IsTask1_4TitleShape(sh)) continue;
                                try
                                {
                                    var tf2 = sh.TextFrame2;
                                    if (tf2 == null) continue;
                                    var col = tf2.Column;
                                    if (col == null) continue;
                                    int columns = col.Number;
                                    if (columns <= 0) continue;

                                    if (ShapeContainsText(sh, listMarker))
                                    {
                                        if (!markerColumns.HasValue || columns > markerColumns.Value)
                                            markerColumns = columns;
                                    }
                                    else if (ShapeHasBulletParagraph(sh))
                                    {
                                        if (!bulletColumns.HasValue || columns > bulletColumns.Value)
                                            bulletColumns = columns;
                                    }
                                    else if (!otherColumns.HasValue || columns > otherColumns.Value)
                                    {
                                        otherColumns = columns;
                                    }
                                }
                                catch { }
                            }
                            finally { if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } } }
                        }

                        int? observed = markerColumns ?? bulletColumns ?? otherColumns;
                        if (observed.HasValue && observed.Value == 2)
                            return true;
                        if (observed.HasValue && observed.Value > 0)
                            return Miss($"「募集要項」の箇条書きが「{observed.Value}」段組みになっています。");
                        return Miss("「募集要項」の箇条書きが2段組みになっていません。");
                    }
                    finally { if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } } }
                }
                finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>1-4: タイトル枠は段組み判定から除外する。</summary>
        private static bool IsTask1_4TitleShape(PptShape sh)
        {
            if (sh == null) return false;
            try
            {
                if (sh.Type != MsoShapeType.msoPlaceholder) return false;
                PlaceholderFormat pf = null;
                try
                {
                    pf = sh.PlaceholderFormat;
                    if (pf == null) return false;
                    return IsTask1_3TitlePlaceholder((PpPlaceholderType)pf.Type);
                }
                finally
                {
                    if (pf != null) { try { Marshal.ReleaseComObject(pf); } catch { } }
                }
            }
            catch
            {
                return false;
            }
        }

        /// <summary>1-5: 箇条書き用コンテンツプレースホルダーか（Body/Object、タイトル・フッター等は除外）。</summary>
        private static bool IsTask1_5BulletListPlaceholder(PptShape sh)
        {
            if (sh == null) return false;
            if (sh.HasTextFrame != MsoTriState.msoTrue) return false;
            if (sh.Type != MsoShapeType.msoPlaceholder) return false;

            PlaceholderFormat pf = null;
            try
            {
                pf = sh.PlaceholderFormat;
                if (pf == null) return false;
                var pt = (PpPlaceholderType)pf.Type;
                if (IsTask1_3ExcludedPlaceholder(pt) || IsTask1_3TitlePlaceholder(pt))
                    return false;
                return pt == PpPlaceholderType.ppPlaceholderBody
                    || pt == PpPlaceholderType.ppPlaceholderVerticalBody
                    || pt == PpPlaceholderType.ppPlaceholderObject;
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

        /// <summary>1-5: 箇条書き書式が付いた段落を含むか。</summary>
        private static bool ShapeHasBulletParagraph(PptShape sh)
        {
            if (sh == null) return false;
            Microsoft.Office.Interop.PowerPoint.TextRange tr = null;
            try
            {
                var tf = (Microsoft.Office.Interop.PowerPoint.TextFrame)sh.TextFrame;
                if (tf == null) return false;
                tr = tf.TextRange;
                if (tr == null) return false;

                int paraCount = tr.Paragraphs().Count;
                for (int i = 1; i <= paraCount; i++)
                {
                    Microsoft.Office.Interop.PowerPoint.TextRange para = null;
                    try
                    {
                        para = tr.Paragraphs(i, 1);
                        if (para?.ParagraphFormat?.Bullet == null) continue;
                        if (para.ParagraphFormat.Bullet.Type != PpBulletType.ppBulletNone)
                            return true;
                    }
                    catch { }
                    finally
                    {
                        if (para != null) { try { Marshal.ReleaseComObject(para); } catch { } }
                    }
                }
                return false;
            }
            catch
            {
                return false;
            }
        }

        // =========================================================
        // 1-5: スライド8の箇条書きのプレースホルダーの文字の間隔を広げます。幅を「4pt」にします。
        // =========================================================
        public bool CheckTask_1_1_05()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByTitlePlaceholderContains(pres, TitleKeyTask1_5_6);
                    if (slide == null)
                        return Miss("「教育理念のまとめ」のスライドが見つかりません。");
                    PptShapes shapes = null;
                    float? foundSpacing = null;
                    try
                    {
                        shapes = slide.Shapes;
                        if (shapes == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);
                        for (int i = 1; i <= shapes.Count; i++)
                        {
                            PptShape sh = null;
                            try
                            {
                                sh = shapes[i];
                                if (!IsTask1_5BulletListPlaceholder(sh)) continue;
                                if (!ShapeHasBulletParagraph(sh)) continue;
                                try
                                {
                                    var tf = (Microsoft.Office.Interop.PowerPoint.TextFrame)sh.TextFrame;
                                    if (tf == null) continue;
                                    var tr = tf.TextRange;
                                    if (tr == null) continue;
                                    if (string.IsNullOrWhiteSpace(tr.Text)) continue;
                                    try
                                    {
                                        dynamic tr2 = sh.TextFrame2?.TextRange;
                                        if (tr2 != null)
                                        {
                                            try
                                            {
                                                float spacing = (float)tr2.Font.Spacing;
                                                foundSpacing = spacing;
                                                if (Math.Abs(spacing - 4.0f) < 0.5f) return true;
                                            }
                                            catch { }
                                        }
                                    }
                                    catch { }
                                }
                                catch { }
                            }
                            finally { if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } } }
                        }
                        if (foundSpacing.HasValue)
                            return Miss($"「教育理念のまとめ」の文字間隔が「{foundSpacing.Value:0.#}」ptになっています。");
                        return Miss("「教育理念のまとめ」の文字間隔が「4」ptになっていません。");
                    }
                    finally { if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } } }
                }
                finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        // =========================================================
        // 1-6: スライド8にセクションを追加します。セクション名は「まとめ」にします。
        // =========================================================
        public bool CheckTask_1_1_06()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                SectionProperties sectionProps = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByTitlePlaceholderContains(pres, TitleKeyTask1_5_6);
                    if (slide == null)
                        return Miss("「教育理念のまとめ」のスライドが見つかりません。");
                    try
                    {
                        sectionProps = pres.SectionProperties;
                        if (sectionProps == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);
                        int sectionIndex = (int)slide.sectionIndex;
                        if (sectionIndex < 1)
                            return Miss("「教育理念のまとめ」にセクションが追加されていません。");
                        string name = sectionProps.Name(sectionIndex) ?? "";
                        if (name.IndexOf("まとめ", StringComparison.OrdinalIgnoreCase) >= 0)
                            return true;
                        if (string.IsNullOrWhiteSpace(name))
                            return Miss("「教育理念のまとめ」のセクション名が「まとめ」になっていません。");
                        return Miss($"「教育理念のまとめ」のセクション名が「{name}」になっています。");
                    }
                    catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                }
                finally
                {
                    if (sectionProps != null) { try { Marshal.ReleaseComObject(sectionProps); } catch { } }
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        // =========================================================
        // 1-7: スライド1のセクション名を「はじめに」とします。
        // =========================================================
        public bool CheckTask_1_1_07()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                SectionProperties sectionProps = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 1);
                    if (slide == null)
                        return Miss("スライド1が見つかりません。");
                    try
                    {
                        sectionProps = pres.SectionProperties;
                        if (sectionProps == null)
                            return Miss(PowerPointScoreExplanation.UnavailableText);
                        int sectionIndex = (int)slide.sectionIndex;
                        if (sectionIndex < 1)
                            return Miss("スライド1のセクション名が「はじめに」になっていません。");
                        string name = sectionProps.Name(sectionIndex) ?? "";
                        if (name.IndexOf("はじめに", StringComparison.OrdinalIgnoreCase) >= 0)
                            return true;
                        if (string.IsNullOrWhiteSpace(name))
                            return Miss("スライド1のセクション名が「はじめに」になっていません。");
                        return Miss($"スライド1のセクション名が「{name}」になっています。");
                    }
                    catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                }
                finally
                {
                    if (sectionProps != null) { try { Marshal.ReleaseComObject(sectionProps); } catch { } }
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        // =========================================================
        // 1-8: サマリーズームスライドを挿入します。
        //       スライド1の後ろ（スライド2）にタイトル「ご提案のポイント」のサマリーズームを挿入。
        //       リンク先は「1.教育理念」「4.募集要項」の2件のみ。スライド1・8へのリンクは不可。
        //       COM（タイトル・ズーム図形）と Open XML（リンク先タイトル・禁止スライド）の両方で検証。
        // =========================================================
        public bool CheckTask_1_1_08()
        {
            const int summaryZoomSlideNumber = 2;
            const string linkTitle1 = "1.教育理念";
            const string linkTitle2 = "4.募集要項";

            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                bool slideExists;
                bool hasZoomShape;
                bool titleOk;
                if (!TryInspectSummaryZoomSlideCom(
                    pres,
                    summaryZoomSlideNumber,
                    TitleKeySummaryZoom,
                    out slideExists,
                    out hasZoomShape,
                    out titleOk))
                {
                    return Miss(PowerPointScoreExplanation.UnavailableText);
                }

                if (!slideExists)
                    return Miss("スライド1の後ろにサマリーズームスライドが挿入されていません。");

                if (!hasZoomShape)
                    PowerPointScoreExplanation.Note("スライド1の後ろにサマリーズームスライドが挿入されていません。");

                // タイトル NG でもズーム図形があればリンク先も続けて検査し、理由を同時に出す
                bool linksOk = true;
                if (hasZoomShape)
                {
                    int forbiddenSummaryIndex = summaryZoomSlideNumber;
                    Slide summarySlide = null;
                    try
                    {
                        summarySlide = PowerPointCheckerCommon.GetSlideByTitlePlaceholderContains(pres, TitleKeyTask1_5_6);
                        if (summarySlide != null)
                            forbiddenSummaryIndex = summarySlide.SlideIndex;
                    }
                    finally
                    {
                        if (summarySlide != null) { try { Marshal.ReleaseComObject(summarySlide); } catch { } }
                    }
                    var forbiddenLinkIndices = new[] { 1, forbiddenSummaryIndex };

                    List<string> actualLinkTitles;
                    linksOk = TryValidateSummaryZoomOpenXml(
                        pres,
                        summaryZoomSlideNumber,
                        linkTitle1,
                        linkTitle2,
                        forbiddenLinkIndices,
                        out actualLinkTitles);
                    if (!linksOk)
                        NoteSummaryZoomLinkFail(actualLinkTitles, linkTitle1, linkTitle2);
                }

                return hasZoomShape && titleOk && linksOk;
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>
        /// スライド2のサマリーズーム（図形・タイトル）を検査し、失敗理由を Note する。
        /// 呼び出し側でリンク検査を続けるため、タイトル NG でも例外時以外は true を返す（結果は out）。
        /// </summary>
        private static bool TryInspectSummaryZoomSlideCom(
            Presentation pres,
            int summaryZoomSlideNumber,
            string summaryTitle,
            out bool slideExists,
            out bool hasZoomShape,
            out bool titleOk)
        {
            slideExists = false;
            hasZoomShape = false;
            titleOk = false;
            Slide slide = null;
            try
            {
                slide = PowerPointCheckerCommon.GetSlideByNumber(pres, summaryZoomSlideNumber);
                if (slide == null)
                    return true;

                slideExists = true;
                PptShapes shapes = null;
                try
                {
                    shapes = slide.Shapes;
                    if (shapes == null)
                        return false;

                    string titlePlaceholderText = null;
                    string fallbackText = null;
                    const int msoZoom = 21;

                    for (int i = 1; i <= shapes.Count; i++)
                    {
                        PptShape sh = null;
                        try
                        {
                            sh = shapes[i];
                            string shapeName = "";
                            string shapeAlt = "";
                            int shapeType = (int)sh.Type;
                            try { shapeName = sh.Name ?? ""; } catch { }
                            try { shapeAlt = sh.AlternativeText ?? ""; } catch { }

                            bool shapeIsZoom = shapeType == msoZoom
                                || shapeName.IndexOf("Zoom", StringComparison.OrdinalIgnoreCase) >= 0
                                || shapeName.IndexOf("ズーム", StringComparison.OrdinalIgnoreCase) >= 0
                                || shapeName.IndexOf("Summary", StringComparison.OrdinalIgnoreCase) >= 0
                                || shapeAlt.IndexOf("Zoom", StringComparison.OrdinalIgnoreCase) >= 0
                                || shapeAlt.IndexOf("ズーム", StringComparison.OrdinalIgnoreCase) >= 0;
                            if (shapeIsZoom)
                                hasZoomShape = true;

                            if (sh.HasTextFrame != MsoTriState.msoTrue)
                                continue;

                            string text = TryGetShapePlainText(sh) ?? "";
                            if (text.IndexOf(summaryTitle, StringComparison.OrdinalIgnoreCase) >= 0)
                                titleOk = true;

                            if (IsTask1_3TitlePlaceholderShape(sh))
                            {
                                if (titlePlaceholderText == null)
                                    titlePlaceholderText = text;
                            }
                            else if (!shapeIsZoom && fallbackText == null && !string.IsNullOrWhiteSpace(text))
                            {
                                fallbackText = text;
                            }
                        }
                        catch { }
                        finally { if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } } }
                    }

                    if (!titleOk)
                    {
                        string raw = titlePlaceholderText ?? fallbackText;
                        string display = NormalizeShapeTextForStudent(raw);
                        if (!string.IsNullOrWhiteSpace(display))
                            PowerPointScoreExplanation.Note($"サマリーズームのタイトルが「{display}」になっています。");
                        else
                            PowerPointScoreExplanation.Note("サマリーズームのタイトルが入力されていません。");
                    }

                    return true;
                }
                finally { if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } } }
            }
            catch
            {
                return false;
            }
            finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
        }

        private static bool IsTask1_3TitlePlaceholderShape(PptShape sh)
        {
            if (sh == null) return false;
            try
            {
                if (sh.Type != MsoShapeType.msoPlaceholder) return false;
                PlaceholderFormat pf = null;
                try
                {
                    pf = sh.PlaceholderFormat;
                    if (pf == null) return false;
                    return IsTask1_3TitlePlaceholder((PpPlaceholderType)pf.Type);
                }
                finally
                {
                    if (pf != null) { try { Marshal.ReleaseComObject(pf); } catch { } }
                }
            }
            catch
            {
                return false;
            }
        }

        private static void NoteSummaryZoomLinkFail(IList<string> actualLinkTitles, string linkTitle1, string linkTitle2)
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
                        "サマリーズームのリンク先が" + string.Join("、", parts) + "になっています。");
                    return;
                }
            }

            PowerPointScoreExplanation.Note(
                "サマリーズームのリンク先が「" + linkTitle1 + "」「" + linkTitle2 + "」のみになっていません。");
        }

        private static bool TryValidateSummaryZoomOpenXml(
            Presentation pres,
            int summaryZoomSlideNumber,
            string linkTitle1,
            string linkTitle2,
            int[] forbiddenLinkIndices,
            out List<string> actualLinkTitles)
        {
            actualLinkTitles = null;
            string originalPptxPath = null;
            try { originalPptxPath = pres.FullName; } catch { }

            string validationPptxPath = null;
            string tempPptxPath = null;
            try
            {
                tempPptxPath = Path.Combine(Path.GetTempPath(), "Mosapp_1_8_" + Guid.NewGuid().ToString("N") + ".pptx");
                try
                {
                    pres.SaveCopyAs(
                        tempPptxPath,
                        PpSaveAsFileType.ppSaveAsOpenXMLPresentation,
                        MsoTriState.msoFalse);
                    if (File.Exists(tempPptxPath))
                        validationPptxPath = tempPptxPath;
                }
                catch { }

                if (string.IsNullOrWhiteSpace(validationPptxPath))
                {
                    if (string.IsNullOrWhiteSpace(originalPptxPath) || !File.Exists(originalPptxPath))
                        return false;
                    if (!originalPptxPath.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase))
                        return false;
                    validationPptxPath = originalPptxPath;
                }

                return PptxSlideZoomLinkReader.TryValidateSummaryZoomTargetTitles(
                    validationPptxPath,
                    summaryZoomSlideNumber,
                    linkTitle1,
                    linkTitle2,
                    forbiddenLinkIndices,
                    out _,
                    out actualLinkTitles);
            }
            finally
            {
                if (!string.IsNullOrWhiteSpace(tempPptxPath))
                {
                    try { if (File.Exists(tempPptxPath)) File.Delete(tempPptxPath); } catch { }
                }
            }
        }
    }
}
