using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.PowerPoint;
using PptShape = Microsoft.Office.Interop.PowerPoint.Shape;
using Libraries;

namespace Libraries.Group1
{
    /// <summary>プロジェクト7（P7-1〜P7-5）。Phase B でタスク単位に Legacy 移植。</summary>
    public class PowerPointChecker1_7
    {
        private const string ExpectedHyperlinkAddressP7_2 = "https://rabbitway.jp/";
        private const string ExpectedHyperlinkTextP7_2 = "情報学習支援";

        private static bool Miss(string reason)
        {
            PowerPointScoreExplanation.Note(reason);
            return false;
        }

        /// <summary>P7-1: スライド1にコメント「情報発信の責任を考える」（旧6-1、文言差分）。</summary>
        public bool CheckTask_1_7_01()
        {
            const string expectedComment = "情報発信の責任を考える";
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
                    Comments comments = null;
                    try
                    {
                        comments = slide.Comments;
                        if (comments == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                        int count = comments.Count;
                        string firstWrongComment = null;
                        for (int i = 1; i <= count; i++)
                        {
                            Comment cmt = null;
                            try
                            {
                                cmt = comments[i];
                                if (cmt == null) continue;
                                string text = null;
                                try { text = cmt.Text ?? ""; } catch { }
                                if (string.IsNullOrWhiteSpace(text))
                                    continue;
                                if (text.IndexOf(expectedComment, StringComparison.OrdinalIgnoreCase) >= 0)
                                    return true;
                                if (firstWrongComment == null)
                                    firstWrongComment = text.Trim();
                            }
                            finally
                            {
                                if (cmt != null) { try { Marshal.ReleaseComObject(cmt); } catch { } }
                            }
                        }
                        if (firstWrongComment != null)
                            return Miss("コメントが「" + firstWrongComment + "」となっています。");
                        return Miss("スライド1にコメント「情報発信の責任を考える」が挿入されていません。");
                    }
                    finally
                    {
                        if (comments != null) { try { Marshal.ReleaseComObject(comments); } catch { } }
                    }
                }
                finally
                {
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>P7-2: スライド1「情報学習支援」に https://rabbitway.jp/ のハイパーリンク（旧9-6、文言・URL差分）。</summary>
        public bool CheckTask_1_7_02()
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
                    PptShape shape = null;
                    try
                    {
                        shape = PowerPointCheckerCommon.FindShapeWithText(slide, ExpectedHyperlinkTextP7_2);
                        if (shape == null)
                            return Miss("スライド1に「情報学習支援」が見つかりません。");

                        TextFrame tf = null;
                        try
                        {
                            tf = shape.TextFrame;
                            if (tf == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                            TextRange tr = null;
                            try
                            {
                                tr = tf.TextRange;
                                if (tr == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                                string foundAddress;
                                if (TryGetHyperlinkAddressOnTextRange(tr, out foundAddress)
                                    || TryGetHyperlinkAddressOnRunsContainingText(
                                        tr, ExpectedHyperlinkTextP7_2, out foundAddress))
                                {
                                    if (HyperlinkAddressMatches(foundAddress, ExpectedHyperlinkAddressP7_2))
                                        return true;
                                    string shown = string.IsNullOrWhiteSpace(foundAddress)
                                        ? "(空)"
                                        : foundAddress.Trim();
                                    return Miss("ハイパーリンクのアドレスが「" + shown + "」となっています。");
                                }

                                return Miss("「情報学習支援」にハイパーリンクが設定されていません。");
                            }
                            finally
                            {
                                if (tr != null) { try { Marshal.ReleaseComObject(tr); } catch { } }
                            }
                        }
                        finally
                        {
                            if (tf != null) { try { Marshal.ReleaseComObject(tf); } catch { } }
                        }
                    }
                    finally
                    {
                        if (shape != null) { try { Marshal.ReleaseComObject(shape); } catch { } }
                    }
                }
                finally
                {
                    if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        private static bool TryGetHyperlinkAddressOnRunsContainingText(
            TextRange tr, string expectedText, out string address)
        {
            address = null;
            if (tr == null || string.IsNullOrEmpty(expectedText)) return false;

            int maxRunIndex = 256;
            try
            {
                int textLen = tr.Length;
                if (textLen > 0 && textLen < maxRunIndex)
                    maxRunIndex = textLen;
            }
            catch { }

            for (int r = 1; r <= maxRunIndex; r++)
            {
                TextRange run = null;
                try
                {
                    try { run = tr.Runs(r, 1); }
                    catch { break; }
                    if (run == null) break;

                    string runText = null;
                    try { runText = run.Text ?? ""; } catch { runText = ""; }
                    if (string.IsNullOrEmpty(runText)) break;

                    if (runText.IndexOf(expectedText, StringComparison.OrdinalIgnoreCase) >= 0
                        && TryGetHyperlinkAddressOnTextRange(run, out address))
                        return true;
                }
                finally
                {
                    if (run != null) { try { Marshal.ReleaseComObject(run); } catch { } }
                }
            }
            return false;
        }

        private static bool TryGetHyperlinkAddressOnTextRange(TextRange tr, out string address)
        {
            address = null;
            if (tr == null) return false;
            ActionSettings acts = null;
            try
            {
                acts = tr.ActionSettings;
                if (acts == null) return false;
                ActionSetting act = null;
                try
                {
                    act = acts[PpMouseActivation.ppMouseClick];
                    if (act == null) return false;
                    if (act.Action != PpActionType.ppActionHyperlink) return false;
                    Hyperlink hyp = null;
                    try
                    {
                        hyp = act.Hyperlink;
                        if (hyp == null) return false;
                        try { address = hyp.Address ?? ""; } catch { address = ""; }
                        return true;
                    }
                    finally
                    {
                        if (hyp != null) { try { Marshal.ReleaseComObject(hyp); } catch { } }
                    }
                }
                finally
                {
                    if (act != null) { try { Marshal.ReleaseComObject(act); } catch { } }
                }
            }
            finally
            {
                if (acts != null) { try { Marshal.ReleaseComObject(acts); } catch { } }
            }
        }

        private static bool HyperlinkAddressMatches(string address, string expected)
        {
            return string.Equals((address ?? "").Trim(), (expected ?? "").Trim(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// P7-3: スライド6の後ろに文書「まとめ」のアウトライン挿入。
        /// 最終状態（7枚目に「まとめ」）に加え、VSTO 証跡で挿入時点がスライド6直後であることを必須とする。
        /// </summary>
        public bool CheckTask_1_7_03()
        {
            const string expectedOutlineText = "まとめ";
            const int expectedSlideNumber = 7;
            bool hasInsertEvidence = PPLogReader.HasTask7_3InsertFromOutlineAfterSlide6();

            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                bool hasMatomeOnSlide7 = false;
                Slides slides = null;
                try
                {
                    slides = pres.Slides;
                    if (slides == null)
                        return Miss(PowerPointScoreExplanation.UnavailableText);

                    if (slides.Count >= expectedSlideNumber)
                    {
                        Slide slide7 = null;
                        try
                        {
                            slide7 = PowerPointCheckerCommon.GetSlideByNumber(pres, expectedSlideNumber);
                            if (slide7 != null)
                            {
                                PptShape sh = null;
                                try
                                {
                                    sh = PowerPointCheckerCommon.FindShapeWithText(slide7, expectedOutlineText);
                                    hasMatomeOnSlide7 = sh != null;
                                }
                                finally { if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } } }
                            }
                        }
                        finally { if (slide7 != null) { try { Marshal.ReleaseComObject(slide7); } catch { } } }
                    }
                }
                finally
                {
                    if (slides != null) { try { Marshal.ReleaseComObject(slides); } catch { } }
                }

                if (hasInsertEvidence && hasMatomeOnSlide7)
                    return true;

                if (!hasInsertEvidence)
                    PowerPointScoreExplanation.Note("スライド6の後ろに、文書「まとめ」のアウトラインを使ったスライドが挿入されていません。");
                if (!hasMatomeOnSlide7)
                    PowerPointScoreExplanation.Note("7枚目のスライドに「まとめ」がありません。");
                return false;
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>P7-4: フッターにスライド番号と rabbitway.jp。スライド2〜4必須・タイトル非表示（旧9-4、文言差分）。</summary>
        public bool CheckTask_1_7_04()
        {
            const string expectedFooterText = "rabbitway.jp";
            const int requiredLastSlide = 4;
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slides slides = null;
                try
                {
                    slides = pres.Slides;
                    if (slides == null || slides.Count < requiredLastSlide)
                        return Miss("必要なスライドが見つかりません。");

                    bool isSkipOnTitleEnabled = false;
                    try
                    {
                        if (pres.SlideMaster.HeadersFooters.DisplayOnTitleSlide == Microsoft.Office.Core.MsoTriState.msoFalse)
                            isSkipOnTitleEnabled = true;
                    }
                    catch { }

                    Slide slide1 = null;
                    try
                    {
                        slide1 = PowerPointCheckerCommon.GetSlideByNumber(pres, 1);
                        if (slide1 != null)
                        {
                            HeadersFooters hf1 = null;
                            try
                            {
                                hf1 = slide1.HeadersFooters;
                                if (hf1 != null)
                                {
                                    try
                                    {
                                        if (hf1.DisplayOnTitleSlide == Microsoft.Office.Core.MsoTriState.msoFalse)
                                            isSkipOnTitleEnabled = true;
                                    }
                                    catch { }
                                    bool footerVis = false;
                                    try { footerVis = (hf1.Footer.Visible == Microsoft.Office.Core.MsoTriState.msoTrue); } catch { }
                                    if (!footerVis) isSkipOnTitleEnabled = true;
                                }
                            }
                            finally { if (hf1 != null) { try { Marshal.ReleaseComObject(hf1); } catch { } } }
                        }
                    }
                    finally { if (slide1 != null) { try { Marshal.ReleaseComObject(slide1); } catch { } } }

                    bool missingFooterText = false;
                    bool wrongFooterText = false;
                    string firstWrongFooterText = null;
                    bool missingSlideNumber = false;
                    bool missingFooterVisible = false;
                    for (int slideNum = 2; slideNum <= requiredLastSlide; slideNum++)
                    {
                        Slide slide = null;
                        try
                        {
                            slide = PowerPointCheckerCommon.GetSlideByNumber(pres, slideNum);
                            if (slide == null)
                            {
                                missingFooterVisible = true;
                                continue;
                            }

                            FooterPresence presence = GetFooterPresence(slide, expectedFooterText);
                            if (!presence.FooterVisible) missingFooterVisible = true;
                            if (!presence.SlideNumberVisible) missingSlideNumber = true;
                            if (!presence.HasExpectedText)
                            {
                                if (string.IsNullOrWhiteSpace(presence.ActualText))
                                {
                                    missingFooterText = true;
                                }
                                else
                                {
                                    wrongFooterText = true;
                                    if (firstWrongFooterText == null)
                                        firstWrongFooterText = presence.ActualText.Trim();
                                }
                            }
                        }
                        finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
                    }

                    if (isSkipOnTitleEnabled
                        && !missingFooterVisible
                        && !missingSlideNumber
                        && !missingFooterText
                        && !wrongFooterText)
                        return true;

                    if (!isSkipOnTitleEnabled)
                        PowerPointScoreExplanation.Note("タイトルスライドにフッターが表示されない設定になっていません。");
                    if (wrongFooterText)
                        PowerPointScoreExplanation.Note("フッターが「" + firstWrongFooterText + "」となっています。");
                    else if (missingFooterText)
                        PowerPointScoreExplanation.Note("フッターに「rabbitway.jp」が設定されていません。");
                    if (missingSlideNumber)
                        PowerPointScoreExplanation.Note("スライド番号が表示されていません。");
                    if (missingFooterVisible && !missingFooterText && !wrongFooterText && !missingSlideNumber)
                        PowerPointScoreExplanation.Note("タイトルスライド以外のフッターが表示されていません。");
                    return false;
                }
                finally { if (slides != null) { try { Marshal.ReleaseComObject(slides); } catch { } } }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        private struct FooterPresence
        {
            public bool FooterVisible;
            public bool SlideNumberVisible;
            public bool HasExpectedText;
            public string ActualText;
        }

        private static FooterPresence GetFooterPresence(Slide slide, string expectedFooterText)
        {
            var presence = new FooterPresence();
            if (slide == null || string.IsNullOrEmpty(expectedFooterText))
                return presence;

            HeadersFooters hf = null;
            try
            {
                hf = slide.HeadersFooters;
                if (hf == null) return presence;

                try { presence.FooterVisible = (hf.Footer.Visible == Microsoft.Office.Core.MsoTriState.msoTrue); } catch { }
                try { presence.SlideNumberVisible = (hf.SlideNumber.Visible == Microsoft.Office.Core.MsoTriState.msoTrue); } catch { }

                string text = "";
                try { text = hf.Footer?.Text ?? ""; } catch { }
                presence.ActualText = text ?? "";
                presence.HasExpectedText =
                    presence.ActualText.IndexOf(expectedFooterText, StringComparison.OrdinalIgnoreCase) >= 0;
                return presence;
            }
            catch { return presence; }
            finally { if (hf != null) { try { Marshal.ReleaseComObject(hf); } catch { } } }
        }

        /// <summary>P7-5: スライド5・6のフッターにのみ「参考事例」（旧9-5、対象2枚・文言差分）。</summary>
        public bool CheckTask_1_7_05()
        {
            const string expectedFooterText = "参考事例";
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                Slide slide5 = null;
                Slide slide6 = null;
                bool hasOnSlide5 = false;
                bool hasOnSlide6 = false;
                bool missingFooterText = false;
                bool wrongFooterText = false;
                string firstWrongFooterText = null;
                try
                {
                    slide5 = PowerPointCheckerCommon.GetSlideByNumber(pres, 5);
                    slide6 = PowerPointCheckerCommon.GetSlideByNumber(pres, 6);
                    if (slide5 == null || slide6 == null)
                        return Miss("スライド5またはスライド6が見つかりません。");

                    FooterPresence presence5 = GetFooterPresence(slide5, expectedFooterText);
                    FooterPresence presence6 = GetFooterPresence(slide6, expectedFooterText);
                    hasOnSlide5 = presence5.HasExpectedText;
                    hasOnSlide6 = presence6.HasExpectedText;
                    CollectFooterTextMiss(presence5, ref missingFooterText, ref wrongFooterText, ref firstWrongFooterText);
                    CollectFooterTextMiss(presence6, ref missingFooterText, ref wrongFooterText, ref firstWrongFooterText);
                }
                finally
                {
                    if (slide5 != null) { try { Marshal.ReleaseComObject(slide5); } catch { } }
                    if (slide6 != null) { try { Marshal.ReleaseComObject(slide6); } catch { } }
                }

                bool hasOnOtherSlides = false;
                Slides slides = null;
                try
                {
                    slides = pres.Slides;
                    if (slides != null)
                    {
                        for (int i = 1; i <= slides.Count; i++)
                        {
                            if (i == 5 || i == 6) continue;
                            Slide slide = null;
                            try
                            {
                                slide = slides[i];
                                if (SlideFooterContainsText(slide, expectedFooterText))
                                {
                                    hasOnOtherSlides = true;
                                    break;
                                }
                            }
                            finally { if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } } }
                        }
                    }
                }
                finally { if (slides != null) { try { Marshal.ReleaseComObject(slides); } catch { } } }

                if (hasOnSlide5 && hasOnSlide6 && !hasOnOtherSlides)
                    return true;

                if (!hasOnSlide5 || !hasOnSlide6)
                {
                    if (wrongFooterText)
                        PowerPointScoreExplanation.Note("フッターが「" + firstWrongFooterText + "」となっています。");
                    else if (missingFooterText)
                        PowerPointScoreExplanation.Note("スライド5と6のフッターに「参考事例」が設定されていません。");
                }
                if (hasOnOtherSlides)
                    PowerPointScoreExplanation.Note("他のスライドにも「参考事例」が表示されています。");
                return false;
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        private static void CollectFooterTextMiss(
            FooterPresence presence,
            ref bool missingFooterText,
            ref bool wrongFooterText,
            ref string firstWrongFooterText)
        {
            if (presence.HasExpectedText)
                return;
            if (string.IsNullOrWhiteSpace(presence.ActualText))
            {
                missingFooterText = true;
                return;
            }
            wrongFooterText = true;
            if (firstWrongFooterText == null)
                firstWrongFooterText = presence.ActualText.Trim();
        }

        private static bool SlideFooterContainsText(Slide slide, string searchText)
        {
            if (slide == null || string.IsNullOrEmpty(searchText)) return false;
            HeadersFooters hf = null;
            try
            {
                hf = slide.HeadersFooters;
                if (hf == null) return false;
                string footer = "";
                try { footer = hf.Footer?.Text ?? ""; } catch { }
                return footer.IndexOf(searchText, StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch { return false; }
            finally { if (hf != null) { try { Marshal.ReleaseComObject(hf); } catch { } } }
        }
    }
}
