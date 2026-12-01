using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Libraries;
using Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Core;
using PptShape = Microsoft.Office.Interop.PowerPoint.Shape;
using PptShapes = Microsoft.Office.Interop.PowerPoint.Shapes;

namespace Libraries.Group1
{
    public class PowerPointChecker1_2
    {
        private const int PpEffectSplitHorizontalOut = 3585;
        private const int PpEffectSplitHorizontalIn = 3586;
        private const int PpEffectSplitVerticalOut = 3587;
        private const int PpEffectSplitVerticalIn = 3588;
        private const int PpEffectSwitchRight = 3903;

        private static bool Miss(string reason)
        {
            PowerPointScoreExplanation.Note(reason);
            return false;
        }

        /// <summary>
        /// P2-1: 画面切り替え「スプリット」＋「ワイプアウト（横）」(ppEffectSplitHorizontalOut=3585)。
        /// 問題文は全スライドだが、P2-3 で 3〜5 が上書きされるため採点は 1,2,6 のみ（6枚構成時）。
        /// P2-4 で上書きされた場合は VSTO 証跡でフォールバック。
        /// </summary>
        public bool CheckTask_1_2_01()
        {
            if (PPLogReader.HasTask2_1SplitHorizontalOutExecuted())
                return true;
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slides slides = null;
                try
                {
                    slides = pres.Slides;
                    if (slides == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                    int count = slides.Count;
                    if (count < 2)
                    {
                        return Miss("すべてのスライドに「スプリット」（ワイプアウト（横））が設定されていません。");
                    }
                    int[] indicesToCheck = count >= 6 ? new[] { 1, 2, 6 } : new[] { 1, 2 };
                    bool anyWrong = false;
                    bool anyNonSplit = false;
                    bool anySplitWrongOption = false;
                    foreach (int i in indicesToCheck)
                    {
                        Slide slide = null;
                        try
                        {
                            slide = slides[i];
                            try
                            {
                                int effectVal = (int)slide.SlideShowTransition.EntryEffect;
                                if (effectVal == PpEffectSplitHorizontalOut)
                                    continue;
                                anyWrong = true;
                                if (IsP2SplitFamilyEffect(effectVal))
                                    anySplitWrongOption = true;
                                else
                                    anyNonSplit = true;
                            }
                            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                        }
                        finally
                        {
                            if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                        }
                    }
                    if (!anyWrong)
                        return true;
                    // スプリットは選んでいるがオプション違いのみ → ワイプアウト（横）不足を明示
                    if (anySplitWrongOption && !anyNonSplit)
                        return Miss("効果のオプションが「ワイプアウト（横）」になっていません。");
                    return Miss("すべてのスライドに「スプリット」（ワイプアウト（横））が設定されていません。");
                }
                finally
                {
                    if (slides != null) { try { Marshal.ReleaseComObject(slides); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>
        /// P2-2: すべての画面切り替えの継続時間を3秒に設定。
        /// スライド3〜5は P2-3 の「切り替え」適用後に約1.25秒になるため、3秒または1.25秒を許容。
        /// P2-4 で上書きされた場合は VSTO 証跡でフォールバック。
        /// </summary>
        public bool CheckTask_1_2_02()
        {
            if (PPLogReader.HasTask2_2TransitionDuration3SecExecuted())
                return true;
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slides slides = null;
                try
                {
                    slides = pres.Slides;
                    if (slides == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                    int count = slides.Count;
                    if (count <= 0)
                        return Miss("すべてのスライドの画面切り替えの継続時間が「3」秒になっていません。");

                    float? uniformWrongDuration = null;
                    bool mixedWrongDurations = false;
                    bool anyWrong = false;
                    for (int i = 1; i <= count; i++)
                    {
                        Slide slide = null;
                        try
                        {
                            slide = slides[i];
                            try
                            {
                                float dur = slide.SlideShowTransition.Duration;
                                bool isSlide345 = (i == 3 || i == 4 || i == 5);
                                bool ok = isSlide345
                                    ? IsTransitionDurationThreeSeconds(dur) || IsTransitionDurationSwitchDefault(dur)
                                    : IsTransitionDurationThreeSeconds(dur);
                                if (ok)
                                    continue;

                                anyWrong = true;
                                if (!uniformWrongDuration.HasValue)
                                {
                                    uniformWrongDuration = dur;
                                }
                                else if (Math.Abs(uniformWrongDuration.Value - dur) > 0.05f)
                                {
                                    mixedWrongDurations = true;
                                }
                            }
                            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                        }
                        finally
                        {
                            if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                        }
                    }

                    if (!anyWrong)
                        return true;

                    // すべてに適用で同じ秒数（例: 2秒）になっている場合は実値を出す
                    if (!mixedWrongDurations && uniformWrongDuration.HasValue)
                    {
                        return Miss(
                            $"すべてのスライドの画面切り替えの継続時間が「{FormatSeconds(uniformWrongDuration.Value)}」秒になっています。");
                    }
                    return Miss("すべてのスライドの画面切り替えの継続時間が「3」秒になっていません。");
                }
                finally
                {
                    if (slides != null) { try { Marshal.ReleaseComObject(slides); } catch { } }
                }
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>
        /// P2-3: スライド3,4,5に「切り替え」(ppEffectSwitchRight=3903)の画面切り替えを設定。
        /// P2-4 で上書きされた場合は VSTO 証跡でフォールバック。
        /// </summary>
        public bool CheckTask_1_2_03()
        {
            if (PPLogReader.HasTask2_3SwitchRightExecuted())
                return true;
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                var missingSlides = new List<int>();
                for (int slideNum = 3; slideNum <= 5; slideNum++)
                {
                    Slide slide = null;
                    try
                    {
                        slide = PowerPointCheckerCommon.GetSlideByNumber(pres, slideNum);
                        if (slide == null)
                            return Miss("スライド3〜5が見つかりません。");
                        try
                        {
                            int effectVal = (int)slide.SlideShowTransition.EntryEffect;
                            if (!IsP2SwitchTransition(effectVal))
                                missingSlides.Add(slideNum);
                        }
                        catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
                    }
                    finally
                    {
                        if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                    }
                }

                if (missingSlides.Count == 0)
                    return true;

                // 3枚とも未設定は範囲表示、1〜2枚だけなら対象スライドを明示
                if (missingSlides.Count >= 3)
                    return Miss("スライド3〜5に「切り替え」が設定されていません。");

                foreach (int slideNum in missingSlides)
                    PowerPointScoreExplanation.Note($"スライド{slideNum}に「切り替え」が設定されていません。");
                return false;
            }
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>
        /// P2-4: すべてのスライドが 5 秒後に自動で次のスライドへ進む
        /// （画面切り替えの [自動] が ON かつ [5] 秒）
        /// </summary>
        public bool CheckTask_1_2_04()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                Slides slides = null;
                try
                {
                    slides = pres.Slides;
                    if (slides == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                    int count = slides.Count;
                    if (count <= 0)
                        return Miss("すべてのスライドが5秒後に自動で次へ進む設定になっていません。");

                    bool anyOff = false;
                    bool anyWrongTime = false;
                    float? uniformWrongTime = null;
                    bool mixedWrongTimes = false;
                    for (int i = 1; i <= count; i++)
                    {
                        Slide slide = null;
                        try
                        {
                            slide = slides[i];
                            if (slide == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                            SlideShowTransition transition = null;
                            try
                            {
                                transition = slide.SlideShowTransition;
                                if (transition == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                                bool advanceOnTime;
                                float advanceTime;
                                try
                                {
                                    advanceOnTime = transition.AdvanceOnTime == MsoTriState.msoTrue;
                                    advanceTime = transition.AdvanceTime;
                                }
                                catch
                                {
                                    return Miss(PowerPointScoreExplanation.UnavailableText);
                                }

                                if (!advanceOnTime)
                                {
                                    anyOff = true;
                                    continue;
                                }

                                if (advanceTime < 4.9f || advanceTime > 5.1f)
                                {
                                    anyWrongTime = true;
                                    if (!uniformWrongTime.HasValue)
                                    {
                                        uniformWrongTime = advanceTime;
                                    }
                                    else if (Math.Abs(uniformWrongTime.Value - advanceTime) > 0.05f)
                                    {
                                        mixedWrongTimes = true;
                                    }
                                }
                            }
                            finally
                            {
                                if (transition != null) { try { Marshal.ReleaseComObject(transition); } catch { } }
                            }
                        }
                        finally
                        {
                            if (slide != null) { try { Marshal.ReleaseComObject(slide); } catch { } }
                        }
                    }

                    if (!anyOff && !anyWrongTime)
                        return true;

                    if (anyOff)
                        PowerPointScoreExplanation.Note("すべてのスライドの画面切り替えが自動になっていません。");

                    if (anyWrongTime)
                    {
                        if (!mixedWrongTimes && uniformWrongTime.HasValue)
                        {
                            PowerPointScoreExplanation.Note(
                                $"すべてのスライドの自動切り替えが「{FormatSeconds(uniformWrongTime.Value)}」秒になっています。");
                        }
                        else
                        {
                            PowerPointScoreExplanation.Note(
                                "すべてのスライドの自動切り替えが「5」秒になっていません。");
                        }
                    }

                    return false;
                }
                finally
                {
                    if (slides != null) { try { Marshal.ReleaseComObject(slides); } catch { } }
                }
            }
            catch
            {
                return Miss(PowerPointScoreExplanation.UnavailableText);
            }
            finally
            {
                if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } }
            }
        }

        /// <summary>
        /// P2-5: スライド6の3Dモデル「黒板」にアニメーション「ジャンプしてターン」(EffectType=154)を設定。
        /// 3Dモデルは DisplayName が図形名になるため EffectType で判定する。
        /// </summary>
        public bool CheckTask_1_2_05()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 6);
                    if (slide == null)
                        return Miss("スライド6が見つかりません。");
                    PptShape modelShape = null;
                    try
                    {
                        modelShape = FindP2Blackboard3DModel(slide);
                        if (modelShape == null)
                            return Miss("スライド6の黒板の3Dモデルが見つかりません。");
                        TimeLine timeline = null;
                        try
                        {
                            timeline = slide.TimeLine;
                            if (timeline == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                            Sequence seq = null;
                            try
                            {
                                seq = timeline.MainSequence;
                                if (seq == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                                int modelId = modelShape.Id;
                                int count = seq.Count;
                                for (int i = 1; i <= count; i++)
                                {
                                    Effect eff = null;
                                    try
                                    {
                                        eff = seq[i];
                                        if (eff == null) continue;
                                        try
                                        {
                                            PptShape effShape = eff.Shape;
                                            if (effShape != null)
                                            {
                                                try
                                                {
                                                    if (effShape.Id != modelId) continue;
                                                    if (IsP2JumpTurnAnimation(eff))
                                                        return true;
                                                }
                                                finally { try { Marshal.ReleaseComObject(effShape); } catch { } }
                                            }
                                        }
                                        catch { }
                                    }
                                    finally
                                    {
                                        if (eff != null) { try { Marshal.ReleaseComObject(eff); } catch { } }
                                    }
                                }
                                // 3Dモデルは DisplayName が図形名になるため、実値は出さない
                                return Miss("黒板のアニメーションが「ジャンプしてターン」になっていません。");
                            }
                            finally
                            {
                                if (seq != null) { try { Marshal.ReleaseComObject(seq); } catch { } }
                            }
                        }
                        finally
                        {
                            if (timeline != null) { try { Marshal.ReleaseComObject(timeline); } catch { } }
                        }
                    }
                    finally
                    {
                        if (modelShape != null) { try { Marshal.ReleaseComObject(modelShape); } catch { } }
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

        /// <summary>
        /// P2-6: スライド2の2つの画像が左上隅から飛び込み、継続時間0.55秒。
        /// 対象画像が2枚以上アニメーション条件を満たせば合格。
        /// </summary>
        public bool CheckTask_1_2_06()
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
                    PptShapes shapes = null;
                    try
                    {
                        shapes = slide.Shapes;
                        if (shapes == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                        TimeLine timeline = null;
                        try
                        {
                            timeline = slide.TimeLine;
                            if (timeline == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                            Sequence seq = null;
                            try
                            {
                                seq = timeline.MainSequence;
                                if (seq == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                                int matched = 0;
                                int pictureCount = 0;
                                bool anyDirectionFail = false;
                                bool anyDurationFail = false;
                                float? uniformWrongDuration = null;
                                bool mixedWrongDurations = false;
                                int sc = shapes.Count;
                                const int msoAnimEffectFly = 2;
                                const int msoAnimDirectionUpLeft = 6;
                                const int msoAnimDirectionTopLeft = 12;
                                for (int i = 1; i <= sc; i++)
                                {
                                    PptShape sh = null;
                                    try
                                    {
                                        sh = shapes[i];
                                        if (!PowerPointCheckerCommon.IsPictureShape(sh)) continue;
                                        pictureCount++;
                                        Effect picEff = FindFirstEffectForShape(seq, sh.Id);
                                        if (picEff == null)
                                        {
                                            // 予備: 未設定は方向・秒数の両方不足として扱う
                                            anyDirectionFail = true;
                                            anyDurationFail = true;
                                            continue;
                                        }

                                        try
                                        {
                                            if (IsP2FlyFromTopLeftAnimation(picEff))
                                            {
                                                matched++;
                                                continue;
                                            }

                                            bool isFly = false;
                                            try { isFly = (int)picEff.EffectType == msoAnimEffectFly; } catch { }

                                            bool isTopLeft = false;
                                            if (isFly)
                                            {
                                                try
                                                {
                                                    int dirVal = (int)picEff.EffectParameters.Direction;
                                                    isTopLeft = dirVal == msoAnimDirectionUpLeft
                                                        || dirVal == msoAnimDirectionTopLeft;
                                                }
                                                catch { }
                                            }
                                            if (!isTopLeft)
                                                anyDirectionFail = true;

                                            float? dur = null;
                                            try { dur = (float)picEff.Timing.Duration; } catch { }
                                            bool durationOk = dur.HasValue && IsP2FlyAnimationDuration(dur.Value);
                                            if (!durationOk)
                                            {
                                                anyDurationFail = true;
                                                if (dur.HasValue)
                                                {
                                                    if (!uniformWrongDuration.HasValue)
                                                        uniformWrongDuration = dur;
                                                    else if (Math.Abs(uniformWrongDuration.Value - dur.Value) > 0.05f)
                                                        mixedWrongDurations = true;
                                                }
                                            }
                                        }
                                        finally
                                        {
                                            try { Marshal.ReleaseComObject(picEff); } catch { }
                                        }
                                    }
                                    finally
                                    {
                                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                                    }
                                }

                                if (matched >= 2)
                                    return true;

                                if (pictureCount < 2)
                                    return Miss("スライド2に対象の画像が2つ見つかりません。");

                                if (matched == 1)
                                    PowerPointScoreExplanation.Note("スライド2の画像のうち、条件を満たすものが1つだけです。");

                                // 方向と秒数を分けて理由を出す（DisplayName は使わない）
                                if (anyDirectionFail)
                                    PowerPointScoreExplanation.Note("スライド2の画像が「左上から」になっていません。");

                                if (anyDurationFail)
                                {
                                    if (!mixedWrongDurations && uniformWrongDuration.HasValue)
                                    {
                                        PowerPointScoreExplanation.Note(
                                            $"スライド2の画像の継続時間が「{FormatSeconds(uniformWrongDuration.Value)}」秒になっています。");
                                    }
                                    else
                                    {
                                        PowerPointScoreExplanation.Note(
                                            "スライド2の画像の継続時間が「0.55」秒になっていません。");
                                    }
                                }

                                if (matched != 1 && !anyDirectionFail && !anyDurationFail)
                                {
                                    // 分解できない場合の予備
                                    return Miss("スライド2の画像が左上から0.55秒で登場する設定になっていません。");
                                }
                                return false;
                            }
                            finally
                            {
                                if (seq != null) { try { Marshal.ReleaseComObject(seq); } catch { } }
                            }
                        }
                        finally
                        {
                            if (timeline != null) { try { Marshal.ReleaseComObject(timeline); } catch { } }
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
            catch { return Miss(PowerPointScoreExplanation.UnavailableText); }
            finally { if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } } }
        }

        /// <summary>
        /// P2-7: スライド6の箇条書きアニメーションを「プラス」にし、効果のオプション「すべて同時」に設定。
        /// </summary>
        public bool CheckTask_1_2_07()
        {
            Presentation pres = null;
            try
            {
                pres = PowerPointCheckerCommon.GetActivePresentation();
                if (pres == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                Slide slide = null;
                try
                {
                    slide = PowerPointCheckerCommon.GetSlideByNumber(pres, 6);
                    if (slide == null)
                        return Miss("スライド6が見つかりません。");
                    TimeLine timeline = null;
                    try
                    {
                        timeline = slide.TimeLine;
                        if (timeline == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                        Sequence seq = null;
                        try
                        {
                            seq = timeline.MainSequence;
                            if (seq == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                            bool foundPlusOnBullets = false;
                            bool foundPlusAllAtOnce = false; // 合格用: プラスかつすべて同時
                            bool foundAllAtOnceOnBullets = false; // 理由用: 効果種別を問わずすべて同時
                            int count = seq.Count;
                            for (int i = 1; i <= count; i++)
                            {
                                Effect eff = null;
                                try
                                {
                                    eff = seq[i];
                                    if (eff == null) continue;
                                    PptShape es = null;
                                    try
                                    {
                                        es = eff.Shape;
                                        if (es == null || !ShapeHasBulletParagraph(es)) continue;

                                        bool allAtOnce = IsP2PlusAllAtOnceEffect(eff);
                                        if (allAtOnce)
                                            foundAllAtOnceOnBullets = true;

                                        if (IsP2PlusAnimation(eff))
                                        {
                                            foundPlusOnBullets = true;
                                            if (allAtOnce)
                                                foundPlusAllAtOnce = true;
                                        }
                                    }
                                    finally
                                    {
                                        if (es != null) { try { Marshal.ReleaseComObject(es); } catch { } }
                                    }
                                }
                                finally
                                {
                                    if (eff != null) { try { Marshal.ReleaseComObject(eff); } catch { } }
                                }
                            }

                            if (foundPlusAllAtOnce)
                                return true;

                            // プラス／すべて同時を独立に表示（DisplayName は使わない）
                            if (!foundPlusOnBullets)
                                PowerPointScoreExplanation.Note("箇条書きのアニメーションが「プラス」になっていません。");
                            if (!foundAllAtOnceOnBullets)
                                PowerPointScoreExplanation.Note("箇条書きの効果のオプションが「すべて同時」になっていません。");
                            return false;
                        }
                        finally
                        {
                            if (seq != null) { try { Marshal.ReleaseComObject(seq); } catch { } }
                        }
                    }
                    finally
                    {
                        if (timeline != null) { try { Marshal.ReleaseComObject(timeline); } catch { } }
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

        /// <summary>
        /// P2-8: スライド4の星に軌跡「ニュートロン」、円にはアニメーションなし。
        /// </summary>
        public bool CheckTask_1_2_08()
        {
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
                    PptShape starShape = null;
                    PptShape circleShape = null;
                    try
                    {
                        starShape = FindP2StarShape(slide);
                        circleShape = FindP2CircleShape(slide);
                        if (starShape == null)
                            PowerPointScoreExplanation.Note("スライド4の星の図形が見つかりません。");
                        if (circleShape == null)
                            PowerPointScoreExplanation.Note("スライド4の円の図形が見つかりません。");
                        if (starShape == null || circleShape == null)
                            return false;

                        TimeLine timeline = null;
                        try
                        {
                            timeline = slide.TimeLine;
                            if (timeline == null) return Miss(PowerPointScoreExplanation.UnavailableText);
                            Sequence seq = null;
                            try
                            {
                                seq = timeline.MainSequence;
                                if (seq == null) return Miss(PowerPointScoreExplanation.UnavailableText);

                                bool starOk = ShapeHasP2NeutronPathAnimation(seq, starShape.Id);
                                bool circleOk = !ShapeHasAnimationInSequence(seq, circleShape.Id);

                                // DisplayName は図形名になるため、軌跡の実値は出さない
                                if (!starOk)
                                    PowerPointScoreExplanation.Note("星の軌跡が「ニュートロン」になっていません。");

                                if (!circleOk)
                                    PowerPointScoreExplanation.Note("円にアニメーションが設定されています。");

                                return starOk && circleOk;
                            }
                            finally
                            {
                                if (seq != null) { try { Marshal.ReleaseComObject(seq); } catch { } }
                            }
                        }
                        finally
                        {
                            if (timeline != null) { try { Marshal.ReleaseComObject(timeline); } catch { } }
                        }
                    }
                    finally
                    {
                        if (starShape != null) { try { Marshal.ReleaseComObject(starShape); } catch { } }
                        if (circleShape != null) { try { Marshal.ReleaseComObject(circleShape); } catch { } }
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

        private static string FormatSeconds(float seconds)
        {
            if (Math.Abs(seconds - Math.Round(seconds)) < 0.05f)
                return ((int)Math.Round(seconds)).ToString();
            return seconds.ToString("0.##");
        }

        /// <summary>スプリット系（オプション違い含む）かどうか。</summary>
        private static bool IsP2SplitFamilyEffect(int effectVal)
        {
            return effectVal == PpEffectSplitHorizontalOut
                || effectVal == PpEffectSplitHorizontalIn
                || effectVal == PpEffectSplitVerticalOut
                || effectVal == PpEffectSplitVerticalIn;
        }

        private static Effect FindFirstEffectForShape(Sequence seq, int shapeId)
        {
            if (seq == null) return null;
            int seqCount = seq.Count;
            for (int j = 1; j <= seqCount; j++)
            {
                Effect eff = null;
                try
                {
                    eff = seq[j];
                    if (eff == null) continue;
                    PptShape es = null;
                    try
                    {
                        es = eff.Shape;
                        if (es != null && es.Id == shapeId)
                        {
                            Effect result = eff;
                            eff = null;
                            return result;
                        }
                    }
                    finally
                    {
                        if (es != null) { try { Marshal.ReleaseComObject(es); } catch { } }
                    }
                }
                finally
                {
                    if (eff != null) { try { Marshal.ReleaseComObject(eff); } catch { } }
                }
            }
            return null;
        }

        private static bool IsTransitionDurationThreeSeconds(float duration)
        {
            return duration >= 2.9f && duration <= 3.1f;
        }

        /// <summary>P2-3「切り替え」適用後の既定継続時間（約1.25秒）。</summary>
        private static bool IsTransitionDurationSwitchDefault(float duration)
        {
            return duration >= 1.15f && duration <= 1.35f;
        }

        /// <summary>日本語UI「切り替え」の既定オプション = ppEffectSwitchRight (3903)。</summary>
        private static bool IsP2SwitchTransition(int entryEffect)
        {
            return entryEffect == PpEffectSwitchRight;
        }

        private static PptShape FindP2Blackboard3DModel(Slide slide)
        {
            PptShape model = PowerPointCheckerCommon.Find3DModelShapeByName(slide, "黒板");
            if (model != null) return model;
            model = PowerPointCheckerCommon.Find3DModelShapeByName(slide, "Blackboard");
            if (model != null) return model;
            return PowerPointCheckerCommon.Find3DModelShape(slide);
        }

        private static bool IsP2JumpTurnAnimation(Effect eff)
        {
            if (eff == null) return false;
            const int pp3DAnimJumpTurn = 154;
            const int pp3DAnimTurntable = 152;
            try
            {
                int etVal = (int)eff.EffectType;
                if (etVal == pp3DAnimTurntable) return false;
                if (etVal == pp3DAnimJumpTurn) return true;
            }
            catch { }
            try
            {
                string dn = eff.DisplayName ?? "";
                if (dn.IndexOf("ターンテーブル", StringComparison.OrdinalIgnoreCase) >= 0) return false;
                if (dn.IndexOf("Turntable", StringComparison.OrdinalIgnoreCase) >= 0) return false;
                if (dn.IndexOf("ジャンプしてターン", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                if (dn.IndexOf("ジャンプ", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                if (dn.IndexOf("Jump", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    dn.IndexOf("Turn", StringComparison.OrdinalIgnoreCase) >= 0)
                    return true;
            }
            catch { }
            return false;
        }

        /// <summary>P2-6 アニメーション継続時間0.55秒（±0.01）。</summary>
        private static bool IsP2FlyAnimationDuration(float duration)
        {
            const float target = 0.55f;
            const float tolerance = 0.01f;
            return duration >= target - tolerance && duration <= target + tolerance;
        }

        private static bool IsP2PlusAnimation(Effect eff)
        {
            if (eff == null) return false;
            const int msoAnimEffectPlus = 13;
            try
            {
                if ((int)eff.EffectType == msoAnimEffectPlus) return true;
            }
            catch { }
            try
            {
                string dn = eff.DisplayName ?? "";
                if (dn.IndexOf("プラス", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                if (dn.Equals("Plus", StringComparison.OrdinalIgnoreCase)) return true;
            }
            catch { }
            return false;
        }

        /// <summary>効果のオプション「すべて同時」(BuildByLevelEffect=AllLevels)。Legacy 2-6 段落別の逆。</summary>
        private static bool IsP2PlusAllAtOnceEffect(Effect eff)
        {
            if (eff == null) return false;
            const int msoAnimateTextByAllLevels = 1;
            EffectInformation info = null;
            try { info = eff.EffectInformation; } catch { }
            if (info != null)
            {
                try
                {
                    int buildByLevel = (int)info.BuildByLevelEffect;
                    if (buildByLevel == msoAnimateTextByAllLevels)
                        return true;
                    if (buildByLevel > msoAnimateTextByAllLevels)
                        return false;
                }
                catch { }
                try
                {
                    if (info.TextUnitEffect == MsoAnimTextUnitEffect.msoAnimTextUnitEffectByParagraph)
                        return false;
                }
                catch { return false; }
            }
            try
            {
                if (eff.Paragraph != 0) return false;
            }
            catch { return false; }
            return true;
        }

        private static PptShape FindP2StarShape(Slide slide)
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
                        if (IsStarAutoShape(sh))
                        {
                            PptShape result = sh;
                            sh = null;
                            return result;
                        }
                    }
                    finally
                    {
                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                    }
                }
                return null;
            }
            catch { return null; }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static PptShape FindP2CircleShape(Slide slide)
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
                        if (IsCircleAutoShape(sh))
                        {
                            PptShape result = sh;
                            sh = null;
                            return result;
                        }
                    }
                    finally
                    {
                        if (sh != null) { try { Marshal.ReleaseComObject(sh); } catch { } }
                    }
                }
                return null;
            }
            catch { return null; }
            finally
            {
                if (shapes != null) { try { Marshal.ReleaseComObject(shapes); } catch { } }
            }
        }

        private static bool IsStarAutoShape(PptShape sh)
        {
            if (sh == null) return false;
            try
            {
                if (sh.Type != MsoShapeType.msoAutoShape) return false;
                int t = (int)sh.AutoShapeType;
                const int msoShape8pointStar = 58;
                const int msoShape16pointStar = 59;
                const int msoShape24pointStar = 60;
                const int msoShape32pointStar = 61;
                const int msoShape5pointStar = 92;
                return t == msoShape5pointStar || t == msoShape8pointStar || t == msoShape16pointStar
                    || t == msoShape24pointStar || t == msoShape32pointStar;
            }
            catch { return false; }
        }

        private static bool IsCircleAutoShape(PptShape sh)
        {
            if (sh == null) return false;
            try
            {
                if (sh.Type != MsoShapeType.msoAutoShape) return false;
                const int msoShapeOval = 9;
                return (int)sh.AutoShapeType == msoShapeOval;
            }
            catch { return false; }
        }

        private static bool ShapeHasAnimationInSequence(Sequence seq, int shapeId)
        {
            if (seq == null) return false;
            int count = seq.Count;
            for (int i = 1; i <= count; i++)
            {
                Effect eff = null;
                try
                {
                    eff = seq[i];
                    if (eff == null) continue;
                    PptShape es = null;
                    try
                    {
                        es = eff.Shape;
                        if (es != null && es.Id == shapeId) return true;
                    }
                    finally
                    {
                        if (es != null) { try { Marshal.ReleaseComObject(es); } catch { } }
                    }
                }
                finally
                {
                    if (eff != null) { try { Marshal.ReleaseComObject(eff); } catch { } }
                }
            }
            return false;
        }

        private static bool ShapeHasP2NeutronPathAnimation(Sequence seq, int shapeId)
        {
            if (seq == null) return false;
            int count = seq.Count;
            for (int i = 1; i <= count; i++)
            {
                Effect eff = null;
                try
                {
                    eff = seq[i];
                    if (eff == null) continue;
                    PptShape es = null;
                    try
                    {
                        es = eff.Shape;
                        if (es != null && es.Id == shapeId && IsP2NeutronPathAnimation(eff))
                            return true;
                    }
                    finally
                    {
                        if (es != null) { try { Marshal.ReleaseComObject(es); } catch { } }
                    }
                }
                finally
                {
                    if (eff != null) { try { Marshal.ReleaseComObject(eff); } catch { } }
                }
            }
            return false;
        }

        private static bool IsP2NeutronPathAnimation(Effect eff)
        {
            if (eff == null) return false;
            const int msoAnimEffectPathNeutron = 114;
            const int msoAnimEffectPathPlus = 117;
            try
            {
                int etVal = (int)eff.EffectType;
                if (etVal == msoAnimEffectPathPlus) return false;
                if (etVal == msoAnimEffectPathNeutron) return true;
            }
            catch { }
            try
            {
                string dn = eff.DisplayName ?? "";
                if (dn.IndexOf("ニュートロン", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                if (dn.IndexOf("Neutron", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            catch { }
            return false;
        }

        private static bool ShapeHasBulletParagraph(PptShape sh)
        {
            if (sh == null) return false;
            if (sh.HasTextFrame != MsoTriState.msoTrue) return false;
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
            finally
            {
                if (tr != null) { try { Marshal.ReleaseComObject(tr); } catch { } }
            }
        }

        /// <summary>飛び込み（Fly）＋左上方向、継続時間0.55秒。</summary>
        private static bool IsP2FlyFromTopLeftAnimation(Effect eff)
        {
            if (eff == null) return false;
            const int msoAnimEffectFly = 2;
            const int msoAnimDirectionUpLeft = 6;
            const int msoAnimDirectionTopLeft = 12;
            try
            {
                if ((int)eff.EffectType != msoAnimEffectFly) return false;
                float dur = (float)eff.Timing.Duration;
                if (!IsP2FlyAnimationDuration(dur)) return false;
                int dirVal = -1;
                try { dirVal = (int)eff.EffectParameters.Direction; } catch { return false; }
                return dirVal == msoAnimDirectionUpLeft || dirVal == msoAnimDirectionTopLeft;
            }
            catch { return false; }
        }
    }
}
