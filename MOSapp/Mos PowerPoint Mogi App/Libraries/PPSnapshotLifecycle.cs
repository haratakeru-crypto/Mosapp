using System;

namespace Libraries
{
    /// <summary>
    /// 課題開始時ベースライン（SnapshotGen=0）と採点 ACK（SnapshotGen&gt;0）の照合ロジック。
    /// COM 非依存の純粋関数のみを置き、教材／類題の両方で同じ条件を使う。
    /// </summary>
    public static class PPSnapshotLifecycle
    {
        /// <summary>
        /// 破壊的比較に使える課題開始時ベースラインか。
        /// SnapshotGen は 0（未出力も 0 扱い）。教材／類題は variantSetNo が一致すること。
        /// </summary>
        public static bool IsMatchingEntryBaseline(
            int expectedProjectId,
            int expectedTaskId,
            int expectedAttemptNo,
            int expectedVariantSetNo,
            int snapProjectId,
            int snapTaskId,
            int snapAttemptNo,
            int snapGen,
            int snapVariantSetNo)
        {
            if (snapGen != 0)
                return false;
            if (snapProjectId != expectedProjectId || snapTaskId != expectedTaskId)
                return false;
            if (expectedAttemptNo >= 1 && snapAttemptNo >= 1 && snapAttemptNo != expectedAttemptNo)
                return false;
            if (NormalizeVariantSetNo(expectedVariantSetNo) != NormalizeVariantSetNo(snapVariantSetNo))
                return false;
            return true;
        }

        /// <summary>
        /// 採点時 VSTO ACK が要求と一致するか。
        /// </summary>
        public static bool IsMatchingAck(
            int expectedProjectId,
            int expectedTaskId,
            int expectedAttemptNo,
            int expectedGen,
            int expectedVariantSetNo,
            int ackProjectId,
            int ackTaskId,
            int ackAttemptNo,
            int ackGen,
            int ackVariantSetNo)
        {
            if (expectedGen <= 0 || ackGen <= 0)
                return false;
            if (ackGen != expectedGen)
                return false;
            if (ackProjectId != expectedProjectId || ackTaskId != expectedTaskId)
                return false;
            if (expectedAttemptNo >= 1 && ackAttemptNo >= 1 && ackAttemptNo != expectedAttemptNo)
                return false;
            if (NormalizeVariantSetNo(expectedVariantSetNo) != NormalizeVariantSetNo(ackVariantSetNo))
                return false;
            return true;
        }

        /// <summary>
        /// プレゼンテーション識別子が一致するか（どちらか空ならチェック省略＝一致扱い）。
        /// </summary>
        public static bool IsMatchingPresentationKey(string expectedKey, string actualKey)
        {
            if (string.IsNullOrWhiteSpace(expectedKey) || string.IsNullOrWhiteSpace(actualKey))
                return true;
            return string.Equals(expectedKey.Trim(), actualKey.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        public static int NormalizeVariantSetNo(int variantSetNo)
        {
            return variantSetNo < 0 ? 0 : variantSetNo;
        }
    }
}
