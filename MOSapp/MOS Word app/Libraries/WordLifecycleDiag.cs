using System;
using System.Diagnostics;

namespace Libraries
{
    /// <summary>
    /// Word ライフサイクル調査用ログ。Phase5 以降は既定オフ。
    /// 有効化: 環境変数 MOS_WORD_LIFECYCLE_DIAG=1
    /// </summary>
    public static class WordLifecycleDiag
    {
        private static readonly bool Enabled = ReadEnabledFromEnvironment();

        private static bool ReadEnabledFromEnvironment()
        {
            try
            {
                string v = Environment.GetEnvironmentVariable("MOS_WORD_LIFECYCLE_DIAG");
                if (string.IsNullOrWhiteSpace(v))
                    return false;
                return v == "1"
                    || v.Equals("true", StringComparison.OrdinalIgnoreCase)
                    || v.Equals("yes", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 主要マイルストーンのみ。COM / プロセス列挙はしない（終了中の副作用・ノイズ回避）。
        /// </summary>
        public static void Log(string stage, string detail = null)
        {
            if (!Enabled)
                return;

            try
            {
                string extra = string.IsNullOrEmpty(detail) ? "" : " " + detail;
                Debug.WriteLine($"[WordLifecycle] {stage}{extra}");
            }
            catch
            {
                /* ignore */
            }
        }
    }
}
