using System;
using System.Collections.Generic;
using System.IO;
using MosPracticeClient;
using Newtonsoft.Json;

namespace MOS_Word_app
{
    /// <summary>教材と類題セットで解答済み／あとで見直すを分けるキー。</summary>
    public sealed class WordTaskReviewScope
    {
        private WordTaskReviewScope(bool isVariant, int variantSetNo)
        {
            IsVariant = isVariant;
            VariantSetNo = isVariant ? variantSetNo : 0;
        }

        public bool IsVariant { get; }
        public int VariantSetNo { get; }
        public string Key => IsVariant ? "v" + VariantSetNo : "t";

        public static WordTaskReviewScope Textbook { get; } = new WordTaskReviewScope(false, 0);

        public static WordTaskReviewScope Variant(int variantSetNo)
        {
            int setNo = variantSetNo < 1 ? 1 : variantSetNo;
            return new WordTaskReviewScope(true, setNo);
        }

        public static WordTaskReviewScope FromMode(bool isVariantMode, int variantSetNo = 1)
        {
            return isVariantMode ? Variant(variantSetNo) : Textbook;
        }
    }

    /// <summary>
    /// 解答済み／あとで見直すを、教材と類題セット別にローカル JSON へ残す。
    /// アプリ終了後も残し、リセット・大学情報削除・Windows シャットダウンで消す。
    /// </summary>
    public static class WordTaskReviewStateStore
    {
        private static readonly Dictionary<string, Dictionary<int, bool[]>> CompletedByScope =
            new Dictionary<string, Dictionary<int, bool[]>>();
        private static readonly Dictionary<string, Dictionary<int, bool[]>> FlaggedByScope =
            new Dictionary<string, Dictionary<int, bool[]>>();
        private static bool _loaded;

        public static Dictionary<int, bool[]> Completed(WordTaskReviewScope scope)
        {
            EnsureLoaded();
            return Bucket(CompletedByScope, scope);
        }

        public static Dictionary<int, bool[]> Flagged(WordTaskReviewScope scope)
        {
            EnsureLoaded();
            return Bucket(FlaggedByScope, scope);
        }

        public static void ClearProject(WordTaskReviewScope scope, int projectId)
        {
            Completed(scope).Remove(projectId);
            Flagged(scope).Remove(projectId);
            Persist();
        }

        public static void Clear(WordTaskReviewScope scope)
        {
            Completed(scope).Clear();
            Flagged(scope).Clear();
            Persist();
        }

        /// <summary>大学情報削除後など、メモリ上の全スコープを捨てる（ファイルは ExamineeStore.Delete 側）。</summary>
        public static void Discard()
        {
            CompletedByScope.Clear();
            FlaggedByScope.Clear();
            _loaded = true;
        }

        public static void Persist()
        {
            EnsureLoaded();
            try
            {
                Directory.CreateDirectory(ExamineeStore.DataDirectory);
                var file = new WordTaskReviewStateFile
                {
                    UserKey = CurrentUserKey(),
                    Scopes = new Dictionary<string, WordTaskReviewScopeFile>()
                };

                foreach (var kv in CompletedByScope)
                    ScopeFile(file, kv.Key).Completed = ToLists(kv.Value);
                foreach (var kv in FlaggedByScope)
                    ScopeFile(file, kv.Key).Flagged = ToLists(kv.Value);

                File.WriteAllText(
                    ExamineeStore.WordTaskReviewStatePath,
                    JsonConvert.SerializeObject(file, Formatting.Indented));
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[WordTaskReviewStateStore] Persist: " + ex.Message);
            }
        }

        private static void EnsureLoaded()
        {
            if (_loaded)
                return;
            _loaded = true;

            try
            {
                string path = ExamineeStore.WordTaskReviewStatePath;
                if (!File.Exists(path))
                    return;

                var file = JsonConvert.DeserializeObject<WordTaskReviewStateFile>(File.ReadAllText(path));
                if (file == null)
                    return;
                if (!string.Equals(file.UserKey ?? "", CurrentUserKey(), StringComparison.Ordinal))
                    return;

                if (file.Scopes != null && file.Scopes.Count > 0)
                {
                    foreach (var kv in file.Scopes)
                    {
                        if (string.IsNullOrEmpty(kv.Key) || kv.Value == null)
                            continue;
                        CompletedByScope[kv.Key] = ToArrays(kv.Value.Completed);
                        FlaggedByScope[kv.Key] = ToArrays(kv.Value.Flagged);
                    }
                    return;
                }

                // 旧形式（類題のみ・Scopes なし）→ 類題セット1 に移行
                if ((file.Completed != null && file.Completed.Count > 0)
                    || (file.Flagged != null && file.Flagged.Count > 0))
                {
                    string legacyKey = WordTaskReviewScope.Variant(1).Key;
                    CompletedByScope[legacyKey] = ToArrays(file.Completed);
                    FlaggedByScope[legacyKey] = ToArrays(file.Flagged);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[WordTaskReviewStateStore] Load: " + ex.Message);
            }
        }

        private static Dictionary<int, bool[]> Bucket(
            Dictionary<string, Dictionary<int, bool[]>> store,
            WordTaskReviewScope scope)
        {
            string key = (scope ?? WordTaskReviewScope.Textbook).Key;
            if (!store.TryGetValue(key, out Dictionary<int, bool[]> bucket) || bucket == null)
            {
                bucket = new Dictionary<int, bool[]>();
                store[key] = bucket;
            }

            return bucket;
        }

        private static string CurrentUserKey()
        {
            return ExamineeStore.VocabUserKey(ExamineeStore.Load()) ?? "";
        }

        private static WordTaskReviewScopeFile ScopeFile(WordTaskReviewStateFile file, string key)
        {
            if (!file.Scopes.TryGetValue(key, out WordTaskReviewScopeFile scope) || scope == null)
            {
                scope = new WordTaskReviewScopeFile();
                file.Scopes[key] = scope;
            }

            return scope;
        }

        private static Dictionary<int, List<bool>> ToLists(Dictionary<int, bool[]> source)
        {
            var clone = new Dictionary<int, List<bool>>();
            if (source == null)
                return clone;
            foreach (var kv in source)
                clone[kv.Key] = kv.Value != null ? new List<bool>(kv.Value) : new List<bool>();
            return clone;
        }

        private static Dictionary<int, bool[]> ToArrays(Dictionary<int, List<bool>> source)
        {
            var clone = new Dictionary<int, bool[]>();
            if (source == null)
                return clone;
            foreach (var kv in source)
                clone[kv.Key] = kv.Value != null ? kv.Value.ToArray() : Array.Empty<bool>();
            return clone;
        }

        private sealed class WordTaskReviewStateFile
        {
            public string UserKey { get; set; }
            public Dictionary<string, WordTaskReviewScopeFile> Scopes { get; set; }
            /// <summary>旧形式互換。新規 Persist では書かない。</summary>
            public Dictionary<int, List<bool>> Completed { get; set; }
            /// <summary>旧形式互換。新規 Persist では書かない。</summary>
            public Dictionary<int, List<bool>> Flagged { get; set; }
        }

        private sealed class WordTaskReviewScopeFile
        {
            public Dictionary<int, List<bool>> Completed { get; set; }
            public Dictionary<int, List<bool>> Flagged { get; set; }
        }
    }
}
