using System;

namespace PPSnapshotLifecycleSmoke
{
    /// <summary>
    /// COM 非依存の Baseline/ACK 照合スモーク。成功時 exit 0、失敗時 exit 1。
    /// </summary>
    internal static class Program
    {
        private static int _failures;

        private static void Main()
        {
            Expect(
                "entry baseline textbook match",
                Libraries.PPSnapshotLifecycle.IsMatchingEntryBaseline(3, 4, 1, 0, 3, 4, 1, 0, 0));
            Expect(
                "entry baseline rejects gen>0",
                !Libraries.PPSnapshotLifecycle.IsMatchingEntryBaseline(3, 4, 1, 0, 3, 4, 1, 5, 0));
            Expect(
                "entry baseline rejects variant mismatch",
                !Libraries.PPSnapshotLifecycle.IsMatchingEntryBaseline(3, 4, 1, 0, 3, 4, 1, 0, 1));
            Expect(
                "entry baseline variant match",
                Libraries.PPSnapshotLifecycle.IsMatchingEntryBaseline(2, 1, 2, 1, 2, 1, 2, 0, 1));
            Expect(
                "entry baseline attempt mismatch",
                !Libraries.PPSnapshotLifecycle.IsMatchingEntryBaseline(3, 4, 2, 0, 3, 4, 1, 0, 0));

            Expect(
                "ack match",
                Libraries.PPSnapshotLifecycle.IsMatchingAck(3, 4, 1, 7, 0, 3, 4, 1, 7, 0));
            Expect(
                "ack rejects gen 0",
                !Libraries.PPSnapshotLifecycle.IsMatchingAck(3, 4, 1, 0, 0, 3, 4, 1, 0, 0));
            Expect(
                "ack rejects wrong gen",
                !Libraries.PPSnapshotLifecycle.IsMatchingAck(3, 4, 1, 7, 0, 3, 4, 1, 8, 0));
            Expect(
                "ack variant mismatch",
                !Libraries.PPSnapshotLifecycle.IsMatchingAck(1, 1, 1, 3, 1, 1, 1, 1, 3, 0));

            Expect(
                "presentation empty is ok",
                Libraries.PPSnapshotLifecycle.IsMatchingPresentationKey("", @"C:\a.pptx"));
            Expect(
                "presentation case-insensitive match",
                Libraries.PPSnapshotLifecycle.IsMatchingPresentationKey(@"C:\A.PPTX", @"c:\a.pptx"));
            Expect(
                "presentation mismatch",
                !Libraries.PPSnapshotLifecycle.IsMatchingPresentationKey(@"C:\a.pptx", @"C:\b.pptx"));

            var topFront = new Libraries.Ppt3DModelRotationRules.RotationSample
            {
                HasModel3D = true,
                Model3DRotationX = 20f,
                Model3DRotationY = 0f,
                Model3DRotationZ = 0f,
            };
            var bottomBack = new Libraries.Ppt3DModelRotationRules.RotationSample
            {
                HasModel3D = true,
                Model3DRotationX = 20f,
                Model3DRotationY = 180f,
                Model3DRotationZ = 0f,
            };
            var topBack = new Libraries.Ppt3DModelRotationRules.RotationSample
            {
                HasModel3D = true,
                Model3DRotationX = 340f,
                Model3DRotationY = 180f,
                Model3DRotationZ = 0f,
            };
            var unset = new Libraries.Ppt3DModelRotationRules.RotationSample
            {
                HasModel3D = true,
                Model3DRotationX = 0f,
                Model3DRotationY = 0f,
                Model3DRotationZ = 0f,
            };
            Expect("P3-5 top front pass", Libraries.Ppt3DModelRotationRules.IsP3_5TopFrontViewPass(topFront));
            Expect("P3-5 bottom back fail", !Libraries.Ppt3DModelRotationRules.IsP3_5TopFrontViewPass(bottomBack));
            Expect("P3-5 top back fail", !Libraries.Ppt3DModelRotationRules.IsP3_5TopFrontViewPass(topBack));
            Expect("P3-5 unset fail", !Libraries.Ppt3DModelRotationRules.IsP3_5TopFrontViewPass(unset));

            if (_failures == 0)
            {
                Console.WriteLine("PPSnapshotLifecycle smoke: OK");
                Environment.Exit(0);
            }

            Console.WriteLine("PPSnapshotLifecycle smoke: FAILED (" + _failures + ")");
            Environment.Exit(1);
        }

        private static void Expect(string name, bool condition)
        {
            if (condition)
            {
                Console.WriteLine("PASS " + name);
                return;
            }

            _failures++;
            Console.WriteLine("FAIL " + name);
        }
    }
}
