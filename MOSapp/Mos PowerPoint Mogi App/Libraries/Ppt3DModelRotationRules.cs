using System;

namespace Libraries
{
    /// <summary>P3-5 上前面ビュー（Model3D 回転）の COM 非依存判定。</summary>
    public static class Ppt3DModelRotationRules
    {
        public const float P3_5TopFrontModelRotationX = 20f;
        public const float P3_5TopFrontModelRotationY = 0f;
        public const float P3_5TopFrontModelRotationZ = 0f;
        public const float P3_5ModelRotationToleranceDeg = 2f;

        public struct RotationSample
        {
            public bool HasModel3D;
            public float Model3DRotationX;
            public float Model3DRotationY;
            public float Model3DRotationZ;
        }

        /// <summary>P3-5: 上前面は Model3D が (20,0,0)° 付近。</summary>
        public static bool IsP3_5TopFrontViewPass(in RotationSample sample)
        {
            if (!sample.HasModel3D)
                return false;
            if (Math.Abs(sample.Model3DRotationX - P3_5TopFrontModelRotationX) > P3_5ModelRotationToleranceDeg)
                return false;
            if (Math.Abs(sample.Model3DRotationY - P3_5TopFrontModelRotationY) > P3_5ModelRotationToleranceDeg)
                return false;
            if (Math.Abs(sample.Model3DRotationZ - P3_5TopFrontModelRotationZ) > P3_5ModelRotationToleranceDeg)
                return false;
            return true;
        }
    }
}