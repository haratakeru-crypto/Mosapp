using System;
using PptShape = Microsoft.Office.Interop.PowerPoint.Shape;

namespace Libraries
{
    /// <summary>P3-5: 3D モデル図形から Model3D 回転を読み取る。</summary>
    public static class Ppt3DModelRotationProbe
    {
        public static bool TrySampleModel3DRotation(PptShape modelShape, out Ppt3DModelRotationRules.RotationSample sample)
        {
            sample = default;
            if (modelShape == null) return false;

            try
            {
                dynamic dynShape = modelShape;
                dynamic m3d = dynShape.Model3D;
                if (m3d != null)
                {
                    sample.HasModel3D = true;
                    sample.Model3DRotationX = ReadFloat(() => (float)m3d.RotationX);
                    sample.Model3DRotationY = ReadFloat(() => (float)m3d.RotationY);
                    sample.Model3DRotationZ = ReadFloat(() => (float)m3d.RotationZ);
                }
            }
            catch { }

            return sample.HasModel3D;
        }

        private static float ReadFloat(Func<float> read)
        {
            try { return read(); }
            catch { return float.NaN; }
        }
    }
}