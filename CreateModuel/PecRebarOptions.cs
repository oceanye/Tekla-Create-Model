using System;
using System.Collections;
using System.Globalization;

namespace TestTekla
{
    internal sealed class PecRebarOptions
    {
        internal const double EndMargin = 50.0;
        internal string VerticalSize { get; private set; }
        internal string HorizontalSize { get; private set; }
        internal double VerticalDiameter { get; private set; }
        internal int VerticalSpacing { get; private set; }
        internal int HorizontalSpacing { get; private set; }

        internal static bool TryParse(string verticalSize, string verticalSpacing,
            string horizontalSize, string horizontalSpacing, out PecRebarOptions options)
        {
            options = null;
            double verticalDiameter;
            double horizontalDiameter;
            int verticalStep;
            int horizontalStep;
            if (!TryPositiveDiameter(verticalSize, out verticalDiameter)
                || !TryPositiveDiameter(horizontalSize, out horizontalDiameter)
                || !int.TryParse(verticalSpacing, out verticalStep) || verticalStep <= 0
                || !int.TryParse(horizontalSpacing, out horizontalStep) || horizontalStep <= 0)
            {
                return false;
            }

            options = new PecRebarOptions
            {
                VerticalSize = verticalSize.Trim(),
                HorizontalSize = horizontalSize.Trim(),
                VerticalDiameter = verticalDiameter,
                VerticalSpacing = verticalStep,
                HorizontalSpacing = horizontalStep
            };
            return true;
        }

        private static bool TryPositiveDiameter(string text, out double diameter)
        {
            return double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, out diameter)
                && diameter > 0 && !double.IsInfinity(diameter) && !double.IsNaN(diameter);
        }

        internal ArrayList BuildVerticalSpacings(double length)
        {
            if (double.IsNaN(length) || double.IsInfinity(length) || length <= 2 * EndMargin)
            {
                throw new ArgumentOutOfRangeException(nameof(length), "PEC 梁长度必须大于 100 mm。");
            }

            var spacings = new ArrayList();
            double position = EndMargin;
            double lastPosition = length - EndMargin;
            while (position < lastPosition)
            {
                // 保留原分支的两端三分之一区域及中部 150 mm 间距规则。
                double step = position < length / 3 || position > length * 2 / 3
                    ? VerticalSpacing : 150.0;
                double nextPosition = Math.Min(position + step, lastPosition);
                if (nextPosition <= position)
                {
                    throw new ArgumentOutOfRangeException(nameof(length), "PEC 梁长度超出可处理范围。");
                }
                // Tekla 的间距列表使用 double；最后一档不得越过末端预留位置。
                spacings.Add(nextPosition - position);
                position = nextPosition;
            }
            return spacings;
        }
    }
}
