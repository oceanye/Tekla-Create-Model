using System;
using System.Collections;
using Tekla.Structures.Geometry3d;
using Tekla.Structures.Model;

namespace TestTekla
{
    internal static class PecRebarBuilder
    {
        // 只构造属性，不写入模型，便于在插入任何构件前完成校验。
        internal static RebarGroup[] CreateGroups(Beam leftConcrete, Beam rightConcrete,
            double height, double width, double flangeThickness, PecRebarOptions options)
        {
            if (options == null) throw new ArgumentNullException(nameof(options));
            if (leftConcrete == null || rightConcrete == null)
                throw new ArgumentException("缺少 PEC 混凝土构件。");
            if (!(height > 2 * flangeThickness) || !(width > 0) || !(flangeThickness > 0)
                || double.IsInfinity(height) || double.IsInfinity(width))
                throw new ArgumentException("PEC 截面尺寸无效。");

            Point start = leftConcrete.StartPoint;
            Point end = leftConcrete.EndPoint;
            if (Math.Abs(end.Z - start.Z) > 1e-6)
                throw new ArgumentException("当前 PEC 配筋仅支持水平梁，请勿选择斜梁或竖向构件。");

            double length = Distance.PointToPoint(start, end);
            ArrayList verticalSpacings = options.BuildVerticalSpacings(length);
            Vector direction = new Vector(end - start).GetNormal();
            Vector lateral = Vector.Cross(new Vector(start - end), new Vector(0, 0, 1)).GetNormal();
            Point firstBar = start + direction * PecRebarOptions.EndMargin;
            Point lastBar = end - direction * PecRebarOptions.EndMargin;

            var groups = new RebarGroup[4];
            for (int side = 0; side < 2; side++)
            {
                double sign = side == 0 ? 1.0 : -1.0;
                Beam father = side == 0 ? leftConcrete : rightConcrete;
                Vector sideOffset = lateral * (sign * width / 2);
                groups[side] = CreateGroup(father, "1", options.VerticalSize, 2,
                    BaseRebarGroup.RebarGroupSpacingTypeEnum.SPACING_TYPE_EXACT_SPACINGS,
                    new ArrayList(verticalSpacings), firstBar, lastBar,
                    firstBar + sideOffset - new Vector(0, 0, flangeThickness),
                    firstBar + sideOffset - new Vector(0, 0, height - flangeThickness),
                    side == 0 ? 15.0 : -15.0 - options.VerticalDiameter);

                groups[side + 2] = CreateGroup(father, "2", options.HorizontalSize, 3,
                    BaseRebarGroup.RebarGroupSpacingTypeEnum.SPACING_TYPE_TARGET_SPACE,
                    new ArrayList { (double)options.HorizontalSpacing },
                    start - new Vector(0, 0, flangeThickness),
                    start - new Vector(0, 0, height - flangeThickness),
                    start + sideOffset - new Vector(0, 0, flangeThickness),
                    end + sideOffset - new Vector(0, 0, flangeThickness),
                    side == 0 ? -20.0 : 20.0);
                groups[side + 2].ExcludeType = BaseRebarGroup.ExcludeTypeEnum.EXCLUDE_TYPE_BOTH;
            }
            return groups;
        }

        private static RebarGroup CreateGroup(Beam father, string name, string size, int color,
            BaseRebarGroup.RebarGroupSpacingTypeEnum spacingType, ArrayList spacings,
            Point start, Point end, Point barStart, Point barEnd, double onPlaneOffset)
        {
            var group = new RebarGroup
            {
                Father = father,
                Name = name,
                Size = size,
                Grade = "HRB400",
                Class = color,
                SpacingType = spacingType,
                Spacings = spacings,
                StartPoint = start,
                EndPoint = end,
                OnPlaneOffsets = new ArrayList { onPlaneOffset }
            };
            group.RadiusValues.Add(0.0);
            var polygon = new Polygon();
            polygon.Points.Add(barStart);
            polygon.Points.Add(barEnd);
            group.Polygons.Add(polygon);
            return group;
        }
    }
}
