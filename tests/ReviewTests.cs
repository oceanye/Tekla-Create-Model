using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using CreateModuel;
using TestTekla;
using Tekla.Structures.Geometry3d;
using Tekla.Structures.Model;

internal static class ReviewTests
{
    private static int passed;

    private static int Main(string[] args)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        try
        {
            Run("Trial expiry includes the entire requested last day", DateBoundaries);
            Run("Invalid diameters and non-positive spacings are rejected", InvalidInputs);
            Run("Vertical spacings stop at the end margin", SpacingBoundaries);
            Run("Existing dense and middle spacing rules are retained", SpacingZones);
            Run("Four independent groups belong to the correct concrete parts", GroupOwnership);
            Run("Horizontal spacing and concrete depth use supplied values", HorizontalDistribution);
            Run("Unsupported beam geometry is rejected before insertion", InvalidGeometry);
            Run("The XAML has one working set of controls", () => CheckXaml(args[0]));
            Console.WriteLine("PASS: " + passed + " regression tests. No Tekla model was modified.");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }

    private static void Run(string name, Action test)
    {
        test();
        passed++;
        Console.WriteLine("PASS: " + name);
    }

    private static void Check(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }

    private static void Near(double expected, double actual)
    {
        Check(Math.Abs(expected - actual) < 1e-7, "Expected " + expected + ", actual " + actual);
    }

    private static void Reject(Action action)
    {
        try { action(); }
        catch (ArgumentException) { return; }
        throw new Exception("Expected invalid input to be rejected.");
    }

    private static PecRebarOptions Options(string vertical = "100", string horizontal = "175")
    {
        PecRebarOptions options;
        Check(PecRebarOptions.TryParse("10", vertical, "12", horizontal, out options), "Valid input rejected.");
        return options;
    }

    private static void DateBoundaries()
    {
        Check(!TrialPeriod.IsExpired(new DateTime(2026, 12, 18)), "Current development date expired.");
        Check(!TrialPeriod.IsExpired(new DateTime(2027, 12, 30)), "Last day excluded.");
        Check(!TrialPeriod.IsExpired(new DateTime(2027, 12, 30, 23, 59, 59).AddTicks(9999999)), "Last second excluded.");
        Check(TrialPeriod.IsExpired(new DateTime(2027, 12, 31)), "Expiry must begin the following day.");
        Check(TrialPeriod.IsExpired(new DateTime(2028, 1, 1)), "Following year must be expired.");
    }

    private static void InvalidInputs()
    {
        PecRebarOptions options;
        foreach (string invalid in new[] { null, "", "0", "-1", "abc", "NaN", "Infinity", "1e9999" })
        {
            Check(!PecRebarOptions.TryParse(invalid, "100", "12", "175", out options), "Invalid vertical diameter accepted.");
            Check(!PecRebarOptions.TryParse("10", "100", invalid, "175", out options), "Invalid horizontal diameter accepted.");
        }
        foreach (string invalid in new[] { null, "", "0", "-1", "abc", "0.5", "2147483648" })
        {
            Check(!PecRebarOptions.TryParse("10", invalid, "12", "175", out options), "Invalid vertical spacing accepted.");
            Check(!PecRebarOptions.TryParse("10", "100", "12", invalid, out options), "Invalid horizontal spacing accepted.");
        }
        Check(PecRebarOptions.TryParse(" 10.5 ", "100", "12", "175", out options), "Positive decimal diameter rejected.");
        Near(10.5, options.VerticalDiameter);
    }

    private static void SpacingBoundaries()
    {
        foreach (double length in new[] { 100.5, 201.0, 600.0, 1000.0, 3037.0, 10000.0 })
        foreach (string step in new[] { "1", "100", "1000" })
        {
            ArrayList gaps = Options(step).BuildVerticalSpacings(length);
            Check(gaps.Count > 0, "No spacing generated.");
            Check(gaps.Cast<object>().All(g => g is double && (double)g > 0), "Spacing must be a positive double.");
            Near(length - 100, gaps.Cast<double>().Sum());
        }
        foreach (double length in new[] { -1.0, 0.0, 99.0, 100.0, double.NaN, double.PositiveInfinity })
            Reject(() => Options().BuildVerticalSpacings(length));
    }

    private static void SpacingZones()
    {
        double[] gaps = Options().BuildVerticalSpacings(3000).Cast<double>().ToArray();
        Near(100, gaps[0]);
        Check(gaps.Contains(150.0), "Middle region must retain 150 mm gaps.");
        Check(gaps.All(gap => gap <= 150), "End spacing exceeded the selected limits.");
    }

    private static Beam Concrete()
    {
        return new Beam { StartPoint = new Point(100, 200, 1000), EndPoint = new Point(3100, 200, 1000) };
    }

    private static void GroupOwnership()
    {
        Beam left = Concrete();
        Beam right = Concrete();
        RebarGroup[] groups = PecRebarBuilder.CreateGroups(left, right, 600, 400, 20, Options());
        Check(groups.Distinct().Count() == 4, "Groups must be separate objects.");
        Check(ReferenceEquals(left, groups[0].Father) && ReferenceEquals(left, groups[2].Father), "Left owner incorrect.");
        Check(ReferenceEquals(right, groups[1].Father) && ReferenceEquals(right, groups[3].Father), "Right owner incorrect.");
        Near(150, groups[0].StartPoint.X);
        Near(3050, groups[0].EndPoint.X);
        Near(400, ((Point)((Polygon)groups[0].Polygons[0]).Points[0]).Y);
        Near(0, ((Point)((Polygon)groups[1].Polygons[0]).Points[0]).Y);
        groups[0].Spacings[0] = 42.0;
        Near(100, (double)groups[1].Spacings[0]);
    }

    private static void HorizontalDistribution()
    {
        RebarGroup[] groups = PecRebarBuilder.CreateGroups(Concrete(), Concrete(), 600, 400, 20, Options());
        foreach (RebarGroup group in groups.Skip(2))
        {
            Check(group.SpacingType == BaseRebarGroup.RebarGroupSpacingTypeEnum.SPACING_TYPE_TARGET_SPACE, "Wrong spacing mode.");
            Check(group.Spacings.Count == 1 && group.Spacings[0] is double, "Expected one double spacing.");
            Near(175, (double)group.Spacings[0]);
            Near(980, group.StartPoint.Z);
            Near(420, group.EndPoint.Z);
        }
    }

    private static void InvalidGeometry()
    {
        Beam slope = Concrete();
        slope.EndPoint.Z = 1500;
        Reject(() => PecRebarBuilder.CreateGroups(slope, Concrete(), 600, 400, 20, Options()));
        Beam shortBeam = Concrete();
        shortBeam.EndPoint = new Point(150, 200, 1000);
        Reject(() => PecRebarBuilder.CreateGroups(shortBeam, Concrete(), 600, 400, 20, Options()));
        Reject(() => PecRebarBuilder.CreateGroups(Concrete(), Concrete(), 40, 400, 20, Options()));
    }

    private static void CheckXaml(string root)
    {
        XDocument xaml = XDocument.Load(Path.Combine(root, "CreateModuel", "MainWindow.xaml"));
        XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
        var controls = xaml.Descendants().Where(e => e.Attribute(x + "Name") != null).ToArray();
        Check(controls.GroupBy(e => (string)e.Attribute(x + "Name")).All(g => g.Count() == 1), "Duplicate control name.");
        Check(controls.Count(e => (string)e.Attribute("Click") == "SelectPEC_Click") == 1, "Duplicate PEC button.");
        Check(controls.Count(e => (string)e.Attribute("Click") == "button_Click") == 1, "Duplicate model button.");
        foreach (string name in new[] { "RG_V_TextBox", "RG_H_TextBox", "RG_V_Sp_TextBox", "RG_H_Sp_TextBox" })
            Check(controls.Count(e => (string)e.Attribute(x + "Name") == name) == 1, "Missing rebar input: " + name);
        Check((string)controls.Single(e => (string)e.Attribute(x + "Name") == "button_hole_pipe").Attribute("IsEnabled") == "False", "Unimplemented editor must stay disabled.");
    }
}
