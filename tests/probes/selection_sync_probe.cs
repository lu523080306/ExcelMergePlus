using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Windows;
using FastWpfGrid;
using Microsoft.Practices.Unity;

// 回归：左右网格选择同步
//   1) 隐藏行模式下 real/model 坐标混用
//   2) 当前格不变时选择集合未镜像（点当前格所在整行 / Shift / Ctrl 多选）
// 通过反射直接调用生产 handler OnSelectedCellChanged，确保改回旧实现会红。
class ProbeModel : FastGridModelBase
{
    private readonly int rows;
    private readonly int cols;

    public ProbeModel(int rows, int cols)
    {
        this.rows = rows;
        this.cols = cols;
    }

    public override int RowCount { get { return rows; } }
    public override int ColumnCount { get { return cols; } }
}

static class SelectionSyncProbe
{
    static int fails = 0;

    static void Check(string name, bool ok, string detail)
    {
        Console.WriteLine((ok ? "  [OK]  " : "  [FAIL] ") + name + (ok ? "" : "  ==> " + detail));
        if (!ok) fails++;
    }

    static string Describe(FastGridControl grid)
    {
        return string.Join(",", grid.SelectedCells
            .Select(c => "(" + c.Row + "," + c.Column + ")")
            .OrderBy(s => s));
    }

    static void Sync(FastGridControl sender, FastGridControl dest, IUnityContainer container,
        Type handlerType, Type argsType, object targetType, object handler)
    {
        var args = Activator.CreateInstance(
            argsType,
            BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
            null,
            new object[] { sender, container, targetType },
            null);

        handlerType.GetMethod("OnSelectedCellChanged").Invoke(handler, new object[] { args });
    }

    [STAThread]
    static int Main()
    {
        Console.WriteLine("== [场景] 隐藏行 + 当前格不变时的左右选择同步 ==");

        // 两个网格共享同一份模型与隐藏布局（“只显示差异”/大表显示窗口时两侧一致）
        var model = new ProbeModel(10, 2);
        var sender = new FastGridControl();
        sender.Model = model;
        var dest = new FastGridControl();
        dest.Model = model;

        // 隐藏模型行 1、3
        model.SetRowArrange(new HashSet<int> { 1, 3 }, new HashSet<int>());

        var container = new UnityContainer();
        container.RegisterInstance(typeof(FastGridControl), "src", dest, new ContainerControlledLifetimeManager());

        var gui = typeof(ExcelMerge.GUI.App).Assembly;
        var handlerType = gui.GetType("ExcelMerge.GUI.Views.DiffViewEventHandler", true);
        var handler = Activator.CreateInstance(
            handlerType,
            BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
            null,
            new object[] { "src" },
            null);

        var argsType = gui.GetType("ExcelMerge.GUI.Views.DiffViewEventArgs`1", true)
            .MakeGenericType(typeof(FastGridControl));
        var targetType = Enum.Parse(gui.GetType("ExcelMerge.GUI.Views.TargetType", true), "All");

        // A. 先选中单个格子：同步当前格 + 选择
        sender.CurrentCell = new FastGridCellAddress(2, 0);
        Sync(sender, dest, container, handlerType, argsType, targetType, handler);

        Check("sender 选中 real 行 2", sender.SelectedCells.Single().Row.Value == 2,
            "real=" + sender.SelectedCells.Single().Row);
        Check("GetSelectedModelCells 返回模型行 4（real≠model）",
            sender.GetSelectedModelCells().Single().Row.Value == 4,
            "model=" + sender.GetSelectedModelCells().Single().Row);
        Check("A 单格同步：当前格 real(2,0)",
            dest.CurrentCell.Row.Value == 2 && dest.CurrentCell.Column.Value == 0,
            "current=" + Describe(dest));
        Check("A 单格同步：选择 (2,0)",
            Describe(dest) == "(2,0)", "dest=[" + Describe(dest) + "]");

        // B. 再点“当前格所在整行”的行头：CurrentCell 不变，只有选择集合变
        sender.SetSelectedCells(new[]
        {
            new FastGridCellAddress(2, 0),
            new FastGridCellAddress(2, 1),
        });
        Sync(sender, dest, container, handlerType, argsType, targetType, handler);

        Check("B 当前格不变也要镜像整行选择",
            Describe(dest) == "(2,0),(2,1)",
            "dest=[" + Describe(dest) + "]，应为 [(2,0),(2,1)]");

        // C. Ctrl 取消一格：选择集合收缩也要镜像（不能只加不减）
        sender.SetSelectedCells(new[] { new FastGridCellAddress(2, 0) });
        Sync(sender, dest, container, handlerType, argsType, targetType, handler);

        Check("C 取消选择也要镜像",
            Describe(dest) == "(2,0)",
            "dest=[" + Describe(dest) + "]，应为 [(2,0)]");

        // D. 换到别的行：当前格变化时仍按 real 坐标同步
        sender.CurrentCell = new FastGridCellAddress(4, 1);
        Sync(sender, dest, container, handlerType, argsType, targetType, handler);

        Check("D 换行后当前格 real(4,1)",
            dest.CurrentCell.Row.Value == 4 && dest.CurrentCell.Column.Value == 1,
            "current=(" + dest.CurrentCell.Row + "," + dest.CurrentCell.Column + ")");
        Check("D 换行后选择 (4,1)",
            Describe(dest) == "(4,1)", "dest=[" + Describe(dest) + "]");

        // E. 右键点在数据区外（网格空白处）：点击侧清空选择并写入越界当前格，
        //    另一侧必须一起清空；不能因越界保护而单边保留。
        var modelE = new ProbeModel(10, 3);
        var senderE = new FastGridControl();
        senderE.Model = modelE;
        var destE = new FastGridControl();
        destE.Model = modelE;

        var containerE = new UnityContainer();
        containerE.RegisterInstance(typeof(FastGridControl), "src", destE, new ContainerControlledLifetimeManager());
        var handlerE = Activator.CreateInstance(
            handlerType,
            BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
            null,
            new object[] { "src" },
            null);

        senderE.CurrentCell = new FastGridCellAddress(2, 0);
        Sync(senderE, destE, containerE, handlerType, argsType, targetType, handlerE);
        Check("E 前置：两侧选中 (2,0)",
            Describe(senderE) == "(2,0)" && Describe(destE) == "(2,0)",
            "src=[" + Describe(senderE) + "] dst=[" + Describe(destE) + "]");

        // 模拟 OnMouseRightButtonDown 的空白区域分支：清空选择 + 写入越界当前格
        var phantom = new FastGridCellAddress(15, 1);
        typeof(FastGridControl)
            .GetField("_currentCell", BindingFlags.Instance | BindingFlags.NonPublic)
            .SetValue(senderE, phantom);
        senderE.SetSelectedCells(new[] { phantom });

        Sync(senderE, destE, containerE, handlerType, argsType, targetType, handlerE);
        Check("E 右键表外：另一侧同步清空",
            !destE.SelectedCells.Any() && destE.CurrentCell.IsEmpty,
            "dest current=(" + destE.CurrentCell.Row + "," + destE.CurrentCell.Column + ") sel=[" + Describe(destE) + "]");

        Console.WriteLine();
        if (fails == 0) { Console.WriteLine("ALL PASS"); return 0; }
        Console.WriteLine("FAILS=" + fails);
        return fails;
    }
}
