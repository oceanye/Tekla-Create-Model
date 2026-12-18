using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;

namespace CreateModuel
{
    /// <summary>
    /// App.xaml 的交互逻辑
    /// </summary>
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            if (TrialPeriod.IsExpired(DateTime.Now))
            {
                MessageBox.Show("测试版本已更新调整，请联系相关工程师。");
                Shutdown();
                return;
            }
            base.OnStartup(e);
        }
    }
}
