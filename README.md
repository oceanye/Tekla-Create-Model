# Tekla-Create-Model

用于将 Revit 导出数据导入 Tekla，并创建梁柱、PEC 构件和套管的 Windows 桌面工具。

版本以 `build/Version.props` 为准。解决方案入口为 `Tekla-Create-Model.sln`；CNC 已独立，其旧源码目录 `TestTekla/` 和旧安装包 `CreateTeklaCNCSetup/` 已清理。当前建模程序保留原有命名空间以避免无关改动。

## 安装包与溯源

使用 `pwsh -File scripts/build-installer.ps1` 生成正式安装包。输出统一到 `artifacts/setup/Release/<版本>/<提交>/`，包含 MSI、setup.exe、release.json 和 SHA256SUMS.txt。安装工程目录不再混放安装包。

打包要求所有源码已提交，并核验 MSI 内每个文件与本次构建一致。安装后可在程序目录的 `build-info.json` 查看版本、完整 Git 提交和构建时间。后续用 `pwsh -File scripts/set-version.ps1 -Version 3.9.13` 统一递增版本，测试并提交后再打包。完整说明见 [安装工程说明](CreateModuelSetup/README.md)。

## 构建与检查

- Windows x64、Visual Studio 2022 的“.NET 桌面开发”组件及 .NET Framework 4.7.2 开发包。
- Tekla Structures 2016；当前项目引用 `C:\Program Files\Tekla Structures\2016\nt\bin\plugins` 下的 API 程序集。
- NuGet 依赖版本列在 `CreateModuel/packages.config`，由 MSBuild 恢复到仓库根目录的 `packages/`。该目录不提交。
- 项目随附的 `System.Data.SQLite.dll` 是 AMD64 版本，因此 Debug 和 Release 均以 x64 进程运行；解决方案配置名称仍为 `Any CPU`。

在仓库根目录的 PowerShell 中执行：

```powershell
$vswhere = "${env:ProgramFiles(x86)}/Microsoft Visual Studio/Installer/vswhere.exe"
$msbuild = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild/**/Bin/MSBuild.exe' | Select-Object -First 1
& $msbuild CreateModuel/Tekla_Model-Create_Tekla_Model.csproj /t:Restore /p:RestorePackagesConfig=true "/p:SolutionDir=$PWD/" /v:minimal
& $msbuild CreateModuel/Tekla_Model-Create_Tekla_Model.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
./tests/run-tests.ps1
./tests/run-dependency-smoke.ps1
./tests/test-release-tools.ps1
```

应用输出为 `CreateModuel/bin/Release/CreateModuel.exe`。以上命令构建应用本身；`.vdproj` 安装包还需 Visual Studio Installer Projects 扩展。运行建模功能前需打开匹配版本的 Tekla 模型，并准备应用所需的 Revit 导出数据库。

回归测试无需打开 Tekla，也不会向模型插入对象。测试使用本机 2016 API 的实际对象类型，覆盖截止日期、配筋输入、间距边界、钢筋所属构件及重复界面控件。可通过 `-TeklaApiPath` 指定测试所用 API 目录。

依赖冒烟测试读取 Release 输出及其绑定重定向配置，在内存中验证 NPOI/SharpZipLib 的 XLSX 读写和 x64 SQLite 查询。

## 2026-12-18 分支整合

- `review/tekla-create-model2022-20261218` 的提交已经包含在原 `main` 历史中。
- `review/tekla-create-model-20261218` 的本地开发记录已合并，两个保存分支继续保留。
- 启动有效期截至 **2027-12-30（含当天）**，从 2027-12-31 起提示过期。
- 清理重复界面控件；配筋输入在创建任何模型对象前校验。水平钢筋采用输入间距，左右钢筋分别归属对应的混凝土构件。
- 保留原配筋规则中的端部三分之一区域、中部 150 mm 间距、50 mm 端距、材料及保护层参数。这些是既有建模参数，不是本次核定的结构设计值。
- 当前新增配筋只支持水平 H 型钢梁，长度须大于 100 mm；不支持的几何会提示错误。真实 Tekla 模型中的几何、钢筋目录及装配结果仍需实机检查。
- “修改套管尺寸”原来只有占位处理函数，目前保持禁用。`HOLE_PIPE_TABLE.dat` 留作历史数据，尚未接入运行逻辑；现有圆洞套管生成仍沿用原固定对照逻辑。
- 截面文件生成失败后会立即停止本次导入，并释放文件句柄，避免继续提示导入不完整文件。
- 当前应用的 SharpZipLib 从 1.3.2 更新至兼容 .NET Framework 的 1.3.3，以修复 NuGet 审计检出的路径遍历问题，参见 [修复公告](https://github.com/advisories/GHSA-m22m-h4rf-pwq3)。

间距分布类型参照 [Tekla API 定义](https://developer.tekla.com/doc/tekla-structures/2026/base-rebar-group-rebar-group-spacing-type-enum-enumeration-70811)，并使用本机 Tekla 2016 SDK 编译验证。未执行真实模型写入；安装包验证包括管理提取和文件校验，不会在本机安装产品。
