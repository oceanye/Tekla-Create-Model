# Tekla-Create-Model

将 Revit 导出数据导入 Tekla Structures 的 Windows 桌面工具，支持梁柱建模、轴网生成、PEC 构件及配筋、圆洞套管等操作。主程序使用 C# / WPF，目标框架为 .NET Framework 4.7.2，运行架构为 x64。

当前版本 **3.9.12**，以 [build/Version.props](build/Version.props) 为准；启动有效期截至 **2027-12-30（含当天）**。解决方案入口为 [Tekla-Create-Model.sln](Tekla-Create-Model.sln)。

CNC 已独立，原 `TestTekla/` 源码和 `CreateTeklaCNCSetup/` 安装包已清理，可在 Git 历史中查阅。主程序中沿用的 `TestTekla` 命名空间不代表仍包含 CNC 项目。

## 环境要求

完整环境清单及本机验证版本见 [requirements.txt](requirements.txt)，NuGet 包版本见 [packages.config](CreateModuel/packages.config)。

| 使用场景 | 所需环境 |
| --- | --- |
| 运行程序 | Windows x64、.NET Framework 4.7.2 或兼容的更高 4.x 运行时、Tekla Structures 2016，以及配套 Revit 导出数据库 |
| 编译和测试 | 上述环境、Git、PowerShell 7、Visual Studio 2022 的“.NET 桌面开发”组件、.NET Framework 4.7.2 开发包 |
| 生成安装包 | 上述开发环境及 Microsoft Visual Studio Installer Projects 扩展，需包含 `DisableOutOfProcBuild.exe` |

Tekla API 当前引用固定目录 `C:\Program Files\Tekla Structures\2016\nt\bin\plugins`。安装在其他目录时，须调整 [应用工程](CreateModuel/Tekla_Model-Create_Tekla_Model.csproj) 中的引用路径；`tests/run-tests.ps1` 另支持 `-TeklaApiPath`。其他 Tekla 版本尚未验证。

随项目保存的 `System.Data.SQLite.dll` 为 AMD64 版本，Debug 和 Release 均按 x64 编译；解决方案配置名称仍为 `Any CPU`。

## 安装与使用

### 安装程序

将同一次构建输出的 MSI 和 `setup.exe` 放在同一目录后运行 `setup.exe`；具备 .NET Framework 环境时也可直接运行 MSI。默认安装目录为 `C:\Program Files\GBS_Software\CreateTeklaModel`，卸载入口为 Windows“已安装的应用”。

安装包由下文的正式打包脚本生成，位于本地 `artifacts/setup/Release/`。Git 源码仓库不包含生成的安装包；克隆源码后需要构建，或另行取得分发包。

### 准备输入

运行前先打开 Tekla Structures 2016 的目标模型，并准备与本程序数据结构匹配的 Revit 导出数据库。仓库不附带 `RevitData.db`，也不包含生成该数据库的 Revit 导出插件。

当前代码仍有两个固定数据路径，部署时须对应准备：

| 数据 | 当前读取位置 | 说明 |
| --- | --- | --- |
| Revit 导出数据库 | `C:\ProgramData\Autodesk\Revit\Addins\2018\数据库\RevitData.db` | `MainWindow.DbPath` 指定根目录；数据库需包含梁柱截面、构件、标高和轴网等表 |
| H 型钢标准截面表 | `D:\Program Files\GBS_Software\CreateTeklaModel\H_Profile_Standard.txt` | `Import_Standard_ProfileList` 指定；文件随安装包放在程序目录，但代码仍读取此 D 盘路径 |

**默认 C 盘安装不会自动满足截面表的 D 盘读取路径。** 目前需将随附的 [H_Profile_Standard.txt](CreateModuel/H_Profile_Standard.txt) 放到该位置；没有 D 盘时，需调整上述源码路径后重新构建。两处路径暂未提供界面配置。

### 建模流程

1. 在模型副本中检查输入数据、材料及截面目录。生成模型会删除现有轴网并按输入重新创建轴网，因此首次验证请使用模型副本。
2. 启动 `CreateModuel.exe`，设置梁中心线偏移、圆管支撑对齐、默认钢材、构件颜色和套管选项，点击“生成模型”。
3. 如果提示截面缺失，程序会在当前 Tekla 模型目录生成 `截面文件.lis` 并退出。按提示导入 Tekla 截面目录后，重新启动程序并执行建模。
4. 使用“选择生成PEC”时，填写钢筋直径和间距，再按选择提示操作。当前新增配筋支持长度大于 100 mm 的水平 H 型钢梁；完成后检查钢筋、混凝土和装配关系。

“PEC 墙”提供现有墙形及型钢参数入口，其真实模型输出仍需实机核查。“修改套管尺寸”尚未实现，按钮保持禁用；圆洞套管生成沿用固定尺寸对照逻辑，`HOLE_PIPE_TABLE.dat` 尚未接入。

## 从源码构建

按 [requirements.txt](requirements.txt) 安装开发环境后，在 PowerShell 7 中执行：

~~~powershell
git clone https://github.com/oceanye/Tekla-Create-Model.git
if ($LASTEXITCODE -ne 0) { throw '克隆失败' }
Set-Location Tekla-Create-Model

$ErrorActionPreference = 'Stop'
$vswhere = "${env:ProgramFiles(x86)}/Microsoft Visual Studio/Installer/vswhere.exe"
$msbuild = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild/**/Bin/MSBuild.exe' | Select-Object -First 1
if (-not $msbuild) { throw '未找到 Visual Studio MSBuild' }

& $msbuild CreateModuel/Tekla_Model-Create_Tekla_Model.csproj /t:Restore /p:RestorePackagesConfig=true "/p:SolutionDir=$PWD/" /v:minimal
if ($LASTEXITCODE -ne 0) { throw 'NuGet 恢复失败' }
& $msbuild CreateModuel/Tekla_Model-Create_Tekla_Model.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
if ($LASTEXITCODE -ne 0) { throw 'Release 构建失败' }
~~~

应用输出为 `CreateModuel/bin/Release/CreateModuel.exe`。NuGet 依赖恢复到根目录 `packages/`，不提交到 Git。也可打开解决方案构建；仅编译应用时使用上述 `.csproj` 命令，生成 `.vdproj` 安装工程须使用带 Installer Projects 扩展的 Visual Studio。

构建会自动写入版本、Git 提交和时间。普通调试构建允许未提交修改，并在构建标识中标为 `.dirty`；正式打包要求干净的 Git 工作区。

## 检查与验证范围

在仓库根目录完成 Release 构建后执行：

~~~powershell
pwsh -File tests/run-tests.ps1
if ($LASTEXITCODE -ne 0) { throw '回归测试失败' }
pwsh -File tests/run-dependency-smoke.ps1
if ($LASTEXITCODE -ne 0) { throw '依赖冒烟测试失败' }
pwsh -File tests/test-release-tools.ps1
if ($LASTEXITCODE -ne 0) { throw '发布工具检查失败' }
~~~

| 检查 | 覆盖内容 |
| --- | --- |
| `run-tests.ps1` | 8 项回归：截止日期、配筋输入、间距边界、钢筋所属构件、重复界面控件等；使用本机 Tekla 2016 API，无需打开 Tekla |
| `run-dependency-smoke.ps1` | 2 项检查：NPOI / SharpZipLib 的 XLSX 读写、x64 SQLite 内存查询；读取 Release 输出及绑定重定向 |
| `test-release-tools.ps1` | 4 项检查：脚本及版本一致性、版本升级、非法或重复版本拒绝、产物目录边界 |
| 正式打包脚本 | MSI 产品版本、x64 标记、.NET 前置条件、文件清单及管理提取后的逐文件 SHA-256 校验 |

3.9.12 已通过 Debug / Release 构建、上述 14 项检查，以及 MSI 管理提取后 20 个运行文件的逐一校验。尚未执行真实 Tekla 模型写入或完整安装升级测试；这些检查不替代目标环境中的模型结果与安装验证。

配筋继续使用既有端部三分之一区域、中部 150 mm 间距、50 mm 端距、材料及保护层参数，具体规则见 [PecRebarOptions.cs](CreateModuel/PecRebarOptions.cs) 和 [PecRebarBuilder.cs](CreateModuel/PecRebarBuilder.cs)。这些参数未在本次整理中进行结构设计核定。

## 安装包、版本与溯源

使用 [scripts/set-version.ps1](scripts/set-version.ps1) 统一升级版本，下一版示例：

~~~powershell
pwsh -File scripts/set-version.ps1 -Version 3.9.13
~~~

更新源码后，同步检查 README 和 requirements，完成上文构建与测试，再提交所有拟发布的修改。确认 `git status --short` 无输出后生成正式包：

~~~powershell
pwsh -File scripts/build-installer.ps1
~~~

正式输出统一为：

~~~text
artifacts/setup/Release/<版本>/<Git 提交前 12 位>/
  CreateTeklaModel-<版本>-x64.msi
  setup.exe
  release.json
  SHA256SUMS.txt
~~~

| 位置 | 可以追溯的信息 |
| --- | --- |
| 窗口标题及悬停提示 | 产品版本及含完整 Git 提交的构建标识 |
| 程序目录 `build-info.json` | 版本、完整提交、未提交修改标记、UTC 构建时间、配置、架构和 Tekla API 版本 |
| 分发目录 `release.json` | 源码提交、MSI 产品标识、包文件与安装文件的 SHA-256 |
| 分发目录 `SHA256SUMS.txt` | MSI、`setup.exe` 和 `release.json` 的校验值 |

可用 `Get-FileHash -Algorithm SHA256 <文件路径>` 与清单核对分发文件。核查已安装来源时，以安装目录内的 `build-info.json` 和相应分发包的 `release.json` 为准。

已经验证的 3.9.12 安装包对应提交 [d988c263580c](https://github.com/oceanye/Tekla-Create-Model/commit/d988c263580cdf051ac182d96af0b290c3b0a7b9)。之后的纯文档更新不会改变既有安装包的提交标识。重新发布程序时递增版本，保留旧包及其清单；不要将旧产物改标成新的提交。

打包脚本会拒绝未提交源码、覆盖已有输出，以及本地产物记录中同一版本对应不同提交的情况。该检查基于当前机器的 `artifacts/` 记录，跨机器发布还需统一维护版本分配。详细流程、MSI 升级标识和日志位置见 [安装工程说明](CreateModuelSetup/README.md)。

## 仓库目录

| 目录 / 文件 | 用途 |
| --- | --- |
| `CreateModuel/` | 当前 WPF 建模程序、数据文件及 NuGet 依赖清单 |
| `CreateModuelSetup/` | 安装工程及说明，仅保存源码 |
| `build/` | 统一版本和自动生成构建标识的 MSBuild 文件 |
| `scripts/` | 版本升级、安装打包和 MSI 校验工具 |
| `tests/` | 回归、依赖及发布工具检查 |
| `requirements.txt` | 运行、开发和打包环境要求 |
| `PlatformCollect/`、`WinformTekla/` | 保留的历史独立项目，未纳入当前解决方案 |
| `artifacts/` | 本地安装包、日志及历史归档，已忽略 |

2026-12-18 已整合两个开发快照，并保留 `review/tekla-create-model2022-20261218` 和 `review/tekla-create-model-20261218` 两个检查分支。原安装压缩包在整理机器上保留于 `artifacts/archive/legacy-model-installers/`，不随 Git 克隆分发。

## 常见问题

- **缺少 Tekla 程序集 / 无法连接模型**：检查 Tekla 2016 安装、工程 API 引用路径和当前打开的模型；其他版本需要单独适配验证。
- **`BadImageFormatException` / SQLite 无法加载**：核对进程为 x64，并使用同一构建输出的依赖文件。
- **数据库打不开或缺少表**：核对固定数据库路径及导出数据结构，不能用空数据库替代。
- **H 型钢截面匹配异常**：先核对 D 盘截面表路径；当前读取异常会返回空列表，未必显示明确的文件错误。
- **提示“测试版本已更新调整，请联系相关工程师”**：启动日期超过 2027-12-30，逻辑位于 [TrialPeriod.cs](CreateModuel/TrialPeriod.cs)。
- **正式打包拒绝执行**：检查工作区状态、版本是否已用于其他提交，以及相同输出是否已经存在；不要删除历史清单以复用版本号。
