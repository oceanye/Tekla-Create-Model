# 安装工程

本目录只存放安装工程和说明，当前版本由 `build/Version.props` 管理。
旧的 `Debug.rar`、`生成tekla模型.rar` 已移到本地 `artifacts/archive/legacy-model-installers/`，不再纳入源码。
已独立的 CNC 项目和安装包已从本仓库移除，可在清理前的 Git 历史中查阅。

正式打包使用仓库根目录的命令：

```powershell
pwsh -File scripts/build-installer.ps1
```

需要 Visual Studio 2022、Microsoft Visual Studio Installer Projects、.NET Framework 4.7.2 开发包、Tekla 2016 API 和 PowerShell 7。完整环境要求见 [requirements.txt](../requirements.txt)，固定数据路径及部署步骤见 [项目 README](../README.md#安装与使用)。
脚本会使用微软的 `DisableOutOfProcBuild.exe` 设置当前 VS 实例的命令行打包选项。

唯一正式输出位置：

```text
artifacts/setup/Release/<版本>/<Git 提交前 12 位>/
  CreateTeklaModel-<版本>-x64.msi
  setup.exe
  release.json
  SHA256SUMS.txt
```

将 MSI 与 setup.exe 放在一起分发。运行 setup.exe 可检查/获取 .NET Framework 4.7.2；已具备前置环境时也可直接运行 MSI。
通过 Windows“已安装的应用”卸载，不再复制系统 msiexec.exe 或提供绑定旧 ProductCode 的卸载快捷方式。

脚本会重新构建 Release，只包含明确列出的运行文件，排除 PDB、SDK XML 文档和旧安装包。临时副本使用独立 PackageCode，不修改源码中的安装工程。
生成后读取 MSI 产品版本、x64 标记、前置条件和文件表；执行 `/a` 管理提取并逐文件比较 SHA-256，不进行产品安装。
只有检查通过且源码仍对应原提交，才生成正式输出。工作区不干净或目标目录已存在时拒绝打包，以免把临时修改标成正式版本或覆盖历史产物。如果本机已有同版本的 `release.json` 指向其他提交，脚本也会拒绝复用版本号；跨机器发布须统一管理版本，因为本机检查无法发现其他机器上的产物。

Visual Studio 直接生成的安装包只放到 `artifacts/installer-work/Release/`，供调试使用；正式发布须使用脚本，获取提交记录和校验清单。
Debug 解决方案构建不自动打包。安装工程使用 Release 文件，避免误发调试版。日志位于 `artifacts/logs/`。

升级版本：

```powershell
pwsh -File scripts/set-version.ps1 -Version 3.9.13
# 检查、测试并提交源码后：
pwsh -File scripts/build-installer.ps1
```

版本格式为 `主版本.次版本.修订号`，必须递增。脚本同步 MSI 版本和名称、更新 ProductCode，并保留 UpgradeCode 以升级现有安装。
程序程序集/文件版本自动变为 `<版本>.0`，产品版本包含完整 Git 提交；窗口标题显示产品版本，悬停可查看构建标识。
安装目录中的 `build-info.json` 记录版本、完整提交、是否有未提交修改、构建时间和平台。分发目录中的 `release.json` 还记录 MSI 产品标识及所有安装文件的 SHA-256，可用于核对用户实际安装的来源。

已核验的 3.9.12 安装包对应提交 `d988c263580cdf051ac182d96af0b290c3b0a7b9`。后续 README 或环境清单的提交不会改变既有安装包来源；重新发布程序时递增版本，不重写旧包及其清单。

微软参考：[命令行构建安装项目](https://learn.microsoft.com/en-us/visualstudio/ide/reference/build-devenv-exe)、[MSI 版本字段](https://learn.microsoft.com/en-us/windows/win32/msi/productversion)、[ProductCode](https://learn.microsoft.com/en-us/windows/win32/msi/productcode)。
