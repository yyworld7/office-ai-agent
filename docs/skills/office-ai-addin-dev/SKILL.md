<!--
本技能在两处维护，内容保持一致：
1. 仓库正本：docs/skills/office-ai-addin-dev/SKILL.md（随代码演进，提交入库）
2. 会话技能副本：/root/.dsh/skills/office-ai-addin-dev/SKILL.md
-->
---
name: office-ai-addin-dev
description: |
  给 office-ai-agent（AiHelper.sln，VB.NET + VSTO + .NET Framework 4.7.2）添加功能时的端到端交付技能：
  Office 2007 PIA 兼容规则、vdproj/MSI 打包双登记、CI 验证协议、DeploymentDownloadException 排障。
  Use when 用户要求：在 Excel/Word/PowerPoint 插件里新增功能或新增随安装包分发的文件；
  修改 OfficeAgent.vdproj；修复「未能找到 .vsto」「下载 .dll.manifest 未成功」等安装报错；
  做 Office 2007/2010 兼容或 SmartArt 相关改造；构建/验证安装包。
---

# Office AI 插件功能交付（代码 → 兼容 → 打包 → 验证）

先读仓库 `CLAUDE.md` 与根 `AGENTS.md`（含各目录局部 AGENTS.md）。本技能只承载
仓库文档没有的**踩坑实录**：安装链排障、vdproj 双登记配方、2007 兼容边界、CI 验证协议。

## 1. 安装加载链与报错对照（先定位再动手）

VSTO 加载项本地安装（vstolocal）的加载链：

```text
注册表 Software\Microsoft\Office\Excel\AddIns\<id>
  Manifest = file:///[TARGETDIR]ExcelAi\ExcelAi.vsto|vstolocal
    → ExcelAi.vsto        （部署清单，ClickOnceAddInDeploymentManager 读取）
      → ExcelAi.dll.manifest（应用程序清单，与 .vsto 同目录）
        → ExcelAi.dll      及其余程序集
```

三段**必须同时存在于安装目录**，缺任何一段，用户一打开 Office 就报
`System.Deployment.Application.DeploymentDownloadException`：

| 报错关键句 | 根因 |
|---|---|
| `未能找到文件 ...\ExcelAi\ExcelAi.vsto` | MSI File 表缺 `.vsto` |
| `下载 ...ExcelAi.dll.manifest 未成功` | MSI File 表缺 `.dll.manifest`（.vsto 已找到并解析，往下引用落空） |

MSI 里两类清单都必须有（当前 File 表 259 条，注册表 3 条与文件逐字对应）。
CI 的 `Verify VSTO manifests are packaged into the MSI` 步骤已对 6 个清单点名断言。

## 2. vdproj 修改配方（双登记，缺一即断）

`OfficeAgent/OfficeAgent.vdproj` 是 GBK 编码 + LF 换行，**禁 CR、禁格式化、最小 diff**。
新增随包文件必须**同时**登记两处：

1. **File 节**（`"File"` → `{类型GUID}:_键`）：

```text
            "{1FB2D0AE-D3B9-43D4-B9DD-F88EC61E35DE}:_5B9C45A58307463AB9BF4359F1871B82"
            {
            "SourcePath" = "8:..\\ExcelAi\\bin\\Release\\ExcelAi.dll.manifest"
            "TargetName" = "8:ExcelAi.dll.manifest"
            "Tag" = "8:"
            "Folder" = "8:_373694DF7DBB46888AF9450767318AAD"
            ...（Transitive/Vital/Hidden 等照抄同类型条目）
            }
```

2. **Hierarchy 节**（按 MsmKey 升序插入 Entry）：

```text
        "Entry"
        {
        "MsmKey" = "8:_5B9C45A58307463AB9BF4359F1871B82"
        "OwnerKey" = "8:_UNDEFINED"
        "MsmSig" = "8:_UNDEFINED"
        }
```

要点：

- 类型 GUID：散文件（.vsto/.dll.manifest/config 等）用 `{1FB2D0AE-D3B9-43D4-B9DD-F88EC61E35DE}`；
  程序集用 `{9F6F8455-1EF1-4B85-886A-4223BCC8E7F7}`（带 `AssemblyRegister`/`ScatterAssemblies`）。
- 键 = `_` + 32 位大写 hex，全文件唯一，每个新键在 File 节和 Hierarchy 节各出现 **1 次**（合计 2 次）。
- Folder GUID：ExcelAi=`_373694DF7DBB46888AF9450767318AAD`、
  WordAi=`_E70B76683E0241CAA71990572F17801B`、PowerPointAi=`_49B0A40901FB4F06914B7DDBD4042A11`。
- `SourcePath` 必须指向**真实构建产物**（`bin\Release\`，双反斜杠 `\\`）。历史条目有 `bin\Debug`
  的错误指向，恢复旧条目时要改。`build/AuditInstallerInputs.ps1` 会审计每个 SourcePath 的存在性。
- Hierarchy 共 540 个 Entry，必须保持 MsmKey **升序**；`_UNDEFINED` 按字符串排序天然排在所有
  hex 键之后（131 个 `MsmKey=_UNDEFINED` 的行是正常结构，不是错误）。
- 血案教训（commit `969d547` → 两次 `DeploymentDownloadException`）：File 节与 Hierarchy 节
  **要么都在、要么都删**，只动一处 = MSI 静默缺文件。

修改脚本模板（python，GBK + 全校验后写回）：

```python
raw = open(p, 'rb').read()
assert b'\r' not in raw                       # LF
text = raw.decode('gbk'); assert text.encode('gbk') == raw
# ... 行级插入（File 块插在同类条目后；Hierarchy 用行号降序插入防位移）
data = text.encode('gbk')
assert data.decode('gbk') == text
no_str = re.sub(r'"[^"\n]*"', '""', text)
assert no_str.count('{') == no_str.count('}')  # 花括号平衡
# 另需断言：新键各出现 2 次；Hierarchy MsmKey 升序；Entry 总数 +3
open(p, 'wb').write(data)
```

## 3. Office 2007 PIA 兼容（禁止回退）

用户真机是 Win10 + Excel 2007（Office 12.0，仅 32 位，与 x86 MSI 匹配）。

- 四个项目的 PIA 统一为 **Office 2007 版套件**：`office 12.0.0` +
  `Microsoft.Office.Interop.{Excel,Word,PowerPoint} 12.0.4518.1014`，一律
  `<EmbedInteropTypes>True</EmbedInteropTypes>`（类型内联，MSI 不部署任何 PIA）。
  **禁止升回 15.0**：15.0 带 `TypeLibVersionAttribute` 锁 typelib 版本，Office 2007
  会拒绝加载；12.0 无该约束，2007→2016+ 通吃。降级必须四包成套（混用会 assemblyref 撕裂）。
- **Office 2010 才加入 PIA/对象模型的成员必须 late binding**：
  PowerPoint 的 `Shape.Chart`、`Shape.HasSmartArt`、`SlideShowTransition.Duration`、
  `SmartArt`/`SmartArtNode`/`SmartArtNodes`/`SmartArtLayout`/`SmartArtLayouts`。
  - 集中封装：`PowerPointAi/Runtime/SmartArtLateBinding.vb`（走 `LateBinding.LateGet`，
    即 IDispatch），API：`GetProperty / InvokeMethodWithArg / GetItem / GetCount / IsOfType`
    + 类型名常量；简单单点用 VB 内置 `CallByName(obj, "成员", CallType.Get/Set, 参数)`。
  - Office 2007 上取不到 → 静默降级（功能缺席），不得让整个加载项挂掉。
- `Microsoft.Vbe.Interop` 保持 15.0：已内联且其类型不引用 Office.Core 的类型，无撕裂。
- 新写强类型互操作代码前，先核对成员在 12.0 是否存在（拿 NuGet 12.0/15.0 包的
  typelib 字符串堆做差集；按**变量声明类型**核对，不是按 `PowerPoint.` 前缀 grep）。
- 已确认 12.0 存在、可放心强类型：`TextFrame2`/`TextRange2`、`SaveCopyAs`、
  `NumberFormatLocal`、`Range.Interior/Offset/HorizontalAlignment`、`Slide.Export`、
  `MsoShapeType.msoSmartArt`（枚举在，SmartArt 接口类型不在）。

## 4. VB.NET 实战陷阱（本仓库真实踩过）

| 陷阱 | 规则 |
|---|---|
| 集合初始化器内注释 | `From { ... }` 内**不能夹独立注释行**（BC30201/BC30205），注释移到初始化器外 |
| LateBinding 签名 | `LateGet(o, objType, name, args, paramnames, CopyBack)` 六参；objType 传 `Nothing`；`CopyBack` 是 `Boolean()` 传 `Nothing`；`LateCall` 是 **Sub 无返回值**，要结果用 `LateGet` |
| COM 反射 | COM 对象 `GetType()` 是 `System.__ComObject`，`Type.InvokeMember` 不可用；用 `LateBinding.LateGet` 或 `CallByName`（走 IDispatch） |
| ParamArray 数组展开 | `ParamArray args() As Object` 传 `New Object() {x}` 会把数组拆开；单参调用要么直接传值，要么写独立的显式参数方法 |
| 命名空间 | 新 `.vb` 文件的 Namespace 必须与调用方一致（`SmartArtLateBinding` 曾误写 `PowerPointAi.Runtime`，调用方在 `OfficeRuntime`）；`Namespace Selection` 是编译炸弹（BC30182） |
| 弯引号 | 字符串字面量里的 U+201C/U+201D 会被当定界符（BC30205），用「」 |
| ps1 编码 | `scripts/*.ps1` 必须带 UTF-8 BOM（PowerShell 5.1 下无 BOM 的中文/长划线会炸） |
| 本地无法编译 | Linux 侧没有 VB 编译器，**CI 就是唯一编译器**；改动后先 grep 残留（强类型 SmartArt、`Version=15.0`、C# 语法）再推送 |

## 5. CI 验证协议（build-installer.yml）

流程：装 VSTO 工作负载 → `vstor_redist` → Installer Projects 扩展 → nuget restore →
临时签名 → 四项目 Release 构建 → **生成 .vsto**（显式定位
`MSBuild\Microsoft\VisualStudio\v18.0\OfficeTools`，传 `/p:VisualStudioVersion=18.0`，
断言 `.vsto` 与 `.dll.manifest` 产出）→ SourcePath 审计 → Stage loose assemblies →
`devenv.com` 构建 vdproj（`DisableOutOfProcBuild.exe` 必须在其自身目录运行）→
**WindowsInstaller COM 验证 MSI File 表**（6 个清单点名断言）→ 产物 `OfficeAgent-installer`。

验证协议（每次改完必做）：

```bash
# 查 run（要完整 SHA）
curl -s -H "Authorization: Bearer <PAT>" \
  "https://api.github.com/repos/yyworld7/office-ai-agent/actions/runs?head_sha=$(git rev-parse HEAD)"
# 失败时拉日志找 error BC/MSB
# 绿了以后：下载 artifact，解包 MSI 实证 File 表（短名 + 长名双查）
python3 - <<'PY'
import re
data = open('OfficeAgent.msi','rb').read()
for pat in [rb'[A-Za-z~0-9_]{1,22}\.VST', rb'[A-Za-z~0-9_]{1,22}\.MAN\b',
            rb'ExcelAi\.dll\.manifest', rb'file:///\[TARGETDIR\][ -~]{5,60}vstolocal']:
    print(sorted(set(h.decode('latin-1') for h in re.findall(pat, data))))
PY
```

真机验收：控制面板卸载旧版 → 关全部 Office → 装新 MSI → 重启 Excel。
残留的禁用加载项会让新包看似失效，先卸载再装。

## 6. 新增功能交付清单

- [ ] 代码放对项目（共享 → ShareRibbon；宿主专属 → ExcelAi/WordAi/PowerPointAi）
- [ ] 新 `.vb` 已登记 `.vbproj`；PowerPoint 侧不新增强类型 Office 2010+ 成员引用（§3）
- [ ] 新随包文件 → vdproj **双登记**（File + Hierarchy 升序）+ SourcePath 指向 bin\Release（§2）
- [ ] CI 门禁：若新文件属于加载链，把文件名加进 `Verify VSTO manifests` 的点名断言
- [ ] 推送 → CI 绿 → 下载 artifact 解包 MSI 核实 → 真机卸旧装新
- [ ] 文档同步：README「系统要求」、CLAUDE.md、相关局部 AGENTS.md
