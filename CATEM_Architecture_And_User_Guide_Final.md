# CATEM (CATIA V5 双轨混合宏启动器) 架构与使用说明

## 一、 项目概述与核心架构

**CATEM** 是一套专为 CATIA V5 打造的**纯原生 VBA 零外部依赖双轨混合宏启动器**。它融合了 `Catryx` 的外部工程隔离能力与 `Macro_menu` 的零配置注释标签机制，并彻底解决了 CATIA V5 64位环境下模块缓存、UTF-8 编码乱码、运行期自修改崩溃及原生控件无滚轮支持等底层痛点。

### 1. 物理分层架构
整个系统采用 **“稳态启动器内核 + 开放外部宏工作区 + 独立热加载沙盒”** 三层物理隔离设计：

```text
D:\Coding\CATEM\
├── CATEM.catvba                     <-- 【内核底座】UI窗体、双轨扫描器、滚轮钩子、公共工具库(KCL)
├── DevSandbox.catvba                <-- 【沙盒中转库】专用于隔离热加载本地 .bas/.cls，保护主菜单不崩溃
├── ExternalLibs\                    <-- 【外部多入口工程库】存放含多个功能模块的独立 .catvba 工程
│   └── BomSuite.catvba
└── Macros\                          <-- 【开放工作区】AI 直接编辑与工具挂载目录（支持中文路径）
    ├── 01_零件工具\                  <-- 分组目录 1（文件夹名默认作为分组标题）
    │   ├── MDL_Part2Product.bas     <-- 【轨道 A：纯文本开发态】AI 修改保存后点击即热加载运行
    │   ├── MDL_Part2Product.bmp     <-- （可选）同名图标（支持 .bmp/.ico/.jpg/.gif）
    │   └── 批量改属性\               <-- 复杂多模块宏（独占子文件夹，隔离私有依赖类）
    │       ├── MDL_BatchProp.bas    <-- 主入口（含 {Caption:} 标签，生成菜单按钮）
    │       └── Cls_PropRule.cls     <-- 私有依赖类（无 {Caption:}，随主宏按时间戳增量自动导入）
    ├── 02_装配与焊点\                <-- 分组目录 2
    │   └── 重型干涉检查工具包\       <-- 【轨道 B：独立外部工程包】（独占子文件夹）
    │       ├── ClashAnalyzer.catvba
    │       ├── Macro.json           <-- （可选）指定 moduleName / functionName / group / tooltip
    │       └── ClashAnalyzer.ico
    └── 03_工程图与BOM\               <-- 分组目录 3
        ├── BOM_Export.bas           <-- 多入口 .catvba 的轻量代理跳转脚本
        └── BOM_Import.bas
```

---

## 二、 实测验证有效的六大底层关键机制

本项目在研发与实测中攻克了 CATIA V5 VBA 宿主的六项关键底层限制，所有核心路径均已实测跑通：

1. **沙盒隔离 + 瞬态快照执行（彻底杜绝闪退与缓存）**
   * **原理**：严禁在正在执行的 `CATEM.catvba` 工程内部自修改 `CodeModule`（会导致调用栈破坏引发闪退）。在 `DevMode` 下，启动器将修改过的 `.cls`/`.bas` 增量导入独立的 `DevSandbox.catvba`，触发保存后复制生成带动态时间戳的临时快照 `%TEMP%\CATEM_Snap_xxx.catvba`（使用 `Chr$(92)` 安全拼接反斜杠）并清理旧快照，最后跨工程调用快照执行，彻底破除 CATIA 宿主的路径级模块表缓存与文件占用锁。
2. **CATIA 官方 `CatScriptLibraryType` 正确枚举与晚绑定**
   * **原理**：调用 `SystemService.ExecuteScript` 执行 `.catvba` 工程时，库类型参数必须传入 **`2`（`catScriptLibraryTypeVBAProject`）**（`1` 为普通脚本文件夹），且 `SystemService` 对象必须声明为晚绑定 `Object`，以绕开 CATIA 类型库中 `SafeArray` 参数的受限接口编译报错。
3. **`FileDateTime` 增量时间戳缓存（零冗余卡顿）**
   * **原理**：内存中维护文件修改时间戳缓存，点击宏按钮检查同文件夹依赖时，未修改的 `.cls`/`.bas` 直接 **0ms 跳过**，仅重新导入 AI 刚刚修改保存过的文件。
4. **原生 Win32 API 双编码全兼容扫描**
   * **原理**：利用 `kernel32` 的 `MultiByteToWideChar` 原生 API，自动兼容 VS Code / AI 默认生成的 **UTF-8（无 BOM）**、**UTF-8（带 BOM）** 以及 VBE 导出的 **ANSI/GBK** 文件，确保中文注释标签零乱码识别；使用 `GetAttr` 探测同名图标，避免嵌套调用 `Dir()` 破坏外层目录枚举指针。
5. **64 位安全低级鼠标钩子（`WH_MOUSE_LL`）**
   * **原理**：弃用 64 位 CATIA 下极易崩溃的窗口子类化（Subclassing），采用低级鼠标钩子监听 `WM_MOUSEWHEEL` 并校验前台窗口焦点与 `Frame` 屏幕坐标范围，实现平滑滚轮上下滑动，窗体关闭时双重卸载钩子。
6. **智能列数自适应（1~3 列动态伸缩 UI）**
   * **原理**：废除老旧的 `MultiPage` 分页控件，采用顶部实时搜索框 + 单一滚动 `Frame` 流式分组卡片。渲染时自动统计当前过滤结果中单组最大按钮数，在 `1 ~ 3` 列之间动态切换整窗与顶部栏宽度（宏少时自动收窄并填满单列零留白，宏多时自动展开为 2~3 列网格），高度随内容行数自适应伸缩。

---

## 三、 核心工程模块清单

项目共由 **7 个核心模块/类/窗体** 构成，100% 原生 VBA + Win32 API，零第三方 COM / `.NET` 引用：

| 模块名称 | 类型 | 核心职责 |
| :--- | :--- | :--- |
| **`Mod_Launcher.bas`** | 标准模块 | CATIA 宏对话框（`Alt + F8`）或工具栏按钮绑定的唯一入口（`CATMain`），以 `vbModeless` 方式启动主窗体。 |
| **`Mod_VbaEnv.bas`** | 标准模块 | 通过 `MSAPC.Apc` 的 `ExecutingProject` 精准锁定启动器自身 `.catvba` 路径与工程对象，提供内核白名单保护。 |
| **`Mod_Scanner.bas`** | 标准模块 | 递归扫描 `Macros/`，按双轨优先级解析外部 `.catvba`（支持 `Macro.json` / `.txt`）及纯文本 `.bas`/`.cls` 头部标签，绑定同名图标。 |
| **`Cls_MacroItem.cls`** | 类模块 | 宏元数据模型，区分外部独立 `.catvba` 与纯文本热加载模块，区分主入口按钮与隐藏依赖类。 |
| **`Cls_BtnHandler.cls`** | 类模块 | 动态按钮事件代理，负责 `FileDateTime` 增量热导入、沙盒保存落盘、瞬态快照生成及跨工程 `ExecuteScript` 调度。 |
| **`Mod_MouseWheel.bas`** | 标准模块 | 提供 64 位安全的 `WH_MOUSE_LL` 鼠标滚轮钩子，支持主容器 `fraMain` 上下滚动及 DPI 坐标换算。 |
| **`FRM_catem.frm`**<br>**`Cls_TopBarHandler.cls`** | 窗体 & 类 | 无设计期控件的全动态扁平化单页 UI，支持顶部搜索框实时过滤、`Dev热加载` 状态同步及 1~3 列智能自适应宽高伸缩。 |

---

## 四、 首次部署与日常使用规范

### 1. 首次部署配置（仅需执行一次）
1. 在 `CATEM.catvba` 同级目录下放置空白的 `DevSandbox.catvba`（及 `Macros` 文件夹）。
2. 打开 CATIA，按 `Alt + F8` -> 点击 **`宏库...`** -> **`添加现有库`**，将 `CATEM.catvba` 与 `DevSandbox.catvba` 均添加挂载一次（受 CATIA V5 安全限制，无法通过纯代码自动调用 `AddFromFile` 挂载，但手动挂载一次后 CATIA 会永久写入 CATSettings，后续重启电脑与 CATIA 均自动带起，无需再次操作）。
3. 确保 VBE 信任设置中已勾选 **“信任对 VBA 工程对象模型的访问”**。
4. 绑定 `Mod_Launcher.CATMain` 至 CATIA 自定义工具栏或快捷键即可一键呼出。

### 2. 纯文本 `.bas` 宏编写规范（供 AI 协同开发）
* **注释标签必须以单引号 `'` 开头**，位于第一个 `Sub` / `Function`之前的前 35 行内：
  ```vb
  Attribute VB_Name = "MDL_Part2Product"
  Option Explicit
  ' {GP:01_零件工具}
  ' {Caption:零件转产品}
  ' {ControlTipText:请先在结构树中选中目标零件}

  Sub CATMain()
      ' 业务代码（可直接调用沙盒或内核中常驻的 KCL 公共库函数）
  End Sub
  ```
* **依赖模块规范**：同文件夹下的 `.cls` 类模块或未写 `{Caption:}` 的辅助 `.bas` 模块，不会在菜单上生成多余按钮，会在点击主宏时自动按先 `.cls` 后 `.bas` 的顺序增量热导入沙盒。
* **编码建议**：外部 `.bas` 代码体中若包含中文弹窗提示，建议保存为 **GB2312/GBK** 编码（头部注释则 UTF-8 均兼容），以确保 VBE 导入后中文字符串显示完全正常。

### 3. 本地目录与多入口 `.catvba` 管理建议
* **分组排序**：在 `Macros/` 下用数字前缀建立 4~6 个业务大类目录（如 `01_建模特征`、`02_装配焊点`、`03_属性BOM`、`04_工程图`），文件夹名称即自动作为分组标题。
* **独立 `.catvba` 存放规则**：单个独立的 `.catvba` 工程包必须独占一个子文件夹（不得与零散 `.bas` 混放在同一目录下）。
* **多入口 `.catvba` 拆分**：若单个外部 `.catvba` 工程包含多个独立功能入口，建议将其存放在 `Macros/` 之外的 `ExternalLibs/` 目录中，并在对应的功能分组文件夹下为每个入口建立一个 5 行的轻量代理 `.bas`（通过 `ExecuteScript` 分别指向外部 `.catvba` 的不同模块与过程），从而在菜单中展示为多个独立按钮：
  ```vb
  ' {GP:03_工程图与BOM}
  ' {Caption:导出BOM表}
  ' {ControlTipText:从当前装配体导出结构化BOM}
  Option Explicit
  Sub CATMain()
      Dim ss As Object: Set ss = CATIA.SystemService
      ss.ExecuteScript "D:\Coding\CATEM\ExternalLibs\BomSuite.catvba", 2, "Mod_Export", "CATMain", Array()
  End Sub
  ```
