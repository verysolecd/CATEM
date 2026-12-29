
一、 CATEM 核心架构设计

CATEM 旨在解决 CATIA V5 VBA 开发中的三大痛点：改完代码必须重启/重导、跨目录依赖难管理、CATIA 对同一 .catvba 路径的模块表缓存导致旧代码反复执行。

1. 工程与目录结构 (D:\Coding\CATEM)

隐藏代码
下载 SVG 格式图表
ASCII
D:\Coding\CATEM\
 ├── CATEM.catvba <-- 主启动器工程（内核常驻，提供UI与调度）
 ├── DevSandbox.catvba <-- 开发态沙盒工程（VBE挂载一次即可，自动热加载目标）
 ├── .vscode\settings.json <-- 锁定 .bas/.cls/.frm 为 GB18030 + CRLF 编码
 └── Macros\ <-- 所有业务宏与共享库根目录
 ├── _CommonLib\ <-- [全局公共依赖库] 自动注入沙盒，不生成菜单按钮
 │ ├── KCL.bas <-- 通用基础库、全局变量、Bomline/p2col_map 结构体
 │ ├── Cls_PDM.cls <-- CATIA 产品树遍历、BOM生成、双向同步与重命名引擎
 │ ├── Cls_XLM.cls <-- Excel 自动化、表头映射、大纲分级与批量插图
 │ ├── Cls_WsEvt.cls <-- Excel 工作簿关闭事件监听
 │ ├── Cls_PropInfo.cls <-- 零件属性同步数据载体
 │ ├── Cls_PerfMonitor.cls<-- 分阶段性能耗时诊断器
 │ ├── Cls_DynaWD.cls <-- 统一动态弹窗/悬浮工具栏引擎（已适配沙盒路由）
 │ ├── Cls_allBTNEVT.cls <-- 动态控件事件代理
 │ └── Frm_DynaWD.frm <-- 动态弹窗底层窗体（含同名 .frx）
 ├── 1_读写与BOM\ <-- 业务分组目录 1
 │ ├── RW_attmgr.bas <-- 属性管理（读取/写回）
 │ └── RW_Cbom.bas <-- BOM 导出与双向同步
 └── 3_装配工具\ <-- 业务分组目录 2
 ├── ASM_1ex2stp.bas <-- 一键导出 STP 并压缩归档
 └── ASM_PNMgr.bas <-- 件号/实例名批量修改与序号重排
请谨慎使用此类代码。

2. 核心模块职责划分

• 启动器内核（固化在 CATEM.catvba 中，列入 Mod_VbaEnv.IsKernelModule 白名单）：
• Mod_Launcher.bas：CATIA 宏入口（CATMain），以非模态弹出主工具箱。
• FRM_catem.frm：自适应宽高的主面板，支持顶部关键字实时搜索、分组流式布局及 Dev热加载 开关。
• Mod_Scanner.bas：零外部依赖双轨扫描器（自动识别 UTF-8 / GBK 文件头注释标签），支持扫描外部独立 .catvba 包与本地 .bas / .cls / .frm 源码。
• Cls_BtnHandler.cls：三轨执行路由与沙盒热加载控制器（带窗体级 FileDateTime 时间戳缓存，未修改文件 0ms 跳过）。
• Mod_VbaEnv.bas / Mod_MouseWheel.bas / Cls_MacroItem.cls / Cls_TopBarHandler.cls：环境定位、64位安全鼠标滚轮钩子与元数据模型。
• 共享库（Macros\_CommonLib\）：
• 架构决策：坚持使用明文源码自动注入，不打包为独立 CommonLib.catvba（VBA 禁止跨工程传递 Bomline 等自定义结构体及直接调用标准模块函数）。
• 常驻机制：点击任意业务按钮时，Cls_BtnHandler 自动按 .cls → .frm → .bas 顺序将 _CommonLib 增量导入 DevSandbox.catvba 并保留常驻；切换不同业务文件夹时仅清理非当前目录的旧业务模块，防止跨目录同名模块污染。

3. 三轨执行路由机制

1. 轨道 1（外部独立 .catvba 稳态包）：若某子文件夹下存在独立的 .catvba（非自身且非 DevSandbox），直接通过 SystemService.ExecuteScript(..., 2, ...) 跨工程调用（兼容 Macro.json）。
2. 轨道 2（开发态 · Dev热加载 勾选）：
• 增量导入 _CommonLib + 当前业务目录所有依赖到已挂载的 DevSandbox.catvba；
• 触发 VBE 保存 DevSandbox.catvba 落盘；
• 二进制复制生成带时间戳的瞬态快照 %TEMP%\CATEM_Snap_xxx.catvba 并执行（彻底绕开 CATIA 对同一路径的旧模块表缓存）。
3. 轨道 3（发布态 · Dev热加载 取消勾选）：所有业务模块与 _CommonLib 已固化编译在主 .catvba 内，直接调用自身工程过程，零磁盘 I/O。

二、 标准使用与开发规范


1. 环境初始化（仅需操作一次）

1. 编码隔离配置：在 D:\Coding\CATEM\.vscode\settings.json 中配置 [vb] 语言覆盖，确保所有 .bas / .cls / .frm 保存为 GB18030 编码 + CRLF 换行，且文件首行必须包含正确的 Attribute VB_Name = "模块名"。
2. 挂载开发沙盒：打开 CATIA V5 → 按 Alt + F8 → 点击 [宏库...] → [添加现有库] → 选择 D:\Coding\CATEM\DevSandbox.catvba。
3. 启动工具箱：在 Alt + F8 列表中选择 CATEM.catvba 下的 Mod_Launcher.CATMain 运行即可（建议绑定到 CATIA 自定义工具栏图标）。

2. 新增业务宏开发规范

在 Macros\<分组目录>\ 下新建 .bas 文件，在第一个 Sub/Function 之前按以下注释格式编写元数据即可被自动识别并生成按钮：
vb
Attribute VB_Name = "模块文件名"
'{GP:分组名称} ' 可选，不写则默认使用所在文件夹名
'{Ep:入口过程名} ' 可选，兼容 {Entry:...}，不写默认调用 CATMain
'{Caption:按钮显示文字} ' 必填！有此标签才会生成菜单按钮（依赖类不写此标签）
'{ControlTipText:鼠标悬停提示} ' 可选

' --- 若需弹出动态参数框或悬浮工具栏，可追加以下 %UI 标签 ---
'%Title 弹窗标题
' %UI @V CheckBox chk_opt 选项说明 [True]
' %UI @H TextBox txt_val 默认值
' %UI @V Button btn_run 执行 #1E88E5 // 悬停提示
Option Explicit
请谨慎使用此类代码。

3. 迁移遗留代码时的 3 个必查检查点

• 头部声明：所有 .bas / .cls 必须以 Attribute VB_Name = "xxx" 开头（且与文件名严格一致），否则导入沙盒后模块名会变成 Module1 / Class1 导致编译失败。
• 窗体伴生文件：迁移 .frm 窗体时，必须连同同名的二进制 .frx 文件一起放入同一目录。
• 沙盒动态窗体路由：凡是使用 Cls_DynaWD 的业务宏，必须使用已适配 P_FindProjectByModule 的新版 Cls_DynaWD.cls，确保悬浮工具栏在瞬态快照下能准确定位回调工程。