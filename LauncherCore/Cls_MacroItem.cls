
Option Explicit
'==========================================================================
' Cls_MacroItem.cls  -- 宏元数据数据模型（支持纯文本热加载 & 独立 .catvba 双轨）
'==========================================================================

Public moduleName As String          ' 模块名（纯文本模式为 .bas 名；外部 .catvba 模式为目标模块名，默认 Main）
Public filePath As String            ' 本地文件完整路径（.bas / .cls / .catvba）
Public fileExt As String             ' 文件扩展名（.bas / .cls / .catvba）
Public folderPath As String          ' 所在文件夹完整路径（含尾 \）
Public IconPath As String            ' 同名图标完整路径（无则为空串）
Public GroupName As String           ' 分组名
Public CaptionText As String         ' 按钮显示文字
Public TipText As String             ' 悬停提示
Public EntryPoint As String          ' 入口过程名（默认 CATMain）
Public RelativeDir As String         ' 直接父文件夹名（分组兜底来源）
Public IsEntryPoint As Boolean       ' 是否为入口模块（生成按钮）
Public IsExternalCatvba As Boolean   ' True = 独立 .catvba（Catryx 跨文件模式）；False = 纯文本热加载模式
