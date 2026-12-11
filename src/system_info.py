# -*- coding: utf-8 -*-
"""
Windows 硬件信息检测工具（WMI + pywin32 技术底座）

功能特性：
1. 基于 WMI（root\\cimv2）读取硬件底层固件信息，厂商/型号精准可读
2. 覆盖：处理器 / 主板 / 内存 / 存储 / 显卡 / 网卡 / 音频 / 输入设备
3. 双模式运行：
   - 默认启动 GUI 图形界面（tkinter）
   - 加 --cli 参数可在命令行输出格式化报告
4. 全部读取操作带异常捕获，失败输出友好中文提示

依赖安装：
    pip install wmi pywin32 py-cpuinfo
（py-cpuinfo 为可选依赖，用于读取 CPU 指令集；未安装时该项显示提示）

运行方式：
    python system_info.py         # GUI 模式
    python system_info.py --cli   # 命令行模式
"""

import sys
import datetime

# ----------------------------------------------------------------------------
# 第三方依赖导入（WMI 底层依赖 pywin32）
# ----------------------------------------------------------------------------
try:
    import wmi  # wmi 包本质是对 pywin32 COM 接口的封装
except ImportError:
    print("【错误】未安装 wmi 模块，请先执行：pip install wmi pywin32")
    sys.exit(1)

try:
    import cpuinfo  # 可选：用于读取 CPU 指令集（WMI 不提供该字段）
    HAS_CPUINFO = True
except ImportError:
    HAS_CPUINFO = False


# ============================================================================
# 工具函数
# ============================================================================

def 安全取值(wmi对象, 属性名, 默认值="未知"):
    """从 WMI 对象安全读取属性，空值/异常时返回默认值"""
    try:
        值 = getattr(wmi对象, 属性名, None)
        if 值 is None or str(值).strip() == "":
            return 默认值
        # 清理字符串首尾空白（部分固件字段带大量空格）
        if isinstance(值, str):
            return 值.strip()
        return 值
    except Exception:
        return 默认值


def 字节转GB(字节数):
    """字节数转换为 GB 字符串，保留两位小数"""
    try:
        return f"{int(字节数) / (1024 ** 3):.2f} GB"
    except (TypeError, ValueError):
        return "未知"


def 解析WMI日期(wmi日期字符串):
    """解析 WMI 的 DMTF 日期格式（如 20240315000000.000000+000）为可读日期"""
    try:
        if not wmi日期字符串:
            return "未知"
        纯数字 = str(wmi日期字符串).split(".")[0]
        日期对象 = datetime.datetime.strptime(纯数字[:14], "%Y%m%d%H%M%S")
        return 日期对象.strftime("%Y-%m-%d")
    except (ValueError, TypeError):
        return str(wmi日期字符串) if wmi日期字符串 else "未知"


def 模块标题(标题):
    """生成模块分隔标题行"""
    线 = "=" * 60
    return f"\n{线}\n  {标题}\n{线}"


def 友好失败提示(模块名, 异常):
    """
    把底层 WMI/COM 异常转换为面向用户的中文提示。
    只展示可理解的原因与建议，不输出原始英文堆栈，避免打扰阅读。
    """
    错误文本 = str(异常).lower()
    if "access is denied" in 错误文本 or "0x80041003" in 错误文本:
        原因 = "当前账户权限不足，部分硬件固件字段需要管理员权限才能读取"
        建议 = "请右键以管理员身份重新运行本程序后重试"
    elif "0x80041010" in 错误文本 or "invalid class" in 错误文本:
        原因 = "当前系统的 WMI 中不存在该信息类别（设备可能不存在或系统被精简）"
        建议 = "可在设备管理器中确认硬件状态；不影响其他模块"
    elif "0x80070422" in 错误文本 or "service" in 错误文本 or "winmgmt" in 错误文本:
        原因 = "Windows Management Instrumentation 服务未正常运行"
        建议 = "请按 Win+R 输入 services.msc，启动「Windows Management Instrumentation」服务"
    elif "co_initialize" in 错误文本 or "coinitialize" in 错误文本.replace("_", ""):
        原因 = "COM 组件环境未初始化"
        建议 = "请重新运行程序；若反复出现请重启电脑后重试"
    else:
        原因 = "WMI 返回了无法解析的数据（可能是固件未提供该字段）"
        建议 = "可尝试重启后重新检测；其余模块结果不受影响"
    return (f"  【读取失败】未能获取{模块名}信息\n"
            f"      可能原因：{原因}\n"
            f"      处理建议：{建议}")


# ============================================================================
# 各硬件类别采集函数（每类一个独立函数，便于扩展）
# ============================================================================

def 获取处理器信息(wmi连接):
    """处理器：厂商、完整型号、核心/线程、主频、步进、指令集"""
    结果 = [模块标题("处理器 (CPU)")]
    try:
        处理器列表 = wmi连接.Win32_Processor()
        if not 处理器列表:
            结果.append("  未检测到处理器信息")
            return 结果
        for 序号, cpu in enumerate(处理器列表, 1):
            结果.append(f"  【处理器 {序号}】")
            结果.append(f"    厂商        : {安全取值(cpu, 'Manufacturer')}")
            结果.append(f"    完整型号    : {安全取值(cpu, 'Name')}")
            结果.append(f"    核心数      : {安全取值(cpu, 'NumberOfCores')}")
            结果.append(f"    线程数      : {安全取值(cpu, 'NumberOfLogicalProcessors')}")
            当前主频 = 安全取值(cpu, 'CurrentClockSpeed', 0)
            最大主频 = 安全取值(cpu, 'MaxClockSpeed', 0)
            结果.append(f"    当前主频    : {当前主频} MHz")
            结果.append(f"    最大主频(睿频): {最大主频} MHz")
            # 步进：Stepping 属性常为空，改从 Description（如 "Family 6 Model 142 Stepping 12"）解析
            步进 = 安全取值(cpu, 'Stepping')
            if 步进 == "未知":
                描述 = 安全取值(cpu, 'Description', '')
                if "Stepping" in 描述:
                    步进 = 描述.split("Stepping")[-1].strip()
            结果.append(f"    步进        : {步进}")
            结果.append(f"    架构        : {安全取值(cpu, 'Caption')}")
            结果.append(f"    二级缓存    : {安全取值(cpu, 'L2CacheSize')} KB")
            结果.append(f"    三级缓存    : {安全取值(cpu, 'L3CacheSize')} KB")
            结果.append(f"    插槽        : {安全取值(cpu, 'SocketDesignation')}")
            # 指令集：WMI 不提供，借助 py-cpuinfo 从 CPUID 读取
            if HAS_CPUINFO:
                try:
                    指令集 = cpuinfo.get_cpu_info().get("flags", [])
                    结果.append(f"    支持指令集  : {', '.join(指令集) if 指令集 else '未知'}")
                except Exception:
                    结果.append("    支持指令集  : 读取失败")
            else:
                结果.append("    支持指令集  : （安装 py-cpuinfo 后可显示）")
            结果.append("")
    except Exception as 异常:
        结果.append(友好失败提示("处理器", 异常))
    return 结果


def 获取主板信息(wmi连接):
    """主板：厂商、产品型号、芯片组、序列号、BIOS 厂商/版本/日期"""
    结果 = [模块标题("主板 (Motherboard) / BIOS")]
    try:
        主板列表 = wmi连接.Win32_BaseBoard()
        for 序号, 主板 in enumerate(主板列表, 1):
            结果.append(f"  【主板 {序号}】")
            结果.append(f"    主板厂商    : {安全取值(主板, 'Manufacturer')}")
            结果.append(f"    产品型号    : {安全取值(主板, 'Product')}")
            结果.append(f"    序列号      : {安全取值(主板, 'SerialNumber')}")
            结果.append(f"    版本        : {安全取值(主板, 'Version')}")
            结果.append("")
    except Exception as 异常:
        结果.append(友好失败提示("主板", 异常))

    # 芯片组：WMI 无直接字段，尝试从系统设备中匹配
    try:
        芯片组名称 = None
        for 设备 in wmi连接.Win32_PnPEntity():
            类别 = 安全取值(设备, "PNPClass", "")
            名称 = 安全取值(设备, "Name", "")
            # Intel/AMD 芯片组通常在 SYSTEM 类别下的 PCI Device 或 SMBus 中体现
            if 类别.upper() == "SYSTEM" and any(
                关键词 in 名称 for 关键词 in ("LPC", "eSPI", "SMBus", "ISA bridge")
            ):
                芯片组名称 = 名称
                break
        结果.append(f"    芯片组型号  : {芯片组名称 if 芯片组名称 else '（WMI 未暴露，建议参考主板型号）'}")
        结果.append("")
    except Exception as 异常:
        结果.append(f"    芯片组型号  : 读取失败（{安全取值(type(异常), '__name__')}，已跳过）\n")

    try:
        for 序号, bios in enumerate(wmi连接.Win32_BIOS(), 1):
            结果.append(f"  【BIOS {序号}】")
            结果.append(f"    BIOS 厂商   : {安全取值(bios, 'Manufacturer')}")
            结果.append(f"    BIOS 版本   : {安全取值(bios, 'SMBIOSBIOSVersion')}")
            结果.append(f"    发布日期    : {解析WMI日期(安全取值(bios, 'ReleaseDate', ''))}")
            结果.append(f"    SMBIOS 版本 : {安全取值(bios, 'SMBIOSMajorVersion')}."
                          f"{安全取值(bios, 'SMBIOSMinorVersion')}")
            结果.append("")
    except Exception as 异常:
        结果.append(友好失败提示("BIOS", 异常))
    return 结果


def 获取内存信息(wmi连接):
    """内存：总容量 + 每条内存的厂商/部件号/容量/频率/插槽"""
    结果 = [模块标题("内存系统 (Memory)")]
    try:
        系统 = wmi连接.Win32_ComputerSystem()[0]
        总容量 = 安全取值(系统, "TotalPhysicalMemory", 0)
        结果.append(f"  总物理内存    : {字节转GB(总容量)}")
    except Exception as 异常:
        结果.append(友好失败提示("总内存", 异常))

    try:
        内存条列表 = wmi连接.Win32_PhysicalMemory()
        结果.append(f"  内存条数量    : {len(内存条列表)} 条\n")
        for 序号, 内存条 in enumerate(内存条列表, 1):
            结果.append(f"  【内存条 {序号}】")
            结果.append(f"    厂商        : {安全取值(内存条, 'Manufacturer')}")
            结果.append(f"    部件号(型号): {安全取值(内存条, 'PartNumber')}")
            结果.append(f"    序列号      : {安全取值(内存条, 'SerialNumber')}")
            结果.append(f"    单条容量    : {字节转GB(安全取值(内存条, 'Capacity', 0))}")
            结果.append(f"    额定频率    : {安全取值(内存条, 'Speed')} MT/s")
            结果.append(f"    当前频率    : {安全取值(内存条, 'ConfiguredClockSpeed')} MT/s")
            结果.append(f"    插槽编号    : {安全取值(内存条, 'DeviceLocator')}")
            结果.append(f"    内存类型    : {安全取值(内存条, 'SMBIOSMemoryType')}"
                        "（26=DDR4，34=DDR5，仅供参考）")
            # 时序（CL-tRCD-tRP-tRAS）WMI 不暴露，如实说明
            结果.append("    时序        : （WMI 接口不提供时序参数）")
            结果.append("")
    except Exception as 异常:
        结果.append(友好失败提示("内存条", 异常))
    return 结果


def 获取存储信息(wmi连接):
    """存储：所有硬盘的厂商、型号、序列号、容量、接口类型、固件版本"""
    结果 = [模块标题("存储设备 (Storage)")]
    try:
        磁盘列表 = wmi连接.Win32_DiskDrive()
        if not 磁盘列表:
            结果.append("  未检测到存储设备")
            return 结果

        # 通过存储命名空间（MSFT_PhysicalDisk）获取准确的 SSD/HDD 介质类型
        # MediaType：3=HDD，4=SSD，5=SCM；以序列号作为关联键
        介质类型映射 = {}
        try:
            import win32com.client
            存储连接 = win32com.client.Dispatch(
                "WbemScripting.SWbemLocator"
            ).ConnectServer(".", r"root\Microsoft\Windows\Storage")
            for 物理盘 in 存储连接.ExecQuery(
                "SELECT SerialNumber, MediaType FROM MSFT_PhysicalDisk"
            ):
                序列号键 = str(物理盘.SerialNumber or "").strip().replace("_", "").replace(".", "")
                if 序列号键:
                    介质类型映射[序列号键] = {3: "机械硬盘 (HDD)", 4: "固态硬盘 (SSD)"}.get(
                        物理盘.MediaType, "未知"
                    )
        except Exception:
            pass  # 存储命名空间查询失败时退回到型号推断

        for 序号, 磁盘 in enumerate(磁盘列表, 1):
            型号 = 安全取值(磁盘, "Model")
            接口类型 = 安全取值(磁盘, "InterfaceType")
            序列号 = 安全取值(磁盘, "SerialNumber")
            # 优先使用 MSFT_PhysicalDisk 的准确介质类型
            匹配键 = 序列号.replace("_", "").replace(".", "")
            设备类型 = 介质类型映射.get(匹配键)
            if not 设备类型:
                # 退回方案：根据型号关键词推断
                设备类型 = "固态硬盘 (SSD)" if ("NVMe" in 型号.upper() or "SSD" in 型号.upper()) \
                    else "机械硬盘 (HDD)/未知"
            结果.append(f"  【磁盘 {序号}】（{设备类型}）")
            # WMI 的 Model 通常已包含厂商（如 Samsung/Kingston/WD），单独提取难以保证准确
            结果.append(f"    厂商/型号   : {型号}")
            结果.append(f"    序列号      : {序列号}")
            结果.append(f"    总容量      : {字节转GB(安全取值(磁盘, 'Size', 0))}")
            结果.append(f"    接口类型    : {接口类型}")
            结果.append(f"    固件版本    : {安全取值(磁盘, 'FirmwareRevision')}")
            结果.append(f"    分区数量    : {安全取值(磁盘, 'Partitions')}")
            结果.append("")
    except Exception as 异常:
        结果.append(友好失败提示("存储设备", 异常))
    return 结果


def 获取显卡信息(wmi连接):
    """显示适配器：厂商、完整型号、显存、驱动版本、驱动日期"""
    结果 = [模块标题("显示适配器 (GPU)")]
    try:
        显卡列表 = wmi连接.Win32_VideoController()
        if not 显卡列表:
            结果.append("  未检测到显示适配器")
            return 结果
        for 序号, 显卡 in enumerate(显卡列表, 1):
            显存字节 = 安全取值(显卡, "AdapterRAM", 0)
            # AdapterRAM 为无符号32位，>4GB 显存会溢出，需提示
            try:
                显存值 = int(显存字节)
                if 显存值 < 0:
                    显存描述 = f"{(显存值 + 2 ** 32) / (1024 ** 3):.2f} GB"
                elif 显存值 >= 4 * 1024 ** 3:
                    显存描述 = f"{显存值 / (1024 ** 3):.2f} GB（WMI 32位字段，超大显存可能不准）"
                else:
                    显存描述 = f"{显存值 / (1024 ** 3):.2f} GB"
            except (TypeError, ValueError):
                显存描述 = "未知"
            结果.append(f"  【显卡 {序号}】")
            结果.append(f"    厂商        : {安全取值(显卡, 'AdapterCompatibility')}")
            结果.append(f"    完整型号    : {安全取值(显卡, 'Name')}")
            结果.append(f"    显存大小    : {显存描述}")
            结果.append(f"    驱动版本    : {安全取值(显卡, 'DriverVersion')}")
            结果.append(f"    驱动日期    : {解析WMI日期(安全取值(显卡, 'DriverDate', ''))}")
            结果.append(f"    当前分辨率  : {安全取值(显卡, 'CurrentHorizontalResolution')} x "
                        f"{安全取值(显卡, 'CurrentVerticalResolution')}")
            结果.append("")
    except Exception as 异常:
        结果.append(友好失败提示("显示适配器", 异常))
    return 结果


def 获取网卡信息(wmi连接):
    """网络适配器：仅物理网卡的厂商、型号、MAC、速率、类型"""
    结果 = [模块标题("网络适配器 (Network)")]
    try:
        # PhysicalAdapter=True 过滤掉纯虚拟协议网卡，再排除已知虚拟化软件的网卡
        虚拟网卡关键词 = ("VirtualBox", "VMware", "Hyper-V", "TAP-", "TUN ",
                         "OpenVPN", "WireGuard", "Virtual", "蓝牙", "Bluetooth Device")
        网卡列表 = wmi连接.Win32_NetworkAdapter(PhysicalAdapter=True)
        有效网卡 = [
            网卡 for 网卡 in 网卡列表
            if 安全取值(网卡, "MACAddress", "")
            and not any(词 in 安全取值(网卡, "Name", "") for 词 in 虚拟网卡关键词)
        ]
        if not 有效网卡:
            结果.append("  未检测到物理网卡")
            return 结果
        for 序号, 网卡 in enumerate(有效网卡, 1):
            速率 = 安全取值(网卡, "Speed", None)
            try:
                速率值 = int(速率) if 速率 else 0
                # 未连接的网卡 Speed 常返回 uint64 最大值或 0，超过 100Gbps 视为无效
                if 0 < 速率值 < 100 * 10 ** 12:
                    速率描述 = f"{速率值 / 1_000_000:.0f} Mbps"
                else:
                    速率描述 = "未知（未连接）"
            except (TypeError, ValueError):
                速率描述 = "未知（未连接）"
            结果.append(f"  【网卡 {序号}】")
            结果.append(f"    厂商        : {安全取值(网卡, 'Manufacturer')}")
            结果.append(f"    型号        : {安全取值(网卡, 'Name')}")
            结果.append(f"    MAC 地址    : {安全取值(网卡, 'MACAddress')}")
            结果.append(f"    连接速率    : {速率描述}")
            结果.append(f"    网卡类型    : {安全取值(网卡, 'AdapterType')}")
            结果.append(f"    连接状态    : {'已连接' if 安全取值(网卡, 'NetConnectionStatus') == 2 else '未连接/禁用'}")
            结果.append("")
    except Exception as 异常:
        结果.append(友好失败提示("网络适配器", 异常))
    return 结果


def 获取音频设备信息(wmi连接):
    """音频设备：厂商与型号"""
    结果 = [模块标题("音频设备 (Audio)")]
    try:
        音频列表 = wmi连接.Win32_SoundDevice()
        if not 音频列表:
            结果.append("  未检测到音频设备")
            return 结果
        for 序号, 音频 in enumerate(音频列表, 1):
            结果.append(f"  【音频设备 {序号}】")
            结果.append(f"    厂商        : {安全取值(音频, 'Manufacturer')}")
            结果.append(f"    型号        : {安全取值(音频, 'Name')}")
            结果.append(f"    状态        : {安全取值(音频, 'Status')}")
            结果.append("")
    except Exception as 异常:
        结果.append(友好失败提示("音频设备", 异常))
    return 结果


def 获取输入设备信息(wmi连接):
    """输入设备：键盘与鼠标的基础型号信息"""
    结果 = [模块标题("输入设备 (Input)")]
    try:
        for 序号, 键盘 in enumerate(wmi连接.Win32_Keyboard(), 1):
            结果.append(f"  【键盘 {序号}】{安全取值(键盘, 'Name')}（{安全取值(键盘, 'Description')}）")
        for 序号, 鼠标 in enumerate(wmi连接.Win32_PointingDevice(), 1):
            结果.append(f"  【指针设备 {序号}】{安全取值(鼠标, 'Name')}，厂商："
                        f"{安全取值(鼠标, 'Manufacturer')}，接口：{安全取值(鼠标, 'DeviceInterface')}")
        结果.append("")
    except Exception as 异常:
        结果.append(友好失败提示("输入设备", 异常))
    return 结果


# ============================================================================
# 汇总入口
# ============================================================================

def 采集全部硬件信息(进度回调=None):
    """
    采集所有硬件类别信息，返回完整报告字符串。
    进度回调：可选函数(当前步骤名)，供 GUI 更新状态栏。
    """
    步骤列表 = [
        ("处理器", 获取处理器信息),
        ("主板/BIOS", 获取主板信息),
        ("内存", 获取内存信息),
        ("存储设备", 获取存储信息),
        ("显示适配器", 获取显卡信息),
        ("网络适配器", 获取网卡信息),
        ("音频设备", 获取音频设备信息),
        ("输入设备", 获取输入设备信息),
    ]

    报告头部 = [
        "=" * 60,
        "        Windows 硬件信息检测报告",
        f"        生成时间：{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "=" * 60,
    ]

    try:
        连接 = wmi.WMI()  # 建立 root\cimv2 命名空间连接（基于 pywin32 COM）
    except Exception as 异常:
        return "\n".join(报告头部) + "\n\n" + 友好失败提示("WMI 基础服务（所有模块均依赖）", 异常)

    全部内容 = list(报告头部)
    for 步骤名, 采集函数 in 步骤列表:
        if 进度回调:
            进度回调(f"正在读取：{步骤名} ...")
        try:
            全部内容.extend(采集函数(连接))
        except Exception as 异常:  # 单层兜底，保证某一模块崩溃不影响其他模块
            全部内容.append(f"\n{模块标题(步骤名)}")
            全部内容.append(友好失败提示(步骤名, 异常))
    return "\n".join(全部内容)


# ============================================================================
# 命令行模式
# ============================================================================

def 命令行模式():
    """在控制台输出格式化硬件报告"""
    print(采集全部硬件信息(进度回调=lambda 步骤: print(f"[采集] {步骤}", file=sys.stderr)))


# ============================================================================
# GUI 模式（tkinter，标准库无需额外安装）
# ============================================================================

def 启动GUI():
    """启动图形界面：文本区展示报告，支持刷新/保存/复制"""
    import tkinter as tk
    from tkinter import ttk, scrolledtext, filedialog, messagebox
    import threading

    根窗口 = tk.Tk()
    根窗口.title("Windows 硬件信息检测工具 (WMI)")
    根窗口.geometry("900x650")

    # 顶部按钮区
    按钮栏 = ttk.Frame(根窗口, padding=6)
    按钮栏.pack(fill=tk.X)

    状态变量 = tk.StringVar(value="就绪，点击「开始检测」获取硬件信息")

    报告文本框 = scrolledtext.ScrolledText(
        根窗口, font=("Consolas", 10), wrap=tk.NONE, state=tk.DISABLED
    )
    报告文本框.pack(fill=tk.BOTH, expand=True, padx=6)

    def 更新文本框(内容):
        """主线程更新文本框内容"""
        报告文本框.config(state=tk.NORMAL)
        报告文本框.delete("1.0", tk.END)
        报告文本框.insert(tk.END, 内容)
        报告文本框.config(state=tk.DISABLED)

    def 后台采集():
        """子线程执行采集，避免阻塞 GUI"""
        import pythoncom
        # COM 规则：每个使用 WMI 的线程必须先初始化 COM 环境
        pythoncom.CoInitialize()
        try:
            报告 = 采集全部硬件信息(
                进度回调=lambda 步骤: 根窗口.after(0, 状态变量.set, 步骤)
            )
            根窗口.after(0, 更新文本框, 报告)
            根窗口.after(0, 状态变量.set, "检测完成")
        except Exception as 异常:
            根窗口.after(0, 更新文本框, 友好失败提示("整体采集流程", 异常))
            根窗口.after(0, 状态变量.set, "检测失败，请根据提示处理后重试")
        finally:
            pythoncom.CoUninitialize()

    def 开始检测():
        状态变量.set("正在初始化 WMI 连接 ...")
        更新文本框("正在采集硬件信息，请稍候 ...")
        threading.Thread(target=后台采集, daemon=True).start()

    def 保存报告():
        内容 = 报告文本框.get("1.0", tk.END).strip()
        if not 内容 or "正在采集" in 内容:
            messagebox.showinfo("提示", "请先完成检测再保存")
            return
        文件路径 = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("文本文件", "*.txt")],
            initialfile=f"硬件检测报告_{datetime.datetime.now():%Y%m%d_%H%M%S}.txt",
        )
        if 文件路径:
            with open(文件路径, "w", encoding="utf-8") as 文件:
                文件.write(内容)
            状态变量.set(f"已保存：{文件路径}")

    def 复制全部():
        根窗口.clipboard_clear()
        根窗口.clipboard_append(报告文本框.get("1.0", tk.END))
        状态变量.set("报告内容已复制到剪贴板")

    ttk.Button(按钮栏, text="开始检测", command=开始检测).pack(side=tk.LEFT, padx=4)
    ttk.Button(按钮栏, text="保存报告", command=保存报告).pack(side=tk.LEFT, padx=4)
    ttk.Button(按钮栏, text="复制全部", command=复制全部).pack(side=tk.LEFT, padx=4)
    ttk.Label(按钮栏, textvariable=状态变量, foreground="gray").pack(side=tk.LEFT, padx=12)

    # 启动后自动检测一次
    根窗口.after(300, 开始检测)
    根窗口.mainloop()


# ============================================================================
# 程序入口
# ============================================================================

if __name__ == "__main__":
    # 冻结环境（PyInstaller exe）必须调用：py-cpuinfo 内部用 multiprocessing 子进程
    # 读取 CPUID，缺少 freeze_support 会导致子进程递归启动主程序（进程风暴）
    import multiprocessing
    multiprocessing.freeze_support()

    if "--cli" in sys.argv:
        命令行模式()
    else:
        启动GUI()
