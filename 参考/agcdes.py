# -*- coding: utf-8 -*-
cycno, startload, endcmd, setrate, starttime, endtime, overtime, tablenum, fignum = "","","","","","","","",""
minrate, respmaxtime, dynamicdev, staticdev, annexnum= "", "", "", "", ""
conjudge = "满足"  # 指标判定结果：满足/不满足，由主程序在结论生成前更新
unit_date, unit_name, unit_no, unit_condition, unit_typedes, min_load, max_load = "", "", "", "", "", "", ""
report_des = {  
    "abstract": lambda: (
        f"{unit_date},对{unit_name}{unit_no}号机组进行了{unit_condition}{min_load}%Pe~{max_load}%Pe的自动发电控制（AGC）性能试验。"
        f"试验包含AGC试验条件检查和AGC性能试验，AGC试验条件检查通过检查调度和机组AGC通信状态信号，"
        f"并与调度开展联调试验，保证AGC通信信号正常；AGC性能试验为变动负荷试验。选择单向斜坡变动的负荷指令变动模式进行，"
        f"AGC性能试验在机组较低负荷、较高负荷分别进行，通过记录数据，对该机组的AGC试验主要参数指标进行计算分析，给出试验结论，"
        f"并对存在问题进行分析，提出下一步的整改意见。"),

    "preface": lambda: (
        f"通过{unit_name}{unit_no}号机组{unit_condition}{min_load}%Pe~{max_load}%Pe自动发电控制（AGC）试验，"
        f"检验机组AGC逻辑的正确性、升降负荷速率、相关参数的调节品质，考核协调控制系统的负荷响应能力和适应负荷连续变化的能力，"
        f"考察控制系统的自动发电控制水平，按一定的速率跟踪中调要求的负荷指令出力，满足AGC控制技术要求。"
        f"本机组为{unit_typedes}的火电机组，考核指标按附录B中{unit_typedes}的火电机组指标执行。"),

    "deepdes": (f"变动负荷AGC试验，可以选择单向斜坡变动的负荷指令变动模式和三角波变动的负荷指令变动模式中的一种或两种模式进行。"
                f"采用单向斜坡变动的负荷指令变动模式时，单向斜坡指令变动在升、降负荷的方向上分别进行，"
                f"两个负荷变动试验之间的稳定时间应不少于20min。采用三角波变动的负荷指令变动模式时，三角波负荷指令变动幅度为5%Pe，"
                f"指令曲线应设计为2.5个以上的无间断连续三角波形式。变负荷AGC性能测试可在机组深度调峰负荷段、低负荷段、高负荷段分别进行。"),

    "fulldes": (f"变动负荷AGC试验，可以选择单向斜坡变动的负荷指令变动模式和三角波变动的负荷指令变动模式中的一种或两种模式进行。"
                f"采用单向斜坡变动的负荷指令变动模式时，单向斜坡指令变动在升、降负荷的方向上分别进行，两个负荷变动试验之间的稳定时间应不少于20min。"
                f"采用三角波变动的负荷指令变动模式时，三角波负荷指令变动幅度为5%Pe，指令曲线应设计为2.5个以上的无间断连续三角波形式。"
                f"变负荷AGC性能测试可在机组深度调峰负荷段、低负荷段、高负荷段分别进行。"),

    "cycdes": lambda: (
        f"第{cycno}周期试验"
        f"开始时机组负荷为{startload}MW，"
        f"目标负荷设为{endcmd}MW，"
        f"负荷变化率设定为{setrate}MW/min，"
        f"负荷指令{starttime}开始动作，"
        f"实际负荷{endtime}到达目标值，"
        f"{overtime}进入稳态，"
        f"试验数据如表{tablenum}所示，"
        f"试验曲线见附录A中图A.{fignum}所示。"),
        
    "cyccona": lambda: (f"a) 负荷平均变化速率最小为{minrate}%Pe/min，参照表B.{annexnum}，指标{conjudge}相关要求；"),
    "cycconb": lambda: (f"b) 负荷响应时间最大为{respmaxtime}s，参照表B.{annexnum}，指标{conjudge}相关要求；"),
    "cycconc": lambda: (f"c) 负荷动态过调量最大为{dynamicdev}%Pe，参照表B.{annexnum}，指标{conjudge}相关要求；"),
    "cyccond": lambda: (f"d) 负荷稳态偏差平均值为{staticdev}%Pe，参照表B.{annexnum}，指标{conjudge}相关要求；")

    
}