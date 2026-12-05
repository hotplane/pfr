# -*- coding: utf-8 -*-
conjudge = "满足"  # 指标判定结果：满足/不满足，由主程序在结论生成前更新
unit_date, unit_name, unit_no, unit_condition, unit_typedes, test_type, unit_cap = "", "", "", "", "", "", ""
load_point, load_point_per, load_range_text, load_pointsum_text = "", "", "", ""
speed_dev, Hz_dev, speed_dev_sum, Hz_dev_sum = "", "", "", ""
time_start, tablenum, fignum = "", "", ""

report_des = {  
    "abstract": lambda: (
        f"{unit_date},对{unit_name}{unit_no}号机组进行了{unit_condition}{load_range_text}{test_type}。"
        f"试验在机组长期运行方式下进行，按{load_pointsum_text}工况进行，所有工况的试验均在机组运行稳定情况下进行。"
        f"通过记录数据，对该机组的一次调频响应滞后时间、幅度调整指标、动态转速不等率等进行了计算分析"
        f"给出了试验结论，并对存在问题进行了分析，提出了下一步的整改意见。"),

    "preface2": lambda: (
        f"为了考察{unit_name}{unit_no}号机组{unit_condition}{load_range_text}调峰参与电网运行的一次调频性能，"
        f"同时确保发电机组参与电网一次调频时的调节安全，按照相关国家、行业标准与电网调度的要求，对该机组进行一次调频试验。"),

    "design1": lambda: (
        f"本机组额定负荷{unit_cap}，机组正常运行时，当CCS协调控制投入时，一次调频由DEH控制系统和CCS协调系统共同实现。"
        f"DEH侧的一次调频起到快速反应的作用，当DEH侧的一次调频起作用后，CCS侧的一次调频动作，"
        f"起到避免CCS协调将一次调频作用反调回去的目的，同时CCS侧的一次调频可以最终达到一次调频要求值的目的。"
        f"当机组在CCS协调没有投入时，一次调频功能由DEH控制系统来单独实现。"),
                
    "test_des_start": lambda: (f"试验时，投入CCS控制方式，负荷稳定在{load_point}MW左右，通过强制改变转差数值进行试验，"
                               f"分别强制转速差为{speed_dev_sum}即网频频差{Hz_dev_sum}。"),
    "test_des_single": lambda: (f"{time_start}试验开始，把逻辑中的转差信号强制为{speed_dev}（{Hz_dev}），待负荷稳定后，将强制值恢复。"
                                 f"观察并记录试验结果，见试验数据及过程分析表4-{tablenum}和4-{tablenum+1}，曲线记录见附录A中图A.{fignum}。"),
    "conclusion": lambda: (
        f"试验数据表明，{unit_name}{unit_no}号机组在{unit_condition}{load_range_text}{test_type}的功能，在{load_pointsum_text}工况下"
        f"对应的响应滞后时间、上升时间、调节时间、75%目标负荷时间、90%目标负荷时间等动态数据指标。"
        f"能够满足国家标准GB/T 40595-2021《并网电源一次调频技术规定及试验导则》和《京津唐电网燃煤发电机组灵活性改造能力验收监管暂行办法》所规定的要求。"
                           
                          
                           
                           ),

    
}