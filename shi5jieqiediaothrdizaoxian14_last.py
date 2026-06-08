import pandas as pd
import os
import sys
from datetime import datetime
from typing import Dict, List, Optional, Tuple, Union
from openpyxl import Workbook
from openpyxl.styles import Border, Side, Alignment
from openpyxl.utils import get_column_letter
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# 获取当前运行环境的路径ggg
def get_app_path():
    """获取应用程序的根路径，支持直接运行和打包后的exe"""
    if getattr(sys, 'frozen', False):
        # 如果是打包后的exe
        return os.path.dirname(sys.executable)
    else:
        # 如果是直接运行的Python脚本
        return os.path.dirname(os.path.abspath(__file__))

class ThresholdSettings:
    """阈值设置窗口类"""
    def __init__(self, root):
        self.root = root
        self.root.title("网络指标变动快速识别工具")
        self.root.geometry("500x300")
        self.root.resizable(False, False)
        
        # 设置中文字体
        self.style = ttk.Style()
        self.style.configure("TLabel", font=("SimHei", 10))
        self.style.configure("TButton", font=("SimHei", 10))
        self.style.configure("TFrame", background="#f0f0f0")
        
        # 创建输入变量
        # 无线接通率类指标
        self.connect_deterioration = tk.StringVar(value="95")
        self.connect_normal = tk.StringVar(value="98")
        
        # 切换成功率类指标
        self.handover_out_deterioration = tk.StringVar(value="95")
        self.handover_out_normal = tk.StringVar(value="98")
        
        self.handover_in_deterioration = tk.StringVar(value="90")
        self.handover_in_normal = tk.StringVar(value="96")
        
        # 掉线率类指标
        self.drop_deterioration = tk.StringVar(value="3")
        self.drop_normal = tk.StringVar(value="1")
        
        # VoNR上行丢包率
        self.vonr_ul_loss_deterioration = tk.StringVar(value="3")
        self.vonr_ul_loss_normal = tk.StringVar(value="1")
        
        # VoNR下行丢包率
        self.vonr_dl_loss_deterioration = tk.StringVar(value="3")
        self.vonr_dl_loss_normal = tk.StringVar(value="1")
        
        # VONR Flow掉线率
        self.vonr_flow_drop_deterioration = tk.StringVar(value="3")
        self.vonr_flow_drop_normal = tk.StringVar(value="1")
        
        # 吞吐量类指标
        self.throughput_threshold = tk.StringVar(value="10")
        
        # 干扰电平类指标
        self.interference_deterioration = tk.StringVar(value="-105")
        self.interference_normal = tk.StringVar(value="-110")
        
        # 创建界面
        self.create_widgets()
        
        # 结果变量
        self.result = None
        
        # 绑定窗口关闭事件
        self.root.protocol("WM_DELETE_WINDOW", self.on_cancel)
    
    def create_widgets(self):
        """创建界面组件"""
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建标签页
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill=tk.BOTH, expand=True, pady=10)
        
        # 无线接通率和切换成功率标签页
        conn_handover_frame = ttk.Frame(notebook)
        notebook.add(conn_handover_frame, text="无线接通率和切换成功率")
        
        # 掉线率和丢包率标签页
        drop_loss_frame = ttk.Frame(notebook)
        notebook.add(drop_loss_frame, text="掉线率和丢包率")
        
        # 吞吐量标签页
        throughput_frame = ttk.Frame(notebook)
        notebook.add(throughput_frame, text="吞吐量")
        
        # 干扰电平标签页
        interference_frame = ttk.Frame(notebook)
        notebook.add(interference_frame, text="干扰电平")
        
        # ===== 无线接通率和切换成功率设置 =====
        ttk.Label(conn_handover_frame, text="指标名称").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Label(conn_handover_frame, text="恶化门限 (%)").grid(row=0, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Label(conn_handover_frame, text="正常门限 (%)").grid(row=0, column=2, padx=5, pady=5, sticky=tk.W)
        
        # 无线接通率
        ttk.Label(conn_handover_frame, text="无线接通率:").grid(row=1, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(conn_handover_frame, textvariable=self.connect_deterioration, width=10).grid(row=1, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(conn_handover_frame, textvariable=self.connect_normal, width=10).grid(row=1, column=2, padx=5, pady=5, sticky=tk.W)
        
        # 系统内切换出成功率
        ttk.Label(conn_handover_frame, text="系统内切换出成功率:").grid(row=2, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(conn_handover_frame, textvariable=self.handover_out_deterioration, width=10).grid(row=2, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(conn_handover_frame, textvariable=self.handover_out_normal, width=10).grid(row=2, column=2, padx=5, pady=5, sticky=tk.W)
        
        # 系统内切换入成功率
        ttk.Label(conn_handover_frame, text="系统内切换入成功率:").grid(row=3, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(conn_handover_frame, textvariable=self.handover_in_deterioration, width=10).grid(row=3, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(conn_handover_frame, textvariable=self.handover_in_normal, width=10).grid(row=3, column=2, padx=5, pady=5, sticky=tk.W)
        
        # ===== 掉线率和丢包率设置 =====
        ttk.Label(drop_loss_frame, text="指标名称").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Label(drop_loss_frame, text="恶化门限 (%)").grid(row=0, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Label(drop_loss_frame, text="正常门限 (%)").grid(row=0, column=2, padx=5, pady=5, sticky=tk.W)
        
        # 无线掉线率
        ttk.Label(drop_loss_frame, text="无线掉线率:").grid(row=1, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(drop_loss_frame, textvariable=self.drop_deterioration, width=10).grid(row=1, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(drop_loss_frame, textvariable=self.drop_normal, width=10).grid(row=1, column=2, padx=5, pady=5, sticky=tk.W)
        
        # VoNR上行丢包率
        ttk.Label(drop_loss_frame, text="VoNR上行丢包率:").grid(row=2, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(drop_loss_frame, textvariable=self.vonr_ul_loss_deterioration, width=10).grid(row=2, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(drop_loss_frame, textvariable=self.vonr_ul_loss_normal, width=10).grid(row=2, column=2, padx=5, pady=5, sticky=tk.W)
        
        # VoNR下行丢包率
        ttk.Label(drop_loss_frame, text="VoNR下行丢包率:").grid(row=3, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(drop_loss_frame, textvariable=self.vonr_dl_loss_deterioration, width=10).grid(row=3, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(drop_loss_frame, textvariable=self.vonr_dl_loss_normal, width=10).grid(row=3, column=2, padx=5, pady=5, sticky=tk.W)
        
        # VONR Flow掉线率
        ttk.Label(drop_loss_frame, text="VONR Flow掉线率:").grid(row=4, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(drop_loss_frame, textvariable=self.vonr_flow_drop_deterioration, width=10).grid(row=4, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(drop_loss_frame, textvariable=self.vonr_flow_drop_normal, width=10).grid(row=4, column=2, padx=5, pady=5, sticky=tk.W)
        
        # ===== 吞吐量设置 =====
        ttk.Label(throughput_frame, text="指标名称").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Label(throughput_frame, text="恶化门限 (%)").grid(row=0, column=1, padx=5, pady=5, sticky=tk.W)
        
        # 小区上行UE Throughput
        ttk.Label(throughput_frame, text="小区上行UE Throughput:").grid(row=1, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(throughput_frame, textvariable=self.throughput_threshold, width=10).grid(row=1, column=1, padx=5, pady=5, sticky=tk.W)
        
        # 小区下行UE Throughput
        ttk.Label(throughput_frame, text="小区下行UE Throughput:").grid(row=2, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(throughput_frame, textvariable=self.throughput_threshold, width=10).grid(row=2, column=1, padx=5, pady=5, sticky=tk.W)
        
        # 提示信息
        ttk.Label(throughput_frame, text="注: 小区上行和下行UE Throughput使用相同的恶化门限", foreground="blue").grid(row=3, column=0, columnspan=2, padx=5, pady=10, sticky=tk.W)
        
        # ===== 干扰电平设置 =====
        ttk.Label(interference_frame, text="指标名称").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Label(interference_frame, text="恶化门限 (dBm)").grid(row=0, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Label(interference_frame, text="正常门限 (dBm)").grid(row=0, column=2, padx=5, pady=5, sticky=tk.W)
        
        # 小区上行平均干扰电平
        ttk.Label(interference_frame, text="小区上行平均干扰电平:").grid(row=1, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(interference_frame, textvariable=self.interference_deterioration, width=10).grid(row=1, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(interference_frame, textvariable=self.interference_normal, width=10).grid(row=1, column=2, padx=5, pady=5, sticky=tk.W)
        
        # PUSCH信道平均干扰电平
        ttk.Label(interference_frame, text="PUSCH信道平均干扰电平:").grid(row=2, column=0, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(interference_frame, textvariable=self.interference_deterioration, width=10).grid(row=2, column=1, padx=5, pady=5, sticky=tk.W)
        ttk.Entry(interference_frame, textvariable=self.interference_normal, width=10).grid(row=2, column=2, padx=5, pady=5, sticky=tk.W)
        
        # 提示信息
        ttk.Label(interference_frame, text="注: 小区上行和PUSCH信道使用相同的门限", foreground="blue").grid(row=3, column=0, columnspan=2, padx=5, pady=10, sticky=tk.W)
        
        # 按钮框架
        button_frame = ttk.Frame(main_frame, padding=10)
        button_frame.pack(fill=tk.X, pady=10)
        
        ttk.Button(button_frame, text="确定", command=self.on_confirm).pack(side=tk.RIGHT, padx=5)
        ttk.Button(button_frame, text="取消", command=self.on_cancel).pack(side=tk.RIGHT, padx=5)
    
    def on_confirm(self):
        """确认按钮回调"""
        try:
            # 验证并转换输入值
            thresholds = {
                'connect_deterioration': float(self.connect_deterioration.get()) / 100,
                'connect_normal': float(self.connect_normal.get()) / 100,
                'handover_out_deterioration': float(self.handover_out_deterioration.get()) / 100,
                'handover_out_normal': float(self.handover_out_normal.get()) / 100,
                'handover_in_deterioration': float(self.handover_in_deterioration.get()) / 100,
                'handover_in_normal': float(self.handover_in_normal.get()) / 100,
                'drop_deterioration': float(self.drop_deterioration.get()) / 100,
                'drop_normal': float(self.drop_normal.get()) / 100,
                'vonr_ul_loss_deterioration': float(self.vonr_ul_loss_deterioration.get()) / 100,
                'vonr_ul_loss_normal': float(self.vonr_ul_loss_normal.get()) / 100,
                'vonr_dl_loss_deterioration': float(self.vonr_dl_loss_deterioration.get()) / 100,
                'vonr_dl_loss_normal': float(self.vonr_dl_loss_normal.get()) / 100,
                'vonr_flow_drop_deterioration': float(self.vonr_flow_drop_deterioration.get()) / 100,
                'vonr_flow_drop_normal': float(self.vonr_flow_drop_normal.get()) / 100,
                'throughput_threshold': float(self.throughput_threshold.get()) / 100,
                'interference_deterioration': float(self.interference_deterioration.get()),
                'interference_normal': float(self.interference_normal.get())
            }
            
            # 验证门限合理性
            if thresholds['connect_deterioration'] >= thresholds['connect_normal']:
                raise ValueError("无线接通率的恶化门限必须低于正常门限")
            
            if thresholds['handover_out_deterioration'] >= thresholds['handover_out_normal']:
                raise ValueError("系统内切换出成功率的恶化门限必须低于正常门限")
            
            if thresholds['handover_in_deterioration'] >= thresholds['handover_in_normal']:
                raise ValueError("系统内切换入成功率的恶化门限必须低于正常门限")
            
            if thresholds['drop_deterioration'] <= thresholds['drop_normal']:
                raise ValueError("无线掉线率的恶化门限必须高于正常门限")
            
            if thresholds['vonr_ul_loss_deterioration'] <= thresholds['vonr_ul_loss_normal']:
                raise ValueError("VoNR上行丢包率的恶化门限必须高于正常门限")
            
            if thresholds['vonr_dl_loss_deterioration'] <= thresholds['vonr_dl_loss_normal']:
                raise ValueError("VoNR下行丢包率的恶化门限必须高于正常门限")
            
            if thresholds['vonr_flow_drop_deterioration'] <= thresholds['vonr_flow_drop_normal']:
                raise ValueError("VONR Flow掉线率的恶化门限必须高于正常门限")
            
            if thresholds['throughput_threshold'] <= 0 or thresholds['throughput_threshold'] >= 1:
                raise ValueError("吞吐量类指标的恶化门限必须在0-100%之间")
            
            if thresholds['interference_deterioration'] <= thresholds['interference_normal']:
                raise ValueError("干扰电平类指标的恶化门限必须高于正常门限")
            
            self.result = thresholds
            self.root.destroy()
            
        except ValueError as e:
            messagebox.showerror("输入错误", str(e))
    
    def on_cancel(self):
        """取消按钮回调和窗口关闭事件处理"""
        self.result = None  # 明确设置结果为None
        self.root.destroy()

def get_thresholds():
    """获取用户设置的门限值"""
    root = tk.Tk()
    app = ThresholdSettings(root)
    root.mainloop()
    
    # 如果用户点击了确认，返回设置的门限值，否则返回None
    return app.result

def get_file_path(default_path: str) -> Optional[str]:
    """获取输入文件路径，优先使用默认路径，否则弹出文件选择对话框"""
    if os.path.exists(default_path):
        print(f"使用默认文件路径: {default_path}")
        return default_path
    
    print(f"警告: 默认文件路径 '{default_path}' 不存在")
    root = tk.Tk()
    root.withdraw()  # 隐藏主窗口
    
    file_path = filedialog.askopenfilename(
        title="选择kpiin.xlsx文件",
        filetypes=[("Excel files", "*.xlsx")]
    )
    
    return file_path if file_path else None

def read_excel_file(file_path: str) -> Optional[pd.DataFrame]:
    """读取Excel文件并返回DataFrame"""
    try:
        print(f"尝试读取文件: {file_path}")
        df = pd.read_excel(file_path)
        print(f"成功读取文件: {file_path}")
        print(f"数据包含 {len(df)} 行，列名: {list(df.columns)}")
        return df
    except FileNotFoundError:
        print(f"错误: 文件 '{file_path}' 不存在")
        return None
    except Exception as e:
        print(f"读取文件时出错: {e}")
        return None

def find_column(df: pd.DataFrame, possible_names: List[str]) -> Optional[str]:
    """查找列名，支持不区分大小写"""
    for name in possible_names:
        if name in df.columns:
            print(f"找到列: {name}")
            return name
    
    columns_lower = [col.lower() for col in df.columns]
    for name in possible_names:
        if name.lower() in columns_lower:
            actual_name = df.columns[columns_lower.index(name.lower())]
            print(f"找到列(不区分大小写): {actual_name}")
            return actual_name
    
    return None

def validate_data_columns(df: pd.DataFrame) -> Tuple[Optional[str], Optional[str], List[Tuple[str, str, str]]]:
    """验证并获取分析所需的列"""
    date_column = find_column(df, ['日期', 'date', '时间'])
    if not date_column:
        print("错误: 找不到日期列")
        return None, None, None
    
    cgi_column = find_column(df, ['CGI', 'cgi', '基站ID'])
    if not cgi_column:
        print("错误: 找不到CGI列")
        return None, None, None
    
    # 查找所有指标列
    value_columns = []
    
    # 查找无线接通率
    wireless_connect_rate = find_column(df, ['无线接通率（DU物理小区）(%)', '无线接通率'])
    if wireless_connect_rate:
        value_columns.append(('无线接通率', wireless_connect_rate, 'connect'))
    
    # 查找系统内切换出成功率
    handover_out_rate = find_column(df, ['系统内切换出成功率(%)', '系统内切换出成功率'])
    if handover_out_rate:
        value_columns.append(('系统内切换出成功率', handover_out_rate, 'handover_out'))
    
    # 查找系统内切换入成功率
    handover_in_rate = find_column(df, ['系统内切换入成功率(%)', '系统内切换入成功率'])
    if handover_in_rate:
        value_columns.append(('系统内切换入成功率', handover_in_rate, 'handover_in'))
    
    # 查找无线掉线率
    wireless_drop_rate = find_column(df, ['无线掉线率(%)', '无线掉线率'])
    if wireless_drop_rate:
        value_columns.append(('无线掉线率', wireless_drop_rate, 'drop'))
    
    # 查找VoNR上行丢包率
    vonr_ul_loss_rate = find_column(df, ['VoNR上行丢包率(%)', 'VoNR上行丢包率'])
    if vonr_ul_loss_rate:
        value_columns.append(('VoNR上行丢包率', vonr_ul_loss_rate, 'vonr_ul_loss'))
    
    # 查找VoNR下行丢包率
    vonr_dl_loss_rate = find_column(df, ['VoNR下行丢包率(%)', 'VoNR下行丢包率'])
    if vonr_dl_loss_rate:
        value_columns.append(('VoNR下行丢包率', vonr_dl_loss_rate, 'vonr_dl_loss'))
    
    # 查找VONR Flow掉线率
    vonr_flow_drop_rate = find_column(df, ['VONR Flow掉线率(%)', 'VONR Flow掉线率'])
    if vonr_flow_drop_rate:
        value_columns.append(('VONR Flow掉线率', vonr_flow_drop_rate, 'vonr_flow_drop'))
    
    # 查找小区上行和下行UE吞吐量指标
    ul_throughput = find_column(df, ['小区上行UE Throughput(kbps)', '上行吞吐量'])
    if ul_throughput:
        value_columns.append(('小区上行UE Throughput(kbps)', ul_throughput, 'throughput'))
    
    dl_throughput = find_column(df, ['小区下行UE Throughput(kbps)', '下行吞吐量'])
    if dl_throughput:
        value_columns.append(('小区下行UE Throughput(kbps)', dl_throughput, 'throughput'))
    
    # 查找干扰电平指标
    ul_interference = find_column(df, ['小区上行平均干扰电平(dBm)', '上行干扰电平'])
    if ul_interference:
        value_columns.append(('小区上行平均干扰电平(dBm)', ul_interference, 'interference'))
    
    pusch_interference = find_column(df, ['PUSCH信道平均干扰电平(dBm)', 'PUSCH干扰电平'])
    if pusch_interference:
        value_columns.append(('PUSCH信道平均干扰电平(dBm)', pusch_interference, 'interference'))
    
    if not value_columns:
        print("错误: 找不到任何指标列")
        return None, None, None
    
    return date_column, cgi_column, value_columns

def analyze_cgi_group(group: pd.DataFrame, indicator_name: str, value_column: str, threshold_type: str, thresholds: Dict) -> List[Dict[str, Union[str, float]]]:
    """分析单个CGI分组，查找符合条件的恶化日期"""
    results = []
    sorted_group = group.sort_values('日期')
    
    # 记录指标是否已经出现过恶化
    deteriorated = False
    
    for i in range(1, len(sorted_group)):
        current_row = sorted_group.iloc[i]
        current_date = current_row['日期']
        current_value = current_row[value_column]
        
        # 跳过空值
        if pd.isna(current_value):
            continue
        
        # 如果是干扰电平或吞吐量指标且已经出现过恶化，则跳过后续判断
        if threshold_type in ['interference', 'throughput'] and deteriorated:
            continue
        
        # 获取当前日期之前和之后的所有数据（排除空值）
        previous_days = sorted_group.iloc[:i]
        previous_days = previous_days[~pd.isna(previous_days[value_column])]
        
        next_days = sorted_group.iloc[i:]
        next_days = next_days[~pd.isna(next_days[value_column])]
        
        # 如果之前或之后没有有效数据，跳过当前日期
        if previous_days.empty or next_days.empty:
            continue
        
        # 计算之前和之后的平均值
        prev_mean = previous_days[value_column].mean()
        next_mean = next_days[value_column].mean()
        
        # 根据指标类型应用不同的判断逻辑
        is_deteriorated = False
        
        if threshold_type == 'connect':
            # 无线接通率
            if current_value >= thresholds['connect_deterioration']:
                continue
            if next_mean >= thresholds['connect_deterioration']:
                continue
            if prev_mean <= thresholds['connect_normal']:
                continue
            is_deteriorated = True
        elif threshold_type == 'handover_out':
            # 系统内切换出成功率
            if current_value >= thresholds['handover_out_deterioration']:
                continue
            if next_mean >= thresholds['handover_out_deterioration']:
                continue
            if prev_mean <= thresholds['handover_out_normal']:
                continue
            is_deteriorated = True
        elif threshold_type == 'handover_in':
            # 系统内切换入成功率
            if current_value >= thresholds['handover_in_deterioration']:
                continue
            if next_mean >= thresholds['handover_in_deterioration']:
                continue
            if prev_mean <= thresholds['handover_in_normal']:
                continue
            is_deteriorated = True
        elif threshold_type == 'drop':
            # 无线掉线率
            if current_value <= thresholds['drop_deterioration']:
                continue
            if next_mean <= thresholds['drop_deterioration']:
                continue
            if prev_mean >= thresholds['drop_normal']:
                continue
            is_deteriorated = True
        elif threshold_type == 'vonr_ul_loss':
            # VoNR上行丢包率
            if current_value <= thresholds['vonr_ul_loss_deterioration']:
                continue
            if next_mean <= thresholds['vonr_ul_loss_deterioration']:
                continue
            if prev_mean >= thresholds['vonr_ul_loss_normal']:
                continue
            is_deteriorated = True
        elif threshold_type == 'vonr_dl_loss':
            # VoNR下行丢包率
            if current_value <= thresholds['vonr_dl_loss_deterioration']:
                continue
            if next_mean <= thresholds['vonr_dl_loss_deterioration']:
                continue
            if prev_mean >= thresholds['vonr_dl_loss_normal']:
                continue
            is_deteriorated = True
        elif threshold_type == 'vonr_flow_drop':
            # VONR Flow掉线率
            if current_value <= thresholds['vonr_flow_drop_deterioration']:
                continue
            if next_mean <= thresholds['vonr_flow_drop_deterioration']:
                continue
            if prev_mean >= thresholds['vonr_flow_drop_normal']:
                continue
            is_deteriorated = True
        elif threshold_type == 'throughput':
            # 吞吐量指标
            if next_mean >= prev_mean * thresholds['throughput_threshold']:
                continue
            is_deteriorated = True
        elif threshold_type == 'interference':
            # 干扰电平指标
            if current_value <= thresholds['interference_deterioration']:
                continue
            if next_mean <= thresholds['interference_deterioration']:
                continue
            if prev_mean >= thresholds['interference_normal']:
                continue
            is_deteriorated = True
        
        # 如果满足恶化条件，记录结果
        if is_deteriorated:
            results.append({
                'CGI': current_row['CGI'],
                '恶化日期': current_date.strftime('%m-%d'),
                '恶化指标': indicator_name,
                '恶化当天值': f"{current_value:.2f}",
                '之前平均值': f"{prev_mean:.2f}",
                '之后平均值': f"{next_mean:.2f}"
            })
            
            # 如果是干扰电平或吞吐量指标，设置已恶化标志
            if threshold_type in ['interference', 'throughput']:
                deteriorated = True
    
    return results

def analyze_data(df: pd.DataFrame, thresholds: Dict) -> pd.DataFrame:
    """分析数据，查找符合条件的恶化日期"""
    if df is None or df.empty:
        print("数据为空，无法分析")
        return pd.DataFrame(columns=['CGI', '恶化日期', '恶化指标'])
    
    # 验证并获取所需列
    date_column, cgi_column, value_columns = validate_data_columns(df)
    if not all([date_column, cgi_column, value_columns]):
        return pd.DataFrame(columns=['CGI', '恶化日期', '恶化指标'])
    
    # 转换日期列
    print("转换日期列...")
    df['日期'] = pd.to_datetime(df[date_column], errors='coerce')
    df['CGI'] = df[cgi_column]  # 创建统一的CGI列
    
    # 按CGI分组处理
    results = []
    for cgi, group in df.groupby('CGI'):
        print(f"分析CGI: {cgi}")
        cgi_has_result = False
        
        for indicator_name, value_column, threshold_type in value_columns:
            print(f"  分析指标: {indicator_name}")
            cgi_results = analyze_cgi_group(group, indicator_name, value_column, threshold_type, thresholds)
            results.extend(cgi_results)
            
            if cgi_results and not cgi_has_result:
                cgi_has_result = True
        
        if not cgi_has_result:
            print(f"  CGI: {cgi} 没有找到符合条件的日期")
    
    result_df = pd.DataFrame(results)
    print(f"分析完成，共找到 {len(result_df)} 条符合条件的记录")
    return result_df

def save_results(results: pd.DataFrame, output_folder: str) -> None:
    """保存结果到Excel文件，为所有非空单元格添加框线并使文字居中"""
    if results is None or results.empty:
        print("没有符合条件的数据需要保存。")
        return
    
    try:
        print(f"开始保存结果到: {output_folder}")
        
        # 确保输出目录存在
        os.makedirs(os.path.dirname(output_folder) or '.', exist_ok=True)
        
        # 使用openpyxl引擎保存DataFrame到Excel
        with pd.ExcelWriter(output_folder, engine='openpyxl') as writer:
            results.to_excel(writer, sheet_name='Sheet1', index=False)
            
            # 获取工作簿和工作表对象
            workbook = writer.book
            worksheet = writer.sheets['Sheet1']
            
            # 创建边框样式
            thin_border = Border(
                left=Side(style='thin'), 
                right=Side(style='thin'), 
                top=Side(style='thin'), 
                bottom=Side(style='thin')
            )
            
            # 创建居中对齐样式
            center_alignment = Alignment(
                horizontal='center',
                vertical='center'
            )
            
            # 获取数据范围
            max_row = worksheet.max_row
            max_col = worksheet.max_column
            
            # 为表头添加样式
            for col_idx in range(1, max_col + 1):
                cell = worksheet.cell(row=1, column=col_idx)
                cell.border = thin_border
                cell.alignment = center_alignment
            
            # 为所有非空单元格添加边框和居中对齐
            for row_idx in range(2, max_row + 1):
                for col_idx in range(1, max_col + 1):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    if cell.value is not None:
                        cell.border = thin_border
                        cell.alignment = center_alignment
            
            # 调整列宽以适应内容
            for col_idx in range(1, max_col + 1):
                column_letter = get_column_letter(col_idx)
                max_length = 0
                column = column_letter
                for row_idx in range(1, max_row + 1):
                    cell_value = str(worksheet[f'{column}{row_idx}'].value)
                    if len(cell_value) > max_length:
                        max_length = len(cell_value)
                adjusted_width = (max_length + 2)
                worksheet.column_dimensions[column_letter].width = min(adjusted_width, 50)  # 限制最大宽度
            
            # 显式保存工作簿
            workbook.save(output_folder)
            
        print(f"结果已成功保存到: {output_folder}")
    except Exception as e:
        print(f"保存结果时出错: {e}")
        # 尝试使用更简单的方式保存
        try:
            print("尝试使用简化方式保存结果...")
            results.to_excel(output_folder, index=False)
            print(f"结果已通过简化方式保存到: {output_folder}")
        except Exception as e2:
            print(f"简化方式保存也失败: {e2}")

def create_log_file():
    """创建日志文件，用于记录打包后exe的运行情况"""
    app_path = get_app_path()
    log_file = os.path.join(app_path, "运行日志.txt")
    
    # 创建或清空日志文件
    with open(log_file, 'w', encoding='utf-8') as f:
        f.write(f"程序启动时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"应用程序路径: {app_path}\n")
        f.write(f"Python版本: {sys.version}\n")
        f.write("="*50 + "\n\n")
    
    return log_file

def log_message(log_file, message):
    """记录消息到日志文件"""
    try:
        with open(log_file, 'a', encoding='utf-8') as f:
            timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            f.write(f"[{timestamp}] {message}\n")
    except:
        # 如果日志写入失败，忽略错误
        pass

def main():
    """主函数，协调数据处理流程"""
    # 创建日志文件
    log_file = create_log_file()
    log_message(log_file, "程序开始运行")
    
    try:
        # 获取应用程序路径
        app_path = get_app_path()
        log_message(log_file, f"应用程序路径: {app_path}")
        
        # 获取用户设置的门限值
        log_message(log_file, "获取用户设置的门限值")
        thresholds = get_thresholds()
        
        # 如果用户取消了设置，退出程序
        if thresholds is None:
            log_message(log_file, "用户取消了设置，程序退出")
            print("用户取消了设置，程序退出")
            return
        
        # 显示当前使用的门限值
        log_message(log_file, "\n当前使用的门限值:")
        log_message(log_file, f"无线接通率: 恶化门限={thresholds['connect_deterioration']*100}%，正常门限={thresholds['connect_normal']*100}%")
        log_message(log_file, f"系统内切换出成功率: 恶化门限={thresholds['handover_out_deterioration']*100}%，正常门限={thresholds['handover_out_normal']*100}%")
        log_message(log_file, f"系统内切换入成功率: 恶化门限={thresholds['handover_in_deterioration']*100}%，正常门限={thresholds['handover_in_normal']*100}%")
        log_message(log_file, f"无线掉线率: 恶化门限={thresholds['drop_deterioration']*100}%，正常门限={thresholds['drop_normal']*100}%")
        log_message(log_file, f"VoNR上行丢包率: 恶化门限={thresholds['vonr_ul_loss_deterioration']*100}%，正常门限={thresholds['vonr_ul_loss_normal']*100}%")
        log_message(log_file, f"VoNR下行丢包率: 恶化门限={thresholds['vonr_dl_loss_deterioration']*100}%，正常门限={thresholds['vonr_dl_loss_normal']*100}%")
        log_message(log_file, f"VONR Flow掉线率: 恶化门限={thresholds['vonr_flow_drop_deterioration']*100}%，正常门限={thresholds['vonr_flow_drop_normal']*100}%")
        log_message(log_file, f"吞吐量类指标: 恶化门限={thresholds['throughput_threshold']*100}%")
        log_message(log_file, f"干扰电平类指标: 恶化门限={thresholds['interference_deterioration']}dBm，正常门限={thresholds['interference_normal']}dBm")
        
        # 获取输入文件路径
        input_file = get_file_path(os.path.join(app_path, "kpiin.xlsx"))
        log_message(log_file, f"输入文件路径: {input_file}")
        
        if not input_file:
            log_message(log_file, "无法继续，找不到输入文件")
            print("无法继续，找不到输入文件")
            return
        
        # 输出文件路径
        output_file = os.path.join(app_path, "result.xlsx")
        log_message(log_file, f"输出文件路径: {output_file}")
        
        # 读取数据
        log_message(log_file, f"尝试读取输入文件: {input_file}")
        df = read_excel_file(input_file)
        
        if df is None:
            log_message(log_file, "读取数据失败，程序终止")
            print("读取数据失败，程序终止")
            return
        
        log_message(log_file, f"成功读取数据，行数: {len(df)}")
        
        # 分析数据
        log_message(log_file, "开始分析数据")
        results = analyze_data(df, thresholds)
        
        # 保存结果
        log_message(log_file, f"开始保存结果到: {output_file}")
        save_results(results, output_file)
        
        # 显示结果摘要
        if not results.empty:
            log_message(log_file, f"找到 {len(results)} 个符合条件的记录，结果已保存到 {output_file}")
            print(f"找到 {len(results)} 个符合条件的记录，结果已保存到 {output_file}")
        else:
            log_message(log_file, "没有找到符合条件的记录。")
            print("没有找到符合条件的记录。")
        
        log_message(log_file, "程序执行完成")
        
    except Exception as e:
        error_msg = f"程序执行过程中发生错误: {str(e)}"
        log_message(log_file, error_msg)
        print(error_msg)

if __name__ == "__main__":
    main()