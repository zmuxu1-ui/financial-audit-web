import os
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# 设置 Matplotlib 中文显示
plt.rcParams['font.sans-serif'] = ['SimHei', 'Arial Unicode MS', 'Microsoft YaHei', 'sans-serif']
plt.rcParams['axes.unicode_minus'] = False
sns.set_theme(style="whitegrid", font='SimHei')


class FinancialAuditApp:
    def __init__(self, root):
        self.root = root
        self.root.title("年报财务数据审计与风控分析系统 v2.1")
        self.root.geometry("1150x780")

        self.file_paths = []
        self.results = {}
        self.current_fig = None  # 记录当前的 Figure 对象以便及时关闭释放内存

        self._build_ui()

    def _build_ui(self):
        # 顶部操作区
        top_frame = ttk.LabelFrame(self.root, text="数据源导入与操作", padding=10)
        top_frame.pack(fill="x", padx=10, pady=5)

        btn_select_files = ttk.Button(top_frame, text="选择年报Excel文件(多选)", command=self.select_files)
        btn_select_files.pack(side="left", padx=5)

        btn_select_dir = ttk.Button(top_frame, text="选择年报文件夹", command=self.select_directory)
        btn_select_dir.pack(side="left", padx=5)

        btn_run = ttk.Button(top_frame, text="开始审计分析", command=self.run_audit)
        btn_run.pack(side="left", padx=20)

        btn_export = ttk.Button(top_frame, text="导出审计比较表及趋势图", command=self.export_excel)
        btn_export.pack(side="right", padx=5)

        # 文件列表展示区
        list_frame = ttk.LabelFrame(self.root, text="已加载文件列表", padding=5)
        list_frame.pack(fill="x", padx=10, pady=5)

        self.file_listbox = tk.Listbox(list_frame, height=4)
        self.file_listbox.pack(fill="x", expand=True)

        # 图表展示区
        self.chart_frame = ttk.LabelFrame(self.root, text="核心指标风控趋势看板", padding=10)
        self.chart_frame.pack(fill="both", expand=True, padx=10, pady=5)

    def select_files(self):
        files = filedialog.askopenfilenames(
            title="选择年报 Excel 文件",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if files:
            self.file_paths = list(files)
            self.update_file_listbox()

    def select_directory(self):
        directory = filedialog.askdirectory(title="选择包含年报的文件夹")
        if directory:
            self.file_paths = []
            for root, _, files in os.walk(directory):
                for f in files:
                    if f.endswith('.xlsx') or f.endswith('.xls'):
                        if not f.startswith('~$'):  # 忽略Excel临时文件
                            self.file_paths.append(os.path.join(root, f))
            self.update_file_listbox()

    def update_file_listbox(self):
        self.file_listbox.delete(0, tk.END)
        for path in self.file_paths:
            self.file_listbox.insert(tk.END, path)

    @staticmethod
    def get_financial_value(df, keyword, exact_match=False):
        """
        全表扫描智能检索函数：自动适配表格左右结构并抓取对应的金额及所在单元格坐标
        返回: (数值, 单元格坐标出处)
        """
        if df is None or df.empty:
            return 0.0, "未找到"

        for r_idx in range(df.shape[0]):
            for c_idx in range(df.shape[1]):
                cell_val = str(df.iloc[r_idx, c_idx])
                cell_str = cell_val.replace(' ', '').replace('△', '').replace('☆', '').replace('*', '').replace('▲',
                                                                                                                '').strip()

                is_matched = (cell_str == keyword) if exact_match else (keyword in cell_str)

                if is_matched:
                    # 智能识别结构：左半边(c_idx < 4)数值通常在第3列(索引2)；右半边在第7列(索引6)
                    target_col = 2 if c_idx < 4 else 6
                    if target_col < df.shape[1]:
                        val = pd.to_numeric(df.iloc[r_idx, target_col], errors='coerce')
                        if pd.notna(val):
                            loc_str = f"第{r_idx + 1}行,第{target_col + 1}列({get_column_letter(target_col + 1)}{r_idx + 1})"
                            return float(val), loc_str

                    # 备用方案：单元格右侧顺序搜寻
                    for offset in range(1, 5):
                        if c_idx + offset < df.shape[1]:
                            val = pd.to_numeric(df.iloc[r_idx, c_idx + offset], errors='coerce')
                            if pd.notna(val):
                                loc_str = f"第{r_idx + 1}行,第{c_idx + offset + 1}列({get_column_letter(c_idx + offset + 1)}{r_idx + 1})"
                                return float(val), loc_str
        return 0.0, "未找到"

    def process_file(self, filepath):
        xls = pd.ExcelFile(filepath)
        sheet_names = xls.sheet_names

        # 智能Sheet识别
        bs_sheet = next((s for s in sheet_names if '资产负债' in s or 'Z01' in s), sheet_names[0])
        is_sheet = next((s for s in sheet_names if '利润' in s or 'Z02' in s),
                        sheet_names[1 if len(sheet_names) > 1 else 0])
        cf_sheet = next((s for s in sheet_names if '现金流量' in s or 'Z03' in s),
                        sheet_names[2 if len(sheet_names) > 2 else 0])

        df_bs = pd.read_excel(xls, sheet_name=bs_sheet)
        df_is = pd.read_excel(xls, sheet_name=is_sheet)
        df_cf = pd.read_excel(xls, sheet_name=cf_sheet)

        # 1. 抓取一级原始数据与坐标
        total_assets, loc_ta = self.get_financial_value(df_bs, '资产总计', exact_match=True)
        curr_assets, loc_ca = self.get_financial_value(df_bs, '流动资产合计', exact_match=True)
        inventory, loc_inv = self.get_financial_value(df_bs, '存货', exact_match=True)

        total_liab, loc_tl = self.get_financial_value(df_bs, '负债合计', exact_match=True)
        curr_liab, loc_cl = self.get_financial_value(df_bs, '流动负债合计', exact_match=True)
        total_equity, loc_eq = self.get_financial_value(df_bs, '所有者权益（或股东权益）合计', exact_match=True)
        if total_equity == 0.0:
            total_equity, loc_eq = self.get_financial_value(df_bs, '所有者权益合计', exact_match=False)

        rev, loc_rev = self.get_financial_value(df_is, '营业收入', exact_match=False)
        cost, loc_cost = self.get_financial_value(df_is, '营业成本', exact_match=False)

        np_val, loc_np = self.get_financial_value(df_is, '归属于母公司所有者的净利润', exact_match=False)
        if np_val == 0.0:
            np_val, loc_np = self.get_financial_value(df_is, '五、净利润', exact_match=False)
            if np_val == 0.0:
                np_val, loc_np = self.get_financial_value(df_is, '净利润', exact_match=False)

        ocf, loc_ocf = self.get_financial_value(df_cf, '经营活动产生的现金流量净额', exact_match=False)

        # 出处字符串格式化
        src_ta = f"[{bs_sheet}] {loc_ta}"
        src_ca = f"[{bs_sheet}] {loc_ca}"
        src_inv = f"[{bs_sheet}] {loc_inv}"
        src_tl = f"[{bs_sheet}] {loc_tl}"
        src_cl = f"[{bs_sheet}] {loc_cl}"
        src_eq = f"[{bs_sheet}] {loc_eq}"
        src_rev = f"[{is_sheet}] {loc_rev}"
        src_cost = f"[{is_sheet}] {loc_cost}"
        src_np = f"[{is_sheet}] {loc_np}"
        src_ocf = f"[{cf_sheet}] {loc_ocf}"

        # 2. 二级指标计算、显式公式与出处映射
        gpm = (rev - cost) / rev if rev != 0 else 0.0
        gpm_calc = f"({rev:,.2f} - {cost:,.2f}) / {rev:,.2f}"
        gpm_src = f"营业收入{src_rev}, 营业成本{src_cost}"

        npm = np_val / rev if rev != 0 else 0.0
        npm_calc = f"{np_val:,.2f} / {rev:,.2f}"
        npm_src = f"净利润{src_np}, 营业收入{src_rev}"

        roe = np_val / total_equity if total_equity != 0 else 0.0
        roe_calc = f"{np_val:,.2f} / {total_equity:,.2f}"
        roe_src = f"净利润{src_np}, 所有者权益{src_eq}"

        roa = np_val / total_assets if total_assets != 0 else 0.0
        roa_calc = f"{np_val:,.2f} / {total_assets:,.2f}"
        roa_src = f"净利润{src_np}, 资产总计{src_ta}"

        al_ratio = total_liab / total_assets if total_assets != 0 else 0.0
        al_calc = f"{total_liab:,.2f} / {total_assets:,.2f}"
        al_src = f"负债合计{src_tl}, 资产总计{src_ta}"

        current_ratio = curr_assets / curr_liab if curr_liab != 0 else 0.0
        cr_calc = f"{curr_assets:,.2f} / {curr_liab:,.2f}"
        cr_src = f"流动资产{src_ca}, 流动负债{src_cl}"

        quick_ratio = (curr_assets - inventory) / curr_liab if curr_liab != 0 else 0.0
        qr_calc = f"({curr_assets:,.2f} - {inventory:,.2f}) / {curr_liab:,.2f}"
        qr_src = f"流动资产{src_ca}, 存货{src_inv}, 流动负债{src_cl}"

        ocf_to_np = ocf / np_val if np_val != 0 else 0.0
        ocf_calc = f"{ocf:,.2f} / {np_val:,.2f}"
        ocf_src = f"经营现金净额{src_ocf}, 净利润{src_np}"

        return {
            "总资产": (total_assets, f"直接取值: {total_assets:,.2f}", src_ta),
            "净利润": (np_val, f"直接取值: {np_val:,.2f}", src_np),
            "毛利率": (gpm, gpm_calc, gpm_src),
            "净利率": (npm, npm_calc, npm_src),
            "净资产收益率(ROE)": (roe, roe_calc, roe_src),
            "总资产收益率(ROA)": (roa, roa_calc, roa_src),
            "资产负债率": (al_ratio, al_calc, al_src),
            "流动比率": (current_ratio, cr_calc, cr_src),
            "速动比率": (quick_ratio, qr_calc, qr_src),
            "净利润现金含量": (ocf_to_np, ocf_calc, ocf_src)
        }

    def run_audit(self):
        if not self.file_paths:
            messagebox.showwarning("提示", "请先选择需要分析的Excel年报文件！")
            return

        self.results = {}
        for path in self.file_paths:
            fname = os.path.basename(path)
            match = re.search(r'(\d{4})', fname)
            year_key = f"{match.group(1)}年" if match else fname

            try:
                self.results[year_key] = self.process_file(path)
            except Exception as e:
                messagebox.showerror("错误", f"解析文件 {fname} 失败: {str(e)}")

        if self.results:
            self.plot_dashboard()
            messagebox.showinfo("成功", "所有年报解析完成！已生成可视化风控图表。")

    def generate_chart_figure(self, dpi=90):
        """生成趋势图，界面渲染默认 dpi=90，保持合适字号"""
        df_plot_data = {}
        for y, m_dict in self.results.items():
            year_num = int(re.sub(r'\D', '', y)) if re.sub(r'\D', '', y) else y
            df_plot_data[year_num] = {m: m_dict[m][0] for m in m_dict}

        df_plot = pd.DataFrame(df_plot_data).T.sort_index()

        # 调整画布长宽比与字号，适应嵌入式窗口
        fig, axes = plt.subplots(2, 3, figsize=(11, 5.5), dpi=dpi)
        axes = axes.flatten()

        # 1. 资产与净利润
        ax1 = axes[0]
        ax1.plot(df_plot.index, df_plot['总资产'], marker='o', color='#1f77b4', label='总资产')
        ax1.set_title('总资产与净利润趋势', fontsize=9, fontweight='bold')
        ax1.tick_params(labelsize=8)
        ax1.xaxis.set_major_locator(plt.MaxNLocator(integer=True))

        ax2 = ax1.twinx()
        ax2.plot(df_plot.index, df_plot['净利润'], marker='s', color='#ff7f0e', linestyle='--', label='净利润')
        ax2.tick_params(labelsize=8)

        # 2. 毛利率与净利率
        axes[1].plot(df_plot.index, df_plot['毛利率'] * 100, marker='o', label='毛利率(%)')
        axes[1].plot(df_plot.index, df_plot['净利率'] * 100, marker='s', label='净利率(%)')
        axes[1].set_title('盈利能力变动趋势', fontsize=9, fontweight='bold')
        axes[1].tick_params(labelsize=8)
        axes[1].xaxis.set_major_locator(plt.MaxNLocator(integer=True))
        axes[1].legend(fontsize=7)

        # 3. 资产负债率
        axes[2].plot(df_plot.index, df_plot['资产负债率'] * 100, marker='o', color='purple', label='负债率(%)')
        axes[2].axhline(y=60, color='red', linestyle=':', label='警戒线(60%)')
        axes[2].set_title('资产负债率控制', fontsize=9, fontweight='bold')
        axes[2].tick_params(labelsize=8)
        axes[2].xaxis.set_major_locator(plt.MaxNLocator(integer=True))
        axes[2].legend(fontsize=7)

        # 4. 流动与速动比率
        axes[3].plot(df_plot.index, df_plot['流动比率'], marker='o', color='green', label='流动比率')
        axes[3].plot(df_plot.index, df_plot['速动比率'], marker='s', color='teal', label='速动比率')
        axes[3].axhline(y=1.0, color='red', linestyle=':', label='安全线(1.0)')
        axes[3].set_title('短期偿债能力变动', fontsize=9, fontweight='bold')
        axes[3].tick_params(labelsize=8)
        axes[3].xaxis.set_major_locator(plt.MaxNLocator(integer=True))
        axes[3].legend(fontsize=7)

        # 5. ROE 与 ROA
        axes[4].plot(df_plot.index, df_plot['净资产收益率(ROE)'] * 100, marker='o', color='brown', label='ROE(%)')
        axes[4].plot(df_plot.index, df_plot['总资产收益率(ROA)'] * 100, marker='s', color='olive', label='ROA(%)')
        axes[4].set_title('回报率效率趋势', fontsize=9, fontweight='bold')
        axes[4].tick_params(labelsize=8)
        axes[4].xaxis.set_major_locator(plt.MaxNLocator(integer=True))
        axes[4].legend(fontsize=7)

        # 6. 净利润现金含量
        axes[5].plot(df_plot.index, df_plot['净利润现金含量'], marker='o', color='blue', label='现金含量')
        axes[5].axhline(y=1.0, color='red', linestyle=':', label='红线(1.0)')
        axes[5].set_title('净利润现金保障倍数', fontsize=9, fontweight='bold')
        axes[5].tick_params(labelsize=8)
        axes[5].xaxis.set_major_locator(plt.MaxNLocator(integer=True))
        axes[5].legend(fontsize=7)

        plt.tight_layout()
        return fig

    def plot_dashboard(self):
        # 1. 彻底清空界面上的旧组件，防止重影
        for widget in self.chart_frame.winfo_children():
            widget.destroy()

        # 2. 如果之前存在未关闭的Figure，手动关闭释放内存
        if self.current_fig:
            plt.close(self.current_fig)

        # 3. 重新绘制新图
        self.current_fig = self.generate_chart_figure(dpi=90)
        canvas = FigureCanvasTkAgg(self.current_fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    def export_excel(self):
        if not self.results:
            messagebox.showwarning("提示", "没有可导出的数据，请先执行审计分析！")
            return

        save_path = filedialog.asksaveasfilename(
            title="保存审计复核比较表",
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not save_path:
            return

        # --- 1. 导出 Excel 表格 ---
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "审计指标复核比较表"

        font_header = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
        font_metric = Font(name="Microsoft YaHei", size=10, bold=True, color="1F4E79")
        font_data = Font(name="Microsoft YaHei", size=9)

        fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        fill_zebra = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
        fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

        thin_border = Border(
            left=Side(style='thin', color='E0E0E0'),
            right=Side(style='thin', color='E0E0E0'),
            top=Side(style='thin', color='E0E0E0'),
            bottom=Side(style='thin', color='E0E0E0')
        )

        headers = ["财务指标项目"]
        years = sorted(list(self.results.keys()))

        for y in years:
            headers.extend([f"{y}-指标值", f"{y}-计算过程/公式", f"{y}-一级数据出处"])

        ws.append(headers)

        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        metrics = ["总资产", "净利润", "毛利率", "净利率", "净资产收益率(ROE)", "总资产收益率(ROA)", "资产负债率",
                   "流动比率", "速动比率", "净利润现金含量"]

        for row_idx, metric in enumerate(metrics, start=2):
            row_data = [metric]
            for y in years:
                val, calc, src = self.results[y].get(metric, (0.0, "N/A", "N/A"))
                if metric in ["总资产", "净利润"]:
                    val_str = f"¥{val:,.2f}"
                elif metric in ["毛利率", "净利率", "净资产收益率(ROE)", "总资产收益率(ROA)", "资产负债率"]:
                    val_str = f"{val:.2%}"
                else:
                    val_str = f"{val:.2f}"
                row_data.extend([val_str, calc, src])

            ws.append(row_data)
            row_fill = fill_zebra if row_idx % 2 == 0 else fill_white
            for col_idx in range(1, len(row_data) + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.fill = row_fill
                c.border = thin_border
                c.font = font_metric if col_idx == 1 else font_data
                if col_idx == 1:
                    c.alignment = Alignment(horizontal="left", vertical="center")
                elif (col_idx - 1) % 3 == 1:
                    c.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    c.alignment = Alignment(horizontal="left", vertical="center")

        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or '')
                max_len = max(max_len, len(val_str))
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 50)

        ws.freeze_panes = "B2"
        wb.save(save_path)

        # --- 2. 导出高清晰度(DPI=300)风控趋势图片到同一文件夹 ---
        output_dir = os.path.dirname(save_path)
        if not output_dir:
            output_dir = os.getcwd()

        chart_path = os.path.join(output_dir, "年报核心财务指标趋势分析图.png")
        export_fig = self.generate_chart_figure(dpi=300)
        export_fig.savefig(chart_path, dpi=300, bbox_inches='tight')
        plt.close(export_fig)

        # --- 3. 完成提示 ---
        messagebox.showinfo(
            "导出成功",
            f"审计复核表与风控趋势图已成功导出至同一文件夹！\n\n"
            f"📊 Excel表格: {os.path.basename(save_path)}\n"
            f"📈 高清趋势图片: 年报核心财务指标趋势分析图.png\n\n"
            f"📁 保存路径: {output_dir}"
        )


if __name__ == "__main__":
    root = tk.Tk()
    app = FinancialAuditApp(root)
    root.mainloop()
