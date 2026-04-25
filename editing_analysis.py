import sys
import os
import subprocess
import pandas as pd
from PySide6.QtWidgets import QApplication, QMainWindow, QFileDialog, QMessageBox
from PySide6.QtUiTools import QUiLoader
from PySide6.QtCore import QFile


def resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath("."), relative_path)


class MutationRateApp(QMainWindow):
    def __init__(self):
        super().__init__()
        # 1. 动态加载 UI
        loader = QUiLoader()
        ui_file = QFile(resource_path("editing_tool.ui"))
        if not ui_file.open(QFile.ReadOnly):
            QMessageBox.critical(self, "错误", f"无法打开UI文件: {ui_file.errorString()}")
            return

        self.ui = loader.load(ui_file)
        ui_file.close()

        # 2. 设置中心部件
        self.setCentralWidget(self.ui)

        # 强制读取 UI 设计时的原始宽高并应用
        ui_geometry = self.ui.geometry()
        self.resize(ui_geometry.width(), ui_geometry.height())

        # 3. 设置界面标题
        self.setWindowTitle("突变率提取工具 - 终极适配版")

        # 4. 连接信号槽
        self.ui.btn_input_dir.clicked.connect(self.select_input)
        self.ui.btn_output_path.clicked.connect(self.select_output)
        self.ui.btn_run.clicked.connect(self.process_logic)

        self.input_dir = ""
        self.output_dir = ""
        self.current_process = None

    def closeEvent(self, event):
        """窗口关闭时彻底杀死残留的 samtools 进程"""
        if self.current_process and self.current_process.poll() is None:
            try:
                self.current_process.terminate()
                self.current_process.kill()
            except:
                pass
        event.accept()

    def log(self, message):
        self.ui.text_log.append(message)
        QApplication.processEvents()

    def select_input(self):
        path = QFileDialog.getExistingDirectory(self, "选择数据文件夹")
        if path:
            self.input_dir = path
            self.ui.label_input_dir.setText(path)

    def select_output(self):
        path = QFileDialog.getExistingDirectory(self, "选择输出文件夹")
        if path:
            self.output_dir = path
            self.ui.label_output_path.setText(path)

    def get_ref_info(self, ref_path):
        """读取参考序列，返回(序列字符串, 所有碱基的位置索引字典)"""
        sequence = ""
        with open(ref_path, 'r') as f:
            for line in f:
                if not line.startswith('>'):
                    sequence += line.strip().upper()

        indices = {b: [] for b in "ATCG"}
        for idx, base in enumerate(sequence):
            if base in indices:
                indices[base].append(idx)
        return sequence, indices

    def process_logic(self):
        threshold = self.ui.spin_threshold.value() / 100.0
        file_name = self.ui.edit_filename.text().strip() or "Mutation_Report.xlsx"

        if not self.input_dir or not self.output_dir:
            QMessageBox.warning(self, "提示", "请选择路径！")
            return

        bam_files = [f for f in os.listdir(self.input_dir) if f.endswith('.sorted.bam')]
        if not bam_files:
            QMessageBox.warning(self, "错误", "未发现 .sorted.bam")
            return

        self.ui.progress_bar.setMaximum(len(bam_files))
        self.ui.text_log.clear()

        groups = {}

        try:
            for i, bam_name in enumerate(bam_files):
                prefix = bam_name.replace('.sorted.bam', '')
                self.log(f"⏳ 正在处理 ({i + 1}/{len(bam_files)}): {prefix}...")

                bam_path = os.path.join(self.input_dir, bam_name)
                ref_path = os.path.join(self.input_dir, f"{prefix}.for.ref.fa")

                if not os.path.exists(ref_path): continue

                seq, pos_indices = self.get_ref_info(ref_path)
                ref_len = len(seq)

                if seq not in groups:
                    groups[seq] = {
                        "ref_name": prefix,
                        "indices": pos_indices,
                        "data": {b: {} for b in "ATCG"}
                    }

                # 调用提取逻辑
                stats = self.get_rates_via_samtools(bam_path, ref_path, threshold, ref_len)

                for b in "ATCG":
                    groups[seq]["data"][b][prefix] = stats[b]

                self.ui.progress_bar.setValue(i + 1)

            # 导出逻辑
            self.log("📊 正在导出 Excel 报表...")
            save_path = os.path.join(self.output_dir, file_name if file_name.endswith('.xlsx') else file_name + ".xlsx")

            with pd.ExcelWriter(save_path) as writer:
                for seq_content, group in groups.items():
                    g_name = group["ref_name"]
                    sheet_name = f"{g_name[:31]}"

                    df_g_all = pd.DataFrame.from_dict(group["data"]['G'], orient='index')
                    idx_a = group["indices"]['A']
                    df_ag = df_g_all.iloc[:, idx_a] if idx_a else pd.DataFrame()
                    df_ag.columns = [f"Pos_{idx + 1}" for idx in idx_a]

                    df_t_all = pd.DataFrame.from_dict(group["data"]['T'], orient='index')
                    idx_c = group["indices"]['C']
                    df_ct = df_t_all.iloc[:, idx_c] if idx_c else pd.DataFrame()
                    df_ct.columns = [f"Pos_{idx + 1}" for idx in idx_c]

                    start_row = 0
                    pd.Series(["[ A -> G Mutation Rate ]"]).to_excel(writer, sheet_name=sheet_name, startrow=start_row,
                                                                     index=False, header=False)
                    df_ag.to_excel(writer, sheet_name=sheet_name, startrow=start_row + 1)

                    start_row_ct = len(df_ag) + start_row + 5
                    pd.Series(["[ C -> T Mutation Rate ]"]).to_excel(writer, sheet_name=sheet_name,
                                                                     startrow=start_row_ct, index=False, header=False)
                    df_ct.to_excel(writer, sheet_name=sheet_name, startrow=start_row_ct + 1)

            self.log(f"🎊 分析完成！")
            QMessageBox.information(self, "成功", "报告已生成！已修正 mpileup 解析逻辑。")

        except Exception as e:
            self.log(f"⚠️ 运行时出错: {str(e)}")

    def get_rates_via_samtools(self, bam_path, ref_path, threshold, ref_len):
        res = {b: [0] * ref_len for b in "ATCG"}
        exe_path = resource_path("samtools.exe")
        cmd = [exe_path, "mpileup", "-aa", "-d", "1000000", "-Q", "0", "-f", ref_path, bam_path]

        startupinfo = None
        if os.name == 'nt':
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW

        self.current_process = subprocess.Popen(cmd, stdout=subprocess.PIPE, text=True, startupinfo=startupinfo)

        for line in self.current_process.stdout:
            parts = line.strip().split('\t')
            if len(parts) < 5: continue

            pos = int(parts[1])
            if pos > ref_len: continue

            depth = int(parts[3])
            bases_str = parts[4]

            if depth > 0:
                clean_bases = ""
                i = 0
                while i < len(bases_str):
                    char = bases_str[i]
                    if char == '^':
                        # 跳过 '^' 本身和它后面紧跟的一个质量字符
                        i += 2
                        continue
                    if char == '$':
                        i += 1
                        continue
                    if char == '+' or char == '-':
                        i += 1
                        num_str = ""
                        while i < len(bases_str) and bases_str[i].isdigit():
                            num_str += bases_str[i]
                            i += 1
                        i += int(num_str)
                        continue

                    clean_bases += char.upper()
                    i += 1

                for b in "ATCG":
                    # 只统计非匹配符号的突变碱基
                    count = clean_bases.count(b)
                    rate = count / depth
                    if rate >= threshold:
                        res[b][pos - 1] = int(round(rate * 100))

        self.current_process.wait()
        self.current_process = None
        return res


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MutationRateApp()
    window.show()
    sys.exit(app.exec())