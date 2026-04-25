import sys
import os
def resource_path(relative_path):
    """ 获取程序运行时资源的绝对路径 """
    if hasattr(sys, '_MEIPASS'):
        # PyInstaller 打包后的临时目录
        return os.path.join(sys._MEIPASS, relative_path)
    # 开发环境下的当前目录
    return os.path.join(os.path.abspath("."), relative_path)
import pandas as pd
from PySide6.QtWidgets import QApplication, QMainWindow, QFileDialog, QMessageBox
from PySide6.QtUiTools import QUiLoader
from PySide6.QtCore import QFile


class DnaLocationTool(QMainWindow):
    def __init__(self):
        super().__init__()

        # 加载 UI 文件
        loader = QUiLoader()
        # 确保你的 ui 文件名是 dna_tool.ui
        ui_path = resource_path("dna_tool.ui")
        ui_file = QFile(ui_path)

        if not ui_file.exists():
            # 这一步能帮你精准定位问题，如果还没找到，会弹窗告诉你
            print(f"找不到文件: {ui_path}")
        if not ui_file.open(QFile.ReadOnly):
            print("无法打开 UI 文件，请检查文件名和路径")
            return
        self.ui = loader.load(ui_file, self)
        ui_file.close()
        # --- 在这里添加或修改窗口标题 ---
        self.ui.setWindowTitle("碱基位置生成器-by RXM")
        # ------------------------------
        self.selected_path = ""

        # 绑定按钮
        self.ui.btn_browse.clicked.connect(self.select_directory)
        self.ui.btn_run.clicked.connect(self.process_sequence)

    def select_directory(self):
        """选择保存文件的目录"""
        dir_path = QFileDialog.getExistingDirectory(self, "选择保存目录")
        if dir_path:
            self.selected_path = dir_path
            self.ui.label_path.setText(dir_path)

    def process_sequence(self):
        # 1. 获取输入数据
        raw_seq = self.ui.text_seq.toPlainText().strip().upper()
        file_name = self.ui.edit_folder_name.text().strip()  # 这里现在用来获取文件名

        # 2. 基础检查
        if not raw_seq:
            QMessageBox.warning(self, "提示", "请输入序列！")
            return
        if not file_name:
            QMessageBox.warning(self, "提示", "请输入要生成的文件名！")
            return
        if not self.selected_path:
            QMessageBox.warning(self, "提示", "请选择保存位置！")
            return

        # 3. 碱基报错校验 (只允许 A C T G U)
        allowed = set("ACTGU")
        invalid_chars = set(raw_seq) - allowed
        if invalid_chars:
            QMessageBox.critical(self, "非法输入", f"检测到非法字符: {', '.join(invalid_chars)}")
            return

        # 4. 计算位置并构造横向数据
        # 字典的格式：{"行名": [位置列表]}
        data = {}
        for base in "ACTGU":
            positions = [i + 1 for i, char in enumerate(raw_seq) if char == base]
            data[base] = positions  # A, C, T, G, U 作为行名

        # 5. 导出 Excel
        try:
            # 确保文件名以 .xlsx 结尾
            if not file_name.lower().endswith('.xlsx'):
                file_name += ".xlsx"

            full_save_path = os.path.join(self.selected_path, file_name)

            # 使用 from_dict 并设置 orient='index' 实现横向排列
            # 这样 A, C, T, G, U 会在第一列，后面横着排位置数字
            df = pd.DataFrame.from_dict(data, orient='index')

            # 导出 Excel
            # index=True 会保留 A/C/T/G/U 标签，header=False 不显示 Excel 默认的 0,1,2 列标
            df.to_excel(full_save_path, header=False)

            QMessageBox.information(self, "成功", f"文件已生成：\n{full_save_path}")
        except Exception as e:
            QMessageBox.critical(self, "错误", f"保存失败: {str(e)}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = DnaLocationTool()
    window.ui.show()
    sys.exit(app.exec())