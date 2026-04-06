import sys
import os
import shutil
from pathlib import Path
import win32com.client
from PySide6.QtWidgets import (QApplication, QSystemTrayIcon, QMenu, 
                               QWidget, QVBoxLayout, QHBoxLayout, QLabel, 
                               QFrame, QStyle, QComboBox, QPushButton, QInputDialog, QMessageBox)
from PySide6.QtGui import QAction, QIcon, QDragEnterEvent, QDropEvent
from PySide6.QtCore import Qt, Signal
import unicodedata
import pythoncom
from win32com.shell import shell
import re

# ==========================================
# 設定: ショートカットを保存するルートフォルダ
# ==========================================
ROOT_FOLDER = os.path.expanduser(r"~\Documents\Launcher")

def sanitize_filename(filename):
    """
    Windowsでファイル名に使用できない文字を、全角文字に置換または除去する
    """
    # Windowsの禁止文字: \ / : * ? " < > |
    # これらを全角に置換するか、アンダースコアに置き換える
    invalid_chars = {
        '\\': '￥', '/': '／', ':': '：', '*': '＊', 
        '?': '？', '"': '”', '<': '＜', '>': '＞', '|': '｜'
    }
    for char, replacement in invalid_chars.items():
        filename = filename.replace(char, replacement)
    
    # 制御文字などの不可視文字も念のため除去
    filename = "".join(ch for ch in filename if unicodedata.category(ch)[0] != "C")
    return filename

class DropWindow(QWidget):
    """
    ドラッグアンドドロップでショートカットを登録するためのウィンドウ
    保存先フォルダを選択できる機能を追加
    """
    file_dropped = Signal()

    def __init__(self, root_folder):
        super().__init__()
        self.root_folder = root_folder
        self.setWindowTitle("ショートカット登録")
        self.setGeometry(100, 100, 350, 250)
        self.setAcceptDrops(True) # D&Dを許可
        
        # --- UI構築 ---
        main_layout = QVBoxLayout()
        main_layout.setContentsMargins(10, 10, 10, 10)

        # 1. 保存先選択エリア
        folder_selection_layout = QHBoxLayout()
        
        # ラベル
        folder_label = QLabel("保存先:")
        folder_selection_layout.addWidget(folder_label)

        # コンボボックス（フォルダ一覧）
        self.folder_combo = QComboBox()
        folder_selection_layout.addWidget(self.folder_combo, stretch=1)

        # 新規フォルダ作成ボタン
        self.new_folder_btn = QPushButton("＋フォルダ作成")
        self.new_folder_btn.clicked.connect(self.create_new_folder)
        folder_selection_layout.addWidget(self.new_folder_btn)

        main_layout.addLayout(folder_selection_layout)

        # 2. ドロップエリア（ラベル）
        self.default_text = "ここにファイルやフォルダを\nドラッグ＆ドロップ"
        self.label = QLabel(self.default_text)
        self.label.setAlignment(Qt.AlignCenter)
        # デザイン調整
        self.label.setStyleSheet("""
            QLabel {
                font-size: 16px; 
                color: #555; 
                border: 2px dashed #aaa; 
                border-radius: 10px;
                background-color: #f9f9f9;
            }
        """)
        main_layout.addWidget(self.label, stretch=1)

        self.setLayout(main_layout)

        # 初期化時にフォルダリストを読み込む
        self.refresh_folder_list()

    def showEvent(self, event):
        """ウィンドウが表示されるたびにフォルダリストを更新する"""
        self.refresh_folder_list()
        super().showEvent(event)

    def refresh_folder_list(self):
        """ルートフォルダ以下のフォルダを走査してコンボボックスに入れる"""
        current_selection = self.folder_combo.currentData() # 選択状態を記憶しておく

        self.folder_combo.clear()
        
        # まずルートフォルダを追加
        self.folder_combo.addItem("📂 Root (最上位)", self.root_folder)

        # サブフォルダを再帰的に取得 (os.walk)
        if os.path.exists(self.root_folder):
            for root, dirs, files in os.walk(self.root_folder):
                dirs.sort() # 名前順
                for d in dirs:
                    full_path = os.path.join(root, d)
                    # 表示用にルートからの相対パスを作る
                    rel_path = os.path.relpath(full_path, self.root_folder)
                    # 階層がわかりやすいようにインデントっぽく文字を入れるのもアリですが、今回はシンプルに
                    self.folder_combo.addItem(f"📁 {rel_path}", full_path)

        # 前回の選択状態を復元（もし存在すれば）
        index = self.folder_combo.findData(current_selection)
        if index >= 0:
            self.folder_combo.setCurrentIndex(index)
        else:
            self.folder_combo.setCurrentIndex(0)

    def create_new_folder(self):
        """新規フォルダを作成するダイアログ"""
        # 現在選択中のフォルダの下に作るか、ルート直下に作るか
        # ここでは「現在コンボボックスで選ばれているフォルダ」の中に作る仕様にします
        parent_dir = self.folder_combo.currentData()
        if not parent_dir or not os.path.exists(parent_dir):
            parent_dir = self.root_folder

        folder_name, ok = QInputDialog.getText(self, "新規フォルダ作成", f"「{os.path.basename(parent_dir)}」内に作成するフォルダ名:")
        
        if ok and folder_name:
            new_dir_path = os.path.join(parent_dir, folder_name)
            try:
                os.makedirs(new_dir_path, exist_ok=True)
                self.refresh_folder_list() # リスト更新
                # 今作ったフォルダを選択状態にする
                index = self.folder_combo.findData(new_dir_path)
                if index >= 0:
                    self.folder_combo.setCurrentIndex(index)
            except Exception as e:
                QMessageBox.warning(self, "エラー", f"フォルダ作成に失敗しました:\n{e}")

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.label.setStyleSheet("""
                QLabel {
                    font-size: 16px; 
                    color: #333; 
                    border: 2px solid #4CAF50; 
                    background-color: #e8f5e9;
                    border-radius: 10px;
                }
            """)
            self.label.setText("離して登録！")

    def dropEvent(self, event: QDropEvent):
        """ドロップされたときの処理"""
        # コンボボックスで選択されているパスを取得
        target_folder = self.folder_combo.currentData()
        
        # 万が一取得できない場合はルートにする
        if not target_folder:
            target_folder = self.root_folder

        count = 0
        for url in event.mimeData().urls():
            file_path = url.toLocalFile()
            print(f"DEBUG path: [{file_path}]")          # ← 追加
            print(f"DEBUG exists: {os.path.exists(file_path)}")  # ← 追加
            if self.create_shortcut(file_path, target_folder):
                count += 1
        
        self.label.setText(f"{count}件 登録完了！\n({os.path.basename(target_folder)})")
        self.file_dropped.emit() # メニュー更新のためにシグナルを送る
        
        # デザインを戻す（少し遅らせてもいいが、今回はLeaveEventで戻る）

    def leaveEvent(self, event):
        self.label.setText(self.default_text)
        self.label.setStyleSheet("""
            QLabel {
                font-size: 16px; 
                color: #555; 
                border: 2px dashed #aaa; 
                border-radius: 10px;
                background-color: #f9f9f9;
            }
        """)
        super().leaveEvent(event)

    def create_shortcut(self, target_path, dest_folder):
        target_path = os.path.normpath(target_path)
        
        if not os.path.exists(dest_folder):
            try:
                os.makedirs(dest_folder)
            except OSError:
                return False

        path_obj = Path(target_path)
        
        if path_obj.is_file():
            original_name = path_obj.stem
        else:
            original_name = path_obj.name

        # 1. NFKCで文字を標準化（異体字などの対応）
        safe_name = unicodedata.normalize("NFKC", original_name)
        
        # 2. 【重要】OSの禁止文字をサニタイズ
        # 正規化によって「|」になったものを「｜」に戻す等の処理
        safe_name = sanitize_filename(safe_name)
        
        shortcut_name = safe_name + ".lnk"
        shortcut_path = os.path.join(dest_folder, shortcut_name)
        
        try:
            # 前回のIShellLink方式を維持
            shortcut = pythoncom.CoCreateInstance(
                shell.CLSID_ShellLink,
                None,
                pythoncom.CLSCTX_INPROC_SERVER,
                shell.IID_IShellLink
            )
            
            shortcut.SetPath(target_path)
            shortcut.SetWorkingDirectory(str(path_obj.parent))
            
            persist_file = shortcut.QueryInterface(pythoncom.IID_IPersistFile)
            persist_file.Save(shortcut_path, 0)
            
            print(f"Created shortcut: {shortcut_path}")
            return True
            
        except Exception as e:
            # ここでエラーが出た場合、コンソールで原因を確認できるように
            print(f"Error creating shortcut for [{target_path}]: {e}")
            return False

class SystemTrayLauncher(QSystemTrayIcon):
    """
    タスクトレイに常駐するメインクラス
    """
    def __init__(self, icon, parent=None):
        super().__init__(icon, parent)
        self.root_folder = ROOT_FOLDER
        
        if not os.path.exists(self.root_folder):
            os.makedirs(self.root_folder)

        # 登録用ウィンドウの準備 (root_folderを渡す)
        self.drop_window = DropWindow(self.root_folder)
        self.drop_window.file_dropped.connect(self.reload_menu) 

        # メニューの構築
        self.menu = QMenu()
        self.build_menu()
        self.setContextMenu(self.menu)

        self.activated.connect(self.on_activated)

    def build_menu(self):
        """メニューの中身を構築する"""
        self.menu.clear()

        # 1. 登録モードへの入り口
        add_action = QAction("➕ 新規ショートカットを登録...", self.menu)
        add_action.triggered.connect(self.show_drop_window)
        self.menu.addAction(add_action)
        
        self.menu.addSeparator()

        # 2. フォルダの中身を再帰的に読み込んでメニュー化
        self.load_directory_to_menu(self.root_folder, self.menu)

        self.menu.addSeparator()
        
        # 3. アプリ終了
        quit_action = QAction("終了", self.menu)
        quit_action.triggered.connect(QApplication.instance().quit)
        self.menu.addAction(quit_action)

    def load_directory_to_menu(self, folder_path, parent_menu):
        try:
            items = os.listdir(folder_path)
            folders = [i for i in items if os.path.isdir(os.path.join(folder_path, i))]
            files = [i for i in items if not os.path.isdir(os.path.join(folder_path, i))]
            
            folders.sort()
            files.sort()

            # サブフォルダ
            for folder_name in folders:
                full_path = os.path.join(folder_path, folder_name)
                # フォルダアイコンなどをつけても良い
                sub_menu = parent_menu.addMenu(f"📁 {folder_name}")
                self.load_directory_to_menu(full_path, sub_menu)

            # ファイル
            for file_name in files:
                full_path = os.path.join(folder_path, file_name)
                display_name = os.path.splitext(file_name)[0]
                
                action = QAction(display_name, parent_menu)
                action.triggered.connect(lambda checked=False, p=full_path: self.open_file(p))
                parent_menu.addAction(action)

        except Exception as e:
            error_action = QAction(f"Error: {e}", parent_menu)
            parent_menu.addAction(error_action)

    def open_file(self, path):
        """ファイルをOSの標準機能で開く"""
        try:
            os.startfile(path)
        except Exception as e:
            print(f"Could not open file: {e}")

    def on_activated(self, reason):
        if reason == QSystemTrayIcon.Trigger:
            self.menu.exec(self.geometry().center()) 

    def show_drop_window(self):
        # 表示するときにリストを更新するロジックは DropWindow.showEvent にあるので
        # ここでは単に show() するだけでOK
        self.drop_window.show()
        self.drop_window.activateWindow()

    def reload_menu(self):
        self.build_menu()

if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)

    icon = QIcon(app.style().standardIcon(QStyle.SP_DirIcon))
    
    tray = SystemTrayLauncher(icon)
    tray.show()

    sys.exit(app.exec())