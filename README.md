# 桌面待办便利贴（Desktop Sticky Note）

一张会说话的便利贴：待办清单 + 甜美女声闹钟提醒 + 会动的小人 + 自定义背景 + 顶部贴边隐藏。

![主界面](docs/preview_todo.png)
![闹钟提醒](docs/preview_reminder.png)

## 功能特性

- 无边框淡黄色便利贴窗口，可拖动、可置顶、可最小化
- **顶部贴边隐藏**：拖到屏幕最上方自动吸附隐藏，鼠标停在上边缘小条上就滑下来
- 待办清单：回车添加任务、勾选完成、双击编辑、右键删除
- 每项任务可单独设置闹钟，两种提醒方式：
  - 常规提醒：语音播报“你该做{任务}了”
  - 自定义提醒语：播报你写的话（留空自动生成）
- 闹钟到点：屏幕正中央弹出提醒窗口，**会动的小人**（弹跳 + 摇摆 + 呼吸缩放），
  **甜美女声反复播报，直到点击“我知道了”才停止**
- 自定义照片背景：自动盖半透明遮罩保证文字清晰
- 数据自动保存（`todo_note_data.json`），重启自动恢复

## 运行方法

环境要求：Windows 10 / 11（64 位）、Python 3.10 ~ 3.13。

```powershell
python -m pip install -r requirements.txt
python sticky_note.py
```

国内网络慢可加清华镜像：

```powershell
python -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
```

也可以在 **Releases** 页面直接下载打包好的 `便利贴.exe`，朋友无需安装 Python。

## 打包成 exe

```powershell
python -m pip install pyinstaller
pyinstaller --noconsole --onefile --name 便利贴 --icon app_icon.ico --add-data "reminder_character.png;." sticky_note.py
```

或直接双击 `build.bat`。

## 使用说明

- 添加任务：顶部输入框打字，回车或点“＋ 添加”
- 设置闹钟：勾选“闹钟提醒”并选时间，再选“常规提醒 / 自定义提醒语”
- 闹钟到点：屏幕正中央弹窗，小人会动，语音一直重复直到点“我知道了”
- 贴边隐藏：把窗口拖到屏幕最上方松手；鼠标移到上边缘小条滑出，移开自动滑回
- 换背景：点右上角 🖼；换提醒小人：替换 `reminder_character.png`

## 常见问题

- 首次运行杀毒软件 / SmartScreen 提示：PyInstaller 打包的常见误报，点“仍要运行”
- 闹钟没有声音：确认已安装 `edge-tts` 且联网；没网会自动用 Windows 自带语音或提示音
- 数据保存在 exe / 脚本同目录的 `todo_note_data.json`

## 许可说明

- 本项目代码仅供学习交流使用
- 依赖 PyQt5（GPL v3）与 edge-tts（MIT），商用前请自行评估许可
- `reminder_character.png` 为演示素材，发布或商用前请替换为自己有权使用的图片
