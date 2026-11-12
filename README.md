# PDF/PPT 批量打印助手

Windows 桌面批量打印工具：把 PDF、PPT、Excel、Word、图片拖进打印库，逐份设置份数，
一键按顺序批量打印。适合工程图纸、汇报材料、表格、图片等成批输出场景。

当前版本：**v2.5.2**（2026-11-12）

![主界面](docs/screenshots/v2.5.2_主界面.png)

## 功能

- **六个独立打印库**：PDF、PPT、PDF+PPT 混合、Excel、其他格式（Word/图片）、所有格式混合；
- **默认按文件夹顺序**：拖入文件夹、多选文件、粘贴、ZIP/7z/RAR 导入后，所有页签
  按“文件夹层级 + 文件名（资源管理器名称顺序）”排列；即使拖入的文件夹全部重复、
  新增 0 个，也会自动重新排序；
- **拖拽 / 粘贴 / 文件夹 / 压缩包**：支持递归扫描子文件夹；ZIP 及 7-Zip（已安装时 7z/RAR）
  粘贴或拖入自动解压一层导入；
- **批量打印**：每个文件单独设置份数（1~99），按列表顺序逐个提交；支持暂停/取消、
  双面打印设置、打印进度与逐页状态；
- **代码内打印引擎**：PDF 优先 Adobe Acrobat COM，PPT/Excel/Word 走 Office COM，
  图片直发打印机；失败时回退系统打印对话框；
- **蓝牙接收**：显示蓝牙开关与已连接设备名称/类型，一键开关蓝牙；打开
  “接收手机蓝牙文件”后自动监视接收目录，收到的文件自动入库；
- **使用说明窗口**：软件介绍、快速上手、功能详解、常见问题、关于本软件、联系作者；
- **彩色页签 + 顶部日期时间**：页签颜色底填充，顶部黑色方块液晶日期时间（含秒）。

## 下载

在 [Releases](https://github.com/GUXI-1/pdf-ppt-batch-printer/releases) 下载最新
`PDFPPT批量打印助手_v2.5.2_20261112.exe`，双击直接运行，无需安装 Python。

## 源码运行

环境：Windows 10/11，Python 3.10+（推荐 3.12）。

```powershell
pip install -r requirements.txt
python pdf_batch_printer.py
```

打印 PDF/Office 文件需要本机装有 Adobe Acrobat 或 Microsoft Office（按文件类型选择引擎）；
只测试界面可先不装。

## 打包 exe

在仓库根目录执行：

```powershell
pip install pyinstaller
pyinstaller --noconfirm packaging/pdf_batch_printer.spec
```

输出在 `dist/`。打包配置已包含应用图标和微信二维码资源。

## 目录

```
pdf_batch_printer.py       主程序（单文件 Tkinter 应用）
assets/                    图标、微信二维码
docs/                      使用说明、版本说明、截图
packaging/                 PyInstaller spec 与版本资源
requirements.txt           Python 依赖
LICENSE                    版权声明
```

## 版本说明

- v2.5.2：修复拖入“全部重复、新增 0 个”的文件夹时不自动排序的问题；
- v2.5.1：默认排序改为文件夹顺序（含“添加文件…”多选）；
- v2.5.0：新增按文件夹顺序自动排序、“按文件夹排序”按钮；
- v2.4.9：液晶日期时间去残影、字体方正、启动不跳动；
- v2.4.7：使用说明新增“联系作者”页签（微信二维码/电话/版权声明）。

详细说明见 `docs/`。

## 版权声明

本软件《PDF/PPT 批量打印助手》由作者（故熙）独立开发，版权归作者所有，
© 2026 保留所有权利。

未经作者书面许可，任何单位或个人不得复制、修改、反编译、传播、出售、出租本软件，
或将其用于商业用途；不得删除、遮盖本软件及文档中的版权信息。

如需定制、二次开发、商业授权或批量部署，请联系作者。

## 联系作者

- 微信：故熙（扫码添加，备注“批量打印”）

  ![微信二维码](assets/wechat_qr.png)

- 电话：**18898342660**

![联系作者页签](docs/screenshots/v2.5.2_联系作者.png)
