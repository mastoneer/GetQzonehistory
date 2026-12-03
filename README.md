# GetQzonehistory（跨平台维护版）

![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux%20%7C%20Termux-blue)
![License](https://img.shields.io/badge/license-GPL--3.0-green)

导出 QQ 空间的历史说说、转发、留言、好友列表和说说配图，支持 **Windows / macOS / Linux / Termux**。

> 本项目基于 [LibraHp/GetQzonehistory](https://github.com/LibraHp/GetQzonehistory)。
> 原仓库已于 2026-09-04 归档，本仓库代码取自归档前最后一个代码提交 `09545cb`，
> 由 [mastoneer](https://github.com/mastoneer) 继续维护。
> 原项目采用 GPL-3.0 许可证，本仓库同样以 GPL-3.0 发布。

## 功能特点

- 手机 QQ 扫码登录，Cookie 保存在本地，下次可复用
- `--only-me` 模式：直接读取「我的说说」接口，只导出你自己的说说（含私密、转发、视频），不收集好友动态
- 顺序分页抓取历史消息，自动限速，内置腾讯 WAF 风控检测
- 导出 Excel 和 JSON：全部列表、说说、转发、留言、其他、好友列表（`--only-me` 模式只导出本人说说）
- 自动下载说说配图
- 无需 `pandas` / `pyarrow` / `pyzbar` / `zbar`，Termux 上也能直接安装
- 二维码直接以字符画显示在终端，同时保存为 `resource/temp/QR.png`

## 支持平台

| 平台 | 安装 | 启动 |
| --- | --- | --- |
| Windows 10/11 | `powershell -ExecutionPolicy Bypass -File .\install.ps1` | `run.bat` |
| macOS | `./install.sh` | `./run.sh` |
| Linux | `./install.sh` | `./run.sh` |
| Termux | `./install.sh` | `./run.sh` |

需要 Python 3.11 或更高版本。

### Windows

```powershell
git clone https://github.com/mastoneer/GetQzonehistory.git
cd GetQzonehistory
powershell -ExecutionPolicy Bypass -File .\install.ps1
.\run.bat
```

安装脚本会创建 `.venv` 虚拟环境，不会污染系统 Python。

### macOS / Linux

```bash
git clone https://github.com/mastoneer/GetQzonehistory.git
cd GetQzonehistory
./install.sh
./run.sh
```

如果脚本没有执行权限：

```bash
chmod +x install.sh run.sh
```

### Termux

```bash
pkg install git python
git clone https://github.com/mastoneer/GetQzonehistory.git
cd GetQzonehistory
./install.sh
./run.sh
```

Termux 说明：

- 安装脚本会自动调用 `pkg install python python-pillow`，不需要虚拟环境。
- 二维码会显示在终端；同时会尽量用 `termux-open` 打开 `resource/temp/QR.png`。
  如果 QQ 就在这台手机上，可以在 QQ 扫一扫里选择“相册”中的二维码图片，或用另一台设备扫码。
- 抓取时间较长时建议执行 `termux-wake-lock`，避免 Android 休眠中断网络。

## 使用

1. 首次运行会显示登录二维码，用手机 QQ 扫码并在手机上确认。
2. 登录成功后自动开始抓取，导出到 `resource/result/<QQ号>/`。
3. 再次运行会列出已保存账号，输入序号即可；输入 `0` 重新扫码登录。
4. 可选参数：

```text
--user 123456789   直接使用已保存账号（QQ号或 resource/user 下的文件名）
--only-me           只导出你自己发布的说说（含私密、转发、视频）
--delay 1.2         分页请求间隔秒数，默认 1.2
--max-pages 100     最多抓取页数，默认 100
--no-open           导出后不自动打开结果目录
--version           查看版本
```

示例：

```bash
./run.sh --user 123456789
```

只导出你自己的内容（推荐）：

```bash
./run.sh --only-me --user 123456789
```

`--only-me` 使用 QQ 空间「我的说说」接口，能拿到历史消息列表里没有的私密说说，
并且不会导出好友动态或好友列表。

## 导出内容

`--only-me` 模式（只导出本人）：

```text
resource/result/<QQ号>/
├── <QQ号>_我的说说.xlsx     # 时间、内容、图片/视频链接、类型、来源、私密、转发原内容
├── <QQ号>_我的说说.json     # 结构化备份
└── pic_own/                 # 本人说说配图
```

默认动态模式：

```text
resource/result/<QQ号>/
├── <QQ号>_全部列表.xlsx
├── <QQ号>_说说列表.xlsx
├── <QQ号>_转发列表.xlsx
├── <QQ号>_留言列表.xlsx
├── <QQ号>_其他列表.xlsx
├── <QQ号>_好友列表.xlsx
└── pic/                     # 动态配图
```

## 常见问题

**Q：提示 HTTP 501 / 被腾讯风控拦截？**

说明短时间内请求过多。程序会把已抓取的数据保存下来，请等待 10~30 分钟后再运行。
不要连续重试，否则风控时间可能变长。

**Q：二维码扫不出来？**

- 直接打开 `resource/temp/QR.png` 扫码。
- 终端二维码默认按“深色背景”反色渲染；如果终端是浅色背景，二维码会反色，建议直接看图。
- 二维码有效期约 2 分钟，过期后程序会自动刷新。

**Q：能导出私密说说吗？**

可以。使用 `--only-me` 模式，它走「我的说说」接口，包含仅自己可见的说说；
默认的动态模式只能拿到历史消息列表中的内容。

**Q：能找回已经删除的说说吗？**

只能获取 QQ 空间服务器上仍然存在的说说。如果说说已经被彻底删除，
任何同类工具都无法获取，请以实际导出结果为准。

**Q：Cookie 安全吗？**

登录信息保存在 `resource/user/`，是**明文账号凭证**，等同于登录状态。
不要分享给他人，也不要把 `resource/` 提交到 Git（仓库已默认忽略该目录）。
如果不再使用，删除对应文件即可。

## 开发与测试

```bash
python -m unittest discover -s tests -v
```

CI 会在 Ubuntu / Windows / macOS 上运行离线测试（不访问 QQ 接口）。

目录结构：

```text
.
├── main.py               # 主程序
├── config.ini            # 文件保存路径配置
├── requirements.txt
├── install.sh / run.sh   # Linux / macOS / Termux
├── install.ps1 / run.bat # Windows
├── tests/                # 离线单元测试
└── resource/             # 运行时生成（已 gitignore）
```

## 致谢

- 原项目：[LibraHp/GetQzonehistory](https://github.com/LibraHp/GetQzonehistory)
- 原项目登录思路参考：[python-QQ空间扫码登录](https://blog.csdn.net/m0_50153253/article/details/113780595)

## 免责声明

本工具仅供学习和技术研究使用，不得用于任何商业或非法行为，否则后果自负。

本工具的作者不对本工具的安全性、完整性、可靠性、有效性、正确性或适用性做任何明示或暗示的保证，
也不对本工具的使用或滥用造成的任何直接或间接的损失、责任、索赔、要求或诉讼承担任何责任。

本工具的使用者应遵守相关法律法规，尊重 QQ 的版权和隐私，不得侵犯 QQ 或其他第三方的合法权益，
不得从事任何违法或不道德的行为。

使用本工具即表示已阅读并同意本免责声明。如有异议，请立即停止使用并删除所有相关文件。

## License

[GPL-3.0](LICENSE)
