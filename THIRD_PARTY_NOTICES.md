# 第三方组件与许可

本项目自身的代码使用 **MIT** 许可（见 `LICENSE`）。

程序包含以下第三方组件，随程序附上本文件与相应许可文本。

| 组件 | 用途 | 许可证 |
|---|---|---|
| Qt / PySide6 | 图形界面 | LGPLv3 |
| lxml | 解析 `.docx` 内部 XML | BSD-3-Clause |
| PyYAML | 读取规则文件 | MIT |
| PyInstaller | 打包工具（bootloader 包含在程序中） | GPL-2.0 附打包例外 |
| python-docx | 仅测试使用，运行时不依赖 | MIT |

打包使用的是 PySide6 6.11.2（对应 Qt 6.11），以动态链接的 DLL 形式分发，
未修改 Qt 本身。LGPLv3 许可全文见 `LICENSE-LGPLv3.txt`。

## 应用程序图标与设计灵感来源

本项目应用程序图标的设计灵感来源于 Bilibili UP 主所售 Live2D 模型「小黑猫」
（商品链接：[模型商品页面](https://mall.bilibili.com/neul-next/index.html?page=mall-up_itemDetail&noTitleBar=1&itemsId=1108426057&from=items_share&msource=items_share)）。

该模型已由项目作者本人购买。图标设计从模型形象中汲取了猫耳、发饰以及黑灰色与金色的配色元素，
并将其融入文档与排版主题，形成独立的图标设计。

**版权及授权声明：** 本项目图标并非直接使用模型立绘或 Live2D 模型文件。模型及其原始形象的相关权利归原作者所有。
本声明仅用于说明设计灵感来源，不代表原作者对本项目的官方认可、合作或额外授权。

## 其他说明

本程序是非官方个人项目，与中南林业科技大学无关。
