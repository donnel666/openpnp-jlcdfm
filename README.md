# OpenPnP 嘉立创 DFM 转换插件

这是一个在 OpenPnP 内运行的 Jython 脚本插件，用于把嘉立创 DFM 导出的 BOM XLSX、坐标 XLSX 和 Gerber 目录转换为 OpenPnP 可加载的板子与任务配置。

本仓库只包含 OpenPnP 脚本相关文件，不包含独立命令行转换器。

## 文件说明

- `openpnp-scripts/ConvertJlcDfmXlsxToOpenPnp.py`：在 OpenPnP 脚本菜单中执行的转换向导。
- `openpnp-scripts/OpenPnpPackages.ini`：OpenPnP 全局封装库模板，缺失封装会按这里补充。
- `openpnp-scripts/OpenPnpNozzles.ini`：OpenPnP Package 与 NozzleTip 的兼容关系。
- `openpnp-scripts/jlcdfm.ini`：本次转换默认启用哪些嘉立创 DFM 器件规则。
- `tests/test_openpnp_plugin.py`：脚本和配置文件的回归测试。

## 安装

把 `openpnp-scripts` 目录里的 4 个文件复制到 OpenPnP 的 scripts 目录，然后在 OpenPnP 的 Scripts 菜单里执行 `ConvertJlcDfmXlsxToOpenPnp.py`。

建议 4 个文件放在同一个目录。脚本会从自身所在目录开始查找 `OpenPnpPackages.ini`、`OpenPnpNozzles.ini` 和 `jlcdfm.ini`。

## 使用流程

1. 在 OpenPnP 中执行脚本。
2. 选择 Gerber 目录、BOM XLSX 和坐标 XLSX。
3. 选择新建任务、追加到当前任务或追加到已有 `.job.xml`。
4. 确认板框尺寸、导入正面、反面或双面。
5. 在器件过滤表里勾选本次要转换的器件，并按需要临时调整 Nozzle Tip。
6. 点击 Start，等待报告页显示转换结果。

脚本会创建或补充 OpenPnP 的 Package 和 Part，并生成或更新 Board、Job。飞达、实际上料、机器吸嘴安装、吸取位置、相机校准和生产前验证仍然需要在 OpenPnP 中完成。

## 吸嘴配置

`OpenPnpNozzles.ini` 里的 `[nozzle:503]`、`[nozzle:504]`、`[nozzle:505]` 可以写 OpenPnP NozzleTip 的内部 ID，也可以写显示名称。脚本会先按 ID 查找，找不到再按名称查找，并通过 OpenPnP 的 `Package.addCompatibleNozzleTip()` 写入封装兼容吸嘴。

如果你的 OpenPnP 界面里显示的吸嘴名称是 `503`、`504`、`505`，但 XML 内部 ID 是 `NT1`、`NT2`、`NT3`，也可以直接在配置里写 `503`、`504`、`505`。

## 测试

在仓库根目录运行：

```bash
env PYTHONDONTWRITEBYTECODE=1 python -m unittest discover -s tests -v
```

## 开源协议

本项目按 OpenPnP 保持一致，使用 GNU General Public License v3.0。完整协议见 `LICENSE.txt`。
