# XOR 首批实验 · 2026-12-13

[执行顺序与筛选规则](../EXPERIMENT_PLAN.md) · [10 页讲义](xor.md) · [同页对照图，左 Python、右 JS](control/comparison.png)

## 模型请求

当前环境最初无法连接本机 8111。临时运行相邻 apigateway 的 FastAPI 应用，监听 127.0.0.1:8111，健康检查通过。前两次直接继承了当前环境中的旧 ARK_API_KEY，请求结束后关闭临时进程。没有修改网关和 CourseMaker。

| 开放基线 | 请求 | 上游结果 | 客户端耗时 |
|---|---|---|---|
| deepseek-v4.1-flash | [输入](runs/open/request.json) | [429 AccountQuotaExceeded](runs/open/result.json) | 0.16 s |
| glm-5.3-flash | [输入](runs/glm-open/request.json) | [429 AccountQuotaExceeded](runs/glm-open/result.json) | 0.13 s |

两次都没有收到生成内容、实际返回型号或用量，费用未知。耗时仅反映错误响应。GLM 是 DS 失败后的备用验证。这两条错误不能用于判断当前密钥额度。

复核发现，非交互 shell 在 ~/.bashrc 开头提前返回，继承值与已注释的旧值一致。显式加载当前启用的 ARK_API_KEY 并验证网关配置后，DS 同一请求返回 HTTP 200，耗时 121.72 秒，输入 685、输出 16,000 token。模型选择 python-pptx，在第 8 页备注中途达到输出上限（finish_reason=length），未产出完整 PPTX。[本次记录](runs/ds-full-01/result.json) · [截断源码](runs/ds-full-01/source.txt)。新密钥尚未复测 GLM，未发起四页模型请求。

## 本地库对照

以下为手写代码生成的四页样张，用于检验编辑测试。两份共用文案和几何坐标，保留各自的默认样式差异。页码 1–4 对应讲义 3、5、6、8。

| 样张 | 文件 | 第 3 页网络结构 |
|---|---|---|
| python-pptx 1.0.2 | [PPTX](control/py/deck.pptx) · [PDF](control/py/deck.pdf) · [源码](control/native.py) | 2 个组合，6 条连接线，0 组绑定端点 |
| PptxGenJS 4.0.1 | [PPTX](control/js/deck.pptx) · [PDF](control/js/deck.pdf) · [源码](control/native.js) | 0 个组合，6 条普通箭头线，0 组绑定端点 |

两份各含一张原生表格、一个原生图表及内嵌工作簿、四页备注，无媒体素材。LibreOffice 7.3.7.2 均渲染出四页，JS 版柱顶数字偏小。两份都用 python-pptx 在临时副本内修改单元格、备注、第一列正确率（50% 改成测试值 25%），保存重开并核查图表缓存、工作簿和渲染。Python 版另将第一个隐藏单元组合下移 0.4 英寸并改名，重开可见。JS 样张无对应组合。两份都没有为箭头绑定起止对象，不能据此认为移动时会自动跟随。结果只针对这两份实现，不代表库的能力上限。桌面 PowerPoint、WPS、加长标题及视频端未验证。

## 复现

在仓库根目录执行。需要 Python 3.12、Node 22、LibreOffice 和 Noto Sans CJK SC。检查脚本只适用于这两份手写样张，重建会覆盖对应文件。

```bash
python3 -m venv .venv
.venv/bin/python -m pip install python-pptx==1.0.2 pymupdf==1.27.2.3 pillow==12.2.0
npm install --prefix pilot/control --no-save --ignore-scripts pptxgenjs@4.0.1
(cd pilot/control/py && ../../../.venv/bin/python ../native.py)
(cd pilot/control/js && node ../native.js)
.venv/bin/python pilot/control/check.py
```

模型采集只依赖 Python 标准库。网关可用时，从环境变量 `GATEWAY_KEY` 读取本地网关客户端令牌。每次指定新目录，按顺序逐个执行，遇额度错误即停。可用 `--model glm-5.3-flash` 切换模型。

```bash
python3 pilot/generate.py pilot/runs/ds-full-02 open &&
python3 pilot/generate.py pilot/runs/ds-py-01 py --probe &&
python3 pilot/generate.py pilot/runs/ds-js-01 js --probe
```

采集器保存原始请求、模型返回的源码文本以及用量或错误记录。不会自动运行模型代码。正式执行应使用无密钥、无网络、只允许写入单次产物目录的隔离环境。保留原始源码与首次执行错误，后续修复分开记账。
