# 可复用 PPT 实验框架

[本批结果](../runs/README.md) · [对比页](../runs/gallery.html) · [课程和参数](p0.json) · [路线](routes/) · [第三方版本](upstream.json)

从仓库根目录执行。环境为 Linux x86_64、Python 3.12、Node 22、npm、Git、Docker、LibreOffice 与 Noto Sans CJK SC。setup 下载固定提交的稀疏工作树到 .upstream，安装 npm 锁文件依赖，已有其他版本会停止。首次构建需要下载两个按摘要锁定的容器镜像。

```bash
python3.12 -m venv .venv
.venv/bin/python -m pip install -r lab/requirements.txt
.venv/bin/python -m lab.setup
.venv/bin/python -m unittest lab.test_lab
.venv/bin/python -m lab.suite .work/check
```

## 优先从已保存的源码改

下面的命令无模型调用。重建写到新目录，保留原始请求、失败日志和样本。replay 读取所选版本的 response.txt 和 run.json，包括辅助修改。若要改某份代码，可复制整个路线目录到 .work，在副本中修改对应版本的 response.txt，再传给 --replay。每次使用新输出目录。

```bash
.venv/bin/python -m lab.suite .work/rebuild-01 --replay runs/free/01 runs/master/03 runs/skill/03 runs/recipes/06
.venv/bin/python -m lab.gallery runs/gallery.json
```

Python/JS 代码在无网络、无网关令牌、只读基础文件系统的 Docker 容器内执行，挂入源码、声明的上游文件与依赖。容器不挂入整个仓库。PPT Master 走本地固定版本的转换脚本，先解析 SVG，禁用图片和外部引用。上游检查与 LibreOffice 在宿主机运行。当前适用于本实验生成的材料，不应作为任意第三方文件的通用托管服务。

## 运行新实验

复制 p0.json 更换 lesson、pages、model、limit 和 routes，讲义为相对于仓库根的 Markdown 路径。默认只打印提示词字符数。--live 才会串行调用 127.0.0.1:8111/v1/chat/completions，需要已运行的 apigateway，环境变量 GATEWAY_KEY 只填网关客户端令牌。上游 ARK_API_KEY 由网关管理。本次临时网关已关闭。检查网关启动环境，非交互 shell 可能沿用过期变量。

```bash
.venv/bin/python -m lab.suite runs/new-01 --config lab/p0.json --only free master --live
```

请求失败即停，保留部分输出。构建或检查失败记录后继续下一路线。每个方案只自动生成一次，修复单独执行以便控制投入。下面演示如何针对构建失败的版本发起一次额外模型调用。可用 --feedback 指定经过检查的诊断文本。发给模型的材料仅应包含获准使用的讲义、参考文件、代码和诊断，调用前检查自定义内容。

```bash
.venv/bin/python -m lab.repair runs/new-01/free/01 runs/new-01/free/02
.venv/bin/python -m lab.build runs/new-01/free 02
.venv/bin/python -m lab.review runs/new-01/free/02
```

## 扩展接口

- 一个路线对应 routes 中一个 JSON，文件名即实验标识。复制文件，修改 instruction、references、runtime_files，添加至套件 routes。references 从指定 upstream 顺序拼入提示，runtime_files 把容器内相对目标名映射到上游仓库相对路径。替换课程时注意移除 recipes 的同题案例，或明确标记其参考条件。
- 支持 auto、py、js、mjs、svg。程序类统一生成 deck.pptx。SVG 输出约定见 routes/master.json，检查和原生导出在 master.py。修改上游逻辑时可在单独工作树做改动，固定新提交并更新 upstream.json。保留旧版本和快照供对照。
- generate.py 管理讲义快照、提示和版本。api.py 保留请求、响应、实际模型、计时和用量。repair.py 只做显式文本替换，不能应用的补丁标为失败。build.py 独立构建。review.py 为各路线统一生成 PDF、逐页 JPEG、备注、结构报告及工具日志。验证器退出为零仍可能有警告。
- 复制 runs/gallery.json，在新清单中指定各版本相对路径、名称、干预记录和可选逐页评语。运行 lab.gallery 生成同目录同名 HTML。使用本地相对链接，分享时保留目录结构。隐藏名称用于初看，固定展示顺序不构成随机盲评。
