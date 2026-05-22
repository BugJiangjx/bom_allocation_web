# BOM Allocation Web

一个用于处理文档的本地 BOM Allocation Excel 处理工具，提供网页上传入口，按原表索引批量填充 Allocation 表比例并下载结果。

## 本地运行

```bash
python3 -m venv .venv
. .venv/bin/activate
pip install -r requirements.txt
cd ..
python -m bom_allocation_web.server --host 127.0.0.1 --port 8765
```

打开：

```text
http://127.0.0.1:8765
```

## 测试

```bash
cd ..
bom_allocation_web/.venv/bin/python -m unittest bom_allocation_web.tests.test_processor
```

## 部署说明

这个项目包含 Python 后端接口 `/api/process`，不能直接部署到 GitHub Pages，因为 GitHub Pages 只托管静态文件。推荐部署到 Render、Railway、Fly.io、VPS 或公司内网服务器。

GitHub 可以用于私有源码托管和 GitHub Actions 自动测试。

## GitHub Codespaces

放到 GitHub 私有仓库后，可以用 Codespaces 打开仓库，然后运行：

```bash
cd ..
python -m bom_allocation_web.server --host 0.0.0.0 --port 8765
```

Codespaces 会自动转发 `8765` 端口。
