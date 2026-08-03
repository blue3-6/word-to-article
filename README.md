# Word 转公众号推文 HTML 生成器

上传 Word 文档，自动生成排版精美的公众号推文 HTML。

## 本地运行

```bash
pip install -r requirements.txt
export DEEPSEEK_API_KEY="sk-你的key"
python app.py
```

浏览器打开 http://localhost:8000

## 部署到 Render

1. 推送代码到 GitHub
2. 在 [Render](https://render.com) 新建 Web Service，导入仓库
3. 环境变量中设置 `DEEPSEEK_API_KEY`
4. 其余自动配置（runtime / build / start 命令已写在 render.yaml 中）
