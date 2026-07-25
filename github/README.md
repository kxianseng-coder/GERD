# GERD 胃食管反流病评估系统

减重代谢手术围术期 GERD 问卷系统，基于 RDQ 和 GerdQ 量表，支持自动评分与数据分析。

## 功能

- 分步问卷填写（基本信息 → 病史 → RDQ频率 → RDQ程度 → GerdQ → 术后）
- RDQ 和 GerdQ 自动评分
- 管理后台数据统计仪表盘
- Excel 数据导出
- 管理员登录鉴权
- 移动端适配

## 快速启动

```bash
pip install -r requirements.txt
python app.py
```

访问 http://127.0.0.1:5000

## 管理员

- 账号：SXBQEYY
- 密码：JZDXWK
- 管理后台：/admin

## 部署方式

### Docker

```bash
docker build -t gerd-survey .
docker run -d -p 5000:5000 gerd-survey
```

### 腾讯云 / 任意 VPS

```bash
pip install -r requirements.txt
nohup python app.py > app.log 2>&1 &
```

### Render.com

1. 将代码推送到 GitHub
2. 在 Render.com 创建 Web Service，连接 GitHub 仓库
3. Build: `pip install -r requirements.txt`
4. Start: `python -c "from waitress import serve; from app import app; serve(app, host='0.0.0.0', port=10000)"`

## 环境变量

| 变量 | 默认值 | 说明 |
|------|--------|------|
| ADMIN_USER | SXBQEYY | 管理员用户名 |
| ADMIN_PASS | JZDXWK | 管理员密码 |
| SECRET_KEY | (内置) | Flask 密钥 |
| DATABASE_URL | sqlite:///gerd_data.db | 数据库连接 |

## 项目结构

```
github/
  app.py              # Flask 主程序
  requirements.txt    # Python 依赖
  Dockerfile          # Docker 构建
  templates/          # HTML 模板
  static/             # 静态资源
```
