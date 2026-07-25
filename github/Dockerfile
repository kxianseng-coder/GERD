# GERD评估系统 Docker 部署
FROM python:3.11-slim

WORKDIR /app

# 安装依赖
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple

# 复制应用
COPY . .

# 数据持久化目录
VOLUME ["/app/data"]
ENV DATABASE_URL=sqlite:////app/data/gerd_data.db

EXPOSE 5000

# 生产模式启动 (waitress)
CMD ["python", "-c", "from waitress import serve; from app import app; print('GERD系统已启动 http://0.0.0.0:5000'); serve(app, host='0.0.0.0', port=5000)"]
