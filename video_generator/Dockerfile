FROM python:3.11-slim

ENV DEBIAN_FRONTEND=noninteractive \
    PYTHONUNBUFFERED=1 \
    CLOUD_MODE=1 \
    PORT=7860 \
    OUTPUT_DIR=/tmp/geri_video_output

# 安裝完整系統 ffmpeg（含 libass 燒錄字幕）與 Noto 繁體中文字型
RUN apt-get update && apt-get install -y --no-install-recommends \
    ffmpeg \
    fonts-noto-cjk \
    fontconfig \
    ca-certificates \
    && fc-cache -fv \
    && rm -rf /var/lib/apt/lists/*

# Hugging Face Spaces 規範：以 UID 1000 非 root 執行
RUN useradd -m -u 1000 user
WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY --chown=user:user . .
RUN mkdir -p /tmp/geri_video_output && chown -R user:user /tmp/geri_video_output

USER user
EXPOSE 7860

CMD ["python", "server.py", "--host", "0.0.0.0", "--port", "7860", "--no-browser"]
