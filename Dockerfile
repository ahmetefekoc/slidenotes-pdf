FROM node:22-trixie-slim

ENV DEBIAN_FRONTEND=noninteractive \
    NODE_ENV=production \
    PORT=3000 \
    MAX_FILE_SIZE_MB=100 \
    MAX_CONCURRENT_JOBS=2 \
    FILE_TTL_MINUTES=20

# Modern LibreOffice Impress (Debian Trixie 25+/26+) + Office metric-compatible fonts + poppler-utils
RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice-impress \
    libreoffice-core \
    libreoffice-common \
    fonts-crosextra-carlito \
    fonts-crosextra-caladea \
    fonts-liberation \
    fonts-liberation2 \
    fonts-dejavu-core \
    fonts-noto-core \
    fontconfig \
    poppler-utils \
    ca-certificates \
  && rm -rf /var/lib/apt/lists/*

# Install Microsoft Office metric-compatible font aliases
COPY fontconfig/30-office-metric-aliases.conf /etc/fonts/conf.d/30-office-metric-aliases.conf
RUN fc-cache -fv

WORKDIR /app

COPY package.json ./
RUN npm install --omit=dev

COPY src ./src
COPY public ./public

# Run as non-root user with writable temp workspace
RUN mkdir -p /tmp/slidenotes-pdf && chown -R node:node /app /tmp/slidenotes-pdf
USER node

EXPOSE 3000

HEALTHCHECK --interval=30s --timeout=5s --start-period=15s --retries=3 \
  CMD node -e "fetch('http://127.0.0.1:' + (process.env.PORT || 3000) + '/api/health').then(r => process.exit(r.ok ? 0 : 1)).catch(() => process.exit(1))"

CMD ["node", "src/server.js"]
