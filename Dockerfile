FROM ghcr.io/openclaw/openclaw@sha256:1007e4f4368426a401df8d30816cb06bf64ba42e0a9963c32f6ffebbee945ea5

USER root
WORKDIR /opt/office
RUN apt-get update && apt-get install -y --no-install-recommends ca-certificates curl gnupg libsecret-1-dev make g++ pkg-config python3 \
    && install -m 0755 -d /etc/apt/keyrings \
    && curl -fsSL https://packages.microsoft.com/keys/microsoft.asc | gpg --dearmor -o /etc/apt/keyrings/microsoft-azure-cli.gpg \
    && printf 'deb [arch=%s signed-by=/etc/apt/keyrings/microsoft-azure-cli.gpg] https://packages.microsoft.com/repos/azure-cli/ bookworm main\n' "$(dpkg --print-architecture)" > /etc/apt/sources.list.d/azure-cli.list \
    && apt-get update && apt-get install -y --no-install-recommends azure-cli \
    && rm -rf /var/lib/apt/lists/*
COPY package*.json ./
RUN npm ci --omit=dev --ignore-scripts \
    && node "$(npm root -g)/npm/node_modules/node-gyp/bin/node-gyp.js" rebuild --directory /opt/office/node_modules/keytar --nodedir=/usr/local
COPY src/ ./
RUN install -d -o node -g node -m 0700 /home/node/.openclaw && chown -R node:node /home/node/.openclaw
USER node
ENV HOME=/home/node DO_NOT_TRACK=1 AZURE_CORE_COLLECT_TELEMETRY=0
ENTRYPOINT ["node", "/opt/office/start.mjs"]
CMD []
