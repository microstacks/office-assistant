FROM ghcr.io/openclaw/openclaw@sha256:1007e4f4368426a401df8d30816cb06bf64ba42e0a9963c32f6ffebbee945ea5

USER root
WORKDIR /opt/office
COPY package*.json ./
RUN npm ci --omit=dev --ignore-scripts
COPY src/ ./
RUN install -d -o node -g node -m 0700 /home/node/.openclaw && chown -R node:node /home/node/.openclaw
USER node
ENV HOME=/home/node
ENTRYPOINT ["node", "/opt/office/start.mjs"]
CMD []
