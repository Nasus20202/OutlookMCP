# Mock Microsoft Graph server for OutlookMCP scenario tests.
# TypeScript sources run via tsx. The mock has zero runtime dependencies
# (Node.js built-ins only), so tsx is installed globally.
# renovate: datasource=docker depName=node
FROM node:26.15.1-alpine@sha256:5f34ae846dc28d3666d2929d94301a3cf79ca946c36f467525ee869dfb171e33

WORKDIR /app
# renovate: datasource=npm depName=tsx
ARG TSX_VERSION=4.23.16
RUN npm install -g tsx@${TSX_VERSION}

COPY server/ ./server/

EXPOSE 8080
ENV PORT=8080
USER node
HEALTHCHECK --interval=1s --timeout=3s --retries=30 \
    CMD node -e 'fetch("http://127.0.0.1:8080/").then(r=>process.exit(0)).catch(()=>process.exit(1))'
CMD ["tsx", "server/index.ts"]
