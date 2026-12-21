# Mock Microsoft Graph server for OutlookMCP scenario tests.
# Pinned to Node 26.15.1 on Alpine for reproducible builds.
FROM node:26.15.1-alpine@sha256:5f34ae846dc28d3666d2929d94301a3cf79ca946c36f467525ee869dfb171e33

WORKDIR /app
COPY server/ ./server/

EXPOSE 8080
ENV PORT=8080
CMD ["node", "server/index.mjs"]
