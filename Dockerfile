FROM node:22-alpine
WORKDIR /app
COPY package.json bin/sheetcraft-mcp.mjs ./
COPY bin ./bin
ENTRYPOINT ["node", "/app/bin/sheetcraft-mcp.mjs"]
