# -- Build stage --
FROM node:26.15.1-alpine@sha256:5f34ae846dc28d3666d2929d94301a3cf79ca946c36f467525ee869dfb171e33 AS build

WORKDIR /app

COPY package.json package-lock.json* ./
RUN npm ci --ignore-scripts --registry=https://registry.npmjs.org/

COPY . .

RUN npm run build

# -- Runtime stage --
FROM node:26.15.1-alpine@sha256:5f34ae846dc28d3666d2929d94301a3cf79ca946c36f467525ee869dfb171e33

WORKDIR /app

COPY --from=build /app/dist ./dist
COPY package.json package-lock.json* ./
RUN npm ci --omit=dev --ignore-scripts --registry=https://registry.npmjs.org/
COPY server.js otel.js ./

RUN chown -R node:node /app

USER node

EXPOSE 3000

CMD ["node", "server.js"]
