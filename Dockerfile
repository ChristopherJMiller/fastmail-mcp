# fastmail-mcp container image. Runs HTTP mode when FASTMAIL_HTTP_ADDR is set
# (e.g. ":8080"); see the README's "HTTP mode" section for the settings it
# then requires.
#
# Base: Node.js LTS (26), slim, pinned by digest. Bump tag and digest
# together, in both stages.

FROM node:26-slim@sha256:a74d637856659a6f5bb7e8e815a0c9c0be1901711ae0d0279c1e8a53e8d0c27e AS build
WORKDIR /app
COPY package.json package-lock.json ./
# --ignore-scripts: `prepare` would try to build before the sources are here.
RUN npm ci --ignore-scripts
COPY tsconfig.json ./
COPY src ./src
RUN npm run build && npm prune --omit=dev --ignore-scripts

FROM node:26-slim@sha256:a74d637856659a6f5bb7e8e815a0c9c0be1901711ae0d0279c1e8a53e8d0c27e
ENV NODE_ENV=production
WORKDIR /app
COPY --from=build /app/package.json ./package.json
COPY --from=build /app/node_modules ./node_modules
COPY --from=build /app/dist ./dist
# The base image's unprivileged `node` user, numeric so Kubernetes can
# verify runAsNonRoot.
USER 1000:1000
EXPOSE 8080
CMD ["node", "dist/index.js"]
