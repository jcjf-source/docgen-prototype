FROM node:22-bookworm-slim AS build
WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci
COPY tsconfig.json tsconfig.build.json ./
COPY src ./src
RUN npm run build && npm prune --omit=dev

FROM ubuntu:24.04

# LibreOffice makes the PDF, HTML, RTF and text output; poppler-utils makes the pictures.
# Carlito, Caladea and Liberation have the same widths as Calibri, Cambria, Arial and Times New Roman,
# so text breaks across lines much as it does in Word. libstdc++6 and libatomic1 are for Node.
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
        ca-certificates libstdc++6 libatomic1 libreoffice-writer-nogui poppler-utils \
        fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation fonts-dejavu-core \
    && rm -rf /var/lib/apt/lists/*

COPY --from=build /usr/local/bin/node /usr/local/bin/node
COPY --from=build /app/package.json /app/package.json
COPY --from=build /app/node_modules /app/node_modules
COPY --from=build /app/dist /app/dist
RUN chmod +x /app/dist/cli.js && ln -s /app/dist/cli.js /usr/local/bin/docgen

ENV NODE_ENV=production LANG=C.UTF-8
RUN useradd --create-home --uid 10001 docgen
USER docgen
WORKDIR /files

EXPOSE 8080
HEALTHCHECK --interval=30s --timeout=5s --start-period=10s \
    CMD ["node", "-e", "fetch('http://127.0.0.1:8080/v2/version').then((r) => process.exit(r.ok ? 0 : 1), () => process.exit(1))"]

ENTRYPOINT ["docgen"]
CMD ["serve", "--host", "0.0.0.0", "--port", "8080"]
