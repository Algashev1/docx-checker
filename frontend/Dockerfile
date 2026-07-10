FROM node:20-slim AS build

# Trust the local machine's antivirus/proxy TLS-inspection root cert (see
# ../export-root-ca.ps1 and DOCKER.md). Harmless no-op on machines that don't
# need it; without this, npm's HTTPS fetches fail with "unable to verify the
# first certificate" behind such a proxy.
COPY avg-root-ca.crt /usr/local/share/ca-certificates/avg-root-ca.crt
RUN apt-get update && apt-get install -y --no-install-recommends ca-certificates \
    && update-ca-certificates \
    && rm -rf /var/lib/apt/lists/*
ENV NODE_EXTRA_CA_CERTS=/usr/local/share/ca-certificates/avg-root-ca.crt

WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci
COPY . .
RUN npm run build

FROM nginx:alpine
COPY --from=build /app/dist /usr/share/nginx/html
COPY nginx.conf /etc/nginx/conf.d/default.conf
EXPOSE 80
