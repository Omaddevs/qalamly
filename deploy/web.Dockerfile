# qalamly: landing (qalamly.uz, admin panel at /admin/) + Word and Excel add-in (addin.qalamly.uz) in one nginx
FROM node:24-alpine AS build
WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci --no-audit --no-fund
COPY . .
ARG API_URL=https://api.qalamly.uz
ARG ADDIN_URL=https://addin.qalamly.uz
RUN VITE_API_BASE_URL=$API_URL npm run build \
 && VITE_API_BASE_URL=$API_URL npm run admin:build \
 && node scripts/make-manifest.mjs --addin $ADDIN_URL --api $API_URL --out landing/manifest.xml \
 && node scripts/make-manifest.mjs --addin $ADDIN_URL --api $API_URL --in manifest.excel.xml --out landing/manifest-excel.xml \
 && node scripts/make-manifest.mjs --addin $ADDIN_URL --api $API_URL --in manifest.powerpoint.xml --out landing/manifest-powerpoint.xml \
 && node scripts/build-site.mjs

FROM nginx:1.27-alpine
COPY deploy/nginx.conf /etc/nginx/conf.d/default.conf
COPY --from=build /app/dist-site /srv/landing
COPY --from=build /app/dist /srv/addin
COPY --from=build /app/dist-admin /srv/landing/admin
