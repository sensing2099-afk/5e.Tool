# ប្រព័ន្ធឯកសារសកម្មភាពសិក្សា — សាលាបឋមសិក្សាព្រៃអារ
# Static web app served by nginx
FROM nginx:1.27-alpine

# Replace default site config
RUN rm -f /etc/nginx/conf.d/default.conf
COPY docker/nginx.conf /etc/nginx/conf.d/site.conf

# Copy the web app
COPY index.html /usr/share/nginx/html/index.html
COPY apps/      /usr/share/nginx/html/apps/
COPY assets/    /usr/share/nginx/html/assets/
COPY lib/       /usr/share/nginx/html/lib/

EXPOSE 80

HEALTHCHECK --interval=30s --timeout=3s --start-period=5s --retries=3 \
  CMD wget -q -O /dev/null http://127.0.0.1/healthz || exit 1
