# Plain HTTP on :80. The Caddy proxy in front terminates TLS and is the only
# thing bound to the host's ports. The stable channel rather than a version
# number, so rebuilds keep receiving nginx fixes.
#
# The site is built with pnpm before the image (pnpm build), so the image
# only copies the result.
FROM nginx:stable-alpine
RUN rm -rf /usr/share/nginx/html/*
COPY nginx.conf /etc/nginx/conf.d/default.conf
COPY dist/ /usr/share/nginx/site/
EXPOSE 80
