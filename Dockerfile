# Runs nginx as a non-root user and listens on 8080
FROM nginxinc/nginx-unprivileged:stable-alpine
COPY index.html styles.css llms.txt og-image.png favicon.svg favicon.png apple-touch-icon.png /usr/share/nginx/html/
COPY js /usr/share/nginx/html/js/
COPY vendor /usr/share/nginx/html/vendor/
EXPOSE 8080
