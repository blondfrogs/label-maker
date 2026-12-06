# Runs nginx as a non-root user and listens on 8080
FROM nginxinc/nginx-unprivileged:stable-alpine
COPY index.html styles.css app.js llms.txt /usr/share/nginx/html/
COPY vendor /usr/share/nginx/html/vendor/
EXPOSE 8080
