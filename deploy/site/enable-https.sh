#!/bin/sh
# Один раз, когда DNS уже смотрит на сервер: сертификат и включение сайта в nginx.
set -e
certbot certonly --webroot -w /var/lib/medvezhonok-acme -d cvetopt.kumbuland.ru --non-interactive --keep-until-expiring
ln -sfn /etc/nginx/sites-available/cvetopt /etc/nginx/sites-enabled/cvetopt
nginx -t || { rm /etc/nginx/sites-enabled/cvetopt; exit 1; }
systemctl reload nginx
