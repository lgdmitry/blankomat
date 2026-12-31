# Размещение на своём VPS

Для небольшой команды: один общий вход по паролю, реквизиты и шаблоны общие для всех.
Отдельных пользователей внутри программы нет. Открытую регистрацию так делать нельзя.

Документы контрагентов будут уходить на сервер. Они обрабатываются в памяти и не сохраняются,
но это персональные данные: согласуйте размещение в компании.

Ниже вместо `blankomat.example.com` подставляйте свой адрес, вместо `IP` адрес сервера.

## 1. Что купить

- **VPS:** Ubuntu 24.04, 2 vCPU, 4 ГБ памяти. При заказе добавьте свой SSH-ключ
  (создать: `ssh-keygen -t ed25519`, вставить содержимое файла `~/.ssh/id_ed25519.pub`).
- **Домен.** В его DNS-настройках создайте запись типа `A`: имя `blankomat`, значение `IP`.

## 2. Защита сервера

```sh
ssh root@IP
apt update && apt upgrade -y
apt install -y ufw unattended-upgrades
ufw allow OpenSSH
ufw allow 80/tcp
ufw allow 443/tcp
ufw enable
```

Отключите вход по паролю (только если уже вошли по ключу, без запроса пароля):

```sh
echo "PasswordAuthentication no" > /etc/ssh/sshd_config.d/00-keys-only.conf
systemctl restart ssh
```

## 3. Программы

```sh
apt install -y git python3-venv tesseract-ocr curl gpg debian-keyring debian-archive-keyring apt-transport-https
curl -1sLf 'https://dl.cloudsmith.io/public/caddy/stable/gpg.key' | gpg --dearmor -o /usr/share/keyrings/caddy-stable-archive-keyring.gpg
curl -1sLf 'https://dl.cloudsmith.io/public/caddy/stable/debian.deb.txt' > /etc/apt/sources.list.d/caddy-stable.list
apt update && apt install -y caddy
```

Языковые данные Tesseract ставить не нужно: они лежат в `tessdata/`.

## 4. Blankomat

```sh
git clone https://github.com/lgdmitry/blankomat.git /opt/blankomat
useradd --system --home-dir /opt/blankomat --shell /usr/sbin/nologin blankomat
chown -R blankomat: /opt/blankomat
cd /opt/blankomat
sudo -u blankomat python3 -m venv .venv
sudo -u blankomat .venv/bin/pip install --no-cache-dir -r requirements.txt gunicorn
```

## 5. Личные файлы

В git их нет, поэтому копируйте со своего компьютера (из папки проекта):

```sh
scp settings.json root@IP:/root/
scp -r templates_docx root@IP:/root/
scp -r templates_user root@IP:/root/        # если добавляли свои шаблоны
```

На сервере:

```sh
mv /root/settings.json /opt/blankomat/
mv /root/templates_docx/*.docx /opt/blankomat/templates_docx/
[ -d /root/templates_user ] && mv /root/templates_user /opt/blankomat/
chown -R blankomat: /opt/blankomat
chmod 600 /opt/blankomat/settings.json
```

## 6. Автозапуск

Создайте файл `/etc/systemd/system/blankomat.service`:

```ini
[Unit]
Description=Blankomat
After=network.target

[Service]
User=blankomat
WorkingDirectory=/opt/blankomat
ExecStart=/opt/blankomat/.venv/bin/gunicorn -b 127.0.0.1:8765 -w 2 --timeout 300 app:app
Restart=on-failure

[Install]
WantedBy=multi-user.target
```

```sh
systemctl daemon-reload
systemctl enable --now blankomat
systemctl status blankomat     # должно быть active (running)
```

## 7. Адрес, HTTPS и пароль

Придумайте длинный пароль и получите его хэш: `caddy hash-password`.

Замените содержимое `/etc/caddy/Caddyfile`:

```
blankomat.example.com {
    basic_auth {
        manager ХЭШ_ПАРОЛЯ
    }
    reverse_proxy 127.0.0.1:8765 {
        header_up Host 127.0.0.1:8765
    }
}
```

`manager` это логин. Строка `header_up` обязательна: без неё программа ответит 403.

```sh
systemctl reload caddy
```

Откройте `https://blankomat.example.com`: браузер спросит логин и пароль.
Сертификат Caddy получит сам, для этого DNS-запись должна уже указывать на сервер.

Если не открывается, смотрите журналы: `journalctl -u caddy -n 50` и `journalctl -u blankomat -n 50`.

## Ещё один сайт на том же сервере

Добавьте в DNS запись `A` на тот же `IP`, а в `Caddyfile` отдельный блок:

```
example.org {
    root * /var/www/example
    file_server
}
```

Затем `systemctl reload caddy`.

## Обновление

```sh
cd /opt/blankomat
sudo -u blankomat git pull
sudo -u blankomat .venv/bin/pip install --no-cache-dir -r requirements.txt
systemctl restart blankomat
```

## Резервная копия

Сохраняйте у себя то, чего нет в git:

```sh
scp -r root@IP:/opt/blankomat/settings.json root@IP:/opt/blankomat/templates_docx root@IP:/opt/blankomat/templates_user .
```
