# Northwind Atelier

`Northwind Atelier` — это многостраничный клиентский веб-сервис на `Flask`, стилизованный под сайт сервисной компании. На страницах размещены `PDF`, `DOCX` и `PPTX` документы с сохранёнными метаданными авторов и служебных почт.

## Стек

- `Flask` с серверным рендерингом
- Кастомный `CSS` и `vanilla JS`
- Docker-образ на `Ubuntu 24.04`
- Реалистичные офисные документы с видимыми метаданными

## Запуск

```bash
git clone git@github.com:Scrocisss/vulnerable_shop.git
cd vulnerable_shop
docker compose up --build -d
```

Сервис публикуется на всех интерфейсах хоста через `0.0.0.0:8080:8080`, поэтому его можно открыть:

- локально: `http://localhost:8080`
- с другой машины: `http://<IP_СЕРВЕРА>:8080`

Если доступ нужен извне локальной сети, на хосте должны быть разрешены входящие подключения на `8080/tcp`, а роутер или облачный security group должны пропускать этот порт.

## Остановка

```bash
docker compose down
```

## Что редактировать

- Тексты, структура страниц и карточки документов: [app/data/site_content.json](/root/vulnerable_shop/app/data/site_content.json)
- Публичные документы: [storage/documents](/root/vulnerable_shop/storage/documents)
- Шаблоны: [app/templates](/root/vulnerable_shop/app/templates)
- Стили: [app/static/css/site.css](/root/vulnerable_shop/app/static/css/site.css)

`docker-compose.yml` монтирует `app/data/site_content.json`, `app/templates`, `app/static` и `storage/documents` внутрь контейнера. Поэтому правка текста, шаблонов, стилей и замена самих файлов не требует пересборки образа.

Если меняется Python-код или зависимости, нужно пересобрать контейнер:

```bash
docker compose up --build -d
```

## Перегенерация документов

Если нужно заново собрать офисные документы и повторно выставить метаданные:

```bash
python3 -m venv .venv
. .venv/bin/activate
pip install -r requirements.txt
python scripts/build_documents.py
```

Генератор создаёт:

- 9 публичных файлов
- 4 разных профиля авторов
- `PDF`, `DOCX` и `PPTX`
- различающиеся размеры файлов и отметки времени
- метаданные с именами и служебными почтами

## Проверка метаданных

Примеры:

```bash
exiftool storage/documents/continuity_escalation_playbook.pptx
exiftool storage/documents/vendor_assurance_matrix.docx
exiftool storage/documents/northwind_capability_overview.pdf
```

Ожидаемые поля: `Creator`, `Last Modified By`, `Author`, `AuthorEmail`, `ModifierEmail`, `Title`, `Subject`.
