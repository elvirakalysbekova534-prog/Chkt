# Публикация проекта на GitHub

Репозиторий: **https://github.com/elvirakalysbekova534-prog/Chkt** (сейчас пустой)

> Из моей среды `git push` невозможен — нет ваших учётных данных GitHub. Ниже три способа,
> выберите любой. Первый — самый простой, без командной строки.

---

## Способ 1 — загрузить архивом через сайт GitHub (без git)

1. Скачайте файл **`Chkt_проект_для_загрузки.zip`** (в корне рабочей папки, 5,6 МБ).
2. Распакуйте его в папку на компьютере.
3. Откройте https://github.com/elvirakalysbekova534-prog/Chkt
4. Нажмите **«uploading an existing file»** (или **Add file → Upload files**).
5. Перетащите **всё содержимое распакованной папки** (не саму папку, а файлы и папки внутри:
   `index.html`, `README.md`, `.gitignore`, `docs/`, `scripts/`).
6. Внизу в поле сообщения напишите: `Проектная работа: визуализация многокритериальных задач в условиях риска`
   и нажмите **Commit changes**.

Готово — файлы в репозитории.

### Как включить живой сайт (GitHub Pages) — 1 минута

1. В репозитории: **Settings → Pages**.
2. Source: **Deploy from a branch** → Branch: **main**, папка **/ (root)** → **Save**.
3. Через 1–2 минуты сайт будет доступен по адресу:
   **https://elvirakalysbekova534-prog.github.io/Chkt/**

Сайт — один файл `index.html` без внешних зависимостей, поэтому Pages работает без настроек.

---

## Способ 2 — GitHub Desktop (без командной строки, с историей коммитов)

1. Установите https://desktop.github.com и войдите в аккаунт.
2. **File → Clone repository → URL**: `https://github.com/elvirakalysbekova534-prog/Chkt.git`
3. Скопируйте в полученную папку всё содержимое проекта (из распакованного архива), кроме папки `.git`.
4. В GitHub Desktop: Summary — `Проектная работа: визуализация многокритериальных задач`,
   **Commit to main** → **Push origin**.

---

## Способ 3 — командная строка (git + токен)

Токен: https://github.com/settings/tokens → **Generate new token (classic)** → галочка **repo** →
скопируйте токен (показывается один раз).

```bash
cd Chkt
git push -u origin main
# Логин: elvirakalysbekova534-prog
# Пароль: <вставьте токен>
```

Если папка `Chkt` ещё не инициализирована:

```bash
git init
git branch -M main
git remote add origin https://github.com/elvirakalysbekova534-prog/Chkt.git
git add -A
git commit -m "Проектная работа: визуализация многокритериальных задач в условиях риска"
git push -u origin main
```

Полезные команды после правок:

```bash
git add -A
git commit -m "Обновление"
git push
```

---

## Что должно оказаться в репозитории

```
Chkt/
├── .gitignore
├── README.md
├── DEPLOY.md
├── index.html                       ← сайт (один файл, всё встроено)
├── docs/
│   ├── ПЛАН_УЛУЧШЕНИЯ_САЙТА.md
│   ├── Пояснительная_записка_Визуализация_многокритериальных_задач.docx
│   ├── Презентация_Визуализация_многокритериальных_задач.pptx
│   ├── Расчётная_книга_многокритериальная_задача.xlsx
│   ├── figures/  (11 иллюстраций + логотип)
│   └── legacy/index_v1.html         ← архив первой версии
└── scripts/  (core.py, demo_data.py, make_figures.py, make_docx.py, make_pptx.py, make_xlsx.py)
```

## Проверка после публикации

- [ ] https://github.com/elvirakalysbekova534-prog/Chkt открывается, виден README
- [ ] `index.html` открывается из репозитория (Raw → или через Pages)
- [ ] Сайт работает: меняется матрица, ползунок α, переключаются 4 диаграммы
- [ ] (если включили Pages) https://elvirakalysbekova534-prog.github.io/Chkt/ открывается с телефона
