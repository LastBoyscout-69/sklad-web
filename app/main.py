# Импорт стандартных и сторонних библиотек, необходимых для работы приложения.
# Главный модуль веб-приложения складского учёта на FastAPI.
# Здесь находятся настройки приложения и HTTP-маршруты; модели данных описаны отдельно в app/models.py.
import os
from dotenv import load_dotenv

load_dotenv()
from contextlib import asynccontextmanager
from datetime import datetime
from fastapi import FastAPI, Request, Depends, Form, HTTPException
from fastapi.responses import RedirectResponse, HTMLResponse
from fastapi.templating import Jinja2Templates
from starlette.middleware.sessions import SessionMiddleware
from openpyxl import load_workbook, Workbook
from fastapi import UploadFile, File
from sqlalchemy import select, func, or_, text
from sqlalchemy.orm import Session
from .database import Base, engine, get_db, SessionLocal
from .models import User, Item, ItemCategory, Location, Stock, Movement, Rack, Section, Level
from .security import hash_password, verify_password

templates = Jinja2Templates(directory="app/templates")

# Запускает подготовку приложения: создаёт таблицы, добавляет недостающее поле locations.level_id и при необходимости создаёт администратора.


@asynccontextmanager
async def lifespan(app: FastAPI):
    # Создаём таблицы базы данных, если их ещё нет.
    Base.metadata.create_all(bind=engine)

    # Добавляем необходимые поля в таблицы.
    with engine.begin() as conn:

        # Добавляем поле категории в таблицу товаров.
        conn.execute(text("""
            ALTER TABLE items
            ADD COLUMN IF NOT EXISTS category_id INTEGER
            REFERENCES item_categories(id)
            ON DELETE SET NULL
        """))

        # Добавляем поле level_id в таблицу locations.
        conn.execute(text("""
            ALTER TABLE locations
            ADD COLUMN IF NOT EXISTS level_id INTEGER
            REFERENCES levels(id) ON DELETE RESTRICT
        """))

        # Добавляем настройку смешанного хранения ячеек.
        conn.execute(text("""
            ALTER TABLE locations
            ADD COLUMN IF NOT EXISTS allow_mixed BOOLEAN NOT NULL DEFAULT FALSE
        """))

        # Добавляем адрес отправления и назначения в историю движений.
        conn.execute(text("""
            ALTER TABLE movements
                ADD COLUMN IF NOT EXISTS from_location_id INTEGER
                    REFERENCES locations(id),
                ADD COLUMN IF NOT EXISTS to_location_id INTEGER
                    REFERENCES locations(id)
        """))

        # Добавляем индивидуальные разрешения пользователей.
        conn.execute(text("""
            ALTER TABLE users
                ADD COLUMN IF NOT EXISTS can_view_items BOOLEAN NOT NULL DEFAULT TRUE,
                ADD COLUMN IF NOT EXISTS can_add_items BOOLEAN NOT NULL DEFAULT FALSE,
                ADD COLUMN IF NOT EXISTS can_edit_items BOOLEAN NOT NULL DEFAULT FALSE,

                ADD COLUMN IF NOT EXISTS can_view_structure BOOLEAN NOT NULL DEFAULT TRUE,
                ADD COLUMN IF NOT EXISTS can_create_locations BOOLEAN NOT NULL DEFAULT FALSE,
                ADD COLUMN IF NOT EXISTS can_view_addresses BOOLEAN NOT NULL DEFAULT TRUE,

                ADD COLUMN IF NOT EXISTS can_view_stock BOOLEAN NOT NULL DEFAULT TRUE,
                ADD COLUMN IF NOT EXISTS can_receive BOOLEAN NOT NULL DEFAULT FALSE,
                ADD COLUMN IF NOT EXISTS can_ship BOOLEAN NOT NULL DEFAULT FALSE,
                ADD COLUMN IF NOT EXISTS can_view_history BOOLEAN NOT NULL DEFAULT TRUE,

                ADD COLUMN IF NOT EXISTS can_import_items BOOLEAN NOT NULL DEFAULT FALSE,
                ADD COLUMN IF NOT EXISTS can_import_locations BOOLEAN NOT NULL DEFAULT FALSE,
                ADD COLUMN IF NOT EXISTS can_import_stock BOOLEAN NOT NULL DEFAULT FALSE,

                ADD COLUMN IF NOT EXISTS can_manage_users BOOLEAN NOT NULL DEFAULT FALSE,
                ADD COLUMN IF NOT EXISTS can_transfer BOOLEAN NOT NULL DEFAULT FALSE
        """))

    # Создаём начальные записи.
    with SessionLocal() as db:

        # Создаём администратора, если его ещё нет.
        admin_login = os.getenv("ADMIN_LOGIN", "admin")
        admin_password = os.getenv("ADMIN_PASSWORD")

        if not admin_password:
            raise RuntimeError("Не задан ADMIN_PASSWORD в переменных окружения")

        if not db.scalar(
            select(User).where(User.username == admin_login)
        ):
            db.add(
                User(
                    username=admin_login,
                    password_hash=hash_password(admin_password),
                    role="admin"
                )
            )

        # Создаём виртуальную ячейку 9999,
        # если её ещё нет.
        reception_location = db.scalar(
            select(Location).where(Location.code == "9999")
        )

        if not reception_location:
            db.add(
                Location(
                    code="9999",
                    level_id=None,
                    allow_mixed=True
                )
            )
        else:
            # Для ячейки 9999 разрешаем смешанное хранение.
            reception_location.allow_mixed = True

        # Сохраняем начальные записи.
        db.commit()

    # Запускаем приложение.
    yield



app = FastAPI(title="Складской учёт", lifespan=lifespan)

# Подключает поддержку пользовательских сессий.
app.add_middleware(
    SessionMiddleware,
    secret_key=os.environ["SECRET_KEY"],
    same_site="lax",
    https_only=False,
)

# Находит пользователя по идентификатору из сессии и возвращает его, только если учётная запись активна.
def current_user(request: Request, db: Session):
    user_id = request.session.get("user_id")
    if not user_id:
        return None
    user = db.get(User, user_id)
    return user if user and user.is_active else None

# Формирует общий контекст и возвращает HTML-шаблон. В текущих маршрутах эта вспомогательная функция может не использоваться.
def page(request, name, context=None, status_code=200):
    data = {"request": request, "user": None}
    if context:
        data.update(context)
    return templates.TemplateResponse(name, data, status_code=status_code)

# Проверяет, есть ли у пользователя необходимое разрешение.
# Администратор имеет полный доступ ко всем разделам.
def has_permission(user, permission):
    if not user:
        return False

    if user.role == "admin":
        return True

    return bool(getattr(user, permission, False))

# Проверяет доступность приложения; возвращает короткий ответ для проверки состояния сервера.
@app.get("/health")
def health():
    return {"status": "ok"}

# Открывает главную панель: проверяет авторизацию и загружает сводные показатели склада.

# Открывает главную панель и показывает сводные показатели склада.
@app.get("/", response_class=HTMLResponse)
def home(request: Request, db: Session = Depends(get_db)):
    # Проверяем авторизацию.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем право на просмотр остатков.
    can_view_stock = has_permission(user, "can_view_stock")

    # Загружаем остатки только пользователям с соответствующим правом.
    if can_view_stock:
        stock_rows = db.scalars(
            select(Stock)
            .order_by(Stock.id.desc())
            .limit(12)
        ).all()

        stock_lines = db.scalar(
            select(func.count(Stock.id)).where(Stock.qty > 0)
        ) or 0
    else:
        stock_rows = []
        stock_lines = 0

    # Формируем общие показатели склада.
    counts = {
        "items": db.scalar(select(func.count(Item.id))) or 0,
        "locations": db.scalar(select(func.count(Location.id))) or 0,
        "stock_lines": stock_lines,
    }

    # Передаём данные главной странице.
    return templates.TemplateResponse(
        "dashboard.html",
        {
            "request": request,
            "user": user,
            "counts": counts,
            "stock_rows": stock_rows
        }
    )


# Показывает список номенклатуры; при наличии поисковой строки фильтрует товары по артикулу и названию.
# Открывает список номенклатуры и выполняет поиск по артикулу или названию.



@app.get("/items", response_class=HTMLResponse)
def items_page(
    request: Request,
    q: str = "",
    category_id: int = None,
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем разрешение на просмотр номенклатуры.
    if not has_permission(user, "can_view_items"):
        raise HTTPException(status_code=403, detail="Нет доступа к номенклатуре")

    # Получаем корневые категории.
    categories = db.scalars(
        select(ItemCategory)
        .where(ItemCategory.parent_id.is_(None))
        .order_by(ItemCategory.name)
    ).all()

    # Определяем категории, которые нужно автоматически раскрыть.
    expanded_category_ids = set()

    if category_id is not None:
        current_id = category_id

        while current_id is not None:
            parent_id = db.scalar(
                select(ItemCategory.parent_id)
                .where(ItemCategory.id == current_id)
            )

            if parent_id is None:
                break

            expanded_category_ids.add(parent_id)
            current_id = parent_id

        
                # Проверяем, существует ли выбранная категория.
        selected_category = db.get(ItemCategory, category_id)

        if selected_category is None:
            category_id = None
            expanded_category_ids.clear()
        else:
            # Если у выбранной категории есть подкатегории,
            # автоматически раскрываем её.
            has_children = db.scalar(
                select(ItemCategory.id)
                .where(ItemCategory.parent_id == category_id)
                .limit(1)
            )

            if has_children:
                expanded_category_ids.add(category_id)

    # Формируем запрос к товарам.
    stmt = select(Item).order_by(Item.sku)

    # Если выбрана категория, учитываем также все её подкатегории.
    if category_id is not None:
        category_ids = set()

        def collect_category_ids(current_id):
            if current_id in category_ids:
                return

            category_ids.add(current_id)

            child_ids = db.scalars(
                select(ItemCategory.id)
                .where(ItemCategory.parent_id == current_id)
            ).all()

            for child_id in child_ids:
                collect_category_ids(child_id)

        collect_category_ids(category_id)

        stmt = stmt.where(Item.category_id.in_(category_ids))

    # Если введён поисковый запрос, ищем по артикулу и названию.
    if q.strip():
        pattern = f"%{q.strip()}%"
        stmt = stmt.where(
            or_(
                Item.sku.ilike(pattern),
                Item.name.ilike(pattern)
            )
        )

    # Получаем не более 500 записей.
    items = db.scalars(stmt.limit(500)).all()

    # Передаём данные в HTML-шаблон.
    return templates.TemplateResponse(
        "items.html",
        {
            "request": request,
            "user": user,
            "items": items,
            "q": q,
            "categories": categories,
            "selected_category_id": category_id,
            "expanded_category_ids": expanded_category_ids
        }
    )



# ============================================================
# Управление категориями номенклатуры
# ============================================================

@app.post("/categories/create")
def create_category(
    request: Request,
    name: str = Form(...),
    parent_id: str = Form(""),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_edit_items"):
        raise HTTPException(status_code=403, detail="Нет доступа")

    name = name.strip()

    if not name:
        raise HTTPException(status_code=400, detail="Введите название категории")

    parent = None

    if parent_id.strip():
        parent_id_value = int(parent_id)
        parent = db.get(ItemCategory, parent_id_value)

        if not parent:
            raise HTTPException(status_code=404, detail="Родительская категория не найдена")

    category = ItemCategory(
        name=name,
        parent_id=parent.id if parent else None
    )

    db.add(category)
    db.commit()

    return RedirectResponse("/items", status_code=303)


@app.post("/categories/{category_id}/rename")
def rename_category(
    category_id: int,
    request: Request,
    name: str = Form(...),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_edit_items"):
        raise HTTPException(status_code=403, detail="Нет доступа")

    category = db.get(ItemCategory, category_id)

    if not category:
        raise HTTPException(status_code=404, detail="Категория не найдена")

    name = name.strip()

    if not name:
        raise HTTPException(status_code=400, detail="Введите название категории")

    category.name = name
    db.commit()

    return RedirectResponse("/items", status_code=303)


@app.post("/categories/{category_id}/delete")
def delete_category(
    category_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_edit_items"):
        raise HTTPException(status_code=403, detail="Нет доступа")

    category = db.get(ItemCategory, category_id)

    if not category:
        raise HTTPException(status_code=404, detail="Категория не найдена")

    if category.children:
        raise HTTPException(
            status_code=400,
            detail="Сначала удалите или переместите подкатегории"
        )

    if category.items:
        raise HTTPException(
            status_code=400,
            detail="Сначала переместите товары из этой категории"
        )

    db.delete(category)
    db.commit()

    return RedirectResponse("/items", status_code=303)



# Открывает страницу управления пользователями.
# Доступ разрешён только администраторам и пользователям с соответствующим правом.
@app.get("/users", response_class=HTMLResponse)
def users_page(
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_manage_users"):
        raise HTTPException(status_code=403, detail="Недостаточно прав")

    users = db.scalars(
        select(User).order_by(User.username)
    ).all()

    return templates.TemplateResponse(
        "users.html",
        {
            "request": request,
            "user": user,
            "users": users
        }
    )

# Создаёт нового пользователя склада.
# Пароль сохраняется в виде хеша, а разрешения берутся из формы.
@app.post("/users/create")
def create_user(
    request: Request,
    username: str = Form(...),
    password: str = Form(...),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_manage_users"):
        raise HTTPException(status_code=403, detail="Недостаточно прав")

    username = username.strip()

    if not username or len(username) > 80:
        raise HTTPException(status_code=400, detail="Логин должен содержать от 1 до 80 символов")

    if len(password) < 4:
        raise HTTPException(status_code=400, detail="Пароль должен содержать минимум 4 символа")

    existing_user = db.scalar(
        select(User).where(User.username == username)
    )

    if existing_user:
        raise HTTPException(status_code=400, detail="Пользователь с таким логином уже существует")

    new_user = User(
        username=username,
        password_hash=hash_password(password),
        role="warehouse",
        is_active=True
    )

    db.add(new_user)
    db.commit()

    return RedirectResponse("/users", status_code=303)


# Изменяет разрешения и активность существующего пользователя.

@app.post("/users/{user_id}/update")
async def update_user(
    user_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_manage_users"):
        raise HTTPException(status_code=403, detail="Недостаточно прав")

    # Находим пользователя, права которого изменяем.
    target_user = db.get(User, user_id)

    if not target_user:
        raise HTTPException(status_code=404, detail="Пользователь не найден")

    # Список всех настраиваемых разрешений.
        # Список всех настраиваемых разрешений.
    permissions = [
        "can_view_items",
        "can_add_items",
        "can_edit_items",
        "can_view_structure",
        "can_create_locations",
        "can_view_addresses",
        "can_view_stock",
        "can_receive",
        "can_ship",
        "can_transfer",
        "can_view_history",
        "can_import_items",
        "can_import_locations",
        "can_import_stock",
        "can_manage_users"
    ]

    # Получаем данные формы.
    form_data = await request.form()

    # Сохраняем состояние каждого флажка.
    for permission in permissions:
        setattr(
            target_user,
            permission,
            permission in form_data
        )

    # Сохраняем статус активности.
    target_user.is_active = "is_active" in form_data

    db.commit()

    return RedirectResponse("/users", status_code=303)

# ============================================================
# Страница импорта и экспорта
# ============================================================


# Открывает страницу импорта и экспорта.

@app.get("/import-export", response_class=HTMLResponse)
def import_export_page(
    request: Request,
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию пользователя.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем, есть ли хотя бы одно доступное действие импорта.
    can_open_import = (
        has_permission(user, "can_import_items")
        or has_permission(user, "can_import_locations")
        or has_permission(user, "can_import_stock")
        or user.role == "admin"
    )

    if not can_open_import:
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к импорту и экспорту"
        )

    # Открываем страницу импорта и экспорта.
    return templates.TemplateResponse(
        "import_export.html",
        {
            "request": request,
            "user": user
        }
    )






# ============================================================
# Импорт номенклатуры из Excel
# ============================================================

@app.post("/import/items", response_class=HTMLResponse)
def import_items(
    request: Request,
    file: UploadFile = File(...),
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

            # Проверяем авторизацию.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем разрешение на импорт номенклатуры.
    if not has_permission(user, "can_import_items"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к импорту номенклатуры"
        )

    # Проверяем расширение файла.
    if not file.filename or not file.filename.lower().endswith(".xlsx"):
        return templates.TemplateResponse(
            "import_export.html",
            {
                "request": request,
                "user": user,
                "result": "Ошибка: загрузите файл Excel с расширением .xlsx"
            }
        )

    try:
        # Открываем Excel-файл.
        workbook = load_workbook(
            file.file,
            read_only=True,
            data_only=True
        )
        sheet = workbook.active

        # Проверяем заголовки Excel.
        headers = next(
            sheet.iter_rows(
                min_row=1,
                max_row=1,
                max_col=3,
                values_only=True
            ),
            ()
        )

        headers = [
            str(value).strip() if value is not None else ""
            for value in headers
        ]

        if headers != ["Артикул", "Наименование", "Штрихкод"]:
            workbook.close()

            return templates.TemplateResponse(
                "import_export.html",
                {
                    "request": request,
                    "user": user,
                    "result": (
                        "Ошибка: первая строка должна содержать столбцы: "
                        "Артикул, Наименование, Штрихкод"
                    )
                }
            )

        # Список данных из Excel.
        rows_data = []

        # Множества для проверки повторов.
        seen_skus = set()
        seen_barcodes = {}

        # Счётчик повторных артикулов.
        skipped = 0

        # Список ошибок.
        errors = []

        # Читаем строки Excel.
        for row_number, row in enumerate(
            sheet.iter_rows(
                min_row=2,
                max_col=3,
                values_only=True
            ),
            start=2
        ):
            sku = str(row[0]).strip() if row[0] is not None else ""
            name = str(row[1]).strip() if row[1] is not None else ""
            barcode = str(row[2]).strip() if row[2] is not None else ""

            # Пропускаем пустые строки.
            if not sku and not name and not barcode:
                continue

            # Проверяем обязательные поля.
            if not sku or not name:
                errors.append(
                    f"Строка {row_number}: не заполнен артикул или наименование"
                )
                continue

            # Проверяем длину полей.
            if len(sku) > 100 or len(name) > 300 or len(barcode) > 100:
                errors.append(
                    f"Строка {row_number}: превышена допустимая длина поля"
                )
                continue

            # Проверяем повторение артикула в файле.
            if sku in seen_skus:
                skipped += 1
                continue

            seen_skus.add(sku)

            # Проверяем повторение штрихкода в файле.
            if barcode:
                if barcode in seen_barcodes:
                    errors.append(
                        f"Строка {row_number}: штрихкод "
                        f"{barcode} уже указан для артикула "
                        f"{seen_barcodes[barcode]}"
                    )
                    continue

                seen_barcodes[barcode] = sku

            # Сохраняем строку для дальнейшей обработки.
            rows_data.append({
                "sku": sku,
                "name": name,
                "barcode": barcode
            })

        workbook.close()

        # Если есть ошибки — отменяем импорт.
        if errors:
            result = (
                "Импорт отменён. Обнаружены ошибки:\n"
                + "\n".join(errors[:20])
            )

        else:
            # Получаем существующие товары из базы.
            skus = [row["sku"] for row in rows_data]

            existing_items = []

            if skus:
                existing_items = db.scalars(
                    select(Item).where(Item.sku.in_(skus))
                ).all()

            # Создаём словарь: артикул -> товар.
            existing_by_sku = {
                item.sku: item
                for item in existing_items
            }

            # Получаем штрихкоды, которые уже есть в базе.
            barcodes = [
                row["barcode"]
                for row in rows_data
                if row["barcode"]
            ]

            barcode_owners = {}

            if barcodes:
                existing_barcodes = db.scalars(
                    select(Item).where(Item.barcode.in_(barcodes))
                ).all()

                barcode_owners = {
                    item.barcode: item.sku
                    for item in existing_barcodes
                }

            # Проверяем, не занят ли штрихкод другим товаром.
            for row in rows_data:
                barcode = row["barcode"]
                sku = row["sku"]

                if barcode and barcode in barcode_owners:
                    owner_sku = barcode_owners[barcode]

                    if owner_sku != sku:
                        errors.append(
                            f"Артикул {sku}: штрихкод {barcode} "
                            f"уже принадлежит артикулу {owner_sku}"
                        )

            # При наличии ошибок ничего не сохраняем.
            if errors:
                result = (
                    "Импорт отменён. Обнаружены ошибки:\n"
                    + "\n".join(errors[:20])
                )

            else:
                # Счётчики результатов.
                added = 0
                updated = 0

                # Обрабатываем товары из Excel.
                for row in rows_data:
                    sku = row["sku"]
                    name = row["name"]
                    barcode = row["barcode"]

                    existing_item = existing_by_sku.get(sku)

                    if existing_item:
                        # Обновляем только непустой штрихкод.
                        # Артикул и наименование не меняем.
                        if barcode and existing_item.barcode != barcode:
                            existing_item.barcode = barcode
                            updated += 1

                    else:
                        # Добавляем новый товар.
                        db.add(
                            Item(
                                sku=sku,
                                name=name,
                                barcode=barcode or None
                            )
                        )
                        added += 1

                # Сохраняем изменения.
                db.commit()

                # Формируем результат импорта.
                result = (
                    f"Импорт завершён.\n"
                    f"Добавлено новых товаров: {added}.\n"
                    f"Обновлено штрихкодов: {updated}.\n"
                    f"Пропущено повторных артикулов в файле: {skipped}."
                )

    except Exception as error:
        db.rollback()
        result = f"Ошибка импорта: {type(error).__name__}: {error}"

    finally:
        file.file.close()

    return templates.TemplateResponse(
        "import_export.html",
        {
            "request": request,
            "user": user,
            "result": result
        }
    )





# ============================================================
# Импорт структуры склада из Excel
# ============================================================

@app.post("/import/locations", response_class=HTMLResponse)
def import_locations(
    request: Request,
    file: UploadFile = File(...),
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем разрешение на импорт структуры ячеек.
    if not has_permission(user, "can_import_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к импорту структуры ячеек"
        )

    workbook = None

    try:
        # Проверяем расширение файла.
        if not file.filename or not file.filename.lower().endswith(".xlsx"):
            raise ValueError(
                "Загрузите файл Excel с расширением .xlsx"
            )

        # Открываем Excel-файл.
        workbook = load_workbook(
            file.file,
            read_only=True,
            data_only=True
        )

        sheet = workbook.active

        # Безопасно читаем первую строку с заголовками.
        header_row = next(
            sheet.iter_rows(
                min_row=1,
                max_row=1,
                max_col=4,
                values_only=True
            ),
            None
        )

        if not header_row:
            raise ValueError("Excel-файл пустой")

        headers = [
            str(value).strip() if value is not None else ""
            for value in header_row
        ]

        if headers != ["Стеллаж", "Секция", "Уровень", "Ячейка"]:
            raise ValueError(
                "Первая строка должна содержать столбцы: "
                "Стеллаж, Секция, Уровень, Ячейка"
            )

        # Сначала проверяем весь файл.
        rows = []
        errors = []

        for row_number, row in enumerate(
            sheet.iter_rows(
                min_row=2,
                max_col=4,
                values_only=True
            ),
            start=2
        ):
            # Пропускаем полностью пустые строки.
            if not any(value is not None for value in row):
                continue

            try:
                numbers = []

                for value in row:
                    if value is None or isinstance(value, bool):
                        raise ValueError

                    number = float(value)

                    if not number.is_integer():
                        raise ValueError

                    numbers.append(int(number))

                rack_number, section_number, level_number, cell_number = numbers

                if not all(1 <= value <= 999 for value in numbers):
                    raise ValueError

                rows.append(numbers)

            except (ValueError, TypeError, OverflowError):
                errors.append(
                    f"Строка {row_number}: нужны целые числа от 1 до 999"
                )

        # Если есть ошибки, ничего не записываем.
        if errors:
            result = (
                "Импорт отменён. Обнаружены ошибки:\n"
                + "\n".join(errors[:20])
            )

        elif not rows:
            result = "Импорт отменён: в файле нет данных для загрузки."

        else:
            # Убираем повторяющиеся строки.
            unique_rows = list(dict.fromkeys(
                tuple(row) for row in rows
            ))

            created_racks = 0
            created_sections = 0
            created_levels = 0
            created_cells = 0

            # Получаем существующие адреса.
            existing_codes = set(
                db.scalars(
                    select(Location.code)
                ).all()
            )

            # Создаём недостающие элементы структуры.
            for (
                rack_number,
                section_number,
                level_number,
                cell_number
            ) in unique_rows:

                # Ищем стеллаж.
                rack = db.scalar(
                    select(Rack).where(
                        Rack.number == rack_number
                    )
                )

                if not rack:
                    rack = Rack(
                        number=rack_number,
                        name=f"{rack_number:02d}"
                    )
                    db.add(rack)
                    db.flush()
                    created_racks += 1

                # Ищем секцию.
                section = db.scalar(
                    select(Section).where(
                        Section.rack_id == rack.id,
                        Section.number == section_number
                    )
                )

                if not section:
                    section = Section(
                        rack_id=rack.id,
                        number=section_number
                    )
                    db.add(section)
                    db.flush()
                    created_sections += 1

                # Ищем уровень.
                level = db.scalar(
                    select(Level).where(
                        Level.section_id == section.id,
                        Level.number == level_number
                    )
                )

                if not level:
                    level = Level(
                        section_id=section.id,
                        number=level_number
                    )
                    db.add(level)
                    db.flush()
                    created_levels += 1

                # Формируем полный адрес ячейки.
                code = (
                    f"{rack_number:02d}-"
                    f"{section_number:02d}-"
                    f"{level_number:02d}-"
                    f"{cell_number}"
                )

                # Создаём только отсутствующие ячейки.
                if code not in existing_codes:
                    db.add(
                        Location(
                            code=code,
                            level_id=level.id
                        )
                    )

                    existing_codes.add(code)
                    created_cells += 1

            # Сохраняем весь импорт одной транзакцией.
            db.commit()

            result = (
                "Импорт структуры завершён.\n"
                f"Стеллажей добавлено: {created_racks}.\n"
                f"Секций добавлено: {created_sections}.\n"
                f"Уровней добавлено: {created_levels}.\n"
                f"Ячеек добавлено: {created_cells}."
            )

    except Exception as error:
        db.rollback()
        result = f"Ошибка импорта: {error}"

    finally:
        if workbook is not None:
            workbook.close()

        file.file.close()

    return templates.TemplateResponse(
        "import_export.html",
        {
            "request": request,
            "user": user,
            "result": result
        }
    )



# ============================================================
# Импорт остатков из Excel
# ============================================================


@app.post("/import/stock", response_class=HTMLResponse)
def import_stock(
    request: Request,
    file: UploadFile = File(...),
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию.
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

# Проверяем право на импорт остатков.
    if not has_permission(user, "can_import_stock"):
        raise HTTPException(
            status_code=403,
            detail="Недостаточно прав для импорта остатков"
        )

    result = ""

    try:
        # Проверяем расширение файла.
        if not file.filename or not file.filename.lower().endswith(".xlsx"):
            raise ValueError("Нужен файл Excel с расширением .xlsx.")

        # Открываем Excel.
        workbook = load_workbook(file.file, data_only=True)
        sheet = workbook.active

        # Читаем заголовки.
        headers = [
            str(cell.value).strip() if cell.value is not None else ""
            for cell in sheet[1]
        ]

        required_headers = [
            "Артикул",
            "Наименование",
            "Адрес",
            "Количество"
        ]

        if headers != required_headers:
            raise ValueError(
                "Неверные заголовки Excel. "
                "Нужны: Артикул, Наименование, Адрес, Количество."
            )

        # Получаем все строки файла.
        rows_data = []

        for row_number, row in enumerate(
            sheet.iter_rows(min_row=2, max_col=4, values_only=True),
            start=2
        ):
            sku = str(row[0]).strip() if row[0] is not None else ""
            name = str(row[1]).strip() if row[1] is not None else ""
            address = str(row[2]).strip() if row[2] is not None else ""

            # Полностью пустые строки пропускаем.
            if not sku and not name and not address and row[3] is None:
                continue

            if not sku:
                raise ValueError(
                    f"Строка {row_number}: не указан артикул."
                )

            if not name:
                raise ValueError(
                    f"Строка {row_number}: не указано наименование."
                )

            if not address:
                raise ValueError(
                    f"Строка {row_number}: не указан адрес."
                )

            if row[3] is None:
                raise ValueError(
                    f"Строка {row_number}: не указано количество."
                )

            try:
                qty_text = str(row[3]).strip().replace(",", ".")
                qty = float(qty_text)
            except (ValueError, TypeError):
                raise ValueError(
                    f"Строка {row_number}: неверное количество."
                )

            if qty <= 0:
                raise ValueError(
                    f"Строка {row_number}: количество должно быть больше нуля."
                )

            rows_data.append({
                "row_number": row_number,
                "sku": sku,
                "name": name,
                "address": address,
                "qty": qty
            })

        if not rows_data:
            raise ValueError("В Excel нет данных для импорта.")

        # Запоминаем товары, указанные для каждого адреса.
        used_addresses = {}

        # Проверяем товары и адреса.
        for data in rows_data:
            item = db.scalar(
                select(Item).where(Item.sku == data["sku"])
            )

            if not item:
                raise ValueError(
                    f"Строка {data['row_number']}: "
                    f"артикул {data['sku']} не найден в номенклатуре."
                )

            location = db.scalar(
                select(Location)
                .where(Location.code == data["address"])
                .with_for_update()
            )

            if not location:
                raise ValueError(
                    f"Строка {data['row_number']}: "
                    f"адрес {data['address']} не найден."
                )

            # 9999 всегда разрешает смешанное хранение.
            allow_mixed = (
                location.allow_mixed or location.code == "9999"
            )

            # Проверяем повторение адреса в Excel.
            address_items = used_addresses.setdefault(
                location.id, set()
            )

            if item.id in address_items:
                raise ValueError(
                    f"Строка {data['row_number']}: "
                    f"товар {data['sku']} повторяется для адреса "
                    f"{data['address']}."
                )

            if address_items and not allow_mixed:
                raise ValueError(
                    f"Строка {data['row_number']}: "
                    f"обычная ячейка {data['address']} "
                    f"указана для нескольких товаров."
                )

            address_items.add(item.id)

            # Проверяем существующие остатки.
            if not allow_mixed:
                occupied = db.scalar(
                    select(Stock)
                    .where(
                        Stock.location_id == location.id,
                        Stock.qty > 0
                    )
                    .with_for_update()
                )

                if occupied:
                    raise ValueError(
                        f"Строка {data['row_number']}: "
                        f"ячейка {data['address']} уже занята."
                    )

            # Ищем остаток именно этого товара в этой ячейке.
            existing_stock = db.scalar(
                select(Stock)
                .where(
                    Stock.item_id == item.id,
                    Stock.location_id == location.id
                )
                .with_for_update()
            )

            data["item_id"] = item.id
            data["location_id"] = location.id
            data["existing_stock"] = existing_stock

        # Записываем остатки только после проверки всех строк.
        for data in rows_data:
            existing_stock = data["existing_stock"]

            if existing_stock:
                existing_stock.qty += data["qty"]
            else:
                db.add(
                    Stock(
                        item_id=data["item_id"],
                        location_id=data["location_id"],
                        qty=data["qty"]
                    )
                )

            # Записываем движение товара.
            db.add(
                Movement(
                    item_id=data["item_id"],
                    location_id=data["location_id"],
                    from_location_id=None,
                    to_location_id=data["location_id"],
                    qty=data["qty"],
                    kind="in",
                    user_id=user.id
                )
            )

        # Сохраняем весь импорт одной транзакцией.
        db.commit()

        result = (
            "Импорт остатков завершён.\n"
            f"Добавлено позиций: {len(rows_data)}."
        )

    except Exception as error:
        db.rollback()
        result = f"Импорт отменён. {type(error).__name__}: {error}"

    finally:
        if "workbook" in locals():
            workbook.close()
        file.file.close()

    return templates.TemplateResponse(
        "import_export.html",
        {
            "request": request,
            "user": user,
            "result": result
        }
    )



# Создаёт новую позицию номенклатуры после проверки обязательных полей и уникальности артикула.


# Создаёт новую номенклатуру.

@app.post("/items")
def create_item(
    request: Request,
    sku: str = Form(...),
    name: str = Form(...),
    barcode: str = Form(""),
    category_id: str = Form(""),
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию пользователя.
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем право на добавление номенклатуры.
    if not has_permission(user, "can_add_items"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к добавлению номенклатуры"
        )

    # Убираем лишние пробелы.
    sku = sku.strip()
    name = name.strip()
    barcode = barcode.strip() or None

    # Проверяем обязательные поля.
    if not sku or not name:
        raise HTTPException(400, "Укажите артикул и наименование")

    # Преобразуем категорию в число или None.
    category_id_value = int(category_id) if category_id.strip() else None

    # Проверяем существование выбранной категории.
    if category_id_value is not None:
        category = db.get(ItemCategory, category_id_value)

        if not category:
            raise HTTPException(400, "Выбранная категория не найдена")

    # Проверяем уникальность артикула.
    existing = db.scalar(select(Item).where(Item.sku == sku))
    if existing:
        raise HTTPException(400, "Товар с таким артикулом уже существует")

    # Проверяем уникальность штрихкода.
    if barcode:
        existing_barcode = db.scalar(
            select(Item).where(Item.barcode == barcode)
        )
        if existing_barcode:
            raise HTTPException(400, "Такой штрихкод уже используется")

    # Создаём товар.
    db.add(Item(
        sku=sku,
        name=name,
        barcode=barcode,
        category_id=category_id_value
    ))
    db.commit()

    return RedirectResponse("/items", status_code=303)



# Обновляет артикул, наименование и штрихкод существующего товара.

@app.post("/items/{item_id}/edit")
def edit_item(
    item_id: int,
    request: Request,
    sku: str = Form(...),
    name: str = Form(...),
    barcode: str = Form(""),
    category_id: str = Form(""),
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию пользователя.
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем право на редактирование номенклатуры.
    if not has_permission(user, "can_edit_items"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к редактированию номенклатуры"
        )

    # Убираем лишние пробелы.
    sku = sku.strip()
    name = name.strip()
    barcode = barcode.strip() or None

    # Проверяем обязательные поля.
    if not sku or not name:
        raise HTTPException(400, "Укажите артикул и наименование")

    # Находим товар.
    item = db.get(Item, item_id)
    if not item:
        raise HTTPException(404, "Товар не найден")

    # Преобразуем категорию в число или None.
    category_id_value = int(category_id) if category_id.strip() else None

    # Проверяем существование выбранной категории.
    if category_id_value is not None:
        category = db.get(ItemCategory, category_id_value)

        if not category:
            raise HTTPException(400, "Выбранная категория не найдена")

    # Проверяем, не занят ли артикул другим товаром.
    existing = db.scalar(
        select(Item).where(
            Item.sku == sku,
            Item.id != item_id
        )
    )

    if existing:
        raise HTTPException(400, "Такой артикул уже используется")

    # Проверяем, не занят ли штрихкод другим товаром.
    if barcode:
        existing_barcode = db.scalar(
            select(Item).where(
                Item.barcode == barcode,
                Item.id != item_id
            )
        )

        if existing_barcode:
            raise HTTPException(400, "Такой штрихкод уже используется")

    # Сохраняем изменения.
    item.sku = sku
    item.name = name
    item.barcode = barcode
    item.category_id = category_id_value

    db.commit()

    return RedirectResponse("/items", status_code=303)



# Создаёт стеллаж и заданное количество секций внутри него.
@app.post("/racks/create")
def create_rack(
    request: Request,
    number: int = Form(...),
    sections_count: int = Form(10),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

        # Проверяем разрешение на создание структуры склада.
    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к созданию ячеек"
        )

    if number < 1 or sections_count < 1:
        raise HTTPException(400, "Номер и количество секций должны быть больше нуля")

    existing = db.scalar(
        select(Rack).where(Rack.number == number)
    )
    if existing:
        raise HTTPException(400, "Стеллаж с таким номером уже существует")

    rack = Rack(number=number, name=f"{number:02d}")
    db.add(rack)
    db.flush()

    for section_number in range(1, sections_count + 1):
        db.add(Section(rack_id=rack.id, number=section_number))

    db.commit()

    return RedirectResponse("/locations", status_code=303)
# Создаёт недостающие уровни в выбранной секции, не дублируя уже существующие номера.
@app.post("/sections/{section_id}/levels/create")
def create_levels(
    section_id: int,
    request: Request,
    levels_count: int = Form(...),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

        # Проверяем разрешение на создание уровней и ячеек.
    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к созданию ячеек"
        )

    if levels_count < 1:
        raise HTTPException(400, "Количество уровней должно быть больше нуля")

    section = db.get(Section, section_id)
    if not section:
        raise HTTPException(404, "Секция не найдена")

    existing_numbers = set(
        db.scalars(
            select(Level.number).where(Level.section_id == section_id)
        ).all()
    )

    for number in range(1, levels_count + 1):
        if number not in existing_numbers:
            db.add(Level(section_id=section_id, number=number))

    db.commit()

    return RedirectResponse("/locations", status_code=303)

# Создаёт ячейки выбранного уровня с адресами вида стеллаж-секция-уровень-ячейка.
@app.post("/levels/{level_id}/locations/create")
def create_level_locations(
    level_id: int,
    request: Request,
    cells_count: int = Form(...),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

        # Проверяем разрешение на создание ячеек.
    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к созданию ячеек"
        )

    if cells_count < 1:
        raise HTTPException(400, "Количество ячеек должно быть больше нуля")

    level = db.get(Level, level_id)
    if not level:
        raise HTTPException(404, "Уровень не найден")

    section = db.get(Section, level.section_id)
    rack = db.get(Rack, section.rack_id)

    existing_codes = set(
        db.scalars(select(Location.code)).all()
    )

    existing_cells = set(
        db.scalars(
            select(Location.code).where(Location.level_id == level_id)
        ).all()
    )

    for cell_number in range(1, cells_count + 1):
        code = (
            f"{rack.number:02d}-"
            f"{section.number:02d}-"
            f"{level.number:02d}-"
            f"{cell_number}"
        )

        if code not in existing_codes:
            db.add(Location(code=code, level_id=level_id))

    db.commit()

    return RedirectResponse("/locations", status_code=303)
    

# Массово создаёт структуру склада: стеллажи, секции, уровни и ячейки. Уже существующие элементы сохраняются.
@app.post("/locations/generate-structure")
def generate_structure(
    request: Request,
    racks_count: int = Form(...),
    sections_count: int = Form(...),
    levels_count: int = Form(...),
    cells_count: int = Form(...),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

        # Проверяем разрешение на массовое создание структуры склада.
    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к созданию ячеек"
        )

    

    if not all([
        1 <= racks_count <= 999,
        1 <= sections_count <= 999,
        1 <= levels_count <= 999,
        1 <= cells_count <= 999
    ]):
        raise HTTPException(400, "Все значения должны быть от 1 до 999")

    created = 0

    existing_codes = set(
        db.scalars(select(Location.code)).all()
    )

    for rack_number in range(1, racks_count + 1):
        rack = db.scalar(
            select(Rack).where(Rack.number == rack_number)
        )

        if not rack:
            rack = Rack(
                number=rack_number,
                name=f"{rack_number:02d}"
            )
            db.add(rack)
            db.flush()

        for section_number in range(1, sections_count + 1):
            section = db.scalar(
                select(Section).where(
                    Section.rack_id == rack.id,
                    Section.number == section_number
                )
            )

            if not section:
                section = Section(
                    rack_id=rack.id,
                    number=section_number
                )
                db.add(section)
                db.flush()

            for level_number in range(1, levels_count + 1):
                level = db.scalar(
                    select(Level).where(
                        Level.section_id == section.id,
                        Level.number == level_number
                    )
                )

                if not level:
                    level = Level(
                        section_id=section.id,
                        number=level_number
                    )
                    db.add(level)
                    db.flush()

                for cell_number in range(1, cells_count + 1):
                    code = (
                        f"{rack_number:02d}-"
                        f"{section_number:02d}-"
                        f"{level_number:02d}-"
                        f"{cell_number}"
                    )

                    if code not in existing_codes:
                        db.add(Location(
                            code=code,
                            level_id=level.id
                        ))
                        existing_codes.add(code)
                        created += 1

    db.commit()

    return RedirectResponse(
        f"/locations?created={created}",
        status_code=303
    )

# Показывает адреса ячеек в табличном виде и применяет фильтры по стеллажу, секции, уровню и поисковой строке.



@app.get("/addresses", response_class=HTMLResponse)
def addresses_page(
    request: Request,
    rack_id: str = "",
    section_id: str = "",
    level_id: str = "",
    q: str = "",
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем разрешение на просмотр адресов.
    if not has_permission(user, "can_view_addresses"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к адресам склада"
        )

    # Преобразуем параметры фильтров в целые числа.
    rack_filter = int(rack_id) if rack_id.isdigit() else None
    section_filter = int(section_id) if section_id.isdigit() else None
    level_filter = int(level_id) if level_id.isdigit() else None

    # Формируем запрос списка адресов.
    # outerjoin позволяет находить отдельные ячейки,
    # которые не привязаны к стеллажам и уровням.
    query = (
        select(
            Location.id,
            Location.code,
            Location.allow_mixed,
            Rack.number.label("rack_number"),
            Section.number.label("section_number"),
            Level.number.label("level_number")
        )
        .outerjoin(Location.level)
        .outerjoin(Level.section)
        .outerjoin(Section.rack)
    )

    # Фильтр по стеллажу.
    if rack_filter is not None:
        query = query.where(Rack.id == rack_filter)

    # Фильтр по секции.
    if section_filter is not None:
        query = query.where(Section.id == section_filter)

    # Фильтр по уровню.
    if level_filter is not None:
        query = query.where(Level.id == level_filter)

    # Поиск по адресу с поддержкой символа *.
    if q.strip():
        search_pattern = q.strip().replace("*", "%")

        if "*" not in q:
            search_pattern = f"%{search_pattern}%"

        query = query.where(Location.code.ilike(search_pattern))

    # Получаем адреса.
    addresses = db.execute(
        query.order_by(
            Rack.number,
            Section.number,
            Level.number,
            Location.code
        )
    ).all()

    # Загружаем данные для выпадающих фильтров.
    racks = db.scalars(
        select(Rack).order_by(Rack.number)
    ).all()

    sections = db.scalars(
        select(Section).order_by(Section.rack_id, Section.number)
    ).all()

    levels = db.scalars(
        select(Level).order_by(Level.section_id, Level.number)
    ).all()

    return templates.TemplateResponse("addresses.html", {
        "request": request,
        "user": user,
        "addresses": addresses,
        "racks": racks,
        "sections": sections,
        "levels": levels,
        "rack_id": rack_filter,
        "section_id": section_filter,
        "level_id": level_filter,
        "q": q
    })



# Изменяет настройку смешанного хранения ячейки.
@app.post("/locations/{location_id}/mixed")
def change_location_mixed(
    location_id: int,
    request: Request,
    allow_mixed: str = Form(...),
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем разрешение на изменение настроек ячеек.
    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к настройкам ячеек"
        )

    # Проверяем переданное значение.
    if allow_mixed not in ("true", "false"):
        raise HTTPException(
            status_code=400,
            detail="Некорректное значение настройки"
        )

    # Находим ячейку.
    location = db.get(Location, location_id)

    if not location:
        raise HTTPException(
            status_code=404,
            detail="Ячейка не найдена"
        )

    # Для виртуальной ячейки 9999 смешанное хранение обязательно.
    if location.code == "9999" and allow_mixed == "false":
        raise HTTPException(
            status_code=400,
            detail="В ячейке 9999 смешанное хранение обязательно"
        )

    try:
        location.allow_mixed = (allow_mixed == "true")
        db.commit()

    except Exception:
        db.rollback()
        raise

    return RedirectResponse("/addresses", status_code=303)



# Открывает страницу построения структуры склада и загружает существующие стеллажи, секции, уровни и ячейки.
@app.get("/locations", response_class=HTMLResponse)
def locations_page(
    request: Request,
    created: int = 0,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

        # Проверяем разрешение на просмотр структуры склада.
    if not has_permission(user, "can_view_structure"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к структуре склада"
        )

    racks = db.scalars(
        select(Rack).order_by(Rack.number)
    ).all()

    sections = db.scalars(
        select(Section).order_by(Section.rack_id, Section.number)
    ).all()

    levels = db.scalars(
        select(Level).order_by(Level.section_id, Level.number)
    ).all()

    locations = db.scalars(
        select(Location).order_by(Location.code)
    ).all()

    return templates.TemplateResponse("locations.html", {
        "request": request,
        "user": user,
        "racks": racks,
        "sections": sections,
        "levels": levels,
        "locations": locations,
        "total_count": len(locations),
        "created": created
    })

# Создаёт отдельную ячейку без привязки к стеллажу и уровню.
@app.post("/locations/single/create")
def create_single_location(
    request: Request,
    code: str = Form(...),
    allow_mixed: str = Form("false"),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к созданию ячеек"
        )

    code = code.strip()

    if not code:
        raise HTTPException(400, "Укажите адрес ячейки")

    if len(code) > 100:
        raise HTTPException(400, "Адрес не должен превышать 100 символов")

    existing_location = db.scalar(
        select(Location).where(Location.code == code)
    )

    if existing_location:
        raise HTTPException(
            status_code=400,
            detail="Ячейка с таким адресом уже существует"
        )

    location = Location(
        code=code,
        allow_mixed=(allow_mixed == "true")
    )

    db.add(location)
    db.commit()

    return RedirectResponse("/locations?created=1", status_code=303)


# УСТАРЕВШИЙ маршрут: создаёт фиксированный набор ячеек без привязки к уровням. Его лучше не использовать для новой структуры.

# УСТАРЕВШИЙ маршрут: создаёт фиксированный набор ячеек.
@app.post("/locations/generate")
def generate_locations(
    request: Request,
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем право на создание ячеек.
    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к созданию ячеек"
        )

    # Получаем существующие адреса.
    existing_codes = set(
        db.scalars(select(Location.code)).all()
    )

    new_locations = []

    # Формируем стандартную структуру склада.
    for rack in range(1, 11):
        for section in range(1, 11):
            for level in range(1, 5):
                for cell in range(1, 5):
                    code = f"{rack:02d}-{section:02d}-{level:02d}-{cell}"

                    if code not in existing_codes:
                        new_locations.append(
                            Location(code=code)
                        )

    # Сохраняем новые ячейки.
    db.add_all(new_locations)
    db.commit()

    return RedirectResponse(
        f"/locations?created={len(new_locations)}",
        status_code=303
    )


# Показывает страницу входа в систему.
@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    return templates.TemplateResponse("login.html", {"request": request, "error": None})

# Проверяет логин и пароль, создаёт пользовательскую сессию и перенаправляет авторизованного пользователя на главную страницу.
@app.post("/login")
def login(request: Request, username: str = Form(...), password: str = Form(...), db: Session = Depends(get_db)):
    user = db.scalar(select(User).where(User.username == username.strip()))
    if not user or not user.is_active or not verify_password(password, user.password_hash):
        return templates.TemplateResponse("login.html", {
            "request": request, "error": "Неверный логин или пароль"
        }, status_code=401)
    request.session.clear()
    request.session["user_id"] = user.id
    return RedirectResponse("/", status_code=303)

# Завершает пользовательскую сессию и перенаправляет на страницу входа.
@app.post("/logout")
def logout(request: Request):
    request.session.clear()
    return RedirectResponse("/login", status_code=303)

# Показывает форму складской операции и список доступных ячеек. kind определяет приход или расход.

@app.get("/operation/{kind}", response_class=HTMLResponse)
def operation_page(kind: str, request: Request, db: Session = Depends(get_db)):
    # Проверяем авторизацию пользователя.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем корректность операции.
    if kind not in ("in", "out"):
        raise HTTPException(404)

    # Проверяем право на приход или расход.
    if kind == "in" and not has_permission(user, "can_receive"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к приходу товаров"
        )

    if kind == "out" and not has_permission(user, "can_ship"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к расходу товаров"
        )

    # Получаем список складских ячеек.
    locations = db.scalars(
        select(Location).order_by(Location.code)
    ).all()

    return templates.TemplateResponse(
        "operation.html",
        {
            "request": request,
            "user": user,
            "kind": kind,
            "locations": locations,
            "message": None
        }
    )

# Выполняет приход или расход товара: проверяет данные, обновляет остаток и записывает движение товара в историю.


@app.post("/operation/{kind}")
def operation(
    kind: str,
    request: Request,
    sku: str = Form(...),
    name: str = Form(""),
    location_code: str = Form(...),
    quantity: float = Form(...),
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию пользователя.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем разрешение на приход или расход.
    if kind == "in" and not has_permission(user, "can_receive"):
        raise HTTPException(403, detail="Нет доступа к приходу товаров")

    if kind == "out" and not has_permission(user, "can_ship"):
        raise HTTPException(403, detail="Нет доступа к расходу товаров")

    if kind not in ("in", "out"):
        raise HTTPException(404)

    # Очищаем введённые значения.
    sku = sku.strip()
    name = name.strip()
    location_code = location_code.strip()

    if not sku or not location_code or quantity <= 0:
        raise HTTPException(
            400,
            "Укажите товар, ячейку и положительное количество"
        )

    try:
        # Находим товар или создаём новый.
        item = db.scalar(
            select(Item).where(Item.sku == sku)
        )

        if not item:
            item = Item(
                sku=sku,
                name=name or sku
            )
            db.add(item)
            db.flush()

        elif name and item.name != name:
            item.name = name

        # Находим ячейку или создаём новую.
        location = db.scalar(
            select(Location)
            .where(Location.code == location_code)
        )

        if not location:
            location = Location(code=location_code)
            db.add(location)
            db.flush()

        # Блокируем ячейку на время складской операции.
        location = db.scalar(
            select(Location)
            .where(Location.id == location.id)
            .with_for_update()
        )

        # Находим остаток товара.
        stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == location.id
            )
            .with_for_update()
        )

        if kind == "out":
            # Проверяем достаточность остатка.
            if not stock or stock.qty < quantity:
                available = stock.qty if stock else 0
                raise ValueError(
                    f"Недостаточно товара. В ячейке доступно: {available}"
                )

            stock.qty -= quantity

        else:
            # Проверяем занятость ячейки только тогда,
            # когда смешанное хранение запрещено.
            if not location.allow_mixed:
                other_stock = db.scalar(
                    select(Stock)
                    .where(
                        Stock.location_id == location.id,
                        Stock.item_id != item.id,
                        Stock.qty > 0
                    )
                    .with_for_update()
                )

                if other_stock:
                    raise ValueError(
                        "В ячейке уже находится другой товар"
                    )

            # Создаём остаток или увеличиваем существующий.
            if not stock:
                stock = Stock(
                    item_id=item.id,
                    location_id=location.id,
                    qty=0
                )
                db.add(stock)

            stock.qty += quantity

        # Записываем приход или расход в историю.
        db.add(
            Movement(
                item_id=item.id,
                location_id=location.id,
                from_location_id=location.id if kind == "out" else None,
                to_location_id=location.id if kind == "in" else None,
                qty=quantity,
                kind=kind,
                user_id=user.id
            )
        )

        # Сохраняем операцию одной транзакцией.
        db.commit()

        return RedirectResponse(
            f"/operation/{kind}?ok=1",
            status_code=303
        )

    except ValueError as error:
        db.rollback()
        raise HTTPException(400, detail=str(error))

    except Exception:
        db.rollback()
        raise



# Показывает текущие остатки с поиском по артикулу, названию товара и адресу ячейки.
@app.get("/stock", response_class=HTMLResponse)
def stock_page(request: Request, q: str = "", db: Session = Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)
        # Проверяем разрешение на просмотр остатков.
    if not has_permission(user, "can_view_stock"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к остаткам"
        )
    stmt = select(Stock).join(Stock.item).join(Stock.location).order_by(Location.code, Item.sku)
    if q.strip():
        pattern = f"%{q.strip()}%"
        stmt = stmt.where(or_(Item.sku.ilike(pattern), Item.name.ilike(pattern), Location.code.ilike(pattern)))
    rows = db.scalars(stmt.limit(500)).all()
    return templates.TemplateResponse("stock.html", {
        "request": request, "user": user, "rows": rows, "q": q
    })
# Показывает страницу перемещения товаров между ячейками.
@app.get("/transfer", response_class=HTMLResponse)
def transfer_page(
    request: Request,
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию пользователя.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем разрешение на перемещение товаров.
    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к перемещению товаров"
        )

    # Загружаем номенклатуру.
    items = db.scalars(
        select(Item).order_by(Item.sku)
    ).all()

    # Загружаем существующие ячейки.
    locations = db.scalars(
        select(Location).order_by(Location.code)
    ).all()

    # Загружаем остатки, в которых есть товар.
    stocks = db.scalars(
        select(Stock)
        .where(Stock.qty > 0)
        .order_by(Stock.location_id)
    ).all()

    # Открываем страницу перемещения.
    return templates.TemplateResponse(
        "transfer.html",
        {
            "request": request,
            "user": user,
            "items": items,
            "locations": locations,
            "stocks": stocks
        }
    )

# Выполняет перемещение товара между складскими ячейками.
@app.post("/transfer")
def transfer_operation(
    request: Request,
    sku: str = Form(""),
    barcode: str = Form(""),
    from_location_code: str = Form(...),
    to_location_code: str = Form(...),
    quantity: float = Form(...),
    db: Session = Depends(get_db)
):
    # Проверяем авторизацию пользователя.
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    # Проверяем разрешение на перемещение.
    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к перемещению товаров"
        )

    # Очищаем введённые значения.
    sku = sku.strip()
    barcode = barcode.strip()
    from_location_code = from_location_code.strip()
    to_location_code = to_location_code.strip()

    # Проверяем обязательные данные.
    if not sku and not barcode:
        raise HTTPException(400, "Укажите артикул или штрихкод товара")

    if not from_location_code or not to_location_code:
        raise HTTPException(400, "Укажите исходную и целевую ячейки")

    if quantity <= 0:
        raise HTTPException(400, "Количество должно быть больше нуля")

    # Запрещаем перемещение в ту же ячейку.
    if from_location_code == to_location_code:
        raise HTTPException(
            400,
            "Исходная и целевая ячейки не должны совпадать"
        )

    try:
        # Находим товар по артикулу или штрихкоду.
        if sku:
            item = db.scalar(
                select(Item).where(Item.sku == sku)
            )
        else:
            item = db.scalar(
                select(Item).where(Item.barcode == barcode)
            )

        if not item:
            raise ValueError("Товар с таким артикулом или штрихкодом не найден")

        # Если указаны и артикул, и штрихкод,
        # проверяем, что они относятся к одному товару.
        if barcode and item.barcode != barcode:
            raise ValueError("Артикул и штрихкод относятся к разным товарам")

        # Находим исходную и целевую ячейки.
        # Блокируем их на время операции.
        locations = db.scalars(
            select(Location)
            .where(
                Location.code.in_([
                    from_location_code,
                    to_location_code
                ])
            )
            .order_by(Location.id)
            .with_for_update()
        ).all()

        locations_by_code = {
            location.code: location
            for location in locations
        }

        from_location = locations_by_code.get(from_location_code)
        to_location = locations_by_code.get(to_location_code)

        if not from_location:
            raise ValueError("Исходная ячейка не найдена")

        if not to_location:
            raise ValueError("Целевая ячейка не найдена")

        # Находим остаток товара в исходной ячейке.
        source_stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == from_location.id
            )
            .with_for_update()
        )

        if not source_stock or source_stock.qty < quantity:
            available = source_stock.qty if source_stock else 0
            raise ValueError(
                f"Недостаточно товара. Доступно: {available}"
            )

                # Проверяем, нет ли в целевой ячейке другого товара.
        # Если смешанное хранение разрешено, проверку пропускаем.
        other_stock = None

        if not to_location.allow_mixed:
            other_stock = db.scalar(
                select(Stock)
                .where(
                    Stock.location_id == to_location.id,
                    Stock.item_id != item.id,
                    Stock.qty > 0
                )
                .with_for_update()
            )

            if other_stock:
                raise ValueError(
                    "В целевой ячейке уже находится другой товар"
                )

        if other_stock:
            raise ValueError(
                "В целевой ячейке уже находится другой товар"
            )

        # Ищем остаток этого же товара в целевой ячейке.
        target_stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == to_location.id
            )
            .with_for_update()
        )

        # Уменьшаем остаток в исходной ячейке.
        source_stock.qty -= quantity

        # Если целевая ячейка уже содержит этот товар,
        # увеличиваем существующий остаток.
        if target_stock:
            target_stock.qty += quantity

        # Если целевая ячейка пуста, создаём запись остатка.
        else:
            target_stock = Stock(
                item_id=item.id,
                location_id=to_location.id,
                qty=quantity
            )
            db.add(target_stock)

        # Записываем перемещение в историю.
        db.add(
            Movement(
                item_id=item.id,
                location_id=from_location.id,
                from_location_id=from_location.id,
                to_location_id=to_location.id,
                qty=quantity,
                kind="transfer",
                user_id=user.id
            )
        )

        # Сохраняем изменение остатков и историю одной транзакцией.
        db.commit()

        return RedirectResponse(
            "/transfer?ok=1",
            status_code=303
        )

    except ValueError as error:
        db.rollback()
        raise HTTPException(
            status_code=400,
            detail=str(error)
        )

    except Exception:
        db.rollback()
        raise


# Показывает историю движений товара; при необходимости ограничивает список приходами или расходами.
@app.get("/history", response_class=HTMLResponse)
def history_page(request: Request, kind: str = "", db: Session = Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)
    # Проверяем разрешение на просмотр истории.
    if not has_permission(user, "can_view_history"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к истории операций"
        )
    
    stmt = select(Movement).order_by(Movement.created_at.desc())
    if kind in ("in", "out"):
        stmt = stmt.where(Movement.kind == kind)
    rows = db.scalars(stmt.limit(500)).all()
    return templates.TemplateResponse("history.html", {
        "request": request, "user": user, "rows": rows, "kind": kind
    })
