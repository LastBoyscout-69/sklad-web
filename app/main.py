# Импорт стандартных и сторонних библиотек, необходимых для работы приложения.
# Главный модуль веб-приложения складского учёта на FastAPI.
# Здесь находятся настройки приложения и HTTP-маршруты; модели данных описаны отдельно в app/models.py.
import os
import secrets
import hashlib
import json

from pathlib import Path
from dotenv import load_dotenv

load_dotenv()

from contextlib import asynccontextmanager
from datetime import datetime, timedelta

from fastapi import (
    FastAPI, Request, Depends, Form,
    HTTPException, Header, UploadFile, File
)

from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials

from fastapi.responses import (
    RedirectResponse,
    HTMLResponse,
    FileResponse
)

from fastapi.templating import Jinja2Templates
from starlette.middleware.sessions import SessionMiddleware
from math import isfinite
from openpyxl import load_workbook, Workbook

from sqlalchemy import select, func, or_, text, String
from sqlalchemy.orm import Session

from .models import (
    PutawayTask,
    User,
    ApiToken,
    Item,
    ItemCategory,
    Location,
    Stock,
    Movement,
    Rack,
    Section,
    Level,
    WMSStrategy,
    ReceiptDocument,
    ReceiptDocumentLine,
    DispatchDocument,
    DispatchDocumentLine
)

from .database import Base, engine, get_db, SessionLocal
from .security import hash_password, verify_password

from pydantic import BaseModel

api_security = HTTPBearer()

templates = Jinja2Templates(directory="app/templates")


# Запускает подготовку приложения: создаёт таблицы, добавляет недостающие поля и при необходимости создаёт администратора.
@asynccontextmanager
async def lifespan(app: FastAPI):
    # Создаём таблицы базы данных, если их ещё нет.
    Base.metadata.create_all(bind=engine)

    # Добавляем необходимые поля в таблицы.
    # Добавляем необходимые поля в таблицы.
    with engine.begin() as conn:

        # Добавляем поле категории в таблицу товаров.
                # Связь движения с документом прихода.
        conn.execute(text("""
            ALTER TABLE movements
                ADD COLUMN IF NOT EXISTS receipt_document_id INTEGER
                    REFERENCES receipt_documents(id) ON DELETE SET NULL
        """))

        # Связь движения с документом расхода.
        conn.execute(text("""
            ALTER TABLE movements
                ADD COLUMN IF NOT EXISTS dispatch_document_id INTEGER
                    REFERENCES dispatch_documents(id) ON DELETE SET NULL
        """))

        # Добавляем поля структуры и настроек складских ячеек.
        conn.execute(text("""
            ALTER TABLE locations
                ADD COLUMN IF NOT EXISTS level_id INTEGER
                    REFERENCES levels(id) ON DELETE RESTRICT,

                ADD COLUMN IF NOT EXISTS allow_mixed BOOLEAN
                    NOT NULL DEFAULT FALSE,

                ADD COLUMN IF NOT EXISTS location_type VARCHAR(30)
                    NOT NULL DEFAULT 'storage',

                ADD COLUMN IF NOT EXISTS zone VARCHAR(100),

                ADD COLUMN IF NOT EXISTS max_weight_kg DOUBLE PRECISION,

                ADD COLUMN IF NOT EXISTS width_cm DOUBLE PRECISION,

                ADD COLUMN IF NOT EXISTS height_cm DOUBLE PRECISION,

                ADD COLUMN IF NOT EXISTS length_cm DOUBLE PRECISION,

                ADD COLUMN IF NOT EXISTS is_active BOOLEAN
                    NOT NULL DEFAULT TRUE
        """))

        # Добавляем адрес отправления и назначения в историю движений.
        conn.execute(text("""
            ALTER TABLE movements
                ADD COLUMN IF NOT EXISTS from_location_id INTEGER
                    REFERENCES locations(id),
                ADD COLUMN IF NOT EXISTS to_location_id INTEGER
                    REFERENCES locations(id)
        """))

        # Связь движения с документом прихода.
        conn.execute(text("""
            ALTER TABLE movements
                ADD COLUMN IF NOT EXISTS receipt_document_id INTEGER
                    REFERENCES receipt_documents(id) ON DELETE SET NULL
        """))

        # Связь движения с документом расхода.
        conn.execute(text("""
            ALTER TABLE movements
                ADD COLUMN IF NOT EXISTS dispatch_document_id INTEGER
                    REFERENCES dispatch_documents(id) ON DELETE SET NULL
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
                ADD COLUMN IF NOT EXISTS can_transfer BOOLEAN NOT NULL DEFAULT FALSE,
                ADD COLUMN IF NOT EXISTS can_change_putaway_location BOOLEAN NOT NULL DEFAULT FALSE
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

        # Создаём стратегию Putaway, если её ещё нет.
        putaway_strategy = db.scalar(
            select(WMSStrategy).where(WMSStrategy.name == "putaway")
        )

        if not putaway_strategy:
            db.add(
                WMSStrategy(
                    name="putaway",
                    is_enabled=False,
                    abc_enabled=False,
                    use_temporary_location=True
                )
            )
            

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

# Данные для входа в Android-приложение.
class ApiLoginRequest(BaseModel):
    username: str
    password: str

class ApiReceiptRequest(BaseModel):
    barcode: str
    location_code: str
    quantity: float

class ApiItemResponse(BaseModel):
    id: int
    sku: str
    name: str
    barcode: str | None

class ApiPutawayTaskResponse(BaseModel):
    stock_id: int
    sku: str
    name: str
    barcode: str | None
    source_location: str
    quantity: float
    recommended_location: str        


# Авторизация ТСД.
@app.post("/api/auth/login")
def api_login(
    data: ApiLoginRequest,
    db: Session = Depends(get_db)
):
    # Ищем пользователя по логину.
    user = db.scalar(
        select(User).where(User.username == data.username)
    )

    # Проверяем существование, активность и пароль.
    if (
        not user
        or not user.is_active
        or not verify_password(data.password, user.password_hash)
    ):
        raise HTTPException(
            status_code=401,
            detail="Неверный логин или пароль"
        )

    # Создаём случайный токен.
    access_token = secrets.token_urlsafe(32)

    # В базе сохраняем только хеш токена.
    token_hash = hashlib.sha256(
        access_token.encode("utf-8")
    ).hexdigest()

    expires_at = datetime.now() + timedelta(days=30)

    api_token = ApiToken(
        user_id=user.id,
        token_hash=token_hash,
        expires_at=expires_at
    )

    db.add(api_token)
    db.commit()

    return {
        "access_token": access_token,
        "token_type": "bearer",
        "expires_at": expires_at,
        "user": {
            "id": user.id,
            "username": user.username,
            "role": user.role
        }
    }

# Проверяет API-токен и возвращает активного пользователя.
def get_api_user(
    credentials: HTTPAuthorizationCredentials = Depends(api_security),
    db: Session = Depends(get_db)
):
    access_token = credentials.credentials

    token_hash = hashlib.sha256(
        access_token.encode("utf-8")
    ).hexdigest()

    api_token = db.scalar(
        select(ApiToken).where(
            ApiToken.token_hash == token_hash,
            ApiToken.revoked_at.is_(None),
            ApiToken.expires_at > datetime.now()
        )
    )

    if not api_token:
        raise HTTPException(
            status_code=401,
            detail="Токен недействителен или истёк"
        )

    user = db.get(User, api_token.user_id)

    if not user or not user.is_active:
        raise HTTPException(
            status_code=401,
            detail="Учётная запись неактивна"
        )

    return user

# Папка с обновлениями Android-ТСД.
TSD_UPDATE_DIR = (
    Path(__file__).resolve().parent.parent
    / "updates"
    / "tsd"
)

TSD_VERSION_FILE = TSD_UPDATE_DIR / "version.json"
TSD_APK_FILE = TSD_UPDATE_DIR / "app-release.apk"


# Чтение информации о последней версии ТСД.
def get_tsd_version():
    if not TSD_VERSION_FILE.exists():
        raise HTTPException(
            status_code=503,
            detail="Информация об обновлении пока недоступна"
        )

    try:
        with open(TSD_VERSION_FILE, "r", encoding="utf-8") as file:
            data = json.load(file)

        version_name = str(data["version_name"])
        version_code = int(data["version_code"])

        if not version_name or version_code < 1:
            raise ValueError("Некорректная версия")

        return {
            "version_name": version_name,
            "version_code": version_code,
            "release_notes": str(data.get("release_notes", ""))
        }

    except (ValueError, KeyError, TypeError, json.JSONDecodeError):
        raise HTTPException(
            status_code=500,
            detail="Некорректный файл version.json"
        )


# Проверка обновления ТСД.
@app.get("/api/tsd/update/check")
def api_tsd_update_check(
    version_code: int = 0,
    user: User = Depends(get_api_user)
):
    latest = get_tsd_version()

    if not TSD_APK_FILE.is_file():
        raise HTTPException(
            status_code=503,
            detail="Файл обновления пока не загружен"
        )

    update_available = version_code < latest["version_code"]

    return {
        "update_available": update_available,
        "latest_version": latest["version_name"],
        "latest_version_code": latest["version_code"],
        "download_url": (
            "/api/tsd/update/download"
            if update_available
            else None
        ),
        "release_notes": latest["release_notes"]
    }


# Скачивание APK.
@app.get("/api/tsd/update/download")
def api_tsd_update_download(
    user: User = Depends(get_api_user)
):
    if not TSD_APK_FILE.is_file():
        raise HTTPException(
            status_code=404,
            detail="Файл обновления не найден"
        )

    return FileResponse(
        path=str(TSD_APK_FILE),
        media_type="application/vnd.android.package-archive",
        filename="app-release.apk"
    )

# Проверка авторизации Android-приложения.
@app.get("/api/auth/me")
def api_auth_me(
    user: User = Depends(get_api_user)
):
    return {
        "id": user.id,
        "username": user.username,
        "role": user.role,
        "is_active": user.is_active
    }

@app.get("/api/items/by-barcode/{barcode}", response_model=ApiItemResponse)
def api_get_item_by_barcode(
    barcode: str,
    user: User = Depends(get_api_user),
    db: Session = Depends(get_db)
):
    if not has_permission(user, "can_view_items"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к номенклатуре"
        )

    item = db.scalar(
        select(Item).where(Item.barcode == barcode.strip())
    )

    if not item:
        raise HTTPException(
            status_code=404,
            detail="Товар с таким штрихкодом не найден"
        )

    return ApiItemResponse(
        id=item.id,
        sku=item.sku,
        name=item.name,
        barcode=item.barcode
    )

@app.get("/api/items/by-barcode/{barcode}/stock")
def api_get_item_stock_by_barcode(
    barcode: str,
    user: User = Depends(get_api_user),
    db: Session = Depends(get_db)
):
    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к перемещению товаров"
        )

    item = db.scalar(
        select(Item).where(Item.barcode == barcode.strip())
    )

    if not item:
        raise HTTPException(
            status_code=404,
            detail="Товар с таким штрихкодом не найден"
        )

    rows = db.execute(
        select(Location.code, Stock.qty)
        .join(Stock, Stock.location_id == Location.id)
        .where(
            Stock.item_id == item.id,
            Stock.qty > 0
        )
        .order_by(Location.code)
    ).all()

    return {
        "success": True,
        "item": {
            "sku": item.sku,
            "name": item.name,
            "barcode": item.barcode
        },
        "locations": [
            {
                "code": code,
                "quantity": quantity
            }
            for code, quantity in rows
        ]
    }

@app.post("/api/operations/receipt")
def api_receipt(
    data: ApiReceiptRequest,
    user: User = Depends(get_api_user),
    db: Session = Depends(get_db)
):
    if not has_permission(user, "can_receive"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к приходу товаров"
        )

    if data.quantity <= 0:
        raise HTTPException(
            status_code=400,
            detail="Количество должно быть положительным"
        )

    item = db.scalar(
        select(Item).where(
            Item.barcode == data.barcode.strip()
        )
    )

    if not item:
        raise HTTPException(
            status_code=404,
            detail="Товар с таким штрихкодом не найден"
        )

    try:
        location = db.scalar(
            select(Location)
            .where(Location.code == data.location_code.strip())
            .with_for_update()
        )

        if not location:
            raise ValueError(
                f"Ячейка {data.location_code} не найдена"
            )

        validate_location(location, "in")

        strategy = db.scalar(
            select(WMSStrategy).where(
                WMSStrategy.name == "putaway"
            )
        )

        putaway_enabled = bool(
            strategy and strategy.is_enabled
        )

        location_type = location.location_type or "storage"

        if putaway_enabled:
            if location_type not in ("receiving", "buffer"):
                raise ValueError(
                    "При включённом Putaway приход разрешён "
                    "только в ячейки типов receiving или buffer"
                )

        stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == location.id
            )
            .with_for_update()
        )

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

        if not stock:
            stock = Stock(
                item_id=item.id,
                location_id=location.id,
                qty=0
            )
            db.add(stock)

        stock.qty += data.quantity

        movement = Movement(
            item_id=item.id,
            location_id=location.id,
            from_location_id=None,
            to_location_id=location.id,
            qty=data.quantity,
            kind="in",
            user_id=user.id
        )

        db.add(movement)

        task_id = None
        recommended_location_code = None

        # Создаём отдельное задание на размещение.
        if putaway_enabled and location_type in (
            "receiving",
            "buffer"
        ):
            db.flush()

            recommended_location = recommend_putaway_location(
                db,
                item
            )

            task = PutawayTask(
                source_movement_id=movement.id,
                item_id=item.id,
                source_location_id=location.id,
                qty=data.quantity,
                recommended_to_location_id=(
                    recommended_location.id
                    if recommended_location
                    else None
                ),
                status="pending"
            )

            db.add(task)
            db.flush()

            task_id = task.id

            if recommended_location:
                recommended_location_code = (
                    recommended_location.code
                )

        db.commit()

        return {
            "success": True,
            "message": "Приход товара успешно выполнен",
            "item": {
                "sku": item.sku,
                "name": item.name,
                "barcode": item.barcode
            },
            "location": location.code,
            "quantity": data.quantity,
            "new_stock": stock.qty,
            "putaway_task": {
                "id": task_id,
                "status": "pending" if task_id else None,
                "recommended_location": recommended_location_code
            }
        }

    except ValueError as error:
        db.rollback()
        raise HTTPException(
            status_code=400,
            detail=str(error)
        )

    except Exception:
        db.rollback()
        raise



@app.get(
    "/api/operations/putaway/tasks",
    response_model=list[ApiPutawayTaskResponse]
)
def api_putaway_tasks(
    user: User = Depends(get_api_user),
    db: Session = Depends(get_db)
):
    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к размещению товаров"
        )

    strategy = db.scalar(
        select(WMSStrategy).where(
            WMSStrategy.name == "putaway"
        )
    )

    if not strategy or not strategy.is_enabled:
        raise HTTPException(
            status_code=400,
            detail="Стратегия Putaway отключена"
        )

    pending_tasks = db.execute(
        select(PutawayTask, Item, Location)
        .join(Item, PutawayTask.item_id == Item.id)
        .join(
            Location,
            PutawayTask.source_location_id == Location.id
        )
        .where(
            PutawayTask.status.in_(["pending", "in_progress"]),
            Location.is_active == True,
            Location.location_type.in_(["receiving", "buffer"])
        )
        .order_by(
            PutawayTask.created_at,
            Location.code,
            Item.sku
        )
    ).all()

    tasks = []

    for task, item, source_location in pending_tasks:
        recommended_location = recommend_putaway_location(
            db,
            item
        )

        if not recommended_location:
            continue

        task.recommended_to_location_id = recommended_location.id

        tasks.append(
            ApiPutawayTaskResponse(
                stock_id=task.id,
                sku=item.sku,
                name=item.name,
                barcode=item.barcode,
                source_location=source_location.code,
                quantity=task.qty,
                recommended_location=recommended_location.code
            )
        )

    db.commit()

    return tasks


class ApiPutawayRequest(BaseModel):
    stock_id: int
    destination_code: str = ""

class ApiTransferRequest(BaseModel):
    barcode: str
    from_location_code: str
    to_location_code: str
    quantity: float

class ApiDispatchRequest(BaseModel):
    barcode: str
    location_code: str
    quantity: float


@app.post("/api/operations/putaway")
def api_execute_putaway(
    data: ApiPutawayRequest,
    user: User = Depends(get_api_user),
    db: Session = Depends(get_db)
):
    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к размещению товаров"
        )

    try:
        # Теперь stock_id из запроса — это ID задания PutawayTask.
        task = db.scalar(
            select(PutawayTask)
            .where(PutawayTask.id == data.stock_id)
            .with_for_update()
        )

        if not task:
            raise ValueError("Задание на размещение не найдено")

        if task.status == "completed":
            raise ValueError("Это задание уже выполнено")

        if task.status not in ("pending", "in_progress"):
            raise ValueError("Недопустимый статус задания")

        item = db.get(Item, task.item_id)

        source_location = db.scalar(
            select(Location)
            .where(Location.id == task.source_location_id)
            .with_for_update()
        )

        if not item or not source_location:
            raise ValueError(
                "Не удалось определить товар или исходную ячейку"
            )

        if (
            not source_location.is_active
            or source_location.location_type not in (
                "receiving",
                "buffer"
            )
        ):
            raise ValueError(
                "Исходная ячейка не является приёмкой или буфером"
            )

        # Получаем остаток исходной ячейки.
        source_stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == source_location.id
            )
            .with_for_update()
        )

        if not source_stock or source_stock.qty <= 0:
            raise ValueError(
                "В исходной ячейке отсутствует товар"
            )

        quantity = task.qty

        if quantity <= 0:
            raise ValueError(
                "В задании указано некорректное количество"
            )

        if source_stock.qty < quantity:
            raise ValueError(
                "В исходной ячейке недостаточно товара "
                "для выполнения задания"
            )

        # Пересчитываем рекомендацию на момент размещения.
        recommended_location = recommend_putaway_location(
            db,
            item
        )

        can_change_location = has_permission(
            user,
            "can_change_putaway_location"
        )

        if (
            data.destination_code.strip()
            and not can_change_location
        ):
            raise HTTPException(
                status_code=403,
                detail="Нет права изменять предложенную ячейку"
            )

        if can_change_location and data.destination_code.strip():
            destination = db.scalar(
                select(Location)
                .where(
                    Location.code == data.destination_code.strip()
                )
                .with_for_update()
            )
        else:
            if not recommended_location:
                raise ValueError(
                    "Нет подходящих ячеек хранения для размещения товара"
                )

            destination = db.scalar(
                select(Location)
                .where(
                    Location.id == recommended_location.id
                )
                .with_for_update()
            )

        if not destination:
            raise ValueError("Ячейка назначения не найдена")

        if (
            not destination.is_active
            or destination.location_type != "storage"
        ):
            raise ValueError(
                "Для размещения можно выбирать только активные "
                "ячейки типа storage"
            )

        # Проверяем правило хранения одного SKU в ячейке.
        other_stock = db.scalar(
            select(Stock)
            .where(
                Stock.location_id == destination.id,
                Stock.item_id != item.id,
                Stock.qty > 0
            )
            .with_for_update()
            .limit(1)
        )

        if other_stock and not destination.allow_mixed:
            raise ValueError(
                "В выбранной ячейке уже находится другой товар"
            )

        destination_stock = db.scalar(
            select(Stock)
            .where(
                Stock.location_id == destination.id,
                Stock.item_id == item.id
            )
            .with_for_update()
        )

        # Перемещаем только количество текущего задания.
        source_stock.qty -= quantity

        if destination_stock:
            destination_stock.qty += quantity
        else:
            db.add(
                Stock(
                    item_id=item.id,
                    location_id=destination.id,
                    qty=quantity
                )
            )

        # Записываем перемещение в историю.
        db.add(
            Movement(
                item_id=item.id,
                location_id=source_location.id,
                from_location_id=source_location.id,
                to_location_id=destination.id,
                recommended_to_location_id=(
                    recommended_location.id
                    if recommended_location
                    else None
                ),
                qty=quantity,
                kind="transfer",
                user_id=user.id
            )
        )

        # Закрываем задание.
        now = datetime.now()

        task.status = "completed"
        task.actual_to_location_id = destination.id
        task.completed_at = now
        task.completed_by_user_id = user.id

        if not task.started_at:
            task.started_at = now

        db.commit()

        return {
            "success": True,
            "message": "Товар успешно размещён",
            "task_id": task.id,
            "status": task.status,
            "sku": item.sku,
            "name": item.name,
            "quantity": quantity,
            "source_location": source_location.code,
            "destination_location": destination.code,
            "recommended_location": (
                recommended_location.code
                if recommended_location
                else None
            )
        }

    except ValueError as error:
        db.rollback()
        raise HTTPException(
            status_code=400,
            detail=str(error)
        )

    except Exception:
        db.rollback()
        raise


@app.post("/api/operations/transfer")
def api_transfer_operation(
    data: ApiTransferRequest,
    user: User = Depends(get_api_user),
    db: Session = Depends(get_db)
):
    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к перемещению товаров"
        )

    barcode = data.barcode.strip()
    from_location_code = data.from_location_code.strip()
    to_location_code = data.to_location_code.strip()

    if not barcode:
        raise HTTPException(
            status_code=400,
            detail="Отсканируйте штрихкод товара"
        )

    if not from_location_code or not to_location_code:
        raise HTTPException(
            status_code=400,
            detail="Укажите исходную и целевую ячейки"
        )

    if data.quantity <= 0:
        raise HTTPException(
            status_code=400,
            detail="Количество должно быть больше нуля"
        )

    if from_location_code == to_location_code:
        raise HTTPException(
            status_code=400,
            detail="Исходная и целевая ячейки не должны совпадать"
        )

    try:
        item = db.scalar(
            select(Item).where(Item.barcode == barcode)
        )

        if not item:
            raise ValueError(
                "Товар с таким штрихкодом не найден"
            )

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

        from_location = locations_by_code.get(
            from_location_code
        )
        to_location = locations_by_code.get(
            to_location_code
        )

        if not from_location:
            raise ValueError(
                "Исходная ячейка не найдена"
            )

        if not to_location:
            raise ValueError(
                "Целевая ячейка не найдена"
            )

        validate_location(from_location, "transfer_from")
        validate_location(to_location, "transfer_to")

        source_stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == from_location.id
            )
            .with_for_update()
        )

        if not source_stock or source_stock.qty < data.quantity:
            available = source_stock.qty if source_stock else 0
            raise ValueError(
                f"Недостаточно товара. Доступно: {available}"
            )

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

        target_stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == to_location.id
            )
            .with_for_update()
        )

        source_stock.qty -= data.quantity

        if target_stock:
            target_stock.qty += data.quantity
        else:
            db.add(
                Stock(
                    item_id=item.id,
                    location_id=to_location.id,
                    qty=data.quantity
                )
            )

        db.add(
            Movement(
                item_id=item.id,
                location_id=from_location.id,
                from_location_id=from_location.id,
                to_location_id=to_location.id,
                qty=data.quantity,
                kind="transfer",
                user_id=user.id
            )
        )

        db.commit()

        return {
            "success": True,
            "message": "Перемещение успешно выполнено",
            "item": {
                "sku": item.sku,
                "name": item.name,
                "barcode": item.barcode
            },
            "from_location": from_location.code,
            "to_location": to_location.code,
            "quantity": data.quantity,
            "remaining_in_source": source_stock.qty
        }

    except ValueError as error:
        db.rollback()
        raise HTTPException(
            status_code=400,
            detail=str(error)
        )

    except Exception:
        db.rollback()
        raise

@app.post("/api/operations/dispatch")
def api_dispatch_operation(
    data: ApiDispatchRequest,
    user: User = Depends(get_api_user),
    db: Session = Depends(get_db)
):
    if not has_permission(user, "can_ship"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к отгрузке товаров"
        )

    barcode = data.barcode.strip()
    location_code = data.location_code.strip()

    if not barcode:
        raise HTTPException(
            status_code=400,
            detail="Отсканируйте штрихкод товара"
        )

    if not location_code:
        raise HTTPException(
            status_code=400,
            detail="Укажите ячейку отбора"
        )

    if data.quantity <= 0:
        raise HTTPException(
            status_code=400,
            detail="Количество должно быть больше нуля"
        )

    try:
        item = db.scalar(
            select(Item).where(Item.barcode == barcode)
        )

        if not item:
            raise ValueError(
                "Товар с таким штрихкодом не найден"
            )

        location = db.scalar(
            select(Location)
            .where(Location.code == location_code)
            .with_for_update()
        )

        if not location:
            raise ValueError(
                "Ячейка не найдена"
            )

        validate_location(location, "out")

        source_stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == location.id
            )
            .with_for_update()
        )

        if not source_stock or source_stock.qty < data.quantity:
            available = source_stock.qty if source_stock else 0
            raise ValueError(
                f"Недостаточно товара. Доступно: {available}"
            )

        source_stock.qty -= data.quantity

        db.add(
            Movement(
                item_id=item.id,
                location_id=location.id,
                from_location_id=location.id,
                to_location_id=None,
                qty=data.quantity,
                kind="out",
                user_id=user.id
            )
        )

        db.commit()

        return {
            "success": True,
            "message": "Отгрузка успешно выполнена",
            "item": {
                "sku": item.sku,
                "name": item.name,
                "barcode": item.barcode
            },
            "location": location.code,
            "quantity": data.quantity,
            "remaining_in_location": source_stock.qty
        }

    except ValueError as error:
        db.rollback()
        raise HTTPException(
            status_code=400,
            detail=str(error)
        )

    except Exception:
        db.rollback()
        raise

# Формирует общий контекст и возвращает HTML-шаблон.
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

# Страница управления стратегиями WMS.
@app.get("/strategies", response_class=HTMLResponse)
def strategies_page(
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if user.role != "admin":
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к настройкам стратегий WMS"
        )

    return page(
        request,
        "strategies.html",
        {
            "title": "Стратегии WMS",
            "user": user
        }
    )

# Страница настройки стратегии Putaway.
@app.get("/strategies/putaway", response_class=HTMLResponse)
def putaway_page(
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if user.role != "admin":
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к настройкам стратегий WMS"
        )

    strategy = db.scalar(
        select(WMSStrategy).where(WMSStrategy.name == "putaway")
    )

    return page(
        request,
        "putaway.html",
        {
            "title": "Putaway — размещение товара",
            "strategy": strategy
        }
    )


@app.post("/strategies/putaway")
def save_putaway_settings(
    request: Request,
    is_enabled: bool = Form(False),
    abc_enabled: bool = Form(False),
    use_temporary_location: bool = Form(False),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if user.role != "admin":
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к настройкам стратегий WMS"
        )

    strategy = db.scalar(
        select(WMSStrategy).where(WMSStrategy.name == "putaway")
    )

    if not strategy:
        strategy = WMSStrategy(name="putaway")
        db.add(strategy)

    strategy.is_enabled = is_enabled
    strategy.abc_enabled = abc_enabled
    strategy.use_temporary_location = use_temporary_location

    db.commit()

    return RedirectResponse(
        "/strategies/putaway",
        status_code=303
    )


def validate_location(location, operation):
    """
    Проверяет, разрешено ли использовать ячейку
    для конкретной складской операции.
    """

    if not location:
        raise ValueError("Ячейка не найдена")

    if not location.is_active:
        raise ValueError(
            f"Ячейка {location.code} неактивна"
        )

    location_type = location.location_type or "storage"

    allowed_types = {
        # Приём товара.
        "in": {"storage", "receiving", "buffer"},

        # Отгрузка товара.
        "out": {"storage", "shipping", "buffer"},

        # Откуда можно перемещать товар.
        "transfer_from": {"storage", "receiving", "buffer", "shipping"},

        # Куда можно перемещать товар.
        "transfer_to": {"storage", "receiving", "buffer", "shipping"},

        # Импорт начальных остатков.
        "import": {"storage", "buffer"}
    }

    if operation not in allowed_types:
        raise ValueError(
            "Неизвестный тип складской операции"
        )

    # Особая виртуальная ячейка 9999.
    # Разрешено смешанное хранение разных товаров.
    # Проверка активности при этом сохраняется.
    if location.code == "9999":
        return

    if location_type not in allowed_types[operation]:
        raise ValueError(
            f"Ячейка {location.code} имеет тип "
            f"«{location_type}» и не подходит для этой операции"
        )



def validate_location_occupancy(db, location):
    """
    Проверяет, можно ли отключить смешанное хранение.
    Если в ячейке несколько разных товаров, запрещает это.
    """

    item_count = db.scalar(
        select(func.count(func.distinct(Stock.item_id)))
        .where(
            Stock.location_id == location.id,
            Stock.qty > 0
        )
    ) or 0

    if item_count > 1:
        raise ValueError(
            "Нельзя отключить смешанное хранение: "
            "в ячейке находятся разные товары"
        )


# Проверяет доступность приложения.
@app.get("/health")
def health():
    return {"status": "ok"}


# Открывает главную панель и показывает сводные показатели склада.
@app.get("/", response_class=HTMLResponse)
def home(request: Request, db: Session = Depends(get_db)):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    movements = db.execute(
        select(Movement, User.username)
        .outerjoin(User, Movement.user_id == User.id)
        .order_by(
            Movement.created_at.desc(),
            Movement.id.desc()
        )
        .limit(20)
    ).all()

    counts = {
        "items": db.scalar(select(func.count(Item.id))) or 0,
        "locations": db.scalar(select(func.count(Location.id))) or 0,
        "stock_lines": db.scalar(
            select(func.count(Stock.id)).where(Stock.qty > 0)
        ) or 0,
    }

    return templates.TemplateResponse(
        "dashboard.html",
        {
            "request": request,
            "user": user,
            "counts": counts,
            "movements": movements
        }
    )


# Открывает список номенклатуры и выполняет поиск по артикулу или названию.
@app.get("/items", response_class=HTMLResponse)
def items_page(
    request: Request,
    sku: str = "",
    name: str = "",
    barcode: str = "",
    category_id: int = None,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_view_items"):
        raise HTTPException(status_code=403, detail="Нет доступа к номенклатуре")

    categories = db.scalars(
        select(ItemCategory)
        .where(ItemCategory.parent_id.is_(None))
        .order_by(ItemCategory.name)
    ).all()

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

        selected_category = db.get(ItemCategory, category_id)

        if selected_category is None:
            category_id = None
            expanded_category_ids.clear()
        else:
            has_children = db.scalar(
                select(ItemCategory.id)
                .where(ItemCategory.parent_id == category_id)
                .limit(1)
            )

            if has_children:
                expanded_category_ids.add(category_id)

    stmt = select(Item).order_by(Item.sku)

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

    if sku.strip():
        stmt = stmt.where(Item.sku.ilike(f"%{sku.strip()}%"))

    if name.strip():
        stmt = stmt.where(Item.name.ilike(f"%{name.strip()}%"))

    if barcode.strip():
        stmt = stmt.where(Item.barcode.ilike(f"%{barcode.strip()}%"))

    items = db.scalars(stmt.limit(500)).all()

    return templates.TemplateResponse(
        "items.html",
        {
            "request": request,
            "user": user,
            "items": items,
            "sku": sku,
            "name": name,
            "barcode": barcode,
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


# ============================================================
# Управление пользователями
# ============================================================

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

    target_user = db.get(User, user_id)

    if not target_user:
        raise HTTPException(status_code=404, detail="Пользователь не найден")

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

    form_data = await request.form()

    for permission in permissions:
        setattr(
            target_user,
            permission,
            permission in form_data
        )

    target_user.is_active = "is_active" in form_data

    db.commit()

    return RedirectResponse("/users", status_code=303)


# ============================================================
# Страница импорта и экспорта
# ============================================================

@app.get("/import-export", response_class=HTMLResponse)
def import_export_page(
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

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
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_import_items"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к импорту номенклатуры"
        )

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
        workbook = load_workbook(
            file.file,
            read_only=True,
            data_only=True
        )
        sheet = workbook.active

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

        rows_data = []
        seen_skus = set()
        seen_barcodes = {}
        skipped = 0
        errors = []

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

            if not sku and not name and not barcode:
                continue

            if not sku or not name:
                errors.append(
                    f"Строка {row_number}: не заполнен артикул или наименование"
                )
                continue

            if len(sku) > 100 or len(name) > 300 or len(barcode) > 100:
                errors.append(
                    f"Строка {row_number}: превышена допустимая длина поля"
                )
                continue

            if sku in seen_skus:
                skipped += 1
                continue

            seen_skus.add(sku)

            if barcode:
                if barcode in seen_barcodes:
                    errors.append(
                        f"Строка {row_number}: штрихкод "
                        f"{barcode} уже указан для артикула "
                        f"{seen_barcodes[barcode]}"
                    )
                    continue

                seen_barcodes[barcode] = sku

            rows_data.append({
                "sku": sku,
                "name": name,
                "barcode": barcode
            })

        workbook.close()

        if errors:
            result = (
                "Импорт отменён. Обнаружены ошибки:\n"
                + "\n".join(errors[:20])
            )

        else:
            skus = [row["sku"] for row in rows_data]

            existing_items = []

            if skus:
                existing_items = db.scalars(
                    select(Item).where(Item.sku.in_(skus))
                ).all()

            existing_by_sku = {
                item.sku: item
                for item in existing_items
            }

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

            if errors:
                result = (
                    "Импорт отменён. Обнаружены ошибки:\n"
                    + "\n".join(errors[:20])
                )

            else:
                added = 0
                updated = 0

                for row in rows_data:
                    sku = row["sku"]
                    name = row["name"]
                    barcode = row["barcode"]

                    existing_item = existing_by_sku.get(sku)

                    if existing_item:
                        if barcode and existing_item.barcode != barcode:
                            existing_item.barcode = barcode
                            updated += 1

                    else:
                        db.add(
                            Item(
                                sku=sku,
                                name=name,
                                barcode=barcode or None
                            )
                        )
                        added += 1

                db.commit()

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
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_import_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к импорту структуры ячеек"
        )

    workbook = None

    try:
        if not file.filename or not file.filename.lower().endswith(".xlsx"):
            raise ValueError(
                "Загрузите файл Excel с расширением .xlsx"
            )

        workbook = load_workbook(
            file.file,
            read_only=True,
            data_only=True
        )

        sheet = workbook.active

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

        if errors:
            result = (
                "Импорт отменён. Обнаружены ошибки:\n"
                + "\n".join(errors[:20])
            )

        elif not rows:
            result = "Импорт отменён: в файле нет данных для загрузки."

        else:
            unique_rows = list(dict.fromkeys(
                tuple(row) for row in rows
            ))

            created_racks = 0
            created_sections = 0
            created_levels = 0
            created_cells = 0

            existing_codes = set(
                db.scalars(
                    select(Location.code)
                ).all()
            )

            for (
                rack_number,
                section_number,
                level_number,
                cell_number
            ) in unique_rows:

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

                code = (
                    f"{rack_number:02d}-"
                    f"{section_number:02d}-"
                    f"{level_number:02d}-"
                    f"{cell_number}"
                )

                if code not in existing_codes:
                    db.add(
                        Location(
                            code=code,
                            level_id=level.id
                        )
                    )

                    existing_codes.add(code)
                    created_cells += 1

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
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_import_stock"):
        raise HTTPException(
            status_code=403,
            detail="Недостаточно прав для импорта остатков"
        )

    result = ""

    try:
        if not file.filename or not file.filename.lower().endswith(".xlsx"):
            raise ValueError("Нужен файл Excel с расширением .xlsx.")

        workbook = load_workbook(file.file, data_only=True)
        sheet = workbook.active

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

        rows_data = []

        for row_number, row in enumerate(
            sheet.iter_rows(min_row=2, max_col=4, values_only=True),
            start=2
        ):
            sku = str(row[0]).strip() if row[0] is not None else ""
            name = str(row[1]).strip() if row[1] is not None else ""
            address = str(row[2]).strip() if row[2] is not None else ""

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

        used_addresses = {}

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

            allow_mixed = (
                location.allow_mixed or location.code == "9999"
            )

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


# ============================================================
# Создание и редактирование номенклатуры
# ============================================================

@app.post("/items")
def create_item(
    request: Request,
    sku: str = Form(...),
    name: str = Form(...),
    barcode: str = Form(""),
    category_id: str = Form(""),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_add_items"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к добавлению номенклатуры"
        )

    sku = sku.strip()
    name = name.strip()
    barcode = barcode.strip() or None

    if not sku or not name:
        raise HTTPException(400, "Укажите артикул и наименование")

    category_id_value = int(category_id) if category_id.strip() else None

    if category_id_value is not None:
        category = db.get(ItemCategory, category_id_value)

        if not category:
            raise HTTPException(400, "Выбранная категория не найдена")

    existing = db.scalar(select(Item).where(Item.sku == sku))
    if existing:
        raise HTTPException(400, "Товар с таким артикулом уже существует")

    if barcode:
        existing_barcode = db.scalar(
            select(Item).where(Item.barcode == barcode)
        )
        if existing_barcode:
            raise HTTPException(400, "Такой штрихкод уже используется")

    db.add(Item(
        sku=sku,
        name=name,
        barcode=barcode,
        category_id=category_id_value
    ))
    db.commit()

    return RedirectResponse("/items", status_code=303)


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
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_edit_items"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к редактированию номенклатуры"
        )

    sku = sku.strip()
    name = name.strip()
    barcode = barcode.strip() or None

    if not sku or not name:
        raise HTTPException(400, "Укажите артикул и наименование")

    item = db.get(Item, item_id)
    if not item:
        raise HTTPException(404, "Товар не найден")

    category_id_value = int(category_id) if category_id.strip() else None

    if category_id_value is not None:
        category = db.get(ItemCategory, category_id_value)

        if not category:
            raise HTTPException(400, "Выбранная категория не найдена")

    existing = db.scalar(
        select(Item).where(
            Item.sku == sku,
            Item.id != item_id
        )
    )

    if existing:
        raise HTTPException(400, "Такой артикул уже используется")

    if barcode:
        existing_barcode = db.scalar(
            select(Item).where(
                Item.barcode == barcode,
                Item.id != item_id
            )
        )

        if existing_barcode:
            raise HTTPException(400, "Такой штрихкод уже используется")

    item.sku = sku
    item.name = name
    item.barcode = barcode
    item.category_id = category_id_value

    db.commit()

    return RedirectResponse("/items", status_code=303)


# ============================================================
# Создание структуры склада
# ============================================================

# Создаёт диапазон стеллажей и заданное количество секций в каждом новом стеллаже.
@app.post("/racks/create")
def create_rack(
    request: Request,
    number_from: int = Form(...),
    number_to: int = Form(...),
    sections_count: int = Form(10),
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

    if not (
        1 <= number_from <= 999
        and 1 <= number_to <= 999
        and number_from <= number_to
        and 1 <= sections_count <= 999
    ):
        raise HTTPException(
            status_code=400,
            detail="Укажите корректный диапазон стеллажей и количество секций от 1 до 999"
        )

    created = 0

    for rack_number in range(number_from, number_to + 1):
        existing = db.scalar(
            select(Rack).where(Rack.number == rack_number)
        )

        # Существующие стеллажи не изменяем.
        if existing:
            continue

        rack = Rack(
            number=rack_number,
            name=f"{rack_number:02d}"
        )
        db.add(rack)
        db.flush()

        for section_number in range(1, sections_count + 1):
            db.add(
                Section(
                    rack_id=rack.id,
                    number=section_number
                )
            )

        created += 1

    db.commit()

    return RedirectResponse(
    "/addresses",
    status_code=303
)

@app.post("/racks/{rack_id}/sections/create")
def create_section(
    rack_id: int,
    request: Request,
    section_number: int = Form(...),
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

    rack = db.get(Rack, rack_id)

    if not rack:
        raise HTTPException(
            status_code=404,
            detail="Стеллаж не найден"
        )

    if not 1 <= section_number <= 999:
        raise HTTPException(
            status_code=400,
            detail="Номер секции должен быть от 1 до 999"
        )

    existing = db.scalar(
        select(Section).where(
            Section.rack_id == rack_id,
            Section.number == section_number
        )
    )

    if existing:
        raise HTTPException(
            status_code=400,
            detail=f"Секция {section_number:02d} уже существует"
        )

    section = Section(
        rack_id=rack_id,
        number=section_number
    )

    db.add(section)
    db.commit()

    return RedirectResponse(
        "/addresses",
        status_code=303
    )


# Создаёт диапазон уровней в выбранной секции.
# Уже существующие уровни не дублируются и не удаляются.
@app.post("/sections/{section_id}/levels/create")
def create_levels(
    section_id: int,
    request: Request,
    level_from: int = Form(...),
    level_to: int = Form(...),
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

    if not (
        1 <= level_from <= 999
        and 1 <= level_to <= 999
        and level_from <= level_to
    ):
        raise HTTPException(
            status_code=400,
            detail="Укажите корректный диапазон уровней от 1 до 999"
        )

    section = db.get(Section, section_id)

    if not section:
        raise HTTPException(404, "Секция не найдена")

    existing_numbers = set(
        db.scalars(
            select(Level.number).where(Level.section_id == section_id)
        ).all()
    )

    created = 0

    for number in range(level_from, level_to + 1):
        if number not in existing_numbers:
            db.add(
                Level(
                    section_id=section_id,
                    number=number
                )
            )
            created += 1

    db.commit()

    return RedirectResponse(
        "/addresses",
        status_code=303
    )

@app.post("/racks/{rack_id}/levels/create")
def create_level_for_all_sections(
    rack_id: int,
    request: Request,
    level_number: int = Form(...),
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

    if not 1 <= level_number <= 999:
        raise HTTPException(
            status_code=400,
            detail="Номер уровня должен быть от 1 до 999"
        )

    rack = db.get(Rack, rack_id)

    if not rack:
        raise HTTPException(404, "Стеллаж не найден")

    rack_sections = db.scalars(
        select(Section).where(Section.rack_id == rack_id)
    ).all()

    created = 0

    for section in rack_sections:
        existing = db.scalar(
            select(Level.id).where(
                Level.section_id == section.id,
                Level.number == level_number
            )
        )

        if not existing:
            db.add(
                Level(
                    section_id=section.id,
                    number=level_number
                )
            )
            created += 1

    db.commit()

    return RedirectResponse(
        "/addresses",
        status_code=303
    )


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

    for cell_number in range(1, cells_count + 1):
        code = (
            f"{rack.number:02d}-"
            f"{section.number:02d}-"
            f"{level.number:02d}-"
            f"{cell_number}"
        )

        if code not in existing_codes:
            db.add(Location(code=code, level_id=level.id))

    db.commit()

    return RedirectResponse(
    "/addresses",
    status_code=303
)


# Массово создаёт структуру склада: стеллажи, секции, уровни и ячейки.
# Уже существующие элементы сохраняются.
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


# ============================================================
# Адреса складских ячеек
# ============================================================

@app.get("/addresses", response_class=HTMLResponse)
def addresses_page(
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_view_addresses"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к созданию ячеек"
        )

    racks = db.scalars(
        select(Rack).order_by(Rack.number)
    ).all()

    sections = db.scalars(
        select(Section).order_by(
            Section.rack_id,
            Section.number
        )
    ).all()

    levels = db.scalars(
        select(Level).order_by(
            Level.section_id,
            Level.number
        )
    ).all()

    all_locations = db.scalars(
        select(Location)
        .where(Location.level_id.is_not(None))
        .order_by(Location.code)
    ).all()

    return templates.TemplateResponse(
        "addresses.html",
        {
            "request": request,
            "user": user,
            "racks": racks,
            "sections": sections,
            "levels": levels,
            "all_locations": all_locations
        }
    )

# Изменяет настройку смешанного хранения ячейки.
@app.post("/locations/{location_id}/mixed")
def change_location_mixed(
    location_id: int,
    request: Request,
    allow_mixed: str = Form(...),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к настройкам ячеек"
        )

    if allow_mixed not in ("true", "false"):
        raise HTTPException(
            status_code=400,
            detail="Некорректное значение настройки"
        )

    location = db.get(Location, location_id)

    if not location:
        raise HTTPException(
            status_code=404,
            detail="Ячейка не найдена"
        )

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


# ============================================================
# Структура склада
# ============================================================

@app.get("/locations", response_class=HTMLResponse)
def locations_page(
    request: Request,
    created: int = 0,
    q: str = "",
    rack_id: str = "",
    section_id: str = "",
    level_number: str = "",
    storage_type: str = "",
    location_type: str = "",
    active_status: str = "",
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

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

    level_numbers = db.scalars(
        select(Level.number)
        .distinct()
        .order_by(Level.number)
    ).all()

    all_count = db.scalar(
        select(func.count(Location.id))
    ) or 0

    stmt = (
        select(Location)
        .outerjoin(Level, Location.level_id == Level.id)
        .outerjoin(Section, Level.section_id == Section.id)
        .outerjoin(Rack, Section.rack_id == Rack.id)
    )

    if q.strip():
        stmt = stmt.where(
            Location.code.ilike(f"%{q.strip()}%")
        )

    if rack_id.strip():
        rack_value = rack_id.strip().lstrip("0") or "0"

        if rack_value.isdigit():
            stmt = stmt.where(
                Rack.number == int(rack_value)
            )

    if section_id.strip():
        section_value = section_id.strip().lstrip("0") or "0"

        if section_value.isdigit():
            stmt = stmt.where(
                Section.number == int(section_value)
            )

    if level_number.strip():
        level_value = level_number.strip().lstrip("0") or "0"

        if level_value.isdigit():
            stmt = stmt.where(
                Level.number == int(level_value)
            )

    if storage_type == "mixed":
        stmt = stmt.where(Location.allow_mixed.is_(True))
    elif storage_type == "single":
        stmt = stmt.where(Location.allow_mixed.is_(False))

    if location_type.strip():
        stmt = stmt.where(
            Location.location_type == location_type
        )

    if active_status == "active":
        stmt = stmt.where(Location.is_active.is_(True))
    elif active_status == "inactive":
        stmt = stmt.where(Location.is_active.is_(False))

    locations = db.scalars(
        stmt.order_by(Location.code)
    ).all()

    all_locations = db.scalars(
        select(Location)
        .where(Location.level_id.is_not(None))
        .order_by(Location.code)
    ).all()

    return templates.TemplateResponse("locations.html", {
        "request": request,
        "user": user,
        "racks": racks,
        "sections": sections,
        "levels": levels,
        "level_numbers": level_numbers,
        "locations": locations,
        "all_locations": all_locations,
        "total_count": len(locations),
        "all_count": all_count,
        "created": created,
        "q": q,
        "selected_rack_id": rack_id,
        "selected_section_id": section_id,
        "selected_level_number": level_number,
        "selected_storage_type": storage_type,
        "selected_location_type": location_type,
        "selected_active_status": active_status
    })

@app.get("/locations/{location_id}", response_class=HTMLResponse)
def location_detail_page(
    location_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_view_structure"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к структуре склада"
        )

    # Получаем ячейку.
    location = db.get(Location, location_id)

    if not location:
        raise HTTPException(
            status_code=404,
            detail="Ячейка не найдена"
        )

    # Получаем расположение ячейки в структуре склада.
    structure = db.execute(
        select(
            Rack.number,
            Section.number,
            Level.number
        )
        .select_from(Location)
        .outerjoin(Level, Location.level_id == Level.id)
        .outerjoin(Section, Level.section_id == Section.id)
        .outerjoin(Rack, Section.rack_id == Rack.id)
        .where(Location.id == location_id)
    ).first()

    rack_number = structure[0] if structure else None
    section_number = structure[1] if structure else None
    level_number = structure[2] if structure else None

    # Получаем остатки товаров в ячейке.
    stock_rows = []

    if has_permission(user, "can_view_stock"):
        stock_rows = db.execute(
            select(Stock, Item)
            .join(Item, Stock.item_id == Item.id)
            .where(Stock.location_id == location_id)
            .order_by(Item.sku)
        ).all()

    # Получаем историю операций с этой ячейкой.
    movement_rows = []

    if has_permission(user, "can_view_history"):
        movement_rows = db.execute(
            select(Movement, Item)
            .join(Item, Movement.item_id == Item.id)
            .where(
                or_(
                    Movement.location_id == location_id,
                    Movement.from_location_id == location_id,
                    Movement.to_location_id == location_id
                )
            )
            .order_by(Movement.created_at.desc())
            .limit(100)
        ).all()

    return templates.TemplateResponse("location_detail.html", {
        "request": request,
        "user": user,
        "location": location,
        "rack_number": rack_number,
        "section_number": section_number,
        "level_number": level_number,
        "stock_rows": stock_rows,
        "movement_rows": movement_rows,
        "can_view_stock": has_permission(user, "can_view_stock"),
        "can_view_history": has_permission(user, "can_view_history"),
        "can_edit_location": has_permission(user, "can_create_locations")
    })


@app.post("/locations/{location_id}/update")
def update_location(
    location_id: int,
    request: Request,
    code: str = Form(...),
    location_type: str = Form("storage"),
    zone: str = Form(""),
    max_weight_kg: str = Form(""),
    width_cm: str = Form(""),
    height_cm: str = Form(""),
    length_cm: str = Form(""),
    allow_mixed: bool = Form(False),
    is_active: bool = Form(False),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к настройкам ячеек"
        )

    location = db.get(Location, location_id)

    if not location:
        raise HTTPException(
            status_code=404,
            detail="Ячейка не найдена"
        )

    code = code.strip()

    if not code:
        raise HTTPException(
            status_code=400,
            detail="Код ячейки не может быть пустым"
        )

    existing = db.scalar(
        select(Location).where(
            Location.code == code,
            Location.id != location_id
        )
    )

    if existing:
        raise HTTPException(
            status_code=400,
            detail="Ячейка с таким кодом уже существует"
        )

    allowed_types = {
        "storage",
        "receiving",
        "shipping",
        "buffer"
    }

    if location_type not in allowed_types:
        raise HTTPException(
            status_code=400,
            detail="Некорректный тип ячейки"
        )

    occupied = db.scalar(
        select(Stock).where(
            Stock.location_id == location.id,
            Stock.qty > 0
        ).limit(1)
    )

    if not is_active and occupied:
        raise HTTPException(
            status_code=400,
            detail="Нельзя отключить ячейку, в которой есть товар"
        )

    def parse_optional_number(value, field_name):
        value = value.strip().replace(",", ".")

        if not value:
            return None

        try:
            number = float(value)
        except ValueError:
            raise HTTPException(
                status_code=400,
                detail=f"Некорректное значение поля: {field_name}"
            )

        if number <= 0:
            raise HTTPException(
                status_code=400,
                detail=(
                    f"Значение поля «{field_name}» "
                    "должно быть больше нуля"
                )
            )

        return number

    location.code = code
    location.location_type = location_type
    location.zone = zone.strip() or None

    location.max_weight_kg = parse_optional_number(
        max_weight_kg,
        "Максимальный вес"
    )

    location.width_cm = parse_optional_number(
        width_cm,
        "Ширина"
    )

    location.height_cm = parse_optional_number(
        height_cm,
        "Высота"
    )

    location.length_cm = parse_optional_number(
        length_cm,
        "Длина"
    )

    location.allow_mixed = allow_mixed or code == "9999"
    location.is_active = is_active

    db.commit()

    return RedirectResponse(
        f"/locations/{location_id}",
        status_code=303
    )



# Создаёт отдельную ячейку без привязки к стеллажу и уровню.
@app.post("/locations/single/create")
def create_single_location(
    request: Request,
    code: str = Form(...),
    allow_mixed: str = Form("false"),
    location_type: str = Form("storage"),
    zone: str = Form(""),
    max_weight_kg: str = Form(""),
    width_cm: str = Form(""),
    height_cm: str = Form(""),
    length_cm: str = Form(""),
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
    zone = zone.strip() or None

    if not code:
        raise HTTPException(400, "Укажите адрес ячейки")

    if len(code) > 100:
        raise HTTPException(400, "Адрес не должен превышать 100 символов")

    if location_type not in ("storage", "receiving", "shipping", "buffer"):
        raise HTTPException(400, "Некорректный тип ячейки")

    existing_location = db.scalar(
        select(Location).where(Location.code == code)
    )

    if existing_location:
        raise HTTPException(
            status_code=400,
            detail="Ячейка с таким адресом уже существует"
        )

    def parse_measure(value, field_name):
        value = value.strip()

        if not value:
            return None

        try:
            number = float(value.replace(",", "."))
        except ValueError:
            raise HTTPException(
                status_code=400,
                detail=f"Некорректное значение поля: {field_name}"
            )

        if number <= 0:
            raise HTTPException(
                status_code=400,
                detail=f"{field_name}: значение должно быть больше нуля"
            )

        return number

    location = Location(
        code=code,
        allow_mixed=(allow_mixed == "true"),
        location_type=location_type,
        zone=zone,
        max_weight_kg=parse_measure(max_weight_kg, "Максимальный вес"),
        width_cm=parse_measure(width_cm, "Ширина"),
        height_cm=parse_measure(height_cm, "Высота"),
        length_cm=parse_measure(length_cm, "Длина"),
        is_active=True
    )

    db.add(location)
    db.commit()

    return RedirectResponse("/addresses", status_code=303)

@app.post("/locations/{location_id}/edit")
def edit_location(
    location_id: int,
    request: Request,
    code: str = Form(...),
    allow_mixed: str = Form("false"),
    location_type: str = Form("storage"),
    zone: str = Form(""),
    max_weight_kg: str = Form(""),
    width_cm: str = Form(""),
    height_cm: str = Form(""),
    length_cm: str = Form(""),
    is_active: str = Form("true"),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_create_locations"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к настройке ячеек"
        )

    location = db.get(Location, location_id)

    if not location:
        raise HTTPException(404, "Ячейка не найдена")

    code = code.strip()

    if not code or len(code) > 100:
        raise HTTPException(400, "Проверьте адрес ячейки")

    duplicate = db.scalar(
        select(Location).where(
            Location.code == code,
            Location.id != location_id
        )
    )

    if duplicate:
        raise HTTPException(400, "Такой адрес уже существует")

    if location_type not in ("storage", "receiving", "shipping", "buffer"):
        raise HTTPException(400, "Некорректный тип ячейки")

    def parse_measure(value, field_name):
        value = value.strip()

        if not value:
            return None

        try:
            number = float(value.replace(",", "."))
        except ValueError:
            raise HTTPException(
                status_code=400,
                detail=f"Некорректное значение поля: {field_name}"
            )

        if number <= 0:
            raise HTTPException(
                status_code=400,
                detail=f"{field_name}: значение должно быть больше нуля"
            )

        return number

    location.code = code
    location.allow_mixed = (allow_mixed == "true")
    location.location_type = location_type
    location.zone = zone.strip() or None
    location.max_weight_kg = parse_measure(max_weight_kg, "Максимальный вес")
    location.width_cm = parse_measure(width_cm, "Ширина")
    location.height_cm = parse_measure(height_cm, "Высота")
    location.length_cm = parse_measure(length_cm, "Длина")
    location.is_active = (is_active == "true")

    db.commit()

    return RedirectResponse("/locations", status_code=303)


# УСТАРЕВШИЙ маршрут: создаёт фиксированный набор ячеек без привязки к уровням.
@app.post("/locations/generate")
def generate_locations(
    request: Request,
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

    existing_codes = set(
        db.scalars(select(Location.code)).all()
    )

    new_locations = []

    for rack in range(1, 11):
        for section in range(1, 11):
            for level in range(1, 5):
                for cell in range(1, 5):
                    code = f"{rack:02d}-{section:02d}-{level:02d}-{cell}"

                    if code not in existing_codes:
                        new_locations.append(
                            Location(code=code)
                        )

    db.add_all(new_locations)
    db.commit()

    return RedirectResponse(
        f"/locations?created={len(new_locations)}",
        status_code=303
    )


# ============================================================
# Авторизация
# ============================================================

@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    return templates.TemplateResponse(
        "login.html",
        {"request": request, "error": None}
    )


@app.post("/login")
def login(
    request: Request,
    username: str = Form(...),
    password: str = Form(...),
    db: Session = Depends(get_db)
):
    user = db.scalar(
        select(User).where(User.username == username.strip())
    )

    if not user or not user.is_active or not verify_password(password, user.password_hash):
        return templates.TemplateResponse(
            "login.html",
            {
                "request": request,
                "error": "Неверный логин или пароль"
            },
            status_code=401
        )

    request.session.clear()
    request.session["user_id"] = user.id

    return RedirectResponse("/", status_code=303)


@app.post("/logout")
def logout(request: Request):
    request.session.clear()
    return RedirectResponse("/login", status_code=303)


# ============================================================
# Приход и расход
# ============================================================


@app.get("/operation/{kind}", response_class=HTMLResponse)
def operation_page(
    kind: str,
    request: Request,
    ok: int = 0,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if kind not in ("in", "out"):
        raise HTTPException(status_code=404)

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

    locations = db.scalars(
        select(Location)
        .where(Location.is_active == True)
        .order_by(Location.code)
    ).all()

    strategy = None

    if kind == "in":
        strategy = db.scalar(
            select(WMSStrategy).where(
                WMSStrategy.name == "putaway"
            )
        )

    return templates.TemplateResponse(
        "operation.html",
        {
            "request": request,
            "user": user,
            "kind": kind,
            "ok": ok,
            "locations": locations,
            "strategy": strategy
        }
    )


# Находит товар по штрихкоду для веб-формы прихода и расхода.
@app.get("/operation/item-by-barcode/{barcode}")
def operation_item_by_barcode(
    barcode: str,
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        raise HTTPException(
            status_code=401,
            detail="Необходима авторизация"
        )

    barcode = barcode.strip()

    if not barcode:
        return {"found": False}

    item = db.scalar(
        select(Item).where(Item.barcode == barcode)
    )

    if not item:
        return {"found": False}

    return {
        "found": True,
        "sku": item.sku,
        "name": item.name,
        "barcode": item.barcode
    }

@app.post("/operation/{kind}")
def operation(
    kind: str,
    request: Request,
    sku: str = Form(""),
    barcode: str = Form(""),
    name: str = Form(""),
    location_code: str = Form(...),
    quantity: float = Form(...),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if kind == "in" and not has_permission(user, "can_receive"):
        raise HTTPException(
            403,
            detail="Нет доступа к приходу товаров"
        )

    if kind == "out" and not has_permission(user, "can_ship"):
        raise HTTPException(
            403,
            detail="Нет доступа к расходу товаров"
        )

    if kind not in ("in", "out"):
        raise HTTPException(404)

    sku = sku.strip()
    barcode = barcode.strip()
    name = name.strip()
    location_code = location_code.strip()

    if not location_code or quantity <= 0:
        raise HTTPException(
            400,
            "Укажите ячейку и положительное количество"
        )

    try:
        # Если введён штрихкод — обязательно проверяем его.
        if barcode:
            item = db.scalar(
                select(Item).where(Item.barcode == barcode)
            )

            if not item:
                raise ValueError(
                    f"Товар со штрихкодом {barcode} не найден"
                )

            if sku and item.sku != sku:
                raise ValueError(
                    "Штрихкод не соответствует выбранному товару"
                )

            sku = item.sku

        else:
            if not sku:
                raise ValueError(
                    "Укажите SKU или отсканируйте штрихкод"
                )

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

        # Находим и блокируем ячейку.
        location = db.scalar(
            select(Location)
            .where(Location.code == location_code)
            .with_for_update()
        )

        if not location:
            raise ValueError(
                f"Ячейка {location_code} не найдена. "
                "Сначала создайте её в структуре склада."
            )

        validate_location(location, kind)

        # Проверяем стратегию Putaway.
        putaway_enabled = False

        if kind == "in":
            strategy = db.scalar(
                select(WMSStrategy).where(
                    WMSStrategy.name == "putaway"
                )
            )

            putaway_enabled = bool(
                strategy and strategy.is_enabled
            )

            if putaway_enabled:
                location_type = location.location_type or "storage"

                if location_type not in ("receiving", "buffer"):
                    raise ValueError(
                        "При включённом Putaway приход разрешён "
                        "только в ячейки типов receiving или buffer"
                    )

        # Получаем остаток товара.
        stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == location.id
            )
            .with_for_update()
        )

        if kind == "out":

            if not stock or stock.qty < quantity:
                available = stock.qty if stock else 0

                raise ValueError(
                    f"Недостаточно товара. "
                    f"В ячейке доступно: {available}"
                )

            stock.qty -= quantity

        else:

            allow_mixed = (
                location.allow_mixed
                or location.code == "9999"
            )

            if not allow_mixed:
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

            if not stock:
                stock = Stock(
                    item_id=item.id,
                    location_id=location.id,
                    qty=0
                )

                db.add(stock)

            stock.qty += quantity

        # Записываем движение товара.
        movement = Movement(
            item_id=item.id,
            location_id=location.id,
            from_location_id=location.id if kind == "out" else None,
            to_location_id=location.id if kind == "in" else None,
            qty=quantity,
            kind=kind,
            user_id=user.id
        )

        db.add(movement)

        # Создаём задание Putaway после веб-прихода.
        if (
            kind == "in"
            and putaway_enabled
            and location.location_type in ("receiving", "buffer")
        ):
            db.flush()

            recommended_location = recommend_putaway_location(
                db,
                item
            )

            task = PutawayTask(
                source_movement_id=movement.id,
                item_id=item.id,
                source_location_id=location.id,
                qty=quantity,
                recommended_to_location_id=(
                    recommended_location.id
                    if recommended_location
                    else None
                ),
                status="pending"
            )

            db.add(task)

        db.commit()

        return RedirectResponse(
            f"/operation/{kind}?ok=1",
            status_code=303
        )

    except ValueError as error:
        db.rollback()

        raise HTTPException(
            400,
            detail=str(error)
        )

    except Exception:
        db.rollback()
        raise








# ============================================================
# Документы прихода: черновики, проведение и печать
# ============================================================


def require_receipt_access(request: Request, db: Session):
    """Проверяет авторизацию и право оформлять приходные документы."""
    user = current_user(request, db)
    if not user:
        return None
    if not has_permission(user, "can_receive"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к документам прихода"
        )
    return user


def get_receipt_document_or_404(db: Session, document_id: int):
    document = db.get(ReceiptDocument, document_id)
    if not document:
        raise HTTPException(
            status_code=404,
            detail="Документ прихода не найден"
        )
    return document


@app.get("/receipts", response_class=HTMLResponse)
def receipt_documents_page(
    request: Request,
    status: str = "",
    db: Session = Depends(get_db)
):
    user = require_receipt_access(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

    query = select(ReceiptDocument).order_by(
        ReceiptDocument.created_at.desc(),
        ReceiptDocument.id.desc()
    )
    if status in ("draft", "posted"):
        query = query.where(ReceiptDocument.status == status)

    documents = db.scalars(query).all()

    return templates.TemplateResponse(
        "receipt_documents.html",
        {
            "request": request,
            "user": user,
            "documents": documents,
            "status": status
        }
    )


@app.get("/receipts/new")
def create_receipt_document_page(
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_receipt_access(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

    now = datetime.now()
    document = ReceiptDocument(
        number="TEMP-" + secrets.token_hex(8).upper(),
        status="draft",
        created_by_user_id=user.id
    )
    db.add(document)
    db.flush()
    document.number = f"ПР-{now:%Y%m%d}-{document.id:06d}"
    db.commit()

    return RedirectResponse(
        f"/receipts/{document.id}",
        status_code=303
    )


@app.get("/receipts/item-lookup")
def receipt_item_lookup(
    request: Request,
    code: str = "",
    db: Session = Depends(get_db)
):
    user = require_receipt_access(request, db)
    if not user:
        raise HTTPException(status_code=401, detail="Необходима авторизация")

    code = code.strip()
    if not code:
        return {"found": False}

    item = db.scalar(select(Item).where(Item.barcode == code))
    if not item:
        item = db.scalar(select(Item).where(Item.sku == code))

    if not item:
        return {"found": False}

    return {
        "found": True,
        "id": item.id,
        "sku": item.sku,
        "name": item.name,
        "barcode": item.barcode or ""
    }


@app.get("/receipts/{document_id}", response_class=HTMLResponse)
def receipt_document_edit_page(
    document_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_receipt_access(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

    document = get_receipt_document_or_404(db, document_id)
    locations = db.scalars(
        select(Location)
        .where(Location.is_active == True)
        .order_by(Location.code)
    ).all()

    return templates.TemplateResponse(
        "receipt_document_form.html",
        {
            "request": request,
            "user": user,
            "document": document,
            "locations": locations
        }
    )


@app.post("/receipts/{document_id}/save")
def save_receipt_document(
    document_id: int,
    request: Request,
    supplier: str = Form(""),
    comment: str = Form(""),
    line_sku: list[str] = Form([]),
    line_barcode: list[str] = Form([]),
    line_name: list[str] = Form([]),
    line_qty: list[str] = Form([]),
    line_location: list[str] = Form([]),
    db: Session = Depends(get_db)
):
    user = require_receipt_access(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

    document = db.scalar(
        select(ReceiptDocument)
        .where(ReceiptDocument.id == document_id)
        .with_for_update()
    )
    if not document:
        raise HTTPException(status_code=404, detail="Документ не найден")
    if document.status != "draft":
        raise HTTPException(
            status_code=400,
            detail="Проведённый документ нельзя редактировать"
        )

    try:
        document.supplier = supplier.strip() or None
        document.comment = comment.strip() or None

        # Полностью пересобираем строки черновика в одной транзакции.
        document.lines.clear()
        db.flush()

        max_rows = max(
            len(line_sku),
            len(line_barcode),
            len(line_name),
            len(line_qty),
            len(line_location)
        )

        position = 0
        for index in range(max_rows):
            sku = line_sku[index].strip() if index < len(line_sku) else ""
            barcode = line_barcode[index].strip() if index < len(line_barcode) else ""
            name = line_name[index].strip() if index < len(line_name) else ""
            qty_text = line_qty[index].strip() if index < len(line_qty) else ""
            location_code = line_location[index].strip() if index < len(line_location) else ""

            if not any((sku, barcode, name, qty_text, location_code)):
                continue

            if not (sku or barcode):
                raise ValueError(f"В строке {index + 1} укажите SKU или штрихкод")
            if not qty_text:
                raise ValueError(f"В строке {index + 1} не указано количество")
            if not location_code:
                raise ValueError(f"В строке {index + 1} не указана ячейка")

            try:
                quantity = float(qty_text.replace(",", "."))
            except ValueError:
                raise ValueError(f"В строке {index + 1} некорректное количество")

            if quantity <= 0:
                raise ValueError(f"В строке {index + 1} количество должно быть больше нуля")

            item = None
            if barcode:
                item = db.scalar(
                    select(Item).where(Item.barcode == barcode)
                )
                if item and sku and item.sku != sku:
                    raise ValueError(
                        f"В строке {index + 1} штрихкод не соответствует SKU"
                    )
                if not item:
                    raise ValueError(
                        f"В строке {index + 1} товар со штрихкодом {barcode} не найден"
                    )

            if not item and sku:
                item = db.scalar(select(Item).where(Item.sku == sku))

            if not item:
                if not sku:
                    raise ValueError(f"В строке {index + 1} товар не найден")
                item = Item(
                    sku=sku,
                    name=name or sku,
                    barcode=barcode or None
                )
                db.add(item)
                db.flush()
            elif name and item.name != name:
                item.name = name

            # Проверяем, что ячейка существует и активна уже при сохранении.
            location = db.scalar(
                select(Location).where(Location.code == location_code)
            )
            if not location:
                raise ValueError(
                    f"В строке {index + 1} ячейка {location_code} не найдена"
                )
            validate_location(location, "in")

            position += 1
            document.lines.append(
                ReceiptDocumentLine(
                    position=position,
                    item_id=item.id,
                    sku=item.sku,
                    barcode=item.barcode,
                    name=item.name,
                    qty=quantity,
                    location_code=location.code
                )
            )

        document.updated_at = datetime.now()
        db.commit()

        return RedirectResponse(
            f"/receipts/{document.id}?saved=1",
            status_code=303
        )

    except ValueError as error:
        db.rollback()
        raise HTTPException(status_code=400, detail=str(error))
    except Exception:
        db.rollback()
        raise

@app.post("/receipts/{document_id}/delete")
def delete_receipt_document(
    document_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_receipt_access(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

    document = db.scalar(
        select(ReceiptDocument)
        .where(ReceiptDocument.id == document_id)
        .with_for_update()
    )

    if not document:
        raise HTTPException(
            status_code=404,
            detail="Документ прихода не найден"
        )

    if document.status != "draft":
        raise HTTPException(
            status_code=400,
            detail="Удалять можно только черновики. Проведённые документы сохраняются в истории."
        )

    try:
        db.delete(document)
        db.commit()

        return RedirectResponse(
            "/receipts?deleted=1",
            status_code=303
        )

    except Exception:
        db.rollback()
        raise

@app.post("/receipts/{document_id}/post")
def post_receipt_document(
    document_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_receipt_access(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

    document = db.scalar(
        select(ReceiptDocument)
        .where(ReceiptDocument.id == document_id)
        .with_for_update()
    )
    if not document:
        raise HTTPException(status_code=404, detail="Документ не найден")
    if document.status != "draft":
        raise HTTPException(
            status_code=400,
            detail="Документ уже проведён или недоступен для проведения"
        )

    try:
        # Сначала сохраняем изменения формы. Проведение выполняется только
        # по последней сохранённой версии черновика.
        lines = db.scalars(
            select(ReceiptDocumentLine)
            .where(ReceiptDocumentLine.document_id == document.id)
            .order_by(ReceiptDocumentLine.position)
            .with_for_update()
        ).all()

        if not lines:
            raise ValueError("Нельзя провести пустой документ. Добавьте хотя бы одну позицию.")

        strategy = db.scalar(
            select(WMSStrategy).where(WMSStrategy.name == "putaway")
        )
        putaway_enabled = bool(strategy and strategy.is_enabled)

        for line in lines:
            if line.qty <= 0:
                raise ValueError(f"Количество товара {line.sku} должно быть больше нуля")

            item = db.get(Item, line.item_id)
            if not item:
                raise ValueError(f"Товар {line.sku} больше не существует")

            location = db.scalar(
                select(Location)
                .where(Location.code == line.location_code)
                .with_for_update()
            )
            if not location:
                raise ValueError(f"Ячейка {line.location_code} не найдена")

            validate_location(location, "in")

            if putaway_enabled:
                location_type = location.location_type or "storage"
                if location_type not in ("receiving", "buffer"):
                    raise ValueError(
                        "При включённом Putaway приход разрешён только "
                        "в ячейки типов receiving или buffer. "
                        f"Проверьте ячейку {location.code}."
                    )

            stock = db.scalar(
                select(Stock)
                .where(
                    Stock.item_id == item.id,
                    Stock.location_id == location.id
                )
                .with_for_update()
            )

            allow_mixed = location.allow_mixed or location.code == "9999"
            if not allow_mixed:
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
                        f"Ячейка {location.code} уже занята другим товаром"
                    )

            if not stock:
                stock = Stock(
                    item_id=item.id,
                    location_id=location.id,
                    qty=0
                )
                db.add(stock)
            stock.qty += line.qty

            movement = Movement(
                item_id=item.id,
                location_id=location.id,
                from_location_id=None,
                to_location_id=location.id,
                qty=line.qty,
                kind="in",
                user_id=user.id,
                receipt_document_id=document.id
            )
            db.add(movement)
            db.flush()

            if (
                putaway_enabled
                and location.location_type in ("receiving", "buffer")
            ):
                recommended_location = recommend_putaway_location(db, item)
                db.add(
                    PutawayTask(
                        source_movement_id=movement.id,
                        item_id=item.id,
                        source_location_id=location.id,
                        qty=line.qty,
                        recommended_to_location_id=(
                            recommended_location.id
                            if recommended_location else None
                        ),
                        status="pending"
                    )
                )

        document.status = "posted"
        document.posted_at = datetime.now()
        document.posted_by_user_id = user.id
        document.updated_at = datetime.now()
        db.commit()

        return RedirectResponse(
            f"/receipts/{document.id}/print?posted=1",
            status_code=303
        )

    except ValueError as error:
        db.rollback()
        raise HTTPException(status_code=400, detail=str(error))
    except Exception:
        db.rollback()
        raise


@app.get("/receipts/{document_id}/print", response_class=HTMLResponse)
def print_receipt_document(
    document_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_receipt_access(request, db)
    if not user:
        return RedirectResponse("/login", status_code=303)

    document = get_receipt_document_or_404(db, document_id)
    if document.status != "posted":
        raise HTTPException(
            status_code=400,
            detail="Печатная форма доступна после проведения документа"
        )

    return templates.TemplateResponse(
        "receipt_document_print.html",
        {
            "request": request,
            "user": user,
            "document": document
        }
    )

# ============================================================
# Документы расхода: черновики, проведение и печать
# ============================================================


def require_dispatch_access(request: Request, db: Session):
    """Проверяет авторизацию и право оформлять расходные документы."""
    user = current_user(request, db)

    if not user:
        return None

    if not has_permission(user, "can_ship"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к документам расхода"
        )

    return user


def get_dispatch_document_or_404(db: Session, document_id: int):
    document = db.get(DispatchDocument, document_id)

    if not document:
        raise HTTPException(
            status_code=404,
            detail="Документ расхода не найден"
        )

    return document


@app.get("/dispatches", response_class=HTMLResponse)
def dispatch_documents_page(
    request: Request,
    status: str = "",
    db: Session = Depends(get_db)
):
    user = require_dispatch_access(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    query = select(DispatchDocument).order_by(
        DispatchDocument.created_at.desc(),
        DispatchDocument.id.desc()
    )

    if status in ("draft", "posted"):
        query = query.where(DispatchDocument.status == status)

    documents = db.scalars(query).all()

    return templates.TemplateResponse(
        "dispatch_documents.html",
        {
            "request": request,
            "user": user,
            "documents": documents,
            "status": status
        }
    )


@app.get("/dispatches/new")
def create_dispatch_document_page(
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_dispatch_access(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    now = datetime.now()

    document = DispatchDocument(
        number="TEMP-" + secrets.token_hex(8).upper(),
        status="draft",
        created_by_user_id=user.id
    )

    db.add(document)
    db.flush()

    document.number = f"РС-{now:%Y%m%d}-{document.id:06d}"

    db.commit()

    return RedirectResponse(
        f"/dispatches/{document.id}",
        status_code=303
    )


@app.get("/dispatches/item-lookup")
def dispatch_item_lookup(
    request: Request,
    code: str = "",
    db: Session = Depends(get_db)
):
    user = require_dispatch_access(request, db)

    if not user:
        raise HTTPException(
            status_code=401,
            detail="Необходима авторизация"
        )

    code = code.strip()

    if not code:
        return {"found": False}

    item = db.scalar(
        select(Item).where(Item.barcode == code)
    )

    if not item:
        item = db.scalar(
            select(Item).where(Item.sku == code)
        )

    if not item:
        return {"found": False}

    return {
        "found": True,
        "id": item.id,
        "sku": item.sku,
        "name": item.name,
        "barcode": item.barcode or ""
    }


@app.get("/dispatches/{document_id}", response_class=HTMLResponse)
def dispatch_document_edit_page(
    document_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_dispatch_access(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    document = get_dispatch_document_or_404(db, document_id)

    locations = db.scalars(
        select(Location)
        .where(Location.is_active == True)
        .order_by(Location.code)
    ).all()

    return templates.TemplateResponse(
        "dispatch_document_form.html",
        {
            "request": request,
            "user": user,
            "document": document,
            "locations": locations
        }
    )


@app.post("/dispatches/{document_id}/save")
def save_dispatch_document(
    document_id: int,
    request: Request,
    recipient: str = Form(""),
    comment: str = Form(""),
    line_sku: list[str] = Form([]),
    line_barcode: list[str] = Form([]),
    line_name: list[str] = Form([]),
    line_qty: list[str] = Form([]),
    line_location: list[str] = Form([]),
    db: Session = Depends(get_db)
):
    user = require_dispatch_access(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    document = db.scalar(
        select(DispatchDocument)
        .where(DispatchDocument.id == document_id)
        .with_for_update()
    )

    if not document:
        raise HTTPException(
            status_code=404,
            detail="Документ не найден"
        )

    if document.status != "draft":
        raise HTTPException(
            status_code=400,
            detail="Проведённый документ нельзя редактировать"
        )

    try:
        document.recipient = recipient.strip() or None
        document.comment = comment.strip() or None

        # Пересобираем строки черновика.
        document.lines.clear()
        db.flush()

        max_rows = max(
            len(line_sku),
            len(line_barcode),
            len(line_name),
            len(line_qty),
            len(line_location)
        )

        position = 0

        for index in range(max_rows):
            sku = (
                line_sku[index].strip()
                if index < len(line_sku) else ""
            )

            barcode = (
                line_barcode[index].strip()
                if index < len(line_barcode) else ""
            )

            name = (
                line_name[index].strip()
                if index < len(line_name) else ""
            )

            qty_text = (
                line_qty[index].strip()
                if index < len(line_qty) else ""
            )

            location_code = (
                line_location[index].strip()
                if index < len(line_location) else ""
            )

            if not any((sku, barcode, name, qty_text, location_code)):
                continue

            if not (sku or barcode):
                raise ValueError(
                    f"В строке {index + 1} укажите SKU или штрихкод"
                )

            if not qty_text:
                raise ValueError(
                    f"В строке {index + 1} не указано количество"
                )

            if not location_code:
                raise ValueError(
                    f"В строке {index + 1} не указана исходная ячейка"
                )

            try:
                quantity = float(qty_text.replace(",", "."))
            except ValueError:
                raise ValueError(
                    f"В строке {index + 1} некорректное количество"
                )

            if not isfinite(quantity) or quantity <= 0:
                raise ValueError(
                    f"В строке {index + 1} укажите корректное "
                    f"положительное количество"
                )

            item = None

            if barcode:
                item = db.scalar(
                    select(Item).where(Item.barcode == barcode)
                )

                if item and sku and item.sku != sku:
                    raise ValueError(
                        f"В строке {index + 1} штрихкод не соответствует SKU"
                    )

                if not item:
                    raise ValueError(
                        f"В строке {index + 1} товар со штрихкодом "
                        f"{barcode} не найден"
                    )

            if not item and sku:
                item = db.scalar(
                    select(Item).where(Item.sku == sku)
                )

            if not item:
                raise ValueError(
                    f"В строке {index + 1} товар {sku or barcode} не найден"
                )

            location = db.scalar(
                select(Location).where(
                    Location.code == location_code
                )
            )

            if not location:
                raise ValueError(
                    f"В строке {index + 1} ячейка "
                    f"{location_code} не найдена"
                )

            validate_location(location, "out")

            position += 1

            document.lines.append(
                DispatchDocumentLine(
                    position=position,
                    item_id=item.id,
                    sku=item.sku,
                    barcode=item.barcode,
                    name=item.name,
                    qty=quantity,
                    location_code=location.code
                )
            )

        document.updated_at = datetime.now()

        db.commit()

        return RedirectResponse(
            f"/dispatches/{document.id}?saved=1",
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


@app.post("/dispatches/{document_id}/delete")
def delete_dispatch_document(
    document_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_dispatch_access(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    document = db.scalar(
        select(DispatchDocument)
        .where(DispatchDocument.id == document_id)
        .with_for_update()
    )

    if not document:
        raise HTTPException(
            status_code=404,
            detail="Документ не найден"
        )

    if document.status != "draft":
        raise HTTPException(
            status_code=400,
            detail="Можно удалить только черновик"
        )

    db.delete(document)
    db.commit()

    return RedirectResponse(
        "/dispatches",
        status_code=303
    )


@app.post("/dispatches/{document_id}/post")
def post_dispatch_document(
    document_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_dispatch_access(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    document = db.scalar(
        select(DispatchDocument)
        .where(DispatchDocument.id == document_id)
        .with_for_update()
    )

    if not document:
        raise HTTPException(
            status_code=404,
            detail="Документ не найден"
        )

    if document.status != "draft":
        raise HTTPException(
            status_code=400,
            detail="Документ уже проведён или недоступен для проведения"
        )

    try:
        lines = db.scalars(
            select(DispatchDocumentLine)
            .where(
                DispatchDocumentLine.document_id == document.id
            )
            .order_by(DispatchDocumentLine.position)
            .with_for_update()
        ).all()

        if not lines:
            raise ValueError(
                "Нельзя провести пустой документ. Добавьте хотя бы одну позицию."
            )

        # Сначала проверяем все строки и суммируем потребность
        # по каждой паре товар + исходная ячейка.
        requirements = {}
        line_data = {}

        for line in lines:
            if not isfinite(line.qty) or line.qty <= 0:
                raise ValueError(
                    f"Количество товара {line.sku} должно быть "
                    f"корректным положительным числом"
                )

            item = db.get(Item, line.item_id)

            if not item:
                raise ValueError(
                    f"Товар {line.sku} больше не существует"
                )

            location = db.scalar(
                select(Location)
                .where(Location.code == line.location_code)
                .with_for_update()
            )

            if not location:
                raise ValueError(
                    f"Ячейка {line.location_code} не найдена"
                )

            validate_location(location, "out")

            key = (item.id, location.id)

            requirements[key] = (
                requirements.get(key, 0) + line.qty
            )

            line_data[line.id] = (item, location)

        # Проверяем суммарные остатки до выполнения списаний.
        locked_stocks = {}

        for (item_id, location_id), required_qty in requirements.items():
            stock = db.scalar(
                select(Stock)
                .where(
                    Stock.item_id == item_id,
                    Stock.location_id == location_id
                )
                .with_for_update()
            )

            if not stock or stock.qty < required_qty:
                item = db.get(Item, item_id)
                location = db.get(Location, location_id)

                available = stock.qty if stock else 0

                raise ValueError(
                    f"Недостаточно товара {item.sku} в ячейке "
                    f"{location.code}. Требуется: {required_qty}, "
                    f"доступно: {available}"
                )

            locked_stocks[(item_id, location_id)] = stock

        # Все остатки проверены. Выполняем списание.
        for line in lines:
            item, location = line_data[line.id]

            stock = locked_stocks[(item.id, location.id)]
            stock.qty -= line.qty

            movement = Movement(
                item_id=item.id,
                location_id=location.id,
                from_location_id=location.id,
                to_location_id=None,
                qty=line.qty,
                kind="out",
                user_id=user.id,
                dispatch_document_id=document.id
            )

            db.add(movement)

        now = datetime.now()

        document.status = "posted"
        document.posted_at = now
        document.posted_by_user_id = user.id
        document.updated_at = now

        db.commit()

        return RedirectResponse(
            f"/dispatches/{document.id}/print?posted=1",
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


@app.get(
    "/dispatches/{document_id}/print",
    response_class=HTMLResponse
)
def print_dispatch_document(
    document_id: int,
    request: Request,
    db: Session = Depends(get_db)
):
    user = require_dispatch_access(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    document = get_dispatch_document_or_404(db, document_id)

    if document.status != "posted":
        raise HTTPException(
            status_code=400,
            detail="Печатная форма доступна после проведения документа"
        )

    return templates.TemplateResponse(
        "dispatch_document_print.html",
        {
            "request": request,
            "user": user,
            "document": document
        }
    )


# ============================================================
# Остатки
# ============================================================


@app.get("/stock", response_class=HTMLResponse)
def stock_page(
    request: Request,
    location: str = "",
    name: str = "",
    barcode: str = "",
    sku: str = "",
    category_id: int = 0,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_view_stock"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к остаткам"
        )

    stmt = (
        select(
            Stock,
            ItemCategory.name.label("category_name")
        )
        .join(Stock.item)
        .join(Stock.location)
        .outerjoin(
            ItemCategory,
            Item.category_id == ItemCategory.id
        )
        .order_by(Location.code, Item.sku)
    )

    if location.strip():
        stmt = stmt.where(
            Location.code.ilike(f"%{location.strip()}%")
        )

    if name.strip():
        stmt = stmt.where(
            Item.name.ilike(f"%{name.strip()}%")
        )

    if barcode.strip():
        stmt = stmt.where(
            Item.barcode.ilike(f"%{barcode.strip()}%")
        )

    if sku.strip():
        stmt = stmt.where(
            Item.sku.ilike(f"%{sku.strip()}%")
        )

    if category_id:
        stmt = stmt.where(
            Item.category_id == category_id
        )

    rows = db.execute(stmt.limit(500)).all()

    categories = db.scalars(
        select(ItemCategory).order_by(ItemCategory.name)
    ).all()

    return templates.TemplateResponse(
        "stock.html",
        {
            "request": request,
            "user": user,
            "rows": rows,
            "categories": categories,
            "location": location,
            "name": name,
            "barcode": barcode,
            "sku": sku,
            "category_id": category_id
        }
    )



# ============================================================
# Перемещение товаров
# ============================================================

@app.get("/transfer", response_class=HTMLResponse)
def transfer_page(
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к перемещению товаров"
        )

    items = db.scalars(
        select(Item).order_by(Item.sku)
    ).all()

    locations = db.scalars(
        select(Location).order_by(Location.code)
    ).all()

    stocks = db.scalars(
        select(Stock)
        .where(Stock.qty > 0)
        .order_by(Stock.location_id)
    ).all()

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

def recommend_putaway_location(db: Session, item: Item):
    """
    Подбирает рекомендуемую ячейку для размещения товара.

    Приоритет:
    1. Ячейки storage, где уже хранится этот SKU.
    2. Среди них — ячейка с наибольшим количеством этого SKU.
    3. Если таких ячеек нет — первая свободная ячейка storage
       по порядку адреса.
    4. Если подходящих ячеек нет — возвращает None.
    """

    # 1. Ищем ячейки, где уже хранится этот SKU.
    same_sku_locations = db.execute(
        select(Location, Stock.qty)
        .join(Stock, Stock.location_id == Location.id)
        .where(
            Stock.item_id == item.id,
            Stock.qty > 0,
            Location.is_active == True,
            Location.location_type == "storage"
        )
        .order_by(Stock.qty.desc(), Location.code)
    ).all()

    # Если нашли этот SKU — рекомендуем наиболее заполненную ячейку.
    if same_sku_locations:
        return same_sku_locations[0][0]

    # 2. Ищем свободные ячейки хранения.
    storage_locations = db.scalars(
        select(Location)
        .where(
            Location.is_active == True,
            Location.location_type == "storage"
        )
        .order_by(Location.code)
    ).all()

    for location in storage_locations:

        # Проверяем, есть ли в ячейке другой товар.
        other_stock = db.scalar(
            select(Stock)
            .where(
                Stock.location_id == location.id,
                Stock.item_id != item.id,
                Stock.qty > 0
            )
            .limit(1)
        )

        # Ячейка подходит, если она свободна
        # или в ней разрешено смешанное хранение.
        if not other_stock or location.allow_mixed:
            return location

    # 3. Подходящих ячеек нет.
    return None

@app.get("/putaway", response_class=HTMLResponse)
def putaway_operation_page(
    request: Request,
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к размещению товаров"
        )

    # Получаем задания, ожидающие размещения или выполняющиеся.
    pending_tasks = db.execute(
        select(PutawayTask, Item, Location)
        .join(Item, PutawayTask.item_id == Item.id)
        .join(
            Location,
            PutawayTask.source_location_id == Location.id
        )
        .where(
            PutawayTask.status.in_(["pending", "in_progress"]),
            PutawayTask.qty > 0,
            Location.is_active == True,
            Location.location_type.in_(["receiving", "buffer"])
        )
        .order_by(
            PutawayTask.created_at,
            Location.code,
            Item.sku
        )
    ).all()

    # Получаем активные ячейки хранения.
    storage_locations = db.scalars(
        select(Location)
        .where(
            Location.is_active == True,
            Location.location_type == "storage"
        )
        .order_by(Location.code)
    ).all()

    # Формируем список заданий с актуальными рекомендациями.
    pending_stock_with_recommendations = []

    for task, item, source_location in pending_tasks:
        recommended_location = recommend_putaway_location(
            db,
            item
        )

        if recommended_location:
            task.recommended_to_location_id = recommended_location.id

        # Сохраняем совместимость с существующим шаблоном.
        pending_stock_with_recommendations.append(
            (
                task,
                item,
                source_location,
                recommended_location
            )
        )

    db.commit()

    return templates.TemplateResponse(
        "putaway_operation.html",
        {
            "request": request,
            "user": user,
            "pending_stock": pending_stock_with_recommendations,
            "storage_locations": storage_locations,
            "can_change_putaway_location": has_permission(
                user,
                "can_change_putaway_location"
            )
        }
    )


@app.post("/putaway")
def execute_putaway(
    request: Request,
    stock_id: int = Form(...),
    destination_code: str = Form(""),
    db: Session = Depends(get_db)
):
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к размещению товаров"
        )

    try:
        # stock_id теперь содержит ID задания PutawayTask.
        task = db.scalar(
            select(PutawayTask)
            .where(PutawayTask.id == stock_id)
            .with_for_update()
        )

        if not task:
            raise ValueError("Задание на размещение не найдено")

        if task.status not in ("pending", "in_progress"):
            raise ValueError(
                "Это задание уже выполнено или недоступно"
            )

        item = db.get(Item, task.item_id)
        source_location = db.get(
            Location,
            task.source_location_id
        )

        if not item or not source_location:
            raise ValueError(
                "Не удалось определить товар или исходную ячейку"
            )

        if (
            not source_location.is_active
            or source_location.location_type not in ("receiving", "buffer")
        ):
            raise ValueError(
                "Исходная ячейка не является приёмкой или буфером"
            )

        # Получаем остаток в исходной ячейке.
        source_stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == source_location.id
            )
            .with_for_update()
        )

        if not source_stock or source_stock.qty < task.qty:
            raise ValueError(
                "В исходной ячейке недостаточно товара для выполнения задания"
            )

        quantity = task.qty

        # Пересчитываем рекомендуемую ячейку.
        recommended_location = recommend_putaway_location(
            db,
            item
        )

        if not recommended_location:
            raise ValueError(
                "Нет подходящих ячеек хранения для размещения товара"
            )

        task.recommended_to_location_id = recommended_location.id

        # Проверяем право на изменение предложенной ячейки.
        can_change_location = has_permission(
            user,
            "can_change_putaway_location"
        )

        if destination_code.strip() and not can_change_location:
            raise HTTPException(
                status_code=403,
                detail="Нет права изменять предложенную ячейку"
            )

        # Определяем ячейку назначения.
        if can_change_location and destination_code.strip():
            destination = db.scalar(
                select(Location)
                .where(
                    Location.code == destination_code.strip()
                )
                .with_for_update()
            )
        else:
            destination = db.scalar(
                select(Location)
                .where(
                    Location.id == recommended_location.id
                )
                .with_for_update()
            )

        if not destination:
            raise ValueError("Ячейка назначения не найдена")

        if (
            not destination.is_active
            or destination.location_type != "storage"
        ):
            raise ValueError(
                "Для размещения можно выбирать только активные ячейки типа storage"
            )

        # Проверяем, разрешено ли хранить здесь другой товар.
        other_stock = db.scalar(
            select(Stock)
            .where(
                Stock.location_id == destination.id,
                Stock.item_id != item.id,
                Stock.qty > 0
            )
            .with_for_update()
            .limit(1)
        )

        if other_stock and not destination.allow_mixed:
            raise ValueError(
                "В выбранной ячейке уже находится другой товар"
            )

        # Получаем остаток этого же товара в ячейке назначения.
        destination_stock = db.scalar(
            select(Stock)
            .where(
                Stock.location_id == destination.id,
                Stock.item_id == item.id
            )
            .with_for_update()
        )

        # Списываем только количество текущего задания.
        source_stock.qty -= quantity

        # Добавляем товар в ячейку хранения.
        if destination_stock:
            destination_stock.qty += quantity
        else:
            db.add(
                Stock(
                    item_id=item.id,
                    location_id=destination.id,
                    qty=quantity
                )
            )

        # Записываем перемещение.
        db.add(
            Movement(
                item_id=item.id,
                location_id=source_location.id,
                from_location_id=source_location.id,
                to_location_id=destination.id,
                recommended_to_location_id=recommended_location.id,
                qty=quantity,
                kind="transfer",
                user_id=user.id
            )
        )

        # Отмечаем задание выполненным.
        task.status = "completed"
        task.actual_to_location_id = destination.id
        task.completed_at = datetime.now()
        task.completed_by_user_id = user.id

        if not task.started_at:
            task.started_at = datetime.now()

        db.commit()

        return RedirectResponse(
            "/putaway?ok=1",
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
    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_transfer"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к перемещению товаров"
        )

    sku = sku.strip()
    barcode = barcode.strip()
    from_location_code = from_location_code.strip()
    to_location_code = to_location_code.strip()

    if not sku and not barcode:
        raise HTTPException(400, "Укажите артикул или штрихкод товара")

    if not from_location_code or not to_location_code:
        raise HTTPException(400, "Укажите исходную и целевую ячейки")

    if quantity <= 0:
        raise HTTPException(400, "Количество должно быть больше нуля")

    if from_location_code == to_location_code:
        raise HTTPException(
            400,
            "Исходная и целевая ячейки не должны совпадать"
        )

    try:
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

        if barcode and item.barcode != barcode:
            raise ValueError("Артикул и штрихкод относятся к разным товарам")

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
        validate_location(from_location, "transfer_from")
        validate_location(to_location, "transfer_to")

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

        target_stock = db.scalar(
            select(Stock)
            .where(
                Stock.item_id == item.id,
                Stock.location_id == to_location.id
            )
            .with_for_update()
        )

        source_stock.qty -= quantity

        if target_stock:
            target_stock.qty += quantity
        else:
            target_stock = Stock(
                item_id=item.id,
                location_id=to_location.id,
                qty=quantity
            )
            db.add(target_stock)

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


# ============================================================
# История операций
# ============================================================

@app.get("/history", response_class=HTMLResponse)
def history_page(
    request: Request,
    kind: str = "",
    sku: str = "",
    name: str = "",
    barcode: str = "",
    from_location: str = "",
    to_location: str = "",
    db: Session = Depends(get_db)
):
    from sqlalchemy import and_, or_

    user = current_user(request, db)

    if not user:
        return RedirectResponse("/login", status_code=303)

    if not has_permission(user, "can_view_history"):
        raise HTTPException(
            status_code=403,
            detail="Нет доступа к истории операций"
        )

    stmt = select(Movement).join(
        Movement.item
    ).order_by(
        Movement.created_at.desc()
    )

    # Фильтр по типу операции
    if kind in ("in", "out", "transfer"):
        stmt = stmt.where(Movement.kind == kind)

    # Фильтр по артикулу
    if sku.strip():
        stmt = stmt.where(
            Item.sku.ilike(f"%{sku.strip()}%")
        )

    # Фильтр по наименованию
    if name.strip():
        stmt = stmt.where(
            Item.name.ilike(f"%{name.strip()}%")
        )

    # Фильтр по штрихкоду
    if barcode.strip():
        stmt = stmt.where(
            Item.barcode.ilike(f"%{barcode.strip()}%")
        )

    # Фильтр по ячейке ОТКУДА
    if from_location.strip():
        search_from = f"%{from_location.strip()}%"

        stmt = stmt.where(
            or_(
                Movement.from_location.has(
                    Location.code.ilike(search_from)
                ),
                and_(
                    Movement.from_location_id.is_(None),
                    Movement.kind == "out",
                    Movement.location.has(
                        Location.code.ilike(search_from)
                    )
                )
            )
        )

    # Фильтр по ячейке КУДА
    if to_location.strip():
        search_to = f"%{to_location.strip()}%"

        stmt = stmt.where(
            or_(
                Movement.to_location.has(
                    Location.code.ilike(search_to)
                ),
                and_(
                    Movement.to_location_id.is_(None),
                    Movement.kind == "in",
                    Movement.location.has(
                        Location.code.ilike(search_to)
                    )
                )
            )
        )

    rows = db.scalars(stmt.limit(500)).all()

    return templates.TemplateResponse(
        "history.html",
        {
            "request": request,
            "user": user,
            "rows": rows,
            "kind": kind,
            "sku": sku,
            "name": name,
            "barcode": barcode,
            "from_location": from_location,
            "to_location": to_location
        }
    )
