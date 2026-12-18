
# Импортируем тип datetime для хранения даты и времени операций.
from datetime import datetime

# Импортируем типы данных и ограничения SQLAlchemy:
# String — текстовое поле;
# Integer — целое число;
# Float — число с плавающей точкой;
# DateTime — дата и время;
# ForeignKey — связь с записью другой таблицы;
# UniqueConstraint — запрет повторяющихся комбинаций значений;
# CheckConstraint — проверка значения по условию.
from sqlalchemy import (
    String,
    Integer,
    Float,
    DateTime,
    ForeignKey,
    UniqueConstraint,
    CheckConstraint
)

# Инструменты SQLAlchemy для описания полей и связей между таблицами:
# Mapped — типизация поля модели;
# mapped_column — описание столбца таблицы;
# relationship — связь между объектами разных таблиц.
from sqlalchemy.orm import Mapped, mapped_column, relationship

# Импортируем Base — базовый класс, от которого наследуются все модели.
# Он связывает описанные классы с механизмом работы SQLAlchemy.
from .database import Base


# ============================================================
# КЛАСС User — пользователи системы
# Таблица: users
# Хранит учётные записи сотрудников, которые работают со складом.
# ============================================================

class User(Base):
    # Название таблицы в PostgreSQL.
    __tablename__ = "users"

    # Уникальный идентификатор пользователя.
    # Создаётся автоматически базой данных.
    id: Mapped[int] = mapped_column(primary_key=True)

    # Логин пользователя.
    # String(80) — максимум 80 символов.
    # unique=True — логины не могут повторяться.
    # nullable=False — поле обязательно для заполнения.
    username: Mapped[str] = mapped_column(
        String(80),
        unique=True,
        nullable=False
    )

    # Хеш пароля пользователя.
    # Здесь хранится не сам пароль, а его защищённое представление.
    # String(300) — поле длиной до 300 символов.
    password_hash: Mapped[str] = mapped_column(
        String(300),
        nullable=False
    )

    # Роль пользователя в системе.
    # По умолчанию создаётся роль warehouse.
    # В дальнейшем роли можно использовать для разграничения прав.
    role: Mapped[str] = mapped_column(
        String(20),
        default="warehouse"
    )

    # Признак активности пользователя.
    # True — пользователь активен.
    # False — пользователь отключён и не должен иметь доступ.
    
    # Признак активности пользователя.
    # True — пользователь активен.
    # False — пользователь отключён.
    is_active: Mapped[bool] = mapped_column(default=True)

    # Индивидуальные разрешения пользователя.
    can_view_items: Mapped[bool] = mapped_column(default=True)
    can_add_items: Mapped[bool] = mapped_column(default=False)
    can_edit_items: Mapped[bool] = mapped_column(default=False)

    can_view_structure: Mapped[bool] = mapped_column(default=True)
    can_create_locations: Mapped[bool] = mapped_column(default=False)
    can_view_addresses: Mapped[bool] = mapped_column(default=True)

    can_view_stock: Mapped[bool] = mapped_column(default=True)
    can_receive: Mapped[bool] = mapped_column(default=False)
    can_ship: Mapped[bool] = mapped_column(default=False)
    can_view_history: Mapped[bool] = mapped_column(default=True)

    can_import_items: Mapped[bool] = mapped_column(default=False)
    can_import_locations: Mapped[bool] = mapped_column(default=False)
    can_import_stock: Mapped[bool] = mapped_column(default=False)

    can_manage_users: Mapped[bool] = mapped_column(default=False)

# Разрешение на перемещение товаров между ячейками.
    can_transfer: Mapped[bool] = mapped_column(default=False)



# ============================================================
# КЛАСС Item — номенклатура товаров
# Таблица: items
# Хранит перечень товаров и материалов, учитываемых на складе.
# ============================================================


class Item(Base):
    # Название таблицы в PostgreSQL.
    __tablename__ = "items"

    # Уникальный идентификатор товара.
    id: Mapped[int] = mapped_column(primary_key=True)

    # Артикул или код товара.
    # Должен быть уникальным и обязательно заполненным.
    sku: Mapped[str] = mapped_column(
        String(100),
        unique=True,
        nullable=False
    )

    # Наименование товара.
    # Максимальная длина — 300 символов.
    # Поле обязательно для заполнения.
    name: Mapped[str] = mapped_column(
        String(300),
        nullable=False
    )

    # Штрихкод товара.
    # Необязательное поле, значение должно быть уникальным.
    barcode: Mapped[str | None] = mapped_column(
        String(100),
        unique=True,
        nullable=True
    )



# ============================================================
# КЛАСС Rack — стеллажи
# Таблица: racks
# Хранит список стеллажей склада.
# ============================================================

class Rack(Base):
    # Название таблицы в PostgreSQL.
    __tablename__ = "racks"

    # Уникальный идентификатор стеллажа.
    id: Mapped[int] = mapped_column(primary_key=True)

    # Номер стеллажа.
    # Integer — целое число.
    # unique=True — два стеллажа не могут иметь одинаковый номер.
    # nullable=False — номер обязателен.
    number: Mapped[int] = mapped_column(
        Integer,
        unique=True,
        nullable=False
    )

    # Название или описание стеллажа.
    # Например: Стеллаж основной зоны.
    name: Mapped[str] = mapped_column(
        String(100),
        nullable=False
    )


# ============================================================
# КЛАСС Section — секции стеллажей
# Таблица: sections
# Каждый стеллаж может содержать несколько секций.
# ============================================================

class Section(Base):
    # Название таблицы в PostgreSQL.
    __tablename__ = "sections"

    # Ограничения таблицы.
    __table_args__ = (
        # Запрещаем создавать две секции с одинаковым номером
        # внутри одного стеллажа.
        # Например, у стеллажа 01 не может быть двух секций 02.
        # При этом секция 02 может существовать у другого стеллажа.
        UniqueConstraint(
            "rack_id",
            "number",
            name="uq_section_rack_number"
        ),
    )

    # Уникальный идентификатор секции.
    id: Mapped[int] = mapped_column(primary_key=True)

    # Идентификатор стеллажа, к которому относится секция.
    # ForeignKey связывает поле с таблицей racks.
    # ondelete="RESTRICT" запрещает удалять стеллаж,
    # пока в нём существуют секции.
    # nullable=False — секция обязательно должна принадлежать стеллажу.
    rack_id: Mapped[int] = mapped_column(
        ForeignKey("racks.id", ondelete="RESTRICT"),
        nullable=False
    )

    # Номер секции внутри стеллажа.
    number: Mapped[int] = mapped_column(
        Integer,
        nullable=False
    )

    # Связь с объектом стеллажа.
    # Позволяет получить данные родительского стеллажа через секцию.
    rack: Mapped[Rack] = relationship()


# ============================================================
# КЛАСС Level — уровни секций
# Таблица: levels
# Каждая секция может содержать несколько уровней.
# ============================================================

class Level(Base):
    # Название таблицы в PostgreSQL.
    __tablename__ = "levels"

    # Ограничения таблицы.
    __table_args__ = (
        # Запрещаем повторение номера уровня внутри одной секции.
        # Например, в секции 01 не может быть двух уровней 02.
        UniqueConstraint(
            "section_id",
            "number",
            name="uq_level_section_number"
        ),
    )

    # Уникальный идентификатор уровня.
    id: Mapped[int] = mapped_column(primary_key=True)

    # Идентификатор секции, к которой относится уровень.
    # ondelete="RESTRICT" запрещает удалять секцию,
    # пока в ней существуют уровни.
    # nullable=False — уровень обязательно должен принадлежать секции.
    section_id: Mapped[int] = mapped_column(
        ForeignKey("sections.id", ondelete="RESTRICT"),
        nullable=False
    )

    # Номер уровня внутри секции.
    number: Mapped[int] = mapped_column(
        Integer,
        nullable=False
    )

    # Связь с объектом секции.
    # Через неё можно получить данные секции и её стеллажа.
    section: Mapped[Section] = relationship()


# ============================================================
# КЛАСС Location — складские ячейки
# Таблица: locations
# Хранит адреса конкретных мест хранения товаров.
# Пример адреса: 01-01-01-1
# ============================================================


class Location(Base):
    # Название таблицы в PostgreSQL.
    __tablename__ = "locations"

    # Уникальный идентификатор ячейки.
    id: Mapped[int] = mapped_column(primary_key=True)

    # Полный адрес ячейки.
    # Например: 01-01-01-1
    code: Mapped[str] = mapped_column(
        String(100),
        unique=True,
        nullable=False
    )

    # Разрешено ли хранить в ячейке разные товары.
    # По умолчанию смешанное хранение запрещено.
    allow_mixed: Mapped[bool] = mapped_column(
        default=False,
        nullable=False
    )


    # Идентификатор уровня, на котором находится ячейка.
    # Связывает ячейку с таблицей levels.
    # nullable=True — допускается ячейка без привязки к уровню.
    # ondelete="RESTRICT" запрещает удалять уровень,
    # пока к нему привязаны ячейки.
    level_id: Mapped[int | None] = mapped_column(
        ForeignKey("levels.id", ondelete="RESTRICT"),
        nullable=True
    )

    # Связь с объектом уровня.
    # Позволяет определить, к какой секции и стеллажу
    # относится конкретная ячейка.
    level: Mapped[Level | None] = relationship()


# ============================================================
# КЛАСС Stock — текущие складские остатки
# Таблица: stock
# Показывает количество каждого товара в каждой ячейке.
# ============================================================

class Stock(Base):
    # Название таблицы в PostgreSQL.
    __tablename__ = "stock"

    # Ограничения таблицы.
    __table_args__ = (
        # Один и тот же товар может иметь только одну запись
        # остатка в конкретной ячейке.
        # При этом товар может находиться в разных ячейках.
        UniqueConstraint(
            "item_id",
            "location_id",
            name="uq_stock_item_location"
        ),

        # Запрещаем отрицательный остаток.
        # Количество товара не может быть меньше нуля.
        CheckConstraint(
            "qty >= 0",
            name="ck_stock_qty_nonnegative"
        ),
    )

    # Уникальный идентификатор записи остатка.
    id: Mapped[int] = mapped_column(primary_key=True)

    # Идентификатор товара.
    # Ссылается на таблицу items.
    # ondelete="RESTRICT" запрещает удалять товар,
    # пока он участвует в складских остатках.
    item_id: Mapped[int] = mapped_column(
        ForeignKey("items.id", ondelete="RESTRICT"),
        nullable=False
    )

    # Идентификатор складской ячейки.
    # Ссылается на таблицу locations.
    # ondelete="RESTRICT" запрещает удалять ячейку,
    # пока в ней числится товар.
    location_id: Mapped[int] = mapped_column(
        ForeignKey("locations.id", ondelete="RESTRICT"),
        nullable=False
    )

    # Текущее количество товара в ячейке.
    # Float позволяет хранить дробные значения.
    # По умолчанию остаток равен нулю.
    # nullable=False — значение обязательно.
    qty: Mapped[float] = mapped_column(
        Float,
        default=0,
        nullable=False
    )

    # Связь с товаром.
    # Позволяет получить название и артикул товара по его ID.
    item: Mapped[Item] = relationship()

    # Связь с ячейкой.
    # Позволяет получить адрес, в котором находится товар.
    location: Mapped[Location] = relationship()


# ============================================================
# КЛАСС Movement — история складских операций
# Таблица: movements
# Хранит историю движений товаров: приход, расход и другие операции.
# ============================================================


class Movement(Base):
    # Название таблицы в PostgreSQL.
    __tablename__ = "movements"

    # Уникальный идентификатор операции.
    id: Mapped[int] = mapped_column(primary_key=True)

    # Дата и время операции.
    created_at: Mapped[datetime] = mapped_column(
        DateTime,
        default=datetime.now,
        nullable=False
    )

    # Товар, участвующий в операции.
    item_id: Mapped[int] = mapped_column(
        ForeignKey("items.id"),
        nullable=False
    )

    # Старое поле адреса для совместимости.
    location_id: Mapped[int] = mapped_column(
        ForeignKey("locations.id"),
        nullable=False
    )

    # Адрес, откуда перемещается товар.
    from_location_id: Mapped[int | None] = mapped_column(
        ForeignKey("locations.id"),
        nullable=True
    )

    # Адрес, куда поступает товар.
    to_location_id: Mapped[int | None] = mapped_column(
        ForeignKey("locations.id"),
        nullable=True
    )

    # Количество товара.
    qty: Mapped[float] = mapped_column(
        Float,
        nullable=False
    )

    # Тип операции: in, out или transfer.
    kind: Mapped[str] = mapped_column(
        String(10),
        nullable=False
    )

    # Пользователь, выполнивший операцию.
    user_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id")
    )

    # Связь с товаром.
    item: Mapped[Item] = relationship()

    # Старое поле связи с ячейкой.
    location: Mapped[Location] = relationship(
        foreign_keys=[location_id]
    )

    # Связь с ячейкой отправления.
    from_location: Mapped[Location | None] = relationship(
        foreign_keys=[from_location_id]
    )

    # Связь с ячейкой назначения.
    to_location: Mapped[Location | None] = relationship(
        foreign_keys=[to_location_id]
    )

    # Связь с пользователем.
    user: Mapped[User | None] = relationship()

