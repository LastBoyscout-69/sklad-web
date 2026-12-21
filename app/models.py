
# Импортируем тип datetime для хранения даты и времени операций.
from datetime import datetime

# Импортируем типы данных и ограничения SQLAlchemy.
from sqlalchemy import (
    String,
    Integer,
    Float,
    DateTime,
    ForeignKey,
    UniqueConstraint,
    CheckConstraint
)

# Инструменты SQLAlchemy для описания полей и связей между таблицами.
from sqlalchemy.orm import Mapped, mapped_column, relationship

# Базовый класс моделей.
from .database import Base


# ============================================================
# КЛАСС User — пользователи системы
# ============================================================

class User(Base):
    __tablename__ = "users"

    id: Mapped[int] = mapped_column(primary_key=True)

    username: Mapped[str] = mapped_column(
        String(80),
        unique=True,
        nullable=False
    )

    password_hash: Mapped[str] = mapped_column(
        String(300),
        nullable=False
    )

    role: Mapped[str] = mapped_column(
        String(20),
        default="warehouse"
    )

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
# КЛАСС ItemCategory — категории и подкатегории номенклатуры
# Таблица: item_categories
# parent_id позволяет создавать дерево любой глубины.
# ============================================================

class ItemCategory(Base):
    __tablename__ = "item_categories"

    id: Mapped[int] = mapped_column(primary_key=True)

    name: Mapped[str] = mapped_column(
        String(150),
        nullable=False
    )

    # Для корневой категории parent_id равен None.
    # Для подкатегории здесь хранится ID родительской категории.
    parent_id: Mapped[int | None] = mapped_column(
        ForeignKey("item_categories.id", ondelete="SET NULL"),
        nullable=True
    )

    parent: Mapped["ItemCategory | None"] = relationship(
        "ItemCategory",
        remote_side="ItemCategory.id",
        back_populates="children"
    )

    children: Mapped[list["ItemCategory"]] = relationship(
        "ItemCategory",
        back_populates="parent"
    )

    # Товары, назначенные непосредственно этой категории.
    items: Mapped[list["Item"]] = relationship(
        "Item",
        back_populates="category"
    )


# ============================================================
# КЛАСС Item — номенклатура товаров
# ============================================================

class Item(Base):
    __tablename__ = "items"

    id: Mapped[int] = mapped_column(primary_key=True)

    sku: Mapped[str] = mapped_column(
        String(100),
        unique=True,
        nullable=False
    )

    name: Mapped[str] = mapped_column(
        String(300),
        nullable=False
    )

    barcode: Mapped[str | None] = mapped_column(
        String(100),
        unique=True,
        nullable=True
    )

    # Категория необязательна: старые товары и импортированные
    # товары могут оставаться без назначенной категории.
    category_id: Mapped[int | None] = mapped_column(
        ForeignKey("item_categories.id", ondelete="SET NULL"),
        nullable=True
    )

    category: Mapped["ItemCategory | None"] = relationship(
        "ItemCategory",
        back_populates="items"
    )


# ============================================================
# КЛАСС Rack — стеллажи
# ============================================================

class Rack(Base):
    __tablename__ = "racks"

    id: Mapped[int] = mapped_column(primary_key=True)

    number: Mapped[int] = mapped_column(
        Integer,
        unique=True,
        nullable=False
    )

    name: Mapped[str] = mapped_column(
        String(100),
        nullable=False
    )


# ============================================================
# КЛАСС Section — секции стеллажей
# ============================================================

class Section(Base):
    __tablename__ = "sections"

    __table_args__ = (
        UniqueConstraint(
            "rack_id",
            "number",
            name="uq_section_rack_number"
        ),
    )

    id: Mapped[int] = mapped_column(primary_key=True)

    rack_id: Mapped[int] = mapped_column(
        ForeignKey("racks.id", ondelete="RESTRICT"),
        nullable=False
    )

    number: Mapped[int] = mapped_column(
        Integer,
        nullable=False
    )

    rack: Mapped[Rack] = relationship()


# ============================================================
# КЛАСС Level — уровни секций
# ============================================================

class Level(Base):
    __tablename__ = "levels"

    __table_args__ = (
        UniqueConstraint(
            "section_id",
            "number",
            name="uq_level_section_number"
        ),
    )

    id: Mapped[int] = mapped_column(primary_key=True)

    section_id: Mapped[int] = mapped_column(
        ForeignKey("sections.id", ondelete="RESTRICT"),
        nullable=False
    )

    number: Mapped[int] = mapped_column(
        Integer,
        nullable=False
    )

    section: Mapped[Section] = relationship()


# ============================================================
# КЛАСС Location — складские ячейки
# ============================================================

class Location(Base):
    __tablename__ = "locations"

    id: Mapped[int] = mapped_column(primary_key=True)

    code: Mapped[str] = mapped_column(
        String(100),
        unique=True,
        nullable=False
    )

    # Разрешено ли хранить в ячейке разные товары.
    # Для специальной ячейки 9999 значение True.
    allow_mixed: Mapped[bool] = mapped_column(
        default=False,
        nullable=False
    )

    level_id: Mapped[int | None] = mapped_column(
        ForeignKey("levels.id", ondelete="RESTRICT"),
        nullable=True
    )

    level: Mapped[Level | None] = relationship()


# ============================================================
# КЛАСС Stock — текущие складские остатки
# ============================================================

class Stock(Base):
    __tablename__ = "stock"

    __table_args__ = (
        UniqueConstraint(
            "item_id",
            "location_id",
            name="uq_stock_item_location"
        ),
        CheckConstraint(
            "qty >= 0",
            name="ck_stock_qty_nonnegative"
        ),
    )

    id: Mapped[int] = mapped_column(primary_key=True)

    item_id: Mapped[int] = mapped_column(
        ForeignKey("items.id", ondelete="RESTRICT"),
        nullable=False
    )

    location_id: Mapped[int] = mapped_column(
        ForeignKey("locations.id", ondelete="RESTRICT"),
        nullable=False
    )

    qty: Mapped[float] = mapped_column(
        Float,
        default=0,
        nullable=False
    )

    item: Mapped[Item] = relationship()

    location: Mapped[Location] = relationship()


# ============================================================
# КЛАСС Movement — история складских операций
# ============================================================

class Movement(Base):
    __tablename__ = "movements"

    id: Mapped[int] = mapped_column(primary_key=True)

    created_at: Mapped[datetime] = mapped_column(
        DateTime,
        default=datetime.now,
        nullable=False
    )

    item_id: Mapped[int] = mapped_column(
        ForeignKey("items.id"),
        nullable=False
    )

    # Старое поле адреса для совместимости.
    location_id: Mapped[int] = mapped_column(
        ForeignKey("locations.id"),
        nullable=False
    )

    from_location_id: Mapped[int | None] = mapped_column(
        ForeignKey("locations.id"),
        nullable=True
    )

    to_location_id: Mapped[int | None] = mapped_column(
        ForeignKey("locations.id"),
        nullable=True
    )

    qty: Mapped[float] = mapped_column(
        Float,
        nullable=False
    )

    kind: Mapped[str] = mapped_column(
        String(10),
        nullable=False
    )

    user_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id")
    )

    item: Mapped[Item] = relationship()

    location: Mapped[Location] = relationship(
        foreign_keys=[location_id]
    )

    from_location: Mapped[Location | None] = relationship(
        foreign_keys=[from_location_id]
    )

    to_location: Mapped[Location | None] = relationship(
        foreign_keys=[to_location_id]
    )

    user: Mapped[User | None] = relationship()
