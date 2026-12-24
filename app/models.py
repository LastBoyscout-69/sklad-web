
# Импортируем тип datetime для хранения даты и времени операций.
from datetime import datetime

# Типы данных и ограничения SQLAlchemy.
from sqlalchemy import (
    String,
    Integer,
    Float,
    DateTime,
    ForeignKey,
    Text,
    UniqueConstraint,
    CheckConstraint
)

# Инструменты SQLAlchemy для описания полей и связей.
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

    # Разрешение изменять предложенную WMS ячейку размещения.
    can_change_putaway_location: Mapped[bool] = mapped_column(
        default=False,
        nullable=False
    )


# ============================================================
# КЛАСС ApiToken — токены доступа к API
# ============================================================

class ApiToken(Base):
    __tablename__ = "api_tokens"

    id: Mapped[int] = mapped_column(primary_key=True)

    user_id: Mapped[int] = mapped_column(
        ForeignKey("users.id", ondelete="CASCADE"),
        nullable=False,
        index=True
    )

    # Храним только хеш токена, не сам токен.
    token_hash: Mapped[str] = mapped_column(
        String(64),
        unique=True,
        nullable=False
    )

    created_at: Mapped[datetime] = mapped_column(
        DateTime,
        default=datetime.now,
        nullable=False
    )

    expires_at: Mapped[datetime] = mapped_column(
        DateTime,
        nullable=False
    )

    revoked_at: Mapped[datetime | None] = mapped_column(
        DateTime,
        nullable=True
    )

    user: Mapped["User"] = relationship()


# ============================================================
# КЛАСС ItemCategory — категории и подкатегории номенклатуры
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

    # Категория номенклатуры.
    category_id: Mapped[int | None] = mapped_column(
        ForeignKey("item_categories.id", ondelete="SET NULL"),
        nullable=True
    )

    category: Mapped["ItemCategory | None"] = relationship(
        "ItemCategory",
        back_populates="items"
    )

    # ABC-класс товара для стратегии Putaway.
    # Назначается вручную в карточке товара.
    abc_class: Mapped[str | None] = mapped_column(
        String(1),
        nullable=True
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

    # Код складской ячейки.
    code: Mapped[str] = mapped_column(
        String(100),
        unique=True,
        nullable=False
    )

    # Разрешено ли хранить разные товары в одной ячейке.
    # Для специальной ячейки 9999 — True.
    allow_mixed: Mapped[bool] = mapped_column(
        default=False,
        nullable=False
    )

    # Тип ячейки: storage, receiving, shipping, buffer.
    location_type: Mapped[str] = mapped_column(
        String(30),
        default="storage",
        nullable=False
    )

    # Складская зона.
    zone: Mapped[str | None] = mapped_column(
        String(100),
        nullable=True
    )

    # Максимальная нагрузка и габариты ячейки.
    max_weight_kg: Mapped[float | None] = mapped_column(
        Float,
        nullable=True
    )

    width_cm: Mapped[float | None] = mapped_column(
        Float,
        nullable=True
    )

    height_cm: Mapped[float | None] = mapped_column(
        Float,
        nullable=True
    )

    length_cm: Mapped[float | None] = mapped_column(
        Float,
        nullable=True
    )

    # Активность ячейки.
    is_active: Mapped[bool] = mapped_column(
        default=True,
        nullable=False
    )

    # Привязка к уровню стеллажа.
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

    # Ячейка, которую первоначально предложила WMS.
    recommended_to_location_id: Mapped[int | None] = mapped_column(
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

    # Связь с пользователем, выполнившим операцию.
    user: Mapped[User | None] = relationship(
        foreign_keys=[user_id]
    )

    location: Mapped[Location] = relationship(
        foreign_keys=[location_id]
    )

    from_location: Mapped[Location | None] = relationship(
        foreign_keys=[from_location_id]
    )

    to_location: Mapped[Location | None] = relationship(
        foreign_keys=[to_location_id]
    )

    # Связь с первоначально рекомендованной ячейкой.
    recommended_to_location: Mapped[Location | None] = relationship(
        foreign_keys=[recommended_to_location_id]
    )

    # Связь с документом прихода.
    receipt_document_id: Mapped[int | None] = mapped_column(
        ForeignKey("receipt_documents.id", ondelete="SET NULL"),
        nullable=True,
        index=True
    )

    receipt_document: Mapped["ReceiptDocument | None"] = relationship(
        back_populates="movements",
        foreign_keys=[receipt_document_id]
    )

    # Связь с документом расхода.
    dispatch_document_id: Mapped[int | None] = mapped_column(
        ForeignKey("dispatch_documents.id", ondelete="SET NULL"),
        nullable=True,
        index=True
    )

    dispatch_document: Mapped["DispatchDocument | None"] = relationship(
        back_populates="movements",
        foreign_keys=[dispatch_document_id]
    )


# ============================================================
# КЛАСС PutawayTask — задания на размещение товаров
# ============================================================

class PutawayTask(Base):
    __tablename__ = "putaway_tasks"

    id: Mapped[int] = mapped_column(primary_key=True)

    # Исходная операция прихода.
    source_movement_id: Mapped[int | None] = mapped_column(
        ForeignKey("movements.id", ondelete="SET NULL"),
        unique=True,
        nullable=True
    )

    # Товар, который требуется разместить.
    item_id: Mapped[int] = mapped_column(
        ForeignKey("items.id", ondelete="RESTRICT"),
        nullable=False
    )

    # Исходная ячейка receiving или buffer.
    source_location_id: Mapped[int] = mapped_column(
        ForeignKey("locations.id", ondelete="RESTRICT"),
        nullable=False
    )

    # Количество товара в задании.
    qty: Mapped[float] = mapped_column(
        Float,
        nullable=False
    )

    # Ячейка, рекомендованная WMS.
    recommended_to_location_id: Mapped[int | None] = mapped_column(
        ForeignKey("locations.id", ondelete="SET NULL"),
        nullable=True
    )

    # Фактическая ячейка размещения.
    actual_to_location_id: Mapped[int | None] = mapped_column(
        ForeignKey("locations.id", ondelete="SET NULL"),
        nullable=True
    )

    # Статусы:
    # pending — ожидает размещения;
    # in_progress — выполняется;
    # completed — выполнено.
    status: Mapped[str] = mapped_column(
        String(20),
        default="pending",
        nullable=False
    )

    # Дата создания задания.
    created_at: Mapped[datetime] = mapped_column(
        DateTime,
        default=datetime.now,
        nullable=False
    )

    # Дата начала выполнения.
    started_at: Mapped[datetime | None] = mapped_column(
        DateTime,
        nullable=True
    )

    # Дата завершения.
    completed_at: Mapped[datetime | None] = mapped_column(
        DateTime,
        nullable=True
    )

    # Сотрудник, выполнивший размещение.
    completed_by_user_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id", ondelete="SET NULL"),
        nullable=True
    )

    item: Mapped[Item] = relationship()

    source_location: Mapped[Location] = relationship(
        foreign_keys=[source_location_id]
    )

    recommended_to_location: Mapped[Location | None] = relationship(
        foreign_keys=[recommended_to_location_id]
    )

    actual_to_location: Mapped[Location | None] = relationship(
        foreign_keys=[actual_to_location_id]
    )

    source_movement: Mapped[Movement | None] = relationship()

    completed_by_user: Mapped[User | None] = relationship()


# ============================================================
# КЛАСС WMSStrategy — настройки стратегий WMS
# ============================================================

class WMSStrategy(Base):
    __tablename__ = "wms_strategies"

    id: Mapped[int] = mapped_column(primary_key=True)

    # Название стратегии: putaway, picking и т.д.
    name: Mapped[str] = mapped_column(
        String(50),
        unique=True,
        nullable=False
    )

    # Включена ли стратегия.
    is_enabled: Mapped[bool] = mapped_column(
        default=False,
        nullable=False
    )

    # Использовать ли ABC-классификацию.
    abc_enabled: Mapped[bool] = mapped_column(
        default=False,
        nullable=False
    )

    # Использовать ли временную ячейку 9999.
    use_temporary_location: Mapped[bool] = mapped_column(
        default=True,
        nullable=False
    )


# ============================================================
# КЛАСС ReceiptDocument — документы прихода
# ============================================================

class ReceiptDocument(Base):
    __tablename__ = "receipt_documents"

    id: Mapped[int] = mapped_column(primary_key=True)

    # Уникальный номер документа.
    number: Mapped[str] = mapped_column(
        String(30),
        unique=True,
        nullable=False,
        index=True
    )

    # Статусы: draft — черновик; posted — проведён.
    status: Mapped[str] = mapped_column(
        String(20),
        default="draft",
        nullable=False,
        index=True
    )

    # Поставщик указывается необязательно.
    supplier: Mapped[str | None] = mapped_column(
        String(200),
        nullable=True
    )

    # Дополнительный комментарий к документу.
    comment: Mapped[str | None] = mapped_column(
        String(1000),
        nullable=True
    )

    created_at: Mapped[datetime] = mapped_column(
        DateTime,
        default=datetime.now,
        nullable=False,
        index=True
    )

    updated_at: Mapped[datetime] = mapped_column(
        DateTime,
        default=datetime.now,
        onupdate=datetime.now,
        nullable=False
    )

    posted_at: Mapped[datetime | None] = mapped_column(
        DateTime,
        nullable=True
    )

    # Автор документа и сотрудник, выполнивший проведение.
    created_by_user_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id", ondelete="SET NULL"),
        nullable=True
    )

    posted_by_user_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id", ondelete="SET NULL"),
        nullable=True
    )

    created_by_user: Mapped["User | None"] = relationship(
        foreign_keys=[created_by_user_id]
    )

    posted_by_user: Mapped["User | None"] = relationship(
        foreign_keys=[posted_by_user_id]
    )

    # Строки удаляются вместе с черновиком документа.
    lines: Mapped[list["ReceiptDocumentLine"]] = relationship(
        back_populates="document",
        cascade="all, delete-orphan",
        order_by="ReceiptDocumentLine.position"
    )

    movements: Mapped[list["Movement"]] = relationship(
        back_populates="receipt_document",
        foreign_keys="Movement.receipt_document_id"
    )


# ============================================================
# КЛАСС ReceiptDocumentLine — строки документа прихода
# ============================================================

class ReceiptDocumentLine(Base):
    __tablename__ = "receipt_document_lines"

    __table_args__ = (
        UniqueConstraint(
            "document_id",
            "position",
            name="uq_receipt_line_document_position"
        ),
        CheckConstraint(
            "qty > 0",
            name="ck_receipt_line_qty_positive"
        ),
    )

    id: Mapped[int] = mapped_column(primary_key=True)

    document_id: Mapped[int] = mapped_column(
        ForeignKey("receipt_documents.id", ondelete="CASCADE"),
        nullable=False,
        index=True
    )

    # Порядок строки в печатной форме.
    position: Mapped[int] = mapped_column(
        Integer,
        default=1,
        nullable=False
    )

    item_id: Mapped[int] = mapped_column(
        ForeignKey("items.id", ondelete="RESTRICT"),
        nullable=False
    )

    # Снимки реквизитов товара на момент добавления в документ.
    sku: Mapped[str] = mapped_column(
        String(100),
        nullable=False
    )

    barcode: Mapped[str | None] = mapped_column(
        String(100),
        nullable=True
    )

    name: Mapped[str] = mapped_column(
        String(300),
        nullable=False
    )

    # Ячейка, в которую принимается конкретная позиция документа.
    location_code: Mapped[str] = mapped_column(
        String(100),
        nullable=False
    )

    qty: Mapped[float] = mapped_column(
        Float,
        nullable=False
    )

    document: Mapped["ReceiptDocument"] = relationship(
        back_populates="lines"
    )

    item: Mapped["Item"] = relationship()


# ============================================================
# КЛАСС DispatchDocument — документы расхода
# ============================================================

class DispatchDocument(Base):
    __tablename__ = "dispatch_documents"

    id: Mapped[int] = mapped_column(primary_key=True)

    number: Mapped[str] = mapped_column(
        String(50),
        unique=True,
        nullable=False,
        index=True
    )

    # Статусы: draft — черновик; posted — проведён.
    status: Mapped[str] = mapped_column(
        String(20),
        default="draft",
        nullable=False,
        index=True
    )

    # Получатель или подразделение.
    recipient: Mapped[str | None] = mapped_column(
        String(255),
        nullable=True
    )

    # Комментарий к документу.
    comment: Mapped[str | None] = mapped_column(
        Text,
        nullable=True
    )

    created_at: Mapped[datetime] = mapped_column(
        DateTime,
        default=datetime.now,
        nullable=False
    )

    updated_at: Mapped[datetime] = mapped_column(
        DateTime,
        default=datetime.now,
        onupdate=datetime.now,
        nullable=False
    )

    posted_at: Mapped[datetime | None] = mapped_column(
        DateTime,
        nullable=True
    )

    # Автор документа.
    created_by_user_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id", ondelete="SET NULL"),
        nullable=True
    )

    # Сотрудник, выполнивший проведение.
    posted_by_user_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id", ondelete="SET NULL"),
        nullable=True
    )

    created_by_user: Mapped["User | None"] = relationship(
        foreign_keys=[created_by_user_id]
    )

    posted_by_user: Mapped["User | None"] = relationship(
        foreign_keys=[posted_by_user_id]
    )

    # Строки удаляются вместе с черновиком документа.
    lines: Mapped[list["DispatchDocumentLine"]] = relationship(
        back_populates="document",
        cascade="all, delete-orphan",
        order_by="DispatchDocumentLine.position"
    )

    # Все движения, созданные при проведении документа.
    movements: Mapped[list["Movement"]] = relationship(
        back_populates="dispatch_document",
        foreign_keys="Movement.dispatch_document_id"
    )


# ============================================================
# КЛАСС DispatchDocumentLine — строки документа расхода
# ============================================================

class DispatchDocumentLine(Base):
    __tablename__ = "dispatch_document_lines"

    __table_args__ = (
        UniqueConstraint(
            "document_id",
            "position",
            name="uq_dispatch_line_document_position"
        ),
        CheckConstraint(
            "qty > 0",
            name="ck_dispatch_line_qty_positive"
        ),
    )

    id: Mapped[int] = mapped_column(primary_key=True)

    document_id: Mapped[int] = mapped_column(
        ForeignKey("dispatch_documents.id", ondelete="CASCADE"),
        nullable=False,
        index=True
    )

    # Порядок строки в документе.
    position: Mapped[int] = mapped_column(
        Integer,
        nullable=False
    )

    item_id: Mapped[int] = mapped_column(
        ForeignKey("items.id", ondelete="RESTRICT"),
        nullable=False
    )

    # Снимок реквизитов товара на момент добавления в документ.
    sku: Mapped[str] = mapped_column(
        String(100),
        nullable=False
    )

    barcode: Mapped[str | None] = mapped_column(
        String(100),
        nullable=True
    )

    name: Mapped[str] = mapped_column(
        String(255),
        nullable=False
    )

    # Исходная ячейка списания.
    location_code: Mapped[str] = mapped_column(
        String(100),
        nullable=False
    )

    qty: Mapped[float] = mapped_column(
        Float,
        nullable=False
    )

    document: Mapped["DispatchDocument"] = relationship(
        back_populates="lines"
    )

    item: Mapped["Item"] = relationship()
