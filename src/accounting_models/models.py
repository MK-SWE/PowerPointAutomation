from dataclasses import dataclass
from decimal import Decimal

@dataclass(frozen=True)
class GLAccount:
    id: str
    label_en: str
    label_ar: str
    codes: tuple[int, ...]


@dataclass(frozen=True)
class Category:
    id: str
    label_en: str
    label_ar: str
    gl_accounts: tuple[GLAccount, ...]

@dataclass(frozen=True)
class GLAccountBalance:
    id: str
    label_en: str
    label_ar: str
    balance: Decimal

@dataclass(frozen=True)
class CategoryBalance:
    id: str
    label_en: str
    label_ar: str
    total_balance: Decimal
    accounts: tuple[GLAccountBalance, ...]