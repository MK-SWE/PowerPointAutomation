from abc import ABC, abstractmethod
from typing import list


# class GLRow:
#     def __init__(self, gl_code: int, amount: float):
#         self.gl_code = gl_code
#         self.amount = amount


class GLFetcherService(ABC):
    @abstractmethod
    def get_gl_rows(self) -> list[GLRow]:
        pass


# Example for costs
class CostsGLFetcher(GLFetcherService):
    def get_gl_rows(self) -> list[GLRow]:
        # implement your system read logic (Excel, DB, API)
        # dummy example
        return [
            GLRow(3100000000, 1000),
            GLRow(3121100000, 500),
        ]


# Example for revenue
class RevenueGLFetcher(GLFetcherService):
    def get_gl_rows(self) -> list[GLRow]:
        return [
            GLRow(4100000000, 2000),
            GLRow(4121100000, 1200),
        ]

from collections import defaultdict
from accounting_models.models import GLAccount, Category

class GLAccountService:
    def __init__(self, gl_accounts: list[GLAccount]):
        # Build GL code -> GLAccount index
        self.gl_code_index = {}
        for acc in gl_accounts:
            for code in acc.codes:
                self.gl_code_index[code] = acc

    def aggregate_by_account(self, gl_rows: list[GLRow]) -> dict[str, float]:
        totals = defaultdict(float)
        for row in gl_rows:
            acc = self.gl_code_index.get(row.gl_code)
            if acc:
                totals[acc.id] += row.amount
        return totals


class CategoryService:
    def __init__(self, categories: list[Category]):
        # GLAccount ID -> Category index
        self.account_to_category = {}
        for cat in categories:
            for acc in cat.gl_accounts:
                self.account_to_category[acc.id] = cat

    def aggregate_by_category(
        self, gl_account_totals: dict[str, float]
    ) -> dict[str, float]:
        totals = defaultdict(float)
        for acc_id, amount in gl_account_totals.items():
            cat = self.account_to_category.get(acc_id)
            if cat:
                totals[cat.id] += amount
        return totals


class ReportService:
    @staticmethod
    def generate_category_report(category_totals: dict[str, float]):
        report_lines = ["Category ID | Total Amount"]
        for cat_id, total in category_totals.items():
            report_lines.append(f"{cat_id} | {total:,.2f}")
        return "\n".join(report_lines)
