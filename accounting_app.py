from __future__ import annotations

import hashlib
import sqlite3
from dataclasses import dataclass
from typing import Dict, List, Tuple

from openpyxl import Workbook, load_workbook


@dataclass
class Account:
    name: str
    category: str


@dataclass
class JournalEntry:
    date: str
    description: str
    lines: List[Tuple[str, int, int]]


@dataclass
class CostCenter:
    name: str
    center_type: str
    budget: int = 0
    overhead_rate: int = 0


@dataclass
class Customer:
    code: str
    name: str
    email: str
    phone: str
    status: str = 'نشط'


@dataclass
class POSItem:
    name: str
    quantity: int
    price: int

    @property
    def total(self) -> int:
        return self.quantity * self.price


@dataclass
class PaymentGateway:
    name: str
    account_name: str
    enabled: bool = True
    provider: str = 'generic'


@dataclass
class Tenant:
    code: str
    name: str
    owner_email: str
    status: str = 'active'


@dataclass
class SubscriptionPlan:
    name: str
    price: int
    cycle: str = 'monthly'


@dataclass
class Warehouse:
    code: str
    name: str
    account: str | None = None


@dataclass
class Employee:
    code: str
    name: str
    salary: int
    allowance: int = 0


@dataclass
class User:
    username: str
    password: str
    role: str = 'user'


@dataclass
class InventoryItem:
    code: str
    name: str
    quantity: int
    price: int
    barcode: str = ''
    image_path: str = ''

    @property
    def value(self) -> int:
        return self.quantity * self.price


@dataclass
class InvoiceTemplate:
    name: str
    document_type: str
    revenue_account: str | None
    payment_account: str | None
    style: str = 'Standard'


@dataclass
class ProductionStage:
    name: str
    quantity: int
    material_cost: int
    labor_cost: int
    overhead_cost: int = 0

    @property
    def total_cost(self) -> int:
        return self.material_cost + self.labor_cost + self.overhead_cost


class AccountingSystem:
    def __init__(self, db_path: str | None = None) -> None:
        self.accounts: Dict[str, Account] = {}
        self.entries: List[JournalEntry] = []
        self.cost_centers: Dict[str, CostCenter] = {}
        self.production_stages: Dict[str, ProductionStage] = {}
        self.customers: Dict[str, Customer] = {}
        self.employees: Dict[str, Employee] = {}
        self.advances: Dict[str, int] = {}
        self.warehouses: Dict[str, Warehouse] = {}
        self.templates: Dict[str, InvoiceTemplate] = {}
        self.users: Dict[str, User] = {}
        self.user_tenants: Dict[str, str] = {}
        self.tenants: Dict[str, Tenant] = {}
        self.subscription_plans: Dict[str, SubscriptionPlan] = {}
        self.subscription_payments: List[Dict[str, object]] = []
        self.inventory: Dict[str, InventoryItem] = {}
        self.payment_accounts: Dict[str, str] = {
            'Cash': 'Cash',
            'Bank': 'Bank',
            'Card': 'Card',
        }
        self.gateways: Dict[str, PaymentGateway] = {}
        self.db_path = db_path
        if self.db_path and self.db_path != ':memory:':
            self._init_db()
            self._load_users_from_db()
            self._load_inventory_from_db()

    def _init_db(self) -> None:
        conn = sqlite3.connect(self.db_path)
        try:
            conn.execute('CREATE TABLE IF NOT EXISTS users (username TEXT PRIMARY KEY, password TEXT, role TEXT)')
            conn.execute('CREATE TABLE IF NOT EXISTS inventory (code TEXT PRIMARY KEY, name TEXT, quantity INTEGER, price INTEGER, barcode TEXT, image_path TEXT)')
            columns = {row[1] for row in conn.execute('PRAGMA table_info(inventory)')}
            if 'barcode' not in columns:
                conn.execute('ALTER TABLE inventory ADD COLUMN barcode TEXT')
            if 'image_path' not in columns:
                conn.execute('ALTER TABLE inventory ADD COLUMN image_path TEXT')
            conn.commit()
        finally:
            conn.close()

    def add_user(self, user: User) -> None:
        stored_user = User(username=user.username, password=self._hash_password(user.password), role=user.role)
        self.users[user.username] = stored_user
        if self.db_path:
            conn = sqlite3.connect(self.db_path)
            try:
                conn.execute('INSERT OR REPLACE INTO users (username, password, role) VALUES (?, ?, ?)',
                             (stored_user.username, stored_user.password, stored_user.role))
                conn.commit()
            finally:
                conn.close()

    def authenticate_user(self, username: str, password: str) -> bool:
        user = self.users.get(username)
        if user is None and self.db_path:
            conn = sqlite3.connect(self.db_path)
            try:
                row = conn.execute('SELECT username, password, role FROM users WHERE username=?', (username,)).fetchone()
            finally:
                conn.close()
            if row:
                return row[1] == self._hash_password(password)
            return False
        if user is None:
            return False
        candidate = user.password
        return candidate == password or candidate == self._hash_password(password)

    def _hash_password(self, value: str) -> str:
        return hashlib.sha256(value.encode('utf-8')).hexdigest()

    def _load_users_from_db(self) -> None:
        if not self.db_path:
            return
        conn = sqlite3.connect(self.db_path)
        try:
            rows = conn.execute('SELECT username, password, role FROM users').fetchall()
        finally:
            conn.close()
        for username, password, role in rows:
            self.users[username] = User(username=username, password=password, role=role)

    def _load_inventory_from_db(self) -> None:
        if not self.db_path:
            return
        conn = sqlite3.connect(self.db_path)
        try:
            rows = conn.execute('SELECT code, name, quantity, price, barcode, image_path FROM inventory').fetchall()
        finally:
            conn.close()
        for code, name, quantity, price, barcode, image_path in rows:
            self.inventory[code] = InventoryItem(code=code, name=name, quantity=quantity, price=price, barcode=barcode or '', image_path=image_path or '')

    def add_inventory_item(self, item: InventoryItem) -> None:
        self.inventory[item.code] = item
        if self.db_path:
            conn = sqlite3.connect(self.db_path)
            try:
                conn.execute('INSERT OR REPLACE INTO inventory (code, name, quantity, price, barcode, image_path) VALUES (?, ?, ?, ?, ?, ?)',
                             (item.code, item.name, item.quantity, item.price, item.barcode, item.image_path))
                conn.commit()
            finally:
                conn.close()

    def adjust_inventory(self, code: str, delta: int) -> InventoryItem:
        item = self.inventory.get(code)
        if item is None:
            raise KeyError('Inventory item not found')
        item.quantity += delta
        self.inventory[code] = item
        if self.db_path:
            conn = sqlite3.connect(self.db_path)
            try:
                conn.execute('UPDATE inventory SET quantity=? WHERE code=?', (item.quantity, code))
                conn.commit()
            finally:
                conn.close()
        return item

    def dashboard_summary(self) -> Dict[str, int]:
        totals = self._ledger_totals()
        total_sales = 0
        total_expenses = 0
        for account_name, account in self.accounts.items():
            if account.category == 'Revenue':
                total_sales += totals[account_name]['credit'] - totals[account_name]['debit']
            elif account.category == 'Expense':
                total_expenses += totals[account_name]['debit'] - totals[account_name]['credit']

        cash_balance = totals.get('Cash', {'debit': 0, 'credit': 0})['debit'] - totals.get('Cash', {'debit': 0, 'credit': 0})['credit']
        inventory_value = sum(item.value for item in self.inventory.values())
        return {
            'total_sales': total_sales,
            'total_expenses': total_expenses,
            'net_profit': total_sales - total_expenses,
            'cash_balance': cash_balance,
            'inventory_value': inventory_value,
            'inventory_items': len(self.inventory),
        }

    def add_account(self, account: Account) -> None:
        self.accounts[account.name] = account

    def add_cost_center(self, cost_center: CostCenter) -> None:
        self.cost_centers[cost_center.name] = cost_center

    def add_production_stage(self, stage: ProductionStage) -> None:
        self.production_stages[stage.name] = stage

    def add_customer(self, customer: Customer) -> None:
        self.customers[customer.code] = customer

    def add_employee(self, employee: Employee) -> None:
        self.employees[employee.code] = employee

    def add_advance(self, employee_code: str, amount: int) -> None:
        self.advances[employee_code] = self.advances.get(employee_code, 0) + amount

    def payroll_report(self) -> Dict[str, Dict[str, int]]:
        report = {}
        for code, employee in self.employees.items():
            advance = self.advances.get(code, 0)
            net_salary = employee.salary + employee.allowance - advance
            report[code] = {
                'name': employee.name,
                'salary': employee.salary,
                'allowance': employee.allowance,
                'advance': advance,
                'net_salary': net_salary,
            }
        return report

    def add_warehouse(self, warehouse: Warehouse) -> None:
        self.warehouses[warehouse.code] = warehouse

    def add_template(self, template: InvoiceTemplate) -> None:
        self.templates[template.name] = template

    def update_template(self, name: str, **kwargs) -> InvoiceTemplate:
        if name not in self.templates:
            raise KeyError('Template not found')

        template = self.templates[name]
        for key, value in kwargs.items():
            setattr(template, key, value)
        self.templates[name] = template
        return template

    def generate_whatsapp_message(self, template_name: str, customer_name: str, amount: int) -> str:
        template = self.templates.get(template_name)
        style = template.style if template else 'Standard'
        return f'مرحبا {customer_name}، هذا {template_name} ({style}) بقيمة {amount} ريال. يمكنكم التواصل معنا للتأكيد.'

    def invoice_links(self, template_name: str) -> Dict[str, str | None]:
        template = self.templates.get(template_name)
        warehouse = next(iter(self.warehouses.values()), None)
        cost_center = next(iter(self.cost_centers.values()), None)
        return {
            'warehouse': warehouse.code if warehouse else None,
            'cost_center': cost_center.name if cost_center else None,
            'revenue_account': template.revenue_account if template else None,
            'payment_account': template.payment_account if template else None,
        }

    def update_customer(self, code: str, **kwargs) -> Customer:
        if code not in self.customers:
            raise KeyError('Customer not found')

        customer = self.customers[code]
        for key, value in kwargs.items():
            setattr(customer, key, value)
        self.customers[code] = customer
        return customer

    def add_tenant(self, tenant: Tenant) -> None:
        self.tenants[tenant.code] = tenant

    def assign_user_to_tenant(self, username: str, tenant_code: str) -> str:
        if username not in self.users:
            raise KeyError('User not found')
        if tenant_code not in self.tenants:
            raise KeyError('Tenant not found')
        self.user_tenants[username] = tenant_code
        return tenant_code

    def add_subscription_plan(self, plan: SubscriptionPlan) -> None:
        self.subscription_plans[plan.name] = plan

    def add_gateway(self, gateway: PaymentGateway) -> None:
        self.gateways[gateway.name] = gateway

    def record_subscription_payment(self, username: str, plan_name: str, amount: int, payment_method: str = 'Cash') -> Dict[str, object]:
        if username not in self.users:
            raise KeyError('User not found')
        if plan_name not in self.subscription_plans:
            raise KeyError('Subscription plan not found')
        tenant_code = self.user_tenants.get(username, next(iter(self.tenants), None))
        if tenant_code is None or tenant_code not in self.tenants:
            raise KeyError('Tenant not assigned to user')

        gateway_account = self.resolve_payment_account(payment_method)
        entry = JournalEntry(
            date='2026-05-29',
            description=f'Subscription Payment {username}',
            lines=[(gateway_account, amount, 0), ('Subscription Revenue', 0, amount)],
        )
        self.post_entry(entry)
        payment = {
            'username': username,
            'tenant': tenant_code,
            'plan': plan_name,
            'amount': amount,
            'payment_method': payment_method,
            'entry': entry,
        }
        self.subscription_payments.append(payment)
        return payment

    def set_payment_account(self, payment_method: str, account_name: str) -> None:
        self.payment_accounts[payment_method] = account_name

    def resolve_payment_account(self, payment_method: str) -> str:
        gateway = self.gateways.get(payment_method)
        if gateway and gateway.enabled:
            return gateway.account_name
        return self.payment_accounts.get(payment_method, payment_method)

    def record_pos_sale(self, customer_code: str, items: List[POSItem], payment_method: str = 'Cash') -> Dict[str, object]:
        total = sum(item.total for item in items)
        cash_account = self.resolve_payment_account(payment_method)

        entry = JournalEntry(
            date='2026-05-29',
            description=f'POS Sale {customer_code}',
            lines=[(cash_account, total, 0), ('Sales Revenue', 0, total)],
        )
        self.post_entry(entry)
        return {
            'customer_code': customer_code,
            'items': items,
            'total': total,
            'payment_method': payment_method,
            'entry': entry,
        }

    def _ensure_account(self, name: str) -> None:
        if name not in self.accounts:
            self.add_account(Account(name, 'Other'))

    def post_entry(self, entry: JournalEntry) -> None:
        total_debit = sum(debit for _, debit, _ in entry.lines)
        total_credit = sum(credit for _, _, credit in entry.lines)
        if total_debit != total_credit:
            raise ValueError('Journal entry must balance: debits must equal credits.')

        for account_name, debit, credit in entry.lines:
            self._ensure_account(account_name)

        self.entries.append(entry)

    def _ledger_totals(self) -> Dict[str, Dict[str, int]]:
        totals = {name: {'debit': 0, 'credit': 0} for name in self.accounts}
        for entry in self.entries:
            for account_name, debit, credit in entry.lines:
                if account_name not in totals:
                    totals[account_name] = {'debit': 0, 'credit': 0}
                totals[account_name]['debit'] += debit
                totals[account_name]['credit'] += credit
        return totals

    def account_statement_links(self) -> Dict[str, Dict[str, object]]:
        totals = self._ledger_totals()
        links = {}

        for account_name, account in self.accounts.items():
            debit = totals[account_name]['debit']
            credit = totals[account_name]['credit']
            net = debit - credit

            if account.category == 'Asset':
                statement = 'Balance Sheet'
                section = 'Assets'
            elif account.category == 'Liability':
                statement = 'Balance Sheet'
                section = 'Liabilities'
            elif account.category == 'Equity':
                statement = 'Balance Sheet'
                section = 'Equity'
            elif account.category == 'Revenue':
                statement = 'Income Statement'
                section = 'Revenue'
            elif account.category == 'Expense':
                statement = 'Income Statement'
                section = 'Expenses'
            else:
                statement = 'Other'
                section = 'Other'

            links[account_name] = {
                'category': account.category,
                'statement': statement,
                'section': section,
                'debit': debit,
                'credit': credit,
                'net_amount': net,
            }

        return links

    def trial_balance(self) -> Dict[str, Dict[str, int]]:
        totals = self._ledger_totals()
        return {
            account_name: {
                'debit': totals[account_name]['debit'],
                'credit': totals[account_name]['credit'],
            }
            for account_name in sorted(totals)
        }

    def income_statement(self) -> Dict[str, int]:
        totals = self._ledger_totals()
        total_revenue = 0
        total_expenses = 0

        for account_name, account in self.accounts.items():
            if account.category == 'Revenue':
                total_revenue += totals[account_name]['credit'] - totals[account_name]['debit']
            elif account.category == 'Expense':
                total_expenses += totals[account_name]['debit'] - totals[account_name]['credit']

        return {
            'total_revenue': total_revenue,
            'total_expenses': total_expenses,
            'net_income': total_revenue - total_expenses,
        }

    def balance_sheet(self) -> Dict[str, int]:
        totals = self._ledger_totals()
        income = self.income_statement()

        assets = 0
        liabilities = 0
        equity = 0

        for account_name, account in self.accounts.items():
            if account.category == 'Asset':
                assets += totals[account_name]['debit'] - totals[account_name]['credit']
            elif account.category == 'Liability':
                liabilities += totals[account_name]['credit'] - totals[account_name]['debit']
            elif account.category == 'Equity':
                equity += totals[account_name]['credit'] - totals[account_name]['debit']

        equity += income['net_income']

        return {
            'assets': assets,
            'liabilities': liabilities,
            'equity': equity,
        }

    def costing_summary(self) -> Dict[str, Dict[str, object]]:
        stages = {
            stage.name: {
                'quantity': stage.quantity,
                'material_cost': stage.material_cost,
                'labor_cost': stage.labor_cost,
                'overhead_cost': stage.overhead_cost,
                'total_cost': stage.total_cost,
            }
            for stage in self.production_stages.values()
        }

        cost_centers = {}
        for center in self.cost_centers.values():
            total_cost = 0
            for stage_name, stage in stages.items():
                if stage_name == center.name:
                    total_cost += stage['total_cost']

            cost_centers[center.name] = {
                'type': center.center_type,
                'budget': center.budget,
                'overhead_rate': center.overhead_rate,
                'total_cost': total_cost,
            }

        return {
            'stages': stages,
            'cost_centers': cost_centers,
        }

    def financial_ratios(self) -> Dict[str, float]:
        income = self.income_statement()
        balance = self.balance_sheet()

        total_assets = balance['assets']
        current_assets = balance['assets']
        current_liabilities = balance['liabilities']
        total_liabilities = balance['liabilities']
        total_equity = balance['equity']
        revenue = income['total_revenue']
        net_income = income['net_income']

        current_ratio = (current_assets / current_liabilities) if current_liabilities else 0.0
        debt_to_equity = (total_liabilities / total_equity) if total_equity else 0.0
        return_on_assets = (net_income / total_assets) if total_assets else 0.0
        gross_margin = (revenue / revenue) if revenue else 0.0

        return {
            'current_ratio': current_ratio,
            'debt_to_equity': debt_to_equity,
            'return_on_assets': return_on_assets,
            'gross_margin': gross_margin,
        }


def export_report_excel(system: AccountingSystem, file_path: str) -> str:
    workbook = Workbook()
    default = workbook.active
    default.title = 'Entries'

    default.append(['date', 'description', 'account', 'debit', 'credit'])
    for entry in system.entries:
        for account_name, debit, credit in entry.lines:
            default.append([entry.date, entry.description, account_name, debit, credit])

    trial_ws = workbook.create_sheet('Trial Balance')
    trial_ws.append(['Account', 'Debit', 'Credit'])
    for account_name, values in system.trial_balance().items():
        trial_ws.append([account_name, values['debit'], values['credit']])

    income_ws = workbook.create_sheet('Income Statement')
    income_ws.append(['Metric', 'Value'])
    for key, value in system.income_statement().items():
        income_ws.append([key, value])

    balance_ws = workbook.create_sheet('Balance Sheet')
    balance_ws.append(['Metric', 'Value'])
    for key, value in system.balance_sheet().items():
        balance_ws.append([key, value])

    ratio_ws = workbook.create_sheet('Ratios')
    ratio_ws.append(['Ratio', 'Value'])
    for key, value in system.financial_ratios().items():
        ratio_ws.append([key, value])

    workbook.save(file_path)
    return file_path


def import_report_excel(system: AccountingSystem, file_path: str) -> AccountingSystem:
    workbook = load_workbook(file_path)
    if 'Entries' not in workbook.sheetnames:
        return system

    entries_by_key: Dict[Tuple[str, str], JournalEntry] = {}
    for row in workbook['Entries'].iter_rows(min_row=2, values_only=True):
        date, description, account_name, debit, credit = row
        if not account_name:
            continue

        key = (str(date), str(description))
        if key not in entries_by_key:
            entries_by_key[key] = JournalEntry(str(date), str(description), [])
        entries_by_key[key].lines.append((str(account_name), int(debit or 0), int(credit or 0)))

    for entry in entries_by_key.values():
        system.post_entry(entry)

    return system


def launch_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox

    system = AccountingSystem()
    system.add_account(Account('Cash', 'Asset'))
    system.add_account(Account('Bank', 'Asset'))
    system.add_account(Account('Sales Revenue', 'Revenue'))

    root = tk.Tk()
    root.title('Etqan Accounting Suite')
    root.geometry('520x420')
    root.minsize(500, 420)

    def export_action() -> None:
        path = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[('Excel files', '*.xlsx')])
        if path:
            export_report_excel(system, path)
            messagebox.showinfo('Export', f'تم تصدير التقرير إلى:\n{path}')

    def import_action() -> None:
        path = filedialog.askopenfilename(defaultextension='.xlsx', filetypes=[('Excel files', '*.xlsx')])
        if path:
            import_report_excel(system, path)
            messagebox.showinfo('Import', f'تم استيراد التقرير من:\n{path}')

    tk.Label(root, text='برنامج Etqan المحاسبي', font=('Arial', 14, 'bold')).pack(pady=(12, 8))

    dashboard_frame = tk.LabelFrame(root, text='لوحة القيادة', padx=8, pady=8)
    dashboard_frame.pack(fill='x', padx=10, pady=6)

    summary = system.dashboard_summary()
    metrics = [
        ('إجمالي المبيعات', summary['total_sales']),
        ('صافي الربح', summary['net_profit']),
        ('النقد المتوفر', summary['cash_balance']),
        ('قيمة المخزون', summary['inventory_value']),
    ]
    for idx, (label, value) in enumerate(metrics):
        tk.Label(dashboard_frame, text=f'{label}: {value}', anchor='w', font=('Arial', 10, 'bold')).grid(
            row=idx // 2, column=idx % 2, sticky='w', padx=6, pady=4
        )

    invoice_frame = tk.LabelFrame(root, text='إدارة الفواتير', padx=8, pady=8)
    invoice_frame.pack(fill='x', padx=10, pady=6)

    tk.Label(invoice_frame, text='اسم العميل').grid(row=0, column=0, sticky='w')
    invoice_customer = tk.Entry(invoice_frame)
    invoice_customer.grid(row=0, column=1, padx=4, pady=2)

    tk.Label(invoice_frame, text='المبلغ').grid(row=1, column=0, sticky='w')
    invoice_amount = tk.Entry(invoice_frame)
    invoice_amount.grid(row=1, column=1, padx=4, pady=2)

    tk.Label(invoice_frame, text='نوع الفاتورة').grid(row=2, column=0, sticky='w')
    invoice_type = tk.StringVar(value='فاتورة')
    tk.Entry(invoice_frame, textvariable=invoice_type).grid(row=2, column=1, padx=4, pady=2)

    def send_invoice_whatsapp() -> None:
        try:
            amount = int(invoice_amount.get())
            message = system.generate_whatsapp_message(invoice_type.get(), invoice_customer.get(), amount)
            messagebox.showinfo('WhatsApp', f'رسالة الفاتورة:\n{message}')
        except Exception as exc:
            messagebox.showerror('WhatsApp', f'حدث خطأ: {exc}')

    tk.Button(invoice_frame, text='إرسال عبر واتساب', command=send_invoice_whatsapp).grid(row=3, column=0, columnspan=2, pady=6)

    pos_frame = tk.LabelFrame(root, text='نقطة البيع', padx=8, pady=8)
    pos_frame.pack(fill='x', padx=10, pady=6)

    tk.Label(pos_frame, text='اسم الصنف').grid(row=0, column=0, sticky='w')
    item_name = tk.Entry(pos_frame)
    item_name.grid(row=0, column=1, padx=4, pady=2)

    tk.Label(pos_frame, text='الكمية').grid(row=1, column=0, sticky='w')
    qty = tk.Entry(pos_frame)
    qty.grid(row=1, column=1, padx=4, pady=2)

    tk.Label(pos_frame, text='السعر').grid(row=2, column=0, sticky='w')
    price = tk.Entry(pos_frame)
    price.grid(row=2, column=1, padx=4, pady=2)

    tk.Label(pos_frame, text='طريقة الدفع').grid(row=3, column=0, sticky='w')
    payment_var = tk.StringVar(value='Cash')
    tk.OptionMenu(pos_frame, payment_var, 'Cash', 'Bank', 'Card').grid(row=3, column=1, padx=4, pady=2)

    def add_pos_sale() -> None:
        try:
            receipt = system.record_pos_sale('POS-UI', [POSItem(item_name.get(), int(qty.get()), int(price.get()))], payment_method=payment_var.get())
            messagebox.showinfo('POS', f'تم البيع بنجاح\nالإجمالي: {receipt["total"]}\nطريقة الدفع: {receipt["payment_method"]}')
        except Exception as exc:
            messagebox.showerror('POS', f'حدث خطأ: {exc}')

    tk.Button(pos_frame, text='إتمام البيع', command=add_pos_sale).grid(row=4, column=0, columnspan=2, pady=6)

    inventory_frame = tk.LabelFrame(root, text='إدارة المخزون', padx=8, pady=8)
    inventory_frame.pack(fill='x', padx=10, pady=6)

    tk.Label(inventory_frame, text='رمز الصنف').grid(row=0, column=0, sticky='w')
    inventory_code = tk.Entry(inventory_frame)
    inventory_code.grid(row=0, column=1, padx=4, pady=2)

    tk.Label(inventory_frame, text='اسم الصنف').grid(row=1, column=0, sticky='w')
    inventory_name = tk.Entry(inventory_frame)
    inventory_name.grid(row=1, column=1, padx=4, pady=2)

    tk.Label(inventory_frame, text='الكمية').grid(row=2, column=0, sticky='w')
    inventory_qty = tk.Entry(inventory_frame)
    inventory_qty.grid(row=2, column=1, padx=4, pady=2)

    tk.Label(inventory_frame, text='السعر').grid(row=3, column=0, sticky='w')
    inventory_price = tk.Entry(inventory_frame)
    inventory_price.grid(row=3, column=1, padx=4, pady=2)

    tk.Label(inventory_frame, text='الباركود').grid(row=4, column=0, sticky='w')
    inventory_barcode = tk.Entry(inventory_frame)
    inventory_barcode.grid(row=4, column=1, padx=4, pady=2)

    tk.Label(inventory_frame, text='صورة الصنف').grid(row=5, column=0, sticky='w')
    inventory_image = tk.Entry(inventory_frame)
    inventory_image.grid(row=5, column=1, padx=4, pady=2)

    def choose_image_path() -> None:
        path = filedialog.askopenfilename(filetypes=[('Images', '*.png *.jpg *.jpeg *.gif *.bmp')])
        if path:
            inventory_image.delete(0, tk.END)
            inventory_image.insert(0, path)

    tk.Button(inventory_frame, text='استعراض صورة', command=choose_image_path).grid(row=5, column=2, padx=4, pady=2)

    def add_inventory_action() -> None:
        try:
            system.add_inventory_item(InventoryItem(
                code=inventory_code.get().strip(),
                name=inventory_name.get().strip(),
                quantity=int(inventory_qty.get() or 0),
                price=int(inventory_price.get() or 0),
                barcode=inventory_barcode.get().strip(),
                image_path=inventory_image.get().strip(),
            ))
            messagebox.showinfo('Inventory', 'تم حفظ الصنف بنجاح')
        except Exception as exc:
            messagebox.showerror('Inventory', f'حدث خطأ: {exc}')

    tk.Button(inventory_frame, text='إضافة صنف', command=add_inventory_action).grid(row=6, column=0, columnspan=3, pady=6)

    tenant_frame = tk.LabelFrame(root, text='إدارة المستأجرين والاشتراكات', padx=8, pady=8)
    tenant_frame.pack(fill='x', padx=10, pady=6)

    tk.Label(tenant_frame, text='اسم المستأجر').grid(row=0, column=0, sticky='w')
    tenant_name = tk.Entry(tenant_frame)
    tenant_name.grid(row=0, column=1, padx=4, pady=2)

    tk.Label(tenant_frame, text='البريد').grid(row=1, column=0, sticky='w')
    tenant_email = tk.Entry(tenant_frame)
    tenant_email.grid(row=1, column=1, padx=4, pady=2)

    tk.Label(tenant_frame, text='اسم الخطة').grid(row=2, column=0, sticky='w')
    plan_name = tk.Entry(tenant_frame)
    plan_name.grid(row=2, column=1, padx=4, pady=2)

    tk.Label(tenant_frame, text='السعر').grid(row=3, column=0, sticky='w')
    plan_price = tk.Entry(tenant_frame)
    plan_price.grid(row=3, column=1, padx=4, pady=2)

    def add_tenant_action() -> None:
        try:
            code = tenant_name.get().strip().replace(' ', '-').lower()
            system.add_tenant(Tenant(code, tenant_name.get().strip(), tenant_email.get().strip()))
            system.add_subscription_plan(SubscriptionPlan(plan_name.get().strip(), int(plan_price.get() or 0), 'monthly'))
            messagebox.showinfo('Tenant', 'تم حفظ المستأجر والخطة بنجاح')
        except Exception as exc:
            messagebox.showerror('Tenant', f'حدث خطأ: {exc}')

    tk.Button(tenant_frame, text='إضافة مستأجر وخطة', command=add_tenant_action).grid(row=4, column=0, columnspan=2, pady=6)

    tk.Button(root, text='تصدير تقرير Excel', width=28, command=export_action).pack(pady=6)
    tk.Button(root, text='استيراد تقرير Excel', width=28, command=import_action).pack(pady=6)
    tk.Button(root, text='عرض القوائم المالية', width=28, command=lambda: messagebox.showinfo('Reports', f'الإيراد: {system.income_statement()["total_revenue"]}\nالصافي: {system.income_statement()["net_income"]}')).pack(pady=6)
    tk.Button(root, text='تحديث لوحة القيادة', width=28, command=lambda: messagebox.showinfo('Dashboard', '\n'.join([f'{label}: {value}' for label, value in metrics]))).pack(pady=6)
    tk.Button(root, text='خروج', width=28, command=root.destroy).pack(pady=6)

    root.mainloop()


def demo() -> None:
    system = AccountingSystem()

    system.add_account(Account('Cash', 'Asset'))
    system.add_account(Account('Sales Revenue', 'Revenue'))
    system.add_account(Account('Rent Expense', 'Expense'))
    system.add_account(Account('Owner Capital', 'Equity'))

    system.post_entry(JournalEntry('2026-05-01', 'Sale of services', [
        ('Cash', 5000, 0),
        ('Sales Revenue', 0, 5000),
    ]))
    system.post_entry(JournalEntry('2026-05-02', 'Paid rent', [
        ('Rent Expense', 800, 0),
        ('Cash', 0, 800),
    ]))

    print('--- Trial Balance ---')
    for name, values in system.trial_balance().items():
        print(f'{name}: debit={values["debit"]}, credit={values["credit"]}')

    print('\n--- Income Statement ---')
    print(system.income_statement())

    print('\n--- Balance Sheet ---')
    print(system.balance_sheet())


if __name__ == '__main__':
    launch_gui()
