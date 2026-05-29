import os
import tempfile
import unittest

from openpyxl import load_workbook

from accounting_app import (
    AccountingSystem,
    Account,
    CostCenter,
    Customer,
    Employee,
    InventoryItem,
    InvoiceTemplate,
    JournalEntry,
    PaymentGateway,
    SubscriptionPlan,
    Tenant,
    POSItem,
    ProductionStage,
    User,
    Warehouse,
    export_report_excel,
    import_report_excel,
)


class AccountingSystemTests(unittest.TestCase):
    def setUp(self):
        self.system = AccountingSystem()
        self.system.add_account(Account('Cash', 'Asset'))
        self.system.add_account(Account('Accounts Receivable', 'Asset'))
        self.system.add_account(Account('Sales Revenue', 'Revenue'))
        self.system.add_account(Account('Rent Expense', 'Expense'))
        self.system.add_account(Account('Owner Capital', 'Equity'))
        self.system.add_account(Account('Accounts Payable', 'Liability'))

    def test_post_entry_and_trial_balance(self):
        entry = JournalEntry(
            date='2026-05-01',
            description='Initial investment',
            lines=[
                ('Cash', 10000, 0),
                ('Owner Capital', 0, 10000),
            ],
        )
        self.system.post_entry(entry)

        trial_balance = self.system.trial_balance()

        self.assertEqual(trial_balance['Cash']['debit'], 10000)
        self.assertEqual(trial_balance['Owner Capital']['credit'], 10000)

    def test_income_statement_and_balance_sheet(self):
        self.system.post_entry(JournalEntry('2026-05-01', 'Sale', [
            ('Cash', 5000, 0),
            ('Sales Revenue', 0, 5000),
        ]))
        self.system.post_entry(JournalEntry('2026-05-02', 'Rent', [
            ('Rent Expense', 800, 0),
            ('Cash', 0, 800),
        ]))

        income_statement = self.system.income_statement()
        balance_sheet = self.system.balance_sheet()

        self.assertEqual(income_statement['total_revenue'], 5000)
        self.assertEqual(income_statement['total_expenses'], 800)
        self.assertEqual(income_statement['net_income'], 4200)
        self.assertEqual(balance_sheet['assets'], 4200)
        self.assertEqual(balance_sheet['liabilities'], 0)
        self.assertEqual(balance_sheet['equity'], 4200)

    def test_production_stage_and_cost_center_costing(self):
        self.system.add_cost_center(CostCenter('Cutting', 'Production', 1000, 200))
        self.system.add_cost_center(CostCenter('Assembly', 'Production', 800, 150))

        self.system.add_production_stage(ProductionStage('Cutting', 100, 700, 150))
        self.system.add_production_stage(ProductionStage('Assembly', 80, 500, 120))

        summary = self.system.costing_summary()

        self.assertEqual(summary['stages']['Cutting']['total_cost'], 850)
        self.assertEqual(summary['stages']['Assembly']['total_cost'], 620)
        self.assertEqual(summary['cost_centers']['Cutting']['total_cost'], 850)
        self.assertEqual(summary['cost_centers']['Assembly']['total_cost'], 620)

    def test_financial_ratios(self):
        self.system.post_entry(JournalEntry('2026-05-01', 'Sale', [
            ('Cash', 12000, 0),
            ('Sales Revenue', 0, 12000),
        ]))
        self.system.post_entry(JournalEntry('2026-05-02', 'Borrow', [
            ('Cash', 5000, 0),
            ('Accounts Payable', 0, 5000),
        ]))

        ratios = self.system.financial_ratios()

        self.assertAlmostEqual(ratios['current_ratio'], 3.4)
        self.assertAlmostEqual(ratios['debt_to_equity'], 0.4166666667)
        self.assertAlmostEqual(ratios['gross_margin'], 1.0)

    def test_account_links_to_financial_statements(self):
        self.system.post_entry(JournalEntry('2026-05-01', 'Sale', [
            ('Cash', 5000, 0),
            ('Sales Revenue', 0, 5000),
        ]))

        mapping = self.system.account_statement_links()

        self.assertEqual(mapping['Cash']['statement'], 'Balance Sheet')
        self.assertEqual(mapping['Cash']['section'], 'Assets')
        self.assertEqual(mapping['Sales Revenue']['statement'], 'Income Statement')
        self.assertEqual(mapping['Sales Revenue']['section'], 'Revenue')

    def test_customer_management(self):
        customer = Customer('C-100', 'أحمد', 'ahmed@example.com', '0500000000', 'نشط')
        self.system.add_customer(customer)

        self.assertIn('C-100', self.system.customers)
        self.assertEqual(self.system.customers['C-100'].name, 'أحمد')

        self.system.update_customer('C-100', status='مميز')
        self.assertEqual(self.system.customers['C-100'].status, 'مميز')

    def test_pos_sale(self):
        self.system.add_account(Account('Cash', 'Asset'))
        self.system.add_account(Account('Sales Revenue', 'Revenue'))

        receipt = self.system.record_pos_sale('C-1', [
            POSItem('Item A', 2, 25),
            POSItem('Item B', 1, 15),
        ], payment_method='Cash')

        self.assertEqual(receipt['total'], 65)
        self.assertEqual(len(self.system.entries), 1)
        self.assertEqual(self.system.entries[0].description, 'POS Sale C-1')

    def test_pos_supports_multiple_payment_methods(self):
        self.system.add_account(Account('Cash', 'Asset'))
        self.system.add_account(Account('Sales Revenue', 'Revenue'))
        self.system.add_account(Account('Bank', 'Asset'))

        receipt = self.system.record_pos_sale('C-2', [POSItem('Item A', 1, 40)], payment_method='Bank')

        self.assertEqual(receipt['payment_method'], 'Bank')
        self.assertEqual(receipt['total'], 40)

    def test_each_payment_method_links_to_direct_account(self):
        self.system.add_account(Account('Cash', 'Asset'))
        self.system.add_account(Account('Bank', 'Asset'))
        self.system.add_account(Account('Sales Revenue', 'Revenue'))
        self.system.set_payment_account('Bank', 'Bank')

        receipt = self.system.record_pos_sale('C-3', [POSItem('Item A', 1, 25)], payment_method='Bank')

        self.assertEqual(receipt['entry'].lines[0][0], 'Bank')
        self.assertEqual(receipt['entry'].lines[1][0], 'Sales Revenue')

    def test_payment_gateway_can_be_mapped_to_account(self):
        self.system.add_account(Account('Cash', 'Asset'))
        self.system.add_account(Account('Bank', 'Asset'))
        self.system.add_account(Account('Sales Revenue', 'Revenue'))
        self.system.add_gateway(PaymentGateway('Moyasar', 'Bank'))

        receipt = self.system.record_pos_sale('C-5', [POSItem('Item A', 1, 30)], payment_method='Moyasar')

        self.assertEqual(receipt['entry'].lines[0][0], 'Bank')
        self.assertEqual(receipt['total'], 30)

    def test_payment_method_can_be_mapped_to_custom_account(self):
        self.system.add_account(Account('Cash', 'Asset'))
        self.system.add_account(Account('Bank', 'Asset'))
        self.system.add_account(Account('Card Terminal', 'Asset'))
        self.system.add_account(Account('Sales Revenue', 'Revenue'))
        self.system.set_payment_account('Card', 'Card Terminal')

        receipt = self.system.record_pos_sale('C-4', [POSItem('Item A', 1, 10)], payment_method='Card')

        self.assertEqual(receipt['entry'].lines[0][0], 'Card Terminal')

    def test_invoice_and_purchase_templates(self):
        self.system.add_template(InvoiceTemplate('فاتورة مبيعات', 'Invoice', 'Sales Revenue', 'Cash'))
        self.system.add_template(InvoiceTemplate('طلب شراء', 'Purchase Order', None, None))

        template = self.system.templates['فاتورة مبيعات']
        self.assertEqual(template.document_type, 'Invoice')
        self.assertEqual(template.revenue_account, 'Sales Revenue')

        self.assertIsNone(self.system.templates['طلب شراء'].revenue_account)
        self.assertIsNone(self.system.templates['طلب شراء'].payment_account)

    def test_warehouse_and_cost_center_links(self):
        self.system.add_warehouse(Warehouse('W1', 'المخزن الرئيسي', 'Cash'))
        self.system.add_cost_center(CostCenter('C1', 'Production', 100, 10))

        self.system.add_template(InvoiceTemplate('فاتورة', 'Invoice', 'Sales Revenue', 'Cash'))

        links = self.system.invoice_links('فاتورة')

        self.assertEqual(links['warehouse'], 'W1')
        self.assertEqual(links['cost_center'], 'C1')
        self.assertEqual(links['revenue_account'], 'Sales Revenue')

    def test_hr_payroll_and_advances(self):
        self.system.add_employee(Employee('E1', 'أحمد', 5000, 500))
        self.system.add_advance('E1', 300)

        payroll = self.system.payroll_report()

        self.assertEqual(payroll['E1']['salary'], 5000)
        self.assertEqual(payroll['E1']['advance'], 300)
        self.assertEqual(payroll['E1']['net_salary'], 5200)

    def test_dashboard_inventory_and_users(self):
        self.system.add_account(Account('Cash', 'Asset'))
        self.system.add_account(Account('Sales Revenue', 'Revenue'))
        self.system.post_entry(JournalEntry('2026-05-01', 'Sale', [
            ('Cash', 1000, 0),
            ('Sales Revenue', 0, 1000),
        ]))
        self.system.add_user(User('admin', 'admin', 'admin'))
        self.system.add_inventory_item(InventoryItem('SKU-1', 'Item A', 10, 20))
        self.system.adjust_inventory('SKU-1', 5)

        self.assertTrue(self.system.authenticate_user('admin', 'admin'))
        self.assertEqual(self.system.dashboard_summary()['total_sales'], 1000)
        self.assertEqual(self.system.dashboard_summary()['inventory_value'], 300)
        self.assertEqual(self.system.dashboard_summary()['inventory_items'], 1)

    def test_sqlite_persists_users_and_inventory(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            db_path = os.path.join(tmpdir, 'etqan.db')
            first = AccountingSystem(db_path)
            first.add_user(User('admin', 'admin', 'admin'))
            first.add_inventory_item(InventoryItem('SKU-1', 'Item A', 10, 20))

            second = AccountingSystem(db_path)

            self.assertTrue(second.authenticate_user('admin', 'admin'))
            self.assertEqual(second.inventory['SKU-1'].quantity, 10)
            self.assertEqual(second.inventory['SKU-1'].value, 200)

    def test_multi_tenant_subscription_billing(self):
        self.system.add_account(Account('Cash', 'Asset'))
        self.system.add_account(Account('Bank', 'Asset'))
        self.system.add_account(Account('Subscription Revenue', 'Revenue'))
        self.system.add_gateway(PaymentGateway('Moyasar', 'Bank'))

        tenant = Tenant('T1', 'شركة أولى', 'owner@example.com')
        self.system.add_tenant(tenant)
        self.system.add_user(User('owner', 'secret', 'owner'))
        self.system.assign_user_to_tenant('owner', 'T1')
        self.system.add_subscription_plan(SubscriptionPlan('Basic', 500, 'monthly'))

        receipt = self.system.record_subscription_payment('owner', 'Basic', 500, 'Moyasar')

        self.assertEqual(receipt['tenant'], 'T1')
        self.assertEqual(receipt['entry'].lines[0][0], 'Bank')
        self.assertEqual(receipt['entry'].lines[1][0], 'Subscription Revenue')

    def test_invoice_whatsapp_message_generation(self):
        self.system.add_template(InvoiceTemplate('فاتورة', 'Invoice', 'Sales Revenue', 'Cash'))
        message = self.system.generate_whatsapp_message('فاتورة', 'أحمد', 150)

        self.assertIn('أحمد', message)
        self.assertIn('150', message)
        self.assertIn('فاتورة', message)

    def test_export_and_import_excel_report(self):
        self.system.post_entry(JournalEntry('2026-05-01', 'Sale', [
            ('Cash', 5000, 0),
            ('Sales Revenue', 0, 5000),
        ]))

        with tempfile.TemporaryDirectory() as tmpdir:
            file_path = os.path.join(tmpdir, 'report.xlsx')
            export_report_excel(self.system, file_path)

            self.assertTrue(os.path.exists(file_path))
            workbook = load_workbook(file_path)
            self.assertIn('Trial Balance', workbook.sheetnames)

            imported = AccountingSystem()
            imported.add_account(Account('Cash', 'Asset'))
            imported.add_account(Account('Sales Revenue', 'Revenue'))
            import_report_excel(imported, file_path)

            self.assertEqual(imported.entries[0].description, 'Sale')


if __name__ == '__main__':
    unittest.main()
