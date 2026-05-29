import gradio as gr

from accounting_app import (
    AccountingSystem,
    Account,
    PaymentGateway,
    SubscriptionPlan,
    Tenant,
    User,
)


def build_demo_system() -> AccountingSystem:
    system = AccountingSystem()
    system.add_account(Account('Cash', 'Asset'))
    system.add_account(Account('Bank', 'Asset'))
    system.add_account(Account('Subscription Revenue', 'Revenue'))
    system.add_gateway(PaymentGateway('Moyasar', 'Bank'))

    system.add_tenant(Tenant('T1', 'شركة أولى', 'owner@example.com'))
    system.add_user(User('owner', 'secret', 'owner'))
    system.assign_user_to_tenant('owner', 'T1')
    system.add_subscription_plan(SubscriptionPlan('Basic', 500, 'monthly'))
    return system


def dashboard_summary() -> str:
    system = build_demo_system()
    summary = system.dashboard_summary()
    return (
        "إجمالي المبيعات: " + str(summary['total_sales']) + "\n"
        "صافي الربح: " + str(summary['net_profit']) + "\n"
        "النقد المتوفر: " + str(summary['cash_balance']) + "\n"
        "قيمة المخزون: " + str(summary['inventory_value'])
    )


def process_subscription(username: str, plan_name: str, amount: int, gateway: str):
    system = build_demo_system()
    try:
        receipt = system.record_subscription_payment(username, plan_name, int(amount), gateway)
        return (
            "تم استلام الدفع بنجاح.\n"
            f"المستأجر: {receipt['tenant']}\n"
            f"الخطة: {receipt['plan']}\n"
            f"المبلغ: {receipt['amount']}\n"
            f"البوابة: {receipt['payment_method']}\n"
            f"الحساب المحاسبي: {receipt['entry'].lines[0][0]}"
        )
    except Exception as exc:
        return f"حدث خطأ: {exc}"


with gr.Blocks(title='Etqan Cloud') as demo:
    gr.Markdown("# Etqan Cloud\n\nنسخة ويب احترافية للنظام المحاسبي والمالي، مع دعم الاشتراكات والبوابات الدفع.")
    gr.Markdown("- دورة محاسبية كاملة\n- لوحــة قيادة\n- نظام اشتراكات متعدد المستأجرين\n- دعم بوابات الدفع")

    with gr.Tab("لوحة القيادة"):
        out = gr.Textbox(label='ملخص النظام', lines=8)
        btn = gr.Button('عرض الملخص')
        btn.click(fn=dashboard_summary, inputs=None, outputs=out)

    with gr.Tab("مدفوعات الاشتراكات"):
        username = gr.Textbox(label='اسم المستخدم', value='owner')
        plan_name = gr.Textbox(label='اسم الخطة', value='Basic')
        amount = gr.Number(label='المبلغ', value=500)
        gateway = gr.Textbox(label='اسم البوابة', value='Moyasar')
        result = gr.Textbox(label='نتيجة الدفع', lines=8)
        submit = gr.Button('تسجيل الدفع')
        submit.click(fn=process_subscription, inputs=[username, plan_name, amount, gateway], outputs=result)

    gr.Markdown("يمكن رفع هذا الملف مباشرة على Hugging Face Spaces مع requirements.txt")


if __name__ == '__main__':
    demo.launch(theme=gr.themes.Soft())
