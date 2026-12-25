from django.core.management.base import BaseCommand
from xyserver.invoice_jobs import maintenance, run_one


class Command(BaseCommand):
    help = "处理到期的发票复验和导出任务"

    def handle(self, *args, **options):
        maintenance()
        while run_one():
            pass
