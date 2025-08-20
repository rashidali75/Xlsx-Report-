from odoo import api, fields, models, _
import xlwt
import base64
from io import BytesIO


class CustomerInvoiceReport(models.TransientModel):
    _name = 'customer.last.invoice.report'
    _description = 'Customer Last Invoice Report'

    customer_ids = fields.Many2many('res.partner')
    create_date_from = fields.Date('Create Date From')
    create_date_to = fields.Date('Create Date To')


    # For Excel Report
    my_xl_file = fields.Binary('Excel Report')
    file_name = fields.Char('File Name')

    def print_report(self):

        workbook = xlwt.Workbook(encoding='utf-8')
        worksheet = workbook.add_sheet('Monthly Report', cell_overwrite_ok=True)
        heading_style = xlwt.easyxf(
            'font: bold on,height 300;align: wrap on,vert centre, horiz center; align: wrap yes,vert centre, horiz center;pattern: pattern solid, fore-colour aqua;border: left thin,right thin,top thin,bottom thin')
        main_table_heading_style = xlwt.easyxf(
            'font: bold on,height 220;align: wrap on,vert centre, horiz center; align: wrap yes,vert centre, horiz center;pattern: pattern solid, fore-colour light_green;border: left thin,right thin,top thin,bottom thin')
        table_heading_style = xlwt.easyxf(
            'font: bold on,height 220;align: wrap on,vert centre, horiz center; align: wrap yes,vert centre, horiz center;pattern: pattern solid, fore-colour aqua;border: left thin,right thin,top thin,bottom thin')
        dept_heading_style = xlwt.easyxf(
            'font: bold on,height 220;align: wrap on,vert centre, horiz left; align: wrap yes,vert centre;pattern: pattern solid, fore-colour light_green;border: left thin,right thin,top thin,bottom thin')
        columns_center_bold_style = xlwt.easyxf(
            'font: height 200;align: wrap on,vert centre, horiz center; align: wrap yes,vert centre; border: left thin,right thin,top thin,bottom thin')
        top_center_bold_style = xlwt.easyxf(
            'font: bold on, height 200;align: wrap on,vert centre, horiz left; align: wrap yes,vert centre;')
        columns_right_bold_style = xlwt.easyxf(
            'font: height 200;align: wrap on,vert centre, horiz right; align: wrap yes,vert centre; border: left thin,right thin,top thin,bottom thin')
        table_right_heading_style = xlwt.easyxf(
            'font: bold on,height 220;align: wrap on,vert centre, horiz right; align: wrap yes,vert centre, horiz right;pattern: pattern solid, fore-colour aqua;border: left thin,right thin,top thin,bottom thin')
        columns_left_bold_style = xlwt.easyxf(
            'font: height 200;align: wrap on,vert centre, horiz left; align: wrap yes,vert centre; border: left thin,right thin,top thin,bottom thin')

        # worksheet.col(0).width = 6000
        # worksheet.col(1).width = 6000
        # worksheet.col(2).width = 3000
        # worksheet.col(3).width = 5000
        # worksheet.col(4).width = 5000
        # worksheet.col(5).width = 4000
        # worksheet.col(6).width = 5000
        # worksheet.col(7).width = 6000
        for index in range(0,13):
            worksheet.col(index).width = 6000
        worksheet.row(0).height = 500

        domain = []
        if self.customer_ids:
            domain.append(
                ('id', 'in', self.customer_ids.ids)
            )
        if self.create_date_from:
            domain.append(
                ('create_date','>=',self.create_date_from)
            )
        if self.create_date_to:
            domain.append(
                ('create_date','<=',self.create_date_to)
            )
        customers = self.env['res.partner'].sudo().search(domain)
        customer_with_invoice_ids = customers.filtered(lambda l: l.invoice_ids and l.invoice_ids.filtered(lambda l: l.move_type in ['out_invoice']))


        for wizard in self:
            pass
        worksheet.write(0, 0, 'Sr.', top_center_bold_style)
        worksheet.write_merge(0, 0, 1, 1, 'Customer Name', top_center_bold_style)
        worksheet.write_merge(0, 0, 2, 2, 'Customer Creation Date', top_center_bold_style)
        worksheet.write_merge(0, 0, 3, 3, 'Email', top_center_bold_style)
        worksheet.write_merge(0, 0, 4, 4, 'Country', top_center_bold_style)
        worksheet.write_merge(0, 0, 5, 5, 'Mobile Number', top_center_bold_style)
        worksheet.write_merge(0, 0, 6, 6, 'Last Invoice Number', top_center_bold_style)
        worksheet.write_merge(0, 0, 7, 7, 'Last Sales Person', top_center_bold_style)
        worksheet.write_merge(0, 0, 8, 8, 'Last Invoice Create Date', top_center_bold_style)
        worksheet.write_merge(0, 0, 9, 9, 'Last Invoice Date', top_center_bold_style)
        worksheet.write_merge(0, 0, 10, 10, 'Product Name', top_center_bold_style)
        worksheet.write_merge(0, 0, 11, 11, 'Product label', top_center_bold_style)
        worksheet.write_merge(0, 0, 12, 12, 'Product Category', top_center_bold_style)

        row = 1
        sr = 1
        for customer in customer_with_invoice_ids:
            worksheet.write(row, 0, _(sr or ""))
            worksheet.write(row, 1, _(customer.name or ""))
            worksheet.write(row, 2, _(customer.create_date.strftime("%d/%m/%Y") or ""))
            worksheet.write(row, 3, _(customer.email or ""))
            worksheet.write(row, 4, _(customer.country_id.name or ""))
            worksheet.write(row, 5, _(customer.mobile or ""))
            sr = sr + 1
            for invoice in customer.invoice_ids.filtered(lambda l: l.move_type in ['out_invoice']).sorted('create_date')[-1]:
                worksheet.write(row, 6, _(invoice.name or ""))
                worksheet.write(row, 7, _(invoice.invoice_user_id.name or ""))
                worksheet.write(row, 8, _(invoice.create_date.strftime("%d/%m/%Y") or ""))
                worksheet.write(row, 9, _(invoice.invoice_date.strftime("%d/%m/%Y") if invoice.invoice_date else ""))
                row = row + 1
                for product in invoice.invoice_line_ids:
                    worksheet.write(row, 10, _(product.product_id.name or ""))
                    worksheet.write(row, 11, _(product.name or ""))
                    worksheet.write(row, 12, _(product.product_id.categ_id.name or ""))
                    row = row + 1



        stream = BytesIO()
        workbook.save(stream)
        excel_file = base64.encodebytes(stream.getvalue())
        wizard.my_xl_file = excel_file
        wizard.file_name = 'Customer_Report.xls'
        stream.close()
        return {
            'type': 'ir.actions.act_url',
            'url': 'web/content/?model=customer.last.invoice.report&field=my_xl_file&download=true&id=%s&filename=%s' % (
                self.id, 'Customer_Report.xls'),
        }



