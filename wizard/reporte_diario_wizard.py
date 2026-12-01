# -*- coding: utf-8 -*-
"""Reporte Diario de Ingresos: el MISMO Excel que Lupatini usaba en Odoo 17
(lupatini_reporte_diario 17.0.1.4.5, `lupatini.reporte.diario.wizard`), pedido por Anael el
30/11/2026 al arrancar con el sistema nuevo.

Tres partes, con los mismos encabezados y el mismo orden que en el 17:
  1. Ventas por sucursal: ventas sin IVA (FA + ND − NC) y lo cobrado en efectivo, tarjetas y
     Mercado Pago.
  2. Cheques de terceros recibidos en el día.
  3. Transferencias por banco.

Lo cobrado sale del mismo motor que «Ingresos por medio de cobro» (`yaguven.ingresos.wizard`):
sólo clientes, las reversiones restan, y en Odoo 20 entra también lo cobrado en el mostrador
(pagos que crea el POS y efectivo de la caja). Así los dos reportes no pueden dar distinto.
"""
import io
from collections import defaultdict
from datetime import datetime, time

import pytz

from odoo import _, fields, models
from odoo.exceptions import UserError

from .ingresos_wizard import ESTADOS_FUERA

try:
    import xlsxwriter
except ImportError:
    xlsxwriter = None

SIN_SUCURSAL = '(Sin sucursal)'


class ReporteDiarioWizard(models.TransientModel):
    _name = 'yaguven.reporte.diario.wizard'
    _description = 'Reporte Diario de Ingresos'

    date = fields.Date(string='Fecha', required=True, default=fields.Date.context_today)
    company_id = fields.Many2one(
        'res.company', string='Empresa', required=True,
        default=lambda self: self.env.company,
    )

    # -------------------------------------------------------------------------
    # Datos
    # -------------------------------------------------------------------------

    @staticmethod
    def _nombre(ou):
        return ou.name if ou else SIN_SUCURSAL

    def _motor(self):
        """Las filas de cobro del día, del motor común (ingresos_wizard)."""
        w = self.env['yaguven.ingresos.wizard'].with_company(self.company_id).new({
            'date_from': self.date, 'date_to': self.date, 'company_id': self.company_id.id})
        return w._filas_pagos() + w._filas_efectivo_pos()

    def _ventas_por_ou(self):
        """Venta neta sin IVA por sucursal: FA + ND − NC del día (como en el 17), más las ventas
        de caja que no se facturaron (en el 17 no había caja)."""
        ventas = defaultdict(float)
        movs = self.env['account.move'].search([
            ('company_id', '=', self.company_id.id),
            ('move_type', 'in', ('out_invoice', 'out_refund')),
            ('state', '=', 'posted'),
            ('invoice_date', '=', self.date),
        ])
        con_uo = 'operating_unit_id' in movs._fields
        for m in movs:
            ou = (m.operating_unit_id if con_uo else False) or m.journal_id.operating_unit_id
            signo = -1 if m.move_type == 'out_refund' else 1
            ventas[self._nombre(ou)] += signo * m.amount_untaxed

        tz = pytz.timezone(self.env.user.tz or 'America/Argentina/Buenos_Aires')
        desde = tz.localize(datetime.combine(self.date, time.min)).astimezone(pytz.utc).replace(tzinfo=None)
        hasta = tz.localize(datetime.combine(self.date, time.max)).astimezone(pytz.utc).replace(tzinfo=None)
        # sudo: el reporte es para el contable, que puede no tener permiso de Punto de venta;
        # sólo se leen totales de la empresa del reporte.
        sin_factura = self.env['pos.order'].sudo().search([
            ('company_id', '=', self.company_id.id),
            ('state', 'in', ('paid', 'done')),
            ('account_move', '=', False),
            ('date_order', '>=', desde), ('date_order', '<=', hasta),
        ])
        for o in sin_factura:
            ventas[self._nombre(o.config_id.operating_unit_id)] += o.amount_total - o.amount_tax
        return ventas

    def _cheques(self):
        """Cheques de terceros recibidos en el día: los que entraron con un cobro de cliente."""
        cheques = self.env['l10n_latam.check'].search([
            ('payment_id.company_id', '=', self.company_id.id),
            ('payment_id.payment_type', '=', 'inbound'),
            ('payment_id.state', 'not in', ESTADOS_FUERA),
            ('payment_id.date', '=', self.date),
        ])
        filas = []
        for ch in cheques:
            p = ch.payment_id
            ou = (p.pos_session_id.sudo().config_id.operating_unit_id
                  or p.journal_id.operating_unit_id or p.move_id.operating_unit_id)
            filas.append({
                'cliente': p.partner_id.display_name or '',
                'sucursal': self._nombre(ou),
                'nro_valor': ch.name or '',
                'fecha_ingreso': p.date,
                'vencimiento': ch.payment_date,
                'importe': ch.amount,
            })
        filas.sort(key=lambda f: (f['sucursal'] == SIN_SUCURSAL, f['sucursal']))
        return filas

    def _datos(self):
        self = self.with_company(self.company_id)
        filas = self._motor()
        ingresos = {t: defaultdict(float) for t in ('cash', 'card', 'mp')}
        bancos = defaultdict(float)
        for f in filas:
            suc = f['sucursal'] if f['ou'] else SIN_SUCURSAL
            if f['clave'] in ingresos:
                ingresos[f['clave']][suc] += f['importe']
            elif f['clave'] == 'bank':
                bancos[f['diario']] += f['importe']
        return self._ventas_por_ou(), ingresos, self._cheques(), sorted(bancos.items())

    # -------------------------------------------------------------------------
    # Excel (mismo formato que el 17)
    # -------------------------------------------------------------------------

    def action_export_excel(self):
        self.ensure_one()
        if not xlsxwriter:
            raise UserError(_('Se requiere la librería xlsxwriter para exportar a Excel.'))
        output = io.BytesIO()
        wb = xlsxwriter.Workbook(output, {'in_memory': True})
        self._write_excel(wb)
        wb.close()
        att = self.env['ir.attachment'].create({
            'name': 'reporte_diario_%s.xlsx' % self.date.strftime('%Y%m%d'),
            'type': 'binary',
            'raw': output.getvalue(),
            'mimetype': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        })
        return {'type': 'ir.actions.act_url',
                'url': '/web/content/%d?download=true' % att.id, 'target': 'new'}

    def _formatos(self, wb):
        return {
            'title': wb.add_format({'bold': True, 'font_size': 14, 'align': 'center', 'valign': 'vcenter'}),
            'label': wb.add_format({'bold': True}),
            'section': wb.add_format({'bold': True, 'bg_color': '#1F6B75', 'font_color': 'white',
                                      'border': 1, 'font_size': 11}),
            'header': wb.add_format({'bold': True, 'bg_color': '#2E8B8B', 'font_color': 'white',
                                     'border': 1, 'align': 'center', 'text_wrap': True}),
            'text': wb.add_format({'border': 1}),
            'money': wb.add_format({'num_format': '#,##0.00', 'border': 1}),
            'date': wb.add_format({'num_format': 'dd/mm/yyyy', 'border': 1}),
            'total_lbl': wb.add_format({'bold': True, 'border': 1, 'bg_color': '#D6EAF8'}),
            'total': wb.add_format({'bold': True, 'num_format': '#,##0.00', 'border': 1,
                                    'bg_color': '#D6EAF8'}),
        }

    def _write_excel(self, wb):
        ventas, ingresos, cheques, bancos = self._datos()
        ws = wb.add_worksheet('Reporte Diario')
        fmt = self._formatos(wb)
        ws.set_column(0, 0, 32)
        ws.set_column(1, 5, 18)
        ws.merge_range('A1:F1', 'REPORTE DIARIO DE INGRESOS', fmt['title'])
        ws.write('A2', 'Fecha:', fmt['label'])
        ws.write('B2', self.date.strftime('%d/%m/%Y'))
        ws.write('A3', 'Empresa:', fmt['label'])
        ws.write('B3', self.company_id.name)
        row = 4

        # 1. Ventas
        ws.merge_range(row, 0, row, 4, 'Ventas', fmt['section'])
        row += 1
        for col, h in enumerate(['Sucursal', 'Ventas Sin IVA', 'Efectivo', 'Tarjetas', 'Mercado Pago']):
            ws.write(row, col, h, fmt['header'])
        row += 1
        efectivo, tarjetas, mp = ingresos['cash'], ingresos['card'], ingresos['mp']
        totales = defaultdict(float)
        for ou in sorted(set(ventas) | set(efectivo) | set(tarjetas) | set(mp)):
            ws.write(row, 0, ou, fmt['text'])
            for col, val in enumerate([ventas.get(ou, 0.0), efectivo.get(ou, 0.0),
                                       tarjetas.get(ou, 0.0), mp.get(ou, 0.0)], start=1):
                ws.write_number(row, col, val, fmt['money'])
                totales[col] += val
            row += 1
        ws.write(row, 0, 'TOTAL', fmt['total_lbl'])
        for col in range(1, 5):
            ws.write_number(row, col, totales[col], fmt['total'])
        row += 2

        # 2. Cheques
        ws.merge_range(row, 0, row, 5, 'Cheques', fmt['section'])
        row += 1
        for col, h in enumerate(['Cliente', 'Sucursal', 'N° Valor', 'Fecha de Ingreso', 'VT', 'Ingresos']):
            ws.write(row, col, h, fmt['header'])
        row += 1
        tot_ch = 0.0
        for ch in cheques:
            ws.write(row, 0, ch['cliente'], fmt['text'])
            ws.write(row, 1, ch['sucursal'], fmt['text'])
            ws.write(row, 2, ch['nro_valor'], fmt['text'])
            for col, key in ((3, 'fecha_ingreso'), (4, 'vencimiento')):
                if ch[key]:
                    ws.write_datetime(row, col, datetime.combine(ch[key], time.min), fmt['date'])
                else:
                    ws.write(row, col, '', fmt['text'])
            ws.write_number(row, 5, ch['importe'] or 0.0, fmt['money'])
            tot_ch += ch['importe'] or 0.0
            row += 1
        ws.write(row, 4, 'TOTAL', fmt['total_lbl'])
        ws.write_number(row, 5, tot_ch, fmt['total'])
        row += 2

        # 3. Transferencias
        ws.merge_range(row, 0, row, 1, 'Transferencias', fmt['section'])
        row += 1
        ws.write(row, 0, 'Banco', fmt['header'])
        ws.write(row, 1, 'Total', fmt['header'])
        row += 1
        tot_tr = 0.0
        for banco, total in bancos:
            ws.write(row, 0, banco, fmt['text'])
            ws.write_number(row, 1, total, fmt['money'])
            tot_tr += total
            row += 1
        ws.write(row, 0, 'TOTAL', fmt['total_lbl'])
        ws.write_number(row, 1, tot_tr, fmt['total'])
