from odoo import api, fields, models
from odoo.exceptions import ValidationError

POIDS_CONTROLE = 0.4
POIDS_EXAMEN = 0.6
SEUIL_VALIDATION = 10.0


class Filiere(models.Model):
    _name = 'ensiasd.filiere'
    _description = 'Filière'
    _order = 'name'

    name = fields.Char('Filière', required=True)
    code = fields.Char('Code', required=True)


class Module(models.Model):
    _name = 'ensiasd.module'
    _description = 'Module'
    _order = 'filiere_id, semester, name'

    name = fields.Char('Intitulé', required=True)
    code = fields.Char('Code')
    filiere_id = fields.Many2one('ensiasd.filiere', string='Filière',
                                 required=True)
    semester = fields.Selection(
        [('S1', 'S1'), ('S2', 'S2'), ('S3', 'S3'),
         ('S4', 'S4'), ('S5', 'S5'), ('S6', 'S6')], string='Semestre')

    @api.depends('name', 'filiere_id.code')
    def _compute_display_name(self):
        for rec in self:
            if rec.filiere_id and rec.filiere_id.code:
                rec.display_name = "%s — %s" % (rec.name, rec.filiere_id.code)
            else:
                rec.display_name = rec.name or ''


class Note(models.Model):
    _name = 'ensiasd.note'
    _description = 'Note'
    _order = 'module_id, student_id'

    student_id = fields.Many2one(
        'res.partner', string='Étudiant', required=True,
        domain=[('category_id.name', '=', 'Étudiant')])
    module_id = fields.Many2one('ensiasd.module', string='Module',
                                required=True)
    note_controle = fields.Float("Note de contrôle", digits=(4, 2))
    note_examen = fields.Float("Note d'examen", digits=(4, 2))
    note_finale = fields.Float("Note finale", digits=(4, 2),
                               compute='_compute_final', store=True)
    resultat = fields.Selection(
        [('valide', 'Validé'), ('non_valide', 'Non validé')],
        string='Résultat', compute='_compute_final', store=True)

    @api.depends('note_controle', 'note_examen')
    def _compute_final(self):
        for rec in self:
            final = round(POIDS_CONTROLE * rec.note_controle
                          + POIDS_EXAMEN * rec.note_examen, 2)
            rec.note_finale = final
            rec.resultat = 'valide' if final >= SEUIL_VALIDATION \
                else 'non_valide'

    @api.constrains('note_controle', 'note_examen')
    def _check_range(self):
        for rec in self:
            for value in (rec.note_controle, rec.note_examen):
                if value < 0 or value > 20:
                    raise ValidationError(
                        "Une note doit être comprise entre 0 et 20.")

    @api.constrains('student_id', 'module_id')
    def _check_unique(self):
        for rec in self:
            doublon = self.search_count([
                ('student_id', '=', rec.student_id.id),
                ('module_id', '=', rec.module_id.id),
                ('id', '!=', rec.id)])
            if doublon:
                raise ValidationError(
                    "Cet étudiant a déjà une note pour ce module.")