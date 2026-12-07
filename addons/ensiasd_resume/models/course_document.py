import base64
import io
import logging
import re
import time

import requests
from pypdf import PdfReader

from odoo import fields, models

_logger = logging.getLogger(__name__)

OLLAMA_URL = "http://localhost:11434/api/generate"
OLLAMA_MODEL = "qwen2.5:1.5b"
CHUNK_SIZE = 4000  # caractères par morceau de cours

CONSIGNE_FORMAT = (
    "\n\nIMPORTANT : réponds en texte brut, sans aucune mise en forme "
    "Markdown (pas de #, pas de **, pas de `). Pour les titres, écris "
    "simplement une ligne de texte ; pour les listes, commence chaque "
    "ligne par un tiret."
)


def nettoyer_markdown(texte):
    """Retire la mise en forme Markdown (#, **, `, puces) du texte généré."""
    lignes = []
    for ligne in texte.splitlines():
        s = ligne.rstrip()
        titre = re.match(r"^\s*#{1,6}\s*(.+)$", s)
        if titre:
            s = titre.group(1).strip().strip("*").strip().upper()
        else:
            s = re.sub(r"^(\s*)[-*+]\s+", r"\1- ", s)
        s = s.replace("**", "").replace("__", "")
        s = re.sub(r"`([^`]*)`", r"\1", s)
        s = re.sub(r"(?<![\w*])\*(?=\S)([^*\n]+?)(?<=\S)\*(?![\w*])", r"\1", s)
        lignes.append(s)
    texte = "\n".join(lignes)
    return re.sub(r"\n{3,}", "\n\n", texte).strip()


def professeur_par_defaut(env):
    employe = env['hr.employee'].sudo().search(
        [('user_id', '=', env.uid)], limit=1)
    return employe.id if employe else False


class CourseDocument(models.Model):
    _name = 'ensiasd.course.document'
    _description = 'Support de cours'
    _order = 'create_date desc'

    name = fields.Char('Titre du cours', required=True)
    module_id = fields.Many2one('slide.channel', string='Module')
    professor_id = fields.Many2one(
        'hr.employee', string='Professeur',
        domain=[('job_title', '=', 'Professeur')],
        default=lambda self: professeur_par_defaut(self.env))
    file = fields.Binary('Support (PDF)', attachment=True)
    filename = fields.Char('Nom du fichier')
    summary = fields.Text('Résumé IA', readonly=True)
    summary_date = fields.Datetime('Généré le', readonly=True)
    ai_model = fields.Char('Modèle utilisé', readonly=True)
    duration = fields.Float('Durée de génération (s)', readonly=True)
    source_words = fields.Integer('Mots du cours', readonly=True)
    summary_words = fields.Integer('Mots du résumé', readonly=True)
    error_message = fields.Text('Message d\'erreur', readonly=True)
    state = fields.Selection(
        [('draft', 'Déposé'), ('done', 'Résumé généré'), ('error', 'Erreur')],
        string='État', default='draft', readonly=True)

    # ---------- Extraction du texte ----------
    def _extract_text(self):
        self.ensure_one()
        data = self._get_pdf_bytes()
        reader = PdfReader(io.BytesIO(data))
        pages = [(page.extract_text() or '') for page in reader.pages]
        return "\n".join(pages)

    # ---------- Lecture du fichier PDF (compatible Odoo 20) ----------
    @staticmethod
    def _to_bytes(value):
        """Convertit la valeur d'un champ binaire (bytes, str ou objet
        fichier d'Odoo 20) en octets."""
        if not value:
            return b''
        if isinstance(value, (bytes, bytearray)):
            data = bytes(value)
        elif isinstance(value, str):
            data = value.encode()
        else:
            try:
                data = bytes(value)
            except Exception:
                if hasattr(value, 'read'):
                    data = value.read()
                elif hasattr(value, 'getvalue'):
                    data = value.getvalue()
                else:
                    raise
        if data and not data.startswith(b'%PDF'):
            try:
                decoded = base64.b64decode(data)
                if decoded.startswith(b'%PDF'):
                    data = decoded
            except Exception:
                pass
        return data

    def _get_pdf_bytes(self):
        self.ensure_one()
        data = self._to_bytes(self.file)
        if not data:
            attachment = self.env['ir.attachment'].sudo().search([
                ('res_model', '=', self._name),
                ('res_id', '=', self.id),
                ('res_field', '=', 'file'),
            ], limit=1)
            if attachment:
                data = self._to_bytes(attachment.raw)
        if not data.startswith(b'%PDF'):
            raise ValueError(
                "Le fichier déposé n'est pas un PDF lisible "
                "(taille lue : %d octets)." % len(data))
        return data
    # ---------- Appel au modèle ----------
    def _call_llm(self, prompt):
        response = requests.post(
            OLLAMA_URL,
            json={"model": OLLAMA_MODEL, "prompt": prompt + CONSIGNE_FORMAT, "stream": False},
            timeout=600,
        )
        response.raise_for_status()
        return response.json()["response"].strip()

    # ---------- Bouton "Générer le résumé" ----------
    def action_generate_summary(self):
        self.ensure_one()
        start = time.time()
        try:
            if not self.file:
                raise ValueError("Aucun fichier PDF n'a été déposé.")
            text = self._extract_text()
            if not text.strip():
                raise ValueError(
                    "Aucun texte extractible (PDF scanné ou composé d'images ?).")

            chunks = [text[i:i + CHUNK_SIZE]
                      for i in range(0, len(text), CHUNK_SIZE)]

            if len(chunks) == 1:
                final = self._call_llm(
                    "Tu es un assistant pédagogique. Résume en français ce "
                    "cours de façon structurée : idées principales, "
                    "définitions importantes, points à retenir. "
                    "N'invente rien qui ne soit pas dans le texte.\n\n"
                    "COURS :\n" + chunks[0])
            else:
                partials = []
                for chunk in chunks:
                    partials.append(self._call_llm(
                        "Résume en français, de façon concise et fidèle, "
                        "ce passage d'un cours. N'invente rien.\n\n"
                        "PASSAGE :\n" + chunk))
                final = self._call_llm(
                    "Tu es un assistant pédagogique. Voici les résumés "
                    "successifs des parties d'un même cours. Fusionne-les "
                    "en un seul résumé structuré en français : idées "
                    "principales, définitions, points à retenir. "
                    "N'invente rien.\n\nRÉSUMÉS :\n" + "\n\n".join(partials))

            self.write({
                'summary': nettoyer_markdown(final),
                'state': 'done',
                'summary_date': fields.Datetime.now(),
                'ai_model': OLLAMA_MODEL,
                'duration': round(time.time() - start, 1),
                'source_words': len(text.split()),
                'summary_words': len(final.split()),
                'error_message': False,
            })
            return {
                'type': 'ir.actions.client',
                'tag': 'display_notification',
                'params': {'title': 'Résumé généré',
                           'message': 'Le résumé est enregistré.',
                           'type': 'success', 'sticky': False},
            }
        except requests.exceptions.ConnectionError:
            message = ("Impossible de joindre Ollama. Vérifie qu'il est "
                       "lancé (http://localhost:11434).")
        except Exception as e:  # noqa
            _logger.exception("Échec du résumé")
            message = str(e)

        self.write({'state': 'error', 'error_message': message})
        return {
            'type': 'ir.actions.client',
            'tag': 'display_notification',
            'params': {'title': 'Échec du résumé', 'message': message,
                       'type': 'danger', 'sticky': True},
        }