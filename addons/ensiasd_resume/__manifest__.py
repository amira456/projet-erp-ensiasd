{
    'name': 'ENSIASD - Résumé de cours par IA',
    'version': '20.0.1.2.0',
    'category': 'Education',
    'summary': "Supports de cours, résumés par IA et notes",
    'depends': ['base', 'hr', 'website_slides'],
    'data': [
        'security/security.xml',
        'security/ir.access.csv',
        'views/course_document_views.xml',
        'views/academic_views.xml',
    ],
    'application': True,
    'installable': True,
    'license': 'LGPL-3',
}