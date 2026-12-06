{
    'name': 'ENSIASD - Résumé de cours par IA',
    'version': '20.0.1.1.0',
    'category': 'Education',
    'summary': "Supports de cours, résumés par IA, filières, modules et notes",
    'depends': ['base'],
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