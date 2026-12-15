
from django.urls import path
from . import views

urlpatterns = [
    path('', views.inicio, name='inicio'),

    # Paneles principales
    path('profesor/', views.vista_profesor, name='vista_profesor'),
    path('estudiante/', views.vista_estudiante, name='vista_estudiante'),

    # Sesión
    path('cerrar-sesion/', views.cerrar_sesion, name='cerrar_sesion'),

    # Asistencia
    path(
        'registrar-asistencia/',
        views.registrar_asistencia,
        name='registrar_asistencia'
    ),

    # Consultas de estudiantes
    path(
        'estudiantes/',
        views.listar_estudiantes,
        name='listar_estudiantes'
    ),

    # Historial individual
    path(
        'estudiantes/<int:estudiante_id>/asistencia/',
        views.ver_asistencia_estudiante,
        name='ver_asistencia_estudiante'
    ),

    # Reportes
    path(
        'reportes-asistencia/',
        views.reportes_asistencia,
        name='reportes_asistencia'
    ),

    # Exportar Excel
    path(
        'exportar-asistencia-excel/',
        views.exportar_asistencia_excel,
        name='exportar_asistencia_excel'
    ),

    # Exportar PDF
    path(
        'exportar-asistencia-pdf/',
        views.exportar_asistencia_pdf,
        name='exportar_asistencia_pdf'
    ),
]