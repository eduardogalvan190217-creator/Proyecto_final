
from django.contrib import admin
from .models import Profesor, Estudiante, Asistencia


# Administración de profesores
@admin.register(Profesor)
class ProfesorAdmin(admin.ModelAdmin):

    list_display = (
        'id',
        'nombres',
        'apellidos',
        'correo',
        'telefono',
        'usuario'
    )

    search_fields = (
        'nombres',
        'apellidos',
        'correo'
    )


# Administración de estudiantes
@admin.register(Estudiante)
class EstudianteAdmin(admin.ModelAdmin):

    list_display = (
        'id',
        'nombres',
        'apellidos',
        'correo',
        'codigo',
        'usuario'
    )

    search_fields = (
        'nombres',
        'apellidos',
        'correo',
        'codigo'
    )


# Administración de asistencias
@admin.register(Asistencia)
class AsistenciaAdmin(admin.ModelAdmin):

    list_display = (
        'id',
        'estudiante',
        'profesor',
        'fecha',
        'estado'
    )

    list_filter = (
        'estado',
        'fecha'
    )

    search_fields = (
        'estudiante__nombres',
        'profesor__nombres'
    )