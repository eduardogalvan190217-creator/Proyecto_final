from django.db import models
from django.conf import settings


# Modelo de profesores
class Profesor(models.Model):

    usuario = models.OneToOneField(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='perfil_profesor'
    )

    nombres = models.CharField(max_length=100)
    apellidos = models.CharField(max_length=100)
    correo = models.EmailField(unique=True)
    telefono = models.CharField(max_length=15)

    def __str__(self):
        return f"{self.nombres} {self.apellidos}"


# Modelo de estudiantes
class Estudiante(models.Model):

    usuario = models.OneToOneField(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='perfil_estudiante'
    )

    nombres = models.CharField(max_length=100)
    apellidos = models.CharField(max_length=100)
    correo = models.EmailField(unique=True)
    codigo = models.CharField(max_length=20, unique=True)

    def __str__(self):
        return f"{self.nombres} {self.apellidos}"


# Modelo de asistencias
class Asistencia(models.Model):

    ESTADOS = [
        ('PRESENTE', 'Presente'),
        ('AUSENTE', 'Ausente'),
    ]

    estudiante = models.ForeignKey(
        Estudiante,
        on_delete=models.CASCADE
    )

    profesor = models.ForeignKey(
        Profesor,
        on_delete=models.CASCADE
    )

    fecha = models.DateField()

    estado = models.CharField(
        max_length=10,
        choices=ESTADOS
    )

    def __str__(self):
        return f"{self.estudiante} - {self.fecha} - {self.estado}"