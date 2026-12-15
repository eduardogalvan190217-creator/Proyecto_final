
import calendar
from datetime import date, timedelta
from io import BytesIO
from xml.sax.saxutils import escape

from django.db.models import Q, Count
from django.shortcuts import render, redirect
from django.contrib.auth import authenticate, login, logout
from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.utils import timezone
from django.http import HttpResponse

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle
)

from .models import Profesor, Estudiante, Asistencia


def inicio(request):
    if request.method == 'POST':
        username = request.POST.get('usuario')
        password = request.POST.get('contrasena')

        usuario = authenticate(
            request,
            username=username,
            password=password
        )

        if usuario is not None:
            if usuario.groups.filter(name='Profesores').exists():
                login(request, usuario)
                return redirect('vista_profesor')

            elif usuario.groups.filter(name='Estudiantes').exists():
                login(request, usuario)
                return redirect('vista_estudiante')

            else:
                messages.error(request, 'El usuario no tiene un rol asignado.')
        else:
            messages.error(request, 'Usuario o contraseña incorrectos.')

    return render(request, 'login.html')


@login_required
def cerrar_sesion(request):
    logout(request)
    return redirect('inicio')


# PANEL DEL PROFESOR CON ESTADÍSTICAS
@login_required
def vista_profesor(request):
    if not request.user.groups.filter(name='Profesores').exists():
        return redirect('inicio')

    try:
        profesor = Profesor.objects.get(usuario=request.user)
    except Profesor.DoesNotExist:
        messages.error(
            request,
            'No se encontró un perfil de profesor asociado a tu cuenta.'
        )
        return redirect('inicio')

    asistencias = Asistencia.objects.filter(
        profesor=profesor
    )

    total_registros = asistencias.count()

    total_presentes = asistencias.filter(
        estado='PRESENTE'
    ).count()

    total_ausentes = asistencias.filter(
        estado='AUSENTE'
    ).count()

    if total_registros > 0:
        porcentaje_asistencia = round(
            (total_presentes / total_registros) * 100,
            2
        )
    else:
        porcentaje_asistencia = 0

    total_estudiantes = Estudiante.objects.count()

    estudiantes_mas_ausencias = (
        asistencias
        .values(
            'estudiante__id',
            'estudiante__nombres',
            'estudiante__apellidos',
            'estudiante__codigo'
        )
        .annotate(
            total_ausencias=Count(
                'id',
                filter=Q(estado='AUSENTE')
            )
        )
        .filter(total_ausencias__gt=0)
        .order_by(
            '-total_ausencias',
            'estudiante__apellidos'
        )[:5]
    )

    contexto = {
        'profesor': profesor,
        'total_registros': total_registros,
        'total_presentes': total_presentes,
        'total_ausentes': total_ausentes,
        'porcentaje_asistencia': porcentaje_asistencia,
        'total_estudiantes': total_estudiantes,
        'estudiantes_mas_ausencias': estudiantes_mas_ausencias,
    }

    return render(
        request,
        'profesor.html',
        contexto
    )


# PANEL DEL ESTUDIANTE CON FILTROS Y CALENDARIO
@login_required
def vista_estudiante(request):
    if not request.user.groups.filter(name='Estudiantes').exists():
        return redirect('inicio')

    estudiante = Estudiante.objects.filter(
        usuario=request.user
    ).first()

    if estudiante is None:
        messages.error(
            request,
            'No se encontró un perfil de estudiante asociado a tu cuenta.'
        )

        contexto = {
            'estudiante': None,
            'asistencias': [],
            'total_asistencias': 0,
            'total_presentes': 0,
            'total_ausentes': 0,
            'porcentaje_asistencia': 0,
            'meses': [],
            'anios_disponibles': [],
            'mes_seleccionado': '',
            'anio_seleccionado': '',
            'semanas_calendario': [],
            'calendario_mes': '',
            'calendario_anio': '',
            'nombre_mes_calendario': '',
            'mes_anterior': '',
            'anio_anterior': '',
            'mes_siguiente': '',
            'anio_siguiente': '',
        }

        return render(request, 'estudiante.html', contexto)

    # TODAS LAS ASISTENCIAS DEL ESTUDIANTE
    todas_las_asistencias = Asistencia.objects.filter(
        estudiante=estudiante
    ).select_related('profesor').order_by('-fecha', '-id')

    # ESTADÍSTICAS GENERALES
    total_asistencias = todas_las_asistencias.count()

    total_presentes = todas_las_asistencias.filter(
        estado='PRESENTE'
    ).count()

    total_ausentes = todas_las_asistencias.filter(
        estado='AUSENTE'
    ).count()

    if total_asistencias > 0:
        porcentaje_asistencia = round(
            (total_presentes / total_asistencias) * 100,
            2
        )
    else:
        porcentaje_asistencia = 0

    # AÑOS DISPONIBLES
    anios_disponibles = todas_las_asistencias.dates(
        'fecha',
        'year',
        order='DESC'
    )

    # FILTROS DEL HISTORIAL
    mes_seleccionado = request.GET.get('mes', '')
    anio_seleccionado = request.GET.get('anio', '')

    asistencias = todas_las_asistencias

    if mes_seleccionado:
        try:
            mes_numero = int(mes_seleccionado)

            if 1 <= mes_numero <= 12:
                asistencias = asistencias.filter(
                    fecha__month=mes_numero
                )
            else:
                mes_seleccionado = ''

        except (ValueError, TypeError):
            mes_seleccionado = ''

    if anio_seleccionado:
        try:
            anio_numero = int(anio_seleccionado)

            anios_validos = [
                fecha.year for fecha in anios_disponibles
            ]

            if anio_numero in anios_validos:
                asistencias = asistencias.filter(
                    fecha__year=anio_numero
                )
            else:
                anio_seleccionado = ''

        except (ValueError, TypeError):
            anio_seleccionado = ''

    # NOMBRES DE LOS MESES
    meses = [
        (1, 'Enero'),
        (2, 'Febrero'),
        (3, 'Marzo'),
        (4, 'Abril'),
        (5, 'Mayo'),
        (6, 'Junio'),
        (7, 'Julio'),
        (8, 'Agosto'),
        (9, 'Septiembre'),
        (10, 'Octubre'),
        (11, 'Noviembre'),
        (12, 'Diciembre'),
    ]

    # CALENDARIO DE ASISTENCIA
    hoy = timezone.localdate()

    try:
        calendario_mes = int(request.GET.get('cal_mes', hoy.month))
        if not 1 <= calendario_mes <= 12:
            calendario_mes = hoy.month
    except (ValueError, TypeError):
        calendario_mes = hoy.month

    try:
        calendario_anio = int(request.GET.get('cal_anio', hoy.year))
        if not 1900 <= calendario_anio <= 2100:
            calendario_anio = hoy.year
    except (ValueError, TypeError):
        calendario_anio = hoy.year

    # CONSULTAR ASISTENCIAS DEL MES DEL CALENDARIO
    asistencias_mes = todas_las_asistencias.filter(
        fecha__year=calendario_anio,
        fecha__month=calendario_mes
    )

    # ORGANIZAR LOS ESTADOS POR DÍA
    estados_por_dia = {}

    for asistencia in asistencias_mes:
        dia = asistencia.fecha.day

        if dia not in estados_por_dia:
            estados_por_dia[dia] = set()

        estados_por_dia[dia].add(asistencia.estado)

    # CONSTRUIR LAS SEMANAS DEL CALENDARIO
    calendario = calendar.Calendar(firstweekday=0)

    semanas_numeros = calendario.monthdayscalendar(
        calendario_anio,
        calendario_mes
    )

    semanas_calendario = []

    for semana in semanas_numeros:
        semana_datos = []

        for dia in semana:
            if dia == 0:
                semana_datos.append(None)
                continue

            estados = estados_por_dia.get(dia, set())

            if 'PRESENTE' in estados and 'AUSENTE' in estados:
                estado = 'MIXTO'
            elif 'PRESENTE' in estados:
                estado = 'PRESENTE'
            elif 'AUSENTE' in estados:
                estado = 'AUSENTE'
            else:
                estado = 'SIN_REGISTRO'

            semana_datos.append({
                'dia': dia,
                'estado': estado,
            })

        semanas_calendario.append(semana_datos)

    nombre_mes_calendario = dict(meses)[calendario_mes]

    # NAVEGACIÓN ENTRE MESES
    fecha_calendario = date(
        calendario_anio,
        calendario_mes,
        1
    )

    fecha_anterior = fecha_calendario - timedelta(days=1)

    fecha_siguiente = (
        fecha_calendario.replace(day=28) +
        timedelta(days=4)
    ).replace(day=1)

    contexto = {
        'estudiante': estudiante,
        'asistencias': asistencias,
        'total_asistencias': total_asistencias,
        'total_presentes': total_presentes,
        'total_ausentes': total_ausentes,
        'porcentaje_asistencia': porcentaje_asistencia,

        # FILTROS DEL HISTORIAL
        'meses': meses,
        'anios_disponibles': anios_disponibles,
        'mes_seleccionado': mes_seleccionado,
        'anio_seleccionado': anio_seleccionado,

        # CALENDARIO
        'semanas_calendario': semanas_calendario,
        'calendario_mes': calendario_mes,
        'calendario_anio': calendario_anio,
        'nombre_mes_calendario': nombre_mes_calendario,

        # NAVEGACIÓN
        'mes_anterior': fecha_anterior.month,
        'anio_anterior': fecha_anterior.year,
        'mes_siguiente': fecha_siguiente.month,
        'anio_siguiente': fecha_siguiente.year,
    }

    return render(
        request,
        'estudiante.html',
        contexto
    )


@login_required
def registrar_asistencia(request):
    if not request.user.groups.filter(name='Profesores').exists():
        messages.error(
            request,
            'No tienes permiso para registrar asistencias.'
        )
        return redirect('inicio')

    try:
        profesor = Profesor.objects.get(usuario=request.user)

    except Profesor.DoesNotExist:
        messages.error(
            request,
            'No se encontró un perfil de profesor asociado a tu cuenta.'
        )
        return redirect('vista_profesor')

    estudiantes = Estudiante.objects.all().order_by(
        'apellidos',
        'nombres'
    )

    asistencias = Asistencia.objects.filter(
        profesor=profesor
    ).select_related('estudiante').order_by('-fecha', '-id')

    if request.method == 'POST':
        estudiante_id = request.POST.get('estudiante')
        fecha_ingresada = request.POST.get('fecha')
        estado = request.POST.get('estado')

        estudiante = Estudiante.objects.filter(
            id=estudiante_id
        ).first()

        if estudiante is None:
            messages.error(
                request,
                'Debes seleccionar un estudiante válido.'
            )

        else:
            try:
                fecha = date.fromisoformat(fecha_ingresada)

                if estado not in dict(Asistencia.ESTADOS):
                    raise ValueError

                Asistencia.objects.create(
                    estudiante=estudiante,
                    profesor=profesor,
                    fecha=fecha,
                    estado=estado
                )

                messages.success(
                    request,
                    'La asistencia se registró correctamente.'
                )

                return redirect('registrar_asistencia')

            except (ValueError, TypeError):
                messages.error(
                    request,
                    'Verifica la fecha y el estado seleccionado.'
                )

    contexto = {
        'estudiantes': estudiantes,
        'asistencias': asistencias,
        'fecha_actual': timezone.localdate(),
    }

    return render(
        request,
        'registrar_asistencia.html',
        contexto
    )


@login_required
def listar_estudiantes(request):
    if not request.user.groups.filter(name='Profesores').exists():
        messages.error(
            request,
            'No tienes permiso para consultar este módulo.'
        )
        return redirect('inicio')

    busqueda = request.GET.get('buscar', '').strip()

    estudiantes = Estudiante.objects.all()

    if busqueda:
        estudiantes = estudiantes.filter(
            Q(nombres__icontains=busqueda) |
            Q(apellidos__icontains=busqueda) |
            Q(codigo__icontains=busqueda)
        )

    estudiantes = estudiantes.order_by('apellidos', 'nombres')

    contexto = {
        'estudiantes': estudiantes,
        'busqueda': busqueda,
        'total_estudiantes': estudiantes.count(),
    }

    return render(request, 'estudiantes.html', contexto)


@login_required
def ver_asistencia_estudiante(request, estudiante_id):
    if not request.user.groups.filter(name='Profesores').exists():
        messages.error(
            request,
            'No tienes permiso para consultar este historial.'
        )
        return redirect('inicio')

    estudiante = Estudiante.objects.filter(
        id=estudiante_id
    ).first()

    if estudiante is None:
        messages.error(
            request,
            'El estudiante que buscas no existe.'
        )
        return redirect('listar_estudiantes')

    asistencias = Asistencia.objects.filter(
        estudiante=estudiante
    ).select_related('profesor').order_by('-fecha', '-id')

    total_asistencias = asistencias.count()
    total_presentes = asistencias.filter(estado='PRESENTE').count()
    total_ausentes = asistencias.filter(estado='AUSENTE').count()

    if total_asistencias > 0:
        porcentaje_asistencia = round(
            (total_presentes / total_asistencias) * 100,
            2
        )
    else:
        porcentaje_asistencia = 0

    contexto = {
        'estudiante': estudiante,
        'asistencias': asistencias,
        'total_asistencias': total_asistencias,
        'total_presentes': total_presentes,
        'total_ausentes': total_ausentes,
        'porcentaje_asistencia': porcentaje_asistencia,
    }

    return render(
        request,
        'detalle_asistencia.html',
        contexto
    )


@login_required
def reportes_asistencia(request):
    if not request.user.groups.filter(name='Profesores').exists():
        messages.error(
            request,
            'No tienes permiso para consultar los reportes.'
        )
        return redirect('inicio')

    try:
        profesor = Profesor.objects.get(usuario=request.user)
    except Profesor.DoesNotExist:
        messages.error(
            request,
            'No se encontró un perfil de profesor asociado a tu cuenta.'
        )
        return redirect('vista_profesor')

    asistencias = Asistencia.objects.filter(
        profesor=profesor
    ).select_related(
        'estudiante',
        'profesor'
    )

    fecha_inicio = request.GET.get('fecha_inicio', '')
    fecha_fin = request.GET.get('fecha_fin', '')
    estudiante_id = request.GET.get('estudiante', '')

    error_fecha = ''

    if fecha_inicio:
        try:
            fecha_desde = date.fromisoformat(fecha_inicio)
            asistencias = asistencias.filter(fecha__gte=fecha_desde)
        except ValueError:
            error_fecha = 'La fecha inicial no es válida.'

    if fecha_fin:
        try:
            fecha_hasta = date.fromisoformat(fecha_fin)
            asistencias = asistencias.filter(fecha__lte=fecha_hasta)
        except ValueError:
            error_fecha = 'La fecha final no es válida.'

    if fecha_inicio and fecha_fin:
        try:
            if date.fromisoformat(fecha_inicio) > date.fromisoformat(fecha_fin):
                error_fecha = 'La fecha inicial no puede ser posterior a la fecha final.'
        except ValueError:
            pass

    if estudiante_id:
        asistencias = asistencias.filter(
            estudiante_id=estudiante_id
        )

    asistencias = asistencias.order_by('-fecha', '-id')

    total_registros = asistencias.count()
    total_presentes = asistencias.filter(
        estado='PRESENTE'
    ).count()
    total_ausentes = asistencias.filter(
        estado='AUSENTE'
    ).count()

    estudiantes = Estudiante.objects.filter(
        asistencia__profesor=profesor
    ).distinct().order_by('apellidos', 'nombres')

    contexto = {
        'asistencias': asistencias,
        'estudiantes': estudiantes,
        'fecha_inicio': fecha_inicio,
        'fecha_fin': fecha_fin,
        'estudiante_seleccionado': estudiante_id,
        'total_registros': total_registros,
        'total_presentes': total_presentes,
        'total_ausentes': total_ausentes,
        'error_fecha': error_fecha,
    }

    return render(
        request,
        'reportes_asistencia.html',
        contexto
    )


# EXPORTAR REPORTES DE ASISTENCIA A EXCEL
@login_required
def exportar_asistencia_excel(request):
    if not request.user.groups.filter(name='Profesores').exists():
        messages.error(
            request,
            'No tienes permiso para descargar estos reportes.'
        )
        return redirect('inicio')

    try:
        profesor = Profesor.objects.get(usuario=request.user)
    except Profesor.DoesNotExist:
        messages.error(
            request,
            'No se encontró un perfil de profesor asociado a tu cuenta.'
        )
        return redirect('vista_profesor')

    asistencias = Asistencia.objects.filter(
        profesor=profesor
    ).select_related('estudiante', 'profesor')

    fecha_inicio = request.GET.get('fecha_inicio', '')
    fecha_fin = request.GET.get('fecha_fin', '')
    estudiante_id = request.GET.get('estudiante', '')

    try:
        if fecha_inicio:
            fecha_desde = date.fromisoformat(fecha_inicio)
            asistencias = asistencias.filter(fecha__gte=fecha_desde)

        if fecha_fin:
            fecha_hasta = date.fromisoformat(fecha_fin)
            asistencias = asistencias.filter(fecha__lte=fecha_hasta)

        if fecha_inicio and fecha_fin:
            if date.fromisoformat(fecha_inicio) > date.fromisoformat(fecha_fin):
                messages.error(
                    request,
                    'La fecha inicial no puede ser posterior a la fecha final.'
                )
                return redirect('reportes_asistencia')

    except ValueError:
        messages.error(
            request,
            'Las fechas seleccionadas no son válidas.'
        )
        return redirect('reportes_asistencia')

    if estudiante_id:
        if not estudiante_id.isdigit():
            messages.error(request, 'El estudiante seleccionado no es válido.')
            return redirect('reportes_asistencia')

        asistencias = asistencias.filter(
            estudiante_id=estudiante_id
        )

    asistencias = asistencias.order_by('-fecha', '-id')

    libro = Workbook()
    hoja = libro.active
    hoja.title = 'Reporte de asistencia'

    hoja.merge_cells('A1:F1')
    hoja['A1'] = 'REPORTE DE ASISTENCIA'
    hoja['A1'].font = Font(bold=True, size=16, color='FFFFFF')
    hoja['A1'].fill = PatternFill(
        start_color='1F4E78',
        end_color='1F4E78',
        fill_type='solid'
    )
    hoja['A1'].alignment = Alignment(horizontal='center')

    encabezados = [
        'Código',
        'Nombres',
        'Apellidos',
        'Fecha',
        'Estado',
        'Profesor'
    ]

    hoja.append(encabezados)

    for celda in hoja[2]:
        celda.font = Font(bold=True, color='FFFFFF')
        celda.fill = PatternFill(
            start_color='4472C4',
            end_color='4472C4',
            fill_type='solid'
        )
        celda.alignment = Alignment(horizontal='center')

    for asistencia in asistencias:
        hoja.append([
            asistencia.estudiante.codigo,
            asistencia.estudiante.nombres,
            asistencia.estudiante.apellidos,
            asistencia.fecha,
            asistencia.get_estado_display(),
            str(asistencia.profesor)
        ])

    for columna in hoja.columns:
        max_length = 0
        letra_columna = get_column_letter(columna[0].column)

        for celda in columna:
            if celda.value is not None:
                max_length = max(
                    max_length,
                    len(str(celda.value))
                )

        hoja.column_dimensions[letra_columna].width = max_length + 4

    for fila in range(3, hoja.max_row + 1):
        hoja.cell(row=fila, column=4).number_format = 'DD/MM/YYYY'

    hoja.freeze_panes = 'A3'
    hoja.auto_filter.ref = f'A2:F{hoja.max_row}'

    respuesta = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

    respuesta['Content-Disposition'] = (
        'attachment; filename="reporte_asistencia.xlsx"'
    )

    libro.save(respuesta)

    return respuesta


# EXPORTAR REPORTES DE ASISTENCIA A PDF
@login_required
def exportar_asistencia_pdf(request):
    if not request.user.groups.filter(name='Profesores').exists():
        messages.error(
            request,
            'No tienes permiso para descargar estos reportes.'
        )
        return redirect('inicio')

    try:
        profesor = Profesor.objects.get(usuario=request.user)
    except Profesor.DoesNotExist:
        messages.error(
            request,
            'No se encontró un perfil de profesor asociado a tu cuenta.'
        )
        return redirect('vista_profesor')

    asistencias = Asistencia.objects.filter(
        profesor=profesor
    ).select_related('estudiante', 'profesor')

    fecha_inicio = request.GET.get('fecha_inicio', '')
    fecha_fin = request.GET.get('fecha_fin', '')
    estudiante_id = request.GET.get('estudiante', '')

    try:
        if fecha_inicio:
            fecha_desde = date.fromisoformat(fecha_inicio)
            asistencias = asistencias.filter(fecha__gte=fecha_desde)

        if fecha_fin:
            fecha_hasta = date.fromisoformat(fecha_fin)
            asistencias = asistencias.filter(fecha__lte=fecha_hasta)

        if fecha_inicio and fecha_fin:
            if date.fromisoformat(fecha_inicio) > date.fromisoformat(fecha_fin):
                messages.error(
                    request,
                    'La fecha inicial no puede ser posterior a la fecha final.'
                )
                return redirect('reportes_asistencia')

    except ValueError:
        messages.error(
            request,
            'Las fechas seleccionadas no son válidas.'
        )
        return redirect('reportes_asistencia')

    estudiante_nombre = 'Todos los estudiantes'

    if estudiante_id:
        if not estudiante_id.isdigit():
            messages.error(
                request,
                'El estudiante seleccionado no es válido.'
            )
            return redirect('reportes_asistencia')

        estudiante = Estudiante.objects.filter(
            id=estudiante_id
        ).first()

        if estudiante is None:
            messages.error(
                request,
                'El estudiante seleccionado no existe.'
            )
            return redirect('reportes_asistencia')

        asistencias = asistencias.filter(estudiante=estudiante)

        estudiante_nombre = (
            f'{estudiante.nombres} {estudiante.apellidos}'
        )

    asistencias = asistencias.order_by('-fecha', '-id')

    total_registros = asistencias.count()
    total_presentes = asistencias.filter(estado='PRESENTE').count()
    total_ausentes = asistencias.filter(estado='AUSENTE').count()

    if total_registros:
        porcentaje = round(
            (total_presentes / total_registros) * 100,
            2
        )
    else:
        porcentaje = 0

    buffer = BytesIO()

    documento = SimpleDocTemplate(
        buffer,
        pagesize=landscape(letter),
        rightMargin=1.5 * cm,
        leftMargin=1.5 * cm,
        topMargin=1.5 * cm,
        bottomMargin=1.5 * cm
    )

    estilos = getSampleStyleSheet()

    titulo = ParagraphStyle(
        'TituloPersonalizado',
        parent=estilos['Title'],
        alignment=TA_CENTER,
        textColor=colors.HexColor('#172554'),
        fontSize=19,
        spaceAfter=15
    )

    subtitulo = ParagraphStyle(
        'SubtituloPersonalizado',
        parent=estilos['Normal'],
        alignment=TA_CENTER,
        fontSize=10,
        spaceAfter=15
    )

    contenido = []

    contenido.append(
        Paragraph('PLATAFORMA ACADÉMICA', titulo)
    )

    contenido.append(
        Paragraph('REPORTE DE ASISTENCIA', subtitulo)
    )

    contenido.append(Spacer(1, 10))

    contenido.append(
        Paragraph(
            f'<b>Profesor:</b> {escape(str(profesor))}',
            estilos['Normal']
        )
    )

    contenido.append(
        Paragraph(
            f'<b>Estudiante:</b> {escape(estudiante_nombre)}',
            estilos['Normal']
        )
    )

    contenido.append(
        Paragraph(
            f'<b>Fecha inicial:</b> {escape(fecha_inicio or "Sin filtro")}',
            estilos['Normal']
        )
    )

    contenido.append(
        Paragraph(
            f'<b>Fecha final:</b> {escape(fecha_fin or "Sin filtro")}',
            estilos['Normal']
        )
    )

    contenido.append(
        Paragraph(
            f'<b>Fecha de generación:</b> {timezone.localdate().strftime("%d/%m/%Y")}',
            estilos['Normal']
        )
    )

    contenido.append(Spacer(1, 18))

    resumen_datos = [
        ['Total de registros', 'Presentes', 'Ausentes', 'Porcentaje de asistencia'],
        [
            str(total_registros),
            str(total_presentes),
            str(total_ausentes),
            f'{porcentaje}%'
        ]
    ]

    tabla_resumen = Table(
        resumen_datos,
        colWidths=[5 * cm, 4 * cm, 4 * cm, 6 * cm]
    )

    tabla_resumen.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#172554')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#eff6ff')),
        ('TEXTCOLOR', (0, 1), (-1, 1), colors.HexColor('#1e293b')),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTNAME', (0, 1), (-1, 1), 'Helvetica-Bold'),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#cbd5e1')),
        ('TOPPADDING', (0, 0), (-1, -1), 9),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 9),
    ]))

    contenido.append(tabla_resumen)
    contenido.append(Spacer(1, 22))

    contenido.append(
        Paragraph('DETALLE DE ASISTENCIAS', estilos['Heading2'])
    )

    contenido.append(Spacer(1, 10))

    datos = [
        ['Código', 'Nombres', 'Apellidos', 'Fecha', 'Estado']
    ]

    for asistencia in asistencias:
        datos.append([
            str(asistencia.estudiante.codigo),
            str(asistencia.estudiante.nombres),
            str(asistencia.estudiante.apellidos),
            asistencia.fecha.strftime('%d/%m/%Y'),
            asistencia.get_estado_display()
        ])

    if len(datos) == 1:
        datos.append([
            '-', 'No hay registros', '-', '-', '-'
        ])

    tabla = Table(
        datos,
        colWidths=[3 * cm, 5 * cm, 5 * cm, 4 * cm, 4 * cm],
        repeatRows=1
    )

    tabla.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1e40af')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#cbd5e1')),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [
            colors.white,
            colors.HexColor('#eff6ff')
        ]),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
    ]))

    contenido.append(tabla)

    documento.build(contenido)

    pdf = buffer.getvalue()
    buffer.close()

    respuesta = HttpResponse(
        pdf,
        content_type='application/pdf'
    )

    respuesta['Content-Disposition'] = (
        'attachment; filename="reporte_asistencia.pdf"'
    )

    return respuesta