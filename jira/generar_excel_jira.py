import pandas as pd

# Datos para el Excel

# Epics
epics = [
    {"ID": "E1", "Epic": "Gestión de Horarios", "Descripción": "Administrar horarios de estudiantes y asignación de salones."},
    {"ID": "E2", "Epic": "Gestión de Materias", "Descripción": "Registrar materias con información básica y asignarlas a estudiantes."},
    {"ID": "E3", "Epic": "Registro de Notas", "Descripción": "Registrar y consultar notas de actividades y promedios."},
    {"ID": "E4", "Epic": "Base de Datos", "Descripción": "Configurar y gestionar la base de datos del sistema."},
    {"ID": "E5", "Epic": "Interfaz de Usuario", "Descripción": "Diseñar la interfaz para estudiantes, profesores y administradores."},
    {"ID": "E6", "Epic": "Seguridad y Roles", "Descripción": "Controlar el acceso mediante autenticación y roles."}
]

# Historias de usuario
user_stories = [
    {"ID": "US1", "Epic": "E1", "Historia": "Como estudiante quiero ver mi horario para organizar mi tiempo.",
     "Criterios de Aceptación": "Debe mostrar día, hora, salón y materia del estudiante autenticado."},
    {"ID": "US2", "Epic": "E1", "Historia": "Como administrador quiero asignar salones a materias para evitar conflictos de horarios.",
     "Criterios de Aceptación": "Validar que un salón no esté asignado a dos materias en el mismo horario."},
    {"ID": "US3", "Epic": "E2", "Historia": "Como administrador quiero registrar nuevas materias para que estén disponibles en el sistema.",
     "Criterios de Aceptación": "Debe permitir crear, editar y eliminar materias."},
    {"ID": "US4", "Epic": "E3", "Historia": "Como profesor quiero registrar las notas de cada estudiante.",
     "Criterios de Aceptación": "Validar que las notas estén entre 0 y 5."},
    {"ID": "US5", "Epic": "E3", "Historia": "Como estudiante quiero consultar mis notas finales para conocer mi rendimiento.",
     "Criterios de Aceptación": "Mostrar promedio final y notas por actividad."},
    {"ID": "US6", "Epic": "E4", "Historia": "Como desarrollador quiero configurar la base de datos para guardar la información.",
     "Criterios de Aceptación": "Debe contener tablas para estudiantes, materias, horarios y notas."},
    {"ID": "US7", "Epic": "E5", "Historia": "Como usuario quiero una interfaz amigable para navegar fácilmente.",
     "Criterios de Aceptación": "La interfaz debe ser intuitiva y responsiva."},
    {"ID": "US8", "Epic": "E6", "Historia": "Como administrador quiero gestionar roles para controlar accesos.",
     "Criterios de Aceptación": "Roles definidos: estudiante, profesor, administrador."}
]

# Atributos de calidad
atributos_calidad = [
    {"Atributo": "Usabilidad", "Descripción": "Interfaz intuitiva y fácil de usar.", "Cómo se mide": "Pruebas con usuarios."},
    {"Atributo": "Seguridad", "Descripción": "Protección de datos mediante roles y autenticación.", "Cómo se mide": "Validación de permisos y cifrado."},
    {"Atributo": "Disponibilidad", "Descripción": "Sistema disponible el 95% del tiempo.", "Cómo se mide": "Monitoreo de uptime."},
    {"Atributo": "Rendimiento", "Descripción": "Consultas deben ejecutarse en menos de 2 segundos.", "Cómo se mide": "Pruebas de carga."},
    {"Atributo": "Escalabilidad", "Descripción": "Soportar crecimiento de usuarios y datos.", "Cómo se mide": "Simulación con datos masivos."},
    {"Atributo": "Mantenibilidad", "Descripción": "Código modular y documentado.", "Cómo se mide": "Revisión de arquitectura y comentarios."}
]

# Crear DataFrames
df_epics = pd.DataFrame(epics)
df_stories = pd.DataFrame(user_stories)
df_atributos = pd.DataFrame(atributos_calidad)

# Guardar en un archivo Excel con varias hojas
output_path = "Proyecto_Jira_Plantilla.xlsx"
with pd.ExcelWriter(output_path) as writer:
    df_epics.to_excel(writer, sheet_name="Epics", index=False)
    df_stories.to_excel(writer, sheet_name="User Stories", index=False)
    df_atributos.to_excel(writer, sheet_name="Atributos Calidad", index=False)

print(f"Archivo Excel generado: {output_path}")
