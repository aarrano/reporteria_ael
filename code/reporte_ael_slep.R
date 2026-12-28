#Autor: Alonso Arraño Portuguez
#Fecha: 06-10-2025
#Objetivo: Generar reportería automatizada respecto al proceso de anótate en la lista.
#A modo de complementar el traspaso de información de la DEP hacia los SLEP.
#Solicitante: N/A
#Motivo: Este proyecto surge del interés personal de apoyar la gestión de los SLEP
# a través de la provisión de información.
#Sobretodo pensado que el visor de powerbi tuvo su auge de uso durante los primeros
# 4 meses del año. Así, logramos instalar un proceso clave en la UATP.

#Contexto: Originalmente había un seguimiento semanal que se hacia con una minuta y datos manuales.
#Por falta de prioridad el proceso nunca se llevó a cabo, hasta ahora, que hay más tiempo disponible.
rm(list = ls())

# Proyecto ----
message("Inicio proceso creación de reportes AEL para SLEP")

pacman::p_load(
  tidyverse,
  data.table,
  openxlsx,
  janitor,
  extrafont,
  knitr,
  quarto
)

# Año del proceso AEL. Define maestro, carpeta de salida y textos del reporte.
# Debe ser igual al ano_proceso de los códigos del traspaso
ano_proceso <- 2027L

# La sobrematrícula se muestra en cortes desde esta fecha, y solo si en al menos esta
# proporción de niveles las vacantes ya son cupos menos matrícula. Antes de eso, las
# vacantes negativas no reflejan matrícula sobre la capacidad
fecha_inicio_sobrematricula <- as.Date(paste0(ano_proceso, "-03-01"))
CUADRE_MINIMO <- 0.95

# Config comparación KPI: se compara la última medición contra la anterior (P5)
N_MEDICIONES_COMPARA <- 2L

loadfonts(device = "win", quiet = TRUE)
## Creacion carpetas
fecha_hoy <- format(Sys.Date(), "%y%m%d")  # "260316"
carpeta <- paste0("./Minuta x SLEP/", ano_proceso, "/", fecha_hoy, "/")
if (!dir.exists(carpeta)) dir.create(carpeta, recursive = TRUE)

## Pathways ---

#Acceso al maestro del AEL
link_maestro <- paste0("D:/Alonso.Arrano/OneDrive - Dirección de Educación Pública/2024/SAE - Anotate en la lista - traspaso/output/maestro/df_maestro_ael_", ano_proceso, ".csv")

#Acceso al ultimo AEL
link_1 <- "D:/Alonso.Arrano/OneDrive - Dirección de Educación Pública/2024/SAE - Anotate en la lista - traspaso/output/"
files <- list.files(link_1, full.names = TRUE, pattern = ".csv")

ael_t <- fread(files[length(files) - 1])

message(paste(
  "\nLeyendo el archivo",
  files[length(files) - 1],
  "como archivo actual"
))

#Acceso al estado de cuentas
link_cuentas <- "D:/Alonso.Arrano/OneDrive - Dirección de Educación Pública/2024/SAE - Anotate en la lista - traspaso/data/cuentas/cuentas_activas.xlsx"

#Acceso al detalle por especialidad (3° y 4° medio TP) para la 2da hoja del Excel por SLEP
link_detalle <- "D:/Alonso.Arrano/OneDrive - Dirección de Educación Pública/2024/SAE - Anotate en la lista - traspaso/data/raw_detalle"
HOJA_DETALLE_NOMBRE <- "vacantes_detalle" # nombre de la hoja de origen en el xlsx
# Columnas esenciales a exportar en la 2da hoja (nombres originales del archivo) (P5)
COLS_DETALLE <- c(
  "Comuna", "RBD", "Nombre EE", "Nivel", "Código Enseñanza", "Jornada",
  "Especialidad", "Cupos Declarados", "Matrícula actual",
  "Vacantes referenciales", "Vacantes asignadas por AEL",
  "Vacantes para análisis", "Lista de espera anótate",
  "Fecha último cupo entregado"
)

#Cargamos tabla con definiciones para el glosario
tabla_glosario <- read.xlsx("./inputs_qmd/tabla_glosario.xlsx")


# Carga de información ----
cat("Cargamos datos históricos AEL y EE sin cuentas activas")

df_ael <- fread(link_maestro)
df_cuentas <- read.xlsx(link_cuentas) %>% clean_names()

df_cuentas <- df_cuentas %>%
  filter(d_inactivo == 0)

## Trabajando información ----

# El maestro y el visualizador deben ser del mismo corte. Si no, el reporte mezclaría procesos
cat("Chequeando que el maestro y el visualizador sean del mismo corte...")
corte_maestro <- max(df_ael$fecha_corte_info)
corte_visualizador <- max(ael_t$fecha_corte_info)

if (corte_maestro != corte_visualizador) {
  stop(
    "❌ El maestro ", ano_proceso, " llega al ", corte_maestro,
    " y el visualizador al ", corte_visualizador,
    ". Revisa ano_proceso o vuelve a correr el traspaso."
  )
} else {
  message("\n✅ Maestro y visualizador corresponden al corte ", corte_maestro)
}

# SLEP en régimen
nombre_sleps <- unique(df_ael$nombre_slep)
print(length(nombre_sleps))

## Definimos bases para filtrar ----
message(
  "Debemos generar distintas bases para poder acceder a los distintos indicadores que generan el reporte, ideal para que el loop no tome tanto tiempo"
)

### 1 - Indicadores Tier 1 ----
"Esta sección incluye los 5 indicadores mas utilizados: Total de EE, EE atrasados, % de cumplimiento, Vacantes sin asignar, EE sin cuentas activas"

fecha_ultima_actualización <- max(df_ael$fecha_corte_info)
print(paste("Los últimos datos corresponden al", fecha_ultima_actualización))


indicadores_1 <- df_ael %>%
  filter(fecha_corte_info == fecha_ultima_actualización) %>%
  summarize(
    `Total de EE` = n_distinct(rbd),
    `EE atrasados` = n_distinct(rbd[condicion_rbd == 1]),
    `Tasa de cumplimiento` = round(
      (`Total de EE` - `EE atrasados`) * 100 / `Total de EE`,
      1
    ),
    `Vacantes sin asignar` = sum(posibles_cupos, na.rm = TRUE),
    .by = nombre_slep
  ) %>%
  left_join(
    df_cuentas %>%
      summarize(`EE sin cuentas` = n(), .by = nombre_slep),
    by = "nombre_slep"
  ) %>%
  mutate(
    `Tasa EE sin cuenta` = round(`EE sin cuentas` * 100 / `Total de EE`, 1)
  ) %>%
  mutate(
    `Tasa EE sin cuenta` = if_else(
      is.na(`EE sin cuentas`),
      0,
      `Tasa EE sin cuenta`
    )
  )

# Reemplazamos con 0 los SLEP que no tienen cuentas atrasadas
indicadores_1[is.na(indicadores_1)] <- 0


### 1b - Indicadores del periodo anterior (variación de tarjetas KPI) ----
"Para mostrar la variación respecto a la medición anterior necesitamos los mismos
indicadores calculados en la penúltima fecha de corte. Solo se comparan los KPI
que tienen historial en el maestro: EE atrasados y Vacantes sin asignar (VSA)."

fechas_comp <- df_ael %>%
  distinct(fecha_corte_info) %>%
  arrange(desc(fecha_corte_info)) %>%
  slice_head(n = N_MEDICIONES_COMPARA) %>%
  pull(fecha_corte_info)

fecha_anterior <- if (length(fechas_comp) >= 2) fechas_comp[2] else NA

if (is.na(fecha_anterior)) {
  warning(
    "Solo hay una medición disponible en el maestro: las tarjetas KPI se mostrarán 'sin comparación'."
  )
} else {
  message(paste("Comparando", fecha_ultima_actualización, "vs", fecha_anterior))
}

# Mismas definiciones que indicadores_1, pero para la fecha anterior
indicadores_prev <- if (!is.na(fecha_anterior)) {
  df_ael %>%
    filter(fecha_corte_info == fecha_anterior) %>%
    summarize(
      ee_atrasados_prev = n_distinct(rbd[condicion_rbd == 1]),
      vas_prev = sum(posibles_cupos, na.rm = TRUE),
      .by = nombre_slep
    )
} else {
  tibble(
    nombre_slep = character(),
    ee_atrasados_prev = integer(),
    vas_prev = integer()
  )
}


### 1.1 - Indicadores de sobrematrícula por SLEP ----
"Sobrematrícula: nivel cuya matrícula actual supera la capacidad declarada (vacantes_para_analisis < 0)."

sobrematricula_slep <- df_ael %>%
  filter(fecha_corte_info == fecha_ultima_actualización) %>%
  summarize(
    n_estudiantes_sobre = sum(
      abs(vacantes_para_analisis[vacantes_para_analisis < 0]),
      na.rm = TRUE
    ),
    n_rbd_sobre = n_distinct(rbd[vacantes_para_analisis < 0]),
    n_niveles_sobre = sum(vacantes_para_analisis < 0, na.rm = TRUE),
    lista_espera_total = sum(lista_de_espera_anotate, na.rm = TRUE),
    .by = nombre_slep
  ) %>%
  mutate(
    ratio_sobre_lista_espera = if_else(
      lista_espera_total != 0,
      round(n_estudiantes_sobre / lista_espera_total, 2),
      0
    )
  )

# Proporción de niveles donde las vacantes son cupos menos matrícula. En 2026 fue
# menor a 50% hasta el 23 de marzo y 100% desde el 30 de marzo
cuadre_vacantes <- mean(
  ael_t$vacantes_referenciales == ael_t$cupos_declarados - ael_t$matricula_actual,
  na.rm = TRUE
)

# Define si la sección aparece en el reporte
mostrar_sobrematricula <- fecha_ultima_actualización >= fecha_inicio_sobrematricula &
  cuadre_vacantes >= CUADRE_MINIMO

message(
  "Sobrematrícula ", if (mostrar_sobrematricula) "visible" else "oculta",
  ": corte ", fecha_ultima_actualización, " (se muestra desde ",
  fecha_inicio_sobrematricula, ") y vacantes cuadradas en ",
  round(cuadre_vacantes * 100), "% de los niveles (mínimo ", CUADRE_MINIMO * 100, "%)"
)

"Nivel educativo más afectado por SLEP (mayor sobrematrícula absoluta)."
nivel_mas_afectado_slep <- df_ael %>%
  filter(fecha_corte_info == fecha_ultima_actualización) %>%
  filter(vacantes_para_analisis < 0) %>%
  summarize(
    n_sobre_nivel = sum(abs(vacantes_para_analisis), na.rm = TRUE),
    .by = c(nombre_slep, nivel)
  ) %>%
  slice_max(n_sobre_nivel, by = nombre_slep, n = 1, with_ties = FALSE) %>%
  rename(
    nivel_top = nivel,
    n_sobre_nivel_top = n_sobre_nivel
  )

"Detalle: una fila por RBD × nivel sobrematriculado."
listado_sobrematricula_slep <- df_ael %>%
  filter(fecha_corte_info == fecha_ultima_actualización) %>%
  filter(vacantes_para_analisis < 0) %>%
  transmute(
    nombre_slep,
    comuna,
    rbd,
    nombre_ee,
    nivel,
    matricula_actual,
    sobrematricula = abs(vacantes_para_analisis)
  )


### 2 - Listado de EE sin cuenta activa ----
"Generamos la base de cuentas inactivas por SLEP, además añadiremos la cantidad de lista de espera de cada RBD"

df_cuentas <- df_cuentas %>%
  left_join(
    df_ael %>%
      filter(fecha_corte_info == fecha_ultima_actualización) %>%
      summarize(
        `Lista de espera` = sum(lista_de_espera_anotate, na.rm = TRUE),
        `Vacantes disponibles` = sum(vacantes_para_analisis, na.rm = TRUE),
        .by = rbd
      ) %>%
      mutate(rbd = as.character(rbd)),
    by = "rbd"
  )

"Algunas variables quedan con NA porque no hay correos asociados al RBD en SIGE."
df_cuentas[is.na(df_cuentas)] <- ""

#### 2.1 Base de cuentas inactivas para el reporte ----

"Seleccionamos variables de interés de la base df_cuentas"
"Realizamos un cambio en el formato de la fecha, que al importar se lee como string"
"Pasamos la fecha a formato dia- mes - año"

df_cuentas_slep <- df_cuentas %>%
  select(
    nombre_slep,
    #comuna,
    establecimiento,
    `Lista de espera`,
    correo_director,
    correo_encargado_sae,
    starts_with("fecha_creacion_")
  ) %>%
  mutate(
    fecha_creacion_director = format(
      as.POSIXct(fecha_creacion_director, format = "%Y-%m-%d %H:%M:%S"),
      "%d-%m-%Y"
    ),
    fecha_creacion_encargado_sae = format(
      as.POSIXct(fecha_creacion_encargado_sae, format = "%Y-%m-%d %H:%M:%S"),
      "%d-%m-%Y"
    )
  )

### 3 - Grafico AEL histórico por comuna ----

"Generamos una base con el histórico de Vacantes sin Asignar, por fecha y comuna"
temp_1 <- df_ael %>%
  summarize(
    vas = sum(posibles_cupos, na.rm = TRUE),
    .by = c(nombre_slep, fecha_corte_info, comuna)
  ) %>%
  mutate(comuna2 = comuna)

message(
  "Con los distintos DF puntuales creados, se procede al loop para generar los reportes de cada SLEP"
)

### 4 - Listado AEL actual por establecimiento

temp_ael <- ael_t %>%
  filter(condicion_rbd == 1) %>%
  filter(id == 1) %>%
  arrange(id_orden_rbd) %>%
  select(
    nombre_slep,
    comuna,
    rbd,
    nombre_ee,
    `total posibles cupos`,
    `total niveles atrasados`,
    `total niveles ofrecidos`
  ) %>%
  rename(`Vacantes sin asignar` = `total posibles cupos`)


### 5 - Detalle por especialidad para la 2da hoja del Excel por SLEP ----
"Leemos el archivo de detalle más reciente de raw_detalle, filtramos a 3° y 4°
medio (único nivel con desglose por especialidad TP) y seleccionamos las columnas
esenciales. Se lee UNA sola vez fuera del loop por eficiencia (P6)."

leer_detalle_media <- function(carpeta_detalle, hoja, columnas) {
  archivos <- list.files(carpeta_detalle, pattern = "\\.xlsx$", full.names = TRUE)
  if (length(archivos) == 0) {
    stop("No se encontró ningún .xlsx en: ", carpeta_detalle)
  }
  # El naming es inconsistente entre archivos -> elegimos el más reciente por fecha de modificación
  archivo <- archivos[which.max(file.mtime(archivos))]
  message("Leyendo detalle por especialidad: ", basename(archivo))

  # sep.names = " " evita que openxlsx reemplace los espacios de los encabezados por "."
  detalle <- read.xlsx(archivo, sheet = hoja, sep.names = " ")

  # Validación de columnas esperadas (fail-fast, P9/P10)
  faltantes <- setdiff(columnas, names(detalle))
  if (length(faltantes) > 0) {
    stop(
      "Faltan columnas esperadas en el detalle: ",
      paste(faltantes, collapse = ", "),
      "\nColumnas disponibles: ", paste(names(detalle), collapse = " | ")
    )
  }

  # Solo 3° y 4° medio (regex tolerante al carácter de grado y a espacios)
  detalle_media <- detalle %>%
    filter(grepl("^[34].*Medio", Nivel)) %>%
    select(all_of(columnas))

  if (nrow(detalle_media) == 0) {
    warning(
      "El detalle no contiene filas de 3°/4° medio tras el filtro. Revisar los valores de 'Nivel'."
    )
  }
  detalle_media
}

detalle_media <- leer_detalle_media(link_detalle, HOJA_DETALLE_NOMBRE, COLS_DETALLE)

  

fecha_archivo = format(fecha_ultima_actualización, "%Y%m%d")
# LOOP por SLEP ----
#pilotaje = c(6,7,10,11,15,22,24)
output_dir <- paste0("../Minuta x SLEP/", ano_proceso, "/", fecha_hoy, "/")
i <- 1
total <- length(nombre_sleps)
sleps_fallidos <- character(0)
for (s in nombre_sleps[1]) {
  "Hacemos el print de qué SLEP se está generando"
  print(paste("Trabajando en el slep", s))

  data_slep <- ael_t %>% filter(nombre_slep == s)
  nom_excel <- gsub(" ", "_", s)

  # Hoja 2: detalle 3°/4° medio TP de los RBD del SLEP (cruce por RBD como texto, P7)
  rbds_slep <- unique(as.character(data_slep$rbd))
  detalle_slep <- detalle_media %>%
    filter(as.character(RBD) %in% rbds_slep)

  if (nrow(detalle_slep) == 0) {
    message("  ⚠️  ", s, ": sin filas de detalle 3°/4° medio; la hoja 2 quedará solo con encabezados.")
  }

  write.xlsx(
    list(
      "AEL" = data_slep,
      "Detalle 3-4 medio TP" = detalle_slep
    ),
    paste0(carpeta, "AEL_", nom_excel, ".xlsx"),
    asTable = TRUE,
    overwrite = TRUE
  )

  ## Pasamos los indicadores claves del SLEP ----
  indicadores_slep <- indicadores_1 %>% filter(nombre_slep == s)
  n_ee <- indicadores_slep %>% pull(`Total de EE`)
  n_ee_atrasados <- indicadores_slep %>% pull(`EE atrasados`)
  n_ee_sin_cuenta <- indicadores_slep %>% pull(`EE sin cuentas`)
  tasa_cumplimiento <- indicadores_slep %>% pull(`Tasa de cumplimiento`)
  vas <- indicadores_slep %>% pull(`Vacantes sin asignar`)

  ## Valores del periodo anterior para variación de KPI ----
  # NULL si no hay medición anterior: quarto no acepta NA como parámetro
  prev_slep <- indicadores_prev %>% filter(nombre_slep == s)
  n_ee_atrasados_prev <- if (nrow(prev_slep) == 1) prev_slep$ee_atrasados_prev else NULL
  vas_prev <- if (nrow(prev_slep) == 1) prev_slep$vas_prev else NULL

  nombre <- s

  ## Pasamos la lista de correos sin AEL ----
  'Para evitar problemas con las tablas vacias se añadió el paso que deja los NA en "" una vez filtrada la tabla '

  df_cuentas_slep_qmd <- df_cuentas_slep %>%
    filter(nombre_slep == s) %>%
    select(-nombre_slep)

  df_cuentas_slep_qmd[is.na(df_cuentas_slep_qmd)] <- ""

  ## Pasamos el trend line por comuna del SLEP ----
  "Filtramos la base con los datos longitudinales por comuna"
  temp_2 <- temp_1 %>%
    filter(nombre_slep == s)

  ## Pasamos el estado AEL de cada RBD ----
  ael_actual <- temp_ael %>%
    filter(nombre_slep == s) %>%
    select(-nombre_slep)

  ## Pasamos los indicadores de sobrematrícula ----
  sobre_slep <- sobrematricula_slep %>% filter(nombre_slep == s)
  n_estudiantes_sobre <- sobre_slep %>% pull(n_estudiantes_sobre)
  n_rbd_sobre <- sobre_slep %>% pull(n_rbd_sobre)
  n_niveles_sobre <- sobre_slep %>% pull(n_niveles_sobre)
  ratio_sobre_lista_espera <- sobre_slep %>% pull(ratio_sobre_lista_espera)
  tasa_rbd_sobre <- if (n_ee > 0) round(n_rbd_sobre * 100 / n_ee, 1) else 0

  nivel_top_slep <- nivel_mas_afectado_slep %>% filter(nombre_slep == s)
  if (nrow(nivel_top_slep) == 0) {
    nivel_mas_afectado <- "—"
    n_sobre_nivel_top <- 0
  } else {
    nivel_mas_afectado <- nivel_top_slep %>% pull(nivel_top)
    n_sobre_nivel_top <- nivel_top_slep %>% pull(n_sobre_nivel_top)
  }

  listado_sobrematricula_slep_qmd <- listado_sobrematricula_slep %>%
    filter(nombre_slep == s) %>%
    select(-nombre_slep) %>%
    arrange(desc(sobrematricula))

  top_rbd_sobre_qmd <- listado_sobrematricula_slep_qmd %>%
    summarize(
      comuna = first(comuna),
      nombre_ee = first(nombre_ee),
      estudiantes_sobre = sum(sobrematricula),
      niveles_afectados = n(),
      .by = rbd
    ) %>%
    arrange(desc(estudiantes_sobre)) %>%
    slice_head(n = 5)

  ## Quarto render ----
  tryCatch({
    quarto::quarto_render(
      input = "./code/reporteria_ael_slep_pdf_v3.qmd",
      execute_dir = getwd(),
      output_format = "pdf",
      output_file = paste0("reporte_", gsub(" ", "_", s), ".pdf"),
      execute_params = list(
        slep = nombre,
        n_ee = n_ee,
        n_ee_atrasados = n_ee_atrasados,
        n_ee_atrasados_prev = n_ee_atrasados_prev,
        n_ee_sin_cuenta = n_ee_sin_cuenta,
        tasa_cumplimiento = tasa_cumplimiento,
        listado_cuentas = df_cuentas_slep_qmd,
        data_fig_1 = indicadores_1,
        graf_lineas = temp_2,
        vas = vas,
        vas_prev = vas_prev,
        glosario = tabla_glosario,
        ael_actual = ael_actual,
        year_actual = ano_proceso,
        n_total_sleps = total,
        mostrar_sobrematricula = mostrar_sobrematricula,
        n_estudiantes_sobre = n_estudiantes_sobre,
        n_rbd_sobre = n_rbd_sobre,
        n_niveles_sobre = n_niveles_sobre,
        tasa_rbd_sobre = tasa_rbd_sobre,
        nivel_mas_afectado = nivel_mas_afectado,
        n_sobre_nivel_top = n_sobre_nivel_top,
        ratio_sobre_lista_espera = ratio_sobre_lista_espera,
        listado_sobrematricula = listado_sobrematricula_slep_qmd,
        top_rbd_sobre = top_rbd_sobre_qmd
      ),
      quiet = FALSE,
      quarto_args = c("--output-dir", output_dir)
    )
    message(paste0(i, " de ", total, " reportes creados."))
  }, error = function(e) {
    sleps_fallidos <<- c(sleps_fallidos, paste0(s, ": ", conditionMessage(e)))
    warning(paste("Error en SLEP", s, "-", conditionMessage(e)))
  })

  i <- i + 1
  #Fin del loop
}

if (length(sleps_fallidos) > 0) {
  message("\n⚠️  Los siguientes SLEP fallaron y deben regenerarse manualmente:")
  purrr::walk(sleps_fallidos, ~ message("  - ", .x))
} else {
  message("\n✅ Todos los reportes fueron creados exitosamente.")
}

# Render para la DDE ----

# indicador_DDE <-  df_ael %>% # Calculamos la info de los ultimos 2 reportes
#   #filter(fecha_corte_info %in% tail(sort(unique(fecha_corte_info)), 2)) %>% 
#   summarize(
#     `Total de EE` = n_distinct(rbd),
#     `EE atrasados` = n_distinct(rbd[condicion_rbd == 1]),
#     `Tasa de cumplimiento` = round((`Total de EE` - `EE atrasados`) * 100 / `Total de EE`, 1),
#     `Promedio dias atrasados` = round(mean(`promedio dias sin movimiento`[condicion_rbd == 1 &
#                                                                             posibles_cupos > 0]), 1),
#     `Vacantes sin asignar` = sum(posibles_cupos, na.rm = TRUE),
#     .by = c("fecha_corte_info","nombre_slep")
#   ) %>% # Pegamos informacion de los EE sin cuenta activa
#   left_join(
#     df_cuentas %>%
#       summarize(`EE sin cuentas` = n(), .by = nombre_slep),
#     by = "nombre_slep"
#   ) %>% #  Calculamos tasa de EE sin cuenta activa
#   mutate(
#     `Tasa EE sin cuenta` = coalesce(round(`EE sin cuentas` * 100 / `Total de EE`, 1), 0)
#   )

# indicador_DEP <- indicador_DDE %>%
#   summarize(
#     `Total de EE` = sum(`Total de EE`),
#     `Total EE atrasados` = sum(`EE atrasados`),
#     `Tasa de cumplimiento` =  round((`Total de EE` - `Total EE atrasados`) * 100 / `Total de EE`, 1),
#     `Promedio dias atrasados` = round(mean(`Promedio dias atrasados`), 0),
#     `Vacantes sin asignar` = sum(`Vacantes sin asignar`, na.rm = TRUE),
#     `EE sin cuentas` = sum(`EE sin cuentas`, na.rm = TRUE),
#     .by = fecha_corte_info
#   )
# #fecha_ultima_actualización transformar en parametro 
