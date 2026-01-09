#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
# Bibliotheca 
# Processing Script
# Author:          Juan Martín Londoño Zuluaga
# Creation Date:   17/04/2024
# Update Date:     17/04/2024
# R Version:       4.3.2
# Secretaria de Seguridad, Justicia y Convivencia de la Alcaldia Mayor de Bogota
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~


#------------------------------------------------------
# Packages, functions, wd and cleaning
#------------------------------------------------------

# Checking the packages
list.of.packages <- c("tidyverse", "data.table", "lubridate", "Hmisc", "openxlsx", 
                      "xlsx", "reshape2", "janitor")
new.packages <- list.of.packages[!(list.of.packages %in% installed.packages()[,"Package"])]
if(length(new.packages)) install.packages(new.packages)

library(tidyverse)
library(data.table)
library(lubridate)
library(Hmisc)  
library(openxlsx)
library(xlsx) 
library(ggplot2)

Sys.setlocale("LC_TIME", "es_CO.UTF-8")


#===============================================================================
# 0. Global Setup
#===============================================================================

# 0.1 Variables
#-------------------------------------------------------------------------------

# General Boolean variables
anio = year(Sys.Date())

# Delitos de Alto Impacto
hechos = c("HOMICIDIOS", "EXTORSION", "LESIONES PERSONALES", 
           "HURTO AUTOMOTORES", "HURTO MOTOCICLETAS",
           "HURTO A PERSONAS", "HURTO A RESIDENCIAS", "HURTO A COMERCIO",
           "DELITOS SEXUALES", "VIOLENCIA INTRAFAMILIAR",
           "HURTO DE CELULARES", "HURTO DE BICICLETAS")

hechos_focus = c("HOMICIDIOS", "LESIONES PERSONALES")

# Days of the week in spanish
wdays = c("lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo")

# Months of the year in spanish
meses = c("Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", 
          "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre")

# Age Range (Rango de Edad)
r_edad = c("0 - 4 AÑOS", "5 - 9 AÑOS", "10 - 14 AÑOS", "15 - 19 AÑOS", "20 - 24 AÑOS",
           "25 - 29 AÑOS", "30 - 34 AÑOS", "35 - 39 AÑOS", "40 - 44 AÑOS", "45 - 49 AÑOS",
           "50 - 54 AÑOS", "55 - 59 AÑOS", "60 - 64 AÑOS", "65 - 69 AÑOS", "70 - 74 AÑOS",
           "75 - 79 AÑOS", "80 - 84 AÑOS", "85 - 89 AÑOS", "90 - 94 AÑOS", "95 - 99 AÑOS",
           "100 - 104 AÑOS", "105 - 109 AÑOS", "110 - 114 AÑOS", "115 - 119 AÑOS")

# Palette
palette = c("#B6004C", "#DF396B", "#439abc", "#0076a2")


# 0.4. Formatting years for tidyverse pipelines use
#-------------------------------------------------------------------------------
sym_anio = sym(as.character(anio))      # Symbolic year for tidyverse pipelines 
sym_prev_1 = sym(as.character(anio-1))  # Symbolic year - 1 for tidyverse pipelines 
sym_prev_2 = sym(as.character(anio-2))  # Symbolic year - 2 for tidyverse pipelines 
sym_prev_3 = sym(as.character(anio-3))  # Symbolic year - 3 for tidyverse pipelines 
sym_prev_4 = sym(as.character(anio-4))  # Symbolic year - 4 for tidyverse pipelines 


# 0.5. Functions
#-------------------------------------------------------------------------------





#===============================================================================
# 1. datransform
#===============================================================================

datransform = function(datain, data_type, drop_variables = T,
                       add_old_data = F, incidentes = ""){
  datain = as.data.frame(datain)  
  data_type = toupper(data_type)
  

  if (data_type == "SIEDCO"){
    

    #-------------------------------------------------------------------------------
    # 1.1. SIEDCO
    #-------------------------------------------------------------------------------
    
    # 1.1.1. Adding old data
    #-------------------------------------------------------------------------------
    
    if (add_old_data == T){
        df_temp = readRDS(paste0(datain_path, "SIEDCO/h_siedco/siedco_2010_2023_2025-03-27.RDS"))
        
        datain = datain %>% 
          filter(ANIO > 2023)
        
        df_temp = df_temp %>%
          mutate(ANIO = as.numeric(ANIO)) %>%
          filter(ANIO <= 2023) 

        datain = plyr::rbind.fill(datain, df_temp)

        rm(df_temp)
    }
    
    # 1.1.1. Changing variables names
    #-------------------------------------------------------------------------------
    
    # Sexo
    if ("GENERO_PERSONA" %in% colnames(datain)){
      datain = datain %>% 
        dplyr::rename(SEXO = GENERO_PERSONA)
    }
    
    
    # 1.1.2. Dropping variables
    #-------------------------------------------------------------------------------
    
    if (drop_variables == T){
      keep_vars = c(
        "HECHO", "CUENTA_HECHOS", "CARACTERISTICA", "ARMA_EMPLEADA", "MOVIL_AGRESOR",
        "MOVIL_VICTIMA", "CLASE_BIEN", "PAIS_PERSONA",
        "MUNICIPIO_PERSONA", "PROFESIONES", "GRADO_INSTRUCCION_PERSONA", "SEXO",
        "EDAD_PERSONA", "RANGO_VITAL", "RANGO_EDAD", "ANIO", "MES", "DIA",
        "SEMESTRE", "TRIMESTRE", "SEMANA_ANIO", "DIA_SEMANA",
        "RANGO_HORA", "HORA", "RANGO_DEL_DIA", 
        "COD_LOCALIDAD", "LOCALIDAD", "COD_UPZ", "UPZ", "COD_SEC_CATAST", "SEC_CATASTRAL",
        "ZONA", "CLASE_SITIO", "GRUPO_CLASE_SITIO", "LONGITUD_X", "LATITUD_Y",
        "COD_BARRIO", "BARRIO", "DELITO_TIPO_BIEN", "DELITO_CLASE_BIEN",
        "DELITO_CARGO_PERSONA",
        # "CIRCUNSTANCIAS_PERSONA", "CUATRIMESTRE", "FESTIVO", "FUENTE", 
        "CONDUCTA"
      )
      
      datain = datain %>% 
        select(all_of(keep_vars))
    }
    
    # 1.1.3. Date variables
    #-------------------------------------------------------------------------------
    
    # Data variables as numeric
    datain = datain %>% 
      mutate(ANIO = as.numeric(ANIO),
             MES  = as.numeric(MES),
             DIA  = as.numeric(DIA))
    
    # Date variable
    datain = datain %>% 
      mutate(FECHA_HECHO = as.Date(paste0(ANIO, "-", MES, "-", DIA)))
    
    # Hour variable
    datain = datain %>% 
      mutate(HORA = as.numeric(HORA))
    
    # Month name
    datain = datain %>% 
      mutate(NMES = case_when(
        MES ==  1 ~ "Enero",
        MES ==  2 ~ "Febrero",
        MES ==  3 ~ "Marzo",
        MES ==  4 ~ "Abril",
        MES ==  5 ~ "Mayo",
        MES ==  6 ~ "Junio",
        MES ==  7 ~ "Julio",
        MES ==  8 ~ "Agosto",
        MES ==  9 ~ "Septiembre",
        MES == 10 ~ "Octubre",
        MES == 11 ~ "Noviembre",
        MES == 12 ~ "Diciembre"
      ))
    
    
    # 1.1.4. Age variables
    #-------------------------------------------------------------------------------
    
    # Rango Edad
    datain = datain %>% 
      mutate(EDAD_PERSONA = as.numeric(EDAD_PERSONA)) %>% 
      mutate(RANGO_EDAD = case_when(
        EDAD_PERSONA >= 0 & EDAD_PERSONA <= 4 ~ r_edad[1],
        EDAD_PERSONA >= 5 & EDAD_PERSONA <= 9 ~ r_edad[2],
        EDAD_PERSONA >= 10 & EDAD_PERSONA <= 14 ~ r_edad[3],
        EDAD_PERSONA >= 15 & EDAD_PERSONA <= 19 ~ r_edad[4],
        EDAD_PERSONA >= 20 & EDAD_PERSONA <= 24 ~ r_edad[5],
        EDAD_PERSONA >= 25 & EDAD_PERSONA <= 29 ~ r_edad[6],
        EDAD_PERSONA >= 30 & EDAD_PERSONA <= 34 ~ r_edad[7],
        EDAD_PERSONA >= 35 & EDAD_PERSONA <= 39 ~ r_edad[8],
        EDAD_PERSONA >= 40 & EDAD_PERSONA <= 44 ~ r_edad[9],
        EDAD_PERSONA >= 45 & EDAD_PERSONA <= 49 ~ r_edad[10],
        EDAD_PERSONA >= 50 & EDAD_PERSONA <= 54 ~ r_edad[11],
        EDAD_PERSONA >= 55 & EDAD_PERSONA <= 59 ~ r_edad[12],
        EDAD_PERSONA >= 60 & EDAD_PERSONA <= 64 ~ r_edad[13],
        EDAD_PERSONA >= 65 & EDAD_PERSONA <= 69 ~ r_edad[14],
        EDAD_PERSONA >= 70 & EDAD_PERSONA <= 74 ~ r_edad[15],
        EDAD_PERSONA >= 75 & EDAD_PERSONA <= 79 ~ r_edad[16],
        EDAD_PERSONA >= 80 & EDAD_PERSONA <= 84 ~ r_edad[17],
        EDAD_PERSONA >= 85 & EDAD_PERSONA <= 89 ~ r_edad[18],
        EDAD_PERSONA >= 90 & EDAD_PERSONA <= 94 ~ r_edad[19],
        EDAD_PERSONA >= 95 & EDAD_PERSONA <= 99 ~ r_edad[20],
        EDAD_PERSONA >= 100 & EDAD_PERSONA <= 104 ~ r_edad[21],
        EDAD_PERSONA >= 105 & EDAD_PERSONA <= 109 ~ r_edad[22],
        EDAD_PERSONA >= 110 & EDAD_PERSONA <= 114 ~ r_edad[23],
        EDAD_PERSONA >= 115 & EDAD_PERSONA <= 119 ~ r_edad[24],
        TRUE ~ "NO REPORTADO"
      ))
    
    
    # Rango vital
    datain = datain %>% 
      mutate(EDAD_PERSONA = as.numeric(EDAD_PERSONA)) %>% 
      mutate(RANGO_VITAL2 = case_when(
        EDAD_PERSONA <=  5 ~ "PRIMERA INFANCIA",
        EDAD_PERSONA >=  6 & EDAD_PERSONA <  12 ~ "INFANCIA",
        EDAD_PERSONA >= 12 & EDAD_PERSONA <  18 ~ "ADOLESCENCIA",
        EDAD_PERSONA >= 18 & EDAD_PERSONA <  60 ~ "ADULTEZ",
        EDAD_PERSONA >= 60 ~ "VEJEZ",
        TRUE ~ "NO REPORTADO"
      ))
    
    
    # 1.1.5. Typos
    #-------------------------------------------------------------------------------
    
    # Rango Edad
    datain = datain %>% 
      mutate(RANGO_EDAD = gsub('\\?', 'Ñ', RANGO_EDAD))
    
    # Carascteristica
    datain = datain %>% 
      mutate(CARACTERISTICA = gsub('\\?', 'Ñ', CARACTERISTICA))
    
    # Sexo
    datain = datain %>% 
      mutate(SEXO = gsub('-', 'NO REPORTADO', SEXO))
    
    # Localidad
    datain$LOCALIDAD[datain$LOCALIDAD == "ANTONIO NARI?O"] = "ANTONIO NARIÑO"
    
    # Rango del Dia
    datain = datain %>% 
      mutate(RANGO_DEL_DIA = ifelse(RANGO_DEL_DIA == "MA?ANA", "MAÑANA", RANGO_DEL_DIA))
    
    
    
    # 1.1.6. Arma Variables
    #-------------------------------------------------------------------------------
    
    # Arma Empleada
    datain = datain %>% 
      mutate(ARMA_EMPLEADA = case_when(
        ARMA_EMPLEADA == "AGUACALIENTE" ~ "AGUA CALIENTE",
        ARMA_EMPLEADA == "ARTEFACTO EXPLOSIVO/CARGA DINAMITA" ~ "ARTEFACTO EXPLOSIVO / CARGA DINAMITA",
        ARMA_EMPLEADA == "CINTAS/CINTURON" ~ "CINTAS / CINTURON",
        ARMA_EMPLEADA == "PAPAEXPLOSIVA" ~ "PAPA EXPLOSIVA",
        ARMA_EMPLEADA == "POLVORA(FUEGOS PIROTECNICOS)" ~ "POLVORA (FUEGOS PIROTECNICOS)",
        ARMA_EMPLEADA == "SUSTANCIASTOXICAS" ~ "SUSTANCIAS TOXICAS",
        ARMA_EMPLEADA == "-" ~ "NO REPORTADO",
        TRUE ~ ARMA_EMPLEADA
      ))
    
    
    # 1.1.7. Movil Variables
    #-------------------------------------------------------------------------------
    
    # Movil Agresor
    datain = datain %>% 
      mutate(MOVIL_AGRESOR = case_when(
        MOVIL_AGRESOR == "APIE" ~ "A PIE",
        MOVIL_AGRESOR == "PASAJEROMOTOCICLETA" ~ "PASAJERO MOTOCICLETA",
        MOVIL_AGRESOR == "CONDUCTORMOTOCICLETA" ~ "CONDUCTOR MOTOCICLETA",
        MOVIL_AGRESOR == "CONDUCTORTAXI" ~ "CONDUCTOR TAXI",
        MOVIL_AGRESOR == "PASAJEROTAXI" ~ "PASAJERO TAXI",
        MOVIL_AGRESOR == "CONDUCTORBUS" ~ "CONDUCTOR BUS",
        MOVIL_AGRESOR == "PASAJEROBUS" ~ "PASAJERO BUS",
        MOVIL_AGRESOR == "CONDUCTORVEHICULO" ~ "CONDUCTOR VEHICULO",
        MOVIL_AGRESOR == "PASAJEROVEHICULO" ~ "PASAJERO VEHICULO",
        TRUE ~ MOVIL_AGRESOR
      ))
    
    # Movil Victima
    datain = datain %>% 
      mutate(MOVIL_VICTIMA = case_when(
        MOVIL_VICTIMA == "APIE" ~ "A PIE",
        MOVIL_VICTIMA == "PASAJEROMOTOCICLETA" ~ "PASAJERO MOTOCICLETA",
        MOVIL_VICTIMA == "CONDUCTORMOTOCICLETA" ~ "CONDUCTOR MOTOCICLETA",
        MOVIL_VICTIMA == "CONDUCTORTAXI" ~ "CONDUCTOR TAXI",
        MOVIL_VICTIMA == "PASAJEROTAXI" ~ "PASAJERO TAXI",
        MOVIL_VICTIMA == "CONDUCTORBUS" ~ "CONDUCTOR BUS",
        MOVIL_VICTIMA == "PASAJEROBUS" ~ "PASAJERO BUS",
        MOVIL_VICTIMA == "CONDUCTORVEHICULO" ~ "CONDUCTOR VEHICULO",
        MOVIL_VICTIMA == "PASAJEROVEHICULO" ~ "PASAJERO VEHICULO",
        TRUE ~ MOVIL_VICTIMA
      ))
    
    
    # 1.1.8. Modalidad
    #-------------------------------------------------------------------------------
    
    datain = datain %>% 
      mutate(modalidad = case_when(
        # No reportados
        CARACTERISTICA == "-" ~ "NO REPORTADA",
        
        # Homicidios
        HECHO == "HOMICIDIOS" & 
          CARACTERISTICA %in% c("RIÑAS", "VIOLENCIA INTRAFAMILIAR", "RIÑA ENTRE ESPOSOS",
                                "RIÑA ENTRE COMPAÑEROS PERMANENTES", "RIÑA ENTRE HIJO-PADRE",
                                "RIÑA ENTRE HERMANOS", "RIÑA HIJO-MADRE") ~ "HOM. POR CONVIVENCIA",
        HECHO == "HOMICIDIOS" & 
          CARACTERISTICA %in% c("ATRACO") ~ "HOM. POR ATRACO",
        HECHO == "HOMICIDIOS" & 
          CARACTERISTICA %in% c("SICARIATO") ~ "HOM. POR SICARIATO",
        HECHO == "HOMICIDIOS" & 
          CARACTERISTICA %in% c("AHORCAMIENTO", "ESTRANGULACION") ~ "HOM. POR AHORCAMIENTO/ESTRANGULACION",
        
        # Hurto general
        grepl("HURTO", HECHO) &
          CARACTERISTICA %in% c("SUPL. DIJIN-SIJIN", "SUPL. OTRAS AUTORIDADES", "SUPLANTACION",
                                "SUPL. PERSONA", "SUPL. POLICIA UNIFORMADA", "SUPL. COBRADOR-VENDEDOR",
                                "SUPL. EMPL. DE CORREO", "SUPL. EJERCITO", "SUPL. AG. TRANSITO",
                                "SUPL. FISCALIA", "SUPL. AUTORIDADES CIVILES", "SUPL. EMPL. EMPRESAS PUBLICAS",
                                "SUPL. FAMILIA", "SUPL. DIAN", "SUPL. CTI", "SUPL. ANTINARCOTICOS", 
                                "SUPL. SERVICIOS TECNICOS", "SUPL. EMPLEADO BANCO") ~ "SUPLANTACION",
        
        # Hurto a personas
        HECHO == "HURTO A PERSONAS" &
          CARACTERISTICA %in% c("RAPONAZO", "HALADO", "SUSTRACCION EN MOVIMIENTO") ~ "RAPONAZO",
        HECHO == "HURTO A PERSONAS" &
          CARACTERISTICA %in% c("ATRACO", "EMPLEO DE ARMA BLANCA") ~ "ATRACO",
        HECHO == "HURTO A PERSONAS" &
          CARACTERISTICA %in% c("PAQUETE CHILENO", "SIMULANDO NECESIDAD", "SUPUESTO GANADOR DE LOTERIA",
                                "POR INTERNET", "ENGAÑO",
                                "COMPRA DE PRODUCTO O ELEMENTO") ~ "ENGAÑO",
        HECHO == "HURTO A PERSONAS" &
          CARACTERISTICA %in% c("RETENCION TARJETA", "RETENCION DINERO") ~ "RETENCION DE TARJETA/DINERO",
        HECHO == "HURTO A PERSONAS" & 
          CARACTERISTICA %in% c("ROMPIMIENTO DE VIDRIO", "ROMPIMIENTO PARED") ~ "ROMPIMIENTO VIDRIO/PARED",
        
        
        # Hurto de celulares
        HECHO %in% c("HURTO DE CELULARES", "HURTO DE BICICLETAS") &
          CARACTERISTICA %in% c("RAPONAZO", "HALADO", "SUSTRACCION EN MOVIMIENTO") ~ "RAPONAZO",
        HECHO %in% c("HURTO DE CELULARES", "HURTO DE BICICLETAS") &
          CARACTERISTICA %in% c("ATRACO", "EMPLEO DE ARMA BLANCA") ~ "ATRACO",
        HECHO %in% c("HURTO DE CELULARES", "HURTO DE BICICLETAS") &
          CARACTERISTICA %in% c("PAQUETE CHILENO", "SIMULANDO NECESIDAD", "SUPUESTO GANADOR DE LOTERIA",
                                "POR INTERNET", "ENGAÑO",
                                "COMPRA DE PRODUCTO O ELEMENTO") ~ "ENGAÑO",
        HECHO %in% c("HURTO DE CELULARES", "HURTO DE BICICLETAS") &
          CARACTERISTICA %in% c("VANDALISMO/SAQUEO") ~ "VANDALISMO",
        HECHO %in% c("HURTO DE CELULARES", "HURTO DE BICICLETAS") &
          CARACTERISTICA %in% c("ROMPIMIENTO DE VIDRIO", "ROMPIMIENTO PARED") ~ "ROMPIMIENTO VIDRIO/PARED",
        
        
        # Lesiones Personales
        HECHO == "LESIONES PERSONALES" &
          CARACTERISTICA %in% c("ACCIDENTE TRANSITO BICICLETA", "ACCIDENTE TRANSITO MOTO",
                                "ACCIDENTE TRANSITO PEATON", "ACCIDENTE TRANSITO VEHICULO") ~ "ACCIDENTE TRANSITO",
        HECHO == "LESIONES PERSONALES" &
          CARACTERISTICA %in% c("ARROLAMIENTO DEL METRO") ~ "NO REPORTADA",
        HECHO == "LESIONES PERSONALES" &
          CARACTERISTICA %in% c("AHORCAMIENTO", "ESTRANGULACION") ~ "ESTRANGULACION",
        HECHO == "LESIONES PERSONALES" & 
          CARACTERISTICA %in% c("VIOLENCIA INTRAFAMILIAR", "RIÑA ENTRE ESPOSOS",
                                "RIÑA ENTRE COMPAÑEROS PERMANENTES", "RIÑA ENTRE HIJO-PADRE",
                                "RIÑA ENTRE HERMANOS", "RIÑA HIJO-MADRE") ~ "VIOLENCIA INTRAFAMILIAR",
        
        TRUE ~ CARACTERISTICA
      ))
    
    datain = datain %>% 
      mutate(modalidad = gsub("\\?", "Ñ", modalidad))
    
    
    # 1.1.9. Return
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(NDIA = weekdays(as.Date(FECHA_HECHO))) %>% 
      mutate(NUDIA = case_when(
          NDIA == "lunes" ~ 1,
          NDIA == "martes" ~ 2,
          NDIA == "miércoles" ~ 3,
          NDIA == "jueves" ~ 4,
          NDIA == "viernes" ~ 5,
          NDIA == "sábado" ~ 6,
          NDIA == "domingo" ~ 7
        ))
    
    
    # 1.1.n. Return
    #-------------------------------------------------------------------------------
    return(datain)
    
    
    
  } else if (data_type == "NUSE") {
    
    
    #-------------------------------------------------------------------------------
    # 1.2. NUSE
    #-------------------------------------------------------------------------------
    
    # 1.2.1. Adding old data
    #-------------------------------------------------------------------------------
    
    if (add_old_data == T){
      df_temp = readRDS(paste0(datain_path, "NUSE/h_nuse/nuse_2010_2023_2025-03-14.RDS"))
      
      datain = datain %>%
        filter(TIPO_INCIDENTE %in% incidentes) %>% 
        filter(ANIO > 2023)
      
      df_temp = df_temp %>%
        filter(TIPO_INCIDENTE %in% incidentes) %>% 
        mutate(ANIO = as.numeric(ANIO)) %>%
        filter(ANIO <= 2023) 
      
      datain = plyr::rbind.fill(datain, df_temp)
      
      rm(df_temp)
    }
    
    # 1.2.1. Date variables
    #-------------------------------------------------------------------------------
    
    # Hour, minutes and seconds variables
    datain["HORA_C"] = str_split_fixed(datain$FECHA, " ", 2)[,2]
    
    datain = datain %>% 
      mutate(HORA = as.numeric(str_split_fixed(datain$HORA_C, ":", 3)[,1]),
             MINS = as.numeric(str_split_fixed(datain$HORA_C, ":", 3)[,2]),
             SECS = as.numeric(str_split_fixed(datain$HORA_C, ":", 3)[,3]))
    
    # Data variables as numeric
    datain = datain %>% 
      mutate(FECHA = as.Date(as.character(FECHA))) %>%
      mutate(ANIO = as.numeric(ANIO),
             MES  = as.numeric(MES),
             DIA  = as.numeric(day(FECHA)))
    
    
    # 1.2.2. Correcting typos
    #-------------------------------------------------------------------------------
    
    # Localidad
    datain = datain %>% 
      mutate(LOCALIDAD = ifelse(LOCALIDAD == "-", 
                                "SIN LOCALIZACION", LOCALIDAD))
    
    datain$LOCALIDAD[datain$LOCALIDAD == "ANTONIO NARI?O"] = "ANTONIO NARIÑO"
    
    # Rango del Dia
    datain = datain %>% 
      mutate(RANGO_DEL_DIA = ifelse(RANGO_DEL_DIA == "MA?ANA", "MAÑANA", RANGO_DEL_DIA))
    
    
    # Tipo de incidente
    tip_inc_cod = unique(as.numeric(datain$TIPO_INCIDENTE))
    
    if (934 %in% tip_inc_cod){
      # Rinias
      datain$DESC_TIPO_INCIDENTE[datain$DESC_TIPO_INCIDENTE == "RI?A"] = "RIÑA"
    }
    
    # 1.2.3. Dia Semana
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(NDIA = weekdays(as.Date(FECHA))) %>% 
      mutate(NUDIA = case_when(
        NDIA == "lunes" ~ 1,
        NDIA == "martes" ~ 2,
        NDIA == "miércoles" ~ 3,
        NDIA == "jueves" ~ 4,
        NDIA == "viernes" ~ 5,
        NDIA == "sábado" ~ 6,
        NDIA == "domingo" ~ 7
      ))
    
    
    # 1.2.4. Numero de la semana
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(SEMANA_ANIO = lubridate::isoweek(FECHA)) 
    
    
    # 1.2.n. Return
    #-------------------------------------------------------------------------------
    return(datain)
    
    
    
  } else if (data_type == "RNMC") {
    
    #-------------------------------------------------------------------------------
    # 1.3. RNMC
    #-------------------------------------------------------------------------------
    
    # 1.3.1. Date variables
    #-------------------------------------------------------------------------------
    
    # Data variables as numeric
    datain = datain %>% 
      mutate(FECHA = as.Date(FECHA)) %>% 
      mutate(ANIO = as.numeric(ANIO),
             MES  = as.numeric(MES),
             DIA  = as.numeric(day(FECHA)))
    
    datain = datain %>% 
      mutate(SEMESTRE = case_when(
        MES >= 1 & MES <= 6  ~ 1,
        MES >= 7 & MES <= 12 ~ 2
      ))
    
    
    # 1.2.1. Adding old data
    #-------------------------------------------------------------------------------
    
    if (add_old_data == T){
      df_temp = readRDS(paste0(datain_path, "RNMC/h_rnmc/rnmc_2018_2023_2023-07-27.RDS"))
      
      datain = datain %>%
        mutate(FECHA = as.Date(FECHA)) %>% 
        mutate(ANIO = as.numeric(ANIO),
               MES  = as.numeric(MES),
               DIA  = as.numeric(day(FECHA))) %>% 
        filter(ANIO > 2022)
      
      df_temp = df_temp %>%      
        mutate(FECHA = as.Date(FECHA)) %>% 
        mutate(ANIO = as.numeric(ANIO),
               MES  = as.numeric(MES),
               DIA  = as.numeric(day(FECHA))) %>% 
        filter(ANIO <= 2022) 
      
      datain = plyr::rbind.fill(datain, df_temp)
      
      rm(df_temp)
    }
    
    
    # 1.3.2. Correcting typos
    #-------------------------------------------------------------------------------
    
    # Localidad
    datain = datain %>% 
      mutate(NOMBRE_LOCALIDAD = ifelse(NOMBRE_LOCALIDAD == "-", 
                                       "SIN LOCALIZACION", NOMBRE_LOCALIDAD))
    
    datain$NOMBRE_LOCALIDAD[datain$NOMBRE_LOCALIDAD == "ANTONIO NARI?O"] = "ANTONIO NARIÑO"
    
    
    # Medida correctiva codigo
    datain = datain %>% 
      mutate(MEDIDA_CORRECTIVA_CODIGO = case_when(
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 1;" ~ "MULTA GENERAL TIPO 1",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 2;" ~ "MULTA GENERAL TIPO 2",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 3;" ~ "MULTA GENERAL TIPO 3",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 4;" ~ "MULTA GENERAL TIPO 4",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 4;" ~ "MULTA GENERAL TIPO 4",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 4; DESTRUCCION DE BIEN;" ~
          "MULTA GENERAL TIPO 4; DESTRUCCION DE BIEN",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 4; SUSPENSION TEMPORAL DE ACTIVIDAD;" ~
          "MULTA GENERAL TIPO 4; SUSPENSION TEMPORAL DE ACTIVIDAD",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA ESPECIAL POR INFRACCION URBANISTICA; DEMOLICION DE OBRA; CONSTRUCCION, CERRAMIENTO, REPARACION O MANTENIMIENTO DE INMUEBLE; REMOCION DE MUEBLES;" ~
          "MULTA ESPECIAL POR INFRACCION URBANISTICA; DEMOLICION DE OBRA; CONSTRUCCION, CERRAMIENTO, REPARACION O MANTENIMIENTO DE INMUEBLE; REMOCION DE MUEBLES",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 3; DESTRUCCION DE BIEN, SUSPENSION DEFINITIVA DE ACTIVIDAD;" ~
          "MULTA GENERAL TIPO 3; DESTRUCCION DE BIEN; SUSPENSION DEFINITIVA DE ACTIVIDAD;",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 3; REPARACION DE DA?OS MATERIALES DE MUEBLES O INMUEBLES;" ~
          "MULTA GENERAL TIPO 3; REPARACION DE DA?OS MATERIALES DE MUEBLES O INMUEBLES",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA ESPECIAL POR INFRACCION URBANISTICA; DEMOLICION DE OBRA; CONSTRUCCION, CERRAMIENTO, REPARACION O MANTENIMIENTO DE INMUEBLE; REMOCION DE MUEBLES;" ~
          "MULTA ESPECIAL POR INFRACCION URBANISTICA; DEMOLICION DE OBRA; CONSTRUCCION, CERRAMIENTO, REPARACION O MANTENIMIENTO DE INMUEBLE; REMOCION DE MUEBLES",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 3; REPARACION DE DA?OS MATERIALES DE MUEBLES O INMUEBLES;" ~
          "MULTA GENERAL TIPO 3; REPARACION DE DA?OS MATERIALES DE MUEBLES O INMUEBLES",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA ESPECIAL POR INFRACCION URBANISTICA; DEMOLICION DE OBRA; CONSTRUCCION, CERRAMIENTO, REPARACION O MANTENIMIENTO DE INMUEBLE; REMOCION DE MUEBLES;" ~
          "MULTA ESPECIAL POR INFRACCION URBANISTICA; DEMOLICION DE OBRA; CONSTRUCCION, CERRAMIENTO, REPARACION O MANTENIMIENTO DE INMUEBLE; REMOCION DE MUEBLES",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA ESPECIAL POR INFRACCION URBANISTICA; SUSPENSION TEMPORAL DE ACTIVIDAD;" ~
          "MULTA ESPECIAL POR INFRACCION URBANISTICA; SUSPENSION TEMPORAL DE ACTIVIDAD",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 3; REPARACION DE DA?OS MATERIALES DE MUEBLES O INMUEBLES;" ~
          "MULTA GENERAL TIPO 3; REPARACION DE DA?OS MATERIALES DE MUEBLES O INMUEBLES",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 4; SUSPENSION TEMPORAL DE ACTIVIDAD, DESTRUCCION DE BIEN;" ~
          "MULTA GENERAL TIPO 4; SUSPENSION TEMPORAL DE ACTIVIDAD; DESTRUCCION DE BIEN",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 4; DESTRUCCION DE BIEN; SUSPENSION TEMPORAL DE ACTIVIDAD;" ~
          "MULTA GENERAL TIPO 4; DESTRUCCION DE BIEN; SUSPENSION TEMPORAL DE ACTIVIDAD",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 4; DESTRUCCION DE BIEN, SUSPENSION DEFINITIVA DE ACTIVIDAD;" ~
          "MULTA GENERAL TIPO 4; DESTRUCCION DE BIEN; SUSPENSION DEFINITIVA DE ACTIVIDAD;",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 4; DESTRUCCION DE BIEN; SUSPENSION TEMPORAL DE ACTIVIDAD;" ~
          "MULTA GENERAL TIPO 4; DESTRUCCION DE BIEN; SUSPENSION TEMPORAL DE ACTIVIDAD",
        MEDIDA_CORRECTIVA_CODIGO == "MULTA GENERAL TIPO 4; SUSPENSION TEMPORAL DE ACTIVIDAD; DESTRUCCION DE BIEN;" ~
          "MULTA GENERAL TIPO 4; SUSPENSION TEMPORAL DE ACTIVIDAD; DESTRUCCION DE BIEN",
        TRUE ~ MEDIDA_CORRECTIVA_CODIGO
        
      ))
    
    # Tipo priorizacion
    datain = datain %>% 
      mutate(TIPO_PRIORIZACION = gsub("\\?", "ñ", TIPO_PRIORIZACION),
             TIPO_PRIORIZACION = ifelse(TIPO_PRIORIZACION == "-", "No Reportado", TIPO_PRIORIZACION),
             TIPO_PRIORIZACION = ifelse(TIPO_PRIORIZACION == "\r", "No Reportado", TIPO_PRIORIZACION),) %>% 
      mutate(TIPO_PRIORIZACION = case_when(
        TIPO_PRIORIZACION == "Afectacion al Procedimiento Policial\r" ~ "Afectación al Procedimiento Policial",
        TIPO_PRIORIZACION == "Actividad Economica\r" ~ "Actividad Económica",
        TIPO_PRIORIZACION == "Porte de Armas\r" ~ "Porte de Armas",
        #TIPO_PRIORIZACION == "Transporte Publico/Colados\r" ~ "Transporte Público - Colados",
        TIPO_PRIORIZACION == "Transporte Público/Colados\r" ~ "Transporte Público - Colados",
        TIPO_PRIORIZACION == "Transporte Publico/Convivencia\r" ~ "Transporte Público - Convivencia",
        #TIPO_PRIORIZACION == "Consumo/Espacio Publico\r" ~ "Consumo de SPA - Espacio Público",
        TIPO_PRIORIZACION == "Consumo/Espacio Público\r" ~ "Consumo de SPA - Espacio Público",
        #TIPO_PRIORIZACION == "Consumo/Instituciones Educativas\r" ~ "Consumo de SPA - Inst. Educativas",
        TIPO_PRIORIZACION == "Consumo/Instituciones Eductaivas\r" ~ "Consumo de SPA - Inst. Educativas",
        TIPO_PRIORIZACION == "Riñas\r" ~ "Riñas",
        TIPO_PRIORIZACION == "CTP\r" ~ "Traslado por Protección (CTP)",
        TIPO_PRIORIZACION == "Espacio Publico/Necesidades Fisiologicas\r" ~ "Espacio Público - Necesidades Fisiológicas",
        TIPO_PRIORIZACION == "Actividad Economica\r" ~ "Actividad Económica",
        TIPO_PRIORIZACION == "Equipo Terminales Moviles\r" ~ "Equipo Terminales Móviles",
        TIPO_PRIORIZACION == "Espacio Publico\r" ~ "Espacio Público",
        TIPO_PRIORIZACION == "Basuras\r" ~ "Basuras",
        TIPO_PRIORIZACION == "Ciclorrutas y Carriles Exclusivos\r" ~ "Ciclorrutas y Carriles Exclusivos",
        TIPO_PRIORIZACION == "Salud Publica\r" ~ "Salud Pública",
        TIPO_PRIORIZACION == "Convivencia por Tenencia de Animales\r" ~ "Convivencia por Tenencia de Animales",
        TIPO_PRIORIZACION == "Otras\r" ~ "Otras",
        TIPO_PRIORIZACION == "Transporte Publico\r" ~ "Transporte Público",
        TIPO_PRIORIZACION == "Ruido\r" ~ "Ruido",
        TIPO_PRIORIZACION == "Bienes\r" ~ "Bienes",
        TIPO_PRIORIZACION == "Espacio Publico/Grafiti\r" ~ "Espacio Público - Graffiti",
        TIPO_PRIORIZACION == " Espacio Publico/Grafiti\r" ~ "Espacio Público - Graffiti",
        TIPO_PRIORIZACION == "Medio Ambiente\r" ~ "Medio Ambiente",
        TRUE ~ TIPO_PRIORIZACION
      ))
    # mutate(TIPO_PRIORIZACION = case_when(
    #   TIPO_PRIORIZACION == "Afectacion al Procedimiento Policial" ~ "Afectación al Procedimiento Policial",
    #   TIPO_PRIORIZACION == "Actividad Economica" ~ "Actividad Económica",
    #   TIPO_PRIORIZACION == "Porte de Armas" ~ "Porte de Armas",
    #   TIPO_PRIORIZACION == "Transporte Publico/Colados" ~ "Transporte Público - Colados",
    #   TIPO_PRIORIZACION == "Transporte Publico/Convivencia" ~ "Transporte Público - Convivencia",
    #   TIPO_PRIORIZACION == "Consumo/Espacio Publico" ~ "Consumo de SPA - Espacio Público",
    #   TIPO_PRIORIZACION == "Consumo/Instituciones Eductaivas" ~ "Consumo de SPA - Inst. Educativas",
    #   TIPO_PRIORIZACION == "Riñas" ~ "Riñas",
    #   TIPO_PRIORIZACION == "CTP" ~ "Traslado por Protección (CTP)",
    #   TIPO_PRIORIZACION == "Espacio Publico/Necesidades Fisiologicas" ~ "Espacio Público - Necesidades Fisiológicas",
    #   TIPO_PRIORIZACION == "Actividad Economica" ~ "Actividad Económica",
    #   TIPO_PRIORIZACION == "Equipo Terminales Moviles" ~ "Equipo Terminales Móviles",
    #   TIPO_PRIORIZACION == "Espacio Publico" ~ "Espacio Público",
    #   TIPO_PRIORIZACION == "Basuras" ~ "Basuras",
    #   TIPO_PRIORIZACION == "Ciclorrutas y Carriles Exclusivos" ~ "Ciclorrutas y Carriles Exclusivos",
    #   TIPO_PRIORIZACION == "Salud Publica" ~ "Salud Pública",
    #   TIPO_PRIORIZACION == "Convivencia por Tenencia de Animales" ~ "Convivencia por Tenencia de Animales",
    #   TIPO_PRIORIZACION == "Otras" ~ "Otras",
    #   TIPO_PRIORIZACION == "Transporte Publico" ~ "Transporte Público",
    #   TIPO_PRIORIZACION == "Ruido" ~ "Ruido",
    #   TIPO_PRIORIZACION == "Bienes" ~ "Bienes",
    #   TIPO_PRIORIZACION == "Espacio Publico/Grafiti" ~ "Espacio Público - Graffiti",
    #   TIPO_PRIORIZACION == " Espacio Publico/Grafiti" ~ "Espacio Público - Graffiti",
    #   TIPO_PRIORIZACION == "Medio Ambiente" ~ "Medio Ambiente",
    #   TRUE ~ TIPO_PRIORIZACION
    # ))
    # 
    # 1.3.4. Renaming variables
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      dplyr::rename(LOCALIDAD = NOMBRE_LOCALIDAD)
    
    
    # 1.2.5. Dia Semana
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(NDIA = weekdays(as.Date(FECHA))) %>% 
      mutate(NUDIA = case_when(
        NDIA == "lunes" ~ 1,
        NDIA == "martes" ~ 2,
        NDIA == "miércoles" ~ 3,
        NDIA == "jueves" ~ 4,
        NDIA == "viernes" ~ 5,
        NDIA == "sábado" ~ 6,
        NDIA == "domingo" ~ 7
      ))
    
    
    # 1.2.6. Numero de la semana
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(SEMANA_ANIO = lubridate::isoweek(FECHA)) 
    
    
    # 1.2.7. Hora y Rango del Dia
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(HORA_COMPARENDO = substr(as.POSIXct(sprintf("%04.0f", as.numeric(HORA)), format='%H%M'), 12, 16)) %>% 
      mutate(HORA24 = as.numeric(HORA)%/%100) %>% 
      mutate(RANGO_DEL_DIA = case_when(
        HORA24 >= 0  & HORA24 < 6  ~ "MADRUGADA",
        HORA24 >= 6  & HORA24 < 12 ~ "MAÑANA",
        HORA24 >= 12 & HORA24 < 18 ~ "TARDE",
        HORA24 >= 18 & HORA24 < 24 ~ "NOCHE"
      ))
    
    
    # 1.2.8. Rango edad
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(EDAD = as.numeric(EDAD)) %>% 
      mutate(RANGO_VITAL = case_when(
        EDAD <=  5 ~ "PRIMERA INFANCIA",
        EDAD >=  6 & EDAD <  12 ~ "INFANCIA",
        EDAD >= 12 & EDAD <  18 ~ "ADOLESCENCIA",
        EDAD >= 18 & EDAD <  60 ~ "ADULTEZ",
        EDAD >= 60 ~ "VEJEZ",
        TRUE ~ "NO REPORTADO"
      ))
    
  
    # 1.3.8. Dropping duplicates
    #-------------------------------------------------------------------------------
    
    # datain = datain[!duplicated(datain$NUM_ID_HECHOS),]
    # datain = datain[!duplicated(datain$EXPEDIENTE),]
    datain = datain[datain$NUMERO_COMPARENDOS != 0,]

    
    # 1.3.4. Return
    #-------------------------------------------------------------------------------
    
    return(datain)
    
    
  } else if (data_type == "SICAS") {
    
    
    #-------------------------------------------------------------------------------
    # 1.4. SICAS
    #-------------------------------------------------------------------------------
    
    # 1.4.1. Date variables
    #-------------------------------------------------------------------------------
    
    # Data variables as numeric
    datain = datain %>% 
      mutate(FECHA_REGISTRO = as.Date(FECHA_REGISTRO)) %>% 
      mutate(ANIO = as.numeric(ANIO_REGISTRO),
             MES  = as.numeric(MES_REGISTRO),
             DIA  = as.numeric(day(FECHA_REGISTRO)))
    
    
    # 1.4.2. Correcting typos
    #-------------------------------------------------------------------------------
    
    # Localidad de la Casa de Justicia
    datain = datain %>% 
      mutate(LOCALIDAD_CJ = ifelse(LOCALIDAD_CJ == "-", 
                                "SIN LOCALIZACION", LOCALIDAD_CJ))
    
    datain$LOCALIDAD_CJ[datain$LOCALIDAD_CJ == "ANTONIO NARI?O"] = "ANTONIO NARIÑO"
    
    # Localidad del Habitante
    datain = datain %>% 
      mutate(LOCALIDAD_PERSONA_GEO = ifelse(LOCALIDAD_PERSONA_GEO == "-", 
                                   "SIN LOCALIZACION", LOCALIDAD_PERSONA_GEO))
    
    datain$LOCALIDAD_PERSONA_GEO[datain$LOCALIDAD_PERSONA_GEO == "ANTONIO NARI?O"] = "ANTONIO NARIÑO"
    
    # Localidad de los Hechos
    datain = datain %>% 
      mutate(LOCALIDAD_HECHOS_GEO = ifelse(LOCALIDAD_HECHOS_GEO == "-", 
                                   "SIN LOCALIZACION", LOCALIDAD_HECHOS_GEO))
    
    datain$LOCALIDAD_HECHOS_GEO[datain$LOCALIDAD_HECHOS_GEO == "ANTONIO NARI?O"] = "ANTONIO NARIÑO"
    
    
    # Rango del Dia
    datain = datain %>% 
      mutate(RANGO_DEL_DIA = ifelse(RANGO_DEL_DIA_REGISTRO == "MA?ANA", "MAÑANA", RANGO_DEL_DIA_REGISTRO))
    
    
    # Nombre de la Casa de Justicia
    datain$NOMBRE_CJ[datain$NOMBRE_CJ  == "CJ SUBA LA CAMPI?A"] = "CJ SUBA LA CAMPIÑA"
    
    
    # 1.4.3. Dia Semana
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(NDIA = weekdays(as.Date(FECHA_REGISTRO))) %>% 
      mutate(NUDIA = case_when(
        NDIA == "lunes" ~ 1,
        NDIA == "martes" ~ 2,
        NDIA == "miércoles" ~ 3,
        NDIA == "jueves" ~ 4,
        NDIA == "viernes" ~ 5,
        NDIA == "sábado" ~ 6,
        NDIA == "domingo" ~ 7
      ))
    
    
    # 1.4.4. Numero de la semana
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(SEMANA_ANIO = lubridate::isoweek(FECHA_REGISTRO)) 
    
    
    # 1.4.5. Grupo de Casas de Justicia
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(GRUPO_CJ = case_when(
        grepl("CJ", NOMBRE_CJ) ~ NOMBRE_CJ,
        TRUE ~ "Otros canales de atención"
      ))
    
    
    # 1.4.6. Dummies de conflictos
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(c_familiares = ifelse(grepl('1..*FAMILIARES', CATEGORIA_CONFLICTO), 1, 0),
             c_sp         = ifelse(grepl('2..*PRESTACION DE', CATEGORIA_CONFLICTO), 1, 0),
             c_vecinos    = ifelse(grepl('3..*VECINOS', CATEGORIA_CONFLICTO), 1, 0),
             c_casa       = ifelse(grepl('4..*CASA', CATEGORIA_CONFLICTO), 1, 0),
             c_sp_salud   = ifelse(grepl('5..*SALUD', CATEGORIA_CONFLICTO), 1, 0),
             c_laboral    = ifelse(grepl('6..*EMPLEADOR', CATEGORIA_CONFLICTO), 1, 0),
             c_educacion  = ifelse(grepl('7..*EDUCACI', CATEGORIA_CONFLICTO), 1, 0),
             c_deudas     = ifelse(grepl('8..*DEUDAS', CATEGORIA_CONFLICTO), 1, 0),
             c_delitos    = ifelse(grepl('9..*DELITOS', CATEGORIA_CONFLICTO), 1, 0),
             c_discrim    = ifelse(grepl('10..*TRATO DISCRIMINATORIO', CATEGORIA_CONFLICTO), 1, 0),
             c_ordenpub   = ifelse(grepl('11..*EL ORDEN PUBLICO O CONFLICTO', CATEGORIA_CONFLICTO), 1, 0),
             c_estado     = ifelse(grepl('12..*ESTADO', CATEGORIA_CONFLICTO), 1, 0),
             c_tierras    = ifelse(grepl('13..*TENENCIA', CATEGORIA_CONFLICTO), 1, 0),
             c_telef      = ifelse(grepl('14..*COMPRA', CATEGORIA_CONFLICTO), 1, 0),
             c_medioamb   = ifelse(grepl('15..*MEDIO', CATEGORIA_CONFLICTO), 1, 0)) %>% 
      mutate(conflicto = case_when(
        grepl('1..*FAMILIARES', CATEGORIA_CONFLICTO) ~ 'casos_fam',
        grepl('2..*PRESTACION DE', CATEGORIA_CONFLICTO) ~ 'casos_sp',
        grepl('3..*VECINOS', CATEGORIA_CONFLICTO) ~ 'casos_vecinos',
        grepl('4..*CASA', CATEGORIA_CONFLICTO) ~ 'casos_casa',
        grepl('5..*SALUD', CATEGORIA_CONFLICTO) ~ 'casos_sp_salud',
        grepl('6..*EMPLEADOR', CATEGORIA_CONFLICTO) ~ 'casos_laboral',
        grepl('7..*EDUCACI', CATEGORIA_CONFLICTO) ~ 'casos_educacion',
        grepl('8..*DEUDAS', CATEGORIA_CONFLICTO) ~ 'casos_deudas',
        grepl('9..*DELITOS', CATEGORIA_CONFLICTO) ~ 'casos_delitos',
        grepl('10..*TRATO DISCRIMINATORIO', CATEGORIA_CONFLICTO) ~ 'casos_discrim',
        grepl('11..*EL ORDEN PUBLICO O CONFLICTO', CATEGORIA_CONFLICTO) ~ 'casos_ordenpub',
        grepl('12..*ESTADO', CATEGORIA_CONFLICTO) ~ 'casos_estado',
        grepl('13..*TENENCIA', CATEGORIA_CONFLICTO) ~ 'casos_tierras',
        grepl('14..*COMPRA', CATEGORIA_CONFLICTO) ~ 'casos_telef',
        grepl('15..*MEDIO', CATEGORIA_CONFLICTO) ~ 'casos_medioamb'
      )) %>% 
      mutate(conflicto = ifelse(is.na(conflicto), "otros", conflicto))
        
    
    # 1.4.7. Nuevo ID para filtrar duplicados
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(STR_ID_FILTER = gsub(" ", "", paste0(GRUPO_REGISTRO, STR_ID_REGISTRO))) %>% 
      mutate(STR_ID_FILTER = case_when(
        GRUPO_REGISTRO == "VISITAS" ~ paste0(STR_ID_FILTER, ENTIDAD_RECEPCION),
        TRUE ~ STR_ID_FILTER
      )) %>% 
      mutate(STR_ID_FILTER = gsub(" ", "", STR_ID_FILTER))
    
    
    # 1.4.8. Edad
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(EDAD = as.numeric(EDAD))
    
    
    # 1.4.9. Filtering by tipo presencial
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      filter(TIPO_CENTRO_SERVICIO == "PRESENCIAL")
    
    
    # 1.4.10. Genero
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(GENERO_PERSONA = case_when(
        GENERO_PERSONA == "HOMBRE" ~ "MASCULINO",
        GENERO_PERSONA == "MUJER" ~ "FEMENINO",
        GENERO_PERSONA == "NO RESPONDE" |  GENERO_PERSONA == "-" ~ "NO REPORTADO",
        TRUE ~ GENERO_PERSONA
      ))
    
    # 1.4.n. Return
    #-------------------------------------------------------------------------------
    return(datain)

    
  } else if (data_type == "HOM_INTERNA") {
    
    
    #-------------------------------------------------------------------------------
    # 1.5. Base de Homicidios Interna OAIEE
    #-------------------------------------------------------------------------------
    
    # 1.5.1. Renaming variables
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      dplyr::rename(ANIO  = AÑO,
                    RANGO_DEL_DIA = FRANJA,
                    LOCALIDAD = Localidad,
                    COD_LOCALIDAD = No..Localidad,
                    ARMA_EMPLEADA = TIPO.DE.ARMA,
                    TIPO_VIOLENCIA = TIPO.DE.VIOLENCIA,
                    modalidad = MODALIDAD,
                    NDIA = DIA.SEMANA)
      
    
    # 1.5.2. Date variables
    #-------------------------------------------------------------------------------
    
    # Data variables as numeric
    datain = datain %>% 
      mutate(FECHA = as.Date(FECHA, origin = "1899-12-30")) %>% 
      mutate(ANIO = as.numeric(ANIO),
             MES  = as.numeric(month(FECHA)),
             DIA  = as.numeric(DIA))
    
    # Month name
    datain = datain %>% 
      mutate(NMES = case_when(
        MES ==  1 ~ "Enero",
        MES ==  2 ~ "Febrero",
        MES ==  3 ~ "Marzo",
        MES ==  4 ~ "Abril",
        MES ==  5 ~ "Mayo",
        MES ==  6 ~ "Junio",
        MES ==  7 ~ "Julio",
        MES ==  8 ~ "Agosto",
        MES ==  9 ~ "Septiembre",
        MES == 10 ~ "Octubre",
        MES == 11 ~ "Noviembre",
        MES == 12 ~ "Diciembre"
      ))
    
    
    # 1.5.3. Modifying variables
    #-------------------------------------------------------------------------------
    
    # Localidad
    datain = datain %>% 
      mutate(LOCALIDAD = str_split_fixed(LOCALIDAD, ". ", 2)[,2],
             COD_LOCALIDAD = as.numeric(COD_LOCALIDAD))
    
    # Rango del dia
    datain = datain %>% 
      mutate(RANGO_DEL_DIA = case_when(
        RANGO_DEL_DIA == "1. Madrugada" ~ "MADRUGADA",
        RANGO_DEL_DIA == "2. Mañana"    ~ "MAÑANA",
        RANGO_DEL_DIA == "3. Tarde"     ~ "TARDE",
        RANGO_DEL_DIA == "4. Noche"     ~ "NOCHE",
      ))
    
    
    
    # 1.5.2. Correcting typos
    #-------------------------------------------------------------------------------
    
    # Localidad
    datain = datain %>% 
      mutate(LOCALIDAD = ifelse(LOCALIDAD == "-", 
                                "SIN LOCALIZACION", LOCALIDAD))
    
    datain$LOCALIDAD[datain$LOCALIDAD == "ANTONIO NARI?O"] = "ANTONIO NARIÑO"
    
    # Rango del Dia
    datain = datain %>% 
      mutate(RANGO_DEL_DIA = ifelse(RANGO_DEL_DIA == "MA?ANA", "MAÑANA", RANGO_DEL_DIA))
    
    
    # Tipo de incidente
    tip_inc_cod = unique(as.numeric(datain$TIPO_INCIDENTE))
    
    if (934 %in% tip_inc_cod){
      # Rinias
      datain$DESC_TIPO_INCIDENTE[datain$DESC_TIPO_INCIDENTE == "RI?A"] = "RIÑA"
    }
    
    
    # 1.2.4. Numero de la semana
    #-------------------------------------------------------------------------------
    datain = datain %>% 
      mutate(SEMANA_ANIO = lubridate::isoweek(FECHA)) 
    
    
    # 1.2.n. Return
    #-------------------------------------------------------------------------------
    return(datain)
    
    
  }
  
}


#===============================================================================
# 2. n_week
#===============================================================================
n_week <- function(dates, wk_start = 1) {
  new <- lubridate::floor_date(dates, 'week', week_start = wk_start)
  match(new, unique(new))
}


#===============================================================================
# 3. col_func
#===============================================================================
col_func = colorRampPalette(c(palette[1], palette[2], "darkgrey", palette[3], palette[4]))



#===============================================================================
# 4. form_export
#===============================================================================

form_simp_exp_loc = function(datain, dif_cols, 
                         sheet_name, export_name,
                         loc){
  
  # Create a new workbook
  wb = openxlsx::createWorkbook(paste0("Balance Loc. ", str_to_title(loc)))
  
  # Add a worksheets
  openxlsx::addWorksheet(wb, sheet_name, gridLines = T)
  
  # write data to worksheet 1
  openxlsx::writeData(wb, sheet = sheet_name, table, rowNames = F)
  
  # Style for headers
  headerStyle = openxlsx::createStyle(
    fontName = "arial", fontSize = 11, fontColour = "black", 
    textDecoration = "bold",
    halign = "center", fgFill = "#808080", 
    border = "TopBottomLeftRight", borderColour = "black"
  )
  
  
  # Style for body
  bodyStyle = openxlsx::createStyle(
    border = "TopBottomLeftRight", 
    halign = "center", 
    fontName = "arial", fontSize = 11,
    borderColour = "black"
  )
  
  
  # Percentage style
  perStyle = openxlsx::createStyle(
    border = "TopBottomLeftRight", 
    halign = "center", 
    fontName = "arial", fontSize = 11,
    borderColour = "black",
    numFmt = "PERCENTAGE"
  )
  
  # Conditional formatting
  
  # Negative
  conditionalFormatting(wb, sheet_name,
                        cols = (ncol(table)-(dif_cols*2-1)) : ncol(table),
                        rows = 2:nrow(table), 
                        rule = ">0", style = negStyle
  )
  
  # Positive
  conditionalFormatting(wb, sheet_name,
                        cols = (ncol(table)-(dif_cols*2-1)) : ncol(table),
                        rows = 2:nrow(table), 
                        rule = "<0", style = posStyle
  )
  
  # Neutral
  conditionalFormatting(wb, sheet_name,
                        cols = (ncol(table)-(dif_cols*2-1)) : ncol(table),
                        rows = 2:nrow(table), 
                        rule = "==0", style = neuStyle
  )
  
  
  # Adding styles
  openxlsx::addStyle(wb, sheet = sheet_name, headerStyle, rows = 1, cols = 1:ncol(table), 
                     gridExpand = TRUE)
  openxlsx::addStyle(wb, sheet = 1, bodyStyle, rows = 1:nrow(table)+1, cols = 1:ncol(table), 
                     gridExpand = TRUE)
  openxlsx::addStyle(wb, sheet = 1, perStyle, rows = 1:nrow(table)+1, 
                     cols = rev(seq((ncol(table)-(dif_cols*2-1))+1, ncol(table), 2)), 
                     gridExpand = TRUE)
  
  
  # Setting col widths
  openxlsx::setColWidths(wb, 1, cols = 1, widths = 28) ## set column width for row names column
  openxlsx::setColWidths(wb, 1, cols = 2:ncol(table), 
                         widths = 15) ## set column width for row names column
  
  # Saving
  openxlsx::saveWorkbook(wb, export_name, overwrite = TRUE)
  
  
}


