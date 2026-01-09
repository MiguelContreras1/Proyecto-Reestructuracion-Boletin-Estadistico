#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
# Datos para Priorización SC 2023
# Processing Script
# Author:          Juan Martín Londoño Zuluaga
# Creation Date:   06/05/2022
# Update Date:     05/07/2023
# R Version:       4.2.3.
# Secretaria de Seguridad, Justicia y Convivencia de la Alcaldia Mayor de Bogota
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~


#------------------------------------------------------
# Packages, functions, wd and cleaning
#------------------------------------------------------

# Checking the packages
list.of.packages <- c("tidyverse", "data.table", "lubridate", "Hmisc", "openxlsx", "reshape2",
                      "janitor")
new.packages <- list.of.packages[!(list.of.packages %in% installed.packages()[,"Package"])]
if(length(new.packages)) install.packages(new.packages)

library(tidyverse)
library(data.table)
library(lubridate)
library(Hmisc)        # Statistics package
library(openxlsx)
library(xlsx)         # Export in excel
library(ggplot2)

# Cleaning the environment
rm(list=ls())

# Setting the wd
general_path <- "C:/Users/MIGUE/OneDrive/Documentos/SCJ/Boletines_mensuales/Codigo_R_Boletines"
setwd(general_path)

getwd()

datain_path = "C:/Users/MIGUE/OneDrive/Documentos/SCJ/Boletines_mensuales/Noviembre_2025/Bases/"

source("C:/Users/MIGUE/OneDrive/Documentos/SCJ/Boletines_mensuales/Biblioteca/bibliotheca.R")


#======================================================
# 0. Securita
#======================================================

# 0.1 Variables
#---------------------------------

# General Boolean variables
export_results = T            # True to generate an excel with the results, false if don't
export_data = T               # True to export the results
count = F                     # True if needed to count, False if needed to sum
read_data = T                 # True to read the data
focus_modalidad = T


# Date variables
# dia = day(Sys.Date())
# mes = month(Sys.Date())
# anio = year(Sys.Date())

dia = 30
mes = 11
anio = 2025


# Geographic Variables
localidades = c("CIUDAD BOLIVAR", "BOSA", "KENNEDY", "ENGATIVA")   # Localidad to be filtered, if needed


# Focus variables
focus_sc = F                  # True if a focus on a special sector catastral is needed
focus_upz = F                 # True if a focus on a special upz is needed
focus_month = T               # True if a focus on a special month is needed
amor_y_amistad = F            # True if a focus on amor y amistad is needed
xmas = F                      # True if a focus on Christmas - Navidad is needed
newyear = F                   # True if a focus on New Year - Anio Nuevo is needed
focus_women = F               # True if a focus on Women Data
focus_hecho = T               # True if a focus on a particular hecho



# Delitos de Alto Impacto
hechos_complete = c("HOMICIDIOS", "EXTORSION", "LESIONES PERSONALES", 
                    "HURTO AUTOMOTORES", "HURTO MOTOCICLETAS",
                    "HURTO A PERSONAS", "HURTO A RESIDENCIAS", "HURTO A COMERCIO",
                    "DELITOS SEXUALES", "VIOLENCIA INTRAFAMILIAR",
                    "HURTO DE CELULARES", "HURTO DE BICICLETAS")

hechos = c("HOMICIDIOS", "EXTORSION", "LESIONES PERSONALES", 
           "HURTO AUTOMOTORES", "HURTO MOTOCICLETAS",
           "HURTO A PERSONAS", "HURTO A RESIDENCIAS", "HURTO A COMERCIO",
           "DELITOS SEXUALES", "VIOLENCIA INTRAFAMILIAR")


hechos_focus = NA

# NUSE: Incidentes de interes
incidentes = c(922, 932, 934, 969, 911)

# Rinas: 934, SPA: 922, Maltrato: 611, Ruido: 932
# Porte de Armas: 969, Disparos: 911


# SICAS: Conflictividas de interes
conflictos = c("1.3. CUENTA DE ALIMENTOS, CUSTODIA, PATRIA POTESTAD, VISITAS",
               "1.6. VIOLENCIA INTRAFAMILIAR",
               "4.4. ARRENDAMIENTO",
               "12.2. NEGACION EN OBTENCION DE DOCUMENTOS O EN LA REALIZACION DE TRAMITES O PROCESOS ANTE EL ESTADO",
               "9.1. RELACIONADOS CON BIENES, DINERO(ROBO/HURTO, ESTAFAS, ABUSO DE CONFIANZA, FRAUDE INFORMATICOS, DA?OS EN BIENES)",
               "8.1. DEUDAS CON OTRAS PERSONAS (LETRAS DE CAMBIO, PAGARE, OTRO SI)")

# Days of the week in spanish
wdays = c("lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo")

# Age Range (Rango de Edad)
r_edad = c("0 - 4 AÑOS", "5 - 9 AÑOS", "10 - 14 AÑOS", "15 - 19 AÑOS", "20 - 24 AÑOS",
           "25 - 29 AÑOS", "30 - 34 AÑOS", "35 - 39 AÑOS", "40 - 44 AÑOS", "45 - 49 AÑOS",
           "50 - 54 AÑOS", "55 - 59 AÑOS", "60 - 64 AÑOS", "65 - 69 AÑOS", "70 - 74 AÑOS",
           "75 - 79 AÑOS", "80 - 84 AÑOS", "85 - 89 AÑOS", "90 - 94 AÑOS", "95 - 99 AÑOS",
           "100 - 104 AÑOS", "105 - 109 AÑOS", "110 - 114 AÑOS", "115 - 119 AÑOS")

# Months of the year in spanish
meses = c("Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", 
          "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre")

# Palette
palette = c("#B6004C", "#DF396B", "#439abc", "#0076a2")

# Time of Execution
start.time = Sys.time()


# 0.2. Transformation of variables
#---------------------------------
localidades = toupper(localidades)
mes = mes + 1

# 0.4. Formatting years for tidyverse pipelines use
#---------------------------------
sym_anio = sym(as.character(anio))      # Symbolic year for tidyverse pipelines 
sym_prev_1 = sym(as.character(anio-1))  # Symbolic year - 1 for tidyverse pipelines 
sym_prev_2 = sym(as.character(anio-2))  # Symbolic year - 2 for tidyverse pipelines 
sym_prev_3 = sym(as.character(anio-3))  # Symbolic year - 3 for tidyverse pipelines 
sym_prev_4 = sym(as.character(anio-4))  # Symbolic year - 4 for tidyverse pipelines 



#===============================================================================
# 1. Input
#===============================================================================

writeLines(paste0(
  "============================================================", "\n",
  "Preprocessing Data.", "\n",
  "============================================================", "\n"
))

#-------------------------------------------------------------------------------
# 1.1. SIEDCO
#-------------------------------------------------------------------------------

# 1.1.1. Input
#-------------------------------------------------------------------------------

names = file.info(list.files(paste0(datain_path, "SIEDCO/"), full.names = T))
siedco = readRDS(rownames(names)[which.max(names$mtime)])


# 1.1.2. Preprocessing
#-------------------------------------------------------------------------------

siedco = datransform(datain = siedco, data_type = "SIEDCO")

siedco = siedco %>% 
  mutate(RANGO_VITAL2 = case_when(
    EDAD_PERSONA <=  5 ~ "PRIMERA INFANCIA",
    EDAD_PERSONA >=  6 & EDAD_PERSONA <  12 ~ "INFANCIA",
    EDAD_PERSONA >= 12 & EDAD_PERSONA <  18 ~ "ADOLESCENCIA",
    EDAD_PERSONA >= 18 & EDAD_PERSONA <  60 ~ "ADULTEZ",
    EDAD_PERSONA >= 60 ~ "VEJEZ",
    TRUE ~ "NO REPORTADO"
  )) %>% 
  mutate(RANGO_VITAL2 = case_when(
    (HECHO == "HURTO AUTOMOTORES" & 
       (RANGO_VITAL2 == "PRIMERA INFANCIA") | (RANGO_VITAL2 == "INFANCIA")) ~ "NO REPORTADO",
    (HECHO == "HURTO MOTOCICLETAS" & 
       (RANGO_VITAL2 == "PRIMERA INFANCIA") | (RANGO_VITAL2 == "INFANCIA")) ~ "NO REPORTADO",
    TRUE ~ RANGO_VITAL2
  ))

cutoff_date_siedco = max(siedco$FECHA_HECHO)


# 1.2.1.10. Filtering the data set
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
if (mes == 1){
  siedco = siedco %>% 
    filter(HECHO %in% hechos) %>% 
    filter((ANIO >= anio - 2 & ANIO <= anio - 1))
  
  var_anio = sym(as.character(anio-1)) 
  var_prev_anio = sym(as.character(anio-2))
  
} else {
  siedco = siedco %>% 
    filter(HECHO %in% hechos) %>% 
    filter((ANIO == anio - 1) | (ANIO == anio & MES < mes))
  
  var_anio = sym(as.character(anio)) 
  var_prev_anio = sym(as.character(anio-1))
}




#-------------------------------------------------------------------------------
# 1.2. NUSE
#-------------------------------------------------------------------------------

# 1.2.1. Input
#-------------------------------------------------------------------------------

names = file.info(list.files(paste0(datain_path, "NUSE/"), full.names = T))
nuse = readRDS(rownames(names)[which.max(names$mtime)])

print(class(nuse))     # ¿Es data.table o data.frame?
str(nuse)             # ¿Qué columnas?

#-------------------------------------------------------------------------------
# 1.2.2. Preprocessing
#-------------------------------------------------------------------------------

nuse = datransform(datain = nuse, data_type = "NUSE") 

cutoff_date_nuse = max(nuse$FECHA)


# 1.2.2.2. Filtering the data set
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
if (mes == 1){
  nuse = nuse %>% 
    filter(TIPO_INCIDENTE %in% incidentes) %>% 
    filter((ANIO >= anio - 2 & ANIO <= anio - 1))
  
  var_anio = sym(as.character(anio-1)) 
  var_prev_anio = sym(as.character(anio-2))
  
} else {
  nuse = nuse %>% 
    filter(TIPO_INCIDENTE %in% incidentes) %>% 
    filter((ANIO == anio - 1) | (ANIO == anio & MES < mes))
  
  var_anio = sym(as.character(anio)) 
  var_prev_anio = sym(as.character(anio-1))
}



#-------------------------------------------------------------------------------
# 1.3. RNMC
#-------------------------------------------------------------------------------

# 1.3.1. Input
#-------------------------------------------------------------------------------

names = file.info(list.files(paste0(datain_path, "RNMC/"), full.names = T))
rnmc = readRDS(rownames(names)[which.max(names$mtime)])


#-------------------------------------------------------------------------------
# 1.3.2. Preprocessing
#-------------------------------------------------------------------------------

rnmc = datransform(datain = rnmc, data_type = "RNMC")

cutoff_date_rnmc = max(rnmc$FECHA)


# 1.3.2.2. Filtering the data set
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
if (mes == 1){
  rnmc = rnmc %>% 
    filter((ANIO >= anio - 2 & ANIO <= anio - 1))
  
  var_anio = sym(as.character(anio-1)) 
  var_prev_anio = sym(as.character(anio-2))
  
} else {
  rnmc = rnmc %>% 
    filter((ANIO == anio - 1) | (ANIO == anio & MES < mes))
  
  var_anio = sym(as.character(anio)) 
  var_prev_anio = sym(as.character(anio-1))
}


#-------------------------------------------------------------------------------
# 1.4. SICAS
#-------------------------------------------------------------------------------

# 1.4.1. Input
#-------------------------------------------------------------------------------

names = file.info(list.files(paste0(datain_path, "SICAS/"), full.names = T))
sicas = readRDS(rownames(names)[which.max(names$mtime)])


#-------------------------------------------------------------------------------
# 1.4.2. Preprocessing
#-------------------------------------------------------------------------------

sicas = datransform(datain = sicas, data_type = "SICAS")

cutoff_date_sicas = max(sicas$FECHA_REGISTRO)


# 1.4.2.2. Filtering the data set
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
if (mes == 1){
  sicas = sicas %>% 
    filter((ANIO >= anio - 2 & ANIO <= anio - 1))
  
  var_anio = sym(as.character(anio-1)) 
  var_prev_anio = sym(as.character(anio-2))
  
} else {
  sicas = sicas %>% 
    filter((ANIO == anio - 1) | (ANIO == anio & MES < mes))
  
  var_anio = sym(as.character(anio)) 
  var_prev_anio = sym(as.character(anio-1))
}




#-------------------------------------------------------------------------------
# 1.5. Demographics - Bogota
#-------------------------------------------------------------------------------

# 1.5.1. Total Population
#-------------------------------------------------------------------------------
pop = openxlsx::read.xlsx(paste0(datain_path, 
                                 "Demographics/DCD-area-proypoblacion-Mun-2005-2019.xlsx"),
                          startRow = 12)

df_temp = openxlsx::read.xlsx(paste0(datain_path, 
                                     "Demographics/DCD-area-proypoblacion-Mun-2020-2035-ActPostCOVID-19.xlsx"),
                              startRow = 8)

pop_bog = plyr::rbind.fill(pop, df_temp)


# 1.5.2. Preprocessing
#-------------------------------------------------------------------------------

# 1.5.2.1. Filtering
#---------------------------------------
pop_bog = pop_bog %>% 
  filter(`ÁREA.GEOGRÁFICA` == "Total") %>% 
  filter(MPIO == 11001) %>% 
  select(DPMP, MPIO, `ÁREA.GEOGRÁFICA`, AÑO, `Población`) %>% 
  group_by(AÑO) %>% 
  dplyr::summarise(pop = sum(`Población`)) %>% 
  dplyr::rename(ANIO = AÑO) 



# 1.5.2. Rango Edad
#-------------------------------------------------------------------------------
process_demo = F

if (process_demo == T){
  
  pop = openxlsx::read.xlsx(paste0(datain_path, 
                                   "Demographics/DCD-area-sexo-edad-proypoblacion-Mun-2005-2019.xlsx"),
                            startRow = 12)
  
  df_temp = openxlsx::read.xlsx(paste0(datain_path, 
                                       "Demographics/DCD-area-sexo-edad-proypoblacion-Mun-2020-2035-ActPostCOVID-19.xlsx"),
                                startRow = 9)
  
  loc_redad = plyr::rbind.fill(pop, df_temp)
  
  
  # 1.5.2.1. Preprocessing
  #-------------------------------------------------------------------------------
  
  
  
  # 1.5.2.2. Rango vital Variable
  #---------------------------------
  
  loc_redad = loc_redad %>% 
    dplyr::rename(ANIO = AÑO) %>% 
    mutate(ANIO           = as.numeric(ANIO),) %>% 
    filter(`ÁREA.GEOGRÁFICA` == "Total") %>% 
    filter(MPIO == 11001) %>% 
    select(-c(`ÁREA.GEOGRÁFICA`)) %>% 
    gather("dem_var", "pop", -c(ANIO)) %>% 
    filter(grepl("Total", dem_var) & dem_var != "Total.Hombres" & dem_var != "Total.Mujeres" &
             dem_var != "Total.General" & dem_var != "Total")
  
  loc_redad = loc_redad %>% 
    mutate(edad = as.numeric(gsub("\\D", "", dem_var))) %>% 
    mutate(RANGO_VITAL = case_when(
      edad <=  5 ~ "PRIMERA INFANCIA",
      edad >=  6 & edad <  12 ~ "INFANCIA",
      edad >= 12 & edad <  18 ~ "ADOLESCENCIA",
      edad >= 18 & edad <  60 ~ "ADULTEZ",
      edad >= 60 ~ "VEJEZ"
    )) %>% 
    mutate(pop = as.numeric(pop))
  
  test = loc_redad %>% 
    filter(is.na(RANGO_VITAL))
  
  openxlsx::write.xlsx(loc_redad, "dataout/bog_redad.xlsx")
  
} else {
  
  loc_redad = openxlsx::read.xlsx("C:/Users/MIGUE/OneDrive/Documentos/SCJ/Boletines_mensuales/Julio_2025/Bases/Demographics/bog_redad.xlsx")
  
}



#-------------------------------------------------------------------------------
# 1.4. Demographics - Localidades
#-------------------------------------------------------------------------------

# Population demographics
pop_loc = openxlsx::read.xlsx(paste0(datain_path, "/Demographics/", "Estimaciones Poblacion 2018-2024.xlsx"),
                              sheet = "Localidades", startRow = 10)


# Age range demographics
loc_edad = openxlsx::read.xlsx(paste0(datain_path, "Demographics/", "Estimaciones Poblacion 2018-2024.xlsx"),
                               sheet = "Localidades", startRow = 12)



# 1.4.2. Preprocessing
#----------------------------------------

# 1.4.2.1. Filtering
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

pop_loc = pop_loc %>%
  filter(AREA == "Total") %>%
  select(COD_LOC, AÑO, TOTAL) %>%
  mutate(COD_LOC = as.numeric(COD_LOC)) %>%
  dplyr::rename(COD_LOCALIDAD = COD_LOC,
                ANIO = AÑO,
                pop  = TOTAL)


# 1.4.2.2.Localidad By Age Population Database
#---------------------------------

# pop_loc_edad = loc_edad %>% 
#   dplyr::rename(ANIO = AÑO,
#                 COD_LOCALIDAD = COD_LOC,
#                 LOCALIDAD = NOM_LOC) %>% 
#   mutate(ANIO           = as.numeric(ANIO),
#          COD_LOCALIDAD  = as.numeric(COD_LOCALIDAD)) %>% 
#   filter(AREA     == "Total") %>% 
#   select(-c(AREA)) %>% 
#   gather("dem_var", "pop", -c(COD_LOCALIDAD, LOCALIDAD, ANIO)) %>% 
#   filter(grepl("Total", dem_var) & dem_var != "Total.Hombres" & dem_var != "Total.Mujeres")


# 1.4.2.3. Rango vital Variable
#---------------------------------

# loc_redad = loc_edad %>% 
#   dplyr::rename(ANIO = AÑO,
#                 COD_LOCALIDAD = COD_LOC,
#                 LOCALIDAD = NOM_LOC) %>% 
#   mutate(ANIO           = as.numeric(ANIO),
#          COD_LOCALIDAD  = as.numeric(COD_LOCALIDAD)) %>% 
#   filter(AREA     == "Total") %>% 
#   select(-c(AREA)) %>% 
#   gather("dem_var", "pop", -c(COD_LOCALIDAD, LOCALIDAD, ANIO)) %>% 
#   filter(grepl("Total", dem_var) & dem_var != "Total.Hombres" & dem_var != "Total.Mujeres")
# 
# loc_redad = loc_redad %>% 
#   mutate(edad = as.numeric(gsub("\\D", "", dem_var))) %>% 
#   mutate(RANGO_VITAL = case_when(
#     edad <=  5 ~ "PRIMERA INFANCIA",
#     edad >=  6 & edad <  12 ~ "INFANCIA",
#     edad >= 12 & edad <  18 ~ "ADOLESCENCIA",
#     edad >= 18 & edad <  60 ~ "ADULTEZ",
#     edad >= 60 ~ "VEJEZ"
#   )) %>% 
#   select(COD_LOCALIDAD, LOCALIDAD, ANIO, RANGO_VITAL, pop)
# 

# 1.4.2.3.Localidad By Sex
#---------------------------------

# pop_loc_sex = loc_edad %>% 
#   dplyr::rename(ANIO = AÑO,
#                 COD_LOCALIDAD = COD_LOC,
#                 LOCALIDAD = NOM_LOC) %>% 
#   mutate(ANIO           = as.numeric(ANIO),
#          COD_LOCALIDAD  = as.numeric(COD_LOCALIDAD)) %>% 
#   filter(AREA     == "Total") %>% 
#   select(-c(AREA)) %>% 
#   gather("dem_var", "pop", -c(COD_LOCALIDAD, LOCALIDAD, ANIO)) %>% 
#   filter(dem_var == "TOTAL.HOMBRES" | dem_var == "TOTAL.MUJERES") %>% 
#   mutate(SEXO = ifelse(dem_var == "TOTAL.HOMBRES", "MASCULINO", "FEMENINO"))
# 

writeLines(paste0(
  "============================================================", "\n",
  "Cortes de los Datos:", "\n",
  "SIEDCO cutoff: \t", cutoff_date_siedco, "\n",
  "NUSE cutoff:   \t", cutoff_date_nuse,   "\n",
  "RNMC cutoff:   \t", cutoff_date_rnmc,   "\n",
  "SICAS cutoff:  \t", cutoff_date_sicas,  "\n",
  "============================================================", "\n"
))





#===============================================================================
# 2. SIEDCO
#===============================================================================

#-------------------------------------------------------------------------------
# 2.1. Calculation of main variables
#-------------------------------------------------------------------------------


# 2.1.1. Casos
#-------------------------------------------------------------------------------

# 2.1.1.1. Total Casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = siedco %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(variable = "total") %>% 
  mutate(area = "BOGOTA")

table_loc = siedco %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, LOCALIDAD) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(variable = "total") %>% 
  rename(area = LOCALIDAD)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 


# 2.1.1.2.. Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
master = table




# 2.1.2. Rango horario
#-------------------------------------------------------------------------------

# 2.1.2.1. Total casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = siedco %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, RANGO_DEL_DIA, NDIA) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "dia_rango") %>% 
  rename(subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA) 

table_loc = siedco %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, LOCALIDAD, RANGO_DEL_DIA, NDIA) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(variable = "dia_rango") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master = plyr::rbind.fill(master, table)



# 2.1.3. Arma empleada
#-------------------------------------------------------------------------------

# 2.1.3.1. Total casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = siedco %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, ARMA_EMPLEADA) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "arma") %>% 
  rename(subvar1  = ARMA_EMPLEADA) 

table_loc = siedco %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, LOCALIDAD, ARMA_EMPLEADA) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(variable = "arma") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = ARMA_EMPLEADA)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master = plyr::rbind.fill(master, table)



# 2.1.4. Rango Vital
#-------------------------------------------------------------------------------

# 2.1.4.1. Total casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = siedco %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, RANGO_VITAL2) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "rango_vital") %>% 
  rename(subvar1  = RANGO_VITAL2) 

table_loc = siedco %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, LOCALIDAD, RANGO_VITAL2) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(variable = "rango_vital") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = RANGO_VITAL2)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 




# 2.1.4.2. Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

master = plyr::rbind.fill(master, table)




# 2.1.5. Sexo
#-------------------------------------------------------------------------------

table_bog = siedco %>% 
  mutate(SEXO = ifelse(SEXO == "-", "No Reportado", SEXO)) %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, SEXO) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(area = "BOGOTA", COD_LOCALIDAD = "00") %>% 
  mutate(variable = "sexo") %>% 
  rename(subvar1  = SEXO) 

table_loc = siedco %>% 
  mutate(SEXO = ifelse(SEXO == "-", "No Reportado", SEXO)) %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, COD_LOCALIDAD, LOCALIDAD, SEXO) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(variable = "sexo") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = SEXO)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, area, COD_LOCALIDAD) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, area, COD_LOCALIDAD) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master = plyr::rbind.fill(master, table)




# 2.1.6. FDS
#-------------------------------------------------------------------------------

table_bog = siedco %>% 
  mutate(NDIA = str_to_title(NDIA)) %>% 
  mutate(fds = case_when(
    NDIA %in% c("Lunes", "Martes", "Miércoles", "Jueves") ~ "Lunes - Jueves",
    NDIA %in% c("Viernes", "Sábado", "Domingo") ~ "Viernes - Domingo"
  )) %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, fds) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "fds") %>% 
  rename(subvar1  = fds) 

table_loc = siedco %>% 
  mutate(NDIA = str_to_title(NDIA)) %>% 
  mutate(fds = case_when(
    NDIA %in% c("Lunes", "Martes", "Miércoles", "Jueves") ~ "Lunes - Jueves",
    NDIA %in% c("Viernes", "Sábado", "Domingo") ~ "Viernes - Domingo"
  )) %>% 
  filter(HECHO %in% hechos) %>% 
  group_by(ANIO, HECHO, MES, LOCALIDAD, fds) %>% 
  dplyr::summarise(casos = sum(CUENTA_HECHOS)) %>% 
  mutate(variable = "fds") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = fds)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, HECHO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master = plyr::rbind.fill(master, table)

# test = master %>% arrange(ANIO, HECHO, MES, casos, variable, area, temp, subvar1, subvar2)
# test = test[duplicated(test),]


#-------------------------------------------------------------------------------
# 2.2. Preprocessing
#-------------------------------------------------------------------------------


# 2.2.1. Fixing typos
#-------------------------------------------------------------------------------
master_out = master %>% 
  mutate(HECHO = str_to_title(HECHO),
         area = str_to_title(area),
         subvar1 = str_to_title(subvar1),
         subvar2 = str_to_title(subvar2)) %>% 
  mutate(area = case_when(
    area == "Bogota"            ~ "Bogotá",
    area == "Ciudad Bolivar"    ~ "Ciudad Bolívar",
    area == "Engativa"          ~ "Engativá",
    area == "Fontibon"          ~ "Fontibón",
    area == "Los Martires"      ~ "Los Mártires",
    area == "San Cristobal"     ~ "San Cristóbal",
    area == "Usaquen"           ~ "Usaquén",
    area ==  "Sin Localizacion" ~  "Sin Localización",
    TRUE ~ area
  )) %>% 
  mutate(temp = ifelse(temp == "mes", "Mes de referencia", "Año acumulado"))



# 2.2.2. Completing month empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  select(-c(COD_LOCALIDAD)) %>%
  reshape2::dcast(ANIO + HECHO + variable + area + temp + subvar1 + subvar2 ~ MES,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>% 
  gather("MES", "casos", -c(ANIO, HECHO, variable, area, temp, subvar1, subvar2))



# 2.2.3. Filtering empty months yet to come
#-------------------------------------------------------------------------------
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(MES = as.numeric(MES)) %>% 
    filter((ANIO == (anio-1)) | (ANIO == anio & MES < mes))
}



# 2.2.4. Completing localidad empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(ANIO + HECHO + variable + MES + temp + subvar1 + subvar2 ~ area,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>%
  gather("area", "casos", -c(ANIO, HECHO, variable, MES, temp, subvar1, subvar2))



# 2.2.5. Renaming variables
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  dplyr::rename(delito = HECHO) %>% 
  mutate(delito = factor(delito, levels = str_to_title(hechos), ordered = T)) %>% 
  mutate(MES = as.numeric(MES))

# Dropping duplicates
# master_out = master_out[!duplicated(master_out),]



# 2.2.6. Testing
#-------------------------------------------------------------------------------
master_out %>% 
  filter(ANIO == 2025) %>% 
  filter(variable == "total") %>% 
  filter(temp == "Año acumulado") %>% 
  filter(delito == "Homicidios") %>% 
  filter(area == "Bogotá") %>% 
  filter(MES == 12) %>% 
  group_by(ANIO) %>% 
  dplyr::summarise(casos = sum(casos))



# 2.2.7. Rates
#-------------------------------------------------------------------------------

# 2.2.7.1. Total Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
if (mes == 1){
  df_temp_total = pop_bog %>% 
    filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
    mutate(area = "Bogotá", variable = "total") %>% 
    select(ANIO, area, variable, pop)
} else {
  df_temp_total = pop_bog %>% 
    filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
    mutate(area = "Bogotá", variable = "total") %>% 
    select(ANIO, area, variable, pop)
}



# 2.2.7.2. Rango vital Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
if (mes == 1){
  df_temp_rvital = loc_redad %>% 
    filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
    group_by(ANIO, RANGO_VITAL) %>% 
    dplyr::summarise(pop = sum(pop)) %>% 
    mutate(area = "Bogotá", variable = "rango_vital") %>% 
    dplyr::rename(subvar1 = RANGO_VITAL) %>% 
    mutate(subvar1 = str_to_title(subvar1)) %>% 
    select(ANIO, variable, subvar1, area, pop) 
} else {
  df_temp_rvital = loc_redad %>% 
    filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
    group_by(ANIO, RANGO_VITAL) %>% 
    dplyr::summarise(pop = sum(pop)) %>% 
    mutate(area = "Bogotá", variable = "rango_vital") %>% 
    dplyr::rename(subvar1 = RANGO_VITAL) %>% 
    mutate(subvar1 = str_to_title(subvar1)) %>% 
    select(ANIO, variable, subvar1, area, pop)  
  
}



# 2.2.7.2. Localidad Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~


if (mes == 1){
  df_temp_loc = pop_loc %>% 
    filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
    mutate(variable = "total") %>% 
    mutate(area = case_when(
      COD_LOCALIDAD == 1     ~ "Usaquén",
      COD_LOCALIDAD == 2     ~ "Chapinero",
      COD_LOCALIDAD == 3     ~ "Santa Fe",
      COD_LOCALIDAD == 4     ~ "San Cristóbal",
      COD_LOCALIDAD == 5     ~ "Usme",
      COD_LOCALIDAD == 6     ~ "Tunjuelito",
      COD_LOCALIDAD == 7     ~ "Bosa",
      COD_LOCALIDAD == 8     ~ "Kennedy",
      COD_LOCALIDAD == 9     ~ "Fontibón",
      COD_LOCALIDAD == 10    ~ "Engativá",
      COD_LOCALIDAD == 11    ~ "Suba",
      COD_LOCALIDAD == 12    ~ "Barrios Unidos",
      COD_LOCALIDAD == 13    ~ "Teusaquillo",
      COD_LOCALIDAD == 14    ~ "Los Mártires",
      COD_LOCALIDAD == 15    ~ "Antonio Nariño",
      COD_LOCALIDAD == 16    ~ "Puente Aranda",
      COD_LOCALIDAD == 17    ~ "Candelaria",
      COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
      COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
      COD_LOCALIDAD == 20    ~ "Sumapaz",
      COD_LOCALIDAD == 99    ~ "Sin Localización"
    )) %>% 
    select(ANIO, variable, area, pop) 
  
} else {
  df_temp_loc = pop_loc %>% 
    filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
    mutate(variable = "total") %>% 
    mutate(area = case_when(
      COD_LOCALIDAD == 1     ~ "Usaquén",
      COD_LOCALIDAD == 2     ~ "Chapinero",
      COD_LOCALIDAD == 3     ~ "Santa Fe",
      COD_LOCALIDAD == 4     ~ "San Cristóbal",
      COD_LOCALIDAD == 5     ~ "Usme",
      COD_LOCALIDAD == 6     ~ "Tunjuelito",
      COD_LOCALIDAD == 7     ~ "Bosa",
      COD_LOCALIDAD == 8     ~ "Kennedy",
      COD_LOCALIDAD == 9     ~ "Fontibón",
      COD_LOCALIDAD == 10    ~ "Engativá",
      COD_LOCALIDAD == 11    ~ "Suba",
      COD_LOCALIDAD == 12    ~ "Barrios Unidos",
      COD_LOCALIDAD == 13    ~ "Teusaquillo",
      COD_LOCALIDAD == 14    ~ "Los Mártires",
      COD_LOCALIDAD == 15    ~ "Antonio Nariño",
      COD_LOCALIDAD == 16    ~ "Puente Aranda",
      COD_LOCALIDAD == 17    ~ "Candelaria",
      COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
      COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
      COD_LOCALIDAD == 20    ~ "Sumapaz",
      COD_LOCALIDAD == 99    ~ "Sin Localización"
    )) %>% 
    select(ANIO, variable, area, pop) 
  
}

df_temp = plyr::rbind.fill(df_temp_total, df_temp_rvital)
df_temp = plyr::rbind.fill(df_temp, df_temp_loc)

df_temp = df_temp %>% 
  replace(is.na(.), 0)

master_out = merge(master_out, 
                   df_temp,
                   by = c("ANIO", "variable", "subvar1", "area"), all.x = T)

master_out = master_out %>% 
  mutate(tasa = casos/pop*100000) 





# 2.2.8. Long to wide format
#-------------------------------------------------------------------------------
master_out_casos = master_out %>% 
  reshape2::dcast(delito + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
                  value.var = "casos") 

master_out_tasa = master_out %>% 
  reshape2::dcast(delito + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
                  value.var = "tasa") 


master_out = merge(master_out_casos, master_out_tasa, 
                   by = c("delito", "variable", "MES", "temp", "subvar1", "subvar2", "area"),
                   suffixes = c("", "_tasa"))


# Setting to NA those empty months
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(!!var_anio := ifelse(MES >= mes, 999999, !!var_anio))
}

# master_out[master_out$MES >= mes, ]["2024"] = NULL

# Difference and variation variables
master_out = master_out %>% 
  replace(is.na(.), 0) %>% 
  mutate(dif = !!var_anio - !!var_prev_anio,
         var = case_when(
           !!var_prev_anio == 0 & !!var_anio != 0 ~ 1,
           !!var_prev_anio == 0 & !!var_anio == 0 ~ 0,
           !!var_prev_anio != 0 ~ dif/!!var_prev_anio,
           TRUE ~ dif/!!var_prev_anio
         )) %>% 
  mutate(dif := ifelse(MES >= mes, 999999, dif),
         var := ifelse(MES >= mes, 999999, var))




# Codigo Localidad
master_out = master_out %>% 
  mutate(COD_LOCALIDAD = case_when(
    area == "Bogotá"             ~ "00", 
    area == "Usaquén"            ~ "01",
    area == "Chapinero"          ~ "02",
    area == "Santa Fe"           ~ "03",
    area == "San Cristóbal"      ~ "04",
    area == "Usme"               ~ "05",
    area == "Tunjuelito"         ~ "06",
    area == "Bosa"               ~ "07",
    area == "Kennedy"            ~ "08",
    area == "Fontibón"           ~ "09",
    area == "Engativá"           ~ "10",
    area == "Suba"               ~ "11",
    area == "Barrios Unidos"     ~ "12",
    area == "Teusaquillo"        ~ "13",
    area == "Los Mártires"       ~ "14",
    area == "Antonio Nariño"     ~ "15",
    area == "Puente Aranda"      ~ "16",
    area == "Candelaria"         ~ "17",
    area == "Rafael Uribe Uribe" ~ "18",
    area == "Ciudad Bolívar"     ~ "19", 
    area == "Sumapaz"            ~ "20", 
    area == "Sin Localización"   ~ "99", 
  )) %>% 
  mutate(LOCALIDAD = paste0(area, ", Bogotá, Colombia"),
         area_cod = paste0(COD_LOCALIDAD, " - ", area)) %>% 
  select(-c(COD_LOCALIDAD)) %>% 
  mutate(var := round(var*10000, 0),
         !!sym(paste0(anio, "_tasa")) := round(!!sym(paste0(anio, "_tasa"))*10000, 0),
         !!sym(paste0(anio-1, "_tasa")) := round(!!sym(paste0(anio-1, "_tasa"))*10000, 0))

master_out = master_out %>% 
  mutate(NMES = case_when(
    MES == 1  ~ "Enero",
    MES == 2  ~ "Febrero",
    MES == 3  ~ "Marzo",
    MES == 4  ~ "Abril",
    MES == 5  ~ "Mayo",
    MES == 6  ~ "Junio",
    MES == 7  ~ "Julio",
    MES == 8  ~ "Agosto",
    MES == 9  ~ "Septiembre",
    MES == 10 ~ "Octubre",
    MES == 11 ~ "Noviembre",
    MES == 12 ~ "Diciembre",
  ))


master_out = master_out %>% 
  mutate(date_cutoff = cutoff_date_siedco) %>% 
  mutate(days_month = case_when(
    MES %in% c(1, 3, 5, 7, 8, 10, 12) ~ 31,
    MES %in% c(4, 6, 9, 11) ~ 30,
    MES == 2 ~ 29
  )) %>% 
  mutate(delito = as.character(delito)) %>% 
  mutate(delito = case_when(
    delito == "Extorsion" ~ "Extorsión",
    TRUE ~ delito))



sapply(master_out, class)

write.csv(master_out, "dataout/master.csv", row.names = F)


geo_out = master_out %>% 
  filter(variable == "total") %>% 
  mutate(`2024` = ifelse(`2024` == 999999, NA, `2024`),
         `2024_tasa` = ifelse(`2024` == 999999, NA, `2024_tasa`),
         `dif` = ifelse(`2024` == 999999, NA, `dif`),
         `var` = ifelse(`2024` == 999999, NA, `var`),
  ) %>% 
  select(-c(subvar1, subvar2, days_month, NMES))

write.csv(master_out, "dataout/geo_master.csv", row.names = F)


# 2.2.10. Deleting input
#-------------------------------------------------------------------------------
# rm(siedco)
# gc()



#===============================================================================
# 3. NUSE
#===============================================================================


#-------------------------------------------------------------------------------
# 3.1. Calculation of main variables
#-------------------------------------------------------------------------------


# 3.1.1. Casos
#-------------------------------------------------------------------------------

# 2.1.1.1. Total Casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = nuse %>% 
  filter(TIPO_INCIDENTE %in% incidentes) %>% 
  group_by(ANIO, DESC_TIPO_INCIDENTE, MES) %>% 
  dplyr::summarise(casos = n()) %>% 
  mutate(variable = "total") %>% 
  mutate(area = "BOGOTA")

table_loc = nuse %>% 
  filter(TIPO_INCIDENTE %in% incidentes) %>% 
  group_by(ANIO, DESC_TIPO_INCIDENTE, MES, LOCALIDAD) %>% 
  dplyr::summarise(casos = n()) %>% 
  mutate(variable = "total") %>% 
  rename(area = LOCALIDAD)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, DESC_TIPO_INCIDENTE, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, DESC_TIPO_INCIDENTE, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 


# 3.1.1.2.. Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
master_nuse = table


# 3.1.2. Rango horario
#-------------------------------------------------------------------------------

# 3.1.2.1. Total casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = nuse %>% 
  filter(TIPO_INCIDENTE %in% incidentes) %>% 
  group_by(ANIO, DESC_TIPO_INCIDENTE, MES, RANGO_DEL_DIA, NDIA) %>% 
  dplyr::summarise(casos = n()) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "dia_rango") %>% 
  rename(subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA) 

table_loc = nuse %>% 
  filter(TIPO_INCIDENTE %in% incidentes) %>% 
  group_by(ANIO, DESC_TIPO_INCIDENTE, MES, LOCALIDAD, RANGO_DEL_DIA, NDIA) %>% 
  dplyr::summarise(casos = n()) %>% 
  mutate(variable = "dia_rango") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, DESC_TIPO_INCIDENTE, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, DESC_TIPO_INCIDENTE, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master_nuse = plyr::rbind.fill(master_nuse, table)




# 3.1.6. FDS
#-------------------------------------------------------------------------------

table_bog = nuse %>% 
  mutate(NDIA = str_to_title(NDIA)) %>% 
  mutate(fds = case_when(
    NDIA %in% c("Lunes", "Martes", "Miércoles", "Jueves") ~ "Lunes - Jueves",
    NDIA %in% c("Viernes", "Sábado", "Domingo") ~ "Viernes - Domingo"
  )) %>% 
  filter(TIPO_INCIDENTE %in% incidentes) %>% 
  group_by(ANIO, DESC_TIPO_INCIDENTE, MES, fds) %>% 
  dplyr::summarise(casos = n()) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "fds") %>% 
  rename(subvar1  = fds) 

table_loc = nuse %>% 
  mutate(NDIA = str_to_title(NDIA)) %>% 
  mutate(fds = case_when(
    NDIA %in% c("Lunes", "Martes", "Miércoles", "Jueves") ~ "Lunes - Jueves",
    NDIA %in% c("Viernes", "Sábado", "Domingo") ~ "Viernes - Domingo"
  )) %>% 
  filter(TIPO_INCIDENTE %in% incidentes) %>% 
  group_by(ANIO, DESC_TIPO_INCIDENTE, MES, LOCALIDAD, fds) %>% 
  dplyr::summarise(casos = n()) %>% 
  mutate(variable = "fds") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = fds)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, DESC_TIPO_INCIDENTE, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, DESC_TIPO_INCIDENTE, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master_nuse = plyr::rbind.fill(master_nuse, table)

# test = master %>% arrange(ANIO, HECHO, MES, casos, variable, area, temp, subvar1, subvar2)
# test = test[duplicated(test),]




#-------------------------------------------------------------------------------
# 3.2. Preprocessing
#-------------------------------------------------------------------------------


# 3.2.1. Fixing typos
#-------------------------------------------------------------------------------
master_out = master_nuse %>% 
  
  mutate(
    
    DESC_TIPO_INCIDENTE = str_to_title(DESC_TIPO_INCIDENTE),
    
    area = str_to_title(area),
    
    subvar1 = str_to_title(subvar1),
    
    subvar2 = stringr::str_replace_all(subvar2, c(
      
      "lunes" = "Lunes",
      
      "martes" = "Martes",
      
      "miércoles" = "Miércoles",
      
      "jueves" = "Jueves",
      
      "viernes" = "Viernes",
      
      "sábado" = "Sábado",
      
      "domingo" = "Domingo"
      
    ))
    
  ) %>%
  
  mutate(area = case_when(
    area == "Bogota"            ~ "Bogotá",
    area == "Ciudad Bolivar"    ~ "Ciudad Bolívar",
    area == "Engativa"          ~ "Engativá",
    area == "Fontibon"          ~ "Fontibón",
    area == "Los Martires"      ~ "Los Mártires",
    area == "San Cristobal"     ~ "San Cristóbal",
    area == "Usaquen"           ~ "Usaquén",
    area ==  "Sin Localizacion" ~  "Sin Localización",
    TRUE ~ area
  )) %>% 
  mutate(temp = ifelse(temp == "mes", "Mes de referencia", "Año acumulado"))



# 3.2.2. Completing month empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(ANIO + DESC_TIPO_INCIDENTE + variable + area + temp + subvar1 + subvar2 ~ MES,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>% 
  gather("MES", "casos", -c(ANIO, DESC_TIPO_INCIDENTE, variable, area, temp, subvar1, subvar2))



# 3.2.3. Filtering empty months yet to come
#-------------------------------------------------------------------------------
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(MES = as.numeric(MES)) %>% 
    filter((ANIO == (anio-1)) | (ANIO == anio & MES < mes))
}



# 3.2.4. Completing localidad empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(ANIO + DESC_TIPO_INCIDENTE + variable + MES + temp + subvar1 + subvar2 ~ area,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>%
  gather("area", "casos", -c(ANIO, DESC_TIPO_INCIDENTE, variable, MES, temp, subvar1, subvar2))



# 3.2.5. Renaming variables
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  dplyr::rename(t_incidente = DESC_TIPO_INCIDENTE) %>% 
  mutate(MES = as.numeric(MES))

# Dropping duplicates
# master_out = master_out[!duplicated(master_out),]



# 3.2.6. Testing
#-------------------------------------------------------------------------------
master_out %>%
  filter(ANIO == 2023) %>%
  filter(variable == "total") %>%
  filter(temp == "Año acumulado") %>%
  filter(t_incidente == "Riña") %>%
  filter(area == "Bogotá") %>%
  filter(MES == 12) %>%
  group_by(ANIO) %>%
  dplyr::summarise(casos = sum(casos))

nuse %>% 
  filter(DESC_TIPO_INCIDENTE == "RIÑA") %>% 
  filter(ANIO == 2023) %>% 
  group_by(ANIO, DESC_TIPO_INCIDENTE) %>% 
  dplyr::summarise(casos = n())




# 3.2.7. Rates
#-------------------------------------------------------------------------------

# 3.2.7.1. Total Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
if (mes == 1){
  df_temp_total = pop_bog %>% 
    filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
    mutate(area = "Bogotá", variable = "total") %>% 
    select(ANIO, area, variable, pop)
} else {
  df_temp_total = pop_bog %>% 
    filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
    mutate(area = "Bogotá", variable = "total") %>% 
    select(ANIO, area, variable, pop)
}


# 3.2.7.2. Localidad Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~


if (mes == 1){
  df_temp_loc = pop_loc %>% 
    filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
    mutate(variable = "total") %>% 
    mutate(area = case_when(
      COD_LOCALIDAD == 1     ~ "Usaquén",
      COD_LOCALIDAD == 2     ~ "Chapinero",
      COD_LOCALIDAD == 3     ~ "Santa Fe",
      COD_LOCALIDAD == 4     ~ "San Cristóbal",
      COD_LOCALIDAD == 5     ~ "Usme",
      COD_LOCALIDAD == 6     ~ "Tunjuelito",
      COD_LOCALIDAD == 7     ~ "Bosa",
      COD_LOCALIDAD == 8     ~ "Kennedy",
      COD_LOCALIDAD == 9     ~ "Fontibón",
      COD_LOCALIDAD == 10    ~ "Engativá",
      COD_LOCALIDAD == 11    ~ "Suba",
      COD_LOCALIDAD == 12    ~ "Barrios Unidos",
      COD_LOCALIDAD == 13    ~ "Teusaquillo",
      COD_LOCALIDAD == 14    ~ "Los Mártires",
      COD_LOCALIDAD == 15    ~ "Antonio Nariño",
      COD_LOCALIDAD == 16    ~ "Puente Aranda",
      COD_LOCALIDAD == 17    ~ "Candelaria",
      COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
      COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
      COD_LOCALIDAD == 20    ~ "Sumapaz",
      COD_LOCALIDAD == 99    ~ "Sin Localización"
    )) %>% 
    select(ANIO, variable, area, pop) 
  
} else {
  df_temp_loc = pop_loc %>% 
    filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
    mutate(variable = "total") %>% 
    mutate(area = case_when(
      COD_LOCALIDAD == 1     ~ "Usaquén",
      COD_LOCALIDAD == 2     ~ "Chapinero",
      COD_LOCALIDAD == 3     ~ "Santa Fe",
      COD_LOCALIDAD == 4     ~ "San Cristóbal",
      COD_LOCALIDAD == 5     ~ "Usme",
      COD_LOCALIDAD == 6     ~ "Tunjuelito",
      COD_LOCALIDAD == 7     ~ "Bosa",
      COD_LOCALIDAD == 8     ~ "Kennedy",
      COD_LOCALIDAD == 9     ~ "Fontibón",
      COD_LOCALIDAD == 10    ~ "Engativá",
      COD_LOCALIDAD == 11    ~ "Suba",
      COD_LOCALIDAD == 12    ~ "Barrios Unidos",
      COD_LOCALIDAD == 13    ~ "Teusaquillo",
      COD_LOCALIDAD == 14    ~ "Los Mártires",
      COD_LOCALIDAD == 15    ~ "Antonio Nariño",
      COD_LOCALIDAD == 16    ~ "Puente Aranda",
      COD_LOCALIDAD == 17    ~ "Candelaria",
      COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
      COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
      COD_LOCALIDAD == 20    ~ "Sumapaz",
      COD_LOCALIDAD == 99    ~ "Sin Localización"
    )) %>% 
    select(ANIO, variable, area, pop) 
  
}

df_temp = plyr::rbind.fill(df_temp_total, df_temp_loc)

df_temp = df_temp %>% 
  replace(is.na(.), 0)

master_out = merge(master_out, 
                   df_temp,
                   by = c("ANIO", "variable", "area"), all.x = T)

master_out = master_out %>% 
  mutate(tasa = casos/pop*100000) 





# 3.2.8. Long to wide format
#-------------------------------------------------------------------------------
master_out_casos = master_out %>% 
  reshape2::dcast(t_incidente + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
                  value.var = "casos") 

master_out_tasa = master_out %>% 
  reshape2::dcast(t_incidente + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
                  value.var = "tasa") 


master_out = merge(master_out_casos, master_out_tasa, 
                   by = c("t_incidente", "variable", "MES", "temp", "subvar1", "subvar2", "area"),
                   suffixes = c("", "_tasa"))


# Setting to NA those empty months
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(!!var_anio := ifelse(MES >= mes, 999999, !!var_anio))
}

# master_out[master_out$MES >= mes, ]["2024"] = NULL

# Difference and variation variables
master_out = master_out %>% 
  replace(is.na(.), 0) %>% 
  mutate(dif = !!var_anio - !!var_prev_anio,
         var = case_when(
           !!var_prev_anio == 0 & !!var_anio != 0 ~ 1,
           !!var_prev_anio == 0 & !!var_anio == 0 ~ 0,
           !!var_prev_anio != 0 ~ dif/!!var_prev_anio,
           TRUE ~ dif/!!var_prev_anio
         )) %>% 
  mutate(dif := ifelse(MES >= mes, 999999, dif),
         var := ifelse(MES >= mes, 999999, var))




# Codigo Localidad
master_out = master_out %>% 
  mutate(COD_LOCALIDAD = case_when(
    area == "Bogotá"             ~ "00", 
    area == "Usaquén"            ~ "01",
    area == "Chapinero"          ~ "02",
    area == "Santa Fe"           ~ "03",
    area == "San Cristóbal"      ~ "04",
    area == "Usme"               ~ "05",
    area == "Tunjuelito"         ~ "06",
    area == "Bosa"               ~ "07",
    area == "Kennedy"            ~ "08",
    area == "Fontibón"           ~ "09",
    area == "Engativá"           ~ "10",
    area == "Suba"               ~ "11",
    area == "Barrios Unidos"     ~ "12",
    area == "Teusaquillo"        ~ "13",
    area == "Los Mártires"       ~ "14",
    area == "Antonio Nariño"     ~ "15",
    area == "Puente Aranda"      ~ "16",
    area == "Candelaria"         ~ "17",
    area == "Rafael Uribe Uribe" ~ "18",
    area == "Ciudad Bolívar"     ~ "19", 
    area == "Sumapaz"            ~ "20", 
    area == "Sin Localización"   ~ "99", 
  )) %>% 
  mutate(LOCALIDAD = paste0(area, ", Bogotá, Colombia"),
         area_cod = paste0(COD_LOCALIDAD, " - ", area)) %>% 
  select(-c(COD_LOCALIDAD)) %>% 
  mutate(var := round(var*10000, 0),
         !!sym(paste0(anio, "_tasa")) := round(!!sym(paste0(anio, "_tasa"))*10000, 0),
         !!sym(paste0(anio-1, "_tasa")) := round(!!sym(paste0(anio-1, "_tasa"))*10000, 0))

master_out = master_out %>% 
  mutate(NMES = case_when(
    MES == 1  ~ "Enero",
    MES == 2  ~ "Febrero",
    MES == 3  ~ "Marzo",
    MES == 4  ~ "Abril",
    MES == 5  ~ "Mayo",
    MES == 6  ~ "Junio",
    MES == 7  ~ "Julio",
    MES == 8  ~ "Agosto",
    MES == 9  ~ "Septiembre",
    MES == 10 ~ "Octubre",
    MES == 11 ~ "Noviembre",
    MES == 12 ~ "Diciembre",
  ))


master_out = master_out %>% 
  mutate(date_cutoff = cutoff_date_nuse) %>% 
  mutate(days_month = case_when(
    MES %in% c(1, 3, 5, 7, 8, 10, 12) ~ 31,
    MES %in% c(4, 6, 9, 11) ~ 30,
    MES == 2 ~ 29
  )) %>% 
  mutate(t_incidente = as.character(t_incidente)) %>% 
  mutate(t_incidente = case_when(
    t_incidente == "Narcoticos" ~ "Narcóticos",
    TRUE ~ t_incidente))




sapply(master_out, class)

write.csv(master_out, "dataout/master_nuse.csv", row.names = F)


geo_out = master_out %>% 
  filter(variable == "total") %>% 
  mutate(`2024` = ifelse(`2024` == 999999, NA, `2024`),
         `2024_tasa` = ifelse(`2024` == 999999, NA, `2024_tasa`),
         `dif` = ifelse(`2024` == 999999, NA, `dif`),
         `var` = ifelse(`2024` == 999999, NA, `var`),
  ) %>% 
  select(-c(subvar1, subvar2, days_month, NMES))

write.csv(master_out, "dataout/geo_master_nuse.csv", row.names = F)



# 3.2.10. Deleting input
#-------------------------------------------------------------------------------
# rm(nuse)
# gc()



#===============================================================================
# 4. RNMC
#===============================================================================


#-------------------------------------------------------------------------------
# 4.1. Calculation of main variables
#-------------------------------------------------------------------------------

# 4.1.1. Casos
#-------------------------------------------------------------------------------

# 4.1.1.1. Total Casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = rnmc %>% 
  group_by(ANIO, TIPO_PRIORIZACION, MES) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(variable = "total") %>% 
  mutate(area = "BOGOTA")

table_loc = rnmc %>% 
  group_by(ANIO, TIPO_PRIORIZACION, MES, LOCALIDAD) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(variable = "total") %>% 
  rename(area = LOCALIDAD)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 


# 4.1.1.2.. Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
master_rnmc = table


# 4.1.2. Rango horario
#-------------------------------------------------------------------------------

# 4.1.2.1. Total casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = rnmc %>% 
  group_by(ANIO, TIPO_PRIORIZACION, MES, RANGO_DEL_DIA, NDIA) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "dia_rango") %>% 
  rename(subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA) 

table_loc = rnmc %>% 
  group_by(ANIO, TIPO_PRIORIZACION, MES, LOCALIDAD, RANGO_DEL_DIA, NDIA) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(variable = "dia_rango") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master_rnmc = plyr::rbind.fill(master_rnmc, table)



# 4.1.4. Rango Vital
#-------------------------------------------------------------------------------

# 4.1.4.1. Total casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = rnmc %>% 
  group_by(ANIO, TIPO_PRIORIZACION, MES, RANGO_VITAL) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "rango_vital") %>% 
  rename(subvar1  = RANGO_VITAL) 

table_loc = rnmc %>% 
  group_by(ANIO, TIPO_PRIORIZACION, MES, LOCALIDAD, RANGO_VITAL) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(variable = "rango_vital") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = RANGO_VITAL)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 




# 4.1.4.2. Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

master_rnmc = plyr::rbind.fill(master_rnmc, table)




# 4.1.6. FDS
#-------------------------------------------------------------------------------

table_bog = rnmc %>% 
  mutate(NDIA = str_to_title(NDIA)) %>% 
  mutate(fds = case_when(
    NDIA %in% c("Lunes", "Martes", "Miércoles", "Jueves") ~ "Lunes - Jueves",
    NDIA %in% c("Viernes", "Sábado", "Domingo") ~ "Viernes - Domingo"
  )) %>% 
  group_by(ANIO, TIPO_PRIORIZACION, MES, fds) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "fds") %>% 
  rename(subvar1  = fds) 

table_loc = rnmc %>% 
  mutate(NDIA = str_to_title(NDIA)) %>% 
  mutate(fds = case_when(
    NDIA %in% c("Lunes", "Martes", "Miércoles", "Jueves") ~ "Lunes - Jueves",
    NDIA %in% c("Viernes", "Sábado", "Domingo") ~ "Viernes - Domingo"
  )) %>% 
  group_by(ANIO, TIPO_PRIORIZACION, MES, LOCALIDAD, fds) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(variable = "fds") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = fds)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master_rnmc = plyr::rbind.fill(master_rnmc, table)

# test = master %>% arrange(ANIO, HECHO, MES, casos, variable, area, temp, subvar1, subvar2)
# test = test[duplicated(test),]




#-------------------------------------------------------------------------------
# 4.2. Preprocessing
#-------------------------------------------------------------------------------


# 4.2.1. Fixing typos
#-------------------------------------------------------------------------------
master_out = master_rnmc %>% 
  mutate(area = str_to_title(area),
         # TIPO_PRIORIZACION = str_to_title(TIPO_PRIORIZACION),
         subvar1 = str_to_title(subvar1),
         subvar2 = str_to_title(subvar2)) %>% 
  mutate(area = case_when(
    area == "Bogota"            ~ "Bogotá",
    area == "Ciudad Bolivar"    ~ "Ciudad Bolívar",
    area == "Engativa"          ~ "Engativá",
    area == "Fontibon"          ~ "Fontibón",
    area == "Los Martires"      ~ "Los Mártires",
    area == "San Cristobal"     ~ "San Cristóbal",
    area == "Usaquen"           ~ "Usaquén",
    area ==  "Sin Localizacion" ~  "Sin Localización",
    TRUE ~ area
  )) %>% 
  mutate(temp = ifelse(temp == "mes", "Mes de referencia", "Año acumulado"))



# 4.2.2. Completing month empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(ANIO + TIPO_PRIORIZACION + variable + area + temp + subvar1 + subvar2 ~ MES,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>% 
  gather("MES", "casos", -c(ANIO, TIPO_PRIORIZACION, variable, area, temp, subvar1, subvar2))


# 4.2.3. Filtering empty months yet to come
#-------------------------------------------------------------------------------
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(MES = as.numeric(MES)) %>% 
    filter((ANIO == (anio-1)) | (ANIO == anio & MES < mes))
}



# 4.2.4. Completing localidad empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(ANIO + TIPO_PRIORIZACION + variable + MES + temp + subvar1 + subvar2 ~ area,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>%
  gather("area", "casos", -c(ANIO, TIPO_PRIORIZACION, variable, MES, temp, subvar1, subvar2))



# 4.2.5. Renaming variables
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  dplyr::rename(t_comparendo = TIPO_PRIORIZACION) %>% 
  mutate(MES = as.numeric(MES))

# Dropping duplicates
# master_out = master_out[!duplicated(master_out),]



# 4.2.6. Testing
#-------------------------------------------------------------------------------
# master_out %>%
#   filter(ANIO == 2023) %>%
#   filter(variable == "total") %>%
#   filter(temp == "Año acumulado") %>%
#   filter(t_incidente == "Riña") %>%
#   filter(area == "Bogotá") %>%
#   filter(MES == 12) %>%
#   group_by(ANIO) %>%
#   dplyr::summarise(casos = sum(casos))
# 
# nuse %>% 
#   filter(DESC_TIPO_INCIDENTE == "RIÑA") %>% 
#   filter(ANIO == 2023) %>% 
#   group_by(ANIO, DESC_TIPO_INCIDENTE) %>% 
#   dplyr::summarise(casos = n())
# 



# 4.2.7. Rates
#-------------------------------------------------------------------------------

# 4.2.7.1. Total Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
if (mes == 1){
  df_temp_total = pop_bog %>% 
    filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
    mutate(area = "Bogotá", variable = "total") %>% 
    select(ANIO, area, variable, pop)
} else {
  df_temp_total = pop_bog %>% 
    filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
    mutate(area = "Bogotá", variable = "total") %>% 
    select(ANIO, area, variable, pop)
}


# 4.2.7.2. Localidad Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~


if (mes == 1){
  df_temp_loc = pop_loc %>% 
    filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
    mutate(variable = "total") %>% 
    mutate(area = case_when(
      COD_LOCALIDAD == 1     ~ "Usaquén",
      COD_LOCALIDAD == 2     ~ "Chapinero",
      COD_LOCALIDAD == 3     ~ "Santa Fe",
      COD_LOCALIDAD == 4     ~ "San Cristóbal",
      COD_LOCALIDAD == 5     ~ "Usme",
      COD_LOCALIDAD == 6     ~ "Tunjuelito",
      COD_LOCALIDAD == 7     ~ "Bosa",
      COD_LOCALIDAD == 8     ~ "Kennedy",
      COD_LOCALIDAD == 9     ~ "Fontibón",
      COD_LOCALIDAD == 10    ~ "Engativá",
      COD_LOCALIDAD == 11    ~ "Suba",
      COD_LOCALIDAD == 12    ~ "Barrios Unidos",
      COD_LOCALIDAD == 13    ~ "Teusaquillo",
      COD_LOCALIDAD == 14    ~ "Los Mártires",
      COD_LOCALIDAD == 15    ~ "Antonio Nariño",
      COD_LOCALIDAD == 16    ~ "Puente Aranda",
      COD_LOCALIDAD == 17    ~ "Candelaria",
      COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
      COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
      COD_LOCALIDAD == 20    ~ "Sumapaz",
      COD_LOCALIDAD == 99    ~ "Sin Localización"
    )) %>% 
    select(ANIO, variable, area, pop) 
  
} else {
  df_temp_loc = pop_loc %>% 
    filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
    mutate(variable = "total") %>% 
    mutate(area = case_when(
      COD_LOCALIDAD == 1     ~ "Usaquén",
      COD_LOCALIDAD == 2     ~ "Chapinero",
      COD_LOCALIDAD == 3     ~ "Santa Fe",
      COD_LOCALIDAD == 4     ~ "San Cristóbal",
      COD_LOCALIDAD == 5     ~ "Usme",
      COD_LOCALIDAD == 6     ~ "Tunjuelito",
      COD_LOCALIDAD == 7     ~ "Bosa",
      COD_LOCALIDAD == 8     ~ "Kennedy",
      COD_LOCALIDAD == 9     ~ "Fontibón",
      COD_LOCALIDAD == 10    ~ "Engativá",
      COD_LOCALIDAD == 11    ~ "Suba",
      COD_LOCALIDAD == 12    ~ "Barrios Unidos",
      COD_LOCALIDAD == 13    ~ "Teusaquillo",
      COD_LOCALIDAD == 14    ~ "Los Mártires",
      COD_LOCALIDAD == 15    ~ "Antonio Nariño",
      COD_LOCALIDAD == 16    ~ "Puente Aranda",
      COD_LOCALIDAD == 17    ~ "Candelaria",
      COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
      COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
      COD_LOCALIDAD == 20    ~ "Sumapaz",
      COD_LOCALIDAD == 99    ~ "Sin Localización"
    )) %>% 
    select(ANIO, variable, area, pop) 
  
}

df_temp = plyr::rbind.fill(df_temp_total, df_temp_loc)

df_temp = df_temp %>% 
  replace(is.na(.), 0)

master_out = merge(master_out, 
                   df_temp,
                   by = c("ANIO", "variable", "area"), all.x = T)

master_out = master_out %>% 
  mutate(tasa = casos/pop*100000) 





# 4.2.8. Long to wide format
#-------------------------------------------------------------------------------
master_out_casos = master_out %>% 
  reshape2::dcast(t_comparendo + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
                  value.var = "casos") 

master_out_tasa = master_out %>% 
  reshape2::dcast(t_comparendo + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
                  value.var = "tasa") 


master_out = merge(master_out_casos, master_out_tasa, 
                   by = c("t_comparendo", "variable", "MES", "temp", "subvar1", "subvar2", "area"),
                   suffixes = c("", "_tasa"))


# Setting to NA those empty months
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(!!var_anio := ifelse(MES >= mes, 999999, !!var_anio))
}

# master_out[master_out$MES >= mes, ]["2024"] = NULL

# Difference and variation variables
master_out = master_out %>% 
  replace(is.na(.), 0) %>% 
  mutate(dif = !!var_anio - !!var_prev_anio,
         var = case_when(
           !!var_prev_anio == 0 & !!var_anio != 0 ~ 1,
           !!var_prev_anio == 0 & !!var_anio == 0 ~ 0,
           !!var_prev_anio != 0 ~ dif/!!var_prev_anio,
           TRUE ~ dif/!!var_prev_anio
         )) %>% 
  mutate(dif := ifelse(MES >= mes, 999999, dif),
         var := ifelse(MES >= mes, 999999, var))




# Codigo Localidad
master_out = master_out %>% 
  mutate(COD_LOCALIDAD = case_when(
    area == "Bogotá"             ~ "00", 
    area == "Usaquén"            ~ "01",
    area == "Chapinero"          ~ "02",
    area == "Santa Fe"           ~ "03",
    area == "San Cristóbal"      ~ "04",
    area == "Usme"               ~ "05",
    area == "Tunjuelito"         ~ "06",
    area == "Bosa"               ~ "07",
    area == "Kennedy"            ~ "08",
    area == "Fontibón"           ~ "09",
    area == "Engativá"           ~ "10",
    area == "Suba"               ~ "11",
    area == "Barrios Unidos"     ~ "12",
    area == "Teusaquillo"        ~ "13",
    area == "Los Mártires"       ~ "14",
    area == "Antonio Nariño"     ~ "15",
    area == "Puente Aranda"      ~ "16",
    area == "Candelaria"         ~ "17",
    area == "Rafael Uribe Uribe" ~ "18",
    area == "Ciudad Bolívar"     ~ "19", 
    area == "Sumapaz"            ~ "20", 
    area == "Sin Localización"   ~ "99", 
  )) %>% 
  mutate(LOCALIDAD = paste0(area, ", Bogotá, Colombia"),
         area_cod = paste0(COD_LOCALIDAD, " - ", area)) %>% 
  select(-c(COD_LOCALIDAD)) %>% 
  mutate(var := round(var*10000, 0),
         !!sym(paste0(anio, "_tasa")) := round(!!sym(paste0(anio, "_tasa"))*10000, 0),
         !!sym(paste0(anio-1, "_tasa")) := round(!!sym(paste0(anio-1, "_tasa"))*10000, 0))

master_out = master_out %>% 
  mutate(NMES = case_when(
    MES == 1  ~ "Enero",
    MES == 2  ~ "Febrero",
    MES == 3  ~ "Marzo",
    MES == 4  ~ "Abril",
    MES == 5  ~ "Mayo",
    MES == 6  ~ "Junio",
    MES == 7  ~ "Julio",
    MES == 8  ~ "Agosto",
    MES == 9  ~ "Septiembre",
    MES == 10 ~ "Octubre",
    MES == 11 ~ "Noviembre",
    MES == 12 ~ "Diciembre",
  ))


master_out = master_out %>% 
  mutate(date_cutoff = cutoff_date_rnmc) %>% 
  mutate(days_month = case_when(
    MES %in% c(1, 3, 5, 7, 8, 10, 12) ~ 31,
    MES %in% c(4, 6, 9, 11) ~ 30,
    MES == 2 ~ 29
  ))



sapply(master_out, class)

write.csv(master_out, "dataout/master_rnmc.csv", row.names = F)


geo_out = master_out %>% 
  filter(variable == "total") %>% 
  mutate(`2024` = ifelse(`2024` == 999999, NA, `2024`),
         `2024_tasa` = ifelse(`2024` == 999999, NA, `2024_tasa`),
         `dif` = ifelse(`2024` == 999999, NA, `dif`),
         `var` = ifelse(`2024` == 999999, NA, `var`),
  ) %>% 
  select(-c(subvar1, subvar2, days_month, NMES))

write.csv(master_out, "dataout/geo_master_rnmc.csv", row.names = F)




#===============================================================================
# 5. RNMC - Consumo de SPA agregado
#===============================================================================

unique(rnmc$TIPO_PRIORIZACION)

#-------------------------------------------------------------------------------
# 5.1. Calculation of main variables
#-------------------------------------------------------------------------------

# 5.1.1. Casos
#-------------------------------------------------------------------------------

# 5.1.1.1. Total Casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = rnmc %>% 
  filter(TIPO_PRIORIZACION %in% 
           c("Consumo/Espacio Publico", "Consumo/Instituciones Eductaivas")) %>% 
  group_by(ANIO, MES) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(variable = "total",
         TIPO_PRIORIZACION = "Consumo de SPA") %>% 
  mutate(area = "BOGOTA")

table_loc = rnmc %>% 
  filter(TIPO_PRIORIZACION %in% 
           #c("Consumo de SPA - Espacio Público", "Consumo de SPA - Inst. Educativas")) %>% 
           c("Consumo/Espacio Publico", "Consumo/Instituciones Eductaivas")) %>% 
  group_by(ANIO, MES, LOCALIDAD) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(variable = "total",
         TIPO_PRIORIZACION = "Consumo de SPA") %>% 
  rename(area = LOCALIDAD)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 


# 5.1.1.2.. Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
master_rnmc_spa = table


# 5.1.2. Rango horario
#-------------------------------------------------------------------------------

# 5.1.2.1. Total casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = rnmc %>% 
  filter(TIPO_PRIORIZACION %in% 
           #c("Consumo de SPA - Espacio Público", "Consumo de SPA - Inst. Educativas")) %>% 
           c("Consumo/Espacio Publico", "Consumo/Instituciones Eductaivas")) %>% 
  group_by(ANIO, MES, RANGO_DEL_DIA, NDIA) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "dia_rango",
         TIPO_PRIORIZACION = "Consumo de SPA") %>% 
  rename(subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA) 

table_loc = rnmc %>% 
  filter(TIPO_PRIORIZACION %in% 
           #c("Consumo de SPA - Espacio Público", "Consumo de SPA - Inst. Educativas")) %>% 
           c("Consumo/Espacio Publico", "Consumo/Instituciones Eductaivas")) %>% 
  group_by(ANIO, MES, LOCALIDAD, RANGO_DEL_DIA, NDIA) %>% 
  dplyr::summarise(casos = sum(NUMERO_COMPARENDOS)) %>% 
  mutate(variable = "dia_rango",
         TIPO_PRIORIZACION = "Consumo de SPA") %>% 
  rename(area     = LOCALIDAD,
         subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, TIPO_PRIORIZACION, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master_rnmc_spa = plyr::rbind.fill(master_rnmc_spa, table)




#-------------------------------------------------------------------------------
# 4.2. Preprocessing
#-------------------------------------------------------------------------------


# 4.2.1. Fixing typos
#-------------------------------------------------------------------------------
master_out = master_rnmc_spa %>% 
  mutate(area = str_to_title(area),
         # TIPO_PRIORIZACION = str_to_title(TIPO_PRIORIZACION),
         subvar1 = str_to_title(subvar1),
         subvar2 = str_to_title(subvar2)) %>% 
  mutate(area = case_when(
    area == "Bogota"            ~ "Bogotá",
    area == "Ciudad Bolivar"    ~ "Ciudad Bolívar",
    area == "Engativa"          ~ "Engativá",
    area == "Fontibon"          ~ "Fontibón",
    area == "Los Martires"      ~ "Los Mártires",
    area == "San Cristobal"     ~ "San Cristóbal",
    area == "Usaquen"           ~ "Usaquén",
    area ==  "Sin Localizacion" ~  "Sin Localización",
    TRUE ~ area
  )) %>% 
  mutate(temp = ifelse(temp == "mes", "Mes de referencia", "Año acumulado"))



# 4.2.2. Completing month empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(ANIO + TIPO_PRIORIZACION + variable + area + temp + subvar1 + subvar2 ~ MES,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>% 
  gather("MES", "casos", -c(ANIO, TIPO_PRIORIZACION, variable, area, temp, subvar1, subvar2))



# 4.2.3. Filtering empty months yet to come
#-------------------------------------------------------------------------------
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(MES = as.numeric(MES)) %>% 
    filter((ANIO == (anio-1)) | (ANIO == anio & MES < mes))
}



# 4.2.4. Completing localidad empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(ANIO + TIPO_PRIORIZACION + variable + MES + temp + subvar1 + subvar2 ~ area,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>%
  gather("area", "casos", -c(ANIO, TIPO_PRIORIZACION, variable, MES, temp, subvar1, subvar2))



# 4.2.5. Renaming variables
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  dplyr::rename(t_comparendo = TIPO_PRIORIZACION) %>% 
  mutate(MES = as.numeric(MES))




# 4.2.7. Rates
#-------------------------------------------------------------------------------

# 4.2.7.1. Total Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
if (mes == 1){
  df_temp_total = pop_bog %>% 
    filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
    mutate(area = "Bogotá", variable = "total") %>% 
    select(ANIO, area, variable, pop)
} else {
  df_temp_total = pop_bog %>% 
    filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
    mutate(area = "Bogotá", variable = "total") %>% 
    select(ANIO, area, variable, pop)
}


# 4.2.7.2. Localidad Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~


if (mes == 1){
  df_temp_loc = pop_loc %>% 
    filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
    mutate(variable = "total") %>% 
    mutate(area = case_when(
      COD_LOCALIDAD == 1     ~ "Usaquén",
      COD_LOCALIDAD == 2     ~ "Chapinero",
      COD_LOCALIDAD == 3     ~ "Santa Fe",
      COD_LOCALIDAD == 4     ~ "San Cristóbal",
      COD_LOCALIDAD == 5     ~ "Usme",
      COD_LOCALIDAD == 6     ~ "Tunjuelito",
      COD_LOCALIDAD == 7     ~ "Bosa",
      COD_LOCALIDAD == 8     ~ "Kennedy",
      COD_LOCALIDAD == 9     ~ "Fontibón",
      COD_LOCALIDAD == 10    ~ "Engativá",
      COD_LOCALIDAD == 11    ~ "Suba",
      COD_LOCALIDAD == 12    ~ "Barrios Unidos",
      COD_LOCALIDAD == 13    ~ "Teusaquillo",
      COD_LOCALIDAD == 14    ~ "Los Mártires",
      COD_LOCALIDAD == 15    ~ "Antonio Nariño",
      COD_LOCALIDAD == 16    ~ "Puente Aranda",
      COD_LOCALIDAD == 17    ~ "Candelaria",
      COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
      COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
      COD_LOCALIDAD == 20    ~ "Sumapaz",
      COD_LOCALIDAD == 99    ~ "Sin Localización"
    )) %>% 
    select(ANIO, variable, area, pop) 
  
} else {
  df_temp_loc = pop_loc %>% 
    filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
    mutate(variable = "total") %>% 
    mutate(area = case_when(
      COD_LOCALIDAD == 1     ~ "Usaquén",
      COD_LOCALIDAD == 2     ~ "Chapinero",
      COD_LOCALIDAD == 3     ~ "Santa Fe",
      COD_LOCALIDAD == 4     ~ "San Cristóbal",
      COD_LOCALIDAD == 5     ~ "Usme",
      COD_LOCALIDAD == 6     ~ "Tunjuelito",
      COD_LOCALIDAD == 7     ~ "Bosa",
      COD_LOCALIDAD == 8     ~ "Kennedy",
      COD_LOCALIDAD == 9     ~ "Fontibón",
      COD_LOCALIDAD == 10    ~ "Engativá",
      COD_LOCALIDAD == 11    ~ "Suba",
      COD_LOCALIDAD == 12    ~ "Barrios Unidos",
      COD_LOCALIDAD == 13    ~ "Teusaquillo",
      COD_LOCALIDAD == 14    ~ "Los Mártires",
      COD_LOCALIDAD == 15    ~ "Antonio Nariño",
      COD_LOCALIDAD == 16    ~ "Puente Aranda",
      COD_LOCALIDAD == 17    ~ "Candelaria",
      COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
      COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
      COD_LOCALIDAD == 20    ~ "Sumapaz",
      COD_LOCALIDAD == 99    ~ "Sin Localización"
    )) %>% 
    select(ANIO, variable, area, pop) 
  
}

df_temp = plyr::rbind.fill(df_temp_total, df_temp_loc)

df_temp = df_temp %>% 
  replace(is.na(.), 0)

master_out = merge(master_out, 
                   df_temp,
                   by = c("ANIO", "variable", "area"), all.x = T)

master_out = master_out %>% 
  mutate(tasa = casos/pop*100000) 





# 4.2.8. Long to wide format
#-------------------------------------------------------------------------------
master_out_casos = master_out %>% 
  reshape2::dcast(t_comparendo + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
                  value.var = "casos") 

master_out_tasa = master_out %>% 
  reshape2::dcast(t_comparendo + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
                  value.var = "tasa") 


master_out = merge(master_out_casos, master_out_tasa, 
                   by = c("t_comparendo", "variable", "MES", "temp", "subvar1", "subvar2", "area"),
                   suffixes = c("", "_tasa"))


# Setting to NA those empty months
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(!!var_anio := ifelse(MES >= mes, 999999, !!var_anio))
}

# master_out[master_out$MES >= mes, ]["2024"] = NULL

# Difference and variation variables
master_out = master_out %>% 
  replace(is.na(.), 0) %>% 
  mutate(dif = !!var_anio - !!var_prev_anio,
         var = case_when(
           !!var_prev_anio == 0 & !!var_anio != 0 ~ 1,
           !!var_prev_anio == 0 & !!var_anio == 0 ~ 0,
           !!var_prev_anio != 0 ~ dif/!!var_prev_anio,
           TRUE ~ dif/!!var_prev_anio
         )) %>% 
  mutate(dif := ifelse(MES >= mes, 999999, dif),
         var := ifelse(MES >= mes, 999999, var))




# Codigo Localidad
master_out = master_out %>% 
  mutate(COD_LOCALIDAD = case_when(
    area == "Bogotá"             ~ "00", 
    area == "Usaquén"            ~ "01",
    area == "Chapinero"          ~ "02",
    area == "Santa Fe"           ~ "03",
    area == "San Cristóbal"      ~ "04",
    area == "Usme"               ~ "05",
    area == "Tunjuelito"         ~ "06",
    area == "Bosa"               ~ "07",
    area == "Kennedy"            ~ "08",
    area == "Fontibón"           ~ "09",
    area == "Engativá"           ~ "10",
    area == "Suba"               ~ "11",
    area == "Barrios Unidos"     ~ "12",
    area == "Teusaquillo"        ~ "13",
    area == "Los Mártires"       ~ "14",
    area == "Antonio Nariño"     ~ "15",
    area == "Puente Aranda"      ~ "16",
    area == "Candelaria"         ~ "17",
    area == "Rafael Uribe Uribe" ~ "18",
    area == "Ciudad Bolívar"     ~ "19", 
    area == "Sumapaz"            ~ "20", 
    area == "Sin Localización"   ~ "99", 
  )) %>% 
  mutate(LOCALIDAD = paste0(area, ", Bogotá, Colombia"),
         area_cod = paste0(COD_LOCALIDAD, " - ", area)) %>% 
  select(-c(COD_LOCALIDAD)) %>% 
  mutate(var := round(var*10000, 0),
         !!sym(paste0(anio, "_tasa")) := round(!!sym(paste0(anio, "_tasa"))*10000, 0),
         !!sym(paste0(anio-1, "_tasa")) := round(!!sym(paste0(anio-1, "_tasa"))*10000, 0))

master_out = master_out %>% 
  mutate(NMES = case_when(
    MES == 1  ~ "Enero",
    MES == 2  ~ "Febrero",
    MES == 3  ~ "Marzo",
    MES == 4  ~ "Abril",
    MES == 5  ~ "Mayo",
    MES == 6  ~ "Junio",
    MES == 7  ~ "Julio",
    MES == 8  ~ "Agosto",
    MES == 9  ~ "Septiembre",
    MES == 10 ~ "Octubre",
    MES == 11 ~ "Noviembre",
    MES == 12 ~ "Diciembre",
  ))


master_out = master_out %>% 
  mutate(date_cutoff = cutoff_date_rnmc) %>% 
  mutate(days_month = case_when(
    MES %in% c(1, 3, 5, 7, 8, 10, 12) ~ 31,
    MES %in% c(4, 6, 9, 11) ~ 30,
    MES == 2 ~ 29
  ))



sapply(master_out, class)

write.csv(master_out, "dataout/master_rnmc_spa.csv", row.names = F)


geo_out = master_out %>% 
  filter(variable == "total") %>% 
  mutate(`2024` = ifelse(`2024` == 999999, NA, `2024`),
         `2024_tasa` = ifelse(`2024` == 999999, NA, `2024_tasa`),
         `dif` = ifelse(`2024` == 999999, NA, `dif`),
         `var` = ifelse(`2024` == 999999, NA, `var`),
  ) %>% 
  select(-c(subvar1, subvar2, days_month, NMES))

write.csv(master_out, "dataout/geo_master_rnmc_spa.csv", row.names = F)




#===============================================================================
# 6. SICAS
#===============================================================================

sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>% 
  group_by(ANIO, GRUPO_REGISTRO) %>%
  summarise(casos = sum(length(unique(STR_ID_REGISTRO))))

sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO) %>%
  summarise(casos = n())



#-------------------------------------------------------------------------------
# 6.1. Calculation of main variables
#-------------------------------------------------------------------------------

# 6.1.1. Casos
#-------------------------------------------------------------------------------

# 6.1.1.1. Total Casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES) %>%
  summarise(casos = n()) %>%
  mutate(variable = "total") %>% 
  mutate(area = "BOGOTA")

table_loc = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, GRUPO_CJ) %>%
  summarise(casos = n()) %>% 
  mutate(variable = "total") %>% 
  rename(area = GRUPO_CJ)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 


# 6.1.1.2.. Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
master_sicas = table



# 6.1.2. Total por conflictividad
#-------------------------------------------------------------------------------

# 6.1.2.1. Total casos
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = sicas %>% 
  filter(GRUPO_REGISTRO == "PROBLEMAS", ESTADO_ATENCION == "ATENDIDO") %>%
  group_by(ANIO, GRUPO_REGISTRO, conflicto, MES) %>%
  dplyr::summarise(casos = sum(length(unique(STR_ID_REGISTRO)))) %>% 
  mutate(variable = "total_conf") %>% 
  mutate(area = "BOGOTA")


table_loc = sicas %>% 
  filter(GRUPO_REGISTRO == "PROBLEMAS", ESTADO_ATENCION == "ATENDIDO") %>%
  group_by(ANIO, GRUPO_REGISTRO, conflicto, MES, GRUPO_CJ) %>%
  dplyr::summarise(casos = sum(length(unique(STR_ID_REGISTRO)))) %>% 
  mutate(variable = "total_conf") %>% 
  rename(area     = GRUPO_CJ)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")


for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, conflicto, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, conflicto, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master_sicas = plyr::rbind.fill(master_sicas, table)




# 6.1.3. Rango horario
#-------------------------------------------------------------------------------

# 6.1.3.2. Total casos by conflictividad
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, RANGO_DEL_DIA, NDIA) %>% 
  dplyr::summarise(
    casos_fam       = sum(c_familiares),
    casos_sp        = sum(c_sp),
    casos_vecinos   = sum(c_vecinos),
    casos_casa      = sum(c_casa),
    casos_sp_salud  = sum(c_sp_salud),
    casos_laboral   = sum(c_laboral),
    casos_educacion = sum(c_educacion),
    casos_deudas    = sum(c_deudas),
    casos_delitos   = sum(c_delitos),
    casos_discrim   = sum(c_discrim),
    casos_ordenpub  = sum(c_ordenpub),
    casos_estado    = sum(c_estado),
    casos_tierras   = sum(c_tierras),
    casos_telef     = sum(c_telef),
    casos_medioamb  = sum(c_medioamb)
  ) %>% 
  gather("conflicto", "casos", -c(ANIO, GRUPO_REGISTRO, MES, RANGO_DEL_DIA, NDIA)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "dia_rango_conf") %>% 
  rename(subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA) 

table_loc = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, RANGO_DEL_DIA, NDIA, GRUPO_CJ) %>% 
  dplyr::summarise(
    casos_fam       = sum(c_familiares),
    casos_sp        = sum(c_sp),
    casos_vecinos   = sum(c_vecinos),
    casos_casa      = sum(c_casa),
    casos_sp_salud  = sum(c_sp_salud),
    casos_laboral   = sum(c_laboral),
    casos_educacion = sum(c_educacion),
    casos_deudas    = sum(c_deudas),
    casos_delitos   = sum(c_delitos),
    casos_discrim   = sum(c_discrim),
    casos_ordenpub  = sum(c_ordenpub),
    casos_estado    = sum(c_estado),
    casos_tierras   = sum(c_tierras),
    casos_telef     = sum(c_telef),
    casos_medioamb  = sum(c_medioamb)
  ) %>% 
  gather("conflicto", "casos", -c(ANIO, GRUPO_REGISTRO, GRUPO_CJ, MES, RANGO_DEL_DIA, NDIA)) %>% 
  rename(area = GRUPO_CJ) %>% 
  mutate(variable = "dia_rango_conf") %>% 
  rename(subvar1  = RANGO_DEL_DIA,
         subvar2  = NDIA) 

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, conflicto, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, conflicto, variable, subvar1, subvar2, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master_sicas = plyr::rbind.fill(master_sicas, table)



# 6.1.4. Rango Vital
#-------------------------------------------------------------------------------

# 6.1.4.1. Total
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, RANGO_VITAL) %>%
  summarise(casos = n()) %>%
  mutate(variable = "rango_vital") %>% 
  mutate(area = "BOGOTA") %>% 
  rename(subvar1  = RANGO_VITAL) 

table_loc = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, GRUPO_CJ, RANGO_VITAL) %>%
  summarise(casos = n()) %>% 
  mutate(variable = "rango_vital") %>% 
  rename(area = GRUPO_CJ) %>% 
  rename(subvar1  = RANGO_VITAL) 

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 


# Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

master_sicas = plyr::rbind.fill(master_sicas, table)



# 6.1.4.2. Total casos by conflicto
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, RANGO_VITAL) %>% 
  dplyr::summarise(
    casos_fam       = sum(c_familiares),
    casos_sp        = sum(c_sp),
    casos_vecinos   = sum(c_vecinos),
    casos_casa      = sum(c_casa),
    casos_sp_salud  = sum(c_sp_salud),
    casos_laboral   = sum(c_laboral),
    casos_educacion = sum(c_educacion),
    casos_deudas    = sum(c_deudas),
    casos_delitos   = sum(c_delitos),
    casos_discrim   = sum(c_discrim),
    casos_ordenpub  = sum(c_ordenpub),
    casos_estado    = sum(c_estado),
    casos_tierras   = sum(c_tierras),
    casos_telef     = sum(c_telef),
    casos_medioamb  = sum(c_medioamb)
  ) %>% 
  gather("conflicto", "casos", -c(ANIO, GRUPO_REGISTRO, MES, RANGO_VITAL)) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "rango_vital_conf") %>% 
  rename(subvar1  = RANGO_VITAL) 

table_loc = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, GRUPO_CJ, RANGO_VITAL) %>% 
  dplyr::summarise(
    casos_fam       = sum(c_familiares),
    casos_sp        = sum(c_sp),
    casos_vecinos   = sum(c_vecinos),
    casos_casa      = sum(c_casa),
    casos_sp_salud  = sum(c_sp_salud),
    casos_laboral   = sum(c_laboral),
    casos_educacion = sum(c_educacion),
    casos_deudas    = sum(c_deudas),
    casos_delitos   = sum(c_delitos),
    casos_discrim   = sum(c_discrim),
    casos_ordenpub  = sum(c_ordenpub),
    casos_estado    = sum(c_estado),
    casos_tierras   = sum(c_tierras),
    casos_telef     = sum(c_telef),
    casos_medioamb  = sum(c_medioamb)
  ) %>% 
  gather("conflicto", "casos", -c(ANIO, GRUPO_REGISTRO, GRUPO_CJ, MES, RANGO_VITAL)) %>% 
  rename(area = GRUPO_CJ) %>% 
  mutate(variable = "rango_vital_conf") %>% 
  rename(subvar1  = RANGO_VITAL) 

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, conflicto, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, conflicto, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 


# Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

master_sicas = plyr::rbind.fill(master_sicas, table)



# 6.1.5. Genero persona
#-------------------------------------------------------------------------------

# 6.1.5.1. Total
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
colnames(sicas)
table_bog = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, GENERO_PERSONA) %>%
  summarise(casos = n()) %>%
  mutate(variable = "genero_persona") %>% 
  mutate(area = "BOGOTA") %>% 
  rename(subvar1  = GENERO_PERSONA) 

table_loc = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, GRUPO_CJ, GENERO_PERSONA) %>%
  summarise(casos = n()) %>% 
  mutate(variable = "genero_persona") %>% 
  rename(area = GRUPO_CJ) %>% 
  rename(subvar1  = GENERO_PERSONA) 

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, subvar1, variable, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 


# Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

master_sicas = plyr::rbind.fill(master_sicas, table)



# 6.1.4.2. Total casos by conflicto
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

table_bog = sicas %>% 
  filter(GRUPO_REGISTRO == "PROBLEMAS", ESTADO_ATENCION == "ATENDIDO") %>%
  group_by(ANIO, GRUPO_REGISTRO, conflicto, MES, GENERO_PERSONA) %>%
  dplyr::summarise(casos = sum(length(unique(STR_ID_REGISTRO)))) %>% 
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "genero_persona_conf") %>% 
  rename(subvar1  = GENERO_PERSONA) 

table_loc = sicas %>% 
  filter(GRUPO_REGISTRO == "PROBLEMAS", ESTADO_ATENCION == "ATENDIDO") %>%
  group_by(ANIO, GRUPO_REGISTRO, conflicto, MES, GENERO_PERSONA, GRUPO_CJ) %>%
  dplyr::summarise(casos = sum(length(unique(STR_ID_REGISTRO)))) %>% 
  rename(area = GRUPO_CJ) %>% 
  mutate(variable = "genero_persona_conf") %>% 
  rename(subvar1  = GENERO_PERSONA) 

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, conflicto, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, conflicto, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 


# Table to master
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

master_sicas = plyr::rbind.fill(master_sicas, table)



# 6.1.6. FDS
#-------------------------------------------------------------------------------

table_bog = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  mutate(NDIA = str_to_title(NDIA)) %>% 
  mutate(fds = case_when(
    NDIA %in% c("Lunes", "Martes", "Miércoles", "Jueves") ~ "Lunes - Jueves",
    NDIA %in% c("Viernes", "Sábado", "Domingo") ~ "Viernes - Domingo"
  )) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, fds) %>%
  summarise(casos = n()) %>%
  mutate(area = "BOGOTA") %>% 
  mutate(variable = "fds") %>% 
  rename(subvar1  = fds) 

table_loc = sicas %>% 
  filter(!(GRUPO_REGISTRO == "PROBLEMAS" & ESTADO_ATENCION != "ATENDIDO")) %>%
  filter(!duplicated(STR_ID_FILTER)) %>% 
  mutate(NDIA = str_to_title(NDIA)) %>% 
  mutate(fds = case_when(
    NDIA %in% c("Lunes", "Martes", "Miércoles", "Jueves") ~ "Lunes - Jueves",
    NDIA %in% c("Viernes", "Sábado", "Domingo") ~ "Viernes - Domingo"
  )) %>% 
  group_by(ANIO, GRUPO_REGISTRO, MES, GRUPO_CJ, fds) %>%
  summarise(casos = n()) %>%
  mutate(variable = "fds") %>% 
  rename(area     = GRUPO_CJ,
         subvar1  = fds)

table_mes = plyr::rbind.fill(table_bog, table_loc) %>% 
  mutate(temp = "mes")

for (var_mes in 1:12){
  
  df_table_bog = table_bog %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  df_table_loc = table_loc %>% 
    filter(MES <= var_mes) %>% 
    group_by(ANIO, GRUPO_REGISTRO, variable, subvar1, area) %>% 
    dplyr::summarise(casos = sum(casos)) %>%
    mutate(MES = var_mes) 
  
  if (var_mes == 1){
    table_acu = plyr::rbind.fill(df_table_bog, df_table_loc)
  } else {
    df_temp = plyr::rbind.fill(df_table_bog, df_table_loc)
    table_acu = plyr::rbind.fill(table_acu, df_temp)
  }
}

table_acu = table_acu %>% 
  mutate(temp = "acumulado")

table = plyr::rbind.fill(table_mes, table_acu) 

master_sicas = plyr::rbind.fill(master_sicas, table)




#-------------------------------------------------------------------------------
# 6.2. Preprocessing
#-------------------------------------------------------------------------------


# 6.2.1. Fixing typos
#-------------------------------------------------------------------------------
master_out = master_sicas %>% 
  mutate(area = str_to_title(area),
         # TIPO_PRIORIZACION = str_to_title(TIPO_PRIORIZACION),
         subvar1 = str_to_title(subvar1),
         subvar2 = str_to_title(subvar2)) %>% 
  mutate(temp = ifelse(temp == "mes", "Mes de referencia", "Año acumulado"))



# 6.2.2. Completing month empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(ANIO + GRUPO_REGISTRO + conflicto + variable + area + temp + subvar1 + subvar2 ~ MES,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>% 
  gather("MES", "casos", -c(ANIO, GRUPO_REGISTRO, conflicto, variable, area, temp, subvar1, subvar2))



# 6.2.3. Filtering empty months yet to come
#-------------------------------------------------------------------------------
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(MES = as.numeric(MES)) %>% 
    filter((ANIO == (anio-1)) | (ANIO == anio & MES < mes))
}



# 6.2.4. Completing localidad empty spaces
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(ANIO + GRUPO_REGISTRO + conflicto + variable + MES + temp + subvar1 + subvar2 ~ area,
                  value.var = "casos") %>% 
  replace(is.na(.), 0) %>%
  gather("area", "casos", -c(ANIO, GRUPO_REGISTRO, conflicto, variable, MES, temp, subvar1, subvar2))



# 6.2.5. Renaming variables
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  dplyr::rename(grupo_registro = GRUPO_REGISTRO) %>% 
  mutate(MES = as.numeric(MES))

# Dropping duplicates
# master_out = master_out[!duplicated(master_out),]



# 6.2.6. Testing
#-------------------------------------------------------------------------------
# master_out %>%
#   filter(ANIO == 2023) %>%
#   filter(variable == "total") %>%
#   filter(temp == "Año acumulado") %>%
#   filter(t_incidente == "Riña") %>%
#   filter(area == "Bogotá") %>%
#   filter(MES == 12) %>%
#   group_by(ANIO) %>%
#   dplyr::summarise(casos = sum(casos))
# 
# nuse %>% 
#   filter(DESC_TIPO_INCIDENTE == "RIÑA") %>% 
#   filter(ANIO == 2023) %>% 
#   group_by(ANIO, DESC_TIPO_INCIDENTE) %>% 
#   dplyr::summarise(casos = n())
# 



# 6.2.7. Rates
#-------------------------------------------------------------------------------

# 6.2.7.1. Total Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
# if (mes == 1){
#   df_temp_total = pop_bog %>% 
#     filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
#     mutate(area = "Bogotá", variable = "total") %>% 
#     select(ANIO, area, variable, pop)
# } else {
#   df_temp_total = pop_bog %>% 
#     filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
#     mutate(area = "Bogotá", variable = "total") %>% 
#     select(ANIO, area, variable, pop)
# }


# 6.2.7.2. Localidad Tasas
#~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

# 
# if (mes == 1){
#   df_temp_loc = pop_loc %>% 
#     filter(ANIO >= (anio-2) & ANIO <= (anio-1)) %>% 
#     mutate(variable = "total") %>% 
#     mutate(area = case_when(
#       COD_LOCALIDAD == 1     ~ "Usaquén",
#       COD_LOCALIDAD == 2     ~ "Chapinero",
#       COD_LOCALIDAD == 3     ~ "Santa Fe",
#       COD_LOCALIDAD == 4     ~ "San Cristóbal",
#       COD_LOCALIDAD == 5     ~ "Usme",
#       COD_LOCALIDAD == 6     ~ "Tunjuelito",
#       COD_LOCALIDAD == 7     ~ "Bosa",
#       COD_LOCALIDAD == 8     ~ "Kennedy",
#       COD_LOCALIDAD == 9     ~ "Fontibón",
#       COD_LOCALIDAD == 10    ~ "Engativá",
#       COD_LOCALIDAD == 11    ~ "Suba",
#       COD_LOCALIDAD == 12    ~ "Barrios Unidos",
#       COD_LOCALIDAD == 13    ~ "Teusaquillo",
#       COD_LOCALIDAD == 14    ~ "Los Mártires",
#       COD_LOCALIDAD == 15    ~ "Antonio Nariño",
#       COD_LOCALIDAD == 16    ~ "Puente Aranda",
#       COD_LOCALIDAD == 17    ~ "Candelaria",
#       COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
#       COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
#       COD_LOCALIDAD == 20    ~ "Sumapaz",
#       COD_LOCALIDAD == 99    ~ "Sin Localización"
#     )) %>% 
#     select(ANIO, variable, area, pop) 
#   
# } else {
#   df_temp_loc = pop_loc %>% 
#     filter(ANIO >= (anio-1) & ANIO <= (anio)) %>% 
#     mutate(variable = "total") %>% 
#     mutate(area = case_when(
#       COD_LOCALIDAD == 1     ~ "Usaquén",
#       COD_LOCALIDAD == 2     ~ "Chapinero",
#       COD_LOCALIDAD == 3     ~ "Santa Fe",
#       COD_LOCALIDAD == 4     ~ "San Cristóbal",
#       COD_LOCALIDAD == 5     ~ "Usme",
#       COD_LOCALIDAD == 6     ~ "Tunjuelito",
#       COD_LOCALIDAD == 7     ~ "Bosa",
#       COD_LOCALIDAD == 8     ~ "Kennedy",
#       COD_LOCALIDAD == 9     ~ "Fontibón",
#       COD_LOCALIDAD == 10    ~ "Engativá",
#       COD_LOCALIDAD == 11    ~ "Suba",
#       COD_LOCALIDAD == 12    ~ "Barrios Unidos",
#       COD_LOCALIDAD == 13    ~ "Teusaquillo",
#       COD_LOCALIDAD == 14    ~ "Los Mártires",
#       COD_LOCALIDAD == 15    ~ "Antonio Nariño",
#       COD_LOCALIDAD == 16    ~ "Puente Aranda",
#       COD_LOCALIDAD == 17    ~ "Candelaria",
#       COD_LOCALIDAD == 18    ~ "Rafael Uribe Uribe",
#       COD_LOCALIDAD == 19    ~ "Ciudad Bolívar",
#       COD_LOCALIDAD == 20    ~ "Sumapaz",
#       COD_LOCALIDAD == 99    ~ "Sin Localización"
#     )) %>% 
#     select(ANIO, variable, area, pop) 
#   
# }
# 
# df_temp = plyr::rbind.fill(df_temp_total, df_temp_loc)
# 
# df_temp = df_temp %>% 
#   replace(is.na(.), 0)
# 
# master_out = merge(master_out, 
#                    df_temp,
#                    by = c("ANIO", "variable", "area"), all.x = T)
# 
# master_out = master_out %>% 
#   mutate(tasa = casos/pop*100000) 
# 
# 
# 


# 6.2.8. Long to wide format
#-------------------------------------------------------------------------------
master_out = master_out %>% 
  reshape2::dcast(grupo_registro + conflicto + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
                  value.var = "casos") 

# master_out_tasa = master_out %>% 
#   reshape2::dcast(t_comparendo + variable + MES + temp + subvar1 + subvar2 + area ~ ANIO, 
#                   value.var = "tasa") 


# master_out = merge(master_out_casos, master_out_tasa, 
#                    by = c("t_comparendo", "variable", "MES", "temp", "subvar1", "subvar2", "area"),
#                    suffixes = c("", "_tasa"))


# Setting to NA those empty months
if (mes == 1){
  
} else {
  master_out = master_out %>% 
    mutate(!!var_anio := ifelse(MES >= mes, 999999, !!var_anio))
}

# master_out[master_out$MES >= mes, ]["2024"] = NULL

# Difference and variation variables
master_out = master_out %>% 
  replace(is.na(.), 0) %>% 
  mutate(dif = !!var_anio - !!var_prev_anio,
         var = case_when(
           !!var_prev_anio == 0 & !!var_anio != 0 ~ 1,
           !!var_prev_anio == 0 & !!var_anio == 0 ~ 0,
           !!var_prev_anio != 0 ~ dif/!!var_prev_anio,
           TRUE ~ dif/!!var_prev_anio
         )) %>% 
  mutate(var := round(var*10000, 0)) %>% 
  mutate(dif := ifelse(MES >= mes, 999999, dif),
         var := ifelse(MES >= mes, 999999, var))




# Codigo Localidad
# master_out = master_out %>% 
#   mutate(COD_LOCALIDAD = case_when(
#     area == "Bogotá"             ~ "00", 
#     area == "Usaquén"            ~ "01",
#     area == "Chapinero"          ~ "02",
#     area == "Santa Fe"           ~ "03",
#     area == "San Cristóbal"      ~ "04",
#     area == "Usme"               ~ "05",
#     area == "Tunjuelito"         ~ "06",
#     area == "Bosa"               ~ "07",
#     area == "Kennedy"            ~ "08",
#     area == "Fontibón"           ~ "09",
#     area == "Engativá"           ~ "10",
#     area == "Suba"               ~ "11",
#     area == "Barrios Unidos"     ~ "12",
#     area == "Teusaquillo"        ~ "13",
#     area == "Los Mártires"       ~ "14",
#     area == "Antonio Nariño"     ~ "15",
#     area == "Puente Aranda"      ~ "16",
#     area == "Candelaria"         ~ "17",
#     area == "Rafael Uribe Uribe" ~ "18",
#     area == "Ciudad Bolívar"     ~ "19", 
#     area == "Sumapaz"            ~ "20", 
#     area == "Sin Localización"   ~ "99", 
#   )) %>% 
#   mutate(LOCALIDAD = paste0(area, ", Bogotá, Colombia"),
#          area_cod = paste0(COD_LOCALIDAD, " - ", area)) %>% 
#   select(-c(COD_LOCALIDAD)) %>% 
#   mutate(var := round(var*10000, 0),
#          !!sym(paste0(anio, "_tasa")) := round(!!sym(paste0(anio, "_tasa"))*10000, 0),
#          !!sym(paste0(anio-1, "_tasa")) := round(!!sym(paste0(anio-1, "_tasa"))*10000, 0))



master_out = master_out %>% 
  mutate(NMES = case_when(
    MES == 1  ~ "Enero",
    MES == 2  ~ "Febrero",
    MES == 3  ~ "Marzo",
    MES == 4  ~ "Abril",
    MES == 5  ~ "Mayo",
    MES == 6  ~ "Junio",
    MES == 7  ~ "Julio",
    MES == 8  ~ "Agosto",
    MES == 9  ~ "Septiembre",
    MES == 10 ~ "Octubre",
    MES == 11 ~ "Noviembre",
    MES == 12 ~ "Diciembre",
  ))

master_out = master_out %>% 
  mutate(area = gsub("Cj", "CJ", area)) %>% 
  mutate(area = case_when(
    area == "Bogota" ~ "Bogotá",
    area == "CJ Ciudad Bolivar" ~ "CJ Ciudad Bolívar",
    area == "CJ Engativa" ~ "CJ Engativá",
    area == "CJ Fontibon" ~ "CJ Fontibón",
    area == "CJ Martires" ~ "CJ Mártires",
    area == "CJ San Cristobal" ~ "CJ San Cristóbal",
    area == "CJ Usaquen" ~ "CJ Usaquén",
    area == "CJ Suba Ciudad Jardin" ~ "CJ Suba Ciudad Jardín",
    TRUE ~ area
  ))


master_out = master_out %>% 
  mutate(conflicto = case_when(
    conflicto == "casos_fam"      ~ "Familiares",
    conflicto == "casos_sp"           ~ "Servicios Públicos Domiciliarios",
    conflicto == "casos_casa"         ~ "Inmueble",
    conflicto == "casos_sp_salud"     ~ "Servicios de Salud",
    conflicto == "casos_laboral"      ~ "Laborales",
    conflicto == "casos_educacion"    ~ "Servicios de Educación",
    conflicto == "casos_deudas"       ~ "Deudas",
    conflicto == "casos_delitos"      ~ "Delitos",
    conflicto == "casos_discrim"      ~ "Trato Discriminatorio",
    conflicto == "casos_ordenpub"     ~ "Orden Público",
    conflicto == "casos_estado"       ~ "Estado",
    conflicto == "casos_tierras"      ~ "Tierras",
    conflicto == "casos_telef"        ~ "Servicios de Telefonía y Transporte",
    conflicto == "casos_medioamb"     ~ "Medio Ambiente",
    conflicto == "casos_vecinos"      ~ "Vecinos",
    TRUE ~ conflicto
  ))


master_out = master_out %>% 
  mutate(date_cutoff = cutoff_date_sicas) %>% 
  mutate(days_month = case_when(
    MES %in% c(1, 3, 5, 7, 8, 10, 12) ~ 31,
    MES %in% c(4, 6, 9, 11) ~ 30,
    MES == 2 ~ 29
  ))



master_out = master_out %>% 
  mutate(subvar1 = ifelse(subvar1 == "Sin Definir", "No Reportado", subvar1))


sapply(master_out, class)

write.csv(master_out, "dataout/master_sicas.csv", row.names = F)


geo_out = master_out %>% 
  filter(variable == "total" | variable == "total_conf") %>% 
  
  mutate(`2024` = ifelse(`2024` == 999999, NA, `2024`),
         `dif` = ifelse(`2024` == 999999, NA, `dif`),
         `var` = ifelse(`2024` == 999999, NA, `var`),
  ) %>% 
  select(-c(subvar1, subvar2, days_month, NMES))

write.csv(master_out, "dataout/geo_master_sicas.csv", row.names = F)





#===============================================================================
# N. FOE
#===============================================================================

# Time of Execution
finish.time = Sys.time()


writeLines(paste0(
  "============================================================", "\n",
  "Anio: \t\t\t", anio, "\n",
  "Mes:  \t\t\t", mes-1,  "\n",
  "Dia:  \t\t\t", dia,  "\n",
  "\n",
  "SIEDCO cutoff: \t", cutoff_date_siedco, "\n",
  "NUSE cutoff:   \t", cutoff_date_nuse,   "\n",
  "RNMC cutoff:   \t", cutoff_date_rnmc,   "\n",
  "SICAS cutoff:  \t", cutoff_date_sicas,  "\n",
  "\n",
  "Time of execution: ", round(finish.time - start.time, 2), "\n",
  "============================================================", "\n"
))






