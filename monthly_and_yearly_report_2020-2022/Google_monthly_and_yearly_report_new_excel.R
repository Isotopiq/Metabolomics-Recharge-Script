library(lubridate)
#library(googlesheets)
library(magrittr)
library(httpuv)
library(dplyr)
library(readxl)
library(xlsx)

##### NOTES
# need to deal with sample prep cases
# need to output not included lines, for manual double checking


# setwd if needed
#setwd('/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes')
setwd('/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/Metabolomics Report - samples run and income - script and output')

#notes
#older version was named Metabolite Data
#newer version is named DATASETS LOG

monthly_report_new <- function(mon, yr){
  file = 'DATASETS LOG 2020-12-18.xlsx'
  if (yr == 2019) {
    last_column_block_n = 10
  } else
    if (yr == 2020) {
      last_column_block_n = 12
    }
  
  report <-  read_excel(file,
                        sheet = as.character(yr),
                        col_types = c(rep('guess',7),'date',rep('guess',1),'date',rep('guess',5),'date',rep('guess',2),'date',rep('guess',last_column_block_n))
  ) %>% 
    #report <-  read_excel("C:/Users/FTsang/Downloads/Abbrev_NEW2 (1).xlsx")
    #report <- gs_title("Metabolite Data") %>% 
    #report <- gs_title("Datasets log") %>% 
    #gs_read(ws = as.character(yr)) %>% 
    #mutate(Date = mdy(`sample run date (started)`)) %>% 
    mutate(Date = ymd(`sample run date (started)`)) %>% 
    #mutate(Date_temp = gsub("-","/",`sample run date (started)`)) %>% 
    #mutate(Date = mdy(Date_temp)) %>% 
    filter(month(Date)==mon) %>% 
    mutate(Date = format(Date, '%m-%d-%Y'),
           Runtime=as.numeric(Number.Samples)*36/60,             
           Rate=100,
           Cost=Runtime*Rate) %>% 
    select(Lab, Person, Date,Number.Samples, Runtime, Rate, Cost, Recharge.ID,Fund.Manager,Fund.Manager.Email,Fund.Manager.Address) %>% 
    filter(!(is.na(Runtime)))
  
  colnames(report)=c('Lab','Contact', 'Date run','Samples Run','Runtime (h)','Approved Rate ($/h)','Cost ($)', 'Recharge ID', 'Fund Manager','Fund Manager\'s Email','Fund Manager\'s Address')
  write.csv(report, paste0(paste('Metabolomics Report+1--',mon,yr,sep='-'),'.csv'))
}

yearly_report_new <- function(yr){
  file = 'DATASETS LOG 2020-12-18.xlsx'
  if (yr == 2019) {
    last_column_block_n = 10
  } else
    if (yr == 2020) {
      last_column_block_n = 12
    }
  report <-  read_excel(file,
                        sheet = as.character(yr),
                        col_types = c(rep('guess',7),'date',rep('guess',1),'date',rep('guess',5),'date',rep('guess',2),'date',rep('guess',last_column_block_n))
  ) %>% 
    #report <-  read_excel("C:/Users/FTsang/Downloads/Abbrev_NEW2 (1).xlsx")
    #report <- gs_title("Metabolite Data") %>% 
    #report <- gs_title("Datasets log") %>% 
    #gs_read(ws = as.character(yr)) %>% 
    #mutate(Date = mdy(`sample run date (started)`)) %>% 
    mutate(Date = ymd(`sample run date (started)`)) %>% 
    #mutate(Date_temp = gsub("-","/",`sample run date (started)`)) %>% 
    #mutate(Date = mdy(Date_temp)) %>% 
    #filter(month(Date)==mon) %>% 
    mutate(Date = format(Date, '%m-%d-%Y'),
           Runtime=as.numeric(Number.Samples)*36/60,             
           Rate=100,
           Cost=Runtime*Rate) %>% 
    select(Lab, Person, Date,Number.Samples, Runtime, Rate, Cost, Recharge.ID,Fund.Manager,Fund.Manager.Email,Fund.Manager.Address) %>% 
    filter(!(is.na(Runtime)))
  
  colnames(report)=c('Lab','Contact', 'Date run','Samples Run','Runtime (h)','Approved Rate ($/h)','Cost ($)', 'Recharge ID', 'Fund Manager','Fund Manager\'s Email','Fund Manager\'s Address')
  write.csv(report, paste0(paste('Metabolomics Report+1--',yr,sep='-'),'.csv'))
}

#file = "DATASETS LOG 2020-12-18.xlsx"

monthly_report_new(08, 2020)
yearly_report_new(2019)
yearly_report_new(2020)

  