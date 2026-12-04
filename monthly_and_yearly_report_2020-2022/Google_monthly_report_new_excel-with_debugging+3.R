library(lubridate)
#library(googlesheets)
library(magrittr)
library(httpuv)
library(dplyr)
library(readxl)
library(xlsx)


# turned off
# filter(!(is.na(Runtime)))
# may want to turn this back on





mon = 12; yr = 2021
# yr = 2022
setwd('/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/workspace-Aug22')
setwd('/Users/tgraeber/Desktop/met ctr/workspace-Aug22/')

# Lab	Sample Info Sheet	Computer	Sample Type	File Folder 	Label	Person	Date submitted	LC	sample run date (started)	Method	MS2 on pool	Notes	Number.Samples	TF Method	Comments	Date TF analysis started	QC analyst(s)	Notes TF analysis	Date data processing finished	Notes for R pipeline team	R Pipeline Analyst	Analysis computer	R Pipeline Analysis Status	Notes from R pipeline analysis	Special Requests	Date data sent off	LCMS.method.length	Recharge.ID	Fund.Manager	Fund.Manager.Email	Fund.Manager.Address	Fund.Manager.Phone





monthly_report_new <- function(mon, yr, file){
  n_remaining_columns = "?" # should cause an error
  if (yr == 2019) {n_remaining_columns = 9}
  if (yr == 2020) {n_remaining_columns = 11}
  if (yr == 2021) {n_remaining_columns = 13}
  if (yr >= 2022) {n_remaining_columns = 15}
  #report <-  read_excel("/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/DATASETS LOG Nov 8 2021 - ADJUSTED.xlsx",
  #report <-  read_excel("/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/DATASETS LOG - Feb 5 2022.xlsx",
  report <-  read_excel(file,
                                              sheet = as.character(yr),
                        col_types = c(rep('guess',7),'date',rep('guess',1),'date',rep('guess',6),'date',rep('guess',2),'date',rep('guess',n_remaining_columns))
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
    select(Lab, Person, Date,Number.Samples, Runtime, Rate, Cost, Recharge.ID,Fund.Manager,Fund.Manager.Email,Fund.Manager.Address) #%>% 
    #filter(!(is.na(Runtime)))
  
  colnames(report)=c('Lab','Contact', 'Date run','Samples Run','Runtime (h)','Approved Rate ($/h)','Cost ($)', 'Recharge ID', 'Fund Manager','Fund Manager\'s Email','Fund Manager\'s Address')
  write.csv(report, paste0(paste('Metabolomics Report',mon,yr,sep='-'),'.csv'))
}

yearly_report_new <- function(yr, file){
  n_remaining_columns = "?" # should cause an error
  if (yr == 2019) {n_remaining_columns = 9}
  if (yr == 2020) {n_remaining_columns = 11}
  if (yr == 2021) {n_remaining_columns = 13}
  if (yr >= 2022) {n_remaining_columns = 15}
  #report <-  read_excel("/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/DATASETS LOG Nov 8 2021 - ADJUSTED.xlsx",
  #report <-  read_excel("/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/DATASETS LOG - Feb 5 2022.xlsx",
  report <-  read_excel(file,
                        sheet = as.character(yr),
                        col_types = c(rep('guess',7),'date',rep('guess',1),'date',rep('guess',6),'date',rep('guess',2),'date',rep('guess',n_remaining_columns))
  ) %>% 
    #report <-  read_excel("C:/Users/FTsang/Downloads/Abbrev_NEW2 (1).xlsx")
    #report <- gs_title("Metabolite Data") %>% 
    #report <- gs_title("Datasets log") %>% 
    #gs_read(ws = as.character(yr)) %>% 
    #mutate(Date = mdy(`sample run date (started)`)) %>% 
    unite(Merge, everything(), remove=F) %>% 
    mutate(Date = ymd(`sample run date (started)`)) %>% 
    #mutate(Date_temp = gsub("-","/",`sample run date (started)`)) %>% 
    #mutate(Date = mdy(Date_temp)) %>% 
  #  filter(month(Date)==mon) %>% 
    mutate(Date = format(Date, '%m-%d-%Y'),
           Runtime=as.numeric(Number.Samples)*36/60,             
           Rate=100,
           Cost=Runtime*Rate) %>% 
    mutate(prep.flag = grepl("prep", Merge, ignore.case = T)) %>% 
    select(Lab, Person, Date,Number.Samples, Runtime, Rate, Cost, Recharge.ID,Fund.Manager,Fund.Manager.Email,Fund.Manager.Address,prep.flag,Merge) #%>% 
    #filter(!(is.na(Runtime)))
  
  colnames(report)=c('Lab','Contact', 'Date run','Samples Run','Runtime (h)','Approved Rate ($/h)','Cost ($)', 'Recharge ID', 'Fund Manager','Fund Manager\'s Email','Fund Manager\'s Address','prep_flag','Merge')
  write.csv(report, paste0(paste('Metabolomics Report',yr,sep='-'),'.csv'))
}


#file = "/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/DATASETS LOG Nov 8 2021 - ADJUSTED.xlsx"
#file = "/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/DATASETS LOG - Feb 5 2022.xlsx"
file = "/Users/tgraeber/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/DATASETS LOG - Aug 23 2022.xlsx"


monthly_report_new(08, 2019, file)
monthly_report_new(08, 2020, file)
monthly_report_new(08, 2021, file)
monthly_report_new(08, 2021, file)
monthly_report_new(09, 2021, file)
monthly_report_new(10, 2021, file)
monthly_report_new(11, 2021, file)
monthly_report_new(12, 2021, file)
monthly_report_new(01, 2022, file)

yearly_report_new(2019, file)
yearly_report_new(2020, file)
yearly_report_new(2021, file)
yearly_report_new(2022, file)


report <- report %>% mutate(Date = ymd(`sample run date (started)`)) 
  
report$Date

mdy(report$`sample run date (started)`)

ymd(noquote(report$Date_temp))
month(ymd(noquote(report$Date_temp)))



mdy("1/1/1998")


Date = mdy("4/1/17")
month(Date)

report[,"sample run date (started)"]
excel_numeric_to_date(report[,"sample run date (started)"])

x <- timeDate(c("1/1/1998 3:05:23.4", "5/10/2005 2:15:11.234 PM")) 
mdy(x) 
hms(x) 
wdydy(x) 

report %>% mutate(Date = mdy(Date_temp))

  