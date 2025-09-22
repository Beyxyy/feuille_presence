from urllib.request import urlretrieve
from datetime import datetime
import zoneinfo
import re
import sys 
from docx import Document

#url = input("entrer l'url générer sur ADE")
filename = "export_ade.ics"
#urlretrieve(url, filename)
template = Document("template.docx")
exported_ade_content = open(filename)
exported_ade_content = exported_ade_content.read()

str_array = exported_ade_content.split("BEGIN:VEVENT")
json = []

for string in str_array :
    try : 
        # start = re.search('DTSTART.*', str).group()
        start = re.search('DTSTART.*', string)
        end = re.search('DTEND.*', string)
        summary = re.search('SUMMARY.*', string)
        teacher = re.search('DESCRIPTION.*', string)
        if start and end and summary and teacher: 
            formated_start_date = datetime.strptime(start.group().split("DTSTART:")[1], "%Y%m%dT%H%M%SZ").replace(tzinfo=zoneinfo.ZoneInfo("UTC"))
            formated_start_date = formated_start_date.astimezone(zoneinfo.ZoneInfo("Europe/Paris"))
            formated_end_date   = datetime.strptime(end.group().split("DTEND:")[1], "%Y%m%dT%H%M%SZ").replace(tzinfo=zoneinfo.ZoneInfo("UTC")).astimezone(zoneinfo.ZoneInfo("Europe/Paris"))
            formated_end_date   = formated_end_date.astimezone(zoneinfo.ZoneInfo("Europe/Paris"))
            duration = formated_end_date - formated_start_date
            duration_string = str(duration).split(":")
            cours = {
                "date" : formated_start_date.strftime("%d/%m"),
                "start" : formated_start_date.strftime("%H:%M"),
                "end" : formated_end_date.strftime("%H:%M"),
                "summary" : summary.group().split("SUMMARY:")[1],
                "teacher" : teacher.group().split("\\n")[-2],
                "duration" : duration_string[0]+":"+duration_string[1]
            }
            json.append(cours)
    except Exception : 
        print("votre fichier *.ics n'est pas valide")
        sys.exit()

        
current_row = 1
for cours in json : 
    template.tables[0].cell(current_row, 0).text = cours["date"]
    template.tables[0].cell(current_row, 1).text = cours["summary"]
    template.tables[0].cell(current_row, 2).text = cours["start"]+"-"+cours["end"]
    template.tables[0].cell(current_row,3).text = cours["teacher"] 
    template.tables[0].cell(current_row, 6).text=cours["duration"]
    current_row+=1
template.save("new_doc.docx")
#paris_date = datetime.strptime().astimezone(zoneinfo.ZoneInfo("Europe/Paris"))


