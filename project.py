from selenium import webdriver 
from selenium.webdriver.common.by import By

from bs4 import BeautifulSoup
import json
import ftfy
import unicodedata
import re

import csv
import openpyxl
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment


def main():
    parsed_data = fetch_and_parse_data()
    print(save_data_json(parsed_data, "remoteok_api.json"))
    print(save_data_csv(parsed_data, "remoteok_api_data.csv"))
    print(save_data_xlsx(parsed_data, "remoteok_api_data.xlsx"))
    print("REMOTEOK.COM HAS BEEN SCRAPED SUCCESSFULLY.")


def fetch_and_parse_data() -> list:
    # select driver and send get request
    driver = webdriver.Firefox()
    driver.get("https://remoteok.com/api")
    
    # click the element and extract the raw data 
    raw_data_tab_elem = driver.find_element(By.ID, "rawdata-tab")
    raw_data_tab_elem.click()
    raw_data_text_elem = driver.find_element(By.TAG_NAME, "pre")
    raw_data_text = raw_data_text_elem.text

    # converting data obtained as a string into json
    raw_data = json.loads(raw_data_text)[1:]    # stripping off the first entry of array containing API Terms 
    # of Service

    # parsing the raw data to be returned as json
    parsed_data = [0] * len(raw_data)
    for i in range(len(raw_data)):
        entry = raw_data[i]
        final_des = string_parser(entry["description"])

        # saving the parsed entry into parsed array
        parsed_data[i] = {
            "Position Name": entry["position"],
            "Company Name": entry["company"],
            "Date": entry["date"],
            "Location": entry["location"] if entry["location"] else "Remote",
            "Description": final_des,
            "Salary (min)": entry["salary_min"] if entry["salary_min"] else "Not Available",
            "Salary (max)": entry["salary_max"] if entry["salary_max"] else "Not Available",
            "Apply URL": entry["apply_url"],
            "Post URL": entry["url"],
            "Tags": entry["tags"]
        }
    
    return parsed_data


def string_parser(string: str) -> str:
    # parsing the description using Beautiful Soup, ftfy, unicodedata and re
    description = BeautifulSoup(string, "html.parser").get_text(separator=" ", strip=True)
    fixed_description = ftfy.fix_text(description)
    clean_des = unicodedata.normalize("NFKD", fixed_description).encode("ascii", "ignore").decode("ascii")
    final_des = re.sub(r"\n|\"" ,"" ,clean_des) 
    return final_des


def save_data_json(data: list, filename: str) -> str:
    # using with open and json.dump to write data into json file
    with open(filename, "w") as json_file:
        json.dump(data, json_file, indent=4)
    
    return "Data has been successfully saved into JSON file."


def save_data_csv(data: list, filename: str) -> str:
    # using with open and csv to write data into csv file
    with open(filename, "w", newline="") as csv_file:
        # specifying the fields of csv file and writing its header
        fields = list(data[0].keys())[:-1]
        writer = csv.DictWriter(csv_file, fieldnames=fields)
        writer.writeheader()

        for entry in data:
            writer.writerow({field: entry[field] for field in fields})
            
    return "Data has been successfully saved into CSV file."


def save_data_xlsx(data: list, filename: str) -> str:
    # instantiating the workbook and sheet to save the data
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "RemoteOkAPIData"
    sheet.freeze_panes = "A2"

    # setting the headers and normal cells font and alignments
    headers_font = Font(name="Times New Roman", size=12, bold=True)
    normal_font = Font(name="Times New Roman", size=12)
    apply_hyper_font = Font(name="Times New Roman", size=12, bold=True, color="0000ee", underline="single")
    name_hyper_font = Font(name="Times New Roman", size=12, bold=True, color="0000ee")
    cell_align = Alignment(horizontal="center", vertical="center")

    # inserting the sheet headers
    headers = list(data[0].keys())[:-1]
    for i in range(len(headers)):
        if headers[i] == "Post URL":
            continue
        heading_cell = sheet.cell(row=1, column=i+1)
        heading_cell.value = headers[i]
        heading_cell.font = headers_font
        heading_cell.alignment = cell_align
    
    # inserting the normal data cells into sheet and managing their formats
    for j in range(len(data)):
        for k in range(len(headers)):
            if headers[k] == "Post URL":
                continue
            normal_cell = sheet.cell(row=j+2, column=k+1)
            if headers[k] == "Position Name":
                normal_cell.value = data[j][headers[k]]
                normal_cell.hyperlink = data[j]["Post URL"]
                normal_cell.font = name_hyper_font
            elif headers[k] == "Apply URL":
                normal_cell.value = "Apply Now"
                normal_cell.hyperlink = data[j][headers[k]]
                normal_cell.font = apply_hyper_font
            elif headers[k] == "Description":
                normal_cell.value = f"{data[j][headers[k]][:25]}..."
                normal_cell.font = normal_font
                normal_cell.comment = Comment(text=data[j][headers[k]], height=850, width=1000, author="")
            else:
                normal_cell.value = data[j][headers[k]]
                normal_cell.font = normal_font
            normal_cell.alignment = cell_align

            # adjusting the column widths
            new_width = len(str(normal_cell.value))
            col_width = sheet.column_dimensions[get_column_letter(k + 1)].width
            if headers[k] == "Description":
                new_width = 25
            if new_width > col_width:
                sheet.column_dimensions[get_column_letter(k + 1)].width = (new_width + 2) * 1.2
            # sheet.column_dimensions[get_column_letter(k + 1)].width = cell_width
    
    wb.save(filename)
    return "Data has been successfully saved to Excel file."


if __name__ == "__main__":
    main()
