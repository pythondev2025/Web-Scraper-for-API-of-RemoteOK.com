# Web Scraper for API of RemoteOK.com
#### Video Demo:  https://drive.google.com/file/d/1cvGT-jbFQLvuYDrbNkixulSfCUCsWQrp/view?usp=drive_link
#### Description:
```TL;DR``` - Data is scraped from the API of [remoteok.com](https://remoteok.com) which is [remotek.com/api](https://remoteok.com/api/), parsed and then saved into JSON, CSV and Excel file formats.
### About Remote OK
 Remote OK® is the #1 Remote Job Platform and has 1,129,354+ remote jobs as a Developer, Designer, Copywriter, Customer Support Rep, Sales Professional, Project Manager and more! Find a career where you can work remotely from anywhere.

### Installing Dependencies
- When we talk about the dependencies of this project, then Firefox needs to be installed. It can downloaded by following [this link](https://www.firefox.com/en-US/thanks/) and then be easily installed by following on-screen instructions.
- Inorder to install rest of the required dependencies, you need to have the [Python](https://www.python.org/downloads/) installed on your device and then, following dependencies need to be installed using pip using your terminal. Change your current directory to the Project directory containing ```"requiremnts.txt"``` and then type the following command into your terminal:
```bash
pip install requirements.txt
```
If its giving Permission issues in Linux, then you can try this command in your terminal:
```bash
sudo pip install requirements.txt
```

## 1. Data being fetched and parsed:
Following data is being scraped and parsed from [remoteok.com/api](https://remoteok.com/api/) and then saved into CSV, JSON and Excel file formats:
- Position Name 
- Company name 
- Posting Date 
- Location 
- Description
- Salary (min)
- Salary (max)
- Post URL 
- Apply URL
- Tags (to be saved into JSON file only)


## 2. Scraping and Parsing of data
First of all, data is scraped from [remoteok.com/api](https://remoteok.com/api) in the way that ```selenium.webdriver.Firefox``` is selected as driver. Then data was scraped from its API using ```driver.get``` method. After that, this raw text was converted into array of dictionaries(JSON) using ```json.loads``` method.<br>
The Job Description for each of its entry was totally unordered and had different type of encodings in it. so thats why ``````string_parser`````` function is being used for parsing and cleaning that string. <br>
In the ```string_parser``` function, it takes input, the unordered string and returns the parsed string into to the ```final_des``` of ```fetch_and_parse_data```. <br>
We used 4 different methods for parsing this string.
- Firstly, ```html.parser``` of ```BeautifulSoup``` is used for parsing any html in the string.
- Secondly, ```ftfy``` (Fixes Text for You) was used for fixing its problems with Unicode.
- At last, it was further cleaned using ```unicodedata``` and ```re```.<br>

Each entry of raw data is iterated through the ```for``` loop, Job Description is parsed through and in the end parsed data is added into ```parsed_data``` array, which was initially the null array of having the length equal to array of ```raw_data```. In the end, after the iteration through all the entries, ```parsed_data``` is being returned in the form of JSON (array of dictionaries).

## 3. Saving data into JSON file
We used the ```with``` along with the ```open``` function to save the parsed data into ```"remoteok_api.json"```. We used the ```save_data_json``` function for this purpose which takes in 2 arguments: ```parsed_data``` and ```filename```. We passed 2 arguments to the ```open``` function, first one is ```filename``` and 2<sup>nd</sup> one is ```"w"``` argument being passed as we're writing parsed data into ```"remoteok_api.json"```.<br>
We used ```json.dump``` to write the data into ```.json``` file. ```data``` is parsed data, ```json_file``` is the file in which the data would be stored and we're using ```indent=4```, so that the JSON data would be clearly readable. Next, we will discuss saving of data into CSV file.


## 4. Saving data into CSV file
We used ```save_data_csv``` function to save the data into CSV file. It takes in ```data``` in the form of array and ```filename```. Similarly, we used ```with``` and ```open``` function to open the ```csv_file```. It takes in the extra argument ```newline=""``` to remove the extra lines while writing rows of data into CSV file.
We declared the ```fields``` of the data, which are basically the headers/fieldnames of the data being stored. ```Tags``` wouldn't included in the CSV file. We use the ```keys``` of the first dictionary of the array in the form of array as ```fields```. We would use ```csv.DictWriter``` to write headers as well rows into CSV file. It takes in the ```csv_file``` to write data and ```fields``` as ```fieldnames```. <br>
On the top of CSV file, we would write the headers using ```writer.writeheader``` which would be ```fieldnames```. The headers would be same ```keys``` for every entry (```dictionary```) of the array of data. Now, we would iterate thorugh every ```entry``` of ```data``` and write every row of data into csv using ```writer.writerow```. ```fields``` are iterated using the ```for``` loop and each dictionary represents a single row. ```fields``` here are the keys of dictionary which are also headers of CSV file. It would be written in the way that ```key``` of the dictionary would be ```fieldname``` and its value would be the particular ```value``` of key. Each entry represented be the dictionary would be every single row of the data filling in the ```"remoteok_api_data.csv"``` iteratively.

## 5. Saving data into Excel file

In ```save_data_xlsx```, we would save data into Excel file usng ```openpyxl```. It takes in ```data```which is ```parsed_data``` and ```filename``` which is ```"remoteok_api_data.xlsx"``` .
### 5.1. Instantiating the ```Workbook```
Firstly, we instantiate the excel workbook(```wb```) using ```openpyxl.Workbook```. Active sheet would be used for inserting parsed data into excel file and we would select it using ```wb.active```. ```"RemoteOkAPIData"``` would be assigned as title of sheet using ```sheet.title```. We would freeze the first row of sheet using ```sheet.freeze_panes``` by assigning it ```"A2"```. So, the first header row would be fixed one.

### 5.2. Setting sheet font and alignment
In this section, we would create the isntances of ```openpyxl.styles.Font``` and ```openpyxl.styles.Alignment``` for assigning these instances to the cells in the next section. Font names, sizes, colors and alignments are being assigned to instances in this section. 
### 5.3. Assigning sheet headers
  Array of sheet headers would be created using this statment: 
  ```python
  headers = list(data[0].keys())[:-1]
  ```
  We would iterate through the headers to assign their values to the cells. ```"Post URL"``` would not be used as header along with the ```"Tags"``` as it would be used along with the ```"Position Name"``` as the hyperlink. 
  ```python 
if headers[k] == "Post URL":
    continue
```

As the header would assigned the values of different columns of 1<sup>st</sup> row so ```row=1``` and ```column=i+1``` as it starts its index from 1 rather than 0.  
```python
heading_cell = sheet.cell(row=1, column=i+1)
heading_cell.value = headers[i]
heading_cell.font = headers_font
heading_cell.alignment = cell_align
```
```heading_cell``` would be selected as cell and then ```value```, ```font``` and ```alignment``` of cell would be assigned using.
In this way, the headers would be set. 

### 5.4. Inserting data into cells
At last, we would insert data into the cells. Firstly, we would iterate through each row (dictioary) of the ```data```(array) and within this each row, we would iterate through each key(column) to enter the particular values into the cells.
<br>
 As already specified, ```"Post URL"``` would not be used as separate column, but along with the ```"Position Name"```. First row would consist of headers and also its index starts from 0 for both the cases (```row``` and ```column```).
 Then cell would be assigned for each column iteration:
 ```python
normal_cell = sheet.cell(row=j+2,column=k+1)
```
```"Position Name"``` values along with the its ```hyperink``` (value of ```"Post URL"```) and ```font``` instance would be set.
```python
if headers[k] == "Position Name":
  normal_cell.value = data[j][headers[k]]
  normal_cell.hyperlink = data[j]["Post URL"]
  normal_cell.font = name_hyper_font
```
Almost, same is the case for values of ```"Apply URL"```. However, comments are used for displaying the larger ```"Description"``` value for each row. Then rest of the cells along with their values and font are set. After that, ```alignment``` of cells would set to ```horizontal="center"``` and ```vertical="center"``` .
```python 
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
```
<br>In the end, width of each of the column would be fixed according to the width of the cell within the each iteration. if ```m``` is the no. of rows and ```n``` is the no. of columns then, the total no. of times, column width is being fixed would be ```O(mn)``` times, if we consider it with aspect to algorithmic point of view.
<br>

```python
new_width = len(str(normal_cell.value))
col_width = sheet.column_dimensions[get_column_letter(k + 1)].width
if headers[k] == "Description":
  new_width = 25
if new_width > col_width:
  sheet.column_dimensions[get_column_letter(k + 1)].width = (new_width + 2) * 1.2
```
At last, workbook would be saved using ```wb.save``` with the ```filename```. 
```python
wb.save(filename)
```
## 6. Unittests for this Web Scraper
Five unittests are being used for testing each of the core function of the project, and they are tested using pytest. <br>For this purpose, you would have to install the ```pytest``` using ```pip```, by putting this simple command in your terminal:
```bash
pip install pytest
```
It would work fine in Windows, but if its giving Permission issues in Linux, then you can try this command:
```bash
sudo pip install pytest
```
>Note: Before moving on to unittests, remember to install dependencies mentioned in the start, unittests would not be working properly.

For running the unittests, change yor current directory into the one where your project is located and then type this command into terminal:
```bash 
pytest test_project.py
```
And this kind of terminal screen would be shown after completion of unittests.

```bash
collected 5 items

test_project.py .....                                                                                                                         [100%]

================================================================ 5 passed in 17.55s ================================================================
```

