#MODULES
import openpyxl as op
import copy
from datetime import date

#GLOBAL VARIABLES
ERR = 1E-6 #cannot test float for 0, define error margin instead

#CLASSES
class Building:   #BR is building-retrofit permutation

    def __init__(self, building_type, upgrade, energy, cost, quantity):
        self.typ = building_type
        self.upg = upgrade
        self.cst = cost
        self.nrg = energy   #energy reduction
        self.qty = quantity
        if energy <= ERR and energy >= - ERR:
            self.cef = 0
        else:
            self.cef = cost / energy
    def recalc(self):#instance method to recalculate attributes if one changes
        if self.nrg <= ERR and self.nrg >= -ERR:
            self.cef = 0
        else:
            self.cef = self.cst / self.nrg
    #fn to recalc attributes if one changes

#FUNCTIONS
def excel_prop(wb_name:str, init_sheet:str):

    """
    Reads excel file and assigns workbook, worksheet, header, and results sheet to variables
    
    :param wb_name: Name of the dataset workbook
    :type wb_name: str

    :param init_sheet: Name of the sheet containing the data before retrofits are chosen
    :type init_sheet: str

    """
    #Set Up Excel File

    wb = op.load_workbook(wb_name, read_only=False, data_only=True)
    
    ws = wb[init_sheet]

    header = []
    for cell in ws[1]:
        header.append(cell.value)

    #dynamically determine the max row to look in
    max_row_num = ws.max_row
    for row_num in range(1, ws.max_row + 1):
        if all(ws.cell(row_num, col).value is None for col in range(1, ws.max_column + 1)):
            max_row_num = row_num - 1
            break

    return (header, wb, ws, max_row_num)

def zero(value, err = ERR):
    if value is None:
        return True
    else:
        return -err <= value <= err

def building_list (min_row:int, max_row:int, ws, header):

    """
    Takes an openpyxl worksheet object, and the values of the column headers, iterates through each row of the worksheet
    creates an instance of the buildings class for each row and assigns the attributes by matching the column header with the attribute of the buildings class
    returns a list of all instances created
    
    :param min_row: integer value for the minimum row to include in the search
    :param max_row: integer value for the maximum row to include in the search
    :param ws: openpyxl worksheet object
    :param header: a list of a values in the first row of the worksheet
    """

    buildingList = []   #init list of buildings and return completed list

    for row in ws.iter_rows(min_row, max_row, values_only=True):
        for index, value in enumerate(row):

            header_value = header[index]
            if header_value == 'Building Type':
                building_type_local = value
            elif header_value == 'Retrofit Type':
                upgrade_local = value
            elif header_value == 'Annual Energy Reduction (GJ)':
                if zero(value):
                    energy_local = 0
                else:
                    energy_local = float(value)
            elif header_value == 'Cost ($)':
                if zero(value):
                    cost_local = 0
                else:
                    cost_local = float(value)
            elif header_value == 'Number of Buildings':
                if zero(value):
                    quantity_local = 0
                else:
                    quantity_local = float(value)
            else:
                None

        b = Building(building_type_local, upgrade_local, energy_local, cost_local, quantity_local)

        buildingList.append(b)
    
    return buildingList

def create_no_upg_map(cef_list):
    """
    Maps building types to their 'No Upgrade' instances
    
    :param building: building object of iterest
    :param cef_list: list of all building objects
    """
    return {inst.typ:inst for inst in cef_list if inst.upg =='No Upgrade'}
        
        #add case for not found

def portfolio(buildingList, annual_budget):
    """
    Given a list of buildings, determine the greatest number of the most cost effective retrofits 
    that can be selected given a budget, adjust the quantity of each building which is an attribute
    return a list of buildings sorted by cost effectiveness, with adjusted quantities
    
    :param buildingList: list of building objects
    :param annual_budget: budget, type float
    """
    
    remaining_budget = annual_budget

    #create new list of buildings organized by cost effectiveness descending
    cef_list = sorted(buildingList, key=lambda building:building.cef)

    no_upg_map = create_no_upg_map(cef_list)
    
    for building in cef_list:
        
        if building is None:
            break
        elif building.upg == 'No Upgrade':
            continue

        no_upg_bldg = no_upg_map.get(building.typ)

        #max_n is quantity of building with no upgrade
        max_n = int(no_upg_bldg.qty)

        #Calc number of buildings affordable, but not greater than max number of buildings
        retrofit_qty = min(int(remaining_budget/building.cst), max_n)

        building.qty += retrofit_qty
        no_upg_bldg.qty = max_n - retrofit_qty
        remaining_budget -= retrofit_qty * building.cst

        if remaining_budget < ERR:
            break

    return cef_list

def simulate(rate = 0.025, budget = 1000, yrs = (1, 2, 3), min_row = 2, file = 'Sample_Dataset.xlsx'):
    """
    Creates a dictionary of lists for each year, simulating cost discounting.
    
    :param rate: Discount Rate as a float
    :param yrs: Total number of years from starting point to simulate, default is (1, 2, 3)
    :param min_row: Minimum row in excel sheet to read data from, default is 2
    :param max_row: Maximum row in excel sheet to read data from, default is 3
    :param file: String, name of the excel file where the raw data from energy simulations is stored
    :param sheet: String, name of the excel worksheet where the raw data from energy simulations is stored
    """
    #load workbook to get all sheets
    wb = op.load_workbook(file, read_only=False, data_only=True)
    
    # Dictionary to store results for all sheets
    all_sheets_data = {}

    for sheet in wb.sheetnames:

        #get properties of excel workbook to read the buildings list
        xl_prop = excel_prop(file, sheet)
        
        dataset = {}
        #set up dataset
        
        dataset[0] = building_list(min_row, xl_prop[3], xl_prop[2], xl_prop[0])

        for yr in yrs:
            #create a building list for each year
            temp_list = copy.deepcopy(building_list(min_row, xl_prop[3], xl_prop[2], xl_prop[0])) #min row, max row, ws, header, creates list of buildings from excel
            
            #update the costs with discounted costs
            for bldg in temp_list:
                bldg.cst = bldg.cst / (pow((1 + rate), yr)) #looking for todays value for the cost 20 years from now
                #object method to recalculate all attributes if one changes
                bldg.recalc()
            #initialize the dictionary of lists containing buildings
            dataset[yr] = temp_list

        prev_portfolio = None

        for yr in yrs:
            if prev_portfolio is None:
                dataset[yr] = portfolio(dataset[yr], budget)
            else:
                carryover = copy.deepcopy(prev_portfolio)

                cost_map = {(b.typ, b.upg): b.cst for b in dataset[yr]}

                for bldg in carryover:
                    key = (bldg.typ, bldg.upg)
                    if key in cost_map:
                        bldg.cst = cost_map[key]
                        bldg.recalc()

                dataset[yr] = portfolio(carryover, budget)

            prev_portfolio = dataset[yr]
            
        all_sheets_data[sheet] = dataset

    return all_sheets_data

def excel_write(all_data={}, rate=0.025, budget=1000, file='dataset.xlsx'):

    """
    workbook - dataset version - budget, discount rate
    worksheet - contains all years

    file name convention

    """

    #create new workbook - write results into a different workbook
    wb = op.Workbook()

    #create new worksheet with budget and discount rate
    #create a guide to read results or like write in budget and discount rate at top
    #write in header row
    
    wb.remove(wb.active)

    for sheet, dataset in all_data.items():

        ws = wb.create_sheet(title=sheet)

        ws.append([file.removesuffix('.xlsx')])
        ws.append(['Budget:', str(budget), 'Discount Rate:', str(rate)])
        ws.append(['Note: Quantity is not # buildings assigned, it is total existing by the specified year'])
        
        # Header row starts at row 4
        header_row = 4
        ws.append(['Year',
                'Type',
                'Upgrade',
                'Cost ($)',
                'Energy Savings per Building (GJ)',
                'Cost-Effectiveness($/GJ)',
                'Total Quantity',
                'Total Energy Savings (GJ)', 'Total Cost ($)'])

        data_start_row = header_row + 1
        current_row = data_start_row

        for year, buildingsList in dataset.items():

            for building in buildingsList:
                # Calculate total energy savings
                total_energy_savings = building.qty * building.nrg
                total_cost = building.qty * building.cst
                
                ws.append([
                    year, 
                    building.typ, 
                    building.upg, 
                    building.cst, 
                    building.nrg, 
                    building.cef, 
                    building.qty,
                    total_energy_savings, total_cost])
                current_row += 1

        # Create table if there's data
        if current_row > data_start_row:
            # Table range from header to last data row
            table_ref = f"A{header_row}:I{current_row - 1}"
            
            # Remove spaces from sheet name for table name (Excel requirement)
            table_name = sheet.replace(" ", "_")
            
            # Create table with a style
            table = op.worksheet.table.Table(displayName=table_name, ref=table_ref)
            
            # Add a default table style
            style = op.worksheet.table.TableStyleInfo(
                name="TableStyleLight8",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False
            )
            table.tableStyleInfo = style
            
            # Add the table to the worksheet
            ws.add_table(table)

    wb.save(f'{file.removesuffix('.xlsx')}_b{str(budget/1000000)}M_r{str(rate).replace('.', '-')}_{str(date.today())}.xlsx')