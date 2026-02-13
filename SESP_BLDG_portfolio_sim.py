
import portfolio_functions as fn

#GLOBAL VARIABLES

YEARS = (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24) #years from starting point
MIN_ROW = 2
budget = (500000, 1000000, 1500000, 2000000, 2500000, 3000000, 3500000)
DISCOUNT_RATE = 0.025 #assume 2.5% - we can also vary this and see effect
FILE = 'Master_Dataset - Copy.xlsx'

#MAIN

for b in budget:

    ds = fn.simulate(yrs=YEARS, budget=b, rate=DISCOUNT_RATE,file=FILE)

    fn.excel_write(all_data=ds, rate=DISCOUNT_RATE, budget=b, file=FILE)

#user interface - select folder to put results into
#select budget, select dataset to use, discount rate, number of years
#differnet sorting functions - higher order function