import numpy as np

evergreen_sheet = """
Jose Minaya
American Express
BNY
Churchill
Nuveen
Syska
TIAA
AECOM
Blackrock
Boston Consulting Group
ConEd
Cullen and Dykman
Dubeck/McCall
Hudson Meridian
KPMG
Kuster
Mahon, Arthur '55
Meloro '86
NYSE
PWC
Rathgeber  '70
Thornton Tomasetti
Turner Construction
Wells Fargo
Follett (Campus Bookstore)
Aprey
Bank of America
Center Partners Mgmt LLC
iCapital
Stephen Potter
Psaros
MidOcean 
Prosek
7X24
Eversheds Sutherland
Garcia, Blocker,Dolores/Teach for America
Gensler
Schott, Stephen/CAPTRUST
Scotiabank
InvestCorp
Alardhi, Mohammed
Callodine Capital/James Morrow
Cardinal Hayes
Farrell, Robert
Flowers by Philip
JDC
Jonas, Andrew
New York Building Foundation
Mauriello
"""

evergreen_sheet = evergreen_sheet.strip().split()

my_sheet = """
7X24
AECOM
American Express
Aprey
Bank of America
Blackrock
BNY
Cardinal Hayes
Schott, Stephen/CAPTRUST
Callodine Capital/James Morrow
Center Partners Mgmt LLC
Churchill
Cullen and Dykman
Dubeck/McCall
Eversheds Sutherland
Farrell, Robert
Flowers by Philip
Follett (Campus Bookstore)
Gensler
Garcia, Blocker,Dolores/Teach for America
Hudson Meridian
iCapital
InvestCorp
JDC
KPMG
Kuster
Mahon, Arthur '55
MidOcean
Meloro '86
New York Building Foundation
Nuveen
Prosek
Psaros
Rathgeber '70
Stephen Potter
Syska
Thornton Tomasetti
Alardhi, Mohammed
ConEd
Farrell, Robert
Scotiabank
Wells Fargo
TIAA
Turner Construction
Jose Minaya
PWC
Boston Consulting Group
NYSE
Jonas, Andrew
Mauriello
"""

my_sheet = my_sheet.strip().split()

array_diff = np.setdiff1d(evergreen_sheet, my_sheet)
array_diff_2 = np.setdiff1d(my_sheet,evergreen_sheet)

print("Difference between arrays:", array_diff) 
print("Difference between arrays:", array_diff_2)
print(f"List of objects in Evergreen: {len(evergreen_sheet)}")
print(f"List of objects in my sheet: {len(my_sheet)}")