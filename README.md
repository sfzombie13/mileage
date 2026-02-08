# mileage
takes input from a workmarket pdf of invoices and outputs the location sorted by invoice number, then gives you the mileage from your selected location.  supports multiple users with a persistent json file.

when it first runs, it looks for the json file and if there is none it asks to create a user.  then it asks for the location of that user.  next it will ask if you want to use the default or a temporary locaion.  it writes the xlsx file putting the invoice number in the first column, then it puts the location in the next column and adds a third for mileage with a '0' for all locations.  if it finds a different year, it makes another xlsx for that year.  then it goes through and caculates the mileage from the user's preference and changes the '0' to the real value and totals it.  

not really valuable to anyone unless they use workmarket and export the invoices to a pdf or the input is adjusted in the script.
