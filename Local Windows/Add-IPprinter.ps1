# This script adds a printer to a machine via a direct IP connection.
# If you need print job auditing; consider using a print server, enabling logging on the printer if available, or a tool like PaperCut

# Add an IPP/WSD or TCP-IP port Printer and assign the Microsoft IPP Class Driver
$PrinterName1 = "Printer_Name"
$PrinterIP1 = "PrinterIP"
$PortName1 = "PrinterIP_Intune"
$DriverName = "Microsoft IPP Class Driver"

Add-PrinterPort -Name $PortName1 -PrinterHostAddress $PrinterIP1
Add-Printer -Name $PrinterName1 -DriverName $DriverName -PortName $PortName1