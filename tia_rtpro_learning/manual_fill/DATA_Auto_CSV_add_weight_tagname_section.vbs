' DATA_Auto_CSV manual patch: add one DATA1 record field for weighing instrument.
' Paste/edit this only in the existing TagName section.
'
' 1. Change:
'    Dim TagName(8),iLen
'    to:
Dim TagName(9),iLen

' 2. Keep the existing TagName(0)..TagName(8) lines unchanged.
'    Add this line immediately after TagName(8) = "DATA1\露点温度":
TagName(9) = "DATA1\称重仪"
