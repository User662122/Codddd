VERSION 5.00
Begin VB.Form frmVatForm
   Caption         =   "frmVatForm"
End
Attribute VB_Name = "frmVatForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmVatForm (Forms/Reports_Registers_Stock_Tax/frmVatForm.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 5)
' =============================================================================

Private mRs As ADODB.Recordset
Private mSql As String

Private Sub Proc_01300590()
    mRs = App.Path & "\VATFORMS\"
End Sub

Private Sub Proc_013006d0()
    ctl_304.WindowTitle = ctl_304.Value
    ctl_304.Value = 1500
    ctl_304.Value = 7000
    ctl_304.Value = 1500
    ctl_304.Value = "FORM-101"
    ctl_304.Value = "Application for certificate of registration under section 21 & 22"
    ctl_304.Value = "F101"
    ctl_304.Value = "FORM-101-A "
    ctl_304.Value = "Details of additional place of business / godowns in gujarat State"
    ctl_304.Value = "F101A"
    ctl_304.Value = "FORM-101-B "
    ctl_304.Value = "Address of branches / godowns located outside Gujarat State"
    ctl_304.Value = "F101B"
    ctl_304.Value = "FORM-101-C "
    ctl_304.Value = " Partculars of partners / directors / persons responsible for the business"
    ctl_304.Value = "F101C"
    ctl_304.Value = "FORM-101-D "
    ctl_304.Value = "Partners / Directors / Persons responsible details"
    ctl_304.Value = "F101D"
    ctl_304.Value = "FORM-101-E"
    ctl_304.Value = "Additional Information of Business"
    ctl_304.Value = "F101E"
    ctl_304.Value = "FORM-103"
    ctl_304.Value = "Application for cancellation of regisration"
    ctl_304.Value = "F103"
    ctl_304.Value = "FORM-105"
    ctl_304.Value = "Security under section 28 and 67 (16)"
    ctl_304.Value = "F105"
    ctl_304.Value = "FORM-106"
    ctl_304.Value = "Declaration / Revised Declaration regarding Manager of the business"
    ctl_304.Value = "F106"
    ctl_304.Value = "FORM-107"
    ctl_304.Value = "Revised Declaration regarding bank accounts"
    ctl_304.Value = "F107"
    ctl_304.Value = "FORM-108"
    ctl_304.Value = "Statement of goods held in stock 31st March 2005"
    ctl_304.Value = "F108"
    ctl_304.Value = "FORM-201"
    ctl_304.Value = "Monthly Return (Sub rule (2) and (4) of rule 19)"
    ctl_304.Value = "F201"
    ctl_304.Value = "FORM-201 A"
    ctl_304.Value = "Appendix to form 201 - List of sale of goods against tax invoice in the state"
    ctl_304.Value = "F201A"
    ctl_304.Value = "FORM-201 B"
    ctl_304.Value = "Appendix to form 201 - List of purchase of goods in the state"
    ctl_304.Value = "F201B"
    ctl_304.Value = "FORM-201 C"
    ctl_304.Value = "Appendix to form 201 - Balance of stock at the end of the tax period ending on ----"
    ctl_304.Value = "F201C"
    ctl_304.Value = "FORM-202"
    ctl_304.Value = "Quarterly / Annual Return for R-D who have been granted permission to pay lumsum tax under section 14(1)"
    ctl_304.Value = "F202"
    ctl_304.Value = "FORM-203"
    ctl_304.Value = "Monthly Return of Incentives"
    ctl_304.Value = "F203"
    ctl_304.Value = "FORM-204"
    ctl_304.Value = "Monthly Return of Determent of tax"
    ctl_304.Value = "F204"
    ctl_304.Value = "FORM-205"
    ctl_304.Value = "Annual Return"
    ctl_304.Value = "F205"
    ctl_304.Value = "FORM-207"
    ctl_304.Value = "Challan (Rule 23)"
    ctl_304.Value = "F207"
    ctl_304.Value = "FORM-210"
    ctl_304.Value = "Application for permission to pay Lum Sum Tax in lieu cf tax under section 14"
    ctl_304.Value = "F210"
    ctl_304.Value = "FORM-211"
    ctl_304.Value = "Permission for payment of Lum Sum tax under section 14"
    ctl_304.Value = "F211"
    ctl_304.Value = "FORM-306"
    ctl_304.Value = "Application for provisional return under section 37"
    ctl_304.Value = "F306"
    ctl_304.Value = "FORM-402"
    ctl_304.Value = "Declaration under section 68 (Rule 51 (1))  (For movement of goods within in the state or goods moving outside the state)  "
    ctl_304.Value = "F402"
    ctl_304.Value = "FORM-403"
    ctl_304.Value = "Declaration under section 68 (Rule 51 (2))  (For goods entering in to the State from outside the State)"
    ctl_304.Value = "F403"
    ctl_304.Value = "FORM-404"
    ctl_304.Value = "Application for issue of transit pass under sub section 1 of section 69 (Rule 52(1))"
    ctl_304.Value = "F404"
    ctl_304.Value = "FORM-405"
    ctl_304.Value = "Transit pass under section 69 (1) (Rule 52(2))"
    ctl_304.Value = "F405"
    ctl_304.Value = "FORM-501"
    ctl_304.Value = "Appeal or second Appeal under section 63 (Rule 54(3))"
    ctl_304.Value = "F501"
    ctl_304.Value = "FORM-502"
    ctl_304.Value = "Application for Revision under section 75 (Rule 52(4))"
    ctl_304.Value = "F502"
    ctl_304.Value = "FORM-601"
    ctl_304.Value = "Application for enrollment as a sales tax practitioner (Rule 59 (2))"
    ctl_304.Value = "F601"
    ctl_304.Value = "FORM-603"
    ctl_304.Value = "Authorisation under section 81 of the G VAT 2003 to the CA or STP (Rule 60 (2))"
    ctl_304.Value = "F603"
    ctl_304.Value = "FORM-604"
    ctl_304.Value = "Authorisation under section 81 of the G VAT 2003 to relative of or a person regularly employed by a dealer (Rule 60 (1))"
    ctl_304.Value = "F604"
    ctl_304.Value = "FORM-704"
    ctl_304.Value = "Declaration under section 57 A and 57 B by any person responsible for paying specified sale price to a contractor for carrying out any works in pursuance of a specified work contract, and deducting tax on specified sales (Rules 65 (4))"
    ctl_304.Value = "F704"
End Sub
