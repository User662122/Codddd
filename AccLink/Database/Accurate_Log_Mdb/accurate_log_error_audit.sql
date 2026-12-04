-- =============================================================================
-- Accurate_Log.Mdb — Application Error Logging SQL Queries
-- Table: Error_Log (Date_Time, Form_Name, Procedure_Name, Error_No, Error_Desc)
-- Total Reconstructed SQL Logic Entries: 1
-- =============================================================================

-- [Source: Modules/MainModule.bas :: Error_Log @ 0x00711090]
insert into Error_Log (Date_Time,Form_Name,Procedure_Name,Error_No,Error_Desc)  VALUES('" & Format(Date, "dd-mmm-yyyy") & "','${pArg1}','${pArg2}','${pArg3}','${pArg4}');
-- VB6 Expression: "insert into Error_Log (Date_Time,Form_Name,Procedure_Name,Error_No,Error_Desc) " & " VALUES('" & Format(Date, "dd-mmm-yyyy") & "','" & pArg1 & "','" & pArg2 & "','" & pArg3 & "','" & pArg4 & "')"
