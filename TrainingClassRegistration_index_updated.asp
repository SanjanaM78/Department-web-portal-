<%@ Language=VBScript %>
<% Option Explicit %>
<!--#include file="db.asp" -->
<%
Dim message, messageType, submitted
Dim staffNo, staffName, designation, sbu, department, costCenter, emailID, ipPhone, trainingTitle, trainingModule
message = ""
messageType = ""
submitted = (UCase(Request.ServerVariables("REQUEST_METHOD")) = "POST")

staffNo = Trim(Request.Form("staff_no"))
staffName = Trim(Request.Form("staff_name"))
designation = Trim(Request.Form("designation"))
sbu = Trim(Request.Form("sbu"))
department = Trim(Request.Form("department"))
costCenter = Trim(Request.Form("cost_center"))
emailID = Trim(Request.Form("email_id"))
ipPhone = Trim(Request.Form("ip_phone"))
trainingTitle = Trim(Request.Form("training_title"))
trainingModule = Trim(Request.Form("training_module"))

If submitted Then
    If staffNo = "" Or staffName = "" Or designation = "" Or sbu = "" Or department = "" Or costCenter = "" Or emailID = "" Or trainingTitle = "" Or trainingModule = "" Then
        message = "Please complete all required fields."
        messageType = "error"
    ElseIf InStr(emailID, "@") = 0 Or InStrRev(emailID, ".") < InStr(emailID, "@") Then
        message = "Please enter a valid email address."
        messageType = "error"
    ElseIf trainingTitle <> "SAP" Or (trainingModule <> "PP" And trainingModule <> "CRM" And trainingModule <> "SRM") Then
        message = "Please select a valid training title and module."
        messageType = "error"
    Else
        On Error Resume Next
        Dim cn, cmd
        Set cn = OpenTrainingConnection()
        If Err.Number <> 0 Then
            message = "Database connection failed. Check MySQL, database settings in db.asp, and that MySQL ODBC 5.1 is installed. Details: " & Err.Description
            messageType = "error"
            Err.Clear
        Else
            Set cmd = Server.CreateObject("ADODB.Command")
            Set cmd.ActiveConnection = cn
            cmd.CommandType = 1
            cmd.CommandText = "INSERT INTO training_requests (staff_no, staff_name, designation, sbu, department, cost_center, email_id, ip_phone, training_title, training_module) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
            cmd.Parameters.Append cmd.CreateParameter("p1", 200, 1, 50, staffNo)
            cmd.Parameters.Append cmd.CreateParameter("p2", 200, 1, 120, staffName)
            cmd.Parameters.Append cmd.CreateParameter("p3", 200, 1, 100, designation)
            cmd.Parameters.Append cmd.CreateParameter("p4", 200, 1, 100, sbu)
            cmd.Parameters.Append cmd.CreateParameter("p5", 200, 1, 100, department)
            cmd.Parameters.Append cmd.CreateParameter("p6", 200, 1, 50, costCenter)
            cmd.Parameters.Append cmd.CreateParameter("p7", 200, 1, 150, emailID)
            cmd.Parameters.Append cmd.CreateParameter("p8", 200, 1, 30, ipPhone)
            cmd.Parameters.Append cmd.CreateParameter("p9", 200, 1, 50, trainingTitle)
            cmd.Parameters.Append cmd.CreateParameter("p10", 200, 1, 30, trainingModule)
            cmd.Execute
            If Err.Number <> 0 Then
                message = "Could not save the request. Details: " & Err.Description
                messageType = "error"
                Err.Clear
            Else
                message = "Your training request has been registered successfully."
                messageType = "success"
                staffNo = "" : staffName = "" : designation = "" : sbu = "" : department = "" : costCenter = "" : emailID = "" : ipPhone = "" : trainingTitle = "" : trainingModule = ""
            End If
            Set cmd = Nothing
            cn.Close
            Set cn = Nothing
        End If
        On Error GoTo 0
    End If
End If

Function H(value)
    H = Server.HTMLEncode(CStr(value))
End Function
%>
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Training Class Registration Request</title>
<style>
:root{--navy:#142d4e;--blue:#245b91;--pale:#f3f6fa;--line:#dce3ec;--text:#243247;--muted:#66758a}
*{box-sizing:border-box}body{margin:0;background:var(--pale);font-family:Arial,Helvetica,sans-serif;color:var(--text)}
.topbar{background:var(--navy);color:#fff;padding:22px 6%;box-shadow:0 2px 8px #132b4926}.topbar .small{font-size:12px;letter-spacing:1.4px;text-transform:uppercase;opacity:.8}.topbar h1{font-size:25px;margin:7px 0 0;font-weight:600}
.wrap{max-width:900px;margin:34px auto;padding:0 18px 35px}.card{background:#fff;border:1px solid var(--line);border-radius:12px;box-shadow:0 8px 28px #1d355712;overflow:hidden}.intro{padding:24px 30px 18px;border-bottom:1px solid var(--line)}.intro h2{font-size:19px;margin:0 0 7px;color:var(--navy)}.intro p{margin:0;color:var(--muted);font-size:14px;line-height:1.5}.formbody{padding:26px 30px 30px}.section-title{font-size:14px;font-weight:700;color:var(--blue);text-transform:uppercase;letter-spacing:.7px;margin:0 0 18px}.grid{display:grid;grid-template-columns:1fr 1fr;gap:18px 22px}.field{display:flex;flex-direction:column;gap:7px}.field.full{grid-column:1/-1}label{font-size:13px;font-weight:600;color:#34445a}label span{color:#c0392b}input,select{width:100%;height:43px;border:1px solid #cbd5e1;border-radius:6px;padding:0 12px;font-size:14px;color:var(--text);background:#fff;outline:none}input:focus,select:focus{border-color:var(--blue);box-shadow:0 0 0 3px #245b9117}.divider{border:0;border-top:1px solid var(--line);margin:27px 0 24px}.actions{display:flex;justify-content:flex-end;gap:12px;margin-top:26px}.btn{border:0;border-radius:6px;padding:12px 23px;font-weight:600;font-size:14px;cursor:pointer}.btn-primary{background:var(--blue);color:white}.btn-primary:hover{background:#194873}.btn-reset{background:#edf1f6;color:#34445a}.notice{padding:13px 15px;border-radius:7px;margin:0 0 20px;font-size:14px;line-height:1.45}.success{background:#eaf7ef;color:#17653a;border:1px solid #bde5ca}.error{background:#fff0ef;color:#9e2b24;border:1px solid #f1c5c1}.required-note{font-size:12px;color:var(--muted);margin-top:16px}.footer{text-align:center;color:#8290a2;font-size:12px;padding:17px}
@media(max-width:640px){.topbar{padding:19px 20px}.topbar h1{font-size:21px}.wrap{margin:18px auto}.intro,.formbody{padding:21px 18px}.grid{grid-template-columns:1fr}.field.full{grid-column:auto}.actions{flex-direction:column-reverse}.btn{width:100%}}
</style>
</head>
<body>
<header class="topbar"><div class="small">Training & Development</div><h1>Training Class Registration Request</h1></header>
<main class="wrap"><section class="card">
<div class="intro"><h2>Employee Details</h2><p>Enter your employee details and select the training class you wish to attend.</p></div>
<div class="formbody">
<% If message <> "" And messageType = "error" Then %><div class="notice error"><%=H(message)%></div><% End If %>
<form method="post" action="index.asp" autocomplete="on">
<h3 class="section-title">Employee Information</h3>
<div class="grid">
<div class="field"><label for="staff_no">Staff No. <span>*</span></label><input id="staff_no" name="staff_no" maxlength="50" required value="<%=H(staffNo)%>" placeholder="Enter staff number"></div>
<div class="field"><label for="staff_name">Name <span>*</span></label><input id="staff_name" name="staff_name" maxlength="120" required value="<%=H(staffName)%>" placeholder="Enter employee name"></div>
<div class="field"><label for="designation">Designation <span>*</span></label><input id="designation" name="designation" maxlength="100" required value="<%=H(designation)%>" placeholder="Enter designation"></div>
<div class="field"><label for="sbu">SBU <span>*</span></label><input id="sbu" name="sbu" maxlength="100" required value="<%=H(sbu)%>" placeholder="Enter SBU"></div>
<div class="field"><label for="department">Department <span>*</span></label><input id="department" name="department" maxlength="100" required value="<%=H(department)%>" placeholder="Enter department"></div>
<div class="field"><label for="cost_center">Cost Centre <span>*</span></label><input id="cost_center" name="cost_center" maxlength="50" required value="<%=H(costCenter)%>" placeholder="Enter cost centre"></div>
<div class="field"><label for="email_id">Mail ID <span>*</span></label><input type="email" id="email_id" name="email_id" maxlength="150" required value="<%=H(emailID)%>" placeholder="name@company.com"></div>
<div class="field"><label for="ip_phone">IP Phone</label><input id="ip_phone" name="ip_phone" maxlength="30" value="<%=H(ipPhone)%>" placeholder="Enter IP phone number"></div>
</div>
<hr class="divider">
<h3 class="section-title">Training Request</h3>
<div class="grid">
<div class="field"><label for="training_title">Title <span>*</span></label><select id="training_title" name="training_title" required><option value="">Select training title</option><option value="SAP" <% If trainingTitle="SAP" Then Response.Write("selected") End If %>>SAP</option></select></div>
<div class="field"><label for="training_module">Sub Title / Module (Select One) <span>*</span></label><select id="training_module" name="training_module" required><option value="">Choose one SAP module</option><option value="PP" <% If trainingModule="PP" Then Response.Write("selected") End If %>>PP</option><option value="CRM" <% If trainingModule="CRM" Then Response.Write("selected") End If %>>CRM</option><option value="SRM" <% If trainingModule="SRM" Then Response.Write("selected") End If %>>SRM</option></select></div>
</div>
<p class="required-note"><span style="color:#c0392b">*</span> Required fields</p>
<div class="actions"><button type="reset" class="btn btn-reset">Clear Form</button><button type="submit" class="btn btn-primary">Submit Registration</button></div>
</form>
</div></section><div class="footer">Training Class Registration</div></main>
<% If messageType = "success" Then %>
<script>
    alert("Registered successfully! We will get back to you after scheduling the classes.");
</script>
<% End If %>
</body></html>
