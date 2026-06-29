<html>
  <body>
    <% 
      On Error Resume Next
      set db = server.createobject("adodb.connection")
      set rs = server.createobject("adodb.recordset")
      db.provider = "microsoft.ace.oledb.12.0"
      db.open "d:\beauty parlour\Beauty2.accdb"
      rs.open "tableBeauty", db, 1, 3

      response.write("<br><br>")
      response.write("<b>Your Order has been placed successfully!</b>")
      response.write("<br><br>")

      if rs.eof and rs.bof then
        CID = 1001 
      else
        rs.movelast 
        CID = rs(0) + 1 
      end if

      Dim grandTotal
      grandTotal = CDbl(request.form("rates")) 
      
      If grandTotal <= 0 Then
          response.write("<br><br>Error: Invalid total rates.")
          response.end 
      End If

      rs.addnew()
        rs(0) = CID ' Set Customer ID
        rs(1) = request.form("n") 
        rs(2) = request.form("e") 
        rs(3) = request.form("ss") 
        rs(4) = grandTotal 
        rs(5) = request.form("d") 
        rs(6) = request.form("t") 
      rs.update()

      response.redirect "generateBill.asp?cid=" & CID
      rs.close
      db.close
      set rs = nothing

      If Err.Number <> 0 Then
          response.write("<br><br>Error occurred: " & Err.Description)
      End If
      On Error GoTo 0
    %>
  </body>
</html>
