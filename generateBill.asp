<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Invoice</title>
    <style>
        body {
            font-family: Arial, sans-serif;
            background-color: #f4f4f4;
            margin: 0;
            padding: 20px;
        }

        h2 {
            text-align: center;
            color: #333;
        }

        p {
            font-size: 1.1em;
            color: #555;
        }

        table {
            width: 100%;
            border-collapse: collapse;
            margin: 20px 0;
            background-color: #fff;
            box-shadow: 0 2px 10px rgba(0, 0, 0, 0.1);
        }

        th, td {
            padding: 10px;
            text-align: left;
            border: 1px solid #ddd;
        }

        th {
            background-color: #4CAF50;
            color: white;
        }

        tr:nth-child(even) {
            background-color: #f9f9f9;
        }

        tr:hover {
            background-color: #f1f1f1;
        }

        strong {
            color: #333;
        }

        .button {
            background-color: #4CAF50;
            color: white;
            padding: 10px 15px;
            border: none;
            border-radius: 5px;
            cursor: pointer;
            font-size: 1em;
            display: block;
            width: 150px;
            margin: 20px auto;
            text-align: center;
            text-decoration: none;
        }

        .button:hover {
            background-color: #45a049;
        }

        .thank-you {
            text-align: center;
            font-size: 1.2em;
            color: #333;
            margin-top: 30px;
        }

        @media print {
            body * {
                visibility: hidden;
            }

            table, table * {
                visibility: visible;
            }

            table {
                position: absolute;
                left: 0;
                top: 0;
            }
        }
    </style>
</head>
<body>

    <%
            On Error Resume Next
            customerID = request.querystring("cid")

      set db = server.createobject("adodb.connection")
      set rs = server.createobject("adodb.recordset")
      db.provider = "microsoft.ace.oledb.12.0"
      db.open "F:\Beauty2 - Copy.accdb"

      sqlQuery = "SELECT * FROM tableBeauty WHERE CID = " & customerID
      rs.open sqlQuery, db, 1, 3 ' Open recordset to retrieve the order details
      grandTotal = 0

        if not rs.eof then
        customerName = rs(1)
        email = rs(2)
        services = Split(rs(3), ",")       
        total = Split(rs(4), ",") 
        preferredDate = rs(5)
        preferredTime = rs(6)

          For i = LBound(total) To UBound(total)
          grandTotal = grandTotal + CDBL(total(i)) 
        Next
      end if

      rs.close
      db.close
      set rs = nothing
      set db = nothing

      If Err.Number <> 0 Then
      response.write("<br><br>Error occurred: " & Err.Description)
      End If
    %>

    <h2>Bill for Customer: <%= customerName %></h2>
    <p>Email: <%= email %></p>
    <p>Selected Services: <%= Join(services, ", ") %></p>
    <p>Total Rates: <%= Join(total, ", ") %></p>
    <p>Preferred Date: <%= preferredDate %></p>
    <p>Preferred Time: <%= preferredTime %></p>

    <h3>Summary</h3>
    <table>
      <tr>
        <th>Description</th>
        <th>Details</th>
      </tr>
      <tr>
        <td>Customer Name</td>
        <td><%= customerName %></td>
      </tr>
      <tr>
        <td>Email</td>
        <td><%= email %></td>
      </tr>
      <tr>
        <td>Selected Services</td>
        <td><%= Join(services, ", ") %></td>
      </tr>
      <tr>
        <td>Total Rates</td>
        <td><%= Join(total, ", ") %></td>
      </tr>
      <tr>
        <td>Preferred Date</td>
        <td><%= preferredDate %></td>
      </tr>
      <tr>
        <td>Preferred Time</td>
        <td><%= preferredTime %></td>
      </tr>
      <tr>
        <td><strong>Grand Total</strong></td>
        <td><strong><%= FormatCurrency(grandTotal) %></strong></td>
      </tr>
    </table>

    <h3 class="thank-you">Thank you for placing your order!</h3>
    <button class="button" onclick="window.print()">Print Bill</button>
    
</body>
</html>
