<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="FileUpload.aspx.cs" Inherits="SharepointApp.EDMS.FileUpload" %>

<!DOCTYPE html>
<html lang="en">
<head runat="server">
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>File Upload</title>
    <link href="https://stackpath.bootstrapcdn.com/bootstrap/4.5.2/css/bootstrap.min.css" rel="stylesheet" />
</head>
<body>
    <form id="form2" runat="server">
        <div class="container">
            <asp:FileUpload ID="fuImportImage" CssClass="form-control-file" accept=".pdf" runat="server" />
            <asp:RegularExpressionValidator ID="RegExValFileUploadFileType" runat="server"
                ControlToValidate="fuImportImage" ValidationGroup="Basic" ForeColor="Red"
                ErrorMessage="Only .pdf files are allowed" Font-Bold="True"
                Font-Size="Medium"
                ValidationExpression="(.*?)\.(pdf)$"></asp:RegularExpressionValidator>

            <asp:Button ID="Button1" runat="server" Text="Upload" OnClick="Button1_Click" />
            <asp:Label ID="Label1" runat="server" Text="" />
        </div>
    </form>
    <script src="https://code.jquery.com/jquery-3.5.1.slim.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/@popperjs/core@2.9.3/dist/umd/popper.min.js"></script>
    <script src="https://stackpath.bootstrapcdn.com/bootstrap/4.5.2/js/bootstrap.min.js"></script>
</body>
</html>
