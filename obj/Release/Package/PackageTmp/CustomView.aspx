<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="CustomView.aspx.cs" Inherits="SharepointApp.CustomView" %>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <title>Document Viewer</title>
    <script src="https://code.jquery.com/jquery-3.6.0.min.js"></script>
    <script>
        function setBase64String(base64String, mimeType) {
            var dataUrl = "data:" + mimeType + ";base64," + base64String; // Change MIME type accordingly
            var viewerUrl = 'https://docs.google.com/gview?url=' + encodeURIComponent(dataUrl) + '&embedded=true';
           // var viewerUrl2 = 'https://view.officeapps.live.com/op/view.aspx?src=' + encodeURIComponent(dataUrl);


            $('#documentContainer').html('<iframe width="600" height="400" src="' + viewerUrl + '"></iframe>');
           // $('#documentContainer').html('<iframe width="600" height="400" src="data:' + mimeType + ';base64,' + base64String + '"></iframe>');
            /* var mimeType;
             switch (fileType) {
                 case 'pdf':
                     mimeType = 'application/pdf';
                     $('#documentContainer').html('<iframe width="600" height="400" src="data:' + mimeType + ';base64,' + base64String + '"></iframe>');
                     break;
                 case 'image':
                     mimeType = 'image/jpeg'; // or 'image/png' based on the image type
                     $('#documentContainer').html('<img src="data:' + mimeType + ';base64,' + base64String + '" />');
                     break;
                 case 'word':
                     mimeType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
                     $('#documentContainer').html('<iframe width="600" height="400" src="data:' + mimeType + ';base64,' + base64String + '"></iframe>');
                     break;
                 case 'excel':
                     mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
                     $('#documentContainer').html('<iframe width="600" height="400" src="data:' + mimeType + ';base64,' + base64String + '"></iframe>');
                     break;
                 case 'ppt':
                     mimeType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
                     $('#documentContainer').html('<iframe width="600" height="400" src="data:' + mimeType + ';base64,' + base64String + '"></iframe>');
                     break;
                 default:
                     alert('Unsupported file type');
             }*/
        }
    </script>
</head>
<body>
    <form id="form1" runat="server">
        <div id="documentContainer"></div>
    </form>
</body>
</html>

