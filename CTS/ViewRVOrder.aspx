<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="ViewRVOrder.aspx.cs" Inherits="SharepointApp.CTS.ViewRVOrder" Async="true" %>

<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Document Viewer</title>
    <link href="https://stackpath.bootstrapcdn.com/bootstrap/4.5.2/css/bootstrap.min.css" rel="stylesheet">
</head>
<body>

    <iframe id="Iframe1" runat="server" width="100%" height="600px"></iframe>
    <!-- Bootstrap Modal -->
    <div class="modal fade" id="documentModal" tabindex="-1" role="dialog" aria-labelledby="documentModalLabel" aria-hidden="true">
        <div class="modal-dialog modal-lg" role="document">
            <div class="modal-content">
                <div class="modal-header">
                    <h5 class="modal-title" id="documentModalLabel">Document Viewer</h5>
                    <button type="button" class="close" data-dismiss="modal" aria-label="Close">
                        <span aria-hidden="true">&times;</span>
                    </button>
                </div>
                <label id="lblNoDoc" style="text-align: center" runat="server"></label>
                <div class="modal-body">
                    <iframe id="documentIframe" runat="server" width="100%" height="600px"></iframe>
                </div>
                  <label id="lbl_base64" style="display:none" runat="server"></label>
                  <label id="lblMime" style="display:none" runat="server"></label>
            </div>
        </div>
    </div>

    <script src="https://code.jquery.com/jquery-3.5.1.min.js"></script>
    <script src="https://stackpath.bootstrapcdn.com/bootstrap/4.5.2/js/bootstrap.bundle.min.js"></script>
    <script>
        $(document).ready(function () {
            openDocumentModal();
        });
        function openDocumentModal() {
            $('#documentModal').modal('show');
            const base64String = document.getElementById('<%= lbl_base64.ClientID %>').innerText;
            const mime = document.getElementById('<%= lblMime.ClientID %>').innerText;
            base64ToPdf(base64String, mime);
        }
        function base64ToPdf(base64Data, mime) {
            // Decode base64 string to binary string
            const binaryString = window.atob(base64Data);

            // Create a byte array
            const len = binaryString.length;
            const bytes = new Uint8Array(len);
            for (let i = 0; i < len; i++) {
                bytes[i] = binaryString.charCodeAt(i);
            }

            // Create a Blob from the byte array
            const blob = new Blob([bytes], { type: mime });

            // Create an object URL for the blob
            const url = URL.createObjectURL(blob);

            // Set the iframe src to the object URL
            document.getElementById('documentIframe').src = url;
        }
</script>

</body>
</html>

