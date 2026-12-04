Imports Pendo.Desktop.WinForms

Namespace My
    Partial Friend Class MyApplication
        Private Sub MyApplication_Startup(sender As Object, e As Microsoft.VisualBasic.ApplicationServices.StartupEventArgs) Handles Me.Startup
            PendoWinForms.Initialize("15c8c699-3362-4968-9ed0-a487af8007a2", "https://data.pendo-dev.pendo-dev.com")
        End Sub
    End Class
End Namespace
