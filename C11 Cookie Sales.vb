
Option Explicit On
Option Strict On
Option Infer On

Public Class frmMain

    Private Sub frmMain_Load(sender As Object,
        e As EventArgs) Handles MyBase.Load

        ' Load the cookie sales records.
        Me.SalesTableAdapter.Fill(Me.CookiesDataSet.Sales)

    End Sub

    Private Sub SalesBindingNavigatorSaveItem_Click(
        sender As Object, e As EventArgs) _
        Handles SalesBindingNavigatorSaveItem.Click

        ' Save changes to the database.
        Try
            Me.Validate()
            Me.SalesBindingSource.EndEdit()
            Me.TableAdapterManager.UpdateAll(Me.CookiesDataSet)

            MessageBox.Show("Changes saved successfully.",
                            "Cookie Sales")

        Catch ex As Exception
            MessageBox.Show(ex.Message,
                            "Cookie Sales",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error)
        End Try

    End Sub

End Class
