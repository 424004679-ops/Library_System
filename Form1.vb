Imports System
Imports System.Drawing
Imports System.Windows.Forms
Imports System.Data
Imports MySql.Data.MySqlClient

Partial Public Class Form1
    Inherits Form

    Dim txtId As TextBox
    Dim txtTitle As TextBox
    Dim txtAuthor As TextBox
    Dim txtCategory As TextBox
    Dim txtYear As TextBox
    Dim txtSearch As TextBox

    Dim dgv As DataGridView

    Dim connString As String = "server=localhost;database=librarydb;uid=root;pwd=;"

    Public Sub New()
        InitializeComponent()

        ' FORM STYLE
        Me.Width = 800
        Me.Height = 850
        Me.BackColor = Color.WhiteSmoke

        ' TITLE
        Dim lbl As New Label()
        lbl.Text = "LIBRARY SYSTEM"
        lbl.Top = 20
        lbl.Left = 280
        lbl.AutoSize = True
        lbl.Font = New Font("Segoe UI", 16, FontStyle.Bold)
        Me.Controls.Add(lbl)

        ' ID (hidden)
        txtId = New TextBox()
        txtId.Visible = False
        Me.Controls.Add(txtId)

        ' LABELS + INPUTS
        Me.Controls.Add(New Label() With {.Text = "Title:", .Top = 80, .Left = 120})
        txtTitle = New TextBox()
        txtTitle.Top = 80
        txtTitle.Left = 220
        txtTitle.Width = 400
        Me.Controls.Add(txtTitle)

        Me.Controls.Add(New Label() With {.Text = "Author:", .Top = 120, .Left = 120})
        txtAuthor = New TextBox()
        txtAuthor.Top = 120
        txtAuthor.Left = 220
        txtAuthor.Width = 400
        Me.Controls.Add(txtAuthor)

        Me.Controls.Add(New Label() With {.Text = "Category:", .Top = 160, .Left = 120})
        txtCategory = New TextBox()
        txtCategory.Top = 160
        txtCategory.Left = 220
        txtCategory.Width = 400
        Me.Controls.Add(txtCategory)

        Me.Controls.Add(New Label() With {.Text = "Year:", .Top = 200, .Left = 120})
        txtYear = New TextBox()
        txtYear.Top = 200
        txtYear.Left = 220
        txtYear.Width = 400
        Me.Controls.Add(txtYear)

        ' BUTTONS
        Dim btnAdd As New Button()
        btnAdd.Text = "Add"
        btnAdd.Top = 270
        btnAdd.Left = 220
        btnAdd.Width = 120
        btnAdd.Height = 45
        btnAdd.Font = New Font("Segoe UI", 10, FontStyle.Bold)
        btnAdd.BackColor = Color.LightGreen
        btnAdd.FlatStyle = FlatStyle.Flat
        Me.Controls.Add(btnAdd)

        Dim btnUpdate As New Button()
        btnUpdate.Text = "Update"
        btnUpdate.Top = 270
        btnUpdate.Left = 350
        btnUpdate.Width = 120
        btnUpdate.Height = 45
        btnUpdate.Font = New Font("Segoe UI", 10, FontStyle.Bold)
        btnUpdate.BackColor = Color.Khaki
        btnUpdate.FlatStyle = FlatStyle.Flat
        Me.Controls.Add(btnUpdate)

        Dim btnDelete As New Button()
        btnDelete.Text = "Delete"
        btnDelete.Top = 270
        btnDelete.Left = 480
        btnDelete.Width = 120
        btnDelete.Height = 45
        btnDelete.Font = New Font("Segoe UI", 10, FontStyle.Bold)
        btnDelete.BackColor = Color.LightCoral
        btnDelete.FlatStyle = FlatStyle.Flat
        Me.Controls.Add(btnDelete)

        Dim btnClear As New Button()
        btnClear.Text = "Clear"
        btnClear.Top = 270
        btnClear.Left = 610
        btnClear.Width = 120
        btnClear.Height = 45
        btnClear.Font = New Font("Segoe UI", 10, FontStyle.Bold)
        btnClear.BackColor = Color.LightGray
        btnClear.FlatStyle = FlatStyle.Flat
        Me.Controls.Add(btnClear)

        ' SEARCH
        txtSearch = New TextBox()
        txtSearch.Top = 730
        txtSearch.Left = 220
        txtSearch.Width = 300
        Me.Controls.Add(txtSearch)

        Dim btnSearch As New Button()
        btnSearch.Text = "Search"
        btnSearch.Top = 730
        btnSearch.Left = 530
        btnSearch.Width = 120
        btnSearch.Height = 40
        btnSearch.Font = New Font("Segoe UI", 10, FontStyle.Bold)
        btnSearch.BackColor = Color.LightSkyBlue
        btnSearch.FlatStyle = FlatStyle.Flat
        Me.Controls.Add(btnSearch)

        ' TABLE
        dgv = New DataGridView()
        dgv.Top = 340
        dgv.Left = 50
        dgv.Width = 700
        dgv.Height = 360
        dgv.ReadOnly = True
        dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        Me.Controls.Add(dgv)

        LoadData()

        ' SELECT ROW
        AddHandler dgv.CellClick, Sub(s, e)
            If e.RowIndex >= 0 Then
                Dim row As DataGridViewRow = dgv.Rows(e.RowIndex)
                txtId.Text = row.Cells("id").Value.ToString()
                txtTitle.Text = row.Cells("title").Value.ToString()
                txtAuthor.Text = row.Cells("author").Value.ToString()
                txtCategory.Text = row.Cells("category").Value.ToString()
                txtYear.Text = row.Cells("year_published").Value.ToString()
            End If
        End Sub

        ' ADD
        AddHandler btnAdd.Click, Sub(s, e)
            If txtTitle.Text = "" OrElse txtAuthor.Text = "" OrElse txtCategory.Text = "" OrElse txtYear.Text = "" Then
                MessageBox.Show("Please fill all fields!")
                Return
            End If
            Using conn As New MySqlConnection(connString)
                conn.Open()
                Dim query As String = "INSERT INTO books(title, author, category, year_published) VALUES(@title, @author, @category, @year)"
                Dim cmd As New MySqlCommand(query, conn)
                cmd.Parameters.AddWithValue("@title", txtTitle.Text)
                cmd.Parameters.AddWithValue("@author", txtAuthor.Text)
                cmd.Parameters.AddWithValue("@category", txtCategory.Text)
                cmd.Parameters.AddWithValue("@year", txtYear.Text)
                cmd.ExecuteNonQuery()
                MessageBox.Show("Book Added!")
                LoadData()
                ClearFields()
            End Using
        End Sub

        ' UPDATE (ID BASED)
        AddHandler btnUpdate.Click, Sub(s, e)
            Using conn As New MySqlConnection(connString)
                conn.Open()
                Dim query As String = "UPDATE books SET title=@title, author=@author, category=@category, year_published=@year WHERE id=@id"
                Dim cmd As New MySqlCommand(query, conn)
                cmd.Parameters.AddWithValue("@id", txtId.Text)
                cmd.Parameters.AddWithValue("@title", txtTitle.Text)
                cmd.Parameters.AddWithValue("@author", txtAuthor.Text)
                cmd.Parameters.AddWithValue("@category", txtCategory.Text)
                cmd.Parameters.AddWithValue("@year", txtYear.Text)
                cmd.ExecuteNonQuery()
                MessageBox.Show("Book Updated!")
                LoadData()
                ClearFields()
            End Using
        End Sub

        ' DELETE (ID BASED)
        AddHandler btnDelete.Click, Sub(s, e)
            Using conn As New MySqlConnection(connString)
                conn.Open()
                Dim query As String = "DELETE FROM books WHERE id=@id"
                Dim cmd As New MySqlCommand(query, conn)
                cmd.Parameters.AddWithValue("@id", txtId.Text)
                cmd.ExecuteNonQuery()
                MessageBox.Show("Book Deleted!")
                LoadData()
                ClearFields()
            End Using
        End Sub

        ' CLEAR
        AddHandler btnClear.Click, Sub(s, e)
            ClearFields()
        End Sub

        ' SEARCH
        AddHandler btnSearch.Click, Sub(s, e)
            Using conn As New MySqlConnection(connString)
                conn.Open()
                Dim query As String = "SELECT * FROM books WHERE title LIKE @search OR author LIKE @search"
                Dim adapter As New MySqlDataAdapter(query, conn)
                adapter.SelectCommand.Parameters.AddWithValue("@search", "%" & txtSearch.Text & "%")
                Dim table As New DataTable()
                adapter.Fill(table)
                dgv.DataSource = table
            End Using
        End Sub

    End Sub

    Sub LoadData()
        Using conn As New MySqlConnection(connString)
            conn.Open()
            Dim query As String = "SELECT * FROM books"
            Dim adapter As New MySqlDataAdapter(query, conn)
            Dim table As New DataTable()
            adapter.Fill(table)
            dgv.DataSource = table
        End Using
    End Sub

    Sub ClearFields()
        txtId.Text = ""
        txtTitle.Text = ""
        txtAuthor.Text = ""
        txtCategory.Text = ""
        txtYear.Text = ""
    End Sub

End Class