# Qu-n-l-sinh-vi-n
CREATE DATABASE QLSinhVien;
GO
USE QLSinhVien;
GO
CREATE TABLE sinhvien (
    MaSV CHAR(10) PRIMARY KEY,
    HoTen NVARCHAR(50), 
    NS DATE,
    GT BIT,
    Lop NVARCHAR(20)
);
CREATE TABLE monhoc (
    MaMH CHAR(10) PRIMARY KEY,
    TenMH NVARCHAR(50),
    STC INT
);
CREATE TABLE diem (
    MaSV CHAR(10),
    MaMH CHAR(10),
    DiemThi FLOAT CHECK (DiemThi BETWEEN 0 AND 10),
    PRIMARY KEY (MaSV, MaMH),
    FOREIGN KEY (MaSV) REFERENCES sinhvien(MaSV) ON DELETE CASCADE ON UPDATE CASCADE,
    FOREIGN KEY (MaMH) REFERENCES monhoc(MaMH) ON DELETE CASCADE ON UPDATE CASCADE
);
GO
INSERT INTO sinhvien (MaSV, HoTen, NS, GT, Lop)
VALUES 
('SV01', N'Nguyễn Văn A', '2002-05-10', 1, N'CNTT1'),
('SV02', N'Trần Thị B', '2001-11-20', 0, N'CNTT1'),
('SV03', N'Lê Văn C', '2002-01-15', 1, N'CNTT2');

INSERT INTO monhoc (MaMH, TenMH, STC)
VALUES
('MH01', N'Cơ sở dữ liệu', 3),
('MH02', N'Lập trình VB', 3),
('MH03', N'Toán rời rạc', 2);

INSERT INTO diem (MaSV, MaMH, DiemThi)
VALUES
('SV01', 'MH01', 8.5),
('SV01', 'MH02', 7.0),
('SV02', 'MH01', 9.0),
('SV03', 'MH03', 6.5);
GO
select*from sinhvien
select*from monhoc
select*from diem



Public Class Form4
    Private Sub Form4_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Text = "Hệ thống quản lý sinh viên"
    End Sub

    Private Sub btnSinhVien_Click(sender As Object, e As EventArgs) Handles btnSinhVien.Click
        Dim f As New Form1
        f.ShowDialog()
    End Sub

    Private Sub btnMonHoc_Click(sender As Object, e As EventArgs) Handles btnMonHoc.Click
        Dim f As New Form2
        f.ShowDialog()
    End Sub

    Private Sub btnDiem_Click(sender As Object, e As EventArgs) Handles btnDiem.Click
        Dim f As New Form3
        f.ShowDialog()
    End Sub

    Private Sub btnThoat_Click(sender As Object, e As EventArgs) Handles btnThoat.Click
        Application.Exit()
    End Sub
End Class



Imports System.Data.SqlClient

Module ConnectDB
    Public conn As New SqlConnection("Data Source=.;Initial Catalog=QLSV;Integrated Security=True")
End Module
Public Class Form1
    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadData()
    End Sub

    Private Sub LoadData()
        Dim da As New SqlDataAdapter("SELECT * FROM sinhvien", conn)
        Dim dt As New DataTable()
        da.Fill(dt)
        dgvSv.DataSource = dt
    End Sub
    Private Sub btnThem_Click(sender As Object, e As EventArgs) Handles btnThem.Click
        Dim sql As String = "INSERT INTO sinhvien VALUES(@MaSV,@HoTen,@NS,@GT,@Lop)"
        Dim cmd As New SqlCommand(sql, conn)
        cmd.Parameters.AddWithValue("@MaSV", txtMaSV.Text)
        cmd.Parameters.AddWithValue("@HoTen", txtHoTen.Text)
        cmd.Parameters.AddWithValue("@NS", dtpNS.Value)
        cmd.Parameters.AddWithValue("@GT", txtGT.Text)
        cmd.Parameters.AddWithValue("@Lop", txtLop.Text)

        conn.Open()
        cmd.ExecuteNonQuery()
        conn.Close()
        LoadData()
        MessageBox.Show("Thêm thành công!")
    End Sub
    Private Sub btnSua_Click(sender As Object, e As EventArgs) Handles btnSua.Click
        Dim sql As String = "UPDATE sinhvien SET HoTen=@HoTen, NS=@NS, GT=@GT, Lop=@Lop WHERE MaSV=@MaSV"
        Dim cmd As New SqlCommand(sql, conn)
        cmd.Parameters.AddWithValue("@MaSV", txtMaSV.Text)
        cmd.Parameters.AddWithValue("@HoTen", txtHoTen.Text)
        cmd.Parameters.AddWithValue("@NS", dtpNS.Value)
        cmd.Parameters.AddWithValue("@GT", txtGT.Text)
        cmd.Parameters.AddWithValue("@Lop", txtLop.Text)

        conn.Open()
        cmd.ExecuteNonQuery()
        conn.Close()
        LoadData()
        MessageBox.Show("Sửa thành công!")
    End Sub
    Private Sub btnXoa_Click(sender As Object, e As EventArgs) Handles btnXoa.Click
        Dim sql As String = "DELETE FROM sinhvien WHERE MaSV=@MaSV"
        Dim cmd As New SqlCommand(sql, conn)
        cmd.Parameters.AddWithValue("@MaSV", txtMaSV.Text)

        conn.Open()
        cmd.ExecuteNonQuery()
        conn.Close()
        LoadData()
        MessageBox.Show("Xóa thành công!")
    End Sub

    Private Sub dgvSV_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvSv.CellClick
        Dim i As Integer = dgvSv.CurrentRow.Index
        txtMaSV.Text = dgvSv.Item(0, i).Value.ToString()
        txtHoTen.Text = dgvSv.Item(1, i).Value.ToString()
        dtpNS.Value = dgvSv.Item(2, i).Value
        txtGT.Text = dgvSv.Item(3, i).Value.ToString()
        txtLop.Text = dgvSv.Item(4, i).Value.ToString()
    End Sub

    Private Sub btnThoat_Click(sender As Object, e As EventArgs) Handles btnThoat.Click
        Application.Exit()
    End Sub
End Class



Imports System.Data.SqlClient

Public Class Form2
    Private Sub Form2_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadData()
    End Sub

    Private Sub LoadData()
        Dim da As New SqlDataAdapter("SELECT * FROM monhoc", conn)
        Dim dt As New DataTable()
        da.Fill(dt)
        dgvMH.DataSource = dt
    End Sub

    Private Sub btnThem_Click(sender As Object, e As EventArgs) Handles btnThem.Click
        Dim sql As String = "INSERT INTO monhoc VALUES(@MaMH,@TenMH,@STC)"
        Dim cmd As New SqlCommand(sql, conn)
        cmd.Parameters.AddWithValue("@MaMH", txtMaMH.Text)
        cmd.Parameters.AddWithValue("@TenMH", txtTenMH.Text)
        cmd.Parameters.AddWithValue("@STC", Integer.Parse(txtSTC.Text))

        conn.Open()
        cmd.ExecuteNonQuery()
        conn.Close()
        LoadData()
        MessageBox.Show("Thêm thành công!")
    End Sub

    Private Sub btnSua_Click(sender As Object, e As EventArgs) Handles btnSua.Click
        Dim sql As String = "UPDATE monhoc SET TenMH=@TenMH, STC=@STC WHERE MaMH=@MaMH"
        Dim cmd As New SqlCommand(sql, conn)
        cmd.Parameters.AddWithValue("@MaMH", txtMaMH.Text)
        cmd.Parameters.AddWithValue("@TenMH", txtTenMH.Text)
        cmd.Parameters.AddWithValue("@STC", Integer.Parse(txtSTC.Text))

        conn.Open()
        cmd.ExecuteNonQuery()
        conn.Close()
        LoadData()
        MessageBox.Show("Sửa thành công!")
    End Sub

    Private Sub btnXoa_Click(sender As Object, e As EventArgs) Handles btnXoa.Click
        Dim sql As String = "DELETE FROM monhoc WHERE MaMH=@MaMH"
        Dim cmd As New SqlCommand(sql, conn)
        cmd.Parameters.AddWithValue("@MaMH", txtMaMH.Text)

        conn.Open()
        cmd.ExecuteNonQuery()
        conn.Close()
        LoadData()
        MessageBox.Show("Xóa thành công!")
    End Sub

    Private Sub dgvMH_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvMH.CellClick
        Dim i As Integer = dgvMH.CurrentRow.Index
        txtMaMH.Text = dgvMH.Item(0, i).Value.ToString()
        txtTenMH.Text = dgvMH.Item(1, i).Value.ToString()
        txtSTC.Text = dgvMH.Item(2, i).Value.ToString()
    End Sub
End Class



Imports System.Data.SqlClient

Public Class Form3
    Private Sub Form3_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadData()
        LoadCombo()
    End Sub

    Private Sub LoadData()
        Dim da As New SqlDataAdapter("SELECT * FROM diem", conn)
        Dim dt As New DataTable()
        da.Fill(dt)
        dgvDiem.DataSource = dt
    End Sub

    Private Sub LoadCombo()
        Dim daSV As New SqlDataAdapter("SELECT MaSV FROM sinhvien", conn)
        Dim dtSV As New DataTable()
        daSV.Fill(dtSV)
        cboMaSV.DataSource = dtSV
        cboMaSV.DisplayMember = "MaSV"
        cboMaSV.ValueMember = "MaSV"

        Dim daMH As New SqlDataAdapter("SELECT MaMH FROM monhoc", conn)
        Dim dtMH As New DataTable()
        daMH.Fill(dtMH)
        cboMaMH.DataSource = dtMH
        cboMaMH.DisplayMember = "MaMH"
        cboMaMH.ValueMember = "MaMH"
    End Sub

    Private Sub btnThem_Click(sender As Object, e As EventArgs) Handles btnThem.Click
        Dim sql As String = "INSERT INTO diem VALUES(@MaSV,@MaMH,@DiemThi)"
        Dim cmd As New SqlCommand(sql, conn)
        cmd.Parameters.AddWithValue("@MaSV", cboMaSV.SelectedValue.ToString())
        cmd.Parameters.AddWithValue("@MaMH", cboMaMH.SelectedValue.ToString())
        cmd.Parameters.AddWithValue("@DiemThi", Integer.Parse(txtDiemThi.Text))

        conn.Open()
        cmd.ExecuteNonQuery()
        conn.Close()
        LoadData()
        MessageBox.Show("Thêm điểm thành công!")
    End Sub

    Private Sub btnSua_Click(sender As Object, e As EventArgs) Handles btnSua.Click
        Dim sql As String = "UPDATE diem SET DiemThi=@DiemThi WHERE MaSV=@MaSV AND MaMH=@MaMH"
        Dim cmd As New SqlCommand(sql, conn)
        cmd.Parameters.AddWithValue("@MaSV", cboMaSV.SelectedValue.ToString())
        cmd.Parameters.AddWithValue("@MaMH", cboMaMH.SelectedValue.ToString())
        cmd.Parameters.AddWithValue("@DiemThi", Integer.Parse(txtDiemThi.Text))

        conn.Open()
        cmd.ExecuteNonQuery()
        conn.Close()
        LoadData()
        MessageBox.Show("Sửa điểm thành công!")
    End Sub

    Private Sub btnXoa_Click(sender As Object, e As EventArgs) Handles btnXoa.Click
        Dim sql As String = "DELETE FROM diem WHERE MaSV=@MaSV AND MaMH=@MaMH"
        Dim cmd As New SqlCommand(sql, conn)
        cmd.Parameters.AddWithValue("@MaSV", cboMaSV.SelectedValue.ToString())
        cmd.Parameters.AddWithValue("@MaMH", cboMaMH.SelectedValue.ToString())

        conn.Open()
        cmd.ExecuteNonQuery()
        conn.Close()
        LoadData()
        MessageBox.Show("Xóa điểm thành công!")
    End Sub

    Private Sub dgvDiem_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvDiem.CellClick
        Dim i As Integer = dgvDiem.CurrentRow.Index
        cboMaSV.Text = dgvDiem.Item(0, i).Value.ToString()
        cboMaMH.Text = dgvDiem.Item(1, i).Value.ToString()
        txtDiemThi.Text = dgvDiem.Item(2, i).Value.ToString()
    End Sub

    Private Sub btnThoat_Click(sender As Object, e As EventArgs) Handles btnThoat.Click
        Application.Exit()
    End Sub
End Class