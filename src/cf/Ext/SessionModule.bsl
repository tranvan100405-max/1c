Procedure SessionParametersSetting(ParameterNames)
	// Khởi tạo tham số phiên NguoiDungHienTai và LaSep từ tài khoản 1C hiện tại
	TaiKhoanHienTai = InfoBaseUsers.CurrentUser();
	If TaiKhoanHienTai = Undefined Then
		SessionParameters.NguoiDungHienTai = Catalogs.NguoiDung.EmptyRef();
		SessionParameters.LaSep = False;
		Return;
	EndIf;

	Query = New Query;
	Query.Text =
		"SELECT TOP 1
		|	NguoiDung.Ref AS NguoiDung
		|FROM
		|	Catalog.NguoiDung AS NguoiDung
		|WHERE
		|	NguoiDung.TaiKhoanId = &TaiKhoanId
		|	AND NOT NguoiDung.DeletionMark";
	Query.SetParameter("TaiKhoanId", TaiKhoanHienTai.UUID);

	KetQua = Query.Execute();
	If KetQua.IsEmpty() Then
		SessionParameters.NguoiDungHienTai = Catalogs.NguoiDung.EmptyRef();
		SessionParameters.LaSep = False;
		Return;
	EndIf;

	Selection = KetQua.Select();
	Selection.Next();
	NguoiDungRef = Selection.NguoiDung;
	SessionParameters.NguoiDungHienTai = NguoiDungRef;

	// Kiểm tra vai Sếp trong bảng phần VaiTro
	QueryVai = New Query;
	QueryVai.Text =
		"SELECT TOP 1
		|	BangVaiTro.VaiTro AS VaiTro
		|FROM
		|	Catalog.NguoiDung.VaiTro AS BangVaiTro
		|WHERE
		|	BangVaiTro.Ref = &NguoiDung
		|	AND BangVaiTro.VaiTro = VALUE(Enum.VaiTro.Sep)";
	QueryVai.SetParameter("NguoiDung", NguoiDungRef);
	SessionParameters.LaSep = NOT QueryVai.Execute().IsEmpty();
EndProcedure
