// Cầu nối nhỏ gọn từ Client lên Server

Function DemChuaDoc() Export
	// Đọc qua DungChungServer (Privileged) để không lỗi quyền Get SessionParameter với mọi vai / Admin
	NguoiDungHT = DungChungServer.NguoiDungHienTai();
	If Not ValueIsFilled(NguoiDungHT) Then
		Return 0;
	EndIf;
	If Not AccessRight("Read", Metadata.Catalogs.ThongBao) Then
		Return 0;
	EndIf;

	Query = New Query;
	Query.Text =
		"SELECT ALLOWED
		|	COUNT(ThongBao.Ref) AS SoLuong
		|FROM
		|	Catalog.ThongBao AS ThongBao
		|WHERE
		|	ThongBao.NguoiNhan = &NguoiNhan
		|	AND NOT ThongBao.DaDoc
		|	AND NOT ThongBao.DeletionMark";
	Query.SetParameter("NguoiNhan", NguoiDungHT);
	KetQua = Query.Execute();
	If KetQua.IsEmpty() Then
		Return 0;
	EndIf;
	Selection = KetQua.Select();
	Selection.Next();
	Return Selection.SoLuong;
EndFunction

Procedure DangKyChoTour(DotRef) Export
	ThongBaoServer.DangKyCho(DotRef);
EndProcedure
