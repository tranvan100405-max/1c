#If Server Or ThickClientOrdinaryApplication Or ExternalConnection Then

Function ChuanHoaSoDienThoai(GiaTriGoc)
	// Bỏ khoảng trắng, dấu chấm, dấu gạch ngang và quy đổi đầu +84 về 0
	KetQua = TrimAll(String(GiaTriGoc));
	KetQua = StrReplace(KetQua, " ", "");
	KetQua = StrReplace(KetQua, ".", "");
	KetQua = StrReplace(KetQua, "-", "");
	If StrStartsWith(KetQua, "+84") Then
		KetQua = "0" + Mid(KetQua, 4);
	EndIf;
	Return KetQua;
EndFunction

Function ChiGomChuSo(Chuoi)
	If IsBlankString(Chuoi) Then
		Return False;
	EndIf;
	For ChiSo = 1 To StrLen(Chuoi) Do
		KyTu = Mid(Chuoi, ChiSo, 1);
		If KyTu < "0" Or KyTu > "9" Then
			Return False;
		EndIf;
	EndDo;
	Return True;
EndFunction

Procedure BeforeWrite(Cancel)
	If DataExchange.Load Then
		Return;
	EndIf;

	// Tự gán Sales nếu đang tạo mới và bỏ trống
	If Not ValueIsFilled(Sales) Then
		NguoiDungHT = SessionParameters.NguoiDungHienTai;
		If ValueIsFilled(NguoiDungHT) Then
			Sales = NguoiDungHT;
		EndIf;
	EndIf;

	// Chuẩn hóa và kiểm tra số điện thoại
	SoDienThoai = ChuanHoaSoDienThoai(SoDienThoai);
	If Not ChiGomChuSo(SoDienThoai) Then
		Msg = New UserMessage;
		Msg.Text = "Số điện thoại bắt buộc nhập và chỉ được gồm chữ số.";
		Msg.Field = "SoDienThoai";
		Msg.SetData(ThisObject);
		Msg.Message();
		Cancel = True;
		Return;
	EndIf;

	// Kiểm tra trùng số điện thoại trên toàn hệ thống (khóa độc quyền theo SoDienThoai chống race condition)
	SetPrivilegedMode(True);
	Try
		Khoa = New DataLock;
		MucKhoa = Khoa.Add("Catalog.KhachHang");
		MucKhoa.Mode = DataLockMode.Exclusive;
		MucKhoa.SetValue("SoDienThoai", SoDienThoai);
		Khoa.Lock();

		Query = New Query;
		Query.Text =
			"SELECT TOP 1
			|	KhachHang.Ref AS Ref
			|FROM
			|	Catalog.KhachHang AS KhachHang
			|WHERE
			|	KhachHang.SoDienThoai = &SoDienThoai
			|	AND KhachHang.Ref <> &Ref
			|	AND NOT KhachHang.DeletionMark";
		Query.SetParameter("SoDienThoai", SoDienThoai);
		Query.SetParameter("Ref", Ref);
		If Not Query.Execute().IsEmpty() Then
			Msg = New UserMessage;
			Msg.Text = "Số điện thoại đã tồn tại trong hệ thống.";
			Msg.Field = "SoDienThoai";
			Msg.SetData(ThisObject);
			Msg.Message();
			Cancel = True;
		EndIf;
	Except
		SetPrivilegedMode(False);
		Raise;
	EndTry;
	SetPrivilegedMode(False);
EndProcedure

#EndIf
