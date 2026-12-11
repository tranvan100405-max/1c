#If Server Or ThickClientOrdinaryApplication Or ExternalConnection Then

Procedure BeforeWrite(Cancel)
	If DataExchange.Load Or DeletionMark Then
		Return;
	EndIf;

	// Chặn trùng TaiKhoanId (có khóa độc quyền theo trường chỉ mục TaiKhoanId)
	If ValueIsFilled(TaiKhoanId) Then
		SetPrivilegedMode(True);
		Try
			Khoa = New DataLock;
			MucKhoa = Khoa.Add("Catalog.NguoiDung");
			MucKhoa.Mode = DataLockMode.Exclusive;
			MucKhoa.SetValue("TaiKhoanId", TaiKhoanId);
			Khoa.Lock();

			Query = New Query;
			Query.Text =
				"SELECT TOP 1
				|	NguoiDung.Ref AS Ref
				|FROM
				|	Catalog.NguoiDung AS NguoiDung
				|WHERE
				|	NguoiDung.TaiKhoanId = &TaiKhoanId
				|	AND NguoiDung.Ref <> &Ref
				|	AND NOT NguoiDung.DeletionMark";
			Query.SetParameter("TaiKhoanId", TaiKhoanId);
			Query.SetParameter("Ref", Ref);
			If Not Query.Execute().IsEmpty() Then
				DungChungServer.BaoLoi("Tài khoản 1C này đã được gán cho người dùng khác.", "TaiKhoanId", ThisObject);
				Cancel = True;
			EndIf;
		Except
			SetPrivilegedMode(False);
			Raise;
		EndTry;
		SetPrivilegedMode(False);
	EndIf;
EndProcedure

#EndIf
