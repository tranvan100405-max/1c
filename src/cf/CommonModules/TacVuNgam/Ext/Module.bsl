// Các tác vụ chạy nền theo lịch hệ thống

Procedure XuLyHanCoc() Export
	// Tìm mọi đơn đã ghi sổ, đang GiuCho và quá hạn giữ chỗ
	ThoiDiemHienTai = CurrentSessionDate();
	Query = New Query;
	Query.Text =
		"SELECT
		|	DonDatTour.Ref AS DonRef
		|FROM
		|	Document.DonDatTour AS DonDatTour
		|WHERE
		|	DonDatTour.Posted
		|	AND DonDatTour.TrangThai = VALUE(Enum.TrangThaiDon.GiuCho)
		|	AND DonDatTour.HanGiu < &ThoiDiemHienTai";
	Query.SetParameter("ThoiDiemHienTai", ThoiDiemHienTai);

	Selection = Query.Execute().Select();
	While Selection.Next() Do
		DonRef = Selection.DonRef;
		DotRef = Undefined;
		SalesRef = Undefined;
		SoDon = "";
		DaChuyenHetHan = False;

		BeginTransaction();
		Try
			Khoa = New DataLock;
			MucKhoa = Khoa.Add("Document.DonDatTour");
			MucKhoa.Mode = DataLockMode.Exclusive;
			MucKhoa.SetValue("Ref", DonRef);
			Khoa.Lock();

			DonObj = DonRef.GetObject();
			If DonObj <> Undefined
				And DonObj.Posted
				And DonObj.TrangThai = Enums.TrangThaiDon.GiuCho
				And DonObj.HanGiu < CurrentSessionDate() Then

				DotRef = DonObj.Dot;
				SalesRef = DonObj.Sales;
				SoDon = TrimAll(DonObj.Number);
				DonObj.TrangThai = Enums.TrangThaiDon.HetHan;
				DonObj.AdditionalProperties.Insert("TuTacVuNgam", True);
				DonObj.Write(DocumentWriteMode.Posting);
				DaChuyenHetHan = True;
			EndIf;

			CommitTransaction();
		Except
			If TransactionActive() Then
				RollbackTransaction();
			EndIf;
			WriteLogEvent(
				"TourCore.NhaCho",
				EventLogLevel.Error,
				Metadata.Documents.DonDatTour,
				DonRef,
				ErrorDescription()
			);
			Continue;
		EndTry;

		// Gửi thông báo sau khi đã chốt giao dịch nhả chỗ
		If DaChuyenHetHan Then
			Try
				ThongBaoServer.GuiChoNguoi(
					SalesRef,
					Enums.LoaiThongBao.HetHanCoc,
					"Đơn " + SoDon + " đã quá hạn cọc, chỗ đã được trả.",
					DonRef
				);
			Except
				WriteLogEvent("TourCore.NhaCho", EventLogLevel.Error, Metadata.Documents.DonDatTour, DonRef, ErrorDescription());
			EndTry;
		EndIf;
	EndDo;
EndProcedure
