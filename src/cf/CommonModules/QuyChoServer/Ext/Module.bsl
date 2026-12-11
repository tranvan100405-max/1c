// Tính số chỗ chờ cọc, đã cọc, còn trống của đợt khởi hành

Function ThongTinCho(DotRef) Export
	KetQua = New Structure("TongSoCho, ChoCoc, DaCoc, ChoTrong", 0, 0, 0, 0);
	If Not ValueIsFilled(DotRef) Then
		Return KetQua;
	EndIf;

	Query = New Query;
	Query.Text =
		"SELECT
		|	MoDotKhoiHanh.TongSoCho AS TongSoCho
		|FROM
		|	Document.MoDotKhoiHanh AS MoDotKhoiHanh
		|WHERE
		|	MoDotKhoiHanh.Ref = &Dot
		|;
		|SELECT
		|	QuyChoBalance.TrangThaiCho AS TrangThaiCho,
		|	QuyChoBalance.SoChoBalance AS SoCho
		|FROM
		|	AccumulationRegister.QuyCho.Balance(, Dot = &Dot) AS QuyChoBalance";
	Query.SetParameter("Dot", DotRef);
	Batch = Query.ExecuteBatch();

	If Not Batch[0].IsEmpty() Then
		SelDot = Batch[0].Select();
		SelDot.Next();
		KetQua.TongSoCho = SelDot.TongSoCho;
	EndIf;

	SelCho = Batch[1].Select();
	While SelCho.Next() Do
		If SelCho.TrangThaiCho = Enums.TrangThaiCho.ChoCoc Then
			KetQua.ChoCoc = SelCho.SoCho;
		ElsIf SelCho.TrangThaiCho = Enums.TrangThaiCho.DaCoc Then
			KetQua.DaCoc = SelCho.SoCho;
		EndIf;
	EndDo;

	KetQua.ChoTrong = KetQua.TongSoCho - KetQua.ChoCoc - KetQua.DaCoc;
	Return KetQua;
EndFunction

Function ChoTrong(DotRef) Export
	Return ThongTinCho(DotRef).ChoTrong;
EndFunction

Function TongChoDangGiuCuaSales(SalesRef, DonLoaiTru = Undefined) Export
	If Not ValueIsFilled(SalesRef) Then
		Return 0;
	EndIf;
	Query = New Query;
	Query.Text =
		"SELECT
		|	SUM(DonDatTour.SoKhach) AS TongSoKhach
		|FROM
		|	Document.DonDatTour AS DonDatTour
		|WHERE
		|	DonDatTour.Posted
		|	AND DonDatTour.TrangThai = VALUE(Enum.TrangThaiDon.GiuCho)
		|	AND DonDatTour.Sales = &Sales
		|	AND DonDatTour.Ref <> &DonLoaiTru";
	Query.SetParameter("Sales", SalesRef);
	If DonLoaiTru = Undefined Then
		Query.SetParameter("DonLoaiTru", Documents.DonDatTour.EmptyRef());
	Else
		Query.SetParameter("DonLoaiTru", DonLoaiTru);
	EndIf;
	KetQua = Query.Execute();
	If KetQua.IsEmpty() Then
		Return 0;
	EndIf;
	Selection = KetQua.Select();
	Selection.Next();
	Return ?(Selection.TongSoKhach = Null, 0, Selection.TongSoKhach);
EndFunction
