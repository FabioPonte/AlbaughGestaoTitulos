SELECT 
	  ORCT.CardCode AS "Cód. cliente"
	, ORCT.CardName AS "Nome cliente"
	, ORCT.DocNum  AS "Nº doc SAP"
	, OINV.Serial AS "Nº NF"
	, CONCAT(RCT2.InstId, ' de ', OINV.Installmnt) AS "Parcela"
	, INV6.DueDate AS "Data vencimento"
	, OINV.NfeValue AS "Valor bruto"
	, OINV.DiscSum AS "Desconto"
	, OINV.DocTotal AS "Valor líquido"
	, '' AS "Data de vencimento real"
	, '' AS "Prazo"
	, '' AS "Taxa"
	, ORCT.DocDate AS "Data operação"
	--, RCT1.LineID 
	, '' AS "Banco"
	, ORCT.BoeAcc AS "CC banco"
	, ORCT.BPLName AS "Filial"
	, OUSR.USER_CODE AS "Usuário"
	FROM ORCT 
/*	LEFT JOIN RCT1 
		ON RCT1.DocNum = ORCT.DocNum*/
	INNER JOIN RCT2 
		ON RCT2.DocNum = ORCT.DocNum
	INNER JOIN OINV
		ON OINV.DocEntry = RCT2.DocEntry 
	INNER JOIN INV6
		ON INV6.DocEntry = OINV.DocEntry 
		AND INV6.InstlmntID = RCT2.InstId
	INNER JOIN OUSR
		ON OUSR.USERID = ORCT.UserSign
	WHERE OINV.Serial =  331872