-- Executar com leitura autorizada e sem lançamentos concorrentes.
-- Cada origem é agregada separadamente para evitar multiplicação de linhas.
WITH Pagos AS (
    SELECT VendaID, FormaPagamento, SUM(Valor) AS Pago
    FROM dbo.PagamentosVenda
    GROUP BY VendaID, FormaPagamento
), Caixa AS (
    SELECT VendaID, FormaPagamento,
        SUM(CASE WHEN TipoMovimento = 'VENDA' THEN Valor ELSE 0 END) AS Entrada,
        SUM(CASE WHEN TipoMovimento = 'ESTORNO' THEN Valor ELSE 0 END) AS Estorno
    FROM dbo.MovimentosCaixa
    WHERE VendaID IS NOT NULL
    GROUP BY VendaID, FormaPagamento
), Itens AS (
    SELECT VendaID, ProdutoID, SUM(CONVERT(BIGINT, Quantidade)) AS QuantidadeTotal
    FROM dbo.ItensVenda
    WHERE TipoItem = 'P'
    GROUP BY VendaID, ProdutoID
), Estoque AS (
    SELECT VendaID, ProdutoID,
        SUM(CASE WHEN TipoMovimento = 'S' THEN CONVERT(BIGINT, Quantidade) ELSE 0 END) AS Saida,
        SUM(CASE WHEN TipoMovimento = 'E' THEN CONVERT(BIGINT, Quantidade) ELSE 0 END) AS Retorno
    FROM dbo.MovimentacoesEstoque
    WHERE VendaID IS NOT NULL
    GROUP BY VendaID, ProdutoID
)
SELECT v.VendaID, 'Venda / pagamentos' AS Origem, v.NumeroVenda AS Referencia
FROM dbo.Vendas v
WHERE v.Status IN ('FINALIZADA', 'CANCELADA') AND
    (v.TotalVenda <> COALESCE((SELECT SUM(Pago) FROM Pagos WHERE VendaID = v.VendaID), 0)
    OR v.SubTotal <> COALESCE((SELECT SUM(SubTotal) FROM dbo.ItensVenda WHERE VendaID = v.VendaID), 0))
UNION ALL
SELECT v.VendaID, 'Caixa / estorno', COALESCE(p.FormaPagamento, c.FormaPagamento)
FROM Pagos p
FULL JOIN Caixa c ON p.VendaID = c.VendaID AND p.FormaPagamento = c.FormaPagamento
JOIN dbo.Vendas v ON v.VendaID = COALESCE(p.VendaID, c.VendaID)
WHERE p.Pago IS NULL OR c.Entrada IS NULL OR p.Pago <> c.Entrada
    OR c.Estorno <> CASE WHEN v.Status = 'CANCELADA' THEN p.Pago ELSE 0 END
UNION ALL
SELECT v.VendaID, 'Estoque / retorno', CONVERT(VARCHAR(20), COALESCE(i.ProdutoID, e.ProdutoID))
FROM Itens i
FULL JOIN Estoque e ON i.VendaID = e.VendaID AND i.ProdutoID = e.ProdutoID
JOIN dbo.Vendas v ON v.VendaID = COALESCE(e.VendaID, i.VendaID)
WHERE i.QuantidadeTotal IS NULL OR e.Saida IS NULL OR e.Saida <> i.QuantidadeTotal
    OR e.Retorno <> CASE WHEN v.Status = 'CANCELADA' THEN i.QuantidadeTotal ELSE 0 END;
