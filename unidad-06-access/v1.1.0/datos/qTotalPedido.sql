SELECT IdPedido, Sum(Importe) AS TotalPedido FROM qLineasVenta GROUP BY IdPedido ORDER BY IdPedido;
