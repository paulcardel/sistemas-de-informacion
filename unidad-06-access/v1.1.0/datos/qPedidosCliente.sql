SELECT P.IdPedido,C.Nombre,P.FechaPedido FROM Clientes AS C INNER JOIN Pedidos AS P ON C.IdCliente=P.IdCliente ORDER BY P.IdPedido;
