SELECT C.IdCliente,C.Nombre,Count(P.IdPedido) AS NumPedidos FROM Clientes AS C LEFT JOIN Pedidos AS P ON C.IdCliente=P.IdCliente GROUP BY C.IdCliente,C.Nombre ORDER BY C.Nombre;
