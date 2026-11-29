SELECT P.IdPedido, P.FechaPedido, C.IdCliente, C.Nombre, X.Producto,
 D.Cantidad, D.PrecioVenta, D.Cantidad * D.PrecioVenta AS Importe
FROM ((Clientes AS C INNER JOIN Pedidos AS P ON C.IdCliente=P.IdCliente)
 INNER JOIN DetallePedido AS D ON P.IdPedido=D.IdPedido)
 INNER JOIN Productos AS X ON D.IdProducto=X.IdProducto;
