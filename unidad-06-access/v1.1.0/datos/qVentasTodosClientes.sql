SELECT C.IdCliente,C.Nombre,Nz(V.TotalVentas,0) AS VentasUSD FROM Clientes AS C LEFT JOIN qVentasCliente AS V ON C.IdCliente=V.IdCliente ORDER BY C.Nombre;
