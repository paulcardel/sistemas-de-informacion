SELECT IdCliente, Nombre, Sum(Importe) AS TotalVentas FROM qLineasVenta GROUP BY IdCliente, Nombre HAVING Sum(Importe)>=180 ORDER BY Sum(Importe) DESC;
