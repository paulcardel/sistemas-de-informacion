SELECT IdCliente, Nombre, Sum(Importe) AS TotalVentas FROM qLineasVenta GROUP BY IdCliente, Nombre ORDER BY Sum(Importe) DESC;
