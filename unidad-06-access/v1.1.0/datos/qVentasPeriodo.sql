PARAMETERS [Fecha inicial] DateTime, [Fecha final exclusiva] DateTime;
SELECT IdPedido, Nombre, Producto, Importe FROM qLineasVenta WHERE FechaPedido >= [Fecha inicial] AND FechaPedido < [Fecha final exclusiva];
