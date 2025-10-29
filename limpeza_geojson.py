import geopandas as gpd
gdf = gpd.read_file("Limite_de_Bairros.geojson")
gdf = gdf.explode(index_parts=False)  # divide MultiPolygons em Polygons
gdf.to_file("Limite_de_Bairros_limpo.geojson", driver="GeoJSON")
