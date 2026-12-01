import pandas as pd

print("¡Python y Pandas están funcionando correctamente!")

# Datos de prueba rápido (luego aquí pondrás tu archivo de inventario/ventas)
df_prueba = pd.DataFrame({
    "producto": ["Acetaminofén 500mg", "Losartán 50mg", "Ibuprofeno 400mg"],
    "stock_actual": [20, 15, 40],
    "dias_vencer": [15, 60, 150]
})

print("\nTabla de prueba:")
print(df_prueba)

