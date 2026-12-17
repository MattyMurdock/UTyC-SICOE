---
Fecha: 2026-12-15
última_mod: 2026-12-16
Archivo: "[[Llenar_Eliminar_interinos.js]]"
---
# Version 01
- Este aun no ha sido modificado.
# Version 02
 Modifica este script para que haga lo siguiente:
 - Tomar de la hoja "ORDENAMIENTO_INTERINOS" y corregirlos en "BD_RECEPCION".
 - Los datos de ORDENAMIENTO_INTERINOS vienen asi: Fila original	Gr	Estatus	Fecha	No.Oficio	Solicita	Nombre	Curp	Número Telefónico	Sexo	Perfil Educativo	Opciones de Municipios	Tipo de Interinato	Nombre del titular	Motivo de Interinato	Periodo de Interinato	Nivel Educativo	Escuela Asignada	Horas Asignadas	Municipio Asignado	Observación	Continuidad	Registro USICAMM
 - Los datos de BD_RECEPCION vienen asi: Gr	Estatus	Fecha	No.Oficio	Solicita	Nombre	Curp	Número Telefónico	Sexo	Perfil Educativo	Opciones de Municipios	Tipo de Interinato	Nombre del titular	Motivo de Interinato	Periodo de Interinato	Nivel Educativo	Escuela Asignada	Horas Asignadas	Municipio Asignado	Observación	Continuidad	Registro USICAMM
 - Los datos a corregir son: Nombre	Curp	Número Telefónico	Sexo	Perfil, y tienen tomar los datos como verdaderos de la hoja "ORDENAMIENTO_INTERINOS".
 - Despues debe verificar que se cumpla la regla, si hay más de 1 registro de interino sin datos en Nombre del titular y Periodo de Interinato, se deben borrar y dejar solo uno, es decir, si hay un interino con 5 registros, 3 estan vacios en Nombre del titular y Periodo de Interinato, se borran 2 de esos, y querian 3 registros en total.