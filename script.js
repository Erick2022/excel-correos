let datos = [];

document.getElementById("excelFile").addEventListener("change", function(e){

    const reader = new FileReader();

    reader.onload = function(event){

        const data = new Uint8Array(event.target.result);

        const workbook = XLSX.read(data, {type:"array"});

        const sheet = workbook.Sheets[workbook.SheetNames[0]];

        const json = XLSX.utils.sheet_to_json(sheet);

        datos = json;

        console.log(datos);

    };

    reader.readAsArrayBuffer(e.target.files[0]);

});
// 2️⃣ Función para obtener correos
function obtenerCorreos() {

       // 🔴 VALIDACIÓN 
       if (datos.length === 0) {
        alert("Primero debes cargar un Excel");
        return;
    }
   
    let correos = new Set();

    datos.forEach(fila => {

        let correoEMV = fila["Directorio EMV.CORREO"];
        let correoETT = fila["Directorio ETT.CORREO"];

        if (correoEMV) correos.add(correoEMV);
        if (correoETT) correos.add(correoETT);

        if (correoEMV) correos.add(correoEMV.trim());
        if (correoETT) correos.add(correoETT.trim());   

    });
    if (correos.size === 0) {
        alert("No se encontraron correos");
        return;
    }
    let lista = Array.from(correos).join("\n");

    document.getElementById("resultado").innerText = lista;

    const blob = new Blob([lista], { type: "text/plain" });

    const enlace = document.createElement("a");
    enlace.href = URL.createObjectURL(blob);
    enlace.download = "correos.txt";

    enlace.click();
}