# QM Trade Hub — Guía de Despliegue 100% Gratuito con Google Workspace

Esta guía explica cómo conectar tu nueva Web App **QM Trade Hub** con **Google Sheets** y **Google Drive** en menos de 10 minutos, sin pagar licencias por usuario y sin límite de clientes/aliados.

---

## ¿Qué acabamos de crear en tu carpeta `QM trade`?
* `index.html` + `styles.css` + `app.js`: La Web App completa con el estilo visual de **Quality Metal Venezuela** (paleta `#000000`, `#333333`, `#FFFFFF`, tipografía **Helvetica**, bordes arquitectónicos rectos y el logo **QM 100% Acero Inoxidable**).
* `assets/qm-logo.png` y `js/logo-data.js`: Tu logotipo integrado para la web y para que salga nítido en cada **PDF**.
* `google-workspace/Code.gs`: El puente gratuito hacia tu **Google Sheets** y **Google Drive**.

---

## Paso 1: Crear la Base de Datos en Google Sheets (2 minutos)
1. Entra a tu cuenta de **Google Workspace / Google Drive**.
2. Crea una nueva **Hoja de cálculo de Google (Google Sheets)** y nómbrala, por ejemplo:
   `QM Trade - Base de Solicitudes`
3. No tienes que crear columnas manualmente: el script las creará automáticamente con los colores corporativos de QM (`#333333` y `#FFFFFF`) cuando entre la primera solicitud.

---

## Paso 2: Activar el puente Google Apps Script (4 minutos)
1. Dentro de esa misma Hoja de cálculo, ve al menú superior:
   **Extensiones → Apps Script**
2. Borra el texto de ejemplo (`function myFunction() {}`).
3. Abre el archivo `google-workspace/Code.gs` de esta carpeta, copia **todo** el contenido y pégalo allí.
   * *(Opcional)* En la línea `NOTIFY_EMAIL: ""`, puedes escribir tu correo (ej. `"trademarketing@qm.com.ve"`) para recibir un aviso automático cada vez que un cliente o vendedor registre un exhibidor.
4. Haz clic en **Guardar** (ícono de disquete).
5. Arriba a la derecha, haz clic en **Implementar → Nueva implementación**.
6. En el engranaje de "Seleccionar tipo", elige **Aplicación web**:
   * **Descripción:** `QM Trade Hub v1`
   * **Ejecutar como:** `Yo (tu correo)`
   * **Quién tiene acceso:** `Cualquier usuario` *(esto permite que tus clientes, aliados y vendedores usen la app sin pagar licencias ni errores de permisos).*
7. Haz clic en **Implementar**, autoriza los permisos de Sheets y Drive cuando Google te lo pida, y **copia la URL de la aplicación web** (termina en `/exec`).

---

## Paso 3: Conectar y Publicar la Web App (3 minutos)
1. Abre `index.html` en tu navegador (Chrome o Edge).
2. Arriba a la derecha haz clic en **Configurar Google Workspace**.
3. Pega la URL terminada en `/exec` y presiona **Guardar Conexión**.
4. **Para compartirla con clientes y fuerza de ventas en Caracas y toda Venezuela:**
   * Como la app es 100% HTML/CSS/JS estático, puedes subir esta carpeta gratis a **Google Sites / Firebase Hosting / Netlify Drop / Cloudflare Pages / GitHub Pages** (todas tienen plan gratuito de $0) y compartir ese enlace o un **código QR** con tus vendedores y clientes.

---

## ¿Qué datos reales necesito de ti para dejar las listas 100% personalizadas?
La app ya funciona con listas base reales de Venezuela, pero para dejarla a la medida exacta de Quality Metal:
1. **Lista exacta de Zonas y Gerentes de Zona** (Nombre y Apellido de cada gerente).
2. **Lista de Solicitantes** (Nombres de tus ejecutivos/mercaderistas, o si prefieres dejar campo libre + rol).
3. **Catálogo maestro de SKUs** (Excel/CSV con Código, Producto, Marca y Acabados de **QM, Mhiler y Bernoti**) para que el vendedor solo busque por nombre/código en un desplegable sin tener que tipear.
4. **Medidas estándar reales (cm)** de tus 7 tipos de exhibidores (*Acanalado, Tabla ferretera, Rotativo, Isla estándar, Mueble con gaveta, Tótem, Panel de pared*).
