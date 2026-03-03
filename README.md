# Liverpool SSO Demo — Guía para Desarrolladores

Aplicación React (SPA) que implementa **Single Sign-On** con Microsoft Entra ID. Al integrarla, tus usuarios podrán autenticarse con su cuenta corporativa de Microsoft y la app mostrará su **nombre**, **correo** y los **grupos** a los que pertenecen.

---

## 📦 Librerías Utilizadas

| Librería | Versión | ¿Para qué sirve? |
|---|---|---|
| `@azure/msal-browser` | ^3.10 | Librería core de Microsoft que implementa el flujo **OAuth 2.0 Authorization Code con PKCE** en el navegador. Gestiona tokens, caché de sesión y renovación automática. |
| `@azure/msal-react` | ^2.0 | Wrapper de React para `msal-browser`. Proporciona componentes como `<MsalProvider>`, `<AuthenticatedTemplate>`, y hooks como `useMsal()` para integrar la autenticación de forma declarativa. |
| `react` / `react-dom` | ^18.2 | Framework UI. |
| `vite` | ^5.1 | Bundler/dev server rápido para desarrollo local. |

---

## 🔑 Lo que necesitas pedir al Administrador de Entra ID

Antes de poder correr la app, necesitas que tu administrador de Entra ID te proporcione lo siguiente:

| Dato | Variable de entorno | Descripción |
|---|---|---|
| **Client ID** (Application ID) | `VITE_CLIENT_ID` | El identificador único de tu aplicación registrada en Entra ID. Es un GUID tipo `xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx`. |
| **Tenant ID** (Directory ID) | `VITE_TENANT_ID` | El identificador del directorio (tenant) de tu organización en Microsoft Entra ID. También es un GUID. |

### Permisos que debe tener tu App Registration

Pídele a tu administrador que el registro de la app en Entra ID tenga:

1. **Redirect URI tipo SPA** configurado como `http://localhost:5173/` (para desarrollo local).
2. **Permiso `User.Read`** (Microsoft Graph) — para poder leer el perfil básico del usuario.
3. **Groups Claim habilitado** — en la sección "Token Configuration" del App Registration, debe estar agregado el claim de grupos. Sin esto, la app no podrá mostrar los grupos del usuario.

> 💡 **Tip**: Si en producción tu app estará en otro dominio (ej. `https://mi-app.liverpool.com.mx`), pide que ese dominio también sea agregado como Redirect URI tipo SPA.

---

## ⚙️ Configuración del Proyecto

### 1. Clonar e instalar dependencias

```bash
cd frontend
npm install
```

Esto instalará todas las dependencias definidas en `package.json`, incluyendo las librerías de MSAL.

### 2. Crear archivo de variables de entorno

Copia el archivo de ejemplo y llénalo con los datos que te proporcionó tu administrador:

```bash
cp .env.example .env
```

Edita `frontend/.env`:

```env
VITE_CLIENT_ID="tu-client-id-aquí"
VITE_TENANT_ID="tu-tenant-id-aquí"
```

> ⚠️ **Importante**: Las variables con prefijo `VITE_` son expuestas al navegador por Vite. Esto es seguro porque el Client ID y Tenant ID son valores **públicos** en el flujo PKCE (no son secretos).

### 3. Levantar el servidor de desarrollo

```bash
npm run dev
```

La app estará disponible en **http://localhost:5173/**

---

## 🧪 Cómo Probar

1. Abre `http://localhost:5173` en tu navegador.
2. Haz clic en **"Iniciar Sesión con Microsoft"**.
3. Se abrirá un popup de Microsoft — inicia sesión con tu cuenta corporativa.
4. Tras autenticarte, verás tu **nombre**, **correo** y la lista de **grupos** (como GUIDs) a los que perteneces.

Si no ves grupos, confirma con tu administrador que el **Groups Claim** esté habilitado en el Token Configuration del App Registration.

---

## 📁 Estructura del Proyecto

```
frontend/
├── index.html          # HTML base con Google Fonts y CSS variables Liverpool
├── package.json        # Dependencias y scripts
├── vite.config.js      # Configuración de Vite
├── .env.example        # Template de variables de entorno
├── .env                # Tu configuración local (no se sube a git)
└── src/
    ├── main.jsx        # Inicialización de MSAL + MsalProvider
    ├── authConfig.js   # Configuración de MSAL (client ID, tenant, scopes)
    └── App.jsx         # Componente principal (login, perfil, grupos)
```

---

## 📖 ¿Cómo funciona internamente?

### Flujo de autenticación

1. **`authConfig.js`** define el `clientId`, `authority` (URL del tenant) y los `scopes` necesarios (`openid`, `profile`, `User.Read`).
2. **`main.jsx`** crea una instancia de `PublicClientApplication` con esa config y la pasa como provider a toda la app React.
3. Cuando el usuario hace clic en "Iniciar Sesión", **`App.jsx`** llama a `instance.loginPopup()` — MSAL abre un popup de Microsoft, el usuario se autentica, y MSAL recibe un **ID Token** con los datos del usuario.
4. El **ID Token** contiene "claims" (datos firmados) como `name`, `preferred_username` (correo), y `groups` (IDs de grupos).
5. La app extrae esos claims y los muestra en pantalla. **No se necesita backend** — toda la validación la hace MSAL contra los servidores de Microsoft.

### ¿Qué pasa con los grupos?

- Si el administrador habilitó el **Groups Claim**, el token incluirá un array `groups` con los **Object IDs** (GUIDs) de los grupos de Entra ID.
- Si el usuario pertenece a **más de 200 grupos**, Entra ID no puede incluirlos todos en el token (limits de JWT). En ese caso la app muestra un aviso de "Groups Overage" indicando que se necesita consultar Microsoft Graph API para obtener la lista completa.

---

## 🚀 Build de Producción

```bash
npm run build
```

Genera archivos estáticos optimizados en `frontend/dist/`. Estos se pueden servir desde cualquier servidor web (Nginx, Apache, Azure Static Web Apps, etc.).

> Recuerda pedir a tu administrador que agregue la URL de producción como Redirect URI tipo SPA en el App Registration.
