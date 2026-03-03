export const msalConfig = {
    auth: {
        clientId: import.meta.env.VITE_CLIENT_ID || "CLIENT_ID_NO_CONFIGURADO",
        // Single-tenant: usar el Tenant ID específico.
        // Multi-tenant: cambiar por 'common' u 'organizations'.
        authority: `https://login.microsoftonline.com/${import.meta.env.VITE_TENANT_ID || 'common'}`,
        redirectUri: window.location.origin, // Se adapta automáticamente al dominio actual (local o producción)
    },
    cache: {
        cacheLocation: "sessionStorage", // Recomendado para SPAs: evita que el token persista entre pestañas
        storeAuthStateInCookie: false,
    }
};

// Scopes necesarios para el login.
// - openid y profile: garantizan que el ID Token incluya nombre, correo y otros claims básicos
// - User.Read: necesario para que MSAL pueda refrescar tokens silenciosamente
export const loginRequest = {
    scopes: ["openid", "profile", "User.Read"]
};
