import React from 'react';
import ReactDOM from 'react-dom/client';
import App from './App.jsx';
import { PublicClientApplication, EventType } from '@azure/msal-browser';
import { MsalProvider } from '@azure/msal-react';
import { msalConfig } from './authConfig';

// Se crea la instancia de PublicClientApplication con la config de MSAL
const msalInstance = new PublicClientApplication(msalConfig);

// Inicializar la instancia antes de renderizar React
msalInstance.initialize().then(() => {

    // Registrar un listener de eventos: cuando el login es exitoso,
    // marcamos esa cuenta como la "active account" en la instancia.
    // Esto es crítico para que getActiveAccount() funcione correctamente
    // cuando hay múltiples cuentas en caché.
    msalInstance.addEventCallback((event) => {
        if (event.eventType === EventType.LOGIN_SUCCESS && event.payload?.account) {
            msalInstance.setActiveAccount(event.payload.account);
        }
    });

    // Si ya había una sesión cacheada (ej. el usuario recargó la página),
    // establecemos la primera cuenta como activa automáticamente.
    const accounts = msalInstance.getAllAccounts();
    if (accounts.length > 0) {
        msalInstance.setActiveAccount(accounts[0]);
    }

    ReactDOM.createRoot(document.getElementById('root')).render(
        <React.StrictMode>
            {/* MsalProvider inyecta el contexto de MSAL a todos los componentes hijos */}
            <MsalProvider instance={msalInstance}>
                <App />
            </MsalProvider>
        </React.StrictMode>,
    );
}).catch((error) => {
    // Si MSAL falla al inicializar (ej. configuración mal formada), loggeamos el error.
    console.error("Error al inicializar MSAL:", error);
    document.getElementById('root').innerHTML =
        `<div style="padding:2rem;color:red;font-family:system-ui"><h2>Error de configuración de autenticación</h2><p>${error.message}</p></div>`;
});

