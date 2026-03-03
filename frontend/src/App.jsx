import React, { useState } from "react";
import { useMsal, AuthenticatedTemplate, UnauthenticatedTemplate } from "@azure/msal-react";
import { loginRequest } from "./authConfig";

// ─── Paleta Liverpool (Rosa institucional, NO rojo) ─────────────────────────
const C = {
    pink: "#E91E8C",   // Rosa institucional — color dominante de marca
    pinkDark: "#D81B60",   // Hover / profundidad
    pinkLight: "#FDE8F3",   // Fondos de cards y secciones
    pinkSoft: "#F8BBD9",   // Badges suaves
    paleRose: "#FFF0F7",   // Fondo general de página
    black: "#0A0A0A",   // Texto principal
    charcoal: "#1C1C1C",   // Texto secundario
    gray: "#757575",   // Metadata / texto terciario
    border: "#F0C8E0",   // Bordes sutiles
    white: "#FFFFFF",
    success: "#2E7D32",
    successBg: "#E8F5E9",
    warning: "#F57F17",
    warningBg: "#FFF8E1",
    error: "#B71C1C",
    errorBg: "#FFEBEE",
};

const App = () => {
    const { instance } = useMsal();
    const [loading, setLoading] = useState(false);
    const [loginError, setLoginError] = useState(null);

    // getActiveAccount() — forma recomendada en MSAL v3
    const activeAccount = instance.getActiveAccount();
    const idTokenClaims = activeAccount?.idTokenClaims || {};

    const email = idTokenClaims.preferred_username || idTokenClaims.email || idTokenClaims.upn || "No disponible";
    const name = activeAccount?.name || "No disponible";
    const groups = idTokenClaims.groups || [];

    // Groups Overage: >200 grupos → Entra ID omite 'groups' y agrega '_claim_names'
    const hasGroupsOverage = !!idTokenClaims._claim_names?.groups;

    const handleLogin = async () => {
        setLoading(true);
        setLoginError(null);
        try {
            await instance.loginPopup(loginRequest);
        } catch (e) {
            if (e.errorCode !== "user_cancelled") {
                console.error("Error al iniciar sesión:", e);
                setLoginError(e.message || "Error desconocido.");
            }
        } finally {
            setLoading(false);
        }
    };

    const handleLogout = () => {
        instance.logoutPopup({
            account: activeAccount,
            postLogoutRedirectUri: window.location.origin,
            mainWindowRedirectUri: window.location.origin,
        });
    };

    return (
        <div style={{ minHeight: "100vh", backgroundColor: C.paleRose, fontFamily: "'DM Sans', sans-serif" }}>

            {/* ── Header ── */}
            <header style={headerStyle}>
                <div style={{ display: "flex", alignItems: "center", gap: "14px" }}>
                    {/* Logo "LIVERPOOL" estilo Josefin Sans */}
                    <span style={{
                        fontFamily: "'Josefin Sans', sans-serif",
                        color: C.white,
                        fontSize: "1.35rem",
                        fontWeight: "700",
                        letterSpacing: "0.12em",
                        textTransform: "uppercase",
                    }}>
                        Liverpool
                    </span>
                    <span style={{
                        color: "rgba(255,255,255,0.55)",
                        fontSize: "0.72rem",
                        borderLeft: "1px solid rgba(255,255,255,0.35)",
                        paddingLeft: "14px",
                        letterSpacing: "0.04em",
                    }}>
                        Portal SSO Corporativo
                    </span>
                </div>
                <AuthenticatedTemplate>
                    <button onClick={handleLogout} style={ghostBtn}>Cerrar Sesión</button>
                </AuthenticatedTemplate>
            </header>

            {/* ── Main ── */}
            <main style={{ maxWidth: "640px", margin: "2.5rem auto", padding: "0 1.25rem" }}>

                {/* ── Sin autenticar ── */}
                <UnauthenticatedTemplate>
                    <div style={cardStyle}>
                        <div style={{ textAlign: "center", marginBottom: "1.75rem" }}>
                            {/* Ícono rosa */}
                            <div style={{
                                width: "60px", height: "60px", borderRadius: "50%",
                                background: `linear-gradient(135deg, ${C.pink}, ${C.pinkDark})`,
                                display: "flex", alignItems: "center", justifyContent: "center",
                                margin: "0 auto 1.25rem",
                                boxShadow: "0 4px 16px rgba(233,30,140,0.25)",
                            }}>
                                <span style={{ fontSize: "1.6rem" }}>🔐</span>
                            </div>
                            <h1 style={{
                                margin: 0,
                                fontSize: "1.6rem",
                                fontFamily: "'Josefin Sans', sans-serif",
                                fontWeight: "700",
                                color: C.black,
                            }}>
                                Acceso Corporativo
                            </h1>
                            <p style={{ color: C.gray, marginTop: "0.6rem", fontSize: "0.9rem", lineHeight: "1.5" }}>
                                Inicia sesión con tu cuenta corporativa de Microsoft<br />para acceder al portal de colaboradores.
                            </p>
                        </div>

                        {loginError && (
                            <div style={{ ...alertBase, backgroundColor: C.errorBg, color: C.error, borderColor: "#FFCDD2", marginBottom: "1.25rem" }}>
                                <strong>Error:</strong> {loginError}
                            </div>
                        )}

                        <button
                            onClick={handleLogin}
                            disabled={loading}
                            style={{ ...pinkBtn, width: "100%", justifyContent: "center", opacity: loading ? 0.7 : 1 }}
                        >
                            {loading ? "Conectando..." : "Iniciar Sesión con Microsoft"}
                        </button>

                        <p style={{ fontSize: "0.75rem", color: C.gray, textAlign: "center", marginTop: "1.25rem", lineHeight: "1.5" }}>
                            Tus credenciales son gestionadas por Microsoft Entra ID.<br />
                            Liverpool no almacena tu contraseña.
                        </p>
                    </div>
                </UnauthenticatedTemplate>

                {/* ── Autenticado ── */}
                <AuthenticatedTemplate>

                    {/* Card: Perfil */}
                    <div style={{ ...cardStyle, borderTop: `4px solid ${C.pink}`, marginBottom: "1rem" }}>
                        <div style={{ display: "flex", alignItems: "center", gap: "1rem", flexWrap: "wrap" }}>
                            <div style={{
                                width: "50px", height: "50px", borderRadius: "50%",
                                background: `linear-gradient(135deg, ${C.pink}, ${C.pinkDark})`,
                                color: C.white,
                                display: "flex", alignItems: "center", justifyContent: "center",
                                fontFamily: "'Josefin Sans', sans-serif",
                                fontWeight: "700", fontSize: "1.25rem", flexShrink: 0,
                                boxShadow: "0 2px 8px rgba(233,30,140,0.2)",
                            }}>
                                {name.charAt(0).toUpperCase()}
                            </div>
                            <div style={{ flex: 1 }}>
                                <h2 style={{ margin: 0, fontSize: "1.1rem", color: C.black, fontWeight: "600" }}>{name}</h2>
                                <p style={{ margin: "2px 0 0", color: C.gray, fontSize: "0.85rem" }}>{email}</p>
                            </div>
                            <span style={{
                                backgroundColor: C.successBg, color: C.success,
                                borderRadius: "9999px", padding: "0.2rem 0.7rem",
                                fontSize: "0.75rem", fontWeight: "600",
                            }}>● Activa</span>
                        </div>
                    </div>

                    {/* Card: Grupos */}
                    <Section title="Grupos de Entra ID" icon="👥">
                        {hasGroupsOverage ? (
                            <div style={{ ...alertBase, backgroundColor: C.warningBg, color: C.warning, borderColor: "#FFE082" }}>
                                <strong>⚠️ Groups Overage</strong>
                                <p style={{ margin: "0.4rem 0 0", fontSize: "0.85rem" }}>
                                    +200 grupos. Consulta{" "}
                                    <code style={codeTag}>/me/memberOf</code> en Microsoft Graph con{" "}
                                    <code style={codeTag}>GroupMember.Read.All</code>.
                                </p>
                            </div>
                        ) : groups.length > 0 ? (
                            <>
                                <TagList items={groups} bg={C.pinkLight} color={C.pinkDark} />
                            </>
                        ) : (
                            <EmptyNote text='Sin grupos. Ve a "Token Configuration" y agrega un "Groups claim".' />
                        )}
                    </Section>
                </AuthenticatedTemplate>
            </main>

            {/* ── Footer ── */}
            <footer style={{ textAlign: "center", padding: "2rem 1rem", color: C.gray, fontSize: "0.75rem" }}>
                © {new Date().getFullYear()} El Puerto de Liverpool, S.A.B. de C.V. · Portal SSO Corporativo
            </footer>
        </div>
    );
};

// ─── Sub-componentes ──────────────────────────────────────────────────────────

const Section = ({ title, icon, children }) => (
    <div style={{ ...cardStyle, marginBottom: "1rem" }}>
        <h3 style={{ margin: "0 0 0.85rem", fontSize: "0.9rem", fontWeight: "600", color: "#0A0A0A", display: "flex", alignItems: "center", gap: "0.5rem" }}>
            {icon} {title}
        </h3>
        {children}
    </div>
);

const TagList = ({ items, bg, color }) => (
    <div style={{ display: "flex", flexWrap: "wrap", gap: "0.4rem" }}>
        {items.map((item, i) => (
            <span key={i} style={{
                backgroundColor: bg, color,
                padding: "0.2rem 0.6rem",
                borderRadius: "9999px",
                fontSize: "0.78rem",
                fontFamily: "monospace",
                fontWeight: "500",
            }}>{item}</span>
        ))}
    </div>
);

const EmptyNote = ({ text }) => (
    <p style={{ margin: 0, color: "#757575", fontStyle: "italic", fontSize: "0.84rem" }}>{text}</p>
);

// ─── Estilos ──────────────────────────────────────────────────────────────────

const headerStyle = {
    backgroundColor: "#E91E8C",
    padding: "0 1.75rem",
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    height: "56px",
    boxShadow: "0 2px 12px rgba(233,30,140,0.30)",
};

const cardStyle = {
    backgroundColor: "#FFFFFF",
    border: "1px solid #F0C8E0",
    borderRadius: "10px",
    padding: "1.5rem",
    boxShadow: "0 1px 6px rgba(233,30,140,0.06)",
};

const pinkBtn = {
    display: "inline-flex", alignItems: "center", gap: "0.5rem",
    background: "linear-gradient(135deg, #E91E8C, #D81B60)",
    color: "#FFFFFF",
    border: "none",
    borderRadius: "6px",
    padding: "0.75rem 1.5rem",
    cursor: "pointer",
    fontSize: "0.95rem",
    fontWeight: "700",
    letterSpacing: "0.01em",
    boxShadow: "0 3px 12px rgba(233,30,140,0.25)",
    transition: "opacity 150ms ease, transform 150ms ease",
};

const ghostBtn = {
    backgroundColor: "transparent",
    color: "#FFFFFF",
    border: "1.5px solid rgba(255,255,255,0.6)",
    borderRadius: "5px",
    padding: "0.3rem 0.85rem",
    cursor: "pointer",
    fontSize: "0.8rem",
    fontWeight: "600",
    transition: "background-color 150ms ease",
};

const alertBase = {
    padding: "0.85rem 1rem",
    borderRadius: "6px",
    border: "1px solid transparent",
    fontSize: "0.85rem",
    lineHeight: "1.5",
};

const codeTag = {
    backgroundColor: "#FDE8F3",
    borderRadius: "3px",
    padding: "1px 5px",
    fontFamily: "monospace",
    fontSize: "0.82em",
    color: "#D81B60",
};

export default App;
