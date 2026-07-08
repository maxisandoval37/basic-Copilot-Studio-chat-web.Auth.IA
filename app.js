// Configuración de la API
const API_ENDPOINT = 'YOUR_API_ENDPOINT_HERE'; // Reemplaza con tu endpoint de la API

const msalConfig = {
    auth: {
        clientId: "YOUR_CLIENT_ID_HERE", // Reemplaza con tu Client ID
        authority: "YOUR_AUTHORITY_URL_HERE", // Reemplaza con tu URL de autoridad (por ejemplo, https://login.microsoftonline.com/YOUR_TENANT_ID)
        redirectUri: "http://localhost:5500",
    },
    cache: {
        cacheLocation: "localStorage",
        storeAuthStateInCookie: false,
    }
};

const loginRequest = {
    scopes: []  // Sin scopes específicos - solo autenticación básica
};

let msalInstance = null;

try {
    msalInstance = new msal.PublicClientApplication(msalConfig);
} catch (error) {
    console.error('Error inicializando MSAL:', error);
}

// Estado de la aplicación
const app = {
    conversationId: null,
    messages: [],
    isLoading: false,
    isAuthenticated: false,
    accessToken: null,
    
    messagesContainer: null,
    messageInput: null,
    sendButton: null,
    errorMessage: null,
    loadingIndicator: null,
    spinner: null,
    authButton: null,
    authStatus: null,
    userDisplay: null,

    init() {
        this.messagesContainer = document.getElementById('messagesContainer');
        this.messageInput = document.getElementById('messageInput');
        this.sendButton = document.getElementById('sendButton');
        this.errorMessage = document.getElementById('errorMessage');
        this.loadingIndicator = document.getElementById('loadingIndicator');
        this.spinner = document.getElementById('spinner');
        this.authButton = document.getElementById('authButton');
        this.authStatus = document.getElementById('authStatus');
        this.userDisplay = document.getElementById('userDisplay');

        this.sendButton.addEventListener('click', () => this.sendMessage());
        this.authButton.addEventListener('click', () => this.handleAuthClick());
        this.messageInput.addEventListener('keypress', (e) => {
            if (e.key === 'Enter' && !e.shiftKey && this.isAuthenticated) {
                e.preventDefault();
                this.sendMessage();
            }
        });

        this.checkAuthentication();
    },

    async handleAuthClick() {
        if (this.isAuthenticated) {
            await this.logout();
        } else {
            await this.login();
        }
    },

    // Login con Microsoft
    async login() {
        try {
            this.showSpinner(true);
            const response = await msalInstance.loginPopup(loginRequest);
            
            this.accessToken = response.accessToken;
            this.isAuthenticated = true;
            
            this.updateAuthUI();
            this.startNewConversation();
            this.clearError();
            
        } catch (error) {
            console.error('Error en login:', error);
            if (error.errorCode !== 'user_cancelled') {
                this.showError('Error al iniciar sesión. Por favor, intenta de nuevo.');
            }
        } finally {
            this.showSpinner(false);
        }
    },

    async logout() {
        try {
            await msalInstance.logoutPopup();
            this.accessToken = null;
            this.isAuthenticated = false;
            this.conversationId = null;
            this.clearMessages();
            this.updateAuthUI();
        } catch (error) {
            console.error('Error al cerrar sesión:', error);
        }
    },

    async checkAuthentication() {
        const accounts = msalInstance?.getAllAccounts();
        
        if (accounts && accounts.length > 0) {
            try {
                const response = await msalInstance.acquireTokenSilent({
                    scopes: loginRequest.scopes,
                    account: accounts[0]
                });
                
                this.accessToken = response.accessToken;
                this.isAuthenticated = true;
                this.updateAuthUI();
                this.startNewConversation();
                
            } catch (error) {
                console.log('Token silencioso no disponible, se requiere login interactivo:', error);
                this.updateAuthUI();
            }
        } else {
            this.updateAuthUI();
            this.addSystemMessage('Por favor, inicia sesión con tu cuenta Microsoft para comenzar.');
        }
    },

    updateAuthUI() {
        const accounts = msalInstance?.getAllAccounts();
        
        if (this.isAuthenticated && accounts && accounts.length > 0) {
            const displayName = accounts[0].name || accounts[0].username;
            this.userDisplay.textContent = `(${displayName})`;
            this.authStatus.classList.remove('hidden');
            this.authButton.textContent = 'Cerrar Sesión';
            this.messageInput.disabled = false;
            this.sendButton.disabled = false;
        } else {
            this.userDisplay.textContent = '';
            this.authStatus.classList.add('hidden');
            this.authButton.textContent = 'Iniciar Sesión';
            this.messageInput.disabled = true;
            this.sendButton.disabled = true;
        }
    },

    async startNewConversation() {
        if (!this.isAuthenticated || !this.accessToken) {
            this.showError('Debes iniciar sesión primero');
            return;
        }

        try {
            this.showSpinner(true);
            this.clearMessages();
            
            const response = await fetch(API_ENDPOINT, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': `Bearer ${this.accessToken}` // Incluir token de acceso
                },
                body: JSON.stringify({})
            });

            if (!response.ok) {
                if (response.status === 401) {
                    this.showError('Token expirado. Por favor, inicia sesión de nuevo.');
                    this.logout();
                    return;
                }
                throw new Error(`Error: ${response.status} ${response.statusText}`);
            }

            const data = await response.json();
            this.conversationId = data.id || data.conversationId;
            
            this.showSpinner(false);
            this.addSystemMessage('¡Hola! Soy tu asistente IA. ¿En qué puedo ayudarte hoy?');
            this.clearError();
            
        } catch (error) {
            console.error('Error al iniciar conversación:', error);
            this.showSpinner(false);
            this.showError('No se pudo conectar con el agente. Verifica tu conexión y permisos.');
        }
    },

    async sendMessage() {
        if (!this.isAuthenticated || !this.accessToken) {
            this.showError('Debes iniciar sesión para enviar mensajes');
            return;
        }

        const text = this.messageInput.value.trim();

        if (!text || this.isLoading) return;

        // Agregar mensaje del usuario
        this.addUserMessage(text);
        this.messageInput.value = '';
        this.messageInput.focus();

        this.isLoading = true;
        this.updateSendButtonState();
        this.showLoading(true);

        try {
            const response = await fetch(API_ENDPOINT, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': `Bearer ${this.accessToken}`
                },
                body: JSON.stringify({
                    conversationId: this.conversationId,
                    message: text
                })
            });

            if (!response.ok) {
                if (response.status === 401) {
                    this.showError('Tu sesión ha expirado. Por favor, inicia sesión de nuevo.');
                    this.logout();
                    return;
                }
                throw new Error(`Error HTTP: ${response.status}`);
            }

            const data = await response.json();
            
            // Procesar respuesta
            if (data.replies && data.replies.length > 0) {
                data.replies.forEach(reply => {
                    this.addBotMessage(reply.text || reply);
                });
            } else if (data.reply) {
                this.addBotMessage(data.reply);
            } else if (data.text) {
                this.addBotMessage(data.text);
            } else {
                this.addBotMessage('He recibido tu mensaje. ¿Hay algo más en lo que pueda ayudarte?');
            }

            this.clearError();

        } catch (error) {
            console.error('Error al enviar mensaje:', error);
            this.showError('Error al enviar el mensaje. Por favor, intenta de nuevo.');
            this.addSystemMessage('Parece que hubo un problema. Por favor, intenta de nuevo.');
        } finally {
            this.isLoading = false;
            this.updateSendButtonState();
            this.showLoading(false);
        }
    },

    addUserMessage(text) {
        const messageDiv = document.createElement('div');
        messageDiv.className = 'flex justify-end animate-fadeIn';
        messageDiv.innerHTML = `
            <div class="bg-gradient-to-br from-purple-500 to-blue-500 text-white px-4 py-3 rounded-lg max-w-xs rounded-br-none shadow-md">
                <p class="text-sm break-words">${this.escapeHtml(text)}</p>
            </div>
        `;
        this.messagesContainer.appendChild(messageDiv);
        this.scrollToBottom();
    },

    // Agregar mensaje del bot
    addBotMessage(text) {
        const messageDiv = document.createElement('div');
        messageDiv.className = 'flex justify-start animate-fadeIn';
        messageDiv.innerHTML = `
            <div class="bg-gray-100 text-gray-800 px-4 py-3 rounded-lg max-w-xs rounded-bl-none shadow-md">
                <p class="text-sm break-words">${this.formatBotMessage(text)}</p>
            </div>
        `;
        this.messagesContainer.appendChild(messageDiv);
        this.scrollToBottom();
    },

    addSystemMessage(text) {
        const messageDiv = document.createElement('div');
        messageDiv.className = 'flex justify-center animate-fadeIn';
        messageDiv.innerHTML = `
            <div class="bg-blue-50 text-blue-800 px-4 py-2 rounded-lg text-sm text-center max-w-sm">
                ${this.formatBotMessage(text)}
            </div>
        `;
        this.messagesContainer.appendChild(messageDiv);
        this.scrollToBottom();
    },

    formatBotMessage(text) {
        if (!text) return '';
        
        text = this.escapeHtml(text);
        text = text.replaceAll('\n', '<br>');
        text = text.replaceAll(
            /(https?:\/\/[^\s]+)/g,
            '<a href="$1" target="_blank" class="text-blue-500 hover:underline">$1</a>'
        );
        
        return text;
    },

    escapeHtml(text) {
        const map = {
            '&': '&amp;',
            '<': '&lt;',
            '>': '&gt;',
            '"': '&quot;',
            "'": '&#039;'
        };
        return text.replaceAll(/[&<>"']/g, m => map[m]);
    },

    clearMessages() {
        this.messagesContainer.innerHTML = '';
        this.messages = [];
    },

    scrollToBottom() {
        setTimeout(() => {
            this.messagesContainer.scrollTop = this.messagesContainer.scrollHeight;
        }, 0);
    },

    updateSendButtonState() {
        this.sendButton.disabled = this.isLoading || !this.messageInput.value.trim() || !this.isAuthenticated;
    },

    showLoading(show) {
        if (show) {
            this.loadingIndicator.classList.remove('hidden');
        } else {
            this.loadingIndicator.classList.add('hidden');
        }
    },

    showSpinner(show) {
        if (show) {
            this.spinner.classList.remove('hidden');
        } else {
            this.spinner.classList.add('hidden');
        }
    },

    showError(message) {
        this.errorMessage.textContent = message;
        this.errorMessage.classList.remove('hidden');
        setTimeout(() => {
            this.errorMessage.classList.add('hidden');
        }, 5000);
    },

    clearError() {
        this.errorMessage.classList.add('hidden');
    }
};

document.addEventListener('DOMContentLoaded', () => {
    app.init();
});