const nodemailer = require("nodemailer");


const transporter = nodemailer.createTransport({
    host: process.env.MAIL_HOST || "sandbox.smtp.mailtrap.io",
    port: Number.parseInt(process.env.MAIL_PORT || "2525", 10),
    secure: (process.env.MAIL_SECURE || "false") === "true", // true for 465, false for 587/25
    pool: true,
    maxConnections: Number.parseInt(process.env.MAIL_MAX_CONNECTIONS || "5", 10),
    maxMessages: Number.parseInt(process.env.MAIL_MAX_MESSAGES || "100", 10),
    connectionTimeout: Number.parseInt(process.env.MAIL_CONN_TIMEOUT_MS || "10000", 10),
    greetingTimeout: Number.parseInt(process.env.MAIL_GREET_TIMEOUT_MS || "10000", 10),
    socketTimeout: Number.parseInt(process.env.MAIL_SOCKET_TIMEOUT_MS || "20000", 10),
    auth: {
        user: process.env.MAIL_USER || "6c38391a327149",
        pass: process.env.MAIL_PASS || "e55f7448457ce4",
    },
});

module.exports = {
    sendMail: async (to,url) => {
        const info = await transporter.sendMail({
            from: 'Admin@hahah.com',
            to: to,
            subject: "request resetpassword email",
            text: "click vao day de reset", // Plain-text version of the message
            html: "click vao <a href="+url+">day</a> de reset", // HTML version of the message
        });

        console.log("Message sent:", info.messageId);
    },
    sendPasswordMail: async (to, username, password) => {
        const info = await transporter.sendMail({
            from: process.env.MAIL_FROM || 'Admin@hahah.com',
            to: to,
            subject: "Thong tin tai khoan",
            text: `Tai khoan cua ban:\nusername: ${username}\npassword: ${password}\nVui long doi password sau khi dang nhap.`,
            html: `Tai khoan cua ban:<br/>username: <b>${username}</b><br/>password: <b>${password}</b><br/>Vui long doi password sau khi dang nhap.`,
        });
        console.log("Password mail sent:", info.messageId);
        return info;
    },
}
