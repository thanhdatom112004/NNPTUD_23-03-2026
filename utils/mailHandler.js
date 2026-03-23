const nodemailer = require("nodemailer");


const transporter = nodemailer.createTransport({
    host: "sandbox.smtp.mailtrap.io",
    port: 2525,
    secure: false,
    auth: {
        user: "b1e91534ed964b",
        pass: "dcff0eb64370d9",
    }
});

module.exports = {
    sendMail: async function (to, url) {
        const info = await transporter.sendMail({
            from: 'admin@heha.com',
            to: to,
            subject: "Reset Password email",
            text: "click vao day de reset password", // Plain-text version of the message
            html: "click vao <a href=" + url + ">day</a> de reset password", // HTML version of the message
        });
    },
    sendUserPasswordMail: async function (to, username, password) {
        await transporter.sendMail({
            from: 'admin@heha.com',
            to: to,
            subject: "Thong tin tai khoan",
            text:
                "Xin chao " + username + ",\n" +
                "Tai khoan cua ban da duoc tao.\n" +
                "Mat khau tam thoi: " + password + "\n" +
                "Vui long dang nhap va doi mat khau.",
            html:
                "<p>Xin chao <b>" + username + "</b>,</p>" +
                "<p>Tai khoan cua ban da duoc tao.</p>" +
                "<p>Mat khau tam thoi: <b>" + password + "</b></p>" +
                "<p>Vui long dang nhap va doi mat khau.</p>"
        });
    }
}