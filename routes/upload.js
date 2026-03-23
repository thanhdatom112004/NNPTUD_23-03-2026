var express = require("express");
var router = express.Router();
let { uploadImage, uploadExcel } = require('../utils/uploadHandler')
let path = require('path')
let fs = require('fs')
let exceljs = require('exceljs')
let crypto = require('crypto')
let productModel = require('../schemas/products')
let InventoryModel = require('../schemas/inventories')
let userModel = require('../schemas/users')
let roleModel = require('../schemas/roles')
const { default: mongoose } = require('mongoose');
var slugify = require('slugify')
let { sendUserPasswordMail } = require('../utils/mailHandler')

function pickRandomChar(chars) {
    return chars[crypto.randomInt(0, chars.length)];
}

function generateRandomPassword(length = 16) {
    let upper = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
    let lower = 'abcdefghijklmnopqrstuvwxyz';
    let numbers = '0123456789';
    let symbols = '!@#$%^&*';
    let allChars = upper + lower + numbers + symbols;
    let result = [
        pickRandomChar(upper),
        pickRandomChar(lower),
        pickRandomChar(numbers),
        pickRandomChar(symbols)
    ];

    while (result.length < length) {
        result.push(pickRandomChar(allChars));
    }

    for (let index = result.length - 1; index > 0; index--) {
        let swapIndex = crypto.randomInt(0, index + 1);
        let temp = result[index];
        result[index] = result[swapIndex];
        result[swapIndex] = temp;
    }

    return result.join('');
}

function getCellValue(cell) {
    if (!cell || cell.value == null) {
        return '';
    }

    if (typeof cell.value === 'object') {
        if (cell.value.text) return String(cell.value.text).trim();
        if (cell.value.result) return String(cell.value.result).trim();
    }

    return String(cell.value).trim();
}

router.post('/single', uploadImage.single('file'), function (req, res, next) {
    if (!req.file) {
        res.status(404).send({
            message: "file not found"
        })
    }
    res.send({
        filename: req.file.filename,
        path: req.file.path,
        size: req.file.size
    })
})
router.post('/multiple', uploadImage.array('files', 5), function (req, res, next) {
    if (!req.files) {
        res.status(404).send({
            message: "file not found"
        })
    }
    console.log(req.files);
    let filesInfor = req.files.map(e => {
        return {
            filename: e.filename,
            path: e.path,
            size: e.size
        }
    })
    res.send(filesInfor)
})
router.get('/:filename', function (req, res, next) {
    let pathFile = path.join(__dirname, '../uploads', req.params.filename)
    res.sendFile(pathFile)
})

router.post('/excel/v1', uploadExcel.single('file'), async function (req, res, next) {
    let filePath = path.join(__dirname, '../uploads', req.file.filename);
    //workbook->n x worksheet-> n x row -> n x cell
    let workBook = new exceljs.Workbook();
    await workBook.xlsx.readFile(filePath);
    let workSheet = workBook.worksheets[0];
    let errors = [];
    let products = await productModel.find({});
    let productTitles = products.map(e => {
        return e.title
    })
    let productSkus = products.map(e => {
        return e.sku
    })
    let result = []
    for (let index = 2; index < workSheet.rowCount; index++) {
        let rowError = []
        let row = workSheet.getRow(index);
        let sku = row.getCell(1).value;
        let title = row.getCell(2).value;
        let category = row.getCell(3).value;
        let price = Number.parseInt(row.getCell(4).value);
        let stock = Number.parseInt(row.getCell(5).value);
        if (productSkus.includes(sku)) {
            rowError.push("sku bi trung "+sku)
        }
        if (productTitles.includes(title)) {
            rowError.push("title bi trung "+title)
        }
        if (price < 0 || isNaN(price)) {
            rowError.push("price khong hop le:  " + row.getCell(4).value)
        }
        if (stock < 0 || isNaN(stock)) {
            rowError.push("stock khong hop le " + row.getCell(5).value)
        }
        if (rowError.length > 0) {
            errors.push(rowError)
            result.push(rowError)
        } else {
            let session = await mongoose.startSession();
            session.startTransaction()
            try {
                let newItem = new productModel({
                    sku: sku,
                    title: title,
                    slug: slugify(title, {
                        replacement: '-',
                        remove: undefined,
                        lower: false,
                        strict: false,
                        locale: 'vi'
                    }),
                    price: price,
                    description: title,
                    category: category
                })
                //replica set
                let newProduct = await newItem.save({ session });
                console.log(newProduct);
                let newInventory = new InventoryModel({
                    product: newProduct._id,
                    stock: stock
                })
                newInventory = await newInventory.save({ session });
                await newInventory.populate('product')
                await session.commitTransaction()
                await session.endSession()
                productTitles.push(title);
                productSkus.push(sku)
                result.push(newInventory)
                //res.send(newInventory);
            } catch (errorCreate) {
                await session.abortTransaction()
                await session.endSession();
                errors.push(errorCreate.message)
                result.push(errorCreate.message)
            }
        }
    }
    res.send(result);
    fs.unlinkSync(filePath)

})

router.post('/users/import', uploadExcel.single('file'), async function (req, res, next) {
    let filePath = '';
    try {
        if (!req.file) {
            return res.status(404).send({
                message: "file not found"
            })
        }

        filePath = path.join(__dirname, '../uploads', req.file.filename);
        let workBook = new exceljs.Workbook();
        await workBook.xlsx.readFile(filePath);
        let workSheet = workBook.worksheets[0];

        let roleId = req.body.roleId;
        if (!roleId) {
            let defaultRole = await roleModel.findOne({
                name: 'USER',
                isDeleted: false
            });

            if (!defaultRole) {
                defaultRole = await roleModel.findOneAndUpdate(
                    { name: 'USER' },
                    {
                        name: 'USER',
                        description: 'Default user role',
                        isDeleted: false
                    },
                    {
                        new: true,
                        upsert: true
                    }
                );
            }

            if (!defaultRole) {
                return res.status(400).send({
                    message: "khong the tao role USER mac dinh"
                });
            }

            roleId = defaultRole._id;
        }

        let result = [];
        for (let index = 2; index <= workSheet.rowCount; index++) {
            let row = workSheet.getRow(index);
            let username = getCellValue(row.getCell(1));
            let email = getCellValue(row.getCell(2)).toLowerCase();

            if (!username && !email) {
                continue;
            }

            if (!username || !email) {
                result.push({
                    row: index,
                    status: 'error',
                    message: 'thieu username hoac email'
                });
                continue;
            }

            let existedUsername = await userModel.findOne({
                username: username,
                isDeleted: false
            });
            if (existedUsername) {
                result.push({
                    row: index,
                    username: username,
                    email: email,
                    status: 'error',
                    message: 'username da ton tai'
                });
                continue;
            }

            let existedEmail = await userModel.findOne({
                email: email,
                isDeleted: false
            });
            if (existedEmail) {
                result.push({
                    row: index,
                    username: username,
                    email: email,
                    status: 'error',
                    message: 'email da ton tai'
                });
                continue;
            }

            try {
                let plainPassword = generateRandomPassword(16);
                let newUser = new userModel({
                    username: username,
                    password: plainPassword,
                    email: email,
                    role: roleId,
                    fullName: "",
                    avatarUrl: "",
                    status: false
                });

                await newUser.save();

                try {
                    await sendUserPasswordMail(email, username, plainPassword);
                    result.push({
                        row: index,
                        username: username,
                        email: email,
                        status: 'success'
                    });
                } catch (mailError) {
                    result.push({
                        row: index,
                        username: username,
                        email: email,
                        status: 'warning',
                        message: 'tao user thanh cong nhung gui mail that bai',
                        mailError: mailError.message
                    });
                }
            } catch (createError) {
                result.push({
                    row: index,
                    username: username,
                    email: email,
                    status: 'error',
                    message: createError.message
                });
            }
        }

        res.send({
            message: "import user hoan tat",
            totalRows: Math.max(workSheet.rowCount - 1, 0),
            result: result
        });
    } catch (error) {
        res.status(400).send({
            message: error.message
        })
    } finally {
        if (filePath && fs.existsSync(filePath)) {
            fs.unlinkSync(filePath);
        }
    }
})

module.exports = router;