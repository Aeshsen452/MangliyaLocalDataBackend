import multer from "multer";
import fs from "fs"

const dir = "uploads";


if (!(fs.existsSync(dir))) {
    fs.mkdirSync(dir)
}

const storage = multer.diskStorage({
    destination: function (req, file, cb) {
        cb(null, dir)
    },
    filename: function (req, file, cb) {
        const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1E9)
        cb(null, file.fieldname + '-' + uniqueSuffix)
    }
})

const upload = multer({ storage: storage });

export default upload;