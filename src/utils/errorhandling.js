
export const Err = (fn) => {
    return (req, res, next) => {
        Promise.resolve(fn(req, res, next)).catch((error) => {
            console.log("error in api", error);
            return res.status(500).json({ message: "Internal Server Error" })
        })
    }
}