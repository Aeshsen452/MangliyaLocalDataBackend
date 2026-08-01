import mongoose from "mongoose";
import env from "dotenv";

env.config();
const M_Db_String = process.env.mongodbconnectionstring;

export const DbConnection = async () => {
    try {
        await mongoose.connect(M_Db_String);

    } catch (error) {
        console.log("Database Connection Failed");
        console.log("db-error", error)
    }
}

