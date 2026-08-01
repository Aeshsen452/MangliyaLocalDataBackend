import express, { urlencoded } from "express";
import env from 'dotenv';
import { DbConnection } from "./src/config/db.config.js"
env.config();
DbConnection();

import HandlingRoutes from "./src/routes/HandleRoutes.js";
import cors from "cors"

const app = express();
const port = process.env.Port;

app.use(express.json());
app.use(urlencoded({ extended: true }));

app.use(cors({
  origin: "https://mangliya-local-delivery-data.vercel.app",
  credentials: true
}));

app.use("/api", HandlingRoutes);

app.get("/",(req,res)=>{
    res.send('Hello server')
})

app.listen(port, () => {
    console.log(`Port is running on ${port}`)
})

