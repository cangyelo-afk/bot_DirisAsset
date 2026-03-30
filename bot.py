#!/usr/bin/env python3
"""
Bot de Telegram para escaneo de códigos de barras e inventario.
Versión con Google Sheets como base de datos permanente.
"""

import logging
import os
from telegram import Update, ReplyKeyboardMarkup, ReplyKeyboardRemove
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    ConversationHandler,
    filters,
    ContextTypes,
)
from inventory_sheets import InventoryManager

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

ESPERANDO_CODIGO, ESPERANDO_NOMBRE, ESPERANDO_DESCRIPCION, ESPERANDO_UBICACION = range(4)

inventory = InventoryManager()

MAIN_KEYBOARD = ReplyKeyboardMarkup(
    [["➕ Agregar bien", "🔍 Buscar bien"],
     ["📋 Ver inventario", "🗑 Eliminar bien"],
     ["📊 Exportar Excel"]],
    resize_keyboard=True,
)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        "👋 *Bienvenido al Bot de Inventario*\n\n"
        "Envía una foto del código de barras o escríbelo directamente.\n\n"
        "Los datos se guardan en Google Sheets en tiempo real.",
        parse_mode="Markdown",
        reply_markup=MAIN_KEYBOARD,
    )


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        "📖 *Ayuda*\n\n"
        "• *➕ Agregar bien* – registra un nuevo bien\n"
        "• *🔍 Buscar bien* – `/buscar <código o nombre>`\n"
        "• *📋 Ver inventario* – lista todos los bienes\n"
        "• *🗑 Eliminar bien* – `/eliminar <código>`\n"
        "• *📊 Exportar Excel* – descarga el inventario en .xlsx\n",
        parse_mode="Markdown",
        reply_markup=MAIN_KEYBOARD,
    )


async def agregar_inicio(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    await update.message.reply_text(
        "📷 Envía una *foto del código de barras* o escribe el *código patrimonial*:",
        parse_mode="Markdown",
        reply_markup=ReplyKeyboardMarkup([["❌ Cancelar"]], resize_keyboard=True),
    )
    return ESPERANDO_CODIGO


async def recibir_foto(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    try:
        from pyzbar.pyzbar import decode
        from PIL import Image
        import io

        photo = update.message.photo[-1]
        file = await photo.get_file()
        file_bytes = await file.download_as_bytearray()
        image = Image.open(io.BytesIO(file_bytes))
        barcodes = decode(image)

        if barcodes:
            codigo = barcodes[0].data.decode("utf-8")
            context.user_data["codigo"] = codigo
            await update.message.reply_text(
                f"✅ Código detectado: `{codigo}`\n\nEscribe el *nombre* del bien:",
                parse_mode="Markdown",
            )
            return ESPERANDO_NOMBRE
        else:
            await update.message.reply_text(
                "⚠️ No se detectó código. Escríbelo manualmente:"
            )
            return ESPERANDO_CODIGO
    except ImportError:
        await update.message.reply_text("⚠️ Escribe el código manualmente:")
        return ESPERANDO_CODIGO


async def recibir_codigo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    texto = update.message.text.strip()
    if texto == "❌ Cancelar":
        return await cancelar(update, context)

    existente = inventory.buscar_por_codigo(texto)
    if existente:
        await update.message.reply_text(
            f"⚠️ El código `{texto}` ya existe:\n"
            f"• Nombre: {existente['nombre']}\n"
            f"• Ubicación: {existente['ubicacion']}\n\n"
            "Escribe otro código o pulsa ❌ Cancelar.",
            parse_mode="Markdown",
        )
        return ESPERANDO_CODIGO

    context.user_data["codigo"] = texto
    await update.message.reply_text(
        f"✅ Código: `{texto}`\n\nEscribe el *nombre* del bien:",
        parse_mode="Markdown",
    )
    return ESPERANDO_NOMBRE


async def recibir_nombre(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    texto = update.message.text.strip()
    if texto == "❌ Cancelar":
        return await cancelar(update, context)
    context.user_data["nombre"] = texto
    await update.message.reply_text("📝 Escribe una *descripción* (o `-` para omitir):", parse_mode="Markdown")
    return ESPERANDO_DESCRIPCION


async def recibir_descripcion(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    texto = update.message.text.strip()
    if texto == "❌ Cancelar":
        return await cancelar(update, context)
    context.user_data["descripcion"] = "" if texto == "-" else texto
    await update.message.reply_text("📍 Escribe la *ubicación / área*:", parse_mode="Markdown")
    return ESPERANDO_UBICACION


async def recibir_ubicacion(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    texto = update.message.text.strip()
    if texto == "❌ Cancelar":
        return await cancelar(update, context)

    context.user_data["ubicacion"] = texto
    data = context.user_data

    await update.message.reply_text("⏳ Guardando en Google Sheets...")
    inventory.agregar(
        codigo=data["codigo"],
        nombre=data["nombre"],
        descripcion=data.get("descripcion", ""),
        ubicacion=data["ubicacion"],
    )

    await update.message.reply_text(
        f"🎉 *Bien registrado*\n\n"
        f"• Código: `{data['codigo']}`\n"
        f"• Nombre: {data['nombre']}\n"
        f"• Descripción: {data.get('descripcion') or '—'}\n"
        f"• Ubicación: {data['ubicacion']}",
        parse_mode="Markdown",
        reply_markup=MAIN_KEYBOARD,
    )
    context.user_data.clear()
    return ConversationHandler.END


async def cancelar(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data.clear()
    await update.message.reply_text("❌ Operación cancelada.", reply_markup=MAIN_KEYBOARD)
    return ConversationHandler.END


async def buscar_bien(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    args = context.args or []
    query = " ".join(args).strip()
    if not query:
        await update.message.reply_text("Escribe `/buscar <código o nombre>`", parse_mode="Markdown")
        return
    resultados = inventory.buscar(query)
    if not resultados:
        await update.message.reply_text(f"😕 Sin resultados para: *{query}*", parse_mode="Markdown")
        return
    texto = f"🔍 *Resultados para \"{query}\"*\n\n"
    for b in resultados[:10]:
        texto += f"• `{b['codigo']}` — {b['nombre']}\n  📍 {b['ubicacion']}\n"
    await update.message.reply_text(texto, parse_mode="Markdown")


async def ver_inventario(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text("⏳ Cargando inventario...")
    bienes = inventory.listar_todos()
    if not bienes:
        await update.message.reply_text("📋 El inventario está vacío.", reply_markup=MAIN_KEYBOARD)
        return
    texto = f"📋 *Inventario ({len(bienes)} bienes)*\n\n"
    for b in bienes[:30]:
        texto += f"• `{b['codigo']}` — {b['nombre']} | 📍 {b['ubicacion']}\n"
    if len(bienes) > 30:
        texto += f"\n_...y {len(bienes) - 30} más. Exporta el Excel para ver todo._"
    await update.message.reply_text(texto, parse_mode="Markdown", reply_markup=MAIN_KEYBOARD)


async def eliminar_bien(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    args = context.args or []
    codigo = " ".join(args).strip()
    if not codigo:
        await update.message.reply_text("Escribe `/eliminar <código>`", parse_mode="Markdown")
        return
    eliminado = inventory.eliminar(codigo)
    if eliminado:
        await update.message.reply_text(f"✅ Bien `{codigo}` eliminado.", parse_mode="Markdown")
    else:
        await update.message.reply_text(f"❌ No se encontró el código `{codigo}`.", parse_mode="Markdown")


async def exportar_excel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text("⏳ Generando Excel desde Google Sheets...")
    ruta = inventory.exportar_excel()
    if ruta and os.path.exists(ruta):
        await update.message.reply_document(
            document=open(ruta, "rb"),
            filename="inventario.xlsx",
            caption="📊 Inventario exportado correctamente.",
        )
    else:
        await update.message.reply_text("⚠️ No se pudo generar el archivo Excel.")


async def manejar_botones(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    texto = update.message.text
    if texto == "📋 Ver inventario":
        await ver_inventario(update, context)
    elif texto == "📊 Exportar Excel":
        await exportar_excel(update, context)
    elif texto == "🔍 Buscar bien":
        await update.message.reply_text("Escribe `/buscar <código o nombre>`", parse_mode="Markdown")
    elif texto == "🗑 Eliminar bien":
        await update.message.reply_text("Escribe `/eliminar <código>` para eliminar.", parse_mode="Markdown")


def main() -> None:
    token = os.getenv("TELEGRAM_BOT_TOKEN")
    if not token:
        raise ValueError("❌ Define la variable TELEGRAM_BOT_TOKEN")

    app = Application.builder().token(token).build()

    conv_handler = ConversationHandler(
        entry_points=[
            CommandHandler("agregar", agregar_inicio),
            MessageHandler(filters.Regex("^➕ Agregar bien$"), agregar_inicio),
        ],
        states={
            ESPERANDO_CODIGO: [
                MessageHandler(filters.PHOTO, recibir_foto),
                MessageHandler(filters.TEXT & ~filters.COMMAND, recibir_codigo),
            ],
            ESPERANDO_NOMBRE: [MessageHandler(filters.TEXT & ~filters.COMMAND, recibir_nombre)],
            ESPERANDO_DESCRIPCION: [MessageHandler(filters.TEXT & ~filters.COMMAND, recibir_descripcion)],
            ESPERANDO_UBICACION: [MessageHandler(filters.TEXT & ~filters.COMMAND, recibir_ubicacion)],
        },
        fallbacks=[CommandHandler("cancelar", cancelar)],
    )

    app.add_handler(conv_handler)
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_command))
    app.add_handler(CommandHandler("buscar", buscar_bien))
    app.add_handler(CommandHandler("eliminar", eliminar_bien))
    app.add_handler(CommandHandler("inventario", ver_inventario))
    app.add_handler(CommandHandler("exportar", exportar_excel))
    app.add_handler(
        MessageHandler(
            filters.Regex("^(📋 Ver inventario|📊 Exportar Excel|🔍 Buscar bien|🗑 Eliminar bien)$"),
            manejar_botones,
        )
    )

    logger.info("🤖 Bot con Google Sheets iniciado.")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
