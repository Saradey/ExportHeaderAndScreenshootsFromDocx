package com.saradey.studio

import org.apache.poi.openxml4j.util.ZipSecureFile
import org.apache.poi.xwpf.usermodel.XWPFDocument
import org.apache.poi.xwpf.usermodel.XWPFParagraph
import org.apache.poi.xwpf.usermodel.XWPFPictureData
import java.io.File
import java.nio.file.Files
import java.nio.file.Path
import kotlin.io.path.Path
import kotlin.io.path.writeBytes
import java.nio.file.Paths
import kotlin.io.path.pathString

const val TITLE_LESSON = "урок"

private fun embeddedPicturesNotEmpty(paragraph: XWPFParagraph): Boolean {
    paragraph.runs.forEach { run ->
        if (run.embeddedPictures.isNotEmpty()) {
            return true
        }
    }
    return false
}

private fun getTitle(title: String): String {
    val startIndex = title.indexOf("у", ignoreCase = true)
    return title.substring(
        startIndex,
        startIndex + 7
    ).trim() + "+"
}

private fun createFolder(resultTitle: String) {
    val dir = File(resultTitle)
    val pathDir = dir.toPath()
    if (!dir.exists()) {
        Files.createDirectory(pathDir)
    }
}

private fun savePicture(
    pic: XWPFPictureData,
    dir: Path,
) {
    val ext = pic.suggestFileExtension() ?: "bin"
    val base = (pic.fileName?.substringBeforeLast('.')?.takeIf { it.isNotBlank() } ?: "image")
    val name = "$base.$ext"
    val target = dir.resolve(name)
    target.writeBytes(pic.data)
}

private fun getPicturesFromDocx(
    input: Path,
    output: Path,
) {
    val doc = XWPFDocument(Files.newInputStream(input))
    var currentResultPath: String? = null
    doc.paragraphs.forEach { element ->
        if (element.text.contains(TITLE_LESSON, ignoreCase = true)) {
            val title = getTitle(title = element.text)
            currentResultPath = "${output.pathString}/$title"
            createFolder(resultTitle = currentResultPath)
        }
        if (element.text.contains("") && embeddedPicturesNotEmpty(paragraph = element)) {
            element.runs.forEach { run ->
                run.embeddedPictures.forEach { pic ->
                    pic.pictureData?.let { pd ->
                        savePicture(
                            pic = pd,
                            dir = Path(currentResultPath ?: throw Exception("Must not be null")),
                        )
                    }
                }
            }
        }
    }
}

fun main(args: Array<String>) {
    ZipSecureFile.setMaxFileCount(1_000_000)
    val input = Paths.get(args[0])
    val out = Paths.get(args[1])
    getPicturesFromDocx(
        input = input,
        output = out
    )
}
