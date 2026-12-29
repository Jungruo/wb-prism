/**
 * ImageJ 1.53e WB densitometry script (batch mode, offscreen, parameterized)
 * Reused unchanged across tasks; only ij_config.json changes per experiment.
 *
 * Method (fixed):
 * 1. Open original 8-bit grayscale TIFFs offscreen via ij.io.Opener.openTiff.
 * 2. Reset spatial calibration to unit pixels (Area = pixel count).
 * 3. Invert pixel intensities via native ImageProcessor.invert() (I -> 255 - I).
 * 4. Draw rectangular ROIs [x, y, w, h] via ImagePlus.setRoi.
 * 5. Measure raw IntDen (= pixelCount * mean) via native ImagePlus.getStatistics().
 * 6. Linear valley baseline: mean intensity of top 3 rows (mT) and bottom 3 rows (mB)
 *    inside ROI; baseline at row offset yy is mT + (mB - mT) * yy / (h - 1).
 *    Net IntDen = sum over rows of (row_mean * w - w * baseline(yy)).
 * 7. Export native ImageJ ResultsTable CSVs via ResultsTable.saveAs and detailed CSVs.
 */

load("nashorn:mozilla_compat.js");

function writeUtf8(path, text) {
    var fos = new java.io.FileOutputStream(new java.io.File(path));
    var osw = new java.io.OutputStreamWriter(fos, "UTF-8");
    osw.write(text);
    osw.close();
}

function readUtf8(path) {
    var Files = Java.type("java.nio.file.Files");
    var Paths = Java.type("java.nio.file.Paths");
    var bytes = Files.readAllBytes(Paths.get(path));
    return new java.lang.String(bytes, "UTF-8");
}

try {
    var SystemCls = Java.type("java.lang.System");
    var workDir = SystemCls.getProperty("user.dir");
    var outDir = workDir + "/ij_out";
    var FileCls = Java.type("java.io.File");
    var outDirObj = new FileCls(outDir);
    if (!outDirObj.exists()) outDirObj.mkdirs();

    var cfg = JSON.parse(readUtf8(workDir + "/ij_config.json"));
    var OpenerCls = Java.type("ij.io.Opener");
    var RTCls = Java.type("ij.measure.ResultsTable");
    var IJCls = Java.type("ij.IJ");
    var opener = new OpenerCls();
    var ver = IJCls.getVersion();
    var inDir = workDir + "/";

    var logs = "ImageJ version = " + ver + "\n";

    for (var ii = 0; ii < cfg.images.length; ii++) {
        var info = cfg.images[ii];
        var imp = opener.openTiff(inDir, info.src);
        if (imp == null) throw new Error("Failed to open " + info.src);
        imp.setCalibration(new (Java.type("ij.measure.Calibration"))());
        imp.getProcessor().invert();

        var nativeRt = new RTCls();
        var sb = "";
        sb += "Tag,Label,LaneName,Lane,X,Y,Width,Height,PixelCount,Mean_Inverted,IntDen_Raw,BG_Top3rows,BG_Bot3rows,Net_IntDen_LinearValleyBG\n";

        for (var i = 0; i < info.rois.length; i++) {
            var r = info.rois[i];
            var x0 = r[0], y0 = r[1], w = r[2], h = r[3];
            if (w < 3 || h < 3) throw new Error("ROI too small at lane index " + i + " of " + info.tag);

            imp.setRoi(x0, y0, w, h);
            var stFull = imp.getStatistics();
            var intDen = stFull.pixelCount * stFull.mean;

            imp.setRoi(x0, y0, w, 3);
            var mT = imp.getStatistics().mean;
            imp.setRoi(x0, y0 + h - 3, w, 3);
            var mB = imp.getStatistics().mean;

            var net = 0.0;
            for (var yy = 0; yy < h; yy++) {
                imp.setRoi(x0, y0 + yy, w, 1);
                var sr = imp.getStatistics();
                var baseY = mT + (mB - mT) * yy / (h - 1.0);
                net += (sr.mean * sr.pixelCount - w * baseY);
            }

            imp.setRoi(x0, y0, w, h);
            nativeRt.incrementCounter();
            nativeRt.setLabel(info.label + "_lane" + (i + 1), i);
            nativeRt.setValue("Area", i, stFull.area);
            nativeRt.setValue("Mean", i, stFull.mean);
            nativeRt.setValue("IntDen", i, intDen);
            nativeRt.setValue("NetIntDen_LinearBG", i, net);

            var laneName = info.lane_names[i];
            sb += info.tag + "," + info.label + ",\"" + laneName + "\"," + (i + 1) + "," +
                x0 + "," + y0 + "," + w + "," + h + "," +
                stFull.pixelCount + "," + stFull.mean.toFixed(4) + "," +
                intDen.toFixed(2) + "," + mT.toFixed(4) + "," + mB.toFixed(4) + "," + net.toFixed(2) + "\n";
        }
        writeUtf8(outDir + "/" + info.tag + "_IJ_detail.csv", sb);
        nativeRt.saveAs(outDir + "/" + info.tag + "_native_ResultsTable.csv");
        logs += info.tag + " processed OK, lanes = " + info.rois.length + "\n";
        imp.flush();
    }
    writeUtf8(outDir + "/ij_run_log.txt", logs);
    writeUtf8(workDir + "/DONE.txt", "ALL_DONE with ImageJ " + ver + "\n");
} catch (e) {
    try {
        var wd = Java.type("java.lang.System").getProperty("user.dir");
        writeUtf8(wd + "/ERROR.txt", "Error: " + e + "\n" + (e.stack ? e.stack : "") + "\n");
    } catch (e2) {}
} finally {
    java.lang.System.exit(0);
}
