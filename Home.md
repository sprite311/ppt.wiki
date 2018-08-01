package ppt;

/**
 * Created by t00377041 on 2018/6/21.
 */

import org.apache.commons.io.FilenameUtils;
import org.apache.poi.sl.usermodel.LineDecoration;
import org.apache.poi.sl.usermodel.PictureData.PictureType;
import org.apache.poi.xslf.usermodel.*;

import java.awt.*;
import java.awt.geom.Rectangle2D;
import java.io.*;
import java.nio.charset.Charset;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;
import java.util.stream.Collectors;

public class mvp {

    public static void main(String[] args) throws Exception {
        //read file
        String imgPackage = "F:\\Document\\praise\\imgs";
        String lyricsFile = "F:\\Document\\praise\\lyrics.txt";
        String content = readFileContent(lyricsFile, Charset.forName("gbk"));
//        String[] lines = content.split(System.getProperty("line.separator")+"{3}");
//        String[] lines = content.split(System.getProperty("line.separator")+"+");
        String[] lyrics = content.split("(\\r\\n){3}|(\\r){3}|(\\n){3}");

        List<String> imgNames = Files.walk(Paths.get(imgPackage))
                .map(Path::getFileName)
                .map(Path::toString)
                .filter(n -> n.contains("."))
                .collect(Collectors.toList());

        //create ppt
        XMLSlideShow ppt = createPPT();
        for (int i = 0; i < lyrics.length; i++) {

            String lyric = lyrics[i];
            String[] fragment = lyric.split("(\\r\\n){2}|(\\r){2}|(\\n){2}");
            String title = fragment[0];
            String[] arrs = new String[fragment.length - 1];
            System.arraycopy(fragment, 1, arrs, 0, fragment.length - 1);
            for (String str : arrs) {
                addSlide_picture(ppt, imgPackage + "\\" + imgNames.get(i), title, str);
            }
        }
        savePPT(ppt, "honor.pptx");

    }

    private static String readFileContent(String path, Charset encoding) throws IOException {
        byte[] encoded = Files.readAllBytes(Paths.get(path));
        return new String(encoded, encoding);
    }

    private static void savePPT(XMLSlideShow ppt, String fName) throws IOException {
        FileOutputStream fos = new FileOutputStream(fName);
        ppt.write(fos);
        fos.close();
    }

    public static XMLSlideShow createPPT() {
        return new XMLSlideShow();
    }

    public static XSLFSlideLayout getMasterSlideLayout(XMLSlideShow ppt) {
        XSLFSlideMaster slideMaster = ppt.getSlideMasters().get(0);
        return slideMaster.getLayout(SlideLayout.TITLE_AND_CONTENT);
    }


    public static XMLSlideShow addSlide_picture(XMLSlideShow ppt, String bgImagePath, String title, String content) throws IOException {
        PictureType pictureType = matchImgType(bgImagePath);
        XSLFPictureData pd = ppt.addPicture(new File(bgImagePath), pictureType);

        XSLFSlide slide = ppt.createSlide(getMasterSlideLayout(ppt));
        double w = slide.getBackground().getAnchor().getWidth();
        double h = slide.getBackground().getAnchor().getHeight();

//        ((XSLFAutoShape) slide.getShapes().get(0)).setText(title);
//        ((XSLFAutoShape) slide.getShapes().get(1)).setText(content);

        XSLFPictureShape ps = slide.createPicture(pd);
        Rectangle2D anchor = new Rectangle2D.Double(0, 0, w, h);
        ps.setAnchor(anchor);


        XSLFTextBox titlebox = slide.createTextBox();
        titlebox.setAnchor(new Rectangle2D.Double(w / 3, h / 6 * 5, w / 2, h / 5));
        XSLFTextParagraph titleParagraph = titlebox.addNewTextParagraph();
        XSLFTextRun titleRun = titleParagraph.addNewTextRun();
        titleRun.setText(title);
        titleRun.setFontFamily("Microsoft YaHei");
        titleRun.setFontSize(35d);
        titleRun.setFontColor(Color.RED);

        XSLFTextBox textbox = slide.createTextBox();
        textbox.setHorizontalCentered(true);
        textbox.setTopInset(20D);
        textbox.setAnchor(new Rectangle2D.Double(0, 0, w, h / 5 * 4));
        XSLFTextParagraph paragraph = textbox.addNewTextParagraph();
        paragraph.setLineSpacing(60D);
        XSLFTextRun run = paragraph.addNewTextRun();
        run.setText(content);
        run.setFontFamily("Microsoft YaHei");
        run.setFontSize(28d);
        run.setFontColor(Color.BLUE);

        return ppt;
    }

    private static PictureType matchImgType(String fPath) {
        String ext = "." + FilenameUtils.getExtension(fPath);
        for (PictureType type : PictureType.values()) {
            if (type.extension.equalsIgnoreCase(ext)) {
                return type;
            }
        }
        return PictureType.JPEG;
    }

    private static XMLSlideShow merge(List<String> inputs) throws IOException {
        XMLSlideShow ppt = new XMLSlideShow();
        for (String arg : inputs) {
            FileInputStream is = new FileInputStream(arg);
            XMLSlideShow src = new XMLSlideShow(is);
            is.close();

            for (XSLFSlide srcSlide : src.getSlides()) {
                ppt.createSlide().importContent(srcSlide);
            }
        }
        return ppt;
    }














    public static XMLSlideShow addSlide_slideLayout(XMLSlideShow ppt, String bgImagePath, String title, String content) throws IOException {
        PictureType pictureType = matchImgType(bgImagePath);
        XSLFPictureData pd = ppt.addPicture(new File(bgImagePath), pictureType);

        XSLFSlideMaster slideMaster = ppt.getSlideMasters().get(0);
        double w = slideMaster.getBackground().getAnchor().getWidth();
        double h = slideMaster.getBackground().getAnchor().getHeight();

        XSLFSlide slide = ppt.createSlide();
//        slide.setFollowMasterBackground(false);
        XSLFSlideLayout slideLayout = slide.getSlideLayout();
        XSLFPictureShape ps = slideLayout.createPicture(pd);
        Rectangle2D anchor = new Rectangle2D.Double(0, 0, w, h);
        ps.setAnchor(anchor);

        XSLFTextBox titlebox = slide.createTextBox();
        titlebox.setAnchor(new Rectangle2D.Double(w / 3, h / 6 * 5, w / 2, h / 5));
        XSLFTextParagraph titleParagraph = titlebox.addNewTextParagraph();
        XSLFTextRun titleRun = titleParagraph.addNewTextRun();
        titleRun.setText(title);
        titleRun.setFontFamily("Microsoft YaHei");
        titleRun.setFontSize(35d);
        titleRun.setFontColor(Color.RED);

        XSLFTextBox textbox = slide.createTextBox();
        textbox.setHorizontalCentered(true);
        textbox.setTopInset(20D);
        textbox.setAnchor(new Rectangle2D.Double(0, 0, w, h / 5 * 4));
        XSLFTextParagraph paragraph = textbox.addNewTextParagraph();
        paragraph.setLineSpacing(60D);
        XSLFTextRun run = paragraph.addNewTextRun();
        run.setText(content);
        run.setFontFamily("Microsoft YaHei");
        run.setFontSize(28d);
        run.setFontColor(Color.BLUE);

        return ppt;
    }

    public static XMLSlideShow addSlide_old(XMLSlideShow ppt, String bgImagePath, String title, String content) throws IOException {
        PictureType pictureType = matchImgType(bgImagePath);
        XSLFPictureData pd = ppt.addPicture(new File(bgImagePath), pictureType);

        XSLFSlideMaster slideMaster = ppt.getSlideMasters().get(0);
        double w = slideMaster.getBackground().getAnchor().getWidth();
        double h = slideMaster.getBackground().getAnchor().getHeight();
//        XSLFSlideLayout splitLayout = slideMaster.getLayout(SlideLayout.TITLE_ONLY);
//        XSLFPictureShape ps = splitLayout.createPicture(pd);
//        Rectangle2D anchor = new Rectangle2D.Double(0, 0, w, h);
//        ps.setAnchor(anchor);

        XSLFSlide slide = ppt.createSlide();
//        slide.setFollowMasterBackground(false);
//        XSLFAutoShape titleShape = ((XSLFAutoShape) slide.getShapes().get(0));
//        Rectangle2D tAnchor = new Rectangle2D.Double(w/3, h/6*5, w/2, h/5);
//        titleShape.setAnchor(tAnchor);
//        titleShape.setText(title);

        XSLFTextBox titlebox = slide.createTextBox();
        titlebox.setAnchor(new Rectangle2D.Double(w / 3, h / 6 * 5, w / 2, h / 5));
        XSLFTextParagraph titleParagraph = titlebox.addNewTextParagraph();
        XSLFTextRun titleRun = titleParagraph.addNewTextRun();
        titleRun.setText(title);
        titleRun.setFontFamily("Microsoft YaHei");
        titleRun.setFontSize(35d);
        titleRun.setFontColor(Color.RED);

//
//        XSLFAutoShape contentShape = ((XSLFAutoShape) slide.getShapes().get(1));
//        Rectangle2D cAnchor = new Rectangle2D.Double(0, 0, w, h/5*4);
//        contentShape.setAnchor(cAnchor);
//        contentShape.setText(content);
//        contentShape.setTopInset(20D);
//        contentShape.setHorizontalCentered(true);
//        contentShape.setLineHeadDecoration(LineDecoration.DecorationShape.NONE);
//        contentShape.setLineTailDecoration(LineDecoration.DecorationShape.NONE);


        XSLFTextBox textbox = slide.createTextBox();
        textbox.setHorizontalCentered(true);
        textbox.setTopInset(20D);
        textbox.setAnchor(new Rectangle2D.Double(0, 0, w, h / 5 * 4));
        XSLFTextParagraph paragraph = textbox.addNewTextParagraph();
        paragraph.setLineSpacing(60D);
        XSLFTextRun run = paragraph.addNewTextRun();
        run.setText(content);
        run.setFontFamily("Microsoft YaHei");
        run.setFontSize(28d);
        run.setFontColor(Color.BLUE);
//        run = paragraph.addNewTextRun();
//        run.setText("Algerian ");
//        run.setFontFamily("Algerian");
//        run.setFontSize(24d);

        return ppt;
    }

}

