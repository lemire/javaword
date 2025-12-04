package com.example;

import org.docx4j.jaxb.Context;
import org.docx4j.openpackaging.exceptions.Docx4JException;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.WordprocessingML.MainDocumentPart;
import org.docx4j.wml.ObjectFactory;
import org.docx4j.wml.P;
import org.docx4j.wml.PPr;
import org.docx4j.wml.R;
import org.docx4j.wml.RPr;
import org.docx4j.wml.Text;

import java.io.File;
import java.math.BigInteger;

public class Docx4jGenerator {

    private static final ObjectFactory factory = Context.getWmlObjectFactory();

    public static void main(String[] args) {
        String filename = "mon_document_avec_docx4j.docx";
        try {
            // 1. Créer le package WordprocessingML
            WordprocessingMLPackage wordMLPackage = WordprocessingMLPackage.createPackage();
            MainDocumentPart documentPart = wordMLPackage.getMainDocumentPart();

            // 2. Ajouter un titre de niveau 1
            documentPart.getContent().add(createHeading(
                "Mon document .docx généré élégamment avec Docx4j", 
                "Heading1"
            ));

            // 3. Ajouter un paragraphe formaté
            documentPart.getContent().add(createStyledParagraph());

            // 4. Ajouter une liste numérotée simple (nécessite une configuration de numérotation plus avancée
            //    que ce simple exemple ne montre, mais voici l'approche de base pour les éléments)
            documentPart.getContent().add(createNumberedItem("Premier élément", 1));
            documentPart.getContent().add(createNumberedItem("Deuxième élément", 1));


            // 5. Sauvegarder le fichier
            wordMLPackage.save(new File(filename));
            
            System.out.println("✅ Document Docx4j créé avec succès : " + filename);

        } catch (Docx4JException e) {
            System.err.println("❌ Erreur lors de la création du document Docx4j : " + e.getMessage());
            e.printStackTrace();
        }
    }
    
    // --- Méthodes utilitaires ---

    /**
     * Crée un paragraphe stylisé (Titre ou Normal).
     */
    private static P createHeading(String text, String styleId) {
        P p = factory.createP();
        
        // Appliquer le style
        PPr ppr = factory.createPPr();
        org.docx4j.wml.PPrBase.PStyle pStyle = factory.createPPrBasePStyle();
        pStyle.setVal(styleId);
        ppr.setPStyle(pStyle);
        p.setPPr(ppr);
        
        // Ajouter le texte
        R r = factory.createR();
        Text t = factory.createText();
        t.setValue(text);
        r.getContent().add(t);
        p.getContent().add(r);
        
        return p;
    }

    /**
     * Crée un paragraphe avec du texte gras et italique.
     */
    private static P createStyledParagraph() {
        P p = factory.createP();

        // Partie 1: Texte normal
        R r1 = factory.createR();
        r1.getContent().add(newText("Ceci est un paragraphe normal. Voici du texte en "));
        p.getContent().add(r1);

        // Partie 2: Texte en GRAS
        R r2 = factory.createR();
        RPr rPrBold = factory.createRPr();
        rPrBold.setB(factory.createBooleanDefaultTrue()); // <w:b/>
        r2.setRPr(rPrBold);
        r2.getContent().add(newText("gras"));
        p.getContent().add(r2);

        // Partie 3: Texte de liaison normal
        R r3 = factory.createR();
        r3.getContent().add(newText(" et en "));
        p.getContent().add(r3);
        
        // Partie 4: Texte en ITALIQUE
        R r4 = factory.createR();
        RPr rPrItalic = factory.createRPr();
        rPrItalic.setI(factory.createBooleanDefaultTrue()); // <w:i/>
        r4.setRPr(rPrItalic);
        r4.getContent().add(newText("italique"));
        p.getContent().add(r4);
        
        // Partie 5: Fin normale
        R r5 = factory.createR();
        r5.getContent().add(newText(" avec Docx4j."));
        p.getContent().add(r5);

        return p;
    }
    
    /**
     * Crée un élément de liste simple. 
     * NOTE: Pour une numérotation complète, Docx4j demande de configurer 
     * le NumberingPart (NumPart), ce qui est plus complexe.
     * Cette version s'inspire de la "tricherie" de l'exemple initial (numId=1).
     */
    private static P createNumberedItem(String text, int numId) {
        P p = factory.createP();
        
        PPr ppr = factory.createPPr();
        org.docx4j.wml.PPrBase.NumPr numPr = factory.createPPrBaseNumPr();
        
        org.docx4j.wml.PPrBase.NumPr.Ilvl ilvl = factory.createPPrBaseNumPrIlvl();
        ilvl.setVal(BigInteger.valueOf(0)); // Level 0
        numPr.setIlvl(ilvl);
        
        org.docx4j.wml.PPrBase.NumPr.NumId id = factory.createPPrBaseNumPrNumId();
        id.setVal(BigInteger.valueOf(numId)); // Utilise l'ID de numérotation par défaut (si existant)
        numPr.setNumId(id);
        
        ppr.setNumPr(numPr);
        p.setPPr(ppr);
        
        R r = factory.createR();
        r.getContent().add(newText(text));
        p.getContent().add(r);
        
        return p;
    }

    /**
     * Utilitaire pour créer un objet Text.
     */
    private static Text newText(String textValue) {
        Text t = factory.createText();
        t.setValue(textValue);
        return t;
    }
}