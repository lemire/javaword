# JavaWord - Générateur de documents Word avec Docx4j

Ce projet génère des documents Word (.docx) en utilisant la bibliothèque Docx4j. Il crée un document avec un titre, un paragraphe formaté et une liste numérotée.

## Installation de Java et Maven

### Sous macOS

1. Installez [Homebrew](https://brew.sh/) si ce n'est pas déjà fait :
   ```sh
   /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
   ```
2. Installez Java 21 ou mieux :
   ```sh
   brew install openjdk@21
   ```
   Ajoutez Java à votre PATH (si nécessaire) :
   ```sh
   echo 'export PATH="/opt/homebrew/opt/openjdk@21/bin:$PATH"' >> ~/.zshrc
   source ~/.zshrc
   ```
3. Installez Maven :
   ```sh
   brew install maven
   ```

### Sous Windows

1. Téléchargez Java 21 (ou mieux) depuis [Adoptium.net](https://adoptium.net/fr/temurin/releases/).
   - Choisissez l'installateur MSI pour Windows, puis suivez les instructions pour installer Java.
   - Lors de l'installation, cochez l'option pour ajouter Java au PATH si disponible.
2. Installez Maven :
   - Téléchargez la dernière version binaire de Maven depuis [https://maven.apache.org/download.cgi](https://maven.apache.org/download.cgi).
   - Décompressez l'archive ZIP dans un dossier (ex : `C:\maven`).
   - Ajoutez le chemin du dossier `bin` de Maven à la variable d'environnement `PATH` :
     1. Ouvrez le menu Démarrer, recherchez « variables d'environnement » et ouvrez « Modifier les variables d'environnement système ».
     2. Cliquez sur « Variables d'environnement… ».
     3. Dans la section « Variables système », sélectionnez la variable `Path` puis cliquez sur « Modifier… ».
     4. Cliquez sur « Nouveau » et ajoutez le chemin complet du dossier `bin` de Maven (ex : `C:\maven\bin`).
     5. Cliquez sur OK pour valider et fermez toutes les fenêtres.
3. Redémarrez le terminal pour que les variables d'environnement soient prises en compte.

### Vérification

Vérifiez l'installation avec :
```sh
java -version
mvn -version
```
Les deux commandes doivent afficher la version installée.

## Récupération du projet

Clonez le dépôt GitHub ou téléchargez le fichier ZIP :
- Clone : `git clone https://github.com/dlemire/javaword.git`
- ZIP : [Télécharger le ZIP](https://github.com/dlemire/javaword/archive/refs/heads/main.zip)

Placez les fichiers dans un dossier approprié sur votre machine.

## Compilation

Dans le dossier du projet, exécutez :

```bash
mvn clean package
```

Cette commande produit le JAR dans `target/` (un JAR qui contient les dépendances).

## Exécution

- En développement, vous pouvez lancer via Maven :
  ```sh
  mvn exec:java
  ```
- Exécuter le JAR construit :
  ```sh
  java -jar target/javaword-1.0-SNAPSHOT.jar
  ```

Le programme génère un fichier `mon_document_avec_docx4j.docx` dans le dossier courant.


## Explication du code

Ce programme est un exemple complet et fonctionnel qui montre comment créer un fichier `.docx` de zéro en utilisant la bibliothèque **docx4j**.  
Il ne se contente pas d’écrire du texte : il applique des styles, du gras, de l’italique et même une  liste numérotée.


#### 1. Les imports et le package

```java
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
```

docx4j fonctionne en manipulant directement la structure XML d’un fichier Office Open XML (le format des `.docx`).  
Tous les éléments que l’on voit (`P`, `R`, `Text`, `PPr`, etc.) correspondent exactement aux balises `<w:p>`, `<w:r>`, `<w:t>` du standard WordprocessingML.


#### 2. La classe et l’ObjectFactory statique

```java
public class Docx4jGenerator {
    private static final ObjectFactory factory = Context.getWmlObjectFactory();
```

On crée une seule fois l’usine d’objets WordprocessingML et on la réutilise partout.  
C’est plus performant et plus propre que de l’instancier à chaque méthode.

#### 3. Le main

```java
public static void main(String[] args) {
    String filename = "mon_document_avec_docx4j.docx";
    try {
        // 1. Créer le package WordprocessingML
        WordprocessingMLPackage wordMLPackage = WordprocessingMLPackage.createPackage();
        MainDocumentPart documentPart = wordMLPackage.getMainDocumentPart();
```

`WordprocessingMLPackage.createPackage()` crée un document vide avec toutes les parties obligatoires (document.xml, styles.xml, numbering.xml, etc.).

`getMainDocumentPart()` nous donne la partie qui contient le corps du document (le fameux `document.xml`).

```java
        // 2. Ajouter un titre de niveau 1
        documentPart.getContent().add(createHeading(
            "Mon document .docx généré élégamment avec Docx4j",
            "Heading1"
        ));
```

On ajoute directement un paragraphe avec le style intégré "Heading1" (titre de niveau 1 dans Word).

```java
        // 3. Ajouter un paragraphe formaté
        documentPart.getContent().add(createStyledParagraph());

        // 4. Ajouter une liste numérotée simple
        documentPart.getContent().add(createNumberedItem("Premier élément", 1));
        documentPart.getContent().add(createNumberedItem("Deuxième élément", 1));
```

Attention : ici on utilise `numId=1`, qui correspond à la première définition de numérotation créée automatiquement par docx4j quand on fait `createPackage()`.

```java
        // 5. Sauvegarder le fichier
        wordMLPackage.save(new File(filename));
        System.out.println("✅ Document Docx4j créé avec succès : " + filename);
    } catch (Docx4JException e) {
        System.err.println("❌ Erreur lors de la création du document Docx4j : " + e.getMessage());
        e.printStackTrace();
    }
}
```

`save()` écrit tout le ZIP (car un .docx est un ZIP) sur le disque.

#### 4. createHeading : comment appliquer un style de paragraphe

```java
private static P createHeading(String text, String styleId) {
    P p = factory.createP();

    // Appliquer le style
    PPr ppr = factory.createPPr();
    org.docx4j.wml.PPrBase.PStyle pStyle = factory.createPPrBasePStyle();
    pStyle.setVal(styleId);               // "Heading1", "Heading2", etc.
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
```

Points clés :
- `PPr` = Paragraph Properties
- On crée un `<w:pStyle w:val="Heading1"/>` dans le XML
- Le style doit exister dans le fichier `styles.xml` (et il existe par défaut dans un document créé avec `createPackage()`)

#### 5. createStyledParagraph : gras et italique dans le même paragraphe


Un paragraphe (`<w:p>`) contient plusieurs runs (`<w:r>`).  
Un run est une portion de texte qui a les mêmes propriétés de mise en forme.

```java
// Texte normal → run 1
// "gras" → run 2 avec <w:b/>
// " et en " → run 3 normal
// "italique" → run 4 avec <w:i/>
// "." → run 5 normal
```

```java
rPrBold.setB(factory.createBooleanDefaultTrue()); // <w:b/>
rPrItalic.setI(factory.createBooleanDefaultTrue()); // <w:i/>
```

Ces deux lignes créent exactement les balises XML `<w:b/>` et `<w:i/>` qui correspondent à gras et italique dans Word.

#### 6. createNumberedItem : tentative de liste numérotée

```java
private static P createNumberedItem(String text, int numId) {
    P p = factory.createP();
    PPr ppr = factory.createPPr();

    org.docx4j.wml.PPrBase.NumPr numPr = factory.createPPrBaseNumPr();

    // Niveau dans la liste (0 = premier niveau)
    org.docx4j.wml.PPrBase.NumPr.Ilvl ilvl = factory.createPPrBaseNumPrIlvl();
    ilvl.setVal(BigInteger.valueOf(0));
    numPr.setIlvl(ilvl);

    // ID de la définition de numérotation
    org.docx4j.wml.PPrBase.NumPr.NumId id = factory.createPPrBaseNumPrNumId();
    id.setVal(BigInteger.valueOf(numId));
    numPr.setNumId(id);

    ppr.setNumPr(numPr);
    p.setPPr(ppr);

    // Le texte
    R r = factory.createR();
    r.getContent().add(newText(text));
    p.getContent().add(r);

    return p;
}
```

Ce que ça fait dans le XML :
```xml
<w:pPr>
  <w:numPr>
    <w:ilvl w:val="0"/>
    <w:numId w:val="1"/>
  </w:numPr>
</w:pPr>
```

Ça fonctionne tant qu’une définition de numérotation avec `numId="1"` existe déjà (ce qui est le cas par défaut).  
Si vous voulez des listes personnalisées (recommencer à 1, lettres, puces romaines, etc.), il faut créer manuellement le `NumberingPart` – c’est plus long, mais parfaitement possible.

#### 7. newText : petit utilitaire pratique

```java
private static Text newText(String textValue) {
    Text t = factory.createText();
    t.setValue(textValue);
    return t;
}
```


### Résultat final du document généré

Quand nous ouvrons `mon_document_avec_docx4j.docx` avec Microsoft Word, nous pouvons voir:

- Un titre de niveau 1 bien gros  
- Un paragraphe contenant :  
  « Ceci est un paragraphe normal. Voici du texte en **gras** et en *italique* avec Docx4j. »  
- Deux éléments numérotés :  
  1. Premier élément  
  2. Deuxième élément  

## Activitée suggérée

Générez d'abord le fichier mon_document_avec_docx4j.docx, renommez-le mon_document_avec_docx4j.zip, puis ouvrez l'archive résultante. Examinez les fichiers XML.