setBatchMode(true);
run ("Bio-Formats Macro Extensions");
run ("Brightness/Contrast...");

//select a directory with czi files you want to process
dir = getDirectory("C:\Summer 2024\Cell Experiment\Matlab test\D2");
list = getFileList(dir);
print("Processing files from: " + dir)

//create a folder to save the processed files
outDir = dir + "Cell Profiler Prep";
File.makeDirectory(outDir);
count = lengthOf(list)
print("Saving new files to: " + outDir); 
//how many nimgaes are in the original folder
print (count);

//Run though the directory 
for (i=0; i<list.length; i++) {
	showProgress(i+1, list.length);
	filename = dir + list[i];
	print (filename);
	bfi = "open=["+filename+"] split_channels color_mode=Default rois_import=[ROI manager] view=Hyperstack stack_order=XYCZT";

	if (endsWith(filename, ".czi")) {
		count = count + 1;
		run("Bio-Formats Importer", bfi);
		name = getTitle();
		name= substring(name,0,indexOf(name, " "));
		print (name);
		
		//adjust the brightness by channel
		selectImage(name + " - C=0");
		nameC0 = name + " - C=0";
		print (nameC0);
		
		selectImage(name + " - C=1");
		setMinAndMax(0, 1000);
		nameC1 = name + " - C=1";
		print (nameC1);
		
		//get file names and merge them 
		nameC02 = nameC0 + "_Cy5.tif";
		nameC12 = nameC1 + "_Dapi.tif";
		print(nameC02);
		print(nameC12);
		
		run("Merge Channels...", "c1=["+nameC0+"] c3=["+nameC1+"] create keep");
		saveAs("tiff", outDir + "/" +  "Composite_" + name + ".tif");
		
		}
	else
	{print("done");}
	}
print ("Cell Profiler Ready");
	