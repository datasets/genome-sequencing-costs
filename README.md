<a className="gh-badge" href="https://datahub.io/core/genome-sequencing-costs"><img src="https://badgen.net/badge/icon/View%20on%20datahub.io/orange?icon=https://datahub.io/datahub-cube-badge-icon.svg&label&scale=1.25" alt="badge" /></a>

Sequencing a human genome cost about $95 million in 2001 and about $500 by 2022, roughly 180,000 times less. The data tracks the cost per genome and per megabase at sequencing centres funded by the US National Human Genome Research Institute, from 2001 to 2022.

**No longer updated:** this is a frozen snapshot (data to May 2022, captured 2024-11-04). NHGRI has not updated its sequencing-cost data since May 2023, so the monthly refresh was stopped; it can be re-run by hand if NHGRI publishes new figures.

## Stories from this data

- [DNA sequencing cost over time: from $95 million a genome](https://datahub.io/blog/the-evolution-of-dna-sequencing-costs-insights-from-2001-to-2022): Reading one person's whole genome cost about $95 million in 2001. By 2022 it cost about $525, and a year later one company had got it down to $200. What the cost figures show, and who uses DNA sequencing now.

## Data

### Description

> For many years, the National Human Genome Research Institute (NHGRI) has tracked the costs associated with DNA sequencing performed at the sequencing centers funded by the Institute. This information has served as an important benchmark for assessing improvements in DNA sequencing technologies and for establishing the DNA sequencing capacity of the NHGRI Genome Sequencing Program (GSP). Here, NHGRI provides an analysis of these data, which gives one view of the remarkable improvements in DNA sequencing technologies and data-production pipelines in recent years.

### What the cost covers

NHGRI's cost per genome is an estimate for a genome of 3,000 million bases, not the bill for an actual project. It counts labour, reagents, sequencing machines (spread over three years), initial data processing, submitting the data and overheads. It leaves out quality control, technology development, project management and later analysis, such as assembling or aligning the genome and finding and interpreting variants.

The method changes in January 2008. Until October 2007 the figures are for Sanger sequencing, with each base read 6 times on average. From January 2008 they are for newer machines re-sequencing a human genome against an existing reference, with 10 or 30 reads per base depending on the machine.

### Temporal coverage
September 2001 to May 2022

### Further Information
> For further information regarding cost categories, DNA Sequencing Technologies, Quality and Genome Coverage please visit: http://www.genome.gov/sequencingcosts/

### Citations

1. Wetterstrand KA. DNA Sequencing Costs: Data from the NHGRI Genome Sequencing Program (GSP). Available at: [www.genome.gov/sequencingcostsdata](https://www.genome.gov/sequencingcostsdata). Accessed [date of access].

2. Mardis E. A decade's perspective on DNA sequencing technology. *Nature*, 470: 198-203. 2011. [PubMed]

3. Metzker M. Sequencing technologies - the next generation. *Nature Genetics*, 11: 31-46. 2010. [PubMed]

4. Stein L. The case for cloud computing in genome informatics. *Genome Biology*, 11: 207-213. 2010. [PubMed]

5. *Human genome at ten: the sequence explosion.* *Nature*, 464: 670-671. 2010. [PubMed]

### Sources

1. 
  * Name: National Human Genome Research Institute
  * Web: https://www.genome.gov/about-genomics/fact-sheets/DNA-Sequencing-Costs-Data

## Preparation

### Requirements

Python 3 together with modules in `scripts/requirements.txt` are required in order to process the data. 

### Processing

Run the following script from this directory to download and process the data:

```bash
make
```

### Resources

* The raw data are stored on directory `./archive/`.
* The processed data are stored on directory `./data`.

## License

### ODC-PDDL-1.0

This Data Package is made available under the Public Domain Dedication and License v1.0 whose full text can be found at: http://www.opendatacommons.org/licenses/pddl/1.0/

